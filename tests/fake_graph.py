"""Stateful loopback fake of the Microsoft identity and Graph endpoints used by
the SharePoint connector. Plain HTTP on 127.0.0.1, served by a real
ThreadingHTTPServer so the connector's requests, paging, retries and error
mapping run for real. Response shapes follow the live captures in
fixtures/live/ (see typed/models.py).

Seeded state mirrors the lab site: a 'SOC Lab Seed' folder with four files,
one org link, one guest grant and one owner entry per file.
"""
from __future__ import annotations

import json
import re
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, unquote, urlparse

TENANT = "11111111-2222-3333-4444-555555555555"
SITE_ID = "contoso.sharepoint.com,site-guid,web-guid"
DRIVE_ID = "b!driveFAKE"
LIB_DRIVE_ID = "b!otherlibFAKE"
USER_DRIVE_ID = "b!personalFAKE"  # a user's personal OneDrive (user_id target)
USER_ID = "user-guid-001"
GOOD_SECRET = "fake-secret"
PAGE = 2  # children page size, so nextLink paging is exercised


class State:
    def __init__(self):
        self.reset()

    def reset(self):
        self.token_calls = 0
        self.graph_calls = []
        self.next_status = None        # force one status on the next Graph call
        self.next_retry_after = None   # answer one 429 with this Retry-After
        self.foreign_next_link = False
        self.search_bodies = []
        self.items = {}   # id -> dict (drive item) with drive, path, content, perms
        self.counter = 0
        self.list_404 = 0  # answer this many group listings with 404 (replication lag)
        self.groups = {}   # group id -> {name, created, visibility, owners, members, labels, site, pending}
        self.lists = {"list2": {"id": "list2", "name": "SOC_Tracker", "displayName": "SOC Tracker", "items": {}}}
        self.copies = {}    # monitor id -> {"polls": n, "item": item id}
        self.sessions = {}  # upload session id -> {"path", "drive", "buf": bytearray, "total"}
        self.foreign_monitor = False  # copy answers with a monitor URL on another host
        self.foreign_upload = False   # upload session answers with an upload URL on another host
        self.fail_upload_at = None  # answer the fragment starting at this offset with 503 (non-retried 500)
        self.add_item(DRIVE_ID, "SOC Lab Seed", folder=True)
        self.add_item(DRIVE_ID, "SOC Lab Seed/quarterly-report.txt", content=b"quarterly")
        self.add_item(DRIVE_ID, "SOC Lab Seed/customer-export-TEST.csv", content=b"name,ssn\n")
        self.add_item(DRIVE_ID, "SOC Lab Seed/payroll-draft-TEST.txt", content=b"payroll")
        self.add_item(DRIVE_ID, "SOC Lab Seed/macro-invoice-TEST.txt", content=b"invoice")
        self.add_item(LIB_DRIVE_ID, "Elsewhere/note.txt", content=b"other library")
        self.grant("SOC Lab Seed/quarterly-report.txt", link={"type": "view", "scope": "organization"})
        self.grant("SOC Lab Seed/payroll-draft-TEST.txt", user="guest#EXT#@contoso.onmicrosoft.com",
                   email="partner@example.test", roles=["read"])

    def add_item(self, drive, path, folder=False, content=b""):
        self.counter += 1
        iid = "01FAKE%06d" % self.counter
        self.items[iid] = {"id": iid, "drive": drive, "path": path, "folder": folder,
                           "content": content, "perms": [], "name": path.rsplit("/", 1)[-1]}
        return iid

    def grant(self, path, link=None, user=None, email=None, roles=None):
        item = self.find(DRIVE_ID, path)
        self.counter += 1
        perm = {"id": "perm%03d" % self.counter, "roles": roles or ["read"]}
        if link:
            perm["link"] = {"type": link["type"], "scope": link["scope"],
                            "webUrl": "https://contoso.sharepoint.com/:t:/g/FAKE%03d" % self.counter}
        if user:
            perm["grantedToV2"] = {"user": {"id": user, "displayName": "Guest",
                                            "email": email or user, "loginName": user}}
        item["perms"].append(perm)
        return perm


    def add_group(self, gid, name, created="2026-11-26T10:00:00Z", visibility="Private", owners=(),
                  guests=0, label=None, site=True, pending=0, get_404=0):
        """A Microsoft 365 group. pending = how many owner adds answer 404 (replication lag)."""
        self.groups[gid] = {"id": gid, "displayName": name, "createdDateTime": created,
                            "visibility": visibility, "owners": list(owners), "guests": guests,
                            "labels": [{"displayName": label}] if label else [], "site": site,
                            "pending": pending, "get_404": get_404}

    def root_id(self, drive):
        return "root-" + drive

    def find(self, drive, path):
        for item in self.items.values():
            if item["drive"] == drive and item["path"] == path:
                return item
        return None

    def children(self, drive, folder):
        prefix = (folder + "/") if folder else ""
        out = []
        for item in self.items.values():
            if item["drive"] != drive or item["path"] == folder or not item["path"].startswith(prefix):
                continue
            rest = item["path"][len(prefix):]
            if "/" not in rest:
                out.append(item)
        return sorted(out, key=lambda i: i["path"])

    def item_json(self, item):
        data = {"id": item["id"], "name": item["name"],
                "webUrl": "https://contoso.sharepoint.com/sites/lab-site/Shared%20Documents/" + item["path"],
                "createdDateTime": "2026-11-27T01:01:14Z", "lastModifiedDateTime": "2026-11-27T01:01:14Z",
                "createdBy": {"application": {"displayName": "SharePoint App"}},
                "lastModifiedBy": {"application": {"displayName": "SharePoint App"}},
                "parentReference": {"driveId": item["drive"],
                                    "path": "/drives/%s/root:/%s" % (item["drive"], item["path"].rsplit("/", 1)[0]
                                                                     if "/" in item["path"] else "")}}
        if item["folder"]:
            data["folder"] = {"childCount": len(self.children(item["drive"], item["path"]))}
        else:
            data["size"] = len(item["content"])
            data["file"] = {"mimeType": "text/plain"}
        return data


STATE = State()

GROUP_RE = re.compile(r"/v1\.0/groups(?:/([^/]+))?(/[a-z$/.A-Z]+)?$")


def _group_json(g):
    return {"id": g["id"], "displayName": g["displayName"], "createdDateTime": g["createdDateTime"],
            "visibility": g["visibility"], "mailNickname": "n", "assignedLabels": g["labels"]}


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, *args):  # keep test output quiet
        return

    def _send(self, status, body=None, headers=None, raw=None):
        payload = raw if raw is not None else (json.dumps(body).encode() if body is not None else b"")
        self.send_response(status)
        for k, v in (headers or {}).items():
            self.send_header(k, v)
        if raw is None and body is not None:
            self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(payload)))
        self.end_headers()
        if payload:
            self.wfile.write(payload)

    def _err(self, status, code, message):
        self._send(status, {"error": {"code": code, "message": message}})

    def _body(self):
        length = int(self.headers.get("Content-Length") or 0)
        return self.rfile.read(length) if length else b""

    def do_POST(self):
        url = urlparse(self.path)
        body = self._body()
        m = re.fullmatch(r"/v1\.0/drives/([^/]+)/items/([^/]+)/versions/([^/]+)/restoreVersion", url.path)
        if m and self._auth_ok():
            if STATE.items.get(m.group(2)) is None:
                return self._err(404, "itemNotFound", "The resource could not be found.")
            return self._send(204)
        if url.path.startswith("/v1.0/groups/") and self._auth_ok():
            return self._groups_post(unquote(url.path), body)
        if url.path == "/%s/oauth2/v2.0/token" % TENANT:
            form = parse_qs(body.decode())
            if form.get("client_secret", [""])[0] != GOOD_SECRET:
                return self._send(401, {"error": "invalid_client",
                                        "error_description": "AADSTS7000215: Invalid client secret."})
            STATE.token_calls += 1
            return self._send(200, {"access_token": "tok-%d" % STATE.token_calls, "expires_in": 3599,
                                    "token_type": "Bearer"})
        if not self._auth_ok():
            return
        if url.path == "/v1.0/search/query":
            payload = json.loads(body or b"{}")
            STATE.search_bodies.append(payload)
            req = payload["requests"][0]
            q = req["query"]["queryString"]
            term = re.match(r"\(([^)]*)\)", q).group(1).lower()
            hits = []
            for item in STATE.items.values():
                if term and term in item["name"].lower() and not item["folder"]:
                    hits.append({"hitId": item["id"], "rank": 1, "summary": term,
                                 "resource": STATE.item_json(item)})
            start, size = req.get("from", 0), req.get("size", 25)
            page = hits[start:start + size]
            return self._send(200, {"value": [{"searchTerms": [term], "hitsContainers": [
                {"total": len(hits), "moreResultsAvailable": start + size < len(hits), "hits": page}]}]})
        m = re.fullmatch(r"/v1\.0/drives/([^/]+)/items/([^/]+)/createLink", url.path)
        if m:
            item = STATE.items.get(m.group(2))
            spec = json.loads(body or b"{}")
            if spec.get("scope") == "anonymous":
                return self._err(403, "notAllowed", "The operation failed because sharing has been disabled on this site.")
            perm = {"id": "perm-link-%d" % len(item["perms"]), "roles": ["read"],
                    "link": {"type": spec["type"], "scope": spec["scope"],
                             "webUrl": "https://contoso.sharepoint.com/:t:/g/FAKELINK"}}
            item["perms"].append(perm)
            return self._send(201, perm)
        m = re.fullmatch(r"/v1\.0/drives/([^/]+)/items/([^/]+)/invite", url.path)
        if m:
            item = STATE.items.get(m.group(2))
            spec = json.loads(body or b"{}")
            value = []
            for r in spec.get("recipients", []):
                perm = {"id": "perm-inv-%d" % len(item["perms"]), "roles": spec.get("roles", ["read"]),
                        "grantedToIdentitiesV2": [{"user": {"id": r["email"], "email": r["email"],
                                                            "displayName": r["email"]}}]}
                item["perms"].append(perm)
                value.append(perm)
            return self._send(200, {"value": value})
        m = re.fullmatch(r"/v1\.0/drives/([^/]+)/root:/(.+?):/children", url.path) or \
            re.fullmatch(r"/v1\.0/drives/([^/]+)/root/children", url.path)
        if m:
            drive = m.group(1)
            parent = unquote(m.group(2)) if m.lastindex == 2 else ""
            spec = json.loads(body or b"{}")
            name = spec["name"]
            path = (parent + "/" + name) if parent else name
            if parent and STATE.find(drive, parent) is None:
                return self._err(404, "itemNotFound", "The resource could not be found.")
            if STATE.find(drive, path) is not None:
                if spec.get("@microsoft.graph.conflictBehavior") != "rename":
                    return self._err(409, "nameAlreadyExists", "The specified object already exists.")
                path = path + " (1)"
            iid = STATE.add_item(drive, path, folder=True)
            return self._send(201, STATE.item_json(STATE.items[iid]))
        m = re.fullmatch(r"/v1\.0/drives/([^/]+)/items/([^/]+)/copy", url.path)
        if m:
            item = STATE.items.get(m.group(2))
            if item is None:
                return self._err(404, "itemNotFound", "The resource could not be found.")
            spec = json.loads(body or b"{}")
            ref = spec["parentReference"]
            dest_id = ref["id"]
            dest = STATE.items.get(dest_id) if not dest_id.startswith("root-") else None
            dest_path = dest["path"] if dest else ""
            name = spec.get("name", item["name"])
            new_path = (dest_path + "/" + name) if dest_path else name
            STATE.counter += 1
            mon = "mon%d" % STATE.counter
            new_id = STATE.add_item(ref.get("driveId", item["drive"]), new_path,
                                    content=item["content"])
            STATE.copies[mon] = {"polls": 0, "item": new_id}
            where = "https://evil.example.test/v1.0/monitor/%s" % mon if STATE.foreign_monitor else \
                "http://%s/v1.0/monitor/%s" % (self.headers.get("Host"), mon)
            return self._send(202, {}, headers={"Location": where})
        m = re.fullmatch(r"/v1\.0/drives/([^/]+)/root:/(.+?):/createUploadSession", url.path)
        if m:
            spec = json.loads(body or b"{}")
            STATE.counter += 1
            sid = "sess%d" % STATE.counter
            STATE.sessions[sid] = {"path": unquote(m.group(2)), "drive": m.group(1), "buf": bytearray(),
                                   "total": None, "name": spec.get("item", {}).get("name")}
            where = "https://evil.example.test/upload/%s" % sid if STATE.foreign_upload else \
                "http://%s/v1.0/upload-session/%s" % (self.headers.get("Host"), sid)
            return self._send(200, {"uploadUrl": where, "expirationDateTime": "2026-12-31T00:00:00Z"})
        m = re.fullmatch(r"/v1\.0/sites/([^/]+)/lists/([^/]+)/items", url.path)
        if m and m.group(2) in STATE.lists:
            lst = STATE.lists[m.group(2)]
            spec = json.loads(body or b"{}")
            STATE.counter += 1
            iid = str(STATE.counter)
            lst["items"][iid] = {"id": iid, "fields": {"Title": "", **spec.get("fields", {})}}
            return self._send(201, {"id": iid, "webUrl": "https://contoso.sharepoint.com/sites/lab-site/Lists/x/" + iid,
                                    "createdDateTime": "2026-11-27T01:01:14Z"})
        return self._err(404, "itemNotFound", "no route for POST " + url.path)

    def do_PATCH(self):
        url = urlparse(self.path)
        body = json.loads(self._body() or b"{}")
        if not self._auth_ok():
            return
        m = re.fullmatch(r"/v1\.0/drives/([^/]+)/items/([^/]+)", url.path)
        if m:
            item = STATE.items.get(m.group(2))
            if item is None:
                return self._err(404, "itemNotFound", "The resource could not be found.")
            parent_id = (body.get("parentReference") or {}).get("id")
            parent_path = ""
            if parent_id and not parent_id.startswith("root-"):
                parent = STATE.items.get(parent_id)
                if parent is None:
                    return self._err(404, "itemNotFound", "destination not found")
                parent_path = parent["path"]
            name = body.get("name", item["name"])
            if STATE.find(item["drive"], (parent_path + "/" + name) if parent_path else name):
                return self._err(409, "nameAlreadyExists", "The specified object already exists.")
            item["path"] = (parent_path + "/" + name) if parent_path else name
            item["name"] = name
            return self._send(200, STATE.item_json(item))
        m = re.fullmatch(r"/v1\.0/sites/([^/]+)/lists/([^/]+)/items/([^/]+)/fields", url.path)
        if m and m.group(2) in STATE.lists:
            lst = STATE.lists[m.group(2)]
            row = lst["items"].get(m.group(3))
            if row is None:
                return self._err(404, "itemNotFound", "The resource could not be found.")
            row["fields"].update(body)
            return self._send(200, dict(row["fields"], id=row["id"]))
        m = GROUP_RE.fullmatch(unquote(url.path))
        if not m or not m.group(1) or m.group(2):
            return self._err(404, "Request_ResourceNotFound", "not a group")
        g = STATE.groups.get(m.group(1))
        if g is None:
            return self._err(404, "Request_ResourceNotFound", "group not found")
        g["visibility"] = body.get("visibility", g["visibility"])
        return self._send(204)

    def _groups_get(self, path, url):
        if path == "/v1.0/groups":
            if STATE.list_404 > 0:
                STATE.list_404 -= 1
                return self._err(404, "Directory_ObjectNotFound", "Unable to read the company information from the directory.")
            if self.headers.get("ConsistencyLevel") != "eventual":
                return self._err(400, "Request_UnsupportedQuery", "advanced query needs ConsistencyLevel: eventual")
            return self._send(200, {"value": [_group_json(g) for g in STATE.groups.values()]})
        m = GROUP_RE.fullmatch(path)
        if not m or not m.group(1):
            return self._err(404, "Request_ResourceNotFound", "not a group path")
        g = STATE.groups.get(m.group(1))
        if g is None:
            return self._err(404, "Request_ResourceNotFound", "group not found")
        if g["get_404"] > 0:
            g["get_404"] -= 1
            return self._err(404, "Request_ResourceNotFound", "group not yet replicated")
        tail = m.group(2) or ""
        if tail == "":
            return self._send(200, _group_json(g))
        if tail == "/owners":
            return self._send(200, {"value": [{"id": "u-" + o, "userPrincipalName": o} for o in g["owners"]]})
        if tail == "/members":
            members = [{"id": "m%d" % i, "userType": "Member"} for i in range(2)]
            members += [{"id": "g%d" % i, "userType": "Guest"} for i in range(g["guests"])]
            return self._send(200, {"value": members})
        if tail == "/sites/root":
            if not g["site"]:
                return self._err(404, "itemNotFound", "no site for this group yet")
            return self._send(200, {"id": SITE_ID, "webUrl": "https://contoso.sharepoint.com/sites/" + g["id"][:8]})
        return self._err(404, "Request_ResourceNotFound", "unknown group path")

    def _groups_post(self, path, body):
        m = GROUP_RE.fullmatch(path)
        if not m or m.group(2) != "/owners/$ref":
            return self._err(404, "Request_ResourceNotFound", "unknown group path")
        g = STATE.groups.get(m.group(1))
        if g is None:
            return self._err(404, "Request_ResourceNotFound", "group not found")
        if g["pending"] > 0:
            g["pending"] -= 1
            return self._err(404, "Request_ResourceNotFound", "group not yet replicated")
        upn = json.loads(body or b"{}").get("@odata.id", "").rsplit("/", 1)[-1]
        g["owners"].append(upn)
        return self._send(204)

    def do_PUT(self):
        url = urlparse(self.path)
        body = self._body()
        if not url.path.startswith('/v1.0/upload-session/') and not self._auth_ok():
            return
        m = re.fullmatch(r"/v1\.0/drives/([^/]+)/root:/(.+):/content", url.path)
        if m:
            drive, path = m.group(1), unquote(m.group(2))
            item = STATE.find(drive, path)
            if item is None:
                parent = path.rsplit("/", 1)[0] if "/" in path else ""
                if parent and STATE.find(drive, parent) is None:
                    return self._err(404, "itemNotFound", "parent folder not found")
                iid = STATE.add_item(drive, path, content=body)
                item = STATE.items[iid]
            else:
                item["content"] = body
            return self._send(200, STATE.item_json(item))
        m = re.fullmatch(r"/v1\.0/upload-session/([^/]+)", url.path)
        if m:
            sess = STATE.sessions.get(m.group(1))
            if sess is None:
                return self._err(404, "itemNotFound", "upload session not found")
            if self.headers.get("Authorization"):
                return self._err(400, "invalidRequest", "upload sessions take no bearer token")
            rng = re.fullmatch(r"bytes (\d+)-(\d+)/(\d+)", self.headers.get("Content-Range", ""))
            if not rng:
                return self._err(400, "invalidRange", "bad Content-Range")
            start, end, total = int(rng.group(1)), int(rng.group(2)), int(rng.group(3))
            if STATE.fail_upload_at == start:
                STATE.fail_upload_at = None
                return self._err(500, "generalException", "forced fragment failure")
            if start != len(sess["buf"]) or len(body) != end - start + 1:
                return self._err(416, "invalidRange", "fragment out of order")
            sess["buf"].extend(body)
            sess["total"] = total
            if len(sess["buf"]) < total:
                return self._send(202, {"nextExpectedRanges": ["%d-" % len(sess["buf"])]})
            iid = STATE.add_item(sess["drive"], sess["path"], content=bytes(sess["buf"]))
            del STATE.sessions[m.group(1)]
            return self._send(201, STATE.item_json(STATE.items[iid]))
        return self._err(404, "itemNotFound", "no route for PUT " + url.path)

    def do_DELETE(self):
        url = urlparse(self.path)
        m = re.fullmatch(r"/v1\.0/upload-session/([^/]+)", url.path)
        if m:
            STATE.sessions.pop(m.group(1), None)
            return self._send(204)
        if not self._auth_ok():
            return
        m = re.fullmatch(r"/v1\.0/drives/([^/]+)/root:/(.+?)(?::/permissions/([^/]+))?", url.path)
        if m:
            drive, path, perm_id = m.group(1), unquote(m.group(2)), m.group(3)
            item = STATE.find(drive, path)
            if item is None:
                return self._err(404, "itemNotFound", "The resource could not be found.")
            if perm_id:
                before = len(item["perms"])
                item["perms"] = [p for p in item["perms"] if p["id"] != perm_id]
                if len(item["perms"]) == before:
                    return self._err(404, "itemNotFound", "permission not found")
                return self._send(204)
            STATE.items.pop(item["id"], None)
            return self._send(204)
        return self._err(404, "itemNotFound", "no route for DELETE " + url.path)

    def do_GET(self):
        url = urlparse(self.path)
        if url.path.startswith("/v1.0/monitor/"):  # copy monitors need no bearer token
            return self._monitor(url.path)
        if not self._auth_ok():
            return
        path = unquote(url.path)
        if path.startswith("/v1.0/groups"):
            return self._groups_get(path, url)
        if path == "/v1.0/sites/root":
            return self._send(200, {"id": SITE_ID, "webUrl": "https://contoso.sharepoint.com", "name": "root"})
        if path == "/v1.0/sites/contoso.sharepoint.com:/sites/lab-site":
            return self._send(200, {"id": SITE_ID, "name": "lab-site", "displayName": "SOAR Lab",
                                    "webUrl": "https://contoso.sharepoint.com/sites/lab-site"})
        if path == "/v1.0/sites/" + SITE_ID or path == "/v1.0/sites/" + unquote(SITE_ID):
            return self._send(200, {"id": SITE_ID, "name": "lab-site", "displayName": "SOAR Lab",
                                    "webUrl": "https://contoso.sharepoint.com/sites/lab-site"})
        if path == "/v1.0/sites/%s/drive" % SITE_ID:
            return self._send(200, {"id": DRIVE_ID, "name": "Documents"})
        if path == "/v1.0/drives/%s" % DRIVE_ID or path == "/v1.0/drives/%s" % LIB_DRIVE_ID:
            return self._send(200, {"id": unquote(path.rsplit("/", 1)[1]), "name": "Documents",
                                    "driveType": "documentLibrary", "owner": {"group": {"displayName": "SOAR Lab"}},
                                    "webUrl": "https://contoso.sharepoint.com/sites/lab-site/Shared%20Documents",
                                    "quota": {"total": 1099511627776, "used": 1024}})
        if path == "/v1.0/drives/%s" % USER_DRIVE_ID:
            return self._send(200, {"id": USER_DRIVE_ID, "name": "OneDrive", "driveType": "personal",
                                    "owner": {"user": {"displayName": "Departing User"}},
                                    "webUrl": "https://contoso-my.sharepoint.com/personal/user_example_test"})
        if path == "/v1.0/users/%s/drive" % USER_ID:
            return self._send(200, {"id": USER_DRIVE_ID, "name": "OneDrive", "driveType": "personal",
                                    "webUrl": "https://contoso-my.sharepoint.com/personal/user_example_test"})
        if path == "/v1.0/users/%s/drives" % USER_ID:
            return self._send(200, {"value": [{"id": USER_DRIVE_ID, "name": "OneDrive", "driveType": "personal",
                                               "webUrl": "https://contoso-my.sharepoint.com/personal/user_example_test"}]})
        if path == "/v1.0/sites/%s/drives" % SITE_ID:
            return self._send(200, {"value": [{"id": DRIVE_ID, "name": "Documents"},
                                              {"id": LIB_DRIVE_ID, "name": "Archive"}]})
        if path == "/v1.0/sites/%s/lists" % SITE_ID:
            return self._send(200, {"value": [{"id": "list1", "name": "Documents", "displayName": "Documents",
                                               "list": {"template": "documentLibrary", "hidden": False}}] +
                                    [{"id": lst["id"], "name": lst["name"], "displayName": lst["displayName"],
                                      "list": {"template": "genericList", "hidden": False}}
                                     for lst in STATE.lists.values()]})
        m = re.fullmatch(r"/v1\.0/drives/([^/]+)/root/children", path)
        if m:
            return self._children(url, m.group(1), "")
        m = re.fullmatch(r"/v1\.0/drives/([^/]+)/root:/(.+?):/children", path)
        if m:
            return self._children(url, m.group(1), unquote(m.group(2)))
        m = re.fullmatch(r"/v1\.0/drives/([^/]+)/root", path)
        if m:
            return self._send(200, {"id": STATE.root_id(m.group(1)), "name": "root", "folder": {"childCount": 0}})
        m = re.fullmatch(r"/v1\.0/drives/([^/]+)/items/([^/]+)/versions", path)
        if m:
            item = STATE.items.get(m.group(2))
            if item is None:
                return self._err(404, "itemNotFound", "The resource could not be found.")
            versions = [{"id": "2.0", "lastModifiedDateTime": "2026-11-27T02:00:00Z", "size": len(item["content"]),
                         "lastModifiedBy": {"user": {"displayName": "Lab Admin"}}},
                        {"id": "1.0", "lastModifiedDateTime": "2026-11-27T01:00:00Z", "size": 0,
                         "lastModifiedBy": {"user": {"displayName": "Lab Admin"}}}]
            return self._send(200, {"value": versions})
        m = re.fullmatch(r"/v1\.0/drives/([^/]+)/items/([^/]+)", path)
        if m:
            item = STATE.items.get(m.group(2))
            if item is None:
                return self._err(404, "itemNotFound", "The resource could not be found.")
            return self._send(200, STATE.item_json(item))
        m = re.fullmatch(r"/v1\.0/sites/([^/]+)/lists/([^/]+)/items/([^/]+)", path)
        if m and m.group(2) in STATE.lists:
            row = STATE.lists[m.group(2)]["items"].get(m.group(3))
            if row is None:
                return self._err(404, "itemNotFound", "The resource could not be found.")
            return self._send(200, {"id": row["id"], "webUrl": "https://contoso.sharepoint.com/sites/lab-site/Lists/x/" + row["id"],
                                    "createdDateTime": "2026-11-27T01:01:14Z",
                                    "lastModifiedDateTime": "2026-11-27T01:01:14Z",
                                    "fields": dict(row["fields"], id=row["id"])})
        m = re.fullmatch(r"/v1\.0/drives/([^/]+)/root:/(.+?):/permissions", path)
        if m:
            item = STATE.find(m.group(1), unquote(m.group(2)))
            if item is None:
                return self._err(404, "itemNotFound", "The resource could not be found.")
            return self._send(200, {"value": item["perms"]})
        m = re.fullmatch(r"/v1\.0/drives/([^/]+)/items/([^/]+)/permissions", path)
        if m:
            item = STATE.items.get(m.group(2))
            if item is None:
                return self._err(404, "itemNotFound", "The resource could not be found.")
            return self._send(200, {"value": item["perms"]})
        m = re.fullmatch(r"/v1\.0/drives/([^/]+)/items/([^/]+)/content", path)
        if m:
            item = STATE.items.get(m.group(2))
            if item is None:
                return self._err(404, "itemNotFound", "The resource could not be found.")
            return self._send(200, raw=item["content"])
        m = re.fullmatch(r"/v1\.0/drives/([^/]+)/root:/(.+)", path)
        if m:
            item = STATE.find(m.group(1), unquote(m.group(2)))
            if item is None:
                return self._err(404, "itemNotFound", "The resource could not be found.")
            return self._send(200, STATE.item_json(item))
        return self._err(404, "itemNotFound", "no route for GET " + path)

    def _monitor(self, path):
        mon = STATE.copies.get(path.rsplit("/", 1)[-1])
        if mon is None:
            return self._err(404, "itemNotFound", "unknown monitor")
        mon["polls"] += 1
        if mon["polls"] < 2:
            return self._send(202, {"status": "inProgress", "percentageComplete": 50.0})
        return self._send(200, {"status": "completed", "resourceId": mon["item"]})

    def _children(self, url, drive, folder):
        if folder and STATE.find(drive, folder) is None:
            return self._err(404, "itemNotFound", "The resource could not be found.")
        kids = STATE.children(drive, folder)
        start = int(parse_qs(url.query).get("skip", ["0"])[0])
        page = kids[start:start + PAGE]
        body = {"value": [STATE.item_json(k) for k in page]}
        if start + PAGE < len(kids):
            if STATE.foreign_next_link:
                body["@odata.nextLink"] = "https://evil.example.test/v1.0/steal"
            else:
                body["@odata.nextLink"] = "http://%s%s?skip=%d" % (
                    self.headers.get("Host"), url.path, start + PAGE)
        return self._send(200, body)

    def _auth_ok(self):
        auth = self.headers.get("Authorization", "")
        if STATE.next_status:
            status, STATE.next_status = STATE.next_status, None
            if status == 401:
                return self._err(401, "InvalidAuthenticationToken", "Access token has expired")
            return self._err(status, "generalException", "forced")
        if STATE.next_retry_after is not None:
            ra, STATE.next_retry_after = STATE.next_retry_after, None
            self._send(429, {"error": {"code": "TooManyRequests", "message": "slow down"}},
                       headers={"Retry-After": str(ra)})
            return False
        if not auth.startswith("Bearer tok-"):
            self._err(401, "InvalidAuthenticationToken", "missing token")
            return False
        STATE.graph_calls.append(self.command + " " + self.path)
        return True


def start():
    server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    return server, "http://127.0.0.1:%d" % server.server_address[1]
