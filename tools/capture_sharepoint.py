#!/usr/bin/env python3
"""Capture live responses of the SharePoint connector from a FortiSOAR box.

Runs each operation through the box's installed connector (pyfsr
client.connectors.execute), so the captures are exactly what a playbook gets.
Writes sanitised JSON to fixtures/live/<operation>.json (tenant host, UPNs and
tokens replaced) and a run log to stdout. Never writes secrets anywhere.

Usage:
  capture_sharepoint.py config  --env /path/to/.env.m365   # create/refresh the lab configuration
  capture_sharepoint.py capture --env /path/to/.env.m365   # 2.2.0 capture matrix (legacy)
  capture_sharepoint.py capture-all --env /path/to/.env.m365  # 2.3.0: every op, success and error mocks, cleanup
  capture_sharepoint.py sanitize-check                     # fail if real tenant strings are in fixtures

Env keys read (never printed): M365_TENANT_ID, M365_CLIENT_ID, M365_CLIENT_SECRET,
M365_TEST_USER_UPN, M365_SHAREPOINT_SITE_URL, M365_INTERNAL_DOMAINS. The box alias
defaults to 159 (override with PYFSR_INSTANCE). SHAREPOINT_REAL_STRINGS (env) adds
strings the sanitize-check must refuse.
"""
from __future__ import annotations

import json
import os
import re
import sys
import uuid
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FIXTURES = ROOT / "fixtures" / "live"
CONNECTOR = "microsoft-sharepoint-v2"
CONFIG_NAME = "SharePoint v2 lab (SOAR Lab site)"
# The box install that carries the 4.0 bundle exactly as the repo declares it (see the release notes).
VERSION = os.environ.get("SHAREPOINT_BOX_VERSION", "4.0.1")
FOLDER = "SOC Lab Seed"
PLACEHOLDER_HOST = "contoso"

# Tenant strings come from the local env file, never from this tracked file.
# SHAREPOINT_REAL_STRINGS (comma list, env) names extra strings the sanitise-check must not find.
REAL_STRINGS = [x.strip().lower() for x in os.environ.get("SHAREPOINT_REAL_STRINGS", "").split(",") if x.strip()]


def load_env(path: str) -> dict:
    env = {}
    for line in Path(path).read_text().splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            k, v = line.split("=", 1)
            env[k.strip()] = v.strip()
    return env


def client():
    from pyfsr.instances import InstanceRegistry
    return InstanceRegistry.load().client(os.environ.get("PYFSR_INSTANCE", "159"))


def site_url(env: dict) -> str:
    url = env.get("M365_SHAREPOINT_SITE_URL", "")
    if not url:
        sys.exit("set M365_SHAREPOINT_SITE_URL in the local env file (https://<tenant>.sharepoint.com/sites/<site>)")
    return url


def sanitize(obj, test_upn: str, real_host_labels=()):
    """Replace tenant host, site names and UPNs with neutral placeholders."""
    text = json.dumps(obj, indent=2, default=str)
    for label in real_host_labels:
        text = re.sub(re.escape(label), PLACEHOLDER_HOST, text, flags=re.I)
    text = re.sub(r"(?i)/sites/[a-z0-9_-]+", "/sites/lab-site", text)
    text = re.sub(r"(?i)soar ?lab", "Lab Site", text)
    text = re.sub(r"(?i)[a-z0-9-]+\.sharepoint\.com", PLACEHOLDER_HOST + ".sharepoint.com", text)
    text = re.sub(r"contoso\.sharepoint\.com,[^/\"\s]+", "contoso.sharepoint.com,site-guid,web-guid", text)
    text = re.sub(r"/personal/[^/\"\s]+", "/personal/user_example_test", text)
    text = re.sub(r"b![A-Za-z0-9_-]{8,}", "b!driveFAKE", text)
    text = re.sub(r"(?i)\b[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\b",
                  lambda m: str(uuid.uuid5(uuid.NAMESPACE_URL, m.group(0).lower())), text)
    text = re.sub(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.onmicrosoft\.com", "user@example.test", text)
    if test_upn:
        text = text.replace(test_upn, "user@example.test")
    text = re.sub(r"(?i)(bearer |access_token\"?\s*:\s*\")[^\"\s]+", r"\1<redacted>", text)
    text = re.sub(r"\b\d{1,3}(?:\.\d{1,3}){3}\b", "box.example.com", text)  # appliance addresses
    text = re.sub(r"box\.example\.com:\d+", "box.example.com", text)
    return json.loads(text)


def config_body(env: dict) -> dict:
    return {
        "tenant_id": env["M365_TENANT_ID"],
        "client_id": env["M365_CLIENT_ID"],
        "client_secret": env["M365_CLIENT_SECRET"],
        "site_url": site_url(env),
        "verify_ssl": True,
        "search_region": "NAM",
        "internal_domains": env.get("M365_INTERNAL_DOMAINS", ""),
        "timeout": 60,
    }


def cmd_config(env_path: str):
    env = load_env(env_path)
    c = client()
    # upsert: create the named configuration, or update it in place (idempotent)
    cfg = c.connectors.upsert_configuration(CONNECTOR, config_body(env), name=CONFIG_NAME,
                                            version=VERSION, default=True)
    print("configuration saved:", getattr(cfg, "name", CONFIG_NAME))
    hc = c.connectors.healthcheck(CONNECTOR, version=VERSION, config=CONFIG_NAME)
    print("healthcheck:", getattr(hc, "status", hc))


TRANSPORT_MARKERS = ("HTTPSConnectionPool", "Read timed out", "Connection aborted", "502", "Bad Gateway",
                     "Max retries exceeded", "RemoteDisconnected")


def _run(c, op, params, errors, attempts: int = 5):
    """Run one connector call. Transport failures (box 502s, timeouts) are retried with backoff
    and reported as transport=True, so they never become an error mock."""
    import time
    msg = ""
    for attempt in range(attempts):
        try:
            res = c.connectors.execute(CONNECTOR, op, version=VERSION, config=CONFIG_NAME, params=params)
            data = getattr(res, "data", res)
            return {"ok": True, "data": data}
        except Exception as error:
            msg = str(error)[:500]
            if not any(marker in msg for marker in TRANSPORT_MARKERS):
                errors[op] = msg
                return {"ok": False, "error": msg, "transport": False}
            time.sleep(min(60, 5 * 2 ** attempt))
    errors[op] = "transport: " + msg[:200]
    return {"ok": False, "error": msg, "transport": True}


def cmd_capture(env_path: str):
    env = load_env(env_path)
    test_upn = env.get("M365_TEST_USER_UPN", "")
    SITE_URL = site_url(env)
    SITE = site_url(env)
    labels = [x for x in re.findall(r"https?://([^./]+)\.sharepoint\.com", SITE)]
    c = client()
    FIXTURES.mkdir(parents=True, exist_ok=True)
    rows = []
    errors = {}

    def run(op, params):
        out = _run(c, op, params, errors)
        status = "ok" if out["ok"] else "ERR"
        print(f"{status:4} {op:22} {json.dumps(params)[:90]}")
        if out["ok"]:
            (FIXTURES / f"{op}.json").write_text(
                json.dumps(sanitize(out["data"], test_upn, labels), indent=2) + "\n")
        rows.append((op, out["ok"]))
        return out

    f_report = f"{FOLDER}/quarterly-report.txt"
    f_macro = f"{FOLDER}/macro-invoice-TEST.txt"
    f_export = f"{FOLDER}/customer-export-TEST.csv"
    f_payroll = f"{FOLDER}/payroll-draft-TEST.txt"
    only = set(os.environ.get("CAPTURE_ONLY", "").split(",")) - {""}

    def want(op):
        return not only or op in only

    if not want("health_check") and not only:
        pass
    run("health_check", {})
    run("get_site", {"site_url": SITE_URL})
    run("get_lists", {"site_url": SITE_URL, "limit": 5})
    run("list_folder", {"site_url": SITE_URL, "folder_path": FOLDER})
    run("search_files", {"site_url": SITE_URL, "query": "TEST"})
    run("get_file_metadata", {"site_url": SITE_URL, "file_path": f_report})
    rd = run("read_file_content", {"site_url": SITE_URL, "file_path": f_export})
    att = (rd.get("data") or {}).get("attachment", {}) if rd["ok"] else {}
    if att.get("@id"):
        run("upload_file", {"site_url": SITE_URL, "folder_path": FOLDER,
                            "file_name": "uploaded-by-soar.csv", "attachment_id": att["@id"]})
    run("list_permissions", {"site_url": SITE_URL, "file_path": f_report})
    run("list_permissions", {"site_url": SITE_URL, "file_path": f_payroll})
    org = run("create_sharing_link", {"site_url": SITE_URL, "file_path": f_macro,
                                      "link_type": "view", "scope": "organization"})
    if org["ok"]:
        run("revoke_permission", {"site_url": SITE_URL, "file_path": f_macro,
                                  "permission_id": org["data"]["id"]})
    # drift pair: snapshot, add an anonymous link, snapshot again, diff, then revoke the link
    before = run("sharing_snapshot", {"site_url": SITE_URL, "folder_path": FOLDER, "recursive": True, "max_items": 50})
    anon = run("create_sharing_link", {"site_url": SITE_URL, "file_path": f_export,
                                       "link_type": "view", "scope": "anonymous"})
    after = run("sharing_snapshot", {"site_url": SITE_URL, "folder_path": FOLDER, "recursive": True, "max_items": 50})
    if before["ok"] and after["ok"]:
        run("diff_sharing_snapshot", {"previous": before["data"]["snapshot_b64"], "current": after["data"]["snapshot_b64"]})
    if anon["ok"]:
        run("revoke_permission", {"site_url": SITE_URL, "file_path": f_export,
                                  "permission_id": anon["data"]["id"]})
    if test_upn:
        run("invite_user", {"site_url": SITE_URL, "file_path": f_macro, "email": test_upn, "role": "read"})
    run("audit_sharing", {"site_url": SITE_URL, "folder_path": FOLDER, "recursive": True, "max_items": 50})
    run("delete_file", {"site_url": SITE_URL, "file_path": f"{FOLDER}/uploaded-by-soar.csv"})
    (FIXTURES / "_errors.json").write_text(json.dumps(sanitize(errors, test_upn, labels), indent=2) + "\n")
    print("captured", sum(1 for _, ok in rows if ok), "of", len(rows), "calls")


def cmd_capture_governance(env_path: str):
    """Live captures for the 2.2.0 governance operations.

    Needs seeded test groups (scratch seeder): GOV_COMPLIANT_GROUP (owned, Private, SOAR- name),
    GOV_NOOWNER_GROUP (no owner) and GOV_CREATED_AFTER (ISO time before the seed). add_group_owner
    is captured on the no-owner group, so run this before the governance playbook touches it.
    """
    env = load_env(env_path)
    test_upn = env.get("M365_TEST_USER_UPN", "")
    labels = [x for x in re.findall(r"https?://([^./]+)\.sharepoint\.com", site_url(env))]
    c = client()
    FIXTURES.mkdir(parents=True, exist_ok=True)
    errors = {}
    compliant = os.environ["GOV_COMPLIANT_GROUP"]
    noowner = os.environ["GOV_NOOWNER_GROUP"]
    since = os.environ["GOV_CREATED_AFTER"]

    def run(op, params):
        out = _run(c, op, params, errors)
        print(("ok  " if out["ok"] else "ERR ") + op)
        if out["ok"]:
            (FIXTURES / f"{op}.json").write_text(
                json.dumps(sanitize(out["data"], test_upn, labels), indent=2) + "\n")
        return out

    run("list_recent_sites", {"created_after": since, "limit": 50})
    run("get_site_governance", {"group_id": compliant, "naming_prefix": "SOAR-", "require_label": False})
    run("get_site_governance", {"group_id": noowner, "naming_prefix": "SOAR-", "require_label": False})
    run("add_group_owner", {"group_id": noowner, "owner_upn": test_upn, "attempts": 6})
    run("set_group_visibility", {"group_id": compliant, "visibility": "Private"})
    (FIXTURES / "_errors_governance.json").write_text(json.dumps(sanitize(errors, test_upn, labels), indent=2) + "\n")
    print("captured governance; errors:", len(errors))


def cmd_sanitize_check():
    bad = []
    for path in FIXTURES.rglob("*.json"):
        text = path.read_text()
        for s in REAL_STRINGS:
            if s in text.lower():
                bad.append((str(path), s))
        for host in re.findall(r"([a-z0-9-]+)\.sharepoint\.com", text.lower()):
            if host != PLACEHOLDER_HOST:
                bad.append((str(path), "host " + host))
    for path, s in bad:
        print("LEAK", s, path)
    print("sanitize-check:", "FAIL" if bad else "clean")
    return 1 if bad else 0


# --- 2.3.0 capture matrix: every operation, success and error, plus cleanup ----------------

LIST_NAME = "SOC Tracker"
FOLDER_NEW = FOLDER + "/Capture Folder"
ERR_DIR = FIXTURES / "errors"


def _write_error(op: str, msg: str, labels, test_upn: str, source: str = "live") -> None:
    ERR_DIR.mkdir(parents=True, exist_ok=True)
    msg = msg.split("  Connector ::")[0].strip()  # drop the platform wrapper suffix
    body = {"op": op, "source": source, "error": sanitize(msg, test_upn, labels)}
    (ERR_DIR / (op + ".json")).write_text(json.dumps(body, indent=2) + "\n")


def _big_attachment(c, megabytes: float = 1.5) -> str:
    """Create a random FortiSOAR attachment of about the given size (for the chunked upload)."""
    import tempfile
    data = os.urandom(int(megabytes * 1024 * 1024))
    with tempfile.NamedTemporaryFile(delete=False, suffix=".bin") as handle:
        handle.write(data)
        path = handle.name
    try:
        rec = c.attachments.create_from_file(path)
    finally:
        os.unlink(path)
    iri = getattr(rec, "iri", None) or getattr(rec, "@id", None)
    if not iri:
        uuid = str(getattr(rec, "id", None) or rec.get("id"))
        iri = "/api/3/attachments/" + uuid
    return iri


def cmd_capture_all(env_path: str):
    """Live captures for all 32 operations (success and error mocks) and cleanup."""
    env = load_env(env_path)
    test_upn = env.get("M365_TEST_USER_UPN", "")
    SITE_URL = site_url(env)
    labels = [x for x in re.findall(r"https?://([^./]+)\.sharepoint\.com", SITE_URL)]
    c = client()
    FIXTURES.mkdir(parents=True, exist_ok=True)
    errors = {}
    ok_ops = set()
    f_report = f"{FOLDER}/quarterly-report.txt"
    f_macro = f"{FOLDER}/macro-invoice-TEST.txt"
    f_export = f"{FOLDER}/customer-export-TEST.csv"
    f_payroll = f"{FOLDER}/payroll-draft-TEST.txt"
    bad_site = "https://contoso.sharepoint.com/sites/no-such-site-for-capture"
    missing_file = FOLDER + "/no-such-file-capture.txt"
    no_group = "00000000-0000-0000-0000-000000000000"

    def run(op, params, expect_error=None):
        """Run one call. Success is written as the op's mock; a failure as its error mock."""
        out = _run(c, op, params, errors)
        if out["ok"]:
            ok_ops.add(op)
            print("ok   ", op)
            (FIXTURES / f"{op}.json").write_text(json.dumps(sanitize(out["data"], test_upn, labels), indent=2) + "\n")
        else:
            print("ERR  ", op, "-", out["error"][:120])
        return out

    def err(op, params):
        """Deliberately bad call: its error text becomes the op's error mock (live)."""
        out = _run(c, op, params, errors)
        if out.get("transport"):
            print("TRANSPORT (no mock written, rerun)", op)
        elif not out["ok"]:
            _write_error(op, out["error"], labels, test_upn)
            print("errmk", op)
        else:
            print("NOERR", op, "(no error mock written)")
        return out

    # --- read-only and existing ops --------------------------------------------------
    run("health_check", {})
    site = run("get_site", {"site_url": SITE_URL})
    run("get_lists", {"site_url": SITE_URL, "limit": 5})
    run("list_folder", {"site_url": SITE_URL, "folder_path": FOLDER})
    run("search_files", {"site_url": SITE_URL, "query": "TEST"})
    run("get_file_metadata", {"site_url": SITE_URL, "file_path": f_report})
    rd = run("read_file_content", {"site_url": SITE_URL, "file_path": f_export})
    att = ((rd.get("data") or {}).get("attachment") or {}) if rd["ok"] else {}
    att_ref = att.get("@id") or ""
    run("list_permissions", {"site_url": SITE_URL, "file_path": f_report})
    run("list_permissions", {"site_url": SITE_URL, "file_path": f_payroll})
    org = run("create_sharing_link", {"site_url": SITE_URL, "file_path": f_macro, "link_type": "view", "scope": "organization"})
    if org["ok"]:
        run("revoke_permission", {"site_url": SITE_URL, "file_path": f_macro, "permission_id": org["data"]["id"]})
    before = run("sharing_snapshot", {"site_url": SITE_URL, "folder_path": FOLDER, "recursive": True, "max_items": 50})
    anon = run("create_sharing_link", {"site_url": SITE_URL, "file_path": f_export, "link_type": "view", "scope": "anonymous"})
    after = run("sharing_snapshot", {"site_url": SITE_URL, "folder_path": FOLDER, "recursive": True, "max_items": 50})
    if before["ok"] and after["ok"]:
        run("diff_sharing_snapshot", {"previous": before["data"]["snapshot_b64"],
                                      "current": after["data"]["snapshot_b64"]})
    if anon["ok"]:
        run("revoke_permission", {"site_url": SITE_URL, "file_path": f_export, "permission_id": anon["data"]["id"]})
    if test_upn:
        run("invite_user", {"site_url": SITE_URL, "file_path": f_macro, "email": test_upn, "role": "read"})
    run("audit_sharing", {"site_url": SITE_URL, "folder_path": FOLDER, "recursive": True, "max_items": 50})

    # --- files: upload, folders, move, copy, versions, chunked upload -----------------------
    up = run("upload_file", {"site_url": SITE_URL, "folder_path": FOLDER, "file_name": "uploaded-by-soar.csv",
                             "attachment_id": att_ref}) if att_ref else {"ok": False}
    run("create_folder", {"site_url": SITE_URL, "folder_path": FOLDER, "folder_name": "Capture Folder"})
    run("move_item", {"site_url": SITE_URL, "file_path": f"{FOLDER}/uploaded-by-soar.csv",
                      "destination_folder_path": FOLDER_NEW})
    run("copy_item", {"site_url": SITE_URL, "file_path": f"{FOLDER_NEW}/uploaded-by-soar.csv",
                      "destination_folder_path": FOLDER_NEW, "new_name": "copy-by-soar.csv", "wait": True})
    if att_ref:  # a second upload of the same name creates a new version
        run("upload_file", {"site_url": SITE_URL, "folder_path": FOLDER_NEW, "file_name": "uploaded-by-soar.csv",
                            "attachment_id": att_ref})
    versions = run("list_versions", {"site_url": SITE_URL, "file_path": f"{FOLDER_NEW}/uploaded-by-soar.csv"})
    # restore an older version of the test file (the replaced current version stays in the history)
    older = [v["id"] for v in (versions.get("data") or {}).get("items", [])][1:2] if versions["ok"] else []
    if older:
        run("restore_version", {"site_url": SITE_URL, "file_path": f"{FOLDER_NEW}/uploaded-by-soar.csv",
                                "version_id": older[0]})

    # --- drives: the same operations address a library, a user's OneDrive or a drive id ----
    run("list_drives", {"site_url": SITE_URL})
    run("list_drives", {"user_id": test_upn}) if test_upn else None
    lib = run("get_drive", {"site_url": SITE_URL, "library": "Documents"})
    run("get_drive", {"drive_id": (lib.get("data") or {}).get("id", "")}) if lib["ok"] else None
    if test_upn:
        run("get_drive", {"user_id": test_upn})
        run("list_folder", {"user_id": test_upn})
        # cross-drive copy: the lab file goes to the test user's OneDrive root, then is removed again
        run("copy_item", {"site_url": SITE_URL, "file_path": f"{FOLDER_NEW}/uploaded-by-soar.csv",
                          "dst_user_id": test_upn, "destination_folder_path": "",
                          "new_name": "cross-drive-by-soar.csv"})
        run("delete_file", {"user_id": test_upn, "file_path": "cross-drive-by-soar.csv"})
    big = None
    try:
        big = _big_attachment(c)
    except Exception as error:  # attachment API unavailable on this box: report, do not fake
        print("big attachment not created:", str(error)[:160])
    if big:
        run("upload_file_large", {"site_url": SITE_URL, "folder_path": FOLDER_NEW, "file_name": "large-by-soar.bin",
                                  "attachment_id": big, "chunk_size_kb": 320})

    # --- lists -------------------------------------------------------------------------
    # The app cannot create SharePoint lists (POST /sites/{id}/lists: accessDenied with
    # Sites.ReadWrite.All), so the live proof reads items of the Documents library list.
    # create_list_item and update_list_item need a writable list: see BLOCKED_LIVE.
    sid = (site.get("data") or {}).get("id") if site.get("ok") else None
    if sid:
        lists = c.connectors.execute(CONNECTOR, "execute_api_request", version=VERSION, config=CONFIG_NAME,
                                     params={"method": "GET", "endpoint": "/sites/%s/lists" % sid,
                                             "query_params": json.dumps({"$select": "id,displayName"})})
        docs = [x for x in (getattr(lists, "data", lists) or {}).get("body", {}).get("value", [])
                if x.get("displayName") == "Documents"]
        if docs:
            items = c.connectors.execute(CONNECTOR, "execute_api_request", version=VERSION, config=CONFIG_NAME,
                                         params={"method": "GET",
                                                 "endpoint": "/sites/%s/lists/%s/items" % (sid, docs[0]["id"]),
                                                 "query_params": json.dumps({"$top": "1"})})
            rows = (getattr(items, "data", items) or {}).get("body", {}).get("value", [])
            if rows:
                run("get_list_item", {"site_url": SITE_URL, "list_name": "Documents", "item_id": rows[0]["id"]})
        run("execute_api_request", {"method": "GET", "endpoint": "/sites/%s/lists" % sid,
                                    "query_params": json.dumps({"$select": "id,displayName"})})
    else:
        print("no site id; list operations skipped")

    # --- deliberate errors (error mocks) -----------------------------------------------
    err("get_site", {"site_url": bad_site})
    err("get_lists", {"site_url": bad_site})
    err("list_folder", {"site_url": SITE_URL, "folder_path": "No Such Folder"})
    err("search_files", {"site_url": SITE_URL, "query": ""})
    err("get_file_metadata", {"site_url": SITE_URL, "file_path": missing_file})
    err("read_file_content", {"site_url": SITE_URL, "file_path": missing_file})
    err("upload_file", {"site_url": SITE_URL, "folder_path": "No Such Folder", "file_name": "x.txt",
                         "attachment_id": "0"})
    err("delete_file", {"site_url": SITE_URL, "file_path": missing_file})
    err("list_permissions", {"site_url": SITE_URL, "file_path": missing_file})
    err("create_sharing_link", {"site_url": SITE_URL, "file_path": missing_file})
    err("revoke_permission", {"site_url": SITE_URL, "file_path": f_report, "permission_id": "no-such-permission"})
    err("invite_user", {"site_url": SITE_URL, "file_path": missing_file, "email": "nobody@example.test"})
    err("sharing_snapshot", {"site_url": SITE_URL, "folder_path": "No Such Folder"})
    err("diff_sharing_snapshot", {"previous": "not json", "current": "{}"})
    err("list_recent_sites", {"created_after": "not a date"})
    err("get_site_governance", {"group_id": no_group, "naming_prefix": "SOAR-", "require_label": False})
    err("add_group_owner", {"group_id": no_group, "owner_upn": test_upn or "nobody@example.test", "attempts": 1})
    err("set_group_visibility", {"group_id": no_group, "visibility": "Private"})
    err("audit_sharing", {"site_url": SITE_URL, "folder_path": "No Such Folder"})
    err("create_folder", {"site_url": SITE_URL, "folder_path": "No Such Folder", "folder_name": "x"})
    err("move_item", {"site_url": SITE_URL, "file_path": missing_file, "destination_folder_path": ""})
    err("copy_item", {"site_url": SITE_URL, "file_path": missing_file})
    err("list_versions", {"site_url": SITE_URL, "file_path": missing_file})
    err("get_list_item", {"site_url": SITE_URL, "list_name": "No Such List", "item_id": "1"})
    # create_list_item: no live error mock (blocked, see tests/test_operation_coverage.py)
    # err("create_list_item", {"site_url": SITE_URL, "list_name": "No Such List", "fields": "{\"Title\": \"probe\"}"})
    err("update_list_item", {"site_url": SITE_URL, "list_name": "Documents", "item_id": "999999",
                             "fields": "{\"Title\": \"probe\"}"})
    err("upload_file_large", {"site_url": SITE_URL, "file_name": "x.bin", "attachment_id": "0", "chunk_size_kb": 100})
    err("execute_api_request", {"method": "GET", "endpoint": "https://evil.example.test/steal"})
    err("list_drives", {"user_id": "no-such-user-capture@example.test"})
    err("get_drive", {"drive_id": "b!no-such-drive-capture"})
    err("restore_version", {"site_url": SITE_URL, "file_path": f"{FOLDER}/quarterly-report.txt",
                            "version_id": "no-such-version"})

    # --- cleanup: the test folder (test data only) -----------------------------
    run("delete_file", {"site_url": SITE_URL, "file_path": FOLDER_NEW})
    (FIXTURES / "_errors.json").unlink(missing_ok=True)
    (FIXTURES / "_errors_governance.json").unlink(missing_ok=True)
    print("success mocks written:", len(ok_ops))
    print("error mocks written:", len(list(ERR_DIR.glob("*.json"))))


if __name__ == "__main__":
    args = sys.argv[1:]
    if not args:
        print(__doc__)
        sys.exit(2)
    cmd = args[0]
    if cmd == "capture-all":
        sys.exit(cmd_capture_all(args[args.index("--env") + 1]) or 0)
    if cmd == "capture-governance":
        sys.exit(cmd_capture_governance(args[args.index("--env") + 1]) or 0)
    env_path = args[args.index("--env") + 1] if "--env" in args else ""
    if cmd == "config":
        cmd_config(env_path)
    elif cmd == "capture":
        cmd_capture(env_path)
    elif cmd == "sanitize-check":
        sys.exit(cmd_sanitize_check())
    else:
        print(__doc__)
        sys.exit(2)
