#!/usr/bin/env python3
"""Run every microsoft-sharepoint-v2 operation live on a FortiSOAR box at the installed version.

Each operation goes through pyfsr client.connectors.execute(version=<installed>), so the result is what a
playbook gets. Scratch state lives under one folder, one list and one group that this run creates and
deletes again (names carry a random tag). The only user touched is the scratch user alicia, and only for
the invite and owner ops. Nothing outside those objects is modified.

Outputs:
  docs/live-record.json                 tracked: op, version, status, ref (no tenant data, no timestamps)
  scratch/live-record-sharepoint.json   local only: same rows plus timestamps and failure detail
  fixtures/live/errors/status/<op>.json error mocks per HTTP class (401/403/404/429); live or synthetic

Usage:
  live_sweep.py sweep --env /path/to/.env.m365     # every op, then the error-class probes, then cleanup

The client is created once per process (one InstanceRegistry client). Never replace=True.
"""
from __future__ import annotations

import argparse
import base64
import json
import os
import re
import sys
import tempfile
import time
import uuid
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
CONN = "microsoft-sharepoint-v2"
CONFIG = "SharePoint v2 lab (SOAR Lab site)"
VERSION = os.environ.get("SHAREPOINT_BOX_VERSION", "4.0.3")
SCRATCH_DIR = ROOT.parents[1] / "Miscellaneous" / "fortisoar" / "scratch"
RECORD = ROOT / "docs" / "live-record.json"
ERR_DIR = ROOT / "fixtures" / "live" / "errors" / "status"
SWEEP_REF = "sweep-1"

_CLIENT = None
ROWS: list[dict] = []      # tracked-shape rows (op, version, status, ref) + local-only detail
ERRORS: dict[str, dict] = {}


class OpFailed(Exception):
    pass


def load_env(path: str) -> dict:
    env = {}
    for line in Path(path).read_text().splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            k, v = line.split("=", 1)
            env[k.strip()] = v.strip()
    return env


def client():
    """One client per process."""
    global _CLIENT
    if _CLIENT is None:
        from pyfsr.instances import InstanceRegistry
        _CLIENT = InstanceRegistry.load().client(os.environ.get("PYFSR_INSTANCE", "159"))
        _CLIENT.timeout = 300
    return _CLIENT


def op(name: str, params: dict) -> dict:
    res = client().connectors.execute(CONN, name, version=VERSION, config=CONFIG, params=params)
    if not res.ok:
        raise OpFailed(str(res.message or res.data or "failed")[:500])
    return res.data or {}


def run(name: str, params: dict):
    """Run one op, record the row, never stop the sweep."""
    try:
        data = op(name, params)
        ROWS.append({"op": name, "version": VERSION, "status": "pass", "ref": SWEEP_REF, "detail": ""})
        return data
    except Exception as error:  # every failure is a row, not a stop
        ROWS.append({"op": name, "version": VERSION, "status": "fail", "ref": SWEEP_REF,
                     "detail": re.sub(r"\s+", " ", str(error))[:300]})
        return None


def expect_error(name: str, params: dict) -> None:
    """Probe the error class of an op with a target that does not exist. Records the live message."""
    try:
        op(name, params)
        text, status = "", "no-error"
    except Exception as error:
        text = re.sub(r"\s+", " ", str(error))[:400]
        m = re.search(r"Graph (\d{3})", text) or re.search(r"\b(401|403|404|429)\b", text)
        status = m.group(1) if m else "other"
    ERRORS.setdefault(name, {})[status] = {"source": "live", "error": text, "probe": "live"}
    ROWS.append({"op": name, "version": VERSION, "status": "error-probe-" + status, "ref": SWEEP_REF,
                 "detail": text[:200]})


def attach(text: str) -> str:
    with tempfile.NamedTemporaryFile(delete=False, suffix=".txt", mode="w") as handle:
        handle.write(text)
        path = handle.name
    try:
        rec = client().attachments.create_from_file(path)
    finally:
        os.unlink(path)
    iri = getattr(rec, "iri", None) or getattr(rec, "@id", None)
    if not iri:
        iri = "/api/3/attachments/" + str(getattr(rec, "id", None) or rec.get("id"))
    return iri


def graph(method: str, endpoint: str, payload=None) -> dict:
    """execute_api_request as the connector's own auth. Returns the Graph body or {}."""
    params = {"method": method, "endpoint": endpoint}
    if payload is not None:
        params["payload"] = payload
    data = op("execute_api_request", params)
    if not data.get("ok"):
        raise OpFailed("graph %s %s -> %s" % (method, endpoint.split("/")[1], data.get("status_code")))
    return data.get("body") or {}


def sweep(env: dict) -> None:
    site = env["M365_SHAREPOINT_SITE_URL"]
    users = [u.strip() for u in env.get("M365_TEST_USERS", "").split(",") if u.strip()]
    alicia = next(u for u in users if u.lower().startswith("alicia@"))
    S = {"site_url": site}
    tag = uuid.uuid4().hex[:6]
    root = "SOCScratch-sp-" + tag
    listname = "SOCScratch-sp-list-" + tag
    cleanup = []  # (kind, value)

    # --- read-only ----------------------------------------------------------------------------
    run("health_check", {})
    site_info = run("get_site", S) or {}
    site_id = site_info.get("id")
    run("get_lists", dict(S, limit=50))
    run("list_site_libraries", S)
    run("list_drives", S)
    run("get_drive", S)
    run("list_recent_sites", {"created_after": "2020-01-01T00:00:00Z", "limit": 5})

    # --- scratch folder and files -------------------------------------------------------------
    made = run("create_folder", dict(S, folder_name=root)) or {}
    folder = made.get("path") or root
    cleanup.append(("file", folder))
    dst = run("create_folder", dict(S, folder_name=root + "-dst")) or {}
    dst_folder = dst.get("path") or root + "-dst"
    cleanup.append(("file", dst_folder))
    run("create_folder", dict(S, folder_path=folder, folder_name="sub"))

    up = run("upload_file", dict(S, folder_path=folder, file_name="a.txt", attachment_id=attach("alpha\n")))
    file_a = (up or {}).get("path") or folder + "/a.txt"
    run("upload_file", dict(S, folder_path=folder, file_name="a.txt", attachment_id=attach("alpha v2\n")))
    file_b = (run("upload_file", dict(S, folder_path=folder, file_name="b.txt", attachment_id=attach("b\n"))) or {}).get("path") or folder + "/b.txt"
    file_c = (run("upload_file", dict(S, folder_path=folder, file_name="c.txt", attachment_id=attach("c\n"))) or {}).get("path") or folder + "/c.txt"
    run("upload_file_large", dict(S, folder_path=folder, file_name="large.txt", attachment_id=attach("L" * 400000),
                                  chunk_size_kb=320))

    run("list_folder", dict(S, folder_path=folder, limit=50))
    run("get_file_metadata", dict(S, file_path=file_a))
    run("read_file_content", dict(S, file_path=file_a))
    run("search_files", dict(S, query="socscratch", limit=10))

    # --- sharing ------------------------------------------------------------------------------
    run("list_permissions", dict(S, file_path=file_a))
    link = run("create_sharing_link", dict(S, file_path=file_a, link_type="view", scope="organization")) or {}
    snap_before = run("sharing_snapshot", dict(S, folder_path=folder, recursive=True, max_items=100)) or {}
    run("invite_user", dict(S, file_path=file_a, email=alicia, role="read", send_invitation=False))
    snap_after = run("sharing_snapshot", dict(S, folder_path=folder, recursive=True, max_items=100)) or {}
    if snap_before and snap_after:
        run("diff_sharing_snapshot", {"previous": snap_before["snapshot_b64"],
                                      "current": snap_after["snapshot_b64"]})
    run("audit_sharing", dict(S, folder_path=folder, recursive=True, max_items=50))
    perm_id = link.get("id")
    if perm_id:
        run("revoke_permission", dict(S, file_path=file_a, permission_id=perm_id))

    # --- move, copy, delete, versions ----------------------------------------------------------
    run("move_item", dict(S, file_path=file_b, destination_folder_path=dst_folder, new_name="b-moved.txt"))
    run("copy_item", dict(S, file_path=file_a, destination_folder_path=dst_folder, new_name="a-copy.txt", wait=True))
    run("delete_file", dict(S, file_path=file_c))
    versions = run("list_versions", dict(S, file_path=file_a)) or {}
    rows = sorted(versions.get("items") or [], key=lambda v: v.get("lastModifiedDateTime") or "")
    if len(rows) >= 2:
        run("restore_version", dict(S, file_path=file_a, version_id=rows[0]["id"]))
    else:
        ROWS.append({"op": "restore_version", "version": VERSION, "status": "fail", "ref": SWEEP_REF,
                     "detail": "fewer than two versions on the scratch file"})

    # --- lists (scratch list created through the connector's own execute_api_request) ----------
    lst = None
    if site_id:
        try:
            lst = graph("POST", "/sites/%s/lists" % site_id,
                        {"displayName": listname, "list": {"template": "genericList"}})
            ROWS.append({"op": "execute_api_request", "version": VERSION, "status": "pass",
                         "ref": SWEEP_REF, "detail": "scratch list POST"})
            cleanup.append(("list", (site_id, lst.get("id"))))
        except Exception as error:
            ROWS.append({"op": "execute_api_request", "version": VERSION, "status": "fail", "ref": SWEEP_REF,
                         "detail": "scratch list POST: " + str(error)[:200]})
    time.sleep(5)  # the new list is visible to the list resolver after a short replication lag
    item = run("create_list_item", dict(S, list_name=listname, fields={"Title": "sweep item " + tag})) or {}
    item_id = item.get("id")
    if item_id:
        run("get_list_item", dict(S, list_name=listname, item_id=item_id))
        run("update_list_item", dict(S, list_name=listname, item_id=item_id, fields={"Title": "sweep updated"}))

    # --- groups (scratch M365 group created through execute_api_request) ----------------------
    grp = None
    try:
        grp = graph("POST", "/groups", {"displayName": "SOCScratch-sp-grp-" + tag, "mailEnabled": True,
                                        "mailNickname": "socscspgrp" + tag, "securityEnabled": False,
                                        "groupTypes": ["Unified"]})
        ROWS.append({"op": "execute_api_request", "version": VERSION, "status": "pass", "ref": SWEEP_REF,
                     "detail": "scratch group POST"})
        cleanup.append(("group", grp.get("id")))
    except Exception as error:
        ROWS.append({"op": "execute_api_request", "version": VERSION, "status": "fail", "ref": SWEEP_REF,
                     "detail": "scratch group POST: " + str(error)[:200]})
    if grp and grp.get("id"):
        gid = grp["id"]
        time.sleep(20)  # group provisioning is asynchronous
        run("get_site_governance", {"group_id": gid, "naming_prefix": "SOCScratch-", "require_label": False})
        run("add_group_owner", {"group_id": gid, "owner_upn": alicia, "attempts": 10})
        run("set_group_visibility", {"group_id": gid, "visibility": "Public"})
        run("set_group_visibility", {"group_id": gid, "visibility": "Private"})

    # --- generic Graph pass-through, success and a Graph 404 returned as data -----------------
    if site_id:
        run("execute_api_request", {"method": "GET", "endpoint": "/sites/" + site_id})
        run("execute_api_request", {"method": "GET", "endpoint": "/sites/%s/lists/no-such-list-0" % site_id})

    # --- error-class probes (same run, real missing targets) -----------------------------------
    probe_errors(site, folder, file_a, dst_folder, alicia, site_id, listname)

    # --- cleanup: only objects this run created ------------------------------------------------
    for kind, value in reversed(cleanup):
        try:
            if kind == "file":
                op("delete_file", dict(S, file_path=value))
            elif kind == "list" and value[1]:
                graph("DELETE", "/sites/%s/lists/%s" % value)
            elif kind == "group" and value:
                graph("DELETE", "/groups/" + value)
        except Exception as error:
            print("cleanup failed:", kind, str(error)[:120])


def probe_errors(site, folder, file_a, dst_folder, alicia, site_id, listname) -> None:
    S = {"site_url": site}
    missing = folder + "/no-such-file-0.txt"
    expect_error("get_site", {"site_url": site + "-no-such-site-0"})
    expect_error("list_site_libraries", {"site_url": site + "-no-such-site-0"})
    expect_error("list_drives", {"site_url": site + "-no-such-site-0"})
    expect_error("get_drive", dict(S, library="no-such-library-0"))
    expect_error("list_folder", dict(S, folder_path="no-such-folder-0"))
    expect_error("get_file_metadata", dict(S, file_path=missing))
    expect_error("read_file_content", dict(S, file_path=missing))
    expect_error("upload_file", dict(S, folder_path="no-such-folder-0", file_name="x.txt",
                                     attachment_id=attach("x")))
    expect_error("delete_file", dict(S, file_path=missing))
    expect_error("list_permissions", dict(S, file_path=missing))
    expect_error("create_sharing_link", dict(S, file_path=missing, link_type="view", scope="organization"))
    expect_error("revoke_permission", dict(S, file_path=file_a, permission_id="no-such-permission-0"))
    expect_error("invite_user", dict(S, file_path=missing, email=alicia, role="read", send_invitation=False))
    expect_error("sharing_snapshot", dict(S, folder_path="no-such-folder-0", recursive=True, max_items=10))
    expect_error("audit_sharing", dict(S, folder_path="no-such-folder-0", recursive=True, max_items=10))
    expect_error("create_folder", dict(S, folder_path="no-such-folder-0", folder_name="x"))
    expect_error("move_item", dict(S, file_path=missing, destination_folder_path=dst_folder, new_name="m.txt"))
    expect_error("copy_item", dict(S, file_path=missing, destination_folder_path=dst_folder, new_name="c.txt",
                                   wait=True))
    expect_error("list_versions", dict(S, file_path=missing))
    expect_error("restore_version", dict(S, file_path=file_a, version_id="no-such-version-0"))
    expect_error("upload_file_large", dict(S, folder_path="no-such-folder-0", file_name="x.bin",
                                           attachment_id=attach("x"), chunk_size_kb=320))
    expect_error("search_files", dict(S, query="socscratch", drive_id="no-such-drive-0"))
    expect_error("get_lists", {"site_url": site + "-no-such-site-0", "limit": 5})
    expect_error("get_list_item", dict(S, list_name=listname, item_id="999999"))
    expect_error("update_list_item", dict(S, list_name=listname, item_id="999999", fields={"Title": "x"}))
    expect_error("create_list_item", dict(S, list_name="no-such-list-0", fields={"Title": "x"}))
    expect_error("get_site_governance", {"group_id": "00000000-0000-0000-0000-000000000000",
                                         "naming_prefix": "SOCScratch-", "require_label": False})
    expect_error("add_group_owner", {"group_id": "00000000-0000-0000-0000-000000000000",
                                     "owner_upn": alicia, "attempts": 1})
    expect_error("set_group_visibility", {"group_id": "00000000-0000-0000-0000-000000000000",
                                          "visibility": "Private"})
    expect_error("list_recent_sites", {"created_after": "not-a-date", "limit": 5})
    expect_error("diff_sharing_snapshot", {"previous": "%%%", "current": "%%%"})
    expect_error("execute_api_request", {"method": "GET", "endpoint": "/no-such-graph-path-0"})


def write_outputs(full: bool = True) -> None:
    ops = [o["operation"] for o in json.loads((ROOT / "info.json").read_text())["operations"]]
    # tracked record: op, version, status, ref. A later pass for the same op replaces the earlier row.
    tracked = {}
    for row in ROWS:
        if row["status"] == "pass" or row["op"] not in tracked:
            tracked[row["op"]] = {k: row[k] for k in ("op", "version", "status", "ref")}
    RECORD.parent.mkdir(exist_ok=True)
    old = json.loads(RECORD.read_text()) if RECORD.exists() else {}
    record = {"connector": CONN, "version": VERSION, "ops_total": len(ops),
              "ops": [tracked[o] for o in ops if o in tracked],
              "branches": old.get("branches", [])}
    RECORD.write_text(json.dumps(record, indent=2) + "\n")
    SCRATCH_DIR.mkdir(exist_ok=True)
    local = SCRATCH_DIR / "live-record-sharepoint.json"
    stamp = time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime())
    prev = json.loads(local.read_text()) if local.exists() else {"runs": []}
    prev["runs"].append({"stamp": stamp, "rows": ROWS, "errors": ERRORS})
    local.write_text(json.dumps(prev, indent=2) + "\n")


def write_error_mocks() -> None:
    ERR_DIR.mkdir(parents=True, exist_ok=True)
    synthetic_text = {
        "401": "Graph 401 InvalidAuthenticationToken: Access token is empty or invalid.",
        "403": "Graph 403 accessDenied: Access denied.",
        "404": "Graph 404 itemNotFound: The resource could not be found.",
        "429": "Graph 429 TooManyRequests: Too many requests. Retry after the Retry-After delay.",
    }
    ops = [o["operation"] for o in json.loads((ROOT / "info.json").read_text())["operations"]]
    for name in ops:  # every op gets a file; ops without a live probe are synthetic for every class
        classes = ERRORS.get(name, {})
        out = {"op": name, "version": VERSION, "classes": {}}
        for status, row in classes.items():
            if status in ("401", "403", "404", "429") and row.get("error"):
                out["classes"][status] = {"source": "live", "error": row["error"]}
        for status in ("401", "403", "404", "429"):
            if status not in out["classes"]:
                out["classes"][status] = {"source": "synthetic", "error": synthetic_text[status],
                                          "basis": "not produced live by this tenant in this run"}
        (ERR_DIR / (name + ".json")).write_text(json.dumps(out, indent=2) + "\n")


def main(argv: list[str]) -> int:
    p = argparse.ArgumentParser()
    p.add_argument("cmd", choices=["sweep"])
    p.add_argument("--env", required=True)
    args = p.parse_args(argv)
    env = load_env(args.env)
    sweep(env)
    write_outputs(full=True)
    write_error_mocks()
    failed = [r for r in ROWS if r["status"] == "fail"]
    print("rows:", len(ROWS), "pass:", sum(r["status"] == "pass" for r in ROWS), "fail:", len(failed))
    for r in failed:
        print("  FAIL", r["op"], r["detail"][:160])
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
