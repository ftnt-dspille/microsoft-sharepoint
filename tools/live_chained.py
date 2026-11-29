#!/usr/bin/env python3
"""Positive paths of the operations whose inputs come from earlier outputs, live on one box.

live.yaml cannot chain outputs, so these three run here, on the scratch root that `make seed` wrote to
scratch/seed.json:
  restore_version      version id read from list_versions
  revoke_permission    permission id read from create_sharing_link
  diff_sharing_snapshot  two sharing_snapshot outputs taken around a new link

Usage (through make):
    make chained INSTANCE=<pyfsr-alias> LIVE_ENV=<envrun file>

Exit status is 1 when any step fails. Nothing is written to docs/live-record.json; the harness owns it.
"""
from __future__ import annotations

import json
import os
import sys
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
SEED = REPO / "scratch" / "seed.json"
CONN = "microsoft-sharepoint-v2"
CONFIG = "SharePoint v2 lab (SOAR Lab site)"


def main(argv: list[str]) -> int:
    instance = os.environ.get("PYFSR_INSTANCE", "")
    if argv[:1] == ["--instance"] and len(argv) > 1:
        instance = argv[1]
    if not instance:
        print("usage: live_chained.py --instance <alias> (after make seed)", file=sys.stderr)
        return 2
    if not SEED.is_file():
        print("no", SEED, "- run make seed first", file=sys.stderr)
        return 2
    seed = json.loads(SEED.read_text())
    from pyfsr.instances import InstanceRegistry
    client = InstanceRegistry.load().client(instance)
    client.timeout = 300
    version = client.connectors.resolve_version(CONN)
    site, root = seed["site_url"], seed["root"]
    file_path = root + "/chain.txt"
    results: list[tuple[str, bool, str]] = []

    def op(name: str, params: dict):
        out = client.connectors.execute(CONN, name, version=version, config=CONFIG, params=params)
        if not getattr(out, "ok", True):
            raise RuntimeError(str(getattr(out, "message", "") or out)[:300])
        return getattr(out, "data", out) or {}

    def step(label: str, fn):
        try:
            value = fn()
            results.append((label, True, ""))
            return value
        except Exception as error:  # report and keep going
            results.append((label, False, str(error)[:200]))
            return None

    step("upload chain.txt v1", lambda: op("upload_file", {"site_url": site, "folder_path": root,
                                                          "file_name": "chain.txt",
                                                          "attachment_id": seed["att_alpha"]}))
    step("upload chain.txt v2", lambda: op("upload_file", {"site_url": site, "folder_path": root,
                                                          "file_name": "chain.txt",
                                                          "attachment_id": seed["att_alpha_v2"]}))
    versions = step("list_versions", lambda: op("list_versions", {"site_url": site, "file_path": file_path})) or {}
    rows = sorted(versions.get("items") or [], key=lambda v: v.get("lastModifiedDateTime") or "")
    if len(rows) >= 2:
        step("restore_version (oldest)", lambda: op("restore_version", {"site_url": site, "file_path": file_path,
                                                                       "version_id": rows[0]["id"]}))
    else:
        results.append(("restore_version (oldest)", False, "fewer than two versions on chain.txt"))

    before = step("sharing_snapshot before", lambda: op("sharing_snapshot", {
        "site_url": site, "folder_path": root, "recursive": True, "max_items": 100})) or {}
    link = step("create_sharing_link", lambda: op("create_sharing_link", {
        "site_url": site, "file_path": file_path, "link_type": "view", "scope": "organization"})) or {}
    after = step("sharing_snapshot after", lambda: op("sharing_snapshot", {
        "site_url": site, "folder_path": root, "recursive": True, "max_items": 100})) or {}
    if before.get("snapshot_b64") and after.get("snapshot_b64"):
        step("diff_sharing_snapshot", lambda: op("diff_sharing_snapshot", {
            "previous": before["snapshot_b64"], "current": after["snapshot_b64"]}))
    else:
        results.append(("diff_sharing_snapshot", False, "no snapshot output to diff"))
    if link.get("id"):
        step("revoke_permission", lambda: op("revoke_permission", {
            "site_url": site, "file_path": file_path, "permission_id": link["id"]}))
    else:
        results.append(("revoke_permission", False, "no permission id from create_sharing_link"))

    failed = 0
    for label, ok, detail in results:
        print("%-28s %s %s" % (label, "pass" if ok else "FAIL", detail))
        failed += 0 if ok else 1
    print("chained: %d steps, %d failed" % (len(results), failed))
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
