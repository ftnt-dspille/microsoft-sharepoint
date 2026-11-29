#!/usr/bin/env python3
"""Seed the SharePoint live test: one tagged scratch root per run, written to scratch/seed.json.

Creates, through the box's own connector (so the test covers what a playbook gets):
  - a scratch root folder SOCLive-<tag> in the site's default library, with the folders and files
    the live.yaml operations and branches name (every branch gets its own folder, so state from one
    branch never changes another branch's input);
  - the attachments the upload operations need (attachment ids are per box, so they are created here);
  - one scratch SharePoint list with one item, and one scratch Microsoft 365 group (deleted by live.yaml);
  - two files on the scratch user's OneDrive (personal drive) for the handoff branches;
  - a compliant existing group for the read-only governance branch, when the site has one.

Every run uses a new tag, so the previous run's folders, baselines and links are never reused. Nothing
is deleted by the seed. Scratch folders from earlier runs stay in place (lab leftovers are kept).

Usage (through make, which loads the lab credentials with envrun):
    make seed INSTANCE=<pyfsr-alias> LIVE_ENV=<envrun file>

Environment (names only; values come from the envrun file):
    PYFSR_INSTANCE / --instance         box alias (required; no default box)
    M365_SHAREPOINT_SITE_URL            the lab site URL the connector config points at
    M365_TEST_USER_UPN                  scratch user for the OneDrive branches (must start with the scratch prefix)
    M365_TEST_USERS                     fallback: the first entry starting with the scratch prefix is used
    SHAREPOINT_SCRATCH_PREFIX           local part the scratch user must start with (required; set on the make line)
    SHAREPOINT_PROTECTED_PREFIXES       comma-separated local parts that must never be written to (required)
    SHAREPOINT_CONFIG                   connector configuration name on the box (default as in live.yaml)

The seed refuses a protected prefix outright. Bob's account is never a scratch user.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import sys
import tempfile
import time
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
SEED = REPO / "scratch" / "seed.json"
CONN = "microsoft-sharepoint-v2"
CONFIG = "SharePoint v2 lab (SOAR Lab site)"
SEARCH_WAIT_SECONDS = 600   # the search index lags the upload by minutes; the seed waits for it


class Seeder:
    def __init__(self, client, config: str, site_url: str):
        self.c = client
        self.config = config
        self.site = site_url
        self.version = client.connectors.resolve_version(CONN)

    def op(self, name: str, params: dict):
        out = self.c.connectors.execute(CONN, name, version=self.version, config=self.config, params=params)
        if not getattr(out, "ok", True):
            raise SystemExit("seed refused: %s -> %s" % (name, str(getattr(out, "message", "") or out)[:300]))
        return getattr(out, "data", out) or {}

    def attach(self, text: str) -> str:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".txt", mode="w") as handle:
            handle.write(text)
            path = handle.name
        try:
            rec = self.c.attachments.create_from_file(path)
        finally:
            os.unlink(path)
        iri = getattr(rec, "iri", None) or getattr(rec, "@id", None)
        if not iri:
            iri = "/api/3/attachments/" + str(getattr(rec, "id", None) or rec.get("id"))
        return iri

    def graph(self, method: str, endpoint: str, payload=None) -> dict:
        params = {"method": method, "endpoint": endpoint}
        if payload is not None:
            params["payload"] = payload
        data = self.op("execute_api_request", params)
        if not data.get("ok"):
            raise SystemExit("seed refused: graph %s %s -> %s" % (method, endpoint.split("/")[1],
                                                                  data.get("status_code")))
        return data.get("body") or {}

    def folder(self, parent: str, name: str, user: str = "") -> str:
        target = {"user_id": user} if user else {"site_url": self.site}
        out = self.op("create_folder", dict(target, folder_path=parent, folder_name=name))
        return out.get("path") or "/".join(p for p in (parent, name) if p)

    def upload(self, folder: str, name: str, text: str, user: str = "") -> str:
        target = {"user_id": user} if user else {"site_url": self.site}
        out = self.op("upload_file", dict(target, folder_path=folder, file_name=name,
                                          attachment_id=self.attach(text)))
        return out.get("path") or "/".join(p for p in (folder, name) if p)


def load_env_file_values() -> dict:
    """Seed values come from the process environment (envrun). Nothing is read from disk here."""
    return dict(os.environ)


def pick_scratch_user(env: dict) -> str:
    prefix = env.get("SHAREPOINT_SCRATCH_PREFIX", "").strip().lower()
    protected = [p.strip().lower() for p in env.get("SHAREPOINT_PROTECTED_PREFIXES", "").split(",") if p.strip()]
    if not prefix or not protected:
        raise SystemExit("seed refused: set SHAREPOINT_SCRATCH_PREFIX and SHAREPOINT_PROTECTED_PREFIXES")
    candidates = [env.get("M365_TEST_USER_UPN", "")] + [u.strip() for u in env.get("M365_TEST_USERS", "").split(",")]
    for upn in candidates:
        local = upn.split("@", 1)[0].lower()
        if not upn or any(local.startswith(p) for p in protected):
            continue
        if local.startswith(prefix):
            return upn
    raise SystemExit("seed refused: no scratch user starting with %r (protected: %s)" % (prefix, ",".join(protected)))


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--instance", default=os.environ.get("PYFSR_INSTANCE", ""))
    args = ap.parse_args(argv)
    if not args.instance:
        ap.error("needs --instance or PYFSR_INSTANCE (no default box)")
    env = load_env_file_values()
    site = env.get("M365_SHAREPOINT_SITE_URL", "")
    if not site:
        print("seed: set M365_SHAREPOINT_SITE_URL in the envrun file", file=sys.stderr)
        return 2
    upn = pick_scratch_user(env)  # refuses before any box call
    config = env.get("SHAREPOINT_CONFIG") or CONFIG

    from pyfsr.instances import InstanceRegistry
    client = InstanceRegistry.load().client(args.instance)
    client.timeout = 300
    s = Seeder(client, config, site)

    tag = time.strftime("%m%d%H%M%S", time.gmtime())
    token = "lrarch" + tag
    root = s.folder("", "SOCLive-" + tag)
    seed = {"instance_alias": args.instance, "tag": tag, "site_url": site, "root": root,
            "test_user_upn": upn, "notify_to": upn, "owner_upn": upn, "search_token": token}

    # per-branch folders and files (paths are the inputs the branches name)
    def sub(name: str) -> str:
        return s.folder(root, name)

    seed["dst_folder"] = sub("dst")
    seed["archive_folder"] = sub("archive")
    seed["ovr_clean_folder"] = sub("ovr-clean")
    s.upload(seed["ovr_clean_folder"], "clean.txt", "clean\n")
    seed["ovr_exposed_folder"] = sub("ovr-exposed")
    seed["ovr_exposed_file"] = s.upload(seed["ovr_exposed_folder"], "exposed.txt", "exposed\n")
    seed["anon_clean_folder"] = sub("anon-clean")
    seed["anon_clean_file"] = s.upload(seed["anon_clean_folder"], "org-only.txt", "org only\n")
    seed["anon_exposed_folder"] = sub("anon-exposed")
    seed["anon_exposed_file"] = s.upload(seed["anon_exposed_folder"], "anon.txt", "anonymous\n")
    seed["mal_folder"] = sub("mal")
    seed["mal_file"] = s.upload(seed["mal_folder"], "macro-live.txt", "macro\n")
    seed["mal_missing"] = seed["mal_folder"] + "/no-such-file.txt"
    seed["drift_create_folder"] = sub("drift-create")
    s.upload(seed["drift_create_folder"], "baseline.txt", "baseline\n")
    seed["drift_nodrift_folder"] = sub("drift-nodrift")
    s.upload(seed["drift_nodrift_folder"], "stable.txt", "stable\n")
    seed["drift_approve_folder"] = sub("drift-approve")
    seed["drift_approve_file"] = s.upload(seed["drift_approve_folder"], "drift.txt", "drift\n")
    seed["drift_reject_folder"] = sub("drift-reject")
    seed["drift_reject_file"] = s.upload(seed["drift_reject_folder"], "drift.txt", "drift\n")
    seed["quar_folder"] = sub("quarantine")
    quar_text = "alert,evidence\nFS-SP-LIVE,%s\n" % tag
    seed["quar_sha256"] = hashlib.sha256(quar_text.encode()).hexdigest()
    seed["quar_attachment_id"] = s.attach(quar_text)
    seed["ods_folder"] = sub("odsearch")
    s.upload(seed["ods_folder"], token + "-one.txt", "one " + token + "\n")
    s.upload(seed["ods_folder"], token + "-two.txt", "two " + token + "\n")
    seed["odc_folder"] = sub("od-clean")
    seed["odc_file"] = s.upload(seed["odc_folder"], "od-clean.txt", "clean\n")
    seed["odx_folder"] = sub("od-exposed")
    seed["odx_file"] = s.upload(seed["odx_folder"], "od-exposed.txt", "exposed\n")
    seed["odv0_folder"] = sub("od-version-none")
    seed["odv0_file"] = s.upload(seed["odv0_folder"], "one-version.txt", "first\n")
    seed["odv1_folder"] = sub("od-version-restore")
    seed["odv1_file"] = s.upload(seed["odv1_folder"], "two-versions.txt", "first\n")
    s.upload(seed["odv1_folder"], "two-versions.txt", "second\n")
    seed["dst_empty_folder"] = sub("dst-empty")
    seed["dst_files_folder"] = sub("dst-files")

    # operation inputs under the root (live.yaml ops upload into these names)
    seed["att_alpha"] = s.attach("alpha\n")
    seed["att_alpha_v2"] = s.attach("alpha v2\n")
    seed["att_b"] = s.attach("b\n")
    seed["att_c"] = s.attach("c\n")
    seed["att_large"] = s.attach("L" * 400000)

    # personal drive (OneDrive) folders for the handoff branches
    od_root = s.folder("", "SOCLive-od-" + tag, user=upn)
    seed["od_src_empty"] = s.folder(od_root, "empty", user=upn)
    seed["od_src_files"] = s.folder(od_root, "files", user=upn)
    s.upload(seed["od_src_files"], "handoff-a.txt", "a\n", user=upn)
    s.upload(seed["od_src_files"], "handoff-b.txt", "b\n", user=upn)

    # scratch list with one item (live.yaml reads and updates the item)
    site_id = s.op("get_site", {"site_url": site}).get("id")
    seed["site_id"] = site_id
    list_name = "SOCLive-list-" + tag
    lst = s.graph("POST", "/sites/%s/lists" % site_id,
                  {"displayName": list_name, "list": {"template": "genericList"}})
    seed["list_name"] = list_name
    seed["list_id"] = lst.get("id")
    time.sleep(5)  # the new list is visible to the list resolver after a short replication lag
    item = s.op("create_list_item", {"site_url": site, "list_name": list_name,
                                     "fields": {"Title": "live seed item " + tag}})
    seed["list_item_id"] = item.get("id")

    # scratch group (live.yaml sets its visibility and adds an owner, then deletes it)
    grp = s.graph("POST", "/groups", {"displayName": "SOCLive-grp-" + tag, "mailEnabled": True,
                                      "mailNickname": "soclivegrp" + tag, "securityEnabled": False,
                                      "groupTypes": ["Unified"]})
    seed["group_id"] = grp.get("id")
    time.sleep(20)  # group provisioning is asynchronous

    # an existing compliant group for the read-only governance branch (absent: that item is needs-provisioning)
    recent = s.op("list_recent_sites", {"created_after": "2020-01-01T00:00:00Z", "limit": 20})
    for site_row in recent.get("sites", []):
        gov = s.op("get_site_governance", {"group_id": site_row["group_id"], "naming_prefix": "SOAR-",
                                           "require_label": False})
        if gov.get("verdict") == "compliant":
            seed["compliant_group_id"] = site_row["group_id"]
            break

    # the search index lags the upload: wait until the token is found, or report it
    deadline = time.time() + SEARCH_WAIT_SECONDS
    hits = 0
    while time.time() < deadline:
        try:
            hits = s.op("search_files", {"site_url": site, "query": token, "limit": 10}).get("count", 0)
        except SystemExit:
            hits = 0
        if hits >= 2:
            break
        time.sleep(15)
    print("search index hits for the scratch token:", hits)

    SEED.parent.mkdir(exist_ok=True)
    SEED.write_text(json.dumps(seed, indent=2) + "\n")
    print("wrote", SEED, "(%d keys)" % len(seed))
    return 0


if __name__ == "__main__":
    sys.exit(main())
