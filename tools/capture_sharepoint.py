#!/usr/bin/env python3
"""Capture live responses of the SharePoint connector from a FortiSOAR box.

Runs each operation through the box's installed connector (pyfsr
client.connectors.execute), so the captures are exactly what a playbook gets.
Writes sanitised JSON to fixtures/live/<operation>.json (tenant host, UPNs and
tokens replaced) and a run log to stdout. Never writes secrets anywhere.

Usage:
  capture_sharepoint.py config  --env /path/to/.env.m365   # create/refresh the lab configuration
  capture_sharepoint.py capture --env /path/to/.env.m365   # run the capture matrix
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
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FIXTURES = ROOT / "fixtures" / "live"
CONNECTOR = "microsoft-sharepoint"
CONFIG_NAME = "SharePoint v2 lab (SOAR Lab site)"
VERSION = "2.2.0"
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
    text = re.sub(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.onmicrosoft\.com", "user@example.test", text)
    if test_upn:
        text = text.replace(test_upn, "user@example.test")
    text = re.sub(r"(?i)(bearer |access_token\"?\s*:\s*\")[^\"\s]+", r"\1<redacted>", text)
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


def _run(c, op, params, errors):
    try:
        res = c.connectors.execute(CONNECTOR, op, version=VERSION, config=CONFIG_NAME, params=params)
        data = getattr(res, "data", res)
        return {"ok": True, "data": data}
    except Exception as error:
        msg = str(error)[:500]
        errors[op] = msg
        return {"ok": False, "error": msg}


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


if __name__ == "__main__":
    args = sys.argv[1:]
    if not args:
        print(__doc__)
        sys.exit(2)
    cmd = args[0]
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
