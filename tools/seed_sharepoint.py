#!/usr/bin/env python3
"""Seed a SharePoint test site with a reseedable SOC campaign (lab use only).

Creates, under the site's default document library, a folder "SOC Lab Seed" with
files that stand in for the playbook use cases:

  quarterly-report.txt       benign, organisation-wide link
  customer-export-TEST.csv   fake PII (reserved test numbers only), anonymous link
  payroll-draft-TEST.txt     fake PII, shared to one user only (no link)
  macro-invoice-TEST.txt     stands in for a malicious document, organisation-wide link

and a folder "SOC Lab Clean" with one internal file and no links (the "nothing to
fix" branch). Every body carries a run tag so a re-run and a cleanup are deterministic.

Environment (no secrets in this file):
  M365_TENANT_ID, M365_CLIENT_ID, M365_CLIENT_SECRET   app registration (client credentials)
  M365_SHAREPOINT_SITE_PATH   e.g. contoso.example.com:/sites/soar-lab
  M365_TEST_USER_UPN          optional; receives a read invitation on the payroll draft

The app needs Sites.ReadWrite.All and Files.ReadWrite.All (application).

Usage:
  python3 tools/seed_sharepoint.py            # (re)seed; existing seed folders are replaced
  python3 tools/seed_sharepoint.py --verify   # list the seed folders and their permissions
  python3 tools/seed_sharepoint.py --clean    # delete the seed folders
"""
import os
import sys

import requests

GRAPH = "https://graph.microsoft.com/v1.0"
FOLDER = "SOC Lab Seed"
CLEAN_FOLDER = "SOC Lab Clean"
RUN_TAG = "SOC-SEED-01"

FILES = {
    "quarterly-report.txt": ("Quarterly summary for the SOC lab. Nothing sensitive.\n", "organization"),
    "customer-export-TEST.csv": (
        "name,ssn,card\nTest Person,999-99-9999,4000-0000-0000-0000\n", "anonymous"),
    "payroll-draft-TEST.txt": ("Payroll draft (fake data). Salary 000000.\n", None),
    "macro-invoice-TEST.txt": ("Invoice 4471 (lab stand-in for a malicious document).\n", "organization"),
}


def require(name):
    value = os.environ.get(name, "")
    if not value:
        raise SystemExit(f"set {name} (see the header of this file)")
    return value


def token():
    r = requests.post(
        f"https://login.microsoftonline.com/{require('M365_TENANT_ID')}/oauth2/v2.0/token",
        data={"grant_type": "client_credentials", "client_id": require("M365_CLIENT_ID"),
              "client_secret": require("M365_CLIENT_SECRET"),
              "scope": "https://graph.microsoft.com/.default"}, timeout=60).json()
    if "access_token" not in r:
        raise SystemExit("token request failed: " + str(r.get("error")))
    return r["access_token"]


def call(method, url, tok, ok_missing=False, **kw):
    headers = {"Authorization": "Bearer " + tok, **kw.pop("headers", {})}
    r = requests.request(method, url, headers=headers, timeout=120, **kw)
    if ok_missing and r.status_code == 404:
        return None
    if r.status_code >= 400:
        raise SystemExit(f"{method} {url} -> {r.status_code}: {r.text[:300]}")
    return r


def drive_id(tok):
    site = call("GET", f"{GRAPH}/sites/{require('M365_SHAREPOINT_SITE_PATH')}", tok).json()
    return site["id"], call("GET", f"{GRAPH}/sites/{site['id']}/drive", tok).json()["id"]


def clean(drive, tok):
    for name in (FOLDER, CLEAN_FOLDER):
        item = call("GET", f"{GRAPH}/drives/{drive}/root:/{name}", tok, ok_missing=True)
        if item is not None:
            call("DELETE", f"{GRAPH}/drives/{drive}/items/{item.json()['id']}", tok)
            print("deleted folder", name)


def seed(drive, tok, test_user):
    clean(drive, tok)
    folder = call("POST", f"{GRAPH}/drives/{drive}/root/children", tok, json={
        "name": FOLDER, "folder": {}, "@microsoft.graph.conflictBehavior": "rename"}).json()
    clean_folder = call("POST", f"{GRAPH}/drives/{drive}/root/children", tok, json={
        "name": CLEAN_FOLDER, "folder": {}, "@microsoft.graph.conflictBehavior": "rename"}).json()
    call("PUT", f"{GRAPH}/drives/{drive}/items/{clean_folder['id']}:/internal-note.txt:/content", tok,
         data=f"Internal note, no sharing. run={RUN_TAG}\n".encode(), headers={"Content-Type": "text/plain"})
    print("seeded", CLEAN_FOLDER, "with internal-note.txt (no links)")
    for name, (body, link_scope) in FILES.items():
        content = (body + f"run={RUN_TAG}\n").encode()
        item = call("PUT", f"{GRAPH}/drives/{drive}/items/{folder['id']}:/{name}:/content", tok,
                    data=content, headers={"Content-Type": "text/plain"}).json()
        print("uploaded", name)
        if link_scope:
            r = requests.post(f"{GRAPH}/drives/{drive}/items/{item['id']}/createLink",
                              headers={"Authorization": "Bearer " + tok},
                              json={"type": "view", "scope": link_scope}, timeout=120)
            if r.status_code == 403 and "sharingDisabled" in r.text:
                # Site external sharing is off: anonymous links cannot be created (see README).
                print("  link", link_scope, "SKIPPED: sharingDisabled")
            elif r.status_code >= 400:
                raise SystemExit(f"createLink -> {r.status_code}: {r.text[:300]}")
            else:
                print("  link", link_scope, "->", r.json().get("link", {}).get("scope"))
        if name == "payroll-draft-TEST.txt" and test_user:
            inv = call("POST", f"{GRAPH}/drives/{drive}/items/{item['id']}/invite", tok, json={
                "recipients": [{"email": test_user}], "roles": ["read"],
                "requireSignIn": True, "sendInvitation": False}).json()
            print("  invited", test_user, "roles", inv.get("value", [{}])[0].get("roles"))


def verify(drive, tok):
    for name in (FOLDER, CLEAN_FOLDER):
        item = call("GET", f"{GRAPH}/drives/{drive}/root:/{name}", tok, ok_missing=True)
        if item is None:
            print("missing folder", name)
            continue
        kids = call("GET", f"{GRAPH}/drives/{drive}/items/{item.json()['id']}/children", tok).json()["value"]
        for k in kids:
            perms = call("GET", f"{GRAPH}/drives/{drive}/items/{k['id']}/permissions", tok).json()["value"]
            scopes = [p.get("link", {}).get("scope") or ("granted:" + ",".join(p.get("roles", [])))
                      for p in perms]
            print(f"{name}/{k['name']}: {scopes}")


def main():
    tok = token()
    _, drive = drive_id(tok)
    if "--clean" in sys.argv:
        clean(drive, tok)
    elif "--verify" in sys.argv:
        verify(drive, tok)
    else:
        seed(drive, tok, os.environ.get("M365_TEST_USER_UPN"))
        verify(drive, tok)


if __name__ == "__main__":
    main()
