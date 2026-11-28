#!/usr/bin/env python3
"""Run every use-case playbook branch live on a FortiSOAR box and print the outcome per branch.

Each branch builds its own scratch state under SOC Lab Seed/LiveRun-<tag> (and a OneDrive scratch
folder for the user branches), runs the playbook by uuid through pyfsr, checks the steps it should
and should not have taken, then removes its scratch folders. Only scratch files this script creates
are touched. Gates (manual_input) are answered with client.playbooks.approval(run_pk, decision=...).

Usage:
  live_runs.py list                                  # branch keys
  live_runs.py run <branch> [<branch> ...] --env /path/to/.env.m365
  live_runs.py run all --env /path/to/.env.m365

Env keys read (never printed): M365_SHAREPOINT_SITE_URL, M365_TEST_USER_UPN, M365_NOTIFY_TO (optional).
PYFSR_INSTANCE selects the box (default 159). SHAREPOINT_BOX_VERSION selects the installed version
(default 4.0.3). The connector configuration is "SharePoint v2 lab (SOAR Lab site)".
"""
from __future__ import annotations

import argparse
import hashlib
import os
import sys
import tempfile
import time
from pathlib import Path

CONN = "microsoft-sharepoint-v2"
CONFIG = "SharePoint v2 lab (SOAR Lab site)"
VERSION = os.environ.get("SHAREPOINT_BOX_VERSION", "4.0.3")
RECORD = Path(__file__).resolve().parent.parent / "docs" / "live-record.json"
_CLIENT = None
ROOT = "SOC Lab Seed"
PB = {
    "oversharing": "SharePoint - Oversharing review and revoke",
    "anon": "SharePoint - Anonymous link sweep",
    "malicious": "SharePoint - Malicious document quarantine",
    "drift": "SharePoint - Permission drift baseline and remediation",
    "gov-parent": "SharePoint - New site governance",
    "gov-child": "SharePoint - Site governance check",
    "quarantine": "SharePoint - File quarantine round trip",
    "od-handoff": "OneDrive - Departing user handoff",
    "od-share": "OneDrive - Sharing exposure response",
    "od-version": "OneDrive - Version rollback",
    "od-archive": "OneDrive - Search and archive",
}


def load_env(path: str) -> dict:
    env = {}
    for line in Path(path).read_text().splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            k, v = line.split("=", 1)
            env[k.strip()] = v.strip()
    return env


def shared_client():
    """One pyfsr client per process, shared by every branch."""
    global _CLIENT
    if _CLIENT is None:
        from pyfsr.instances import InstanceRegistry
        _CLIENT = InstanceRegistry.load().client(os.environ.get("PYFSR_INSTANCE", "159"))
        _CLIENT.timeout = 300
    return _CLIENT


class Ctx:
    def __init__(self, env: dict):
        self.c = shared_client()
        self.site = env["M365_SHAREPOINT_SITE_URL"]
        self.upn = env["M365_TEST_USER_UPN"]
        self.notify = env.get("M365_NOTIFY_TO") or self.upn
        self.tag = time.strftime("%m%d-%H%M%S", time.gmtime())
        self.made = []   # (target kind, folder path) scratch folders to remove at the end

    # --- connector ops ----------------------------------------------------------------
    def op(self, name: str, params: dict):
        res = self.c.connectors.execute(CONN, name, version=VERSION, config=CONFIG, params=params)
        return getattr(res, "data", res) or {}

    def attach(self, text: str) -> tuple[str, str]:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".csv", mode="w") as handle:
            handle.write(text)
            path = handle.name
        try:
            rec = self.c.attachments.create_from_file(path)
        finally:
            os.unlink(path)
        iri = getattr(rec, "iri", None) or getattr(rec, "@id", None)
        if not iri:
            iri = "/api/3/attachments/" + str(getattr(rec, "id", None) or rec.get("id"))
        return iri, hashlib.sha256(text.encode()).hexdigest()

    def site_t(self, **extra) -> dict:
        return {"site_url": self.site, **extra}

    def user_t(self, **extra) -> dict:
        return {"user_id": self.upn, **extra}

    def folder(self, target: dict, name: str, parent: str = "") -> str:
        out = self.op("create_folder", dict(target, folder_path=parent, folder_name=name))
        path = out.get("path") or "/".join(p for p in (parent, name) if p)
        return path

    def put(self, target: dict, folder: str, name: str, text: str = "live") -> str:
        iri, _ = self.attach(text)
        out = self.op("upload_file", dict(target, folder_path=folder, file_name=name, attachment_id=iri))
        return out.get("path") or "/".join(p for p in (folder, name) if p)

    def link(self, target: dict, path: str, scope: str) -> str:
        out = self.op("create_sharing_link", dict(target, file_path=path, link_type="view", scope=scope))
        return out.get("id")

    def cleanup(self) -> None:
        for kind, folder in self.made:
            target = self.site_t() if kind == "site" else self.user_t()
            try:
                self.op("delete_file", dict(target, file_path=folder))
            except Exception as error:  # cleanup is best effort; report, do not hide
                print("  cleanup failed for", kind, folder, str(error)[:120])

    # --- playbook runs ----------------------------------------------------------------
    def uuid(self, key: str) -> str:
        """uuid of the playbook as compiled into playbooks.json (the copy deployed from this repo).
        resolve() by name can return a same-named playbook in another collection (a legacy copy)."""
        import json
        envelope = json.loads((Path(__file__).resolve().parent.parent / "playbooks" / "playbooks.json").read_text())
        for wf in envelope["data"][0]["workflows"]:
            if wf.get("name") == PB[key]:
                return wf["uuid"]
        sys.exit("playbook not in playbooks.json: " + PB[key])

    def run(self, key: str, inputs: dict, gate: tuple | None = None, timeout: int = 300) -> dict:
        """Trigger the playbook by uuid. With gate=(decision,), answer the first manual_input gate
        through approval(run_pk, decision=...) as soon as it pauses. Returns the step statuses."""
        uuid = self.uuid(key)
        if gate is None:
            result = self.c.playbooks.run_and_wait(playbook_uuid=uuid, env=inputs, timeout=timeout, poll_interval=3)
            return summarise(result)
        handle = self.c.playbooks.trigger(uuid, env=inputs)
        task = getattr(handle, "task_id", None)
        deadline = time.time() + timeout
        answered = False
        while time.time() < deadline and not answered:
            try:
                tree = self.c.playbooks.run_tree(task)
                pk = getattr(tree, "pk", None) or (tree.get("pk") if isinstance(tree, dict) else None)
                if pk:
                    self.c.playbooks.approval(str(pk), decision=gate[0])
                    answered = True
                    print("  gate answered:", gate[0])
                    break
            except ValueError:
                pass  # no pending manual input yet
            time.sleep(3)
        if not answered:
            return {"status": "gate never paused", "steps": {}}
        result = self.c.playbooks.wait_for_task(task, timeout=timeout) if hasattr(self.c.playbooks, "wait_for_task") else None
        return summarise(result) if result is not None else {"status": "answered", "steps": {}}


def summarise(result) -> dict:
    status = getattr(result, "status", None) or (result.get("status") if isinstance(result, dict) else None)
    pk = getattr(result, "pk", None) or (result.get("pk") if isinstance(result, dict) else None)
    steps = {}
    for s in getattr(result, "steps", None) or []:
        name = s.get("name") if isinstance(s, dict) else getattr(s, "name", "")
        st = s.get("status") if isinstance(s, dict) else getattr(s, "status", "")
        steps[str(name)] = str(st)
    return {"status": status, "steps": steps, "pk": pk}


def expect(out: dict, must: list[str], must_not: list[str] = ()) -> str:
    """PASS when the steps named in must ran (finished) and those in must_not were skipped or absent."""
    steps = out["steps"]
    bad = [n for n in must if steps.get(n, "").lower() != "finished"]
    bad += [n + " (ran)" for n in must_not if steps.get(n, "").lower() == "finished"]
    if not str(out.get("status", "")).lower().startswith("finished"):
        bad.append("run status " + str(out.get("status")))
    return "PASS" if not bad else "FAIL: " + ", ".join(bad)


# --- branches -------------------------------------------------------------------------------
def b_ovr_clean(x: Ctx):
    f = x.folder(x.site_t(), "LiveRun-ovr-" + x.tag, ROOT); x.made.append(("site", f))
    x.put(x.site_t(), f, "clean.txt")
    out = x.run("oversharing", {"site_url": x.site, "folder_path": f, "notify_to": x.notify})
    return out, expect(out, ["Audit Sharing", "Any Exposure", "Log Clean Result"], ["Revoke Exposures", "Notify Owners"])


def b_ovr_exposed(x: Ctx):
    f = x.folder(x.site_t(), "LiveRun-ovrx-" + x.tag, ROOT); x.made.append(("site", f))
    p = x.put(x.site_t(), f, "exposed.txt")
    x.link(x.site_t(), p, "organization")
    out = x.run("oversharing", {"site_url": x.site, "folder_path": f, "notify_to": x.notify})
    return out, expect(out, ["Audit Sharing", "Any Exposure", "Revoke Exposures", "Log Revocations", "Notify Owners"],
                       ["Log Clean Result"])


def b_anon_clean(x: Ctx):
    f = x.folder(x.site_t(), "LiveRun-anonc-" + x.tag, ROOT); x.made.append(("site", f))
    p = x.put(x.site_t(), f, "org-only.txt")
    x.link(x.site_t(), p, "organization")
    out = x.run("anon", {"site_url": x.site, "folder_path": f, "notify_to": x.notify})
    return out, expect(out, ["Audit Sharing", "Any Exposure", "Log Clean Result"], ["Revoke Exposures"])


def b_anon_exposed(x: Ctx):
    f = x.folder(x.site_t(), "LiveRun-anone-" + x.tag, ROOT); x.made.append(("site", f))
    p = x.put(x.site_t(), f, "anon.txt")
    x.link(x.site_t(), p, "anonymous")
    out = x.run("anon", {"site_url": x.site, "folder_path": f, "notify_to": x.notify})
    return out, expect(out, ["Audit Sharing", "Any Exposure", "Revoke Exposures", "Log Revocations", "Notify Owners"],
                       ["Log Clean Result"])


def b_mal_present(x: Ctx):
    f = x.folder(x.site_t(), "LiveRun-mal-" + x.tag, ROOT); x.made.append(("site", f))
    p = x.put(x.site_t(), f, "macro-live.txt")
    x.link(x.site_t(), p, "organization")
    out = x.run("malicious", {"site_url": x.site, "file_path": p})
    return out, expect(out, ["Get Metadata", "Is Present", "Preserve Evidence", "Snapshot Permissions", "Revoke Links",
                             "Quarantine File", "Log Quarantine"], ["Record Not Found"])


def b_mal_notfound(x: Ctx):
    f = x.folder(x.site_t(), "LiveRun-malnf-" + x.tag, ROOT); x.made.append(("site", f))
    out = x.run("malicious", {"site_url": x.site, "file_path": f + "/no-such-file.txt"})
    return out, expect(out, ["Record Not Found"], ["Quarantine File", "Preserve Evidence"])


def b_drift_create(x: Ctx):
    f = x.folder(x.site_t(), "LiveRun-drc-" + x.tag, ROOT); x.made.append(("site", f))
    x.put(x.site_t(), f, "baseline.txt")
    out = x.run("drift", {"site_url": x.site, "folder_path": f})
    return out, expect(out, ["Take Snapshot", "Find Baseline", "Create Baseline"], ["Diff Snapshot", "Analyst Gate"])


def b_drift_nodrift(x: Ctx):
    f = x.folder(x.site_t(), "LiveRun-drn-" + x.tag, ROOT); x.made.append(("site", f))
    x.put(x.site_t(), f, "stable.txt")
    x.run("drift", {"site_url": x.site, "folder_path": f})        # creates the baseline
    out = x.run("drift", {"site_url": x.site, "folder_path": f})  # same sharing: no drift
    return out, expect(out, ["Diff Snapshot", "Any Drift", "Refresh Baseline"], ["Analyst Gate", "Revoke Drift Links"])


def _drift_with_link(x: Ctx, prefix: str, decision: str):
    f = x.folder(x.site_t(), prefix + x.tag, ROOT); x.made.append(("site", f))
    p = x.put(x.site_t(), f, "drift.txt")
    x.run("drift", {"site_url": x.site, "folder_path": f})          # baseline without the link
    x.link(x.site_t(), p, "organization")                            # the drift
    out = x.run("drift", {"site_url": x.site, "folder_path": f}, gate=(decision,))
    return out


def b_drift_approve(x: Ctx):
    out = _drift_with_link(x, "LiveRun-dra-", "approve")
    return out, expect(out, ["Diff Snapshot", "Analyst Gate", "Revoke Drift Links", "Resnapshot After Revoke",
                             "Refresh Baseline After Revoke", "Log Drift Report"])


def b_drift_reject(x: Ctx):
    out = _drift_with_link(x, "LiveRun-drj-", "reject")
    return out, expect(out, ["Diff Snapshot", "Analyst Gate", "Log Drift Report"],
                       ["Revoke Drift Links", "Resnapshot After Revoke"])


def b_gov_parent_none(x: Ctx):
    stamp = time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime())
    out = x.run("gov-parent", {"created_after": stamp, "naming_prefix": "SOAR-", "owner_upn": x.notify,
                               "notify_to": x.notify})
    return out, expect(out, ["List Recent Sites", "Any Sites", "Log Empty"], ["Check Each Site", "Log Run"])


def b_gov_child(x: Ctx):
    """Child on an existing group, only when it is already compliant (a read-only run)."""
    stamp = "2020-01-01T00:00:00Z"
    recent = x.op("list_recent_sites", {"created_after": stamp, "limit": 50})
    for site in recent.get("sites", []):
        gov = x.op("get_site_governance", {"group_id": site["group_id"], "naming_prefix": "SOAR-",
                                           "require_label": False})
        if gov.get("verdict") == "compliant":
            out = x.run("gov-child", {"group_id": site["group_id"], "naming_prefix": "SOAR-",
                                      "owner_upn": x.notify, "notify_to": x.notify})
            return out, expect(out, ["Get Governance", "Owner Check", "Visibility Check", "Name Check", "Log Result"],
                               ["Add Owner", "Set Private", "Notify Owner"])
    return {"status": "skipped", "steps": {}}, "SKIP: no compliant group to run the read-only branch on"


def b_quar(x: Ctx, branch: str):
    f = x.folder(x.site_t(), "LiveRun-q-" + x.tag, ROOT); x.made.append(("site", f))
    iri, sha = x.attach("alert,evidence\nFS-SP-LIVE,%s\n" % x.tag)
    inputs = {"site_url": x.site, "folder_path": f if branch != "upload-fail" else "No Such Folder",
              "file_name": "quarantine-%s.csv" % x.tag, "attachment_id": iri,
              "expected_sha256": ("0" * 64) if branch == "mismatch" else sha}
    out = x.run("quarantine", inputs)
    must = {"match": ["Upload To Quarantine", "Read Back", "Hash Match", "Create Link", "Revoke Link", "Delete Copy",
                      "Log Round Trip"],
            "mismatch": ["Upload To Quarantine", "Read Back", "Hash Match", "Log Mismatch"],
            "upload-fail": ["Upload To Quarantine", "Log Upload Failed"]}[branch]
    never = {"match": ["Log Mismatch"], "mismatch": ["Create Link"], "upload-fail": ["Read Back"]}[branch]
    if branch == "upload-fail":
        return out, expect_upload_fail(out)
    return out, expect(out, must, never)


def expect_upload_fail(out: dict) -> str:
    steps = out["steps"]
    ok = steps.get("Log Upload Failed", "").lower() == "finished" and steps.get("Read Back", "").lower() != "finished"
    return "PASS" if ok else "FAIL: upload failure did not route to Log Upload Failed"


def od_user_folder(x: Ctx, name: str) -> str:
    f = x.folder(x.user_t(), name); x.made.append(("user", f))
    return f


def b_od_handoff_empty(x: Ctx):
    src = od_user_folder(x, "LiveRun-hoe-" + x.tag)
    dst = x.folder(x.site_t(), "LiveRun-hoe-dst-" + x.tag, ROOT); x.made.append(("site", dst))
    out = x.run("od-handoff", {"src_user_id": x.upn, "src_site_url": "", "src_folder": src,
                               "dst_site_url": x.site, "dst_folder": dst})
    return out, expect(out, ["List Source", "Any Files", "Log Empty Source"], ["Copy Files", "Log Handoff"])


def b_od_handoff_files(x: Ctx):
    src = od_user_folder(x, "LiveRun-hof-" + x.tag)
    x.put(x.user_t(), src, "handoff-a.txt", "a")
    x.put(x.user_t(), src, "handoff-b.txt", "b")
    dst = x.folder(x.site_t(), "LiveRun-hof-dst-" + x.tag, ROOT); x.made.append(("site", dst))
    out = x.run("od-handoff", {"src_user_id": x.upn, "src_site_url": "", "src_folder": src,
                               "dst_site_url": x.site, "dst_folder": dst})
    return out, expect(out, ["List Source", "Any Files", "Copy Files", "Log Handoff"], ["Log Empty Source"])


def b_od_share_clean(x: Ctx):
    f = x.folder(x.site_t(), "LiveRun-odc-" + x.tag, ROOT); x.made.append(("site", f))
    p = x.put(x.site_t(), f, "od-clean.txt")
    out = x.run("od-share", {"site_url": x.site, "library": "", "file_path": p})
    return out, expect(out, ["Check Permissions", "Any Links", "Log Clean Result"], ["Revoke Links"])


def b_od_share_exposed(x: Ctx):
    f = x.folder(x.site_t(), "LiveRun-ode-" + x.tag, ROOT); x.made.append(("site", f))
    p = x.put(x.site_t(), f, "od-exposed.txt")
    x.link(x.site_t(), p, "organization")
    out = x.run("od-share", {"site_url": x.site, "library": "", "file_path": p})
    return out, expect(out, ["Check Permissions", "Any Links", "Revoke Links", "Log Revocation"], ["Log Clean Result"])


def b_od_version_none(x: Ctx):
    f = x.folder(x.site_t(), "LiveRun-odv0-" + x.tag, ROOT); x.made.append(("site", f))
    p = x.put(x.site_t(), f, "one-version.txt", "first")
    out = x.run("od-version", {"site_url": x.site, "library": "", "file_path": p})
    return out, expect(out, ["List Versions", "Has Prior Version", "Log No Prior Version"],
                       ["Restore Previous Version"])


def b_od_version_restore(x: Ctx):
    f = x.folder(x.site_t(), "LiveRun-odv1-" + x.tag, ROOT); x.made.append(("site", f))
    p = x.put(x.site_t(), f, "two-versions.txt", "first")
    x.put(x.site_t(), f, "two-versions.txt", "second")
    out = x.run("od-version", {"site_url": x.site, "library": "", "file_path": p})
    return out, expect(out, ["List Versions", "Has Prior Version", "Restore Previous Version", "Log Restored"],
                       ["Log No Prior Version"])


def b_od_archive(x: Ctx, match: bool):
    f = x.folder(x.site_t(), "LiveRun-odar-" + x.tag, ROOT); x.made.append(("site", f))
    archive = x.folder(x.site_t(), "LiveRun-archive-" + x.tag, ROOT); x.made.append(("site", archive))
    token = "lrarch" + x.tag.replace("-", "")
    if match:
        x.put(x.site_t(), f, token + "-one.txt")
        x.put(x.site_t(), f, token + "-two.txt")
        query = token
        # wait until the search index returns the new files (index lag after upload), up to 10 minutes
        hits = 0
        for _ in range(40):
            try:
                hits = x.op("search_files", x.site_t(query=query, library="", limit=10)).get("count", 0)
            except Exception as error:  # transient Graph search errors: keep polling
                print("  search poll error (retrying):", str(error)[:80])
                hits = 0
            if hits >= 2:
                break
            time.sleep(15)
        print("  search hits before the playbook run:", hits)
    else:
        query = "lrnomatch" + x.tag.replace("-", "")
    out = x.run("od-archive", {"site_url": x.site, "library": "", "query": query, "archive_folder": archive})
    if out.get("pk"):  # the Jinja context the decision saw: the search output and its isFolder flags
        ctx = x.c.playbooks.run_env(str(out["pk"]))
        d = ctx.model_dump() if hasattr(ctx, "model_dump") else ctx
        found = ((d.get("steps") or {}).get("Search_Files") or {}).get("result", {}).get("data", {})
        print("  decision input: search count", found.get("count"), "items",
              [(i.get("name"), i.get("isFolder")) for i in found.get("items", [])][:5])
    if match:
        return out, expect(out, ["Search Files", "Any Files", "Archive Files", "Log Archived"], ["Log No Matches"])
    return out, expect(out, ["Search Files", "Any Files", "Log No Matches"], ["Archive Files", "Log Archived"])


BRANCHES = {
    "ovr-clean": b_ovr_clean, "ovr-exposed": b_ovr_exposed,
    "anon-clean": b_anon_clean, "anon-exposed": b_anon_exposed,
    "mal-present": b_mal_present, "mal-notfound": b_mal_notfound,
    "drift-createbaseline": b_drift_create, "drift-nodrift": b_drift_nodrift,
    "drift-approve": b_drift_approve, "drift-reject": b_drift_reject,
    "gov-parent-none": b_gov_parent_none, "gov-child": b_gov_child,
    "rt-match": lambda x: b_quar(x, "match"), "rt-mismatch": lambda x: b_quar(x, "mismatch"),
    "rt-uploadfail": lambda x: b_quar(x, "upload-fail"),
    "od-handoff-empty": b_od_handoff_empty, "od-handoff-files": b_od_handoff_files,
    "od-share-clean": b_od_share_clean, "od-share-exposed": b_od_share_exposed,
    "od-version-none": b_od_version_none, "od-version-restore": b_od_version_restore,
    "od-archive-match": lambda x: b_od_archive(x, True), "od-archive-none": lambda x: b_od_archive(x, False),
}


PB_KEY_FOR = {"ovr-clean": "oversharing", "ovr-exposed": "oversharing", "anon-clean": "anon",
              "anon-exposed": "anon", "mal-present": "malicious", "mal-notfound": "malicious",
              "drift-createbaseline": "drift", "drift-nodrift": "drift", "drift-approve": "drift",
              "drift-reject": "drift", "gov-parent-none": "gov-parent", "gov-child": "gov-child",
              "rt-match": "quarantine", "rt-mismatch": "quarantine", "rt-uploadfail": "quarantine",
              "od-handoff-empty": "od-handoff", "od-handoff-files": "od-handoff", "od-share-clean": "od-share",
              "od-share-exposed": "od-share", "od-version-none": "od-version", "od-version-restore": "od-version",
              "od-archive-match": "od-archive", "od-archive-none": "od-archive"}


def record_branch(branch: str, playbook: str | None, verdict: str, out: dict) -> None:
    """Add the branch's run pk and verdict to docs/live-record.json (tracked, sanitised: no names or hosts)."""
    import json
    data = json.loads(RECORD.read_text()) if RECORD.exists() else {"ops": [], "branches": []}
    rows = [r for r in data.get("branches", []) if r.get("branch") != branch]
    rows.append({"branch": branch, "playbook": PB.get(playbook, ""), "version": VERSION,
                 "status": "pass" if verdict == "PASS" else ("skip" if verdict.startswith("SKIP") else "fail"),
                 "ref": str(out.get("pk") or "")})
    data["branches"] = rows
    RECORD.write_text(json.dumps(data, indent=2) + "\n")


def main(argv: list[str]) -> int:
    p = argparse.ArgumentParser()
    sub = p.add_subparsers(dest="cmd", required=True)
    sub.add_parser("list")
    r = sub.add_parser("run")
    r.add_argument("branches", nargs="+")
    r.add_argument("--env", required=True)
    args = p.parse_args(argv)
    if args.cmd == "list":
        print("\n".join(BRANCHES))
        return 0
    names = list(BRANCHES) if args.branches == ["all"] else args.branches
    env = load_env(args.env)
    for name in names:
        if name not in BRANCHES:
            sys.exit("unknown branch: " + name)
        x = Ctx(env)
        print("==", name)
        out, verdict = {}, "ERROR"
        try:
            out, verdict = BRANCHES[name](x)
            print("  status:", out.get("status"))
            print("  steps:", ", ".join("%s=%s" % (k, v) for k, v in out.get("steps", {}).items()))
            print("  verdict:", verdict)
        except Exception as error:  # one branch failing must not stop the others
            verdict = "ERROR: " + str(error)[:300]
            print("  verdict:", verdict)
        finally:
            x.cleanup()
        record_branch(name, PB_KEY_FOR.get(name), verdict, out)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
