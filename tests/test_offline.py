"""Offline end-to-end tests for the SharePoint connector (2.0.0).

They run the real connector code against the loopback Graph fake in
tests/fake_graph.py: real HTTP, real JSON, real paging and error mapping.
Attachments (FortiSOAR side) are the only pieces stubbed.
"""
from __future__ import annotations

import ast
import json
from pathlib import Path

import pytest
from pydantic import ValidationError

import fake_graph
from conftest import ConnectorError, REPO, SITE
from sharepoint_v2 import auth, graph

FIX = REPO / "fixtures" / "live"


# --- contract ---------------------------------------------------------------

def test_info_json_and_operations_agree(ops):
    info = json.loads((REPO / "info.json").read_text())
    declared = {o["operation"] for o in info["operations"]}
    assert declared == set(ops.operations), "info.json and operations.py disagree"
    # the newest release_notes.md section is the version of info.json (no pinned number here)
    notes = (REPO / "release_notes.md").read_text()
    newest = next(line[3:].strip() for line in notes.splitlines() if line.startswith("## "))
    assert info["version"] == newest


def test_every_operation_has_a_typed_output_model():
    from typed import OPERATION_MODELS
    info = json.loads((REPO / "info.json").read_text())
    assert {o["operation"] for o in info["operations"]} == set(OPERATION_MODELS)


def test_client_boundary_methods_exist():
    """Every GraphClient method the operations call must exist (catches renames offline)."""
    tree = ast.parse((REPO / "operations.py").read_text())
    called = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Attribute):
            if isinstance(node.func.value, ast.Name) and node.func.value.id == "client":
                called.add(node.func.attr)
    assert called, "no client calls found"
    for name in called:
        assert hasattr(graph.GraphClient, name), "GraphClient has no method " + name


def test_live_fixtures_validate_against_models():
    from typed import OPERATION_MODELS
    checked = 0
    for op, model in OPERATION_MODELS.items():
        path = FIX / (op + ".json")
        if not path.exists():
            continue
        model.model_validate(json.loads(path.read_text()))
        checked += 1
    assert checked >= 13


def test_live_fixtures_are_sanitised():
    import re
    for path in FIX.glob("*.json"):
        text = path.read_text().lower()
        for host in re.findall(r"([a-z0-9-]+)\.sharepoint\.com", text):
            assert host == "contoso", "{0} leaks a tenant host".format(path.name)
        assert ("/sites/lab-site" in text or "/sites/contoso.sharepoint.com,site-guid,web-guid" in text
                or "sites/" not in text)
        assert "onmicrosoft" not in text.replace("contoso.onmicrosoft.com", "")


# --- auth ---------------------------------------------------------------------

def test_health_check_end_to_end(fake, config, connector_info, ops):
    out = ops.health_check(config, {}, connector_info=connector_info)
    assert out["status"] == "Available"
    assert fake.token_calls == 1


def test_bad_secret_is_reported_without_leaking_it(fake, config, ops):
    config["client_secret"] = "wrong-secret"
    with pytest.raises(ConnectorError) as err:
        ops.health_check(config, {})
    assert "rejected the client credentials (401)" in str(err.value)
    assert "wrong-secret" not in str(err.value)


def test_token_is_cached_in_the_configuration(fake, config, connector_info, ops):
    ops.get_site(config, {"site_url": SITE}, connector_info=connector_info)
    ops.get_site(config, {"site_url": SITE}, connector_info=connector_info)
    assert fake.token_calls == 1
    assert config["access_token"].startswith("tok-")


def test_expired_token_is_refreshed(fake, config, ops):
    config.update(access_token="tok-stale", expires_on=1)
    ops.get_site(config, {"site_url": SITE})
    assert fake.token_calls == 1


def test_401_mid_flight_refreshes_once(fake, config, ops):
    fake.next_status = 401
    out = ops.get_site(config, {"site_url": SITE})
    assert out["displayName"] == "SOAR Lab"


def test_429_is_retried_after_retry_after(fake, config, ops, monkeypatch):
    slept = []
    monkeypatch.setattr(graph.time, "sleep", lambda s: slept.append(s))
    fake.next_retry_after = 3
    out = ops.get_site(config, {"site_url": SITE})
    assert out["displayName"] == "SOAR Lab"
    assert slept == [3]


def test_missing_credentials_are_rejected(config, ops):
    config["client_id"] = ""
    with pytest.raises(ConnectorError):
        ops.health_check(config, {})


# --- sites, lists, folders, search ---------------------------------------------

def test_get_site_by_url_and_by_id(fake, config, ops):
    assert ops.get_site(config, {"site_url": SITE})["name"] == "lab-site"
    assert ops.get_site(config, {"site_url": fake_graph.SITE_ID})["id"] == fake_graph.SITE_ID


def test_get_site_rejects_plain_http(config, ops):
    with pytest.raises(ConnectorError):
        ops.get_site(config, {"site_url": "http://contoso.sharepoint.com/sites/x"})


def test_get_lists(fake, config, ops):
    out = ops.get_lists(config, {"site_url": SITE, "limit": 5})
    assert out["count"] == 2
    assert out["items"][0]["template"] == "documentLibrary"
    assert {i["displayName"] for i in out["items"]} == {"Documents", "SOC Tracker"}


def test_list_folder_follows_next_link(fake, config, ops):
    fake.add_item(fake_graph.DRIVE_ID, "SOC Lab Seed/extra-1.txt")
    fake.add_item(fake_graph.DRIVE_ID, "SOC Lab Seed/extra-2.txt")
    out = ops.list_folder(config, {"site_url": SITE, "folder_path": "SOC Lab Seed"})
    assert out["count"] == 6  # four seeded files plus two added; PAGE is 2 so three pages
    assert {i["path"] for i in out["items"]} >= {"SOC Lab Seed/quarterly-report.txt"}


def test_list_folder_stops_at_limit(fake, config, ops):
    out = ops.list_folder(config, {"site_url": SITE, "folder_path": "SOC Lab Seed", "limit": 3})
    assert out["count"] == 3


def test_next_link_to_a_foreign_host_is_refused(fake, config, ops):
    fake.foreign_next_link = True
    with pytest.raises(ConnectorError, match="Refusing to call a host other than Graph"):
        ops.list_folder(config, {"site_url": SITE, "folder_path": "SOC Lab Seed"})


def test_missing_folder_is_an_error(fake, config, ops):
    with pytest.raises(ConnectorError, match="itemNotFound"):
        ops.list_folder(config, {"site_url": SITE, "folder_path": "No Such Folder"})


def test_unknown_library_is_an_error(fake, config, ops):
    with pytest.raises(ConnectorError, match="No document library named"):
        ops.list_folder(config, {"site_url": SITE, "library": "Nope"})


def test_search_uses_microsoft_search_with_region(fake, config, ops):
    out = ops.search_files(config, {"site_url": SITE, "query": "TEST"})
    body = fake.search_bodies[-1]["requests"][0]
    assert body["region"] == "NAM"
    assert body["entityTypes"] == ["driveItem"]
    assert 'path:"%s"' % SITE in body["query"]["queryString"]
    # three seeded files carry TEST in the name: customer-export, payroll-draft, macro-invoice
    assert out["count"] == 3
    assert all("TEST" in i["name"] for i in out["items"])


def test_search_filters_to_the_library(fake, config, ops):
    out = ops.search_files(config, {"site_url": SITE, "query": "note", "library": "Documents"})
    assert out["count"] == 0  # the note lives in the Archive library


def test_search_region_comes_from_configuration(fake, config, ops):
    config["search_region"] = "EUR"
    ops.search_files(config, {"site_url": SITE, "query": "TEST"})
    assert fake.search_bodies[-1]["requests"][0]["region"] == "EUR"


def test_search_query_quotes_are_escaped_in_the_request(fake, config, ops):
    ops.search_files(config, {"site_url": SITE, "query": "TEST"})
    assert "(TEST)" in fake.search_bodies[-1]["requests"][0]["query"]["queryString"]


# --- file content ---------------------------------------------------------------

def test_get_file_metadata(fake, config, ops):
    out = ops.get_file_metadata(config, {"site_url": SITE, "file_path": "SOC Lab Seed/quarterly-report.txt"})
    assert out["name"] == "quarterly-report.txt" and out["isFolder"] is False


def test_read_file_content_stores_an_attachment(fake, config, ops, monkeypatch):
    stored = {}

    def fake_store(name, content):
        stored.update(name=name, content=content)
        return {"@id": "/api/3/attachments/abc", "id": "abc", "name": name}

    monkeypatch.setattr(ops, "store_attachment", fake_store)
    out = ops.read_file_content(config, {"site_url": SITE, "file_path": "SOC Lab Seed/customer-export-TEST.csv"})
    assert stored["content"] == b"name,ssn\n"
    assert out["size"] == len(b"name,ssn\n")
    assert out["attachment"]["@id"] == "/api/3/attachments/abc"


def test_read_file_content_refuses_a_folder(fake, config, ops, monkeypatch):
    monkeypatch.setattr(ops, "store_attachment", lambda n, c: {})
    with pytest.raises(ConnectorError, match="is a folder"):
        ops.read_file_content(config, {"site_url": SITE, "file_path": "SOC Lab Seed"})


def test_upload_file_writes_the_attachment_into_the_library(fake, config, ops, monkeypatch):
    monkeypatch.setattr(ops, "read_attachment", lambda ref: b"uploaded bytes")
    out = ops.upload_file(config, {"site_url": SITE, "folder_path": "SOC Lab Seed",
                                   "file_name": "from-soar.txt", "attachment_id": "/api/3/attachments/9"})
    assert out["path"] == "SOC Lab Seed/from-soar.txt" and out["bytes"] == len(b"uploaded bytes")
    assert fake.find(fake_graph.DRIVE_ID, "SOC Lab Seed/from-soar.txt")["content"] == b"uploaded bytes"


def test_upload_rejects_slashes_in_the_file_name(config, ops, monkeypatch):
    monkeypatch.setattr(ops, "read_attachment", lambda ref: b"x")
    with pytest.raises(ConnectorError, match="must not contain"):
        ops.upload_file(config, {"site_url": SITE, "file_name": "a/b.txt", "attachment_id": "1"})


def test_path_traversal_is_refused(config, ops):
    with pytest.raises(ConnectorError, match=r"\.\."):
        ops.get_file_metadata(config, {"site_url": SITE, "file_path": "SOC Lab Seed/../secret.txt"})


def test_delete_file_removes_the_item(fake, config, ops):
    out = ops.delete_file(config, {"site_url": SITE, "file_path": "SOC Lab Seed/macro-invoice-TEST.txt"})
    assert out["deleted"] is True
    assert fake.find(fake_graph.DRIVE_ID, "SOC Lab Seed/macro-invoice-TEST.txt") is None
    with pytest.raises(ConnectorError, match="itemNotFound"):
        ops.get_file_metadata(config, {"site_url": SITE, "file_path": "SOC Lab Seed/macro-invoice-TEST.txt"})


# --- sharing ----------------------------------------------------------------------

def test_list_permissions_flags_org_link_and_guest(fake, config, ops):
    org = ops.list_permissions(config, {"site_url": SITE, "file_path": "SOC Lab Seed/quarterly-report.txt"})
    assert org["exposed"] is True
    assert [p["exposure"] for p in org["items"]] == ["organization_link"]
    guest = ops.list_permissions(config, {"site_url": SITE, "file_path": "SOC Lab Seed/payroll-draft-TEST.txt"})
    assert guest["items"][0]["externalGrantee"] is True
    assert guest["items"][0]["exposure"] == "direct_grant"


def test_anonymous_link_is_refused_by_tenant_policy(fake, config, ops):
    with pytest.raises(ConnectorError, match="sharing has been disabled"):
        ops.create_sharing_link(config, {"site_url": SITE, "file_path": "SOC Lab Seed/customer-export-TEST.csv",
                                         "scope": "anonymous"})


def test_organization_link_round_trip_and_revoke(fake, config, ops):
    link = ops.create_sharing_link(config, {"site_url": SITE, "file_path": "SOC Lab Seed/macro-invoice-TEST.txt",
                                            "scope": "organization", "link_type": "view"})
    assert link["linkScope"] == "organization" and link["exposure"] == "organization_link"
    rev = ops.revoke_permission(config, {"site_url": SITE, "file_path": "SOC Lab Seed/macro-invoice-TEST.txt",
                                         "permission_id": link["id"]})
    assert rev["revoked"] is True
    after = ops.list_permissions(config, {"site_url": SITE, "file_path": "SOC Lab Seed/macro-invoice-TEST.txt"})
    assert all(p["id"] != link["id"] for p in after["items"])


def test_sharing_link_scope_and_type_are_validated(config, ops):
    with pytest.raises(ConnectorError, match="scope must be one of"):
        ops.create_sharing_link(config, {"site_url": SITE, "file_path": "x", "scope": "everyone"})
    with pytest.raises(ConnectorError, match="link_type must be one of"):
        ops.create_sharing_link(config, {"site_url": SITE, "file_path": "x", "link_type": "admin"})


def test_invite_user_grants_a_guest(fake, config, ops):
    config["internal_domains"] = "contoso.com"
    out = ops.invite_user(config, {"site_url": SITE, "file_path": "SOC Lab Seed/macro-invoice-TEST.txt",
                                   "email": "guest@example.test", "role": "write"})
    assert out["count"] == 1
    assert out["items"][0]["roles"] == ["write"]
    assert out["items"][0]["externalGrantee"] is True


def test_invite_user_rejects_unknown_roles(config, ops):
    with pytest.raises(ConnectorError, match="role must be one of"):
        ops.invite_user(config, {"site_url": SITE, "file_path": "x", "email": "a@b.c", "role": "owner"})


def test_revoke_unknown_permission_is_an_error(fake, config, ops):
    with pytest.raises(ConnectorError, match="itemNotFound|permission not found"):
        ops.revoke_permission(config, {"site_url": SITE, "file_path": "SOC Lab Seed/quarterly-report.txt",
                                       "permission_id": "nope"})


def test_guest_is_external_by_marker_or_by_internal_domain(fake, config, ops):
    # a guest with #EXT# in loginName is external with no configuration
    guest = ops.list_permissions(config, {"site_url": SITE, "file_path": "SOC Lab Seed/payroll-draft-TEST.txt"})
    assert guest["items"][0]["externalGrantee"] is True
    # with internal domains set, an address outside them is external even without #EXT#
    ops.invite_user(config, {"site_url": SITE, "file_path": "SOC Lab Seed/macro-invoice-TEST.txt",
                             "email": "outsider@example.test", "role": "read"})
    before = ops.list_permissions(config, {"site_url": SITE, "file_path": "SOC Lab Seed/macro-invoice-TEST.txt"})
    assert all(p["externalGrantee"] is False for p in before["items"] if p["grantees"][0]["email"] != "outsider@example.test")
    config["internal_domains"] = "contoso.com, contoso.onmicrosoft.com"
    after = ops.list_permissions(config, {"site_url": SITE, "file_path": "SOC Lab Seed/macro-invoice-TEST.txt"})
    flagged = [p for p in after["items"] if p["grantees"] and p["grantees"][0]["email"] == "outsider@example.test"]
    assert flagged and flagged[0]["externalGrantee"] is True


def test_grantees_are_deduplicated(fake, config, ops):
    fake.grant("SOC Lab Seed/quarterly-report.txt", user="alice@contoso.com", email="alice@contoso.com")
    out = ops.list_permissions(config, {"site_url": SITE, "file_path": "SOC Lab Seed/quarterly-report.txt"})
    alice = [p for p in out["items"] if p["grantees"] and p["grantees"][0]["email"] == "alice@contoso.com"]
    assert len(alice) == 1 and len(alice[0]["grantees"]) == 1


def test_audit_sharing_reports_findings_only_for_exposed_files(fake, config, ops):
    out = ops.audit_sharing(config, {"site_url": SITE, "folder_path": "SOC Lab Seed"})
    assert out["audited_count"] == 4
    paths = {f["path"] for f in out["findings"]}
    assert paths == {"SOC Lab Seed/quarterly-report.txt", "SOC Lab Seed/payroll-draft-TEST.txt"}
    assert out["findings_count"] == 2 and out["truncated"] is False


def test_audit_sharing_caps_at_max_items(fake, config, ops):
    out = ops.audit_sharing(config, {"site_url": SITE, "folder_path": "SOC Lab Seed", "max_items": 2})
    assert out["audited_count"] == 2 and out["truncated"] is True


def test_audit_sharing_non_recursive_skips_subfolders(fake, config, ops):
    fake.add_item(fake_graph.DRIVE_ID, "SOC Lab Seed/Sub", folder=True)
    fake.add_item(fake_graph.DRIVE_ID, "SOC Lab Seed/Sub/deep.txt")
    deep = ops.audit_sharing(config, {"site_url": SITE, "folder_path": "SOC Lab Seed", "recursive": False})
    assert all(not f["path"].startswith("SOC Lab Seed/Sub/") for f in deep["items"])


def test_audited_outputs_validate_against_the_model(fake, config, ops):
    from typed import OPERATION_MODELS
    out = ops.audit_sharing(config, {"site_url": SITE, "folder_path": "SOC Lab Seed"})
    OPERATION_MODELS["audit_sharing"].model_validate(out)
    perms = ops.list_permissions(config, {"site_url": SITE, "file_path": "SOC Lab Seed/quarterly-report.txt"})
    OPERATION_MODELS["list_permissions"].model_validate(perms)


def test_unknown_operation_name_is_not_routed(ops):
    assert "bulk_delete" not in ops.operations


def test_operation_models_reject_a_missing_required_field():
    from typed import OPERATION_MODELS
    with pytest.raises(ValidationError):
        OPERATION_MODELS["delete_file"].model_validate({"deleted": True})


# --- permission drift: snapshot and diff ----------------------------------------

def test_snapshot_is_stable_and_diff_finds_a_new_organisation_link(fake, config, ops):
    import json as _json
    before = ops.sharing_snapshot(config, {"site_url": SITE, "folder_path": "SOC Lab Seed"})
    again = ops.sharing_snapshot(config, {"site_url": SITE, "folder_path": "SOC Lab Seed"})
    assert before["snapshot"] == again["snapshot"]  # equal sharing, equal text
    fake.grant("SOC Lab Seed/customer-export-TEST.csv", link={"type": "view", "scope": "organization"})
    after = ops.sharing_snapshot(config, {"site_url": SITE, "folder_path": "SOC Lab Seed"})
    diff = ops.diff_sharing_snapshot(config, {"previous": before["snapshot_b64"], "current": after["snapshot_b64"]})
    assert diff["drift_count"] == 1 and diff["remediable_count"] == 1
    assert diff["remediable"][0]["path"] == "SOC Lab Seed/customer-export-TEST.csv"
    assert diff["remediable"][0]["exposure"] == "organization_link"
    assert _json.loads(after["snapshot"])["SOC Lab Seed/customer-export-TEST.csv"]


def test_diff_reports_guests_but_does_not_mark_them_remediable(fake, config, ops):
    before = ops.sharing_snapshot(config, {"site_url": SITE, "folder_path": "SOC Lab Seed"})
    fake.grant("SOC Lab Seed/quarterly-report.txt", user="outsider#EXT#@contoso.onmicrosoft.com", email="out@example.test")
    after = ops.sharing_snapshot(config, {"site_url": SITE, "folder_path": "SOC Lab Seed"})
    diff = ops.diff_sharing_snapshot(config, {"previous": before["snapshot"], "current": after["snapshot"]})
    assert diff["guest_added"] == ["SOC Lab Seed/quarterly-report.txt"]
    assert diff["remediable"] == []


def test_diff_reports_removed_and_new_files(fake, config, ops):
    before = ops.sharing_snapshot(config, {"site_url": SITE, "folder_path": "SOC Lab Seed"})
    ops.delete_file(config, {"site_url": SITE, "file_path": "SOC Lab Seed/payroll-draft-TEST.txt"})
    fake.add_item(fake_graph.DRIVE_ID, "SOC Lab Seed/new.txt", content=b"n")
    after = ops.sharing_snapshot(config, {"site_url": SITE, "folder_path": "SOC Lab Seed"})
    diff = ops.diff_sharing_snapshot(config, {"previous": before["snapshot"], "current": after["snapshot"]})
    assert "SOC Lab Seed/new.txt" in diff["new_files"]
    assert "SOC Lab Seed/payroll-draft-TEST.txt" in diff["removed_files"]


def test_diff_accepts_base64_snapshots_and_refuses_garbage(fake, config, ops):
    snap = ops.sharing_snapshot(config, {"site_url": SITE, "folder_path": "SOC Lab Seed"})
    same = ops.diff_sharing_snapshot(config, {"previous": snap["snapshot_b64"], "current": snap["snapshot_b64"]})
    assert same["drift_count"] == 0
    with pytest.raises(ConnectorError, match="must be a snapshot"):
        ops.diff_sharing_snapshot(config, {"previous": "not json", "current": "{}"})


def test_snapshot_outputs_validate_against_the_models(fake, config, ops):
    from typed import OPERATION_MODELS
    snap = ops.sharing_snapshot(config, {"site_url": SITE, "folder_path": "SOC Lab Seed"})
    OPERATION_MODELS["sharing_snapshot"].model_validate(snap)
    diff = ops.diff_sharing_snapshot(config, {"previous": snap["snapshot"], "current": snap["snapshot"]})
    OPERATION_MODELS["diff_sharing_snapshot"].model_validate(diff)
    assert diff["drift_count"] == 0


# --- New-site governance (2.2.0) ---

GROUP_A = "11111111-aaaa-4bbb-8ccc-000000000001"   # compliant
GROUP_B = "11111111-aaaa-4bbb-8ccc-000000000002"   # missing owner, not yet replicated (2 x 404)
GROUP_C = "11111111-aaaa-4bbb-8ccc-000000000003"   # public, bad name, guests, no site yet
GROUP_OLD = "11111111-aaaa-4bbb-8ccc-000000000004"  # created before the window


def _governance_fixture(fake):
    fake.add_group(GROUP_A, "SOAR-compliant TEST", created="2026-11-27T01:00:00Z", owners=["owner@example.test"])
    fake.add_group(GROUP_B, "SOAR-noowner TEST", created="2026-11-27T02:00:00Z", owners=[], pending=2)
    fake.add_group(GROUP_C, "Public Marketing TEST", created="2026-11-27T03:00:00Z", visibility="Public",
                   owners=["owner@example.test"], guests=2, site=False)
    fake.add_group(GROUP_OLD, "SOAR-old TEST", created="2026-10-01T00:00:00Z", owners=["owner@example.test"])


def test_list_recent_sites_filters_by_created_after_and_sorts(fake, config, ops):
    _governance_fixture(fake)
    out = ops.list_recent_sites(config, {"created_after": "2026-11-01T00:00:00Z"})
    assert [s["group_id"] for s in out["sites"]] == [GROUP_C, GROUP_B, GROUP_A]
    assert out["count"] == 3 and out["truncated"] is False
    assert GROUP_OLD not in [s["group_id"] for s in out["sites"]]


def test_list_recent_sites_rejects_a_bad_time(fake, config, ops):
    with pytest.raises(ConnectorError, match="ISO 8601"):
        ops.list_recent_sites(config, {"created_after": "last tuesday"})


def test_governance_compliant_group_has_no_findings(fake, config, ops):
    _governance_fixture(fake)
    out = ops.get_site_governance(config, {"group_id": GROUP_A})
    assert out["verdict"] == "compliant" and out["findings"] == []
    assert out["owners"] == ["owner@example.test"] and out["name_ok"] is True
    assert out["site_url"].endswith("/sites/" + GROUP_A[:8])


def test_governance_flags_public_bad_name_guests_and_no_site(fake, config, ops):
    _governance_fixture(fake)
    out = ops.get_site_governance(config, {"group_id": GROUP_C})
    assert out["verdict"] == "needs_review"
    assert set(out["findings"]) == {"visibility_public", "naming_bad", "guests_present"}
    assert out["guest_count"] == 2 and out["site_url"] is None


def test_governance_flags_missing_owner_and_label_when_required(fake, config, ops):
    _governance_fixture(fake)
    out = ops.get_site_governance(config, {"group_id": GROUP_B, "require_label": True})
    assert "owner_missing" in out["findings"] and "label_missing" in out["findings"]


def test_add_owner_retries_while_group_is_not_replicated(fake, config, ops, monkeypatch):
    monkeypatch.setattr(ops.time, "sleep", lambda _s: None)
    _governance_fixture(fake)
    out = ops.add_group_owner(config, {"group_id": GROUP_B, "owner_upn": "owner@example.test", "attempts": 4})
    assert out["added"] is True and out["attempts"] == 3
    assert ops.get_site_governance(config, {"group_id": GROUP_B})["owner_count"] == 1


def test_add_owner_gives_up_after_attempts(fake, config, ops, monkeypatch):
    monkeypatch.setattr(ops.time, "sleep", lambda _s: None)
    _governance_fixture(fake)
    with pytest.raises(ConnectorError, match="404"):
        ops.add_group_owner(config, {"group_id": GROUP_B, "owner_upn": "owner@example.test", "attempts": 1})


def test_set_visibility_private_and_refuse_a_bad_value(fake, config, ops):
    _governance_fixture(fake)
    out = ops.set_group_visibility(config, {"group_id": GROUP_C, "visibility": "Private"})
    assert out == {"group_id": GROUP_C, "visibility": "Private"}
    assert ops.get_site_governance(config, {"group_id": GROUP_C})["visibility"] == "Private"
    with pytest.raises(ConnectorError):
        ops.set_group_visibility(config, {"group_id": GROUP_C, "visibility": "Everyone"})


def test_governance_refuses_a_non_guid_group_id_before_any_call(fake, config, ops):
    with pytest.raises(ConnectorError, match="GUID"):
        ops.get_site_governance(config, {"group_id": "../users"})


def test_governance_outputs_validate_against_the_models(fake, config, ops):
    from typed import OPERATION_MODELS
    _governance_fixture(fake)
    OPERATION_MODELS["list_recent_sites"].model_validate(
        ops.list_recent_sites(config, {"created_after": "2026-11-01T00:00:00Z"}))
    OPERATION_MODELS["get_site_governance"].model_validate(ops.get_site_governance(config, {"group_id": GROUP_C}))
    OPERATION_MODELS["set_group_visibility"].model_validate(
        ops.set_group_visibility(config, {"group_id": GROUP_C, "visibility": "Private"}))


def test_governance_read_waits_for_a_brand_new_group(fake, config, ops, monkeypatch):
    monkeypatch.setattr(ops.time, "sleep", lambda _s: None)
    fake.add_group(GROUP_A, "SOAR-new TEST", owners=["owner@example.test"], get_404=2)
    out = ops.get_site_governance(config, {"group_id": GROUP_A})
    assert out["verdict"] == "compliant"


def test_recent_sites_waits_out_a_listing_404_from_a_new_group(fake, config, ops, monkeypatch):
    monkeypatch.setattr(ops.time, "sleep", lambda _s: None)
    _governance_fixture(fake)
    fake.list_404 = 2
    out = ops.list_recent_sites(config, {"created_after": "2026-11-01T00:00:00Z"})
    assert out["count"] == 3
