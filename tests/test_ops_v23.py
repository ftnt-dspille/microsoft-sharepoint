"""Offline tests for the 2.3.0 operations (folders, move and copy, versions, list items,
chunked upload, generic Graph call) and the SHA-256 outputs. Real HTTP against tests/fake_graph.py."""
from __future__ import annotations

import hashlib

import pytest

import fake_graph
from conftest import ConnectorError, SITE

LIB = fake_graph.DRIVE_ID
SITE_ID = fake_graph.SITE_ID


def _base(extra=None):
    return {"site_url": SITE} | (extra or {})


# --- sha256 on the existing file operations ---------------------------------

def test_read_file_content_reports_sha256(fake, config, ops, monkeypatch):
    monkeypatch.setattr(ops, "store_attachment", lambda n, c: {"@id": "/api/3/attachments/x", "id": "x", "name": n})
    out = ops.read_file_content(config, _base({"file_path": "SOC Lab Seed/customer-export-TEST.csv"}))
    assert out["sha256"] == hashlib.sha256(b"name,ssn\n").hexdigest()


def test_upload_file_reports_sha256_of_what_it_sent(fake, config, ops, monkeypatch):
    monkeypatch.setattr(ops, "read_attachment", lambda ref: b"round trip")
    out = ops.upload_file(config, _base({"folder_path": "SOC Lab Seed", "file_name": "rt.txt", "attachment_id": "9"}))
    assert out["sha256"] == hashlib.sha256(b"round trip").hexdigest()


# --- create_folder -----------------------------------------------------------

def test_create_folder_under_a_folder(fake, config, ops):
    out = ops.create_folder(config, _base({"folder_path": "SOC Lab Seed", "folder_name": "Quarantine"}))
    assert out["path"] == "SOC Lab Seed/Quarantine" and out["isFolder"] is True
    assert fake.find(LIB, "SOC Lab Seed/Quarantine")["folder"] is True


def test_create_folder_conflict_fail_and_rename(fake, config, ops):
    ops.create_folder(config, _base({"folder_path": "SOC Lab Seed", "folder_name": "Dup"}))
    with pytest.raises(ConnectorError, match="409"):
        ops.create_folder(config, _base({"folder_path": "SOC Lab Seed", "folder_name": "Dup"}))
    out = ops.create_folder(config, _base({"folder_path": "SOC Lab Seed", "folder_name": "Dup",
                                           "conflict_behavior": "rename"}))
    assert out["name"] == "Dup (1)"


def test_create_folder_refuses_nested_names_and_traversal(config, ops):
    with pytest.raises(ConnectorError):
        ops.create_folder(config, _base({"folder_path": "", "folder_name": "a/b"}))
    with pytest.raises(ConnectorError):
        ops.create_folder(config, _base({"folder_path": "", "folder_name": ".."}))


def test_create_folder_missing_parent_is_an_error(fake, config, ops):
    with pytest.raises(ConnectorError, match="404"):
        ops.create_folder(config, _base({"folder_path": "No Such Folder", "folder_name": "x"}))


# --- move_item ---------------------------------------------------------------

def test_move_item_into_a_folder_and_rename(fake, config, ops):
    ops.create_folder(config, _base({"folder_path": "", "folder_name": "Archive2"}))
    out = ops.move_item(config, _base({"file_path": "SOC Lab Seed/macro-invoice-TEST.txt",
                                       "destination_folder_path": "Archive2", "new_name": "inv.txt"}))
    assert out["path"] == "Archive2/inv.txt"
    assert out["previous_path"] == "SOC Lab Seed/macro-invoice-TEST.txt"
    assert fake.find(LIB, "Archive2/inv.txt") is not None
    assert fake.find(LIB, "SOC Lab Seed/macro-invoice-TEST.txt") is None


def test_move_item_to_the_library_root(fake, config, ops):
    out = ops.move_item(config, _base({"file_path": "SOC Lab Seed/quarterly-report.txt"}))
    assert out["path"] == "quarterly-report.txt"


def test_move_item_destination_must_be_a_folder(fake, config, ops):
    with pytest.raises(ConnectorError, match="not a folder"):
        ops.move_item(config, _base({"file_path": "SOC Lab Seed/quarterly-report.txt",
                                     "destination_folder_path": "SOC Lab Seed/payroll-draft-TEST.txt"}))


# --- copy_item ---------------------------------------------------------------

def test_copy_item_waits_for_the_monitor(fake, config, ops):
    ops.create_folder(config, _base({"folder_path": "", "folder_name": "CopyTo"}))
    out = ops.copy_item(config, _base({"file_path": "SOC Lab Seed/quarterly-report.txt",
                                       "destination_folder_path": "CopyTo"}))
    assert out["status"] == "completed"
    assert out["new_item"]["path"] == "CopyTo/quarterly-report.txt"
    assert fake.find(LIB, "SOC Lab Seed/quarterly-report.txt") is not None  # source kept


def test_copy_item_without_wait_returns_accepted(fake, config, ops):
    out = ops.copy_item(config, _base({"file_path": "SOC Lab Seed/quarterly-report.txt", "wait": False}))
    assert out["status"] == "accepted" and out["new_item"] is None


def test_copy_item_refuses_a_monitor_on_a_foreign_host(fake, config, ops):
    fake.foreign_monitor = True
    with pytest.raises(ConnectorError, match="outside Graph and the site"):
        ops.copy_item(config, _base({"file_path": "SOC Lab Seed/quarterly-report.txt"}))
    fake.foreign_monitor = False


def test_copy_item_refuses_a_folder(fake, config, ops):
    with pytest.raises(ConnectorError, match="is a folder"):
        ops.copy_item(config, _base({"file_path": "SOC Lab Seed"}))


# --- list_versions -----------------------------------------------------------

def test_list_versions_returns_the_history(fake, config, ops):
    out = ops.list_versions(config, _base({"file_path": "SOC Lab Seed/quarterly-report.txt"}))
    assert out["count"] == 2 and out["items"][0]["id"] == "2.0"
    assert out["items"][0]["lastModifiedBy"] == "Lab Admin"


def test_list_versions_refuses_a_folder(fake, config, ops):
    with pytest.raises(ConnectorError, match="only files have versions"):
        ops.list_versions(config, _base({"file_path": "SOC Lab Seed"}))


def test_list_versions_limit_caps_the_history(fake, config, ops):
    out = ops.list_versions(config, _base({"file_path": "SOC Lab Seed/quarterly-report.txt", "limit": 1}))
    assert out["count"] == 1 and out["items"][0]["id"] == "2.0"


# --- list items --------------------------------------------------------------

def test_list_item_create_get_update_round_trip(fake, config, ops):
    created = ops.create_list_item(config, _base({"list_name": "SOC Tracker",
                                                  "fields": '{"Title": "Case 1", "Severity": "High"}'}))
    assert created["fields"]["Title"] == "Case 1" and created["list_name"] == "SOC Tracker"
    got = ops.get_list_item(config, _base({"list_name": "soc_tracker", "item_id": created["id"]}))
    assert got["fields"]["Severity"] == "High"
    upd = ops.update_list_item(config, _base({"list_name": "SOC Tracker", "item_id": created["id"],
                                              "fields": {"Severity": "Low"}}))
    assert upd["updated_fields"] == ["Severity"]
    assert upd["fields"]["Severity"] == "Low" and upd["fields"]["Title"] == "Case 1"


def test_list_item_unknown_list_and_bad_fields_are_errors(fake, config, ops):
    with pytest.raises(ConnectorError, match="No list named"):
        ops.get_list_item(config, _base({"list_name": "Nope", "item_id": "1"}))
    with pytest.raises(ConnectorError, match="JSON object"):
        ops.create_list_item(config, _base({"list_name": "SOC Tracker", "fields": "[1, 2]"}))
    with pytest.raises(ConnectorError, match="JSON object"):
        ops.create_list_item(config, _base({"list_name": "SOC Tracker", "fields": "not json"}))


def test_update_list_item_missing_item_is_an_error(fake, config, ops):
    with pytest.raises(ConnectorError, match="404"):
        ops.update_list_item(config, _base({"list_name": "SOC Tracker", "item_id": "999", "fields": {"Title": "x"}}))


# --- chunked upload ----------------------------------------------------------

KIB = 1024


def test_upload_large_sends_fragments_and_verifies_bytes(fake, config, ops, monkeypatch):
    payload = bytes(range(256)) * (700 * KIB // 256 + 1)
    payload = payload[: 700 * KIB]
    monkeypatch.setattr(ops, "read_attachment", lambda ref: payload)
    out = ops.upload_file_large(config, _base({"folder_path": "SOC Lab Seed", "file_name": "big.bin",
                                               "attachment_id": "1", "chunk_size_kb": 320}))
    assert out["chunks"] == 3 and out["bytes"] == len(payload)
    assert out["sha256"] == hashlib.sha256(payload).hexdigest()
    assert fake.find(LIB, "SOC Lab Seed/big.bin")["content"] == payload
    assert fake.sessions == {}


def test_upload_large_rejects_chunk_sizes_that_are_not_320_multiples(config, ops, monkeypatch):
    monkeypatch.setattr(ops, "read_attachment", lambda ref: b"x")
    with pytest.raises(ConnectorError, match="multiple of 320"):
        ops.upload_file_large(config, _base({"file_name": "a.bin", "attachment_id": "1", "chunk_size_kb": 100}))


def test_upload_large_fragment_failure_cancels_the_session(fake, config, ops, monkeypatch):
    monkeypatch.setattr(ops, "read_attachment", lambda ref: b"y" * (700 * KIB))
    fake.fail_upload_at = 320 * KIB
    with pytest.raises(ConnectorError, match="forced fragment failure"):
        ops.upload_file_large(config, _base({"file_name": "f.bin", "attachment_id": "1", "chunk_size_kb": 320}))
    assert fake.sessions == {}


def test_upload_large_refuses_an_upload_url_on_a_foreign_host(fake, config, ops, monkeypatch):
    monkeypatch.setattr(ops, "read_attachment", lambda ref: b"z" * 10)
    fake.foreign_upload = True
    with pytest.raises(ConnectorError, match="outside Graph and the site"):
        ops.upload_file_large(config, _base({"file_name": "g.bin", "attachment_id": "1"}))
    fake.foreign_upload = False


def test_upload_large_empty_attachment_is_refused(fake, config, ops, monkeypatch):
    monkeypatch.setattr(ops, "read_attachment", lambda ref: b"")
    with pytest.raises(ConnectorError, match="empty"):
        ops.upload_file_large(config, _base({"file_name": "e.bin", "attachment_id": "1"}))


# --- generic Graph call -------------------------------------------------------

def test_execute_api_request_get_returns_the_body(fake, config, ops):
    out = ops.execute_api_request(config, {"method": "GET", "endpoint": "/sites/%s/lists" % SITE_ID})
    assert out["status_code"] == 200 and out["ok"] is True
    assert isinstance(out["body"], dict) and out["body"]["value"]


def test_execute_api_request_returns_graph_errors_as_data(fake, config, ops):
    out = ops.execute_api_request(config, {"method": "GET", "endpoint": "/sites/nope/unknown"})
    assert out["status_code"] == 404 and out["ok"] is False
    assert "error" in out["body"]


def test_execute_api_request_accepts_a_full_graph_url_and_query(fake, config, ops):
    from sharepoint_v2 import auth
    out = ops.execute_api_request(config, {"method": "GET",
                                           "endpoint": auth.GRAPH_BASE + "/sites/%s/lists" % SITE_ID,
                                           "query_params": '{"$top": "1"}'})
    assert out["ok"] is True and out["endpoint"] == "/sites/%s/lists" % SITE_ID


def test_execute_api_request_refuses_foreign_hosts_and_bad_methods(config, ops):
    with pytest.raises(ConnectorError, match="Graph v1.0 path"):
        ops.execute_api_request(config, {"method": "GET", "endpoint": "https://evil.example.test/steal"})
    with pytest.raises(ConnectorError, match="one of"):
        ops.execute_api_request(config, {"method": "TRACE", "endpoint": "/sites/root"})


def test_upload_file_refuses_a_missing_folder(fake, config, ops, monkeypatch):
    monkeypatch.setattr(ops, "read_attachment", lambda ref: b"x")
    with pytest.raises(ConnectorError, match="404"):
        ops.upload_file(config, _base({"folder_path": "No Such Quarantine", "file_name": "a.txt",
                                       "attachment_id": "1"}))
    assert fake.find(LIB, "No Such Quarantine/a.txt") is None
    assert fake.find(LIB, "No Such Quarantine") is None


def test_upload_large_refuses_a_missing_folder(fake, config, ops, monkeypatch):
    monkeypatch.setattr(ops, "read_attachment", lambda ref: b"x" * 10)
    with pytest.raises(ConnectorError, match="404"):
        ops.upload_file_large(config, _base({"folder_path": "No Such Quarantine", "file_name": "b.bin",
                                             "attachment_id": "1"}))
