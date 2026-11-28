"""Offline tests for the unified drive target (4.0.2): drive_id, user_id or site_url + library.

They cover what the OneDrive connector used to do (drive listing, user drives, version restore,
cross-drive copy) through the same operations SharePoint uses, against the loopback Graph fake.
"""
from __future__ import annotations

import pytest

import fake_graph
from conftest import ConnectorError, REPO

SITE = "https://contoso.sharepoint.com/sites/lab-site"
USER = fake_graph.USER_ID


def test_list_drives_of_a_user_and_of_a_site(fake, config, ops):
    by_user = ops.list_drives(config, {"user_id": USER})
    assert by_user["count"] == 1 and by_user["items"][0]["driveType"] == "personal"
    by_site = ops.list_drives(config, {"site_url": SITE})
    assert by_site["count"] == 2
    assert {d["name"] for d in by_site["items"]} == {"Documents", "Archive"}


def test_list_drives_needs_a_user_or_a_site(config, ops):
    with pytest.raises(ConnectorError, match="Specify user_id or site_url"):
        ops.list_drives(config, {})


def test_get_drive_by_id_user_and_library(fake, config, ops):
    assert ops.get_drive(config, {"drive_id": fake_graph.DRIVE_ID})["name"] == "Documents"
    assert ops.get_drive(config, {"user_id": USER})["id"] == fake_graph.USER_DRIVE_ID
    assert ops.get_drive(config, {"site_url": SITE, "library": "Archive"})["id"] == fake_graph.LIB_DRIVE_ID


def test_drive_id_wins_over_user_and_site(fake, config, ops):
    out = ops.list_folder(config, {"drive_id": fake_graph.DRIVE_ID, "user_id": USER,
                                   "site_url": SITE, "library": "Archive", "folder_path": "SOC Lab Seed"})
    assert out["drive_id"] == fake_graph.DRIVE_ID


def test_a_target_is_required(config, ops):
    with pytest.raises(ConnectorError, match="Specify drive_id, user_id, or site_url"):
        ops.list_folder(config, {"folder_path": "SOC Lab Seed"})


def test_user_target_lists_the_personal_drive(fake, config, ops):
    fake.add_item(fake_graph.USER_DRIVE_ID, "Handoff", folder=True)
    fake.add_item(fake_graph.USER_DRIVE_ID, "Handoff/notes.txt", content=b"n")
    out = ops.list_folder(config, {"user_id": USER, "folder_path": "Handoff"})
    assert out["drive_id"] == fake_graph.USER_DRIVE_ID and out["count"] == 1


def test_restore_version_reports_the_restored_version(fake, config, ops):
    out = ops.restore_version(config, {"site_url": SITE, "file_path": "SOC Lab Seed/quarterly-report.txt",
                                       "version_id": "1.0"})
    assert out == {"restored": True, "file_path": "SOC Lab Seed/quarterly-report.txt",
                   "version_id": "1.0", "driveId": fake_graph.DRIVE_ID}


def test_restore_version_needs_a_version_id(fake, config, ops):
    with pytest.raises(ConnectorError, match="version_id is required"):
        ops.restore_version(config, {"site_url": SITE, "file_path": "SOC Lab Seed/quarterly-report.txt"})


def test_restore_version_of_a_missing_file_is_an_error(fake, config, ops):
    with pytest.raises(ConnectorError, match="itemNotFound"):
        ops.restore_version(config, {"site_url": SITE, "file_path": "SOC Lab Seed/nope.txt", "version_id": "1.0"})


def test_copy_across_drives_writes_the_bytes_to_the_destination(fake, config, ops):
    out = ops.copy_item(config, {"site_url": SITE, "file_path": "SOC Lab Seed/quarterly-report.txt",
                                 "dst_user_id": USER, "destination_folder_path": ""})
    assert out["status"] == "completed"
    assert out["destination_drive_id"] == fake_graph.USER_DRIVE_ID
    assert fake.find(fake_graph.USER_DRIVE_ID, "quarterly-report.txt") is not None


def test_copy_across_drives_needs_an_existing_destination_folder(fake, config, ops):
    with pytest.raises(ConnectorError, match="itemNotFound"):
        ops.copy_item(config, {"site_url": SITE, "file_path": "SOC Lab Seed/quarterly-report.txt",
                               "dst_user_id": USER, "destination_folder_path": "No Such Folder"})


def test_copy_with_the_same_destination_drive_stays_a_server_side_copy(fake, config, ops):
    out = ops.copy_item(config, {"site_url": SITE, "file_path": "SOC Lab Seed/quarterly-report.txt",
                                 "dst_site_url": SITE, "destination_folder_path": "SOC Lab Seed",
                                 "new_name": "copy-same-drive.txt"})
    assert out["driveId"] == fake_graph.DRIVE_ID
    assert "destination_drive_id" not in out


def test_search_is_scoped_to_the_drive_web_url(fake, config, ops):
    ops.search_files(config, {"drive_id": fake_graph.DRIVE_ID, "query": "quarterly"})
    query = fake.search_bodies[-1]["requests"][0]["query"]["queryString"]
    assert 'path:"https://contoso.sharepoint.com/sites/lab-site/Shared%20Documents"' in query


def test_every_parameter_an_operation_reads_is_declared_in_info():
    """A parameter read by operations.py but missing from info.json is invisible to FortiSOAR's
    picker and to the compiler (it rejects the playbook step). Read the names from the code."""
    import ast
    import json
    from conftest import REPO

    tree = ast.parse((REPO / "operations.py").read_text())
    readers = {"_text", "_int", "_bool", "_choice", "_json_object", "_name_part", "_snapshot_param", "_object"}
    functions = {n.name: n for n in tree.body if isinstance(n, ast.FunctionDef)}
    op_table = next(n.value for n in tree.body if isinstance(n, ast.Assign)
                    and getattr(n.targets[0], "id", "") == "operations" and isinstance(n.value, ast.Dict))
    declared = {o["operation"]: {p["name"] for p in o["parameters"]}
                for o in json.loads((REPO / "info.json").read_text())["operations"]}
    problems = {}
    for key, value in zip(op_table.keys, op_table.values):
        read = set()
        for node in ast.walk(functions[value.id]):
            if (isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id in readers
                    and len(node.args) >= 2 and isinstance(node.args[1], ast.Constant)):
                read.add(node.args[1].value)
        missing = read - declared[key.value]
        if missing:
            problems[key.value] = sorted(missing)
    assert not problems, problems


# --- behaviour ported from microsoft-onedrive 3.0.0 (the operations that still exist) ---------

def test_unknown_user_drive_is_a_clear_graph_error(fake, config, ops):
    with pytest.raises(ConnectorError):
        ops.list_folder(config, {"user_id": "no-such-user-guid", "folder_path": "SOC Lab Seed"})


def test_path_traversal_is_refused_before_any_call(fake, config, ops):
    before = len(fake.graph_calls)
    with pytest.raises(ConnectorError):
        ops.get_file_metadata(config, {"site_url": SITE, "file_path": "SOC Lab Seed/../secret.txt"})
    assert len(fake.graph_calls) == before


def test_upload_under_a_file_is_refused(fake, config, ops, monkeypatch):
    import sharepoint_v2.operations as impl
    monkeypatch.setattr(impl, "read_attachment", lambda ref: b"x")
    with pytest.raises(ConnectorError, match="is not a folder"):
        ops.upload_file(config, {"site_url": SITE, "folder_path": "SOC Lab Seed/quarterly-report.txt",
                                 "file_name": "x.txt", "attachment_id": "1"})


def test_download_refuses_a_folder(fake, config, ops, monkeypatch):
    with pytest.raises(ConnectorError, match="is a folder"):
        ops.read_file_content(config, {"site_url": SITE, "file_path": "SOC Lab Seed"})


def test_copy_refuses_a_folder(fake, config, ops):
    with pytest.raises(ConnectorError, match="is a folder"):
        ops.copy_item(config, {"site_url": SITE, "file_path": "SOC Lab Seed"})


def test_delete_removes_the_file(fake, config, ops):
    out = ops.delete_file(config, {"drive_id": fake_graph.DRIVE_ID, "file_path": "SOC Lab Seed/macro-invoice-TEST.txt"})
    assert out["deleted"] is True
    assert "SOC Lab Seed/macro-invoice-TEST.txt" not in [i["path"] for i in fake.items.values()
                                                       if i["drive"] == fake_graph.DRIVE_ID]


def test_search_folder_comes_from_the_web_url_when_parent_reference_is_missing(ops):
    hit = {"webUrl": "https://contoso.sharepoint.com/sites/lab-site/Shared%20Documents/A/B/f.txt"}
    assert ops._path_from_parent(hit, "https://contoso.sharepoint.com/sites/lab-site/Shared%20Documents") == "A/B"
    assert ops._path_from_parent({"webUrl": "https://other/x/f.txt"}, "https://contoso.sharepoint.com/x") == ""


def test_library_dropdown_operation_returns_plain_names(fake, config, ops):
    """The Document Library dropdown (apiOperation) needs a plain list of strings, not objects."""
    names = ops.list_site_libraries(config, {"site_url": SITE})
    assert names == ["Documents", "Archive"]
    assert all(isinstance(n, str) for n in names)


def test_library_parameter_names_its_dropdown_and_the_dropdown_op_is_hidden():
    import json
    info = json.loads((REPO / "info.json").read_text())
    ops_by = {o["operation"]: o for o in info["operations"]}
    assert ops_by["list_site_libraries"].get("visible") is False
    for op in info["operations"]:
        for param in op["parameters"]:
            if param["name"] == "library":
                assert param.get("apiOperation") == "list_site_libraries", op["operation"]
                assert param.get("apiOnchange") is True, op["operation"]


def test_search_hit_for_a_file_is_not_a_folder(ops):
    """Search hits are rebuilt with "folder": None on files; the folder flag must test the value."""
    item = ops._item_out({'id': 'f1', 'name': 'one.txt', 'file': {'mimeType': 'text/plain'}, 'folder': None})
    assert item['isFolder'] is False
    folder = ops._item_out({'id': 'd1', 'name': 'Reports', 'folder': {'childCount': 3}, 'file': None})
    assert folder['isFolder'] is True and folder['childCount'] == 3
