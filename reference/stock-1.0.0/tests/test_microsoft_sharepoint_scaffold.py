"""Auto-generated smoke tests by fsr-toolkit scaffold-tests.

Each op declared in info.json gets a parametrized test that:
  1. Runs the connector's operation under requests_mock with corpus fixtures.
  2. Skips ops with no corpus coverage (status no_request / no_fixture / skipped).
  3. Fails on exception or URL mismatch.

Run offline with:
  pytest microsoft-sharepoint/tests/test_scaffold.py
"""
from __future__ import annotations

import sys
from pathlib import Path

import pytest

_CONN_DIR = Path(__file__).resolve().parent.parent
_REPO_ROOT = _CONN_DIR.parent.parent
sys.path.insert(0, str(_REPO_ROOT))
sys.path.insert(0, str(_REPO_ROOT / "api_examples_catalog"))

from connector_building.validator.rung2 import run_rung2  # noqa: E402


@pytest.fixture(scope="module")
def _report():
    return run_rung2(_CONN_DIR, require_vendor=False)


_OPS = ['delete_file', 'edit_file', 'get_folder_file_list', 'get_list', 'read_file_content', 'upload_file']


@pytest.mark.parametrize("op_name", _OPS)
def test_op_smoke(_report, op_name):
    run = next((r for r in _report.runs if r.operation == op_name), None)
    if run is None:
        pytest.skip(f"{op_name}: not present in rung-2 report (no endpoint mapping?)")
    if run.status in ("no_request", "no_fixture", "skipped"):
        pytest.skip(f"{op_name}: {run.note}")
    assert run.status != "error", (
        f"{op_name} raised {run.exception}\n{run.traceback or ''}"
    )
    assert run.status != "url_mismatch", (
        f"{op_name} hit URL(s) that did not match the corpus fixture path"
    )
