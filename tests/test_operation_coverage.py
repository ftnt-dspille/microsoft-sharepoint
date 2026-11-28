"""Coverage gate: every operation in info.json needs a typed output model, a sanitised live
success mock (fixtures/live/<op>.json, validated against the model), an error mock
(fixtures/live/errors/<op>.json) and at least one offline test that calls it.

A new operation that lacks any of these fails this test, so the bar cannot silently slip.
"""
from __future__ import annotations

import json
import re

from conftest import REPO
from typed import OPERATION_MODELS

FIX = REPO / "fixtures" / "live"
OPS = [o["operation"] for o in json.loads((REPO / "info.json").read_text())["operations"]]

# Documented live exceptions for SUCCESS mocks only. Empty since 2.3.1: the list writes were captured live
# on a scratch list created with Sites.Manage.All. Add an entry only with a documented reason.
BLOCKED_LIVE = {}


def _test_text() -> str:
    parts = []
    for path in (REPO / "tests").glob("test_*.py"):
        if path.name != "test_operation_coverage.py":
            parts.append(path.read_text())
    return "\n".join(parts)


def test_every_operation_has_a_typed_output_model():
    missing = [op for op in OPS if op not in OPERATION_MODELS]
    assert not missing, "no output model for: " + ", ".join(missing)


def test_every_operation_has_a_live_success_mock_that_validates():
    problems = []
    for op in OPS:
        if op in BLOCKED_LIVE:
            continue
        path = FIX / (op + ".json")
        if not path.exists():
            problems.append(op + ": no fixtures/live/%s.json" % op)
            continue
        try:
            OPERATION_MODELS[op].model_validate(json.loads(path.read_text()))
        except Exception as error:  # pydantic ValidationError and JSON errors
            problems.append("%s: mock does not validate (%s)" % (op, str(error).splitlines()[0][:120]))
    assert not problems, "\n".join(problems)


def test_every_operation_has_an_error_mock():
    problems = []
    for op in OPS:  # blocked ops still need a live error mock: the failure text is captured live
        path = FIX / "errors" / (op + ".json")
        if not path.exists():
            problems.append(op + ": no fixtures/live/errors/%s.json" % op)
            continue
        data = json.loads(path.read_text())
        if not isinstance(data.get("error"), str) or not data["error"]:
            problems.append(op + ": error mock has no error text")
        if data.get("source") not in ("live", "offline-fake"):
            problems.append(op + ": error mock must say source live or offline-fake")
    assert not problems, "\n".join(problems)


def test_every_operation_is_called_by_an_offline_test():
    text = _test_text()
    untested = [op for op in OPS
                if not re.search(r"ops\.%s\(|operations\[\"%s\"\]|\"%s\"" % (op, op, op), text)]
    assert not untested, "no offline test calls: " + ", ".join(untested)


def test_blocked_exceptions_are_real_and_explained():
    assert all(reason.strip() for reason in BLOCKED_LIVE.values())
    assert set(BLOCKED_LIVE) <= set(OPS)


STATUS_DIR = FIX / "errors" / "status"


def test_every_operation_has_error_mocks_for_401_403_404_429():
    """Each op names a source (live = produced by the tenant in the sweep, synthetic = labelled) for each HTTP class."""
    problems = []
    for op in OPS:
        path = STATUS_DIR / (op + ".json")
        if not path.exists():
            problems.append(op + ": no fixtures/live/errors/status/%s.json" % op)
            continue
        classes = json.loads(path.read_text()).get("classes", {})
        for code in ("401", "403", "404", "429"):
            row = classes.get(code)
            if not row:
                problems.append("%s: no %s mock" % (op, code))
            elif row.get("source") not in ("live", "synthetic"):
                problems.append("%s: %s mock must say source live or synthetic" % (op, code))
            elif code not in str(row.get("error") or ""):
                problems.append("%s: %s mock text does not name the status" % (op, code))
    assert not problems, "\n".join(problems)
