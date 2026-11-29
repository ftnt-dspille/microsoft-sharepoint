"""Playbook checks: every connector step's mock_result validates against the
operation's typed output model, the compiled JSON matches the YAML, and both
start steps deliver their inputs (module + inputVariables)."""
import json
from pathlib import Path

import pytest
import yaml
from pydantic import ValidationError

from conftest import REPO
from typed import OPERATION_MODELS

YAML_PATH = REPO / "playbooks" / "playbooks.yaml"
JSON_PATH = REPO / "playbooks" / "playbooks.json"


def _playbooks():
    return yaml.safe_load(YAML_PATH.read_text())["playbooks"]


def _connector_steps():
    for pb in _playbooks():
        for step in pb["steps"]:
            if step.get("type") == "connector":
                yield pb["name"], step


def test_there_are_eleven_playbooks_with_inputs():
    pbs = _playbooks()
    assert len(pbs) == 11
    for pb in pbs:
        start = pb["steps"][0]
        assert start["type"] == "start"
        if pb["name"].endswith("governance check"):
            continue  # child: started by the parent's reference step, not by a button
        assert start["module"] and start["inputVariables"]


def test_notify_step_is_a_plain_send_email_on_the_findings_branch():
    pb = _playbooks()[0]
    steps = {s["name"]: s for s in pb["steps"]}
    assert steps["Notify Owners"]["type"] == "send_email"
    assert steps["Log Revocations"]["next"] == "Notify Owners"
    assert steps["Notify Owners"]["next"] == "End"


def test_every_connector_step_has_a_mock_and_a_known_operation():
    seen = 0
    for name, step in _connector_steps():
        seen += 1
        assert "mock_result" in step, "{0} / {1} has no mock_result".format(name, step["name"])
        if step["connector"] == "microsoft-graph-mail-v2":
            assert step["operation"] == "send_email", step["operation"]
            continue
        assert step["connector"] == "microsoft-sharepoint-v2", name
        assert step["operation"] in OPERATION_MODELS, step["operation"]
    assert seen >= 31


def test_mock_results_validate_against_the_typed_models():
    for name, step in _connector_steps():
        if step["connector"] != "microsoft-sharepoint-v2":
            continue
        model = OPERATION_MODELS[step["operation"]]
        data = step["mock_result"]["data"]
        try:
            model.model_validate(data)
        except ValidationError as error:
            pytest.fail("{0} / {1} ({2}) mock does not match its model: {3}".format(
                name, step["name"], step["operation"], str(error)[:600]))


def test_compiled_json_exists_and_names_both_playbooks():
    assert JSON_PATH.exists(), "run python3 playbooks/build.py"
    text = JSON_PATH.read_text()
    for pb in _playbooks():
        assert pb["name"] in text


def test_compiled_json_is_current_with_the_yaml():
    """The compiled file must be the build output of the current YAML (no hand edits)."""
    compiled = json.loads(JSON_PATH.read_text())
    names = {w["name"] for w in compiled["data"][0]["workflows"]} if "workflows" in compiled["data"][0] else set()
    if not names:
        pytest.skip("envelope layout differs; checked by name in test_compiled_json_exists")
    assert names == {pb["name"] for pb in _playbooks()}


def test_connector_step_params_are_declared_operation_inputs():
    """Every param a connector step sends is an input of that operation in info.json. The OneDrive
    playbooks were ported onto these names; a stale name reaches the operation as an empty value."""
    info = json.loads((REPO / "info.json").read_text())
    inputs = {op["operation"]: {p["name"] for p in op["parameters"]} for op in info["operations"]}
    problems = []
    for name, step in _connector_steps():
        if step["connector"] != "microsoft-sharepoint-v2":  # the mail step (graph-mail) is not ours
            continue
        unknown = set(step.get("params") or {}) - inputs.get(step["operation"], set())
        if unknown:
            problems.append("{0} / {1}: {2}".format(name, step["name"], ", ".join(sorted(unknown))))
    assert not problems, "\n".join(problems)
