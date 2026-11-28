"""Offline test fixtures for the Microsoft SharePoint connector.

- Stubs the FortiSOAR connector SDK modules the connector imports.
- Registers the repo root as the importable package ``sharepoint_v2`` so the
  relative imports in the connector work outside the platform.
- Starts tests/fake_graph.py on a loopback port and points the connector's
  login and Graph base at it. Every request goes over real HTTP.
"""
from __future__ import annotations

import importlib
import sys
import types
from pathlib import Path

import pytest

REPO = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(Path(__file__).resolve().parent))

saved_configs: list = []


def _stub(name, **attrs):
    if name in sys.modules:
        return sys.modules[name]
    mod = types.ModuleType(name)
    mod.__dict__.update(attrs)
    sys.modules[name] = mod
    return mod


class ConnectorError(Exception):
    pass


def get_logger(name):
    import logging
    return logging.getLogger(name)


class Connector:  # base class stub
    pass


_stub("connectors")
_stub("connectors.core")
_stub("connectors.core.connector", ConnectorError=ConnectorError, get_logger=get_logger, Connector=Connector)
_stub("connectors.core.utils",
      update_connnector_config=lambda name, version, config, config_id: saved_configs.append(
          {"connector_name": name, "connector_version": version, "config_id": config_id,
           "keys": sorted(config.keys())}))
_stub("connectors.cyops_utilities")
_stub("connectors.cyops_utilities.builtins", download_file_from_cyops=lambda iri: {})
_stub("integrations")
_stub("integrations.crudhub", make_request=lambda *a, **k: {}, make_file_upload_request=lambda *a, **k: {})

pkg = types.ModuleType("sharepoint_v2")
pkg.__path__ = [str(REPO)]
sys.modules["sharepoint_v2"] = pkg

import fake_graph  # noqa: E402

from sharepoint_v2 import auth, graph  # noqa: E402


@pytest.fixture(scope="session")
def server():
    srv, base = fake_graph.start()
    yield srv, base
    srv.shutdown()


@pytest.fixture
def fake(server, monkeypatch):
    _srv, base = server
    fake_graph.STATE.reset()
    monkeypatch.setattr(auth, "LOGIN_HOST", base)
    monkeypatch.setattr(auth, "GRAPH_BASE", base + "/v1.0")
    monkeypatch.setattr(auth, "update_connnector_config",
                        lambda name, version, config, config_id: saved_configs.append(
                            {"connector_name": name, "connector_version": version, "config_id": config_id}))
    saved_configs.clear()
    return fake_graph.STATE


@pytest.fixture
def config():
    return {"tenant_id": fake_graph.TENANT, "client_id": "app-client-id",
            "client_secret": fake_graph.GOOD_SECRET,
            "site_url": "https://contoso.sharepoint.com/sites/lab-site",
            "verify_ssl": True, "timeout": 10, "search_region": "NAM"}


@pytest.fixture
def ops():
    return importlib.import_module("sharepoint_v2.operations")


@pytest.fixture
def connector_info():
    return {"connector_name": "microsoft-sharepoint-v2", "connector_version": __import__("json").loads((REPO / "info.json").read_text())["version"], "config_id": "cfg-1"}


SITE = "https://contoso.sharepoint.com/sites/lab-site"
