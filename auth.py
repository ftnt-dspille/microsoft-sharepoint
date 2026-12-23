"""Application-only Microsoft Graph authentication for the SharePoint connector.

Client credentials against Entra ID, scope https://graph.microsoft.com/.default.
The app registration needs Sites.ReadWrite.All and Files.ReadWrite.All (admin
consent). The access token is cached in the connector configuration between
playbook runs, the same way the official Fortinet Microsoft connectors do it
(connectors.core.utils.update_connnector_config; note the triple n).

Version 2.0.0 replaces the legacy SharePoint ACS app-only flow of 1.0.0, which
cannot be used on tenants created after Microsoft retired appinv.aspx.
"""

from __future__ import annotations

import time
from urllib.parse import urlsplit

import requests
from connectors.core.connector import ConnectorError, get_logger

try:
    from connectors.core.utils import update_connnector_config
except ImportError:  # offline tests and local tooling
    def update_connnector_config(*args, **kwargs):
        raise ConnectorError('update_connnector_config is unavailable outside FortiSOAR')

logger = get_logger('microsoft-sharepoint-v2')

LOGIN_HOST = 'https://login.microsoftonline.com'
GRAPH_BASE = 'https://graph.microsoft.com/v1.0'
GRAPH_SCOPE = 'https://graph.microsoft.com/.default'
TOKEN_SKEW_SECONDS = 120


def override_base(value, default: str, label: str) -> str:
    """The base URL of an optional override field. Empty means the real service (``default``); anything else
    must be an http(s) URL with no credentials, query or fragment, so a mock server or proxy can stand in."""
    value = str(value or '').strip()
    if not value:
        return default
    try:
        parts = urlsplit(value)
        valid = (parts.scheme in ('http', 'https') and bool(parts.hostname) and not parts.username
                 and not parts.password and not parts.query and not parts.fragment)
    except ValueError:
        valid = False
    if not valid:
        raise ConnectorError('%s must be an http or https URL without credentials, query or fragment: %r'
                             % (label, value))
    return value.rstrip('/')


def login_base(config: dict | None) -> str:
    return override_base((config or {}).get('auth_base_url'), LOGIN_HOST, 'Authority base URL (override)')


def graph_base_for(config: dict | None) -> str:
    """The Graph v1.0 base: the real one, or the override URL (host and any path prefix) plus /v1.0."""
    value = (config or {}).get('api_base_url')
    if not str(value or '').strip():
        return GRAPH_BASE
    return override_base(value, '', 'API base URL (override)') + '/v1.0'


def persist(config: dict, connector_info: dict | None, updates: dict) -> None:
    """Keep auth state in place and, when the platform gives us the ids, on the box."""
    config.update(updates)
    if not connector_info:
        return
    name = connector_info.get('connector_name')
    version = connector_info.get('connector_version')
    config_id = connector_info.get('config_id') or config.get('config_id')
    if not (name and version and config_id):
        return
    try:
        update_connnector_config(name, version, config, config_id)
    except Exception as error:  # a failed cache write must never fail an operation
        logger.error('Could not persist token cache: {0}'.format(error))


def _tenant(config: dict) -> str:
    tenant = str(config.get('tenant_id') or '').strip()
    if not tenant:
        raise ConnectorError('Tenant ID is required')
    return tenant


def get_token(config: dict, connector_info: dict | None = None, *, force: bool = False) -> str:
    """A valid Graph access token, refreshed through client credentials when needed."""
    cached = config.get('access_token')
    expires_on = float(config.get('expires_on') or 0)
    if cached and not force and expires_on - TOKEN_SKEW_SECONDS > time.time():
        return cached
    client_id = str(config.get('client_id') or '').strip()
    secret = config.get('client_secret') or ''
    if not client_id or not secret:
        raise ConnectorError('Client ID and Client Secret are required')
    tenant = _tenant(config)
    try:
        response = requests.post(
            '{0}/{1}/oauth2/v2.0/token'.format(login_base(config), tenant),
            data={'grant_type': 'client_credentials', 'client_id': client_id,
                  'client_secret': secret, 'scope': GRAPH_SCOPE},
            timeout=int(config.get('timeout') or 60), verify=config.get('verify_ssl', True) is not False)
    except requests.RequestException as error:
        raise ConnectorError('Entra ID token request failed: {0}'.format(error))
    body = response.json() if response.content else {}
    if response.status_code != 200 or 'access_token' not in body:
        detail = body.get('error_description') or body.get('error') or response.text[:200]
        raise ConnectorError('Entra ID rejected the client credentials ({0}): {1}'.format(
            response.status_code, str(detail).split('\r\n')[0][:300]))
    now = time.time()
    persist(config, connector_info, {
        'access_token': body['access_token'],
        'expires_on': now + int(body.get('expires_in', 3599))})
    return config['access_token']
