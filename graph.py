"""Thin Microsoft Graph v1.0 client for the SharePoint connector.

- Bearer token from auth.get_token (refreshed once on 401).
- Retries 429 and 503 honouring Retry-After (bounded).
- Collections follow @odata.nextLink, but only to the Graph host.
- Errors become ConnectorError with the Graph error code and message.
"""

from __future__ import annotations

import time
from urllib.parse import quote, urlparse

import requests
from connectors.core.connector import ConnectorError, get_logger

from . import auth

logger = get_logger('microsoft-sharepoint-v2')

MAX_PAGES = 200
MAX_RETRIES = 3


def graph_base(config: dict | None = None) -> str:
    return auth.graph_base_for(config)


def encode_path(value: str) -> str:
    """Percent-encode one path segment (a file or folder name may hold spaces)."""
    return quote(str(value), safe='')


def encode_item_path(path: str) -> str:
    """Encode a drive-relative path such as 'SOC Lab Seed/report.txt' segment by segment."""
    parts = [p for p in str(path or '').replace('\\', '/').split('/') if p not in ('', '.')]
    if any(p == '..' for p in parts):
        raise ConnectorError('Path must not contain ".." segments: {0}'.format(path))
    return '/'.join(quote(p, safe='') for p in parts)


class GraphClient:
    def __init__(self, config: dict, connector_info: dict | None = None):
        self.config = config
        self.connector_info = connector_info
        self.timeout = int(config.get('timeout') or 60)
        self.verify = config.get('verify_ssl', True) is not False
        self.graph_base = graph_base(config)

    def _headers(self, force_token: bool = False) -> dict:
        token = auth.get_token(self.config, self.connector_info, force=force_token)
        return {'Authorization': 'Bearer ' + token, 'Accept': 'application/json'}

    def request(self, method: str, path_or_url: str, *, params=None, json_body=None,
                data=None, headers=None, expect_json: bool = True, allow=()):
        url = path_or_url if path_or_url.startswith('http') else self.graph_base + path_or_url
        self._assert_graph_host(url, self.graph_base)
        refreshed = False
        attempt = 0
        while True:
            hdrs = self._headers(force_token=refreshed)
            if headers:
                hdrs.update(headers)
            try:
                response = requests.request(method, url, headers=hdrs, params=params, json=json_body,
                                            data=data, timeout=self.timeout, verify=self.verify,
                                            allow_redirects=True)
            except requests.RequestException as error:
                raise ConnectorError('Graph request failed: {0}'.format(error))
            if response.status_code == 401 and not refreshed:
                refreshed = True
                continue
            if response.status_code in (429, 503) and attempt < MAX_RETRIES:
                attempt += 1
                time.sleep(min(int(response.headers.get('Retry-After', '2') or 2), 30))
                continue
            if response.status_code >= 400 and response.status_code not in allow:
                raise ConnectorError(self._error_text(response))
            if not expect_json or not response.content or response.status_code == 204:
                return response
            try:
                return response.json()
            except ValueError:
                return response
        # unreachable

    @staticmethod
    def _error_text(response) -> str:
        code = message = ''
        try:
            err = response.json().get('error', {})
            code, message = err.get('code', ''), err.get('message', '')
        except ValueError:
            message = response.text[:300]
        return 'Graph {0} {1}: {2}'.format(response.status_code, code, message).strip()

    @staticmethod
    def _assert_graph_host(url: str, base: str) -> None:
        host = urlparse(url).netloc
        base_host = urlparse(base).netloc
        if host != base_host:
            raise ConnectorError('Refusing to call a host other than Graph ({0})'.format(host))

    def collect(self, path: str, params: dict | None = None, limit: int | None = None) -> list:
        """Every item of a Graph collection (following nextLink), capped at limit when given."""
        items: list = []
        url, query = path, dict(params or {})
        for _ in range(MAX_PAGES):
            page = self.request('GET', url, params=query if query else None)
            items.extend(page.get('value', []))
            if limit and len(items) >= limit:
                return items[:limit]
            url = page.get('@odata.nextLink')
            query = None
            if not url:
                break
        return items

    def upload_fragment(self, upload_url: str, data: bytes, content_range: str,
                        allowed_hosts: set) -> requests.Response:
        """PUT one fragment of an upload session. The session URL is pre-authenticated, so no
        bearer token is sent. Only URLs on the allowed hosts (Graph and the site host), with the Graph scheme, are used."""
        self._assert_session_host(upload_url, allowed_hosts)
        for attempt in range(MAX_RETRIES + 1):
            try:
                response = requests.put(upload_url, data=data, timeout=self.timeout, verify=self.verify,
                                        headers={'Content-Range': content_range})
            except requests.RequestException as error:
                raise ConnectorError('Upload fragment failed: {0}'.format(error))
            if response.status_code in (429, 503) and attempt < MAX_RETRIES:
                time.sleep(min(int(response.headers.get('Retry-After', '2') or 2), 30))
                continue
            if response.status_code >= 400:
                raise ConnectorError(self._error_text(response))
            return response
        raise ConnectorError('Upload fragment: retries exhausted')

    def monitor_get(self, url: str, allowed_hosts: set) -> dict:
        """Poll a copy monitor URL. Monitor URLs need no bearer token; they may sit on the site host.
        Redirects are not followed: a 3xx means the copy finished and points at the new item."""
        self._assert_session_host(url, allowed_hosts)
        try:
            response = requests.get(url, timeout=self.timeout, verify=self.verify, allow_redirects=False)
        except requests.RequestException as error:
            raise ConnectorError('Copy monitor failed: {0}'.format(error))
        if response.status_code in (301, 302, 303, 307, 308):
            return {'status': 'completed', 'resourceLocation': response.headers.get('Location', '')}
        if response.status_code >= 400:
            raise ConnectorError(self._error_text(response))
        if not response.content:
            return {}
        try:
            body = response.json()
        except ValueError:
            return {}
        return body if isinstance(body, dict) else {}

    def cancel_upload_session(self, upload_url: str, allowed_hosts: set) -> None:
        """Best effort: release a session that failed part way (frees the server-side staging)."""
        try:
            self._assert_session_host(upload_url, allowed_hosts)
            requests.delete(upload_url, timeout=self.timeout, verify=self.verify)
        except (ConnectorError, requests.RequestException):
            logger.info('upload session could not be cancelled; it expires on its own')

    def _assert_session_host(self, url: str, allowed_hosts: set) -> None:
        parsed = urlparse(url)
        if parsed.scheme != urlparse(self.graph_base).scheme or parsed.netloc not in allowed_hosts:
            raise ConnectorError('Refusing upload to a host outside Graph and the site ({0})'.format(parsed.netloc))

    def download(self, path: str) -> bytes:
        response = self.request('GET', path, expect_json=False)
        return response.content
