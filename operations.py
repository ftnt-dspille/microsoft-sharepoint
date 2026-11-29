"""Operations of the Microsoft SharePoint and OneDrive connector (4.0.3, Microsoft Graph v1.0).

Every operation takes (config, params, **kwargs) and returns a plain dict that
typed/models.py validates (OPERATION_MODELS maps operation name to model).

One operation set serves both document stores. A drive is addressed one of three
ways, in this order of precedence (the same for every file and folder operation):
  drive_id                  a Graph drive id (any drive: personal, group or library)
  user_id                   a user's personal OneDrive (/users/{id}/drive)
  site_url [+ library]      a SharePoint document library (the site's default library when empty)

Files and folders are addressed by drive-relative path (file_path / folder_path).
Copy takes a second target (dst_*) so one call can move bytes between two drives.
"""

from __future__ import annotations

import base64
import hashlib
import json
import re
import time
from urllib.parse import unquote, urlparse

from connectors.core.connector import ConnectorError, get_logger

from . import graph
from .auth import GRAPH_BASE
from .graph import GraphClient, encode_item_path, encode_path

logger = get_logger('microsoft-sharepoint-v2')

MAX_AUDIT_ITEMS = 1000
DEFAULT_LIMIT = 200
ROLES_READ = ('read', 'write')
LINK_TYPES = ('view', 'edit', 'embed')
LINK_SCOPES = ('anonymous', 'organization', 'users')
EXTERNAL_MARKER = '#ext#'


CHUNK_UNIT = 320 * 1024          # Graph upload sessions: each chunk is a multiple of 320 KiB
MIN_CHUNK = CHUNK_UNIT
MAX_CHUNK = 60 * 1024 * 1024     # Graph's documented ceiling for one fragment
DEFAULT_CHUNK_KB = 3200          # 10 x 320 KiB
UPLOAD_MAX_ATTEMPTS = 3
COPY_POLLS = 60
COPY_POLL_SECONDS = 2
EXECUTE_METHODS = ('GET', 'POST', 'PATCH', 'PUT', 'DELETE')


def _sha256(content: bytes) -> str:
    return hashlib.sha256(content).hexdigest()


# --- argument helpers ---------------------------------------------------------

def _text(params: dict, key: str, required: bool = False, default: str = '') -> str:
    value = params.get(key)
    if value is None or str(value).strip() == '':
        if required:
            raise ConnectorError('{0} is required'.format(key))
        return default
    return str(value).strip()


def _int(params: dict, key: str, default: int, maximum: int) -> int:
    value = params.get(key)
    if value in (None, '', 'null'):
        return default
    try:
        number = int(value)
    except (TypeError, ValueError):
        raise ConnectorError('{0} must be an integer'.format(key))
    if number < 1:
        raise ConnectorError('{0} must be at least 1'.format(key))
    return min(number, maximum)


def _bool(params: dict, key: str, default: bool) -> bool:
    value = params.get(key)
    if value in (None, '', 'null'):
        return default
    if isinstance(value, bool):
        return value
    return str(value).strip().lower() in ('true', '1', 'yes')


def _json_object(params: dict, key: str) -> dict:
    value = params.get(key)
    if isinstance(value, dict):
        return value
    text = '' if value is None else str(value).strip()
    if not text:
        raise ConnectorError('{0} is required (a JSON object)'.format(key))
    try:
        parsed = json.loads(text)
    except ValueError:
        raise ConnectorError('{0} must be a JSON object'.format(key))
    if not isinstance(parsed, dict):
        raise ConnectorError('{0} must be a JSON object'.format(key))
    return parsed


def _name_part(params: dict, key: str, required: bool = True) -> str:
    name = _text(params, key, required=required)
    if name and ('/' in name or name in ('.', '..')):
        raise ConnectorError('{0} must be a single name without "/"'.format(key))
    return name


def _choice(params: dict, key: str, allowed: tuple, default: str) -> str:
    value = _text(params, key, default=default)
    if value not in allowed:
        raise ConnectorError('{0} must be one of {1} (got {2!r})'.format(key, ', '.join(allowed), value))
    return value


# --- site and library resolution ---------------------------------------------

def resolve_site(client: GraphClient, site_url: str) -> dict:
    """Site resource for a SharePoint site URL (https://host/sites/name) or a Graph site id."""
    site_url = (site_url or '').strip()
    if not site_url:
        raise ConnectorError('site_url is required')
    if site_url.startswith('http://') or site_url.startswith('https://'):
        parsed = urlparse(site_url)
        if parsed.scheme != 'https' or not parsed.netloc:
            raise ConnectorError('site_url must be an https SharePoint site URL')
        path = parsed.path.rstrip('/') or ''
        ref = '{0}:{1}'.format(parsed.netloc, path) if path else parsed.netloc
        return client.request('GET', '/sites/' + ref)
    return client.request('GET', '/sites/' + encode_path(site_url))


def resolve_drive(client: GraphClient, site_id: str, library: str) -> dict:
    if not library:
        return client.request('GET', '/sites/{0}/drive'.format(site_id))
    drives = client.collect('/sites/{0}/drives'.format(site_id))
    for drive in drives:
        if drive.get('name', '').lower() == library.lower():
            return drive
    raise ConnectorError('No document library named {0!r} on this site'.format(library))


def _check_paths(params: dict) -> None:
    """Refuse bad paths before any network call (traversal, empty segments)."""
    for key in ('file_path', 'folder_path'):
        if params.get(key) not in (None, ''):
            encode_item_path(str(params[key]))


def _drive_out(drive: dict) -> dict:
    owner = (drive.get('owner') or {}).get('user') or (drive.get('owner') or {}).get('group') or {}
    return {'id': drive.get('id'), 'name': drive.get('name'), 'driveType': drive.get('driveType'),
            'webUrl': drive.get('webUrl'), 'owner': owner.get('displayName'),
            'quotaTotal': (drive.get('quota') or {}).get('total'),
            'quotaUsed': (drive.get('quota') or {}).get('used')}


def resolve_target(client: GraphClient, params: dict, prefix: str = ''):
    """(site or None, drive) for the target named in params (prefix 'dst_' for the copy destination).

    Precedence: {prefix}drive_id, then {prefix}user_id, then {prefix}site_url with {prefix}library."""
    drive_id = _text(params, prefix + 'drive_id')
    if drive_id:
        return None, client.request('GET', '/drives/' + encode_path(drive_id))
    user_id = _text(params, prefix + 'user_id')
    if user_id:
        return None, client.request('GET', '/users/{0}/drive'.format(encode_path(user_id)))
    site_url = _text(params, prefix + 'site_url')
    if site_url:
        site = resolve_site(client, site_url)
        return site, resolve_drive(client, site['id'], _text(params, prefix + 'library'))
    raise ConnectorError('Specify {0}drive_id, {0}user_id, or {0}site_url (with {0}library)'.format(prefix))


def _context(config: dict, params: dict, kwargs: dict):
    """(client, site or None, drive) for the target in params (drive_id, user_id or site_url + library)."""
    _check_paths(params)
    client = GraphClient(config, kwargs.get('connector_info'))
    site, drive = resolve_target(client, params)
    return client, site, drive


def _site_context(config: dict, params: dict, kwargs: dict):
    """(client, site) for the operations that work on a site and its lists (site_url required)."""
    client = GraphClient(config, kwargs.get('connector_info'))
    return client, resolve_site(client, _text(params, 'site_url', required=True))


def _item_url(drive_id: str, file_path: str) -> str:
    return '/drives/{0}/root:/{1}'.format(drive_id, encode_item_path(file_path))


def _folder_children_url(drive_id: str, folder_path: str) -> str:
    if folder_path:
        return '/drives/{0}/root:/{1}:/children'.format(drive_id, encode_item_path(folder_path))
    return '/drives/{0}/root/children'.format(drive_id)


# --- normalisers -------------------------------------------------------------

def _site_out(site: dict) -> dict:
    return {'id': site.get('id'), 'name': site.get('name'), 'displayName': site.get('displayName'),
            'webUrl': site.get('webUrl'), 'description': site.get('description'),
            'createdDateTime': site.get('createdDateTime'),
            'lastModifiedDateTime': site.get('lastModifiedDateTime')}


def _item_out(item: dict, folder_path: str = '') -> dict:
    name = item.get('name') or ''
    path = '/'.join(p for p in (folder_path.strip('/'), name) if p)
    return {
        'id': item.get('id'), 'name': name, 'path': path,
        'webUrl': item.get('webUrl'), 'size': item.get('size'),
        # search hits carry "folder": null on files, so test the value, not the key
        'isFolder': bool(item.get('folder')) and not item.get('file'), 'childCount': (item.get('folder') or {}).get('childCount'),
        'mimeType': (item.get('file') or {}).get('mimeType'),
        'createdDateTime': item.get('createdDateTime'),
        'lastModifiedDateTime': item.get('lastModifiedDateTime'),
        'createdBy': _user_name(item.get('createdBy')),
        'lastModifiedBy': _user_name(item.get('lastModifiedBy')),
    }


def _user_name(identity) -> str | None:
    if not identity:
        return None
    user = identity.get('user') or {}
    return user.get('displayName') or user.get('email') or user.get('id')


def _is_external(address: str, internal_domains: set) -> bool:
    address = str(address or '').lower()
    if not address:
        return False
    if EXTERNAL_MARKER in address:
        return True
    if internal_domains and '@' in address:
        return address.rsplit('@', 1)[1] not in internal_domains
    return False


def _internal_domains(config: dict) -> set:
    raw = str(config.get('internal_domains') or '')
    return {d.strip().lower() for d in raw.split(',') if d.strip()}


def _permission_out(perm: dict, internal_domains: set = frozenset()) -> dict:
    link = perm.get('link') or {}
    grantees, seen, external = [], set(), False
    identities = [(k, perm.get(k) or {}) for k in ('grantedToV2', 'grantedTo')]
    identities += [('grantedToIdentitiesV2', ident) for ident in (perm.get('grantedToIdentitiesV2') or [])]
    for kind, ident in identities:
        user = ident.get('user') or ident.get('siteUser') or {}
        if not user:
            continue
        key = (user.get('id'), user.get('email') or user.get('loginName'), user.get('displayName'))
        if key in seen:  # Graph repeats one identity under grantedToV2 and grantedTo
            continue
        seen.add(key)
        email = user.get('email') or user.get('loginName')
        grantees.append({'kind': kind, 'displayName': user.get('displayName'),
                         'email': email, 'id': user.get('id')})
        if _is_external(user.get('loginName'), internal_domains) or _is_external(email, internal_domains):
            external = True
    if link:
        exposure = 'anonymous_link' if link.get('scope') == 'anonymous' else (
            'organization_link' if link.get('scope') == 'organization' else 'user_link')
    elif grantees:
        exposure = 'direct_grant'
    else:
        exposure = 'other'
    return {
        'id': perm.get('id'), 'roles': perm.get('roles', []),
        'linkType': link.get('type'), 'linkScope': link.get('scope'), 'webUrl': link.get('webUrl'),
        'inherited': bool(perm.get('inheritedFrom')), 'grantees': grantees,
        'exposure': exposure, 'externalGrantee': external,
        'expirationDateTime': perm.get('expirationDateTime'),
    }


# --- operations --------------------------------------------------------------

def health_check(config, params, **kwargs):
    client = GraphClient(config, kwargs.get('connector_info'))
    root = client.request('GET', '/sites/root')
    return {'status': 'Available', 'tenant_site': root.get('webUrl'), 'site_id': root.get('id')}


def get_site(config, params, **kwargs):
    client, site = _site_context(config, params, kwargs)
    return _site_out(site)


def list_drives(config, params, **kwargs):
    """Drives of a user (personal OneDrive and any others) or of a site (its document libraries)."""
    client = GraphClient(config, kwargs.get('connector_info'))
    user_id = _text(params, 'user_id')
    site_url = _text(params, 'site_url')
    if user_id:
        drives = client.collect('/users/{0}/drives'.format(encode_path(user_id)))
    elif site_url:
        drives = client.collect('/sites/{0}/drives'.format(resolve_site(client, site_url)['id']))
    else:
        raise ConnectorError('Specify user_id or site_url')
    items = [_drive_out(d) for d in drives]
    return {'items': items, 'count': len(items)}


def list_site_libraries(config, params, **kwargs):
    """Plain list of the document library names of a site (the Document Library dropdown)."""
    client, site = _site_context(config, params, kwargs)
    return [drive.get('name') for drive in client.collect('/sites/{0}/drives'.format(site['id'])) if drive.get('name')]


def get_drive(config, params, **kwargs):
    client, site, drive = _context(config, params, kwargs)
    return _drive_out(drive)


def get_lists(config, params, **kwargs):
    client, site = _site_context(config, params, kwargs)
    limit = _int(params, 'limit', DEFAULT_LIMIT, 1000)
    lists = client.collect('/sites/{0}/lists'.format(site['id']), {
        '$select': 'id,name,displayName,webUrl,createdDateTime,lastModifiedDateTime,list'}, limit)
    items = [{'id': x.get('id'), 'name': x.get('name'), 'displayName': x.get('displayName'),
              'webUrl': x.get('webUrl'), 'template': (x.get('list') or {}).get('template'),
              'hidden': (x.get('list') or {}).get('hidden'),
              'createdDateTime': x.get('createdDateTime'),
              'lastModifiedDateTime': x.get('lastModifiedDateTime')} for x in lists]
    return {'site': _site_out(site), 'items': items, 'count': len(items)}


def list_folder(config, params, **kwargs):
    client, site, drive = _context(config, params, kwargs)
    folder = _text(params, 'folder_path')
    limit = _int(params, 'limit', DEFAULT_LIMIT, 1000)
    children = client.collect(_folder_children_url(drive['id'], folder), limit=limit)
    items = [_item_out(c, folder) for c in children]
    return {'drive_id': drive['id'], 'folder_path': folder, 'items': items, 'count': len(items)}


def search_files(config, params, **kwargs):
    """Microsoft Search over driveItem, scoped to the site (and library when given).

    Graph's drive-level search (/drives/{id}/root/search) returns 500 for
    application tokens on this tenant, so the connector uses POST /search/query,
    which needs an explicit region for application permissions (config
    Search Region, default NAM). Hits are filtered to the library when one is set.
    """
    client, site, drive = _context(config, params, kwargs)
    query = _text(params, 'query', required=True)
    limit = _int(params, 'limit', DEFAULT_LIMIT, 1000)
    region = str(config.get('search_region') or 'NAM').strip().upper()
    scope = str(drive.get('webUrl') or (site or {}).get('webUrl') or '').rstrip('/')
    if not scope.startswith('https://'):
        raise ConnectorError('The search needs a web URL to scope to (the drive or its site)')
    hits_out, offset, total = [], 0, None
    while len(hits_out) < limit:
        size = min(max(limit - len(hits_out), 1), 100)
        body = {'requests': [{'entityTypes': ['driveItem'],
                              'query': {'queryString': '({0}) path:"{1}"'.format(query.replace('"', ''), scope)},
                              'from': offset, 'size': size, 'region': region}]}
        response = client.request('POST', '/search/query', json_body=body)
        container = (response.get('value') or [{}])[0].get('hitsContainers', [{}])[0]
        total = container.get('total', total)
        hits = container.get('hits', [])
        if not hits:
            break
        for hit in hits:
            resource = hit.get('resource') or {}
            if resource.get('parentReference', {}).get('driveId') not in (None, drive['id']):
                continue
            item = _item_out({'id': hit.get('hitId'), 'name': resource.get('name'),
                              'webUrl': resource.get('webUrl'), 'size': resource.get('size'),
                              'file': resource.get('file'), 'folder': resource.get('folder'),
                              'createdDateTime': resource.get('createdDateTime'),
                              'lastModifiedDateTime': resource.get('lastModifiedDateTime'),
                              'createdBy': resource.get('createdBy'),
                              'lastModifiedBy': resource.get('lastModifiedBy')},
                             _path_from_parent(resource, drive.get('webUrl') or ''))
            item['summary'] = hit.get('summary')
            hits_out.append(item)
        offset += len(hits)
        if total is not None and offset >= total:
            break
    hits_out = hits_out[:limit]
    return {'drive_id': drive['id'], 'query': query, 'items': hits_out, 'count': len(hits_out)}


def _path_from_parent(resource: dict, drive_web: str = '') -> str:
    """Drive-relative folder path of a search hit (empty for the root).

    parentReference.path is '/drives/{id}/root:/x/y' when Graph returns it; otherwise the folder
    is taken from the hit's webUrl relative to the drive's web URL."""
    raw = (resource.get('parentReference') or {}).get('path') or ''
    if 'root:' in raw:
        return unquote(raw.split('root:', 1)[1]).strip('/')
    web = unquote(str(resource.get('webUrl') or ''))
    base = unquote(drive_web).rstrip('/')
    if base and web.startswith(base + '/'):
        rel = web[len(base) + 1:]
        return rel.rsplit('/', 1)[0] if '/' in rel else ''
    return ''


def get_file_metadata(config, params, **kwargs):
    client, site, drive = _context(config, params, kwargs)
    file_path = _text(params, 'file_path', required=True)
    item = client.request('GET', _item_url(drive['id'], file_path))
    return _item_out(item, file_path.rsplit('/', 1)[0] if '/' in file_path else '') | {
        'path': file_path, 'driveId': drive['id']}


def read_file_content(config, params, **kwargs):
    client, site, drive = _context(config, params, kwargs)
    file_path = _text(params, 'file_path', required=True)
    item = client.request('GET', _item_url(drive['id'], file_path))
    if 'folder' in item:
        raise ConnectorError('{0} is a folder, not a file'.format(file_path))
    content = client.download('/drives/{0}/items/{1}/content'.format(drive['id'], item['id']))
    attachment = store_attachment(item.get('name') or file_path.rsplit('/', 1)[-1], content)
    return {'file_path': file_path, 'name': item.get('name'), 'size': len(content),
            'sha256': _sha256(content), 'attachment': attachment}


def _require_folder(client: GraphClient, drive_id: str, folder: str) -> None:
    """Refuse a missing destination. Graph creates missing parent folders on a path upload
    (PUT content or an upload session) and would silently make the folder."""
    if not folder:
        return
    item = client.request('GET', _item_url(drive_id, folder))
    if 'folder' not in item:
        raise ConnectorError('{0} is not a folder'.format(folder))


def upload_file(config, params, **kwargs):
    file_name = _text(params, 'file_name', required=True)
    attachment_ref = _text(params, 'attachment_id', required=True)
    if '/' in file_name:
        raise ConnectorError('file_name must not contain "/"')
    client, site, drive = _context(config, params, kwargs)
    folder = _text(params, 'folder_path')
    _require_folder(client, drive['id'], folder)
    content = read_attachment(attachment_ref)
    path = (folder + '/' + file_name).strip('/') if folder else file_name
    item = client.request('PUT', _item_url(drive['id'], path) + ':/content', data=content,
                          headers={'Content-Type': 'application/octet-stream'})
    return _item_out(item, folder) | {'path': path, 'bytes': len(content), 'sha256': _sha256(content)}


def delete_file(config, params, **kwargs):
    client, site, drive = _context(config, params, kwargs)
    file_path = _text(params, 'file_path', required=True)
    client.request('DELETE', _item_url(drive['id'], file_path), expect_json=False)
    return {'deleted': True, 'file_path': file_path, 'driveId': drive['id'],
            'note': 'Moved to the site recycle bin; restorable by a site owner.'}


def list_permissions(config, params, **kwargs):
    client, site, drive = _context(config, params, kwargs)
    file_path = _text(params, 'file_path', required=True)
    perms = client.collect(_item_url(drive['id'], file_path) + ':/permissions')
    domains = _internal_domains(config)
    items = [_permission_out(p, domains) for p in perms]
    return {'file_path': file_path, 'items': items, 'count': len(items),
            'exposed': any(p['exposure'] in ('anonymous_link', 'organization_link', 'user_link')
                           or p['externalGrantee'] for p in items)}


def create_sharing_link(config, params, **kwargs):
    link_type = _choice(params, 'link_type', LINK_TYPES, 'view')
    scope = _choice(params, 'scope', LINK_SCOPES, 'organization')
    client, site, drive = _context(config, params, kwargs)
    file_path = _text(params, 'file_path', required=True)
    body = {'type': link_type, 'scope': scope}
    item = client.request('GET', _item_url(drive['id'], file_path))
    perm = client.request('POST', '/drives/{0}/items/{1}/createLink'.format(drive['id'], item['id']),
                          json_body=body)
    return _permission_out(perm, _internal_domains(config)) | {'file_path': file_path}


def revoke_permission(config, params, **kwargs):
    """Remove one permission (a sharing link or a direct grant) from a file."""
    client, site, drive = _context(config, params, kwargs)
    file_path = _text(params, 'file_path', required=True)
    permission_id = _text(params, 'permission_id', required=True)
    client.request('DELETE', _item_url(drive['id'], file_path) + ':/permissions/' + encode_path(permission_id),
                   expect_json=False)
    return {'revoked': True, 'file_path': file_path, 'permission_id': permission_id}


def invite_user(config, params, **kwargs):
    email = _text(params, 'email', required=True)
    role = _choice(params, 'role', ROLES_READ, 'read')
    client, site, drive = _context(config, params, kwargs)
    file_path = _text(params, 'file_path', required=True)
    body = {'recipients': [{'email': email}], 'roles': [role], 'requireSignIn': True,
            'sendInvitation': _bool(params, 'send_invitation', False)}
    item = client.request('GET', _item_url(drive['id'], file_path))
    out = client.request('POST', '/drives/{0}/items/{1}/invite'.format(drive['id'], item['id']), json_body=body)
    perms = [_permission_out(p, _internal_domains(config)) for p in out.get('value', [])]
    return {'file_path': file_path, 'email': email, 'items': perms, 'count': len(perms)}


def audit_sharing(config, params, **kwargs):
    """Walk a folder (or the library root) and report how every file is shared.

    Built for oversharing reviews: each file gets its permission list reduced to
    exposures, and findings holds only the files with an anonymous or
    organisation-wide link, a link or grant to a guest, or any external grantee.
    """
    client, site, drive = _context(config, params, kwargs)
    root = _text(params, 'folder_path')
    recursive = _bool(params, 'recursive', True)
    max_items = _int(params, 'max_items', 100, MAX_AUDIT_ITEMS)
    audited, findings, truncated = [], [], False
    domains = _internal_domains(config)
    queue = [root]
    while queue and len(audited) < max_items:
        folder = queue.pop(0)
        children = client.collect(_folder_children_url(drive['id'], folder))
        for child in children:
            rel = (folder + '/' + child['name']).strip('/') if folder else child['name']
            if 'folder' in child:
                if recursive:
                    queue.append(rel)
                continue
            if len(audited) >= max_items:
                truncated = True
                break
            perms = [_permission_out(p, domains) for p in client.collect(
                '/drives/{0}/items/{1}/permissions'.format(drive['id'], child['id']))]
            row = _item_out(child, folder) | {'path': rel, 'permissions': perms}
            audited.append(row)
            exposures = [p for p in perms if p['exposure'] in ('anonymous_link', 'organization_link', 'user_link')
                         or p['externalGrantee']]
            if exposures:
                findings.append(row | {'exposures': exposures})
    if queue:
        truncated = True
    return {'folder_path': root, 'drive_id': drive['id'], 'audited_count': len(audited),
            'findings_count': len(findings), 'truncated': truncated,
            'folders_pending': len(queue), 'items': audited, 'findings': findings}


# --- permission drift: snapshot and diff ----------------------------------------
# A snapshot is a compact JSON string: {"<drive path>": ["<exposure>|<permission id>|<guest 0/1>", ...]}
# for every file under the folder. It is stored as a string (for example on an alert record) and
# compared later by diff_sharing_snapshot. Entries are sorted so equal sharing gives equal text.
LINK_EXPOSURES = ('anonymous_link', 'organization_link', 'user_link')


def _walk_files(client, drive_id: str, folder: str, recursive: bool, max_items: int):
    """Yield (path, drive item, permission outs) for each file under folder, capped at max_items."""
    queue, seen = [folder], 0
    while queue and seen < max_items:
        current = queue.pop(0)
        for child in client.collect(_folder_children_url(drive_id, current)):
            rel = (current + '/' + child['name']).strip('/') if current else child['name']
            if 'folder' in child:
                if recursive:
                    queue.append(rel)
                continue
            if seen >= max_items:
                return
            seen += 1
            perms = [_permission_out(p, _internal_domains(client.config)) for p in client.collect(
                '/drives/{0}/items/{1}/permissions'.format(drive_id, child['id']))]
            yield rel, child, perms


def _entry(perm: dict) -> str:
    return '{0}|{1}|{2}'.format(perm['exposure'], perm['id'], 1 if perm['externalGrantee'] else 0)


def sharing_snapshot(config, params, **kwargs):
    """Compact, stable snapshot of the sharing of every file under a folder."""
    client, site, drive = _context(config, params, kwargs)
    folder = _text(params, 'folder_path')
    recursive = _bool(params, 'recursive', True)
    max_items = _int(params, 'max_items', 200, MAX_AUDIT_ITEMS)
    snapshot, truncated = {}, False
    for rel, child, perms in _walk_files(client, drive['id'], folder, recursive, max_items):
        snapshot[rel] = sorted(_entry(p) for p in perms)
    if len(snapshot) >= max_items:
        truncated = True
    text = json.dumps(snapshot, sort_keys=True, separators=(',', ':'))
    exposed = sum(1 for entries in snapshot.values()
                  if any(e.split('|')[0] in LINK_EXPOSURES or e.endswith('|1') for e in entries))
    return {'folder_path': folder, 'drive_id': drive['id'], 'file_count': len(snapshot),
            'exposed_count': exposed, 'truncated': truncated, 'snapshot': text,
            'snapshot_b64': base64.b64encode(text.encode('utf-8')).decode('ascii')}


def _snapshot_param(params: dict, key: str) -> dict:
    """A snapshot from a parameter: base64 of the JSON (snapshot_b64), or the JSON itself.

    The platform strips double quotes from text parameters, so playbooks pass snapshot_b64.
    """
    raw = _text(params, key, required=True)
    try:
        text = base64.b64decode(raw, validate=True).decode('utf-8')
        return json.loads(text)
    except (ValueError, UnicodeDecodeError):
        pass
    try:
        return json.loads(raw)
    except ValueError as error:
        raise ConnectorError('{0} must be a snapshot (snapshot_b64 or snapshot JSON): {1}'.format(key, error))


def diff_sharing_snapshot(config, params, **kwargs):
    """Compare two snapshots (from sharing_snapshot). Reports what drifted since the earlier one.

    remediable lists only link permissions that were added (anonymous, organisation or user
    links): those are safe to revoke automatically. Guest grants are reported, not remediated.
    """
    previous = _snapshot_param(params, 'previous')
    current = _snapshot_param(params, 'current')
    added, removed, remediable, guest_added = [], [], [], []
    new_files = sorted(f for f in current if f not in previous)
    removed_files = sorted(f for f in previous if f not in current)
    for path in sorted(current):
        before = set(previous.get(path, []))
        for entry in current[path]:
            if entry in before:
                continue
            exposure, perm_id, guest = entry.split('|')
            added.append({'path': path, 'exposure': exposure, 'permission_id': perm_id, 'guest': guest == '1'})
            if exposure in LINK_EXPOSURES:
                remediable.append({'path': path, 'permission_id': perm_id, 'exposure': exposure})
            if guest == '1':
                guest_added.append(path)
    for path in sorted(previous):
        if path not in current:
            continue
        for entry in previous[path]:
            if entry not in set(current[path]):
                exposure, perm_id, guest = entry.split('|')
                removed.append({'path': path, 'exposure': exposure, 'permission_id': perm_id})
    drift = len(added) + len(removed) + len(new_files) + len(removed_files)
    return {'drift_count': drift, 'added': added, 'removed': removed, 'new_files': new_files,
            'removed_files': removed_files, 'remediable': remediable,
            'guest_added': sorted(set(guest_added)), 'remediable_count': len(remediable)}


# --- FortiSOAR attachment bridge (lazy imports, stubbed in offline tests) -----

def store_attachment(name: str, content: bytes) -> dict:
    """Store bytes as a FortiSOAR attachment and return its record (id and iri)."""
    try:
        from integrations.crudhub import make_file_upload_request, make_request
    except ImportError as error:
        raise ConnectorError('FortiSOAR attachment API is unavailable: {0}'.format(error))
    file_resp = make_file_upload_request(name, content, 'application/octet-stream')
    attach = make_request('/api/3/attachments', 'POST', {
        'name': name, 'file': file_resp['@id'],
        'description': 'Downloaded from Microsoft SharePoint by the connector.'})
    return {'@id': attach.get('@id'), 'id': attach.get('id'), 'name': name}


def read_attachment(attachment_ref: str) -> bytes:
    """Bytes of a FortiSOAR attachment (iri, id or file iri) for upload_file."""
    try:
        from connectors.cyops_utilities.builtins import download_file_from_cyops
        from integrations.crudhub import make_request
    except ImportError as error:
        raise ConnectorError('FortiSOAR attachment API is unavailable: {0}'.format(error))
    iri = attachment_ref if attachment_ref.startswith('/api/3/') else '/api/3/attachments/' + attachment_ref
    if iri.startswith('/api/3/attachments/'):
        record = make_request(iri, 'GET')
        file_iri = record['file']['@id']
    else:
        file_iri = iri
    info = download_file_from_cyops(file_iri)
    with open('/tmp/' + info['cyops_file_path'], 'rb') as handle:
        return handle.read()


# --- New-site governance (2.2.0): Microsoft 365 groups and their SharePoint sites ---

GROUP_SELECT = 'id,displayName,mailNickname,createdDateTime,visibility,assignedLabels'


def _group_id(params: dict) -> str:
    group_id = _text(params, 'group_id', required=True)
    if not re.fullmatch(r'[0-9a-fA-F-]{8,64}', group_id):
        raise ConnectorError('group_id must be a Microsoft 365 group id (GUID)')
    return group_id


def _parse_created_after(value: str) -> str:
    """ISO 8601 timestamp (or date) for the created-after filter, normalised to UTC."""
    from datetime import datetime, timezone
    text = value.strip()
    try:
        parsed = datetime.fromisoformat(text.replace('Z', '+00:00'))
    except ValueError:
        raise ConnectorError('created_after must be an ISO 8601 date or timestamp, for example 2026-11-01T00:00:00Z')
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed.astimezone(timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')


def _page_when_ready(client: GraphClient, url: str, params, attempts: int = 6):
    """One page of a group listing. A group created seconds ago can make the whole listing 404 until it replicates."""
    for attempt in range(attempts):
        try:
            return client.request('GET', url, params=params, headers={'ConsistencyLevel': 'eventual'})
        except ConnectorError as err:
            if '404' not in str(err) or attempt == attempts - 1:
                raise
            time.sleep(10)


def _groups_advanced(client: GraphClient, query: dict) -> list:
    """Every page of an advanced group query. Graph needs ConsistencyLevel: eventual on $filter with $count."""
    items, url, params = [], '/groups', query
    for _ in range(50):
        page = _page_when_ready(client, url, params)
        items.extend(page.get('value', []))
        url = page.get('@odata.nextLink')
        params = None
        if not url:
            break
    return items


def list_recent_sites(config, params, **kwargs):
    """Microsoft 365 groups (each one brings a SharePoint site) created at or after a time."""
    client = GraphClient(config, kwargs.get('connector_info'))
    since = _parse_created_after(_text(params, 'created_after', required=True))
    limit = _int(params, 'limit', 100, 500)
    query = {'$filter': "groupTypes/any(c:c eq 'Unified') and createdDateTime ge " + since,
             '$select': GROUP_SELECT, '$top': str(min(limit, 999)), '$count': 'true'}
    groups = _groups_advanced(client, query)
    # Graph filters are applied server side; re-check here so a lenient filter cannot leak old groups.
    recent = [g for g in groups if (g.get('createdDateTime') or '') >= since]
    recent.sort(key=lambda g: g.get('createdDateTime') or '', reverse=True)
    sites = [{'group_id': g['id'], 'display_name': g.get('displayName'), 'created': g.get('createdDateTime'),
              'visibility': g.get('visibility')} for g in recent[:limit]]
    return {'sites': sites, 'count': len(sites), 'created_after': since, 'truncated': len(recent) > limit}


def _group_when_ready(client: GraphClient, group_id: str, attempts: int = 6):
    """Read a group, waiting while a brand-new group is still replicating (404)."""
    for attempt in range(attempts):
        try:
            return client.request('GET', f'/groups/{group_id}', params={'$select': GROUP_SELECT})
        except ConnectorError as err:
            if '404' not in str(err) or attempt == attempts - 1:
                raise
            time.sleep(10)


def get_site_governance(config, params, **kwargs):
    """Policy facts for one group and its site: owners, visibility, guests, sensitivity label, naming."""
    client = GraphClient(config, kwargs.get('connector_info'))
    group_id = _group_id(params)
    prefix = _text(params, 'naming_prefix', default='SOAR-')
    require_label = _bool(params, 'require_label', False)
    group = _group_when_ready(client, group_id)
    owners = client.collect(f'/groups/{group_id}/owners', {'$select': 'id,userPrincipalName,displayName'})
    members = client.request('GET', f'/groups/{group_id}/members', params={'$select': 'id,userType', '$top': '999'},
                             headers={'ConsistencyLevel': 'eventual'})
    guests = [m for m in members.get('value', []) if m.get('userType') == 'Guest']
    labels = group.get('assignedLabels') or []
    label = labels[0].get('displayName') or labels[0].get('labelId') if labels else None
    site = client.request('GET', f'/groups/{group_id}/sites/root', params={'$select': 'webUrl'}, allow=(404,))
    site_url = site.get('webUrl') if isinstance(site, dict) else None
    name = group.get('displayName') or ''
    findings = []
    if not owners:
        findings.append('owner_missing')
    if group.get('visibility') == 'Public':
        findings.append('visibility_public')
    if not name.startswith(prefix):
        findings.append('naming_bad')
    if require_label and not label:
        findings.append('label_missing')
    if guests:
        findings.append('guests_present')
    return {'group_id': group_id, 'display_name': name, 'created': group.get('createdDateTime'),
            'visibility': group.get('visibility'), 'owner_count': len(owners),
            'owners': [o.get('userPrincipalName') or o.get('displayName') for o in owners],
            'guest_count': len(guests), 'sensitivity_label': label, 'site_url': site_url,
            'name_ok': name.startswith(prefix), 'findings': findings,
            'verdict': 'compliant' if not [f for f in findings if f != 'guests_present'] else 'needs_review'}


def add_group_owner(config, params, **kwargs):
    """Add a user as an owner of a group. Retries while a new group is still replicating (404)."""
    client = GraphClient(config, kwargs.get('connector_info'))
    group_id = _group_id(params)
    upn = _text(params, 'owner_upn', required=True)
    if '@' not in upn or '/' in upn or ' ' in upn:
        raise ConnectorError('owner_upn must be a user principal name')
    attempts = _int(params, 'attempts', 6, 20)
    body = {'@odata.id': GRAPH_BASE + '/users/' + encode_path(upn)}
    for attempt in range(attempts):
        try:
            client.request('POST', f'/groups/{group_id}/owners/$ref', json_body=body, expect_json=False)
            return {'group_id': group_id, 'owner_upn': upn, 'added': True, 'attempts': attempt + 1}
        except ConnectorError as err:
            if '404' not in str(err) or attempt == attempts - 1:
                raise
            time.sleep(10)
    raise ConnectorError('owner was not added')


def set_group_visibility(config, params, **kwargs):
    """Set a group's visibility (Public or Private)."""
    client = GraphClient(config, kwargs.get('connector_info'))
    group_id = _group_id(params)
    visibility = _choice(params, 'visibility', ('Public', 'Private'), 'Private')
    client.request('PATCH', f'/groups/{group_id}', json_body={'visibility': visibility}, expect_json=False)
    return {'group_id': group_id, 'visibility': visibility}


# --- 2.3.0: folders, move and copy, versions, list items, large upload, generic Graph call ---

def _destination_id(client: GraphClient, drive_id: str, destination: str) -> str:
    """Item id of a destination folder (drive-relative path), or of the library root when empty."""
    if not destination:
        return client.request('GET', '/drives/{0}/root'.format(drive_id))['id']
    folder = client.request('GET', _item_url(drive_id, destination))
    if 'folder' not in folder:
        raise ConnectorError('{0} is not a folder'.format(destination))
    return folder['id']


def create_folder(config, params, **kwargs):
    client, site, drive = _context(config, params, kwargs)
    parent = _text(params, 'folder_path')
    name = _name_part(params, 'folder_name')
    behavior = _choice(params, 'conflict_behavior', ('fail', 'rename'), 'fail')
    if parent:
        parent_item = client.request('GET', _item_url(drive['id'], parent))
        if 'folder' not in parent_item:
            raise ConnectorError('{0} is not a folder'.format(parent))
    body = {'name': name, 'folder': {}, '@microsoft.graph.conflictBehavior': behavior}
    item = client.request('POST', _folder_children_url(drive['id'], parent), json_body=body)
    path = '/'.join(p for p in (parent, item.get('name') or name) if p)
    return _item_out(item, parent) | {'path': path, 'driveId': drive['id']}


def move_item(config, params, **kwargs):
    """Move a file or folder to another folder of the library, optionally renaming it."""
    client, site, drive = _context(config, params, kwargs)
    file_path = _text(params, 'file_path', required=True)
    destination = _text(params, 'destination_folder_path')
    new_name = _name_part(params, 'new_name', required=False)
    item = client.request('GET', _item_url(drive['id'], file_path))
    body = {'parentReference': {'id': _destination_id(client, drive['id'], destination)}}
    if new_name:
        body['name'] = new_name
    moved = client.request('PATCH', '/drives/{0}/items/{1}'.format(drive['id'], item['id']), json_body=body)
    path = '/'.join(p for p in (destination, moved.get('name') or '') if p)
    return _item_out(moved, destination) | {'path': path, 'previous_path': file_path, 'driveId': drive['id']}


def _monitor_result(client: GraphClient, drive_id: str, location: str, allowed: set) -> dict:
    """Poll a copy monitor URL until the copy completes, fails or the poll budget is spent.

    Graph may answer the monitor on the site host, so both hosts are allowed. A completed
    copy names the new item by resourceId (read through Graph) or by a redirect location."""
    for _ in range(COPY_POLLS):
        result = client.monitor_get(location, allowed)
        status = str(result.get('status') or '').lower()
        if status == 'failed':
            message = (result.get('error') or {}).get('message') or 'copy failed'
            raise ConnectorError('Copy failed: {0}'.format(message))
        if status == 'completed':
            if result.get('resourceId'):
                return client.request('GET', '/drives/{0}/items/{1}'.format(drive_id, result['resourceId']))
            target = result.get('resourceLocation') or ''
            if target.startswith(graph.graph_base()):
                return client.request('GET', target)
            return {}
        time.sleep(COPY_POLL_SECONDS)
    return {}


DST_KEYS = ('dst_drive_id', 'dst_user_id', 'dst_site_url', 'dst_library')


def _copy_across_drives(client, src_drive, item, file_path, dst_drive, destination, new_name):
    """Cross-drive copy: read the bytes and write them to the destination folder (the folder must exist)."""
    if destination:
        folder = client.request('GET', _item_url(dst_drive['id'], destination))
        if 'folder' not in folder:
            raise ConnectorError('{0} is not a folder on the destination drive'.format(destination))
    content = client.download('/drives/{0}/items/{1}/content'.format(src_drive['id'], item['id']))
    name = new_name or item.get('name') or file_path.rsplit('/', 1)[-1]
    dst_path = '/'.join(p for p in (destination, name) if p)
    written = client.request('PUT', _item_url(dst_drive['id'], dst_path) + ':/content', data=content,
                             headers={'Content-Type': 'application/octet-stream'})
    return {'file_path': file_path, 'destination_path': destination, 'status': 'completed',
            'driveId': src_drive['id'], 'destination_drive_id': dst_drive['id'], 'destination_file_path': dst_path,
            'bytes': len(content), 'sha256': _sha256(content),
            'new_item': _item_out(written, destination) | {'path': dst_path, 'driveId': dst_drive['id']}}


def copy_item(config, params, **kwargs):
    """Copy a file to another folder. Same drive: a Graph server-side copy (asynchronous; wait polls the
    monitor URL). With a dst_ target on another drive or user: the bytes are read and written there."""
    client, site, drive = _context(config, params, kwargs)
    file_path = _text(params, 'file_path', required=True)
    destination = _text(params, 'destination_folder_path')
    new_name = _name_part(params, 'new_name', required=False)
    wait = _bool(params, 'wait', True)
    item = client.request('GET', _item_url(drive['id'], file_path))
    if 'folder' in item:
        raise ConnectorError('{0} is a folder; copy_item copies one file'.format(file_path))
    if any(_text(params, key) for key in DST_KEYS):
        dst_site, dst_drive = resolve_target(client, params, 'dst_')
        if dst_drive['id'] != drive['id']:
            return _copy_across_drives(client, drive, item, file_path, dst_drive, destination, new_name)
    body = {'parentReference': {'driveId': drive['id'],
                                'id': _destination_id(client, drive['id'], destination)}}
    if new_name:
        body['name'] = new_name
    accepted = client.request('POST', '/drives/{0}/items/{1}/copy'.format(drive['id'], item['id']),
                              json_body=body, expect_json=False)
    location = accepted.headers.get('Location') or ''
    if not location:
        raise ConnectorError('Graph accepted the copy without a monitor URL')
    new_item = None
    status = 'accepted'
    allowed = {urlparse(graph.graph_base()).netloc, urlparse(drive.get('webUrl') or '').netloc}
    if wait:
        new_item = _monitor_result(client, drive['id'], location, allowed) or None
        status = 'completed' if new_item else 'inProgress'
    out = {'file_path': file_path, 'destination_path': destination, 'status': status, 'driveId': drive['id'],
           'new_item': _item_out(new_item, destination) if new_item else None}
    return out


def list_versions(config, params, **kwargs):
    client, site, drive = _context(config, params, kwargs)
    file_path = _text(params, 'file_path', required=True)
    item = client.request('GET', _item_url(drive['id'], file_path))
    if 'folder' in item:
        raise ConnectorError('{0} is a folder; only files have versions'.format(file_path))
    limit = _int(params, 'limit', DEFAULT_LIMIT, 1000)
    versions = client.collect('/drives/{0}/items/{1}/versions'.format(drive['id'], item['id']), limit=limit)
    rows = [{'id': v.get('id'), 'lastModifiedDateTime': v.get('lastModifiedDateTime'),
             'size': v.get('size'), 'lastModifiedBy': _user_name(v.get('lastModifiedBy'))} for v in versions]
    return {'file_path': file_path, 'driveId': drive['id'], 'items': rows, 'count': len(rows)}


def restore_version(config, params, **kwargs):
    """Make an earlier version the current one (the version it replaces is kept as a version)."""
    client, site, drive = _context(config, params, kwargs)
    file_path = _text(params, 'file_path', required=True)
    version_id = _text(params, 'version_id', required=True)
    item = client.request('GET', _item_url(drive['id'], file_path))
    if 'folder' in item:
        raise ConnectorError('{0} is a folder; only files have versions'.format(file_path))
    client.request('POST', '/drives/{0}/items/{1}/versions/{2}/restoreVersion'.format(
        drive['id'], item['id'], encode_path(version_id)), expect_json=False)
    return {'restored': True, 'file_path': file_path, 'version_id': version_id, 'driveId': drive['id']}


def _resolve_list(client: GraphClient, site_id: str, list_name: str) -> dict:
    """A list by display name, internal name or id (case-insensitive for names)."""
    wanted = list_name.lower()
    for candidate in client.collect('/sites/{0}/lists'.format(site_id)):
        names = {str(candidate.get('id') or '').lower(), str(candidate.get('name') or '').lower(),
                 str(candidate.get('displayName') or '').lower()}
        if wanted in names:
            return candidate
    raise ConnectorError('No list named {0!r} on this site'.format(list_name))


def _list_item_out(client: GraphClient, site_id: str, list_id: str, item: dict) -> dict:
    return {'id': item.get('id'), 'list_id': list_id, 'webUrl': item.get('webUrl'),
            'createdDateTime': item.get('createdDateTime'),
            'lastModifiedDateTime': item.get('lastModifiedDateTime'),
            'fields': item.get('fields') or {}}


def get_list_item(config, params, **kwargs):
    client, site = _site_context(config, params, kwargs)
    item_id = _text(params, 'item_id', required=True)
    lst = _resolve_list(client, site['id'], _text(params, 'list_name', required=True))
    item = client.request('GET', '/sites/{0}/lists/{1}/items/{2}'.format(site['id'], lst['id'], encode_path(item_id)),
                          params={'expand': 'fields'})
    return _list_item_out(client, site['id'], lst['id'], item) | {'list_name': lst.get('displayName') or lst.get('name')}


def create_list_item(config, params, **kwargs):
    client, site = _site_context(config, params, kwargs)
    fields = _json_object(params, 'fields')
    lst = _resolve_list(client, site['id'], _text(params, 'list_name', required=True))
    created = client.request('POST', '/sites/{0}/lists/{1}/items'.format(site['id'], lst['id']),
                             json_body={'fields': fields})
    full = client.request('GET', '/sites/{0}/lists/{1}/items/{2}'.format(site['id'], lst['id'], created['id']),
                          params={'expand': 'fields'})
    return _list_item_out(client, site['id'], lst['id'], full) | {
        'list_name': lst.get('displayName') or lst.get('name')}


def update_list_item(config, params, **kwargs):
    client, site = _site_context(config, params, kwargs)
    item_id = _text(params, 'item_id', required=True)
    fields = _json_object(params, 'fields')
    lst = _resolve_list(client, site['id'], _text(params, 'list_name', required=True))
    base = '/sites/{0}/lists/{1}/items/{2}'.format(site['id'], lst['id'], encode_path(item_id))
    client.request('PATCH', base + '/fields', json_body=fields)
    full = client.request('GET', base, params={'expand': 'fields'})
    return _list_item_out(client, site['id'], lst['id'], full) | {
        'list_name': lst.get('displayName') or lst.get('name'), 'updated_fields': sorted(fields)}


def upload_file_large(config, params, **kwargs):
    """Upload a FortiSOAR attachment through a Graph upload session, in fragments.

    Each fragment is a multiple of 320 KiB (default 3200 KiB). The session URL is used
    without a bearer token. A failed fragment cancels the session and raises.
    """
    file_name = _name_part(params, 'file_name')
    attachment_ref = _text(params, 'attachment_id', required=True)
    chunk_kb = _int(params, 'chunk_size_kb', DEFAULT_CHUNK_KB, MAX_CHUNK // 1024)
    chunk = chunk_kb * 1024
    if chunk < MIN_CHUNK or chunk > MAX_CHUNK or chunk % CHUNK_UNIT:
        raise ConnectorError('chunk_size_kb must be a multiple of 320 between 320 and 60000')
    client, site, drive = _context(config, params, kwargs)
    folder = _text(params, 'folder_path')
    _require_folder(client, drive['id'], folder)
    content = read_attachment(attachment_ref)
    if not content:
        raise ConnectorError('attachment is empty; nothing to upload')
    path = (folder + '/' + file_name).strip('/') if folder else file_name
    session = client.request('POST', _item_url(drive['id'], path) + ':/createUploadSession',
                             json_body={'item': {'@microsoft.graph.conflictBehavior': 'replace',
                                                 'name': file_name}})
    upload_url = session.get('uploadUrl') or ''
    if not upload_url:
        raise ConnectorError('Graph did not return an upload URL')
    allowed = {urlparse(graph.graph_base()).netloc, urlparse(_text(params, 'site_url')).netloc}
    total, sent, final, chunks = len(content), 0, None, 0
    try:
        while sent < total:
            end = min(sent + chunk, total)
            response = client.upload_fragment(upload_url, content[sent:end],
                                              'bytes {0}-{1}/{2}'.format(sent, end - 1, total), allowed)
            chunks += 1
            sent = end
            if response.status_code in (200, 201):
                final = response.json()
    except ConnectorError:
        client.cancel_upload_session(upload_url, allowed)
        raise
    if final is None:
        raise ConnectorError('upload session ended without a file')
    return _item_out(final, folder) | {'path': path, 'bytes': total, 'chunks': chunks,
                                       'chunk_size_kb': chunk_kb, 'sha256': _sha256(content)}


def execute_api_request(config, params, **kwargs):
    """Generic Microsoft Graph v1.0 call (pass-through). Foreign hosts are refused.

    A Graph error is returned as data (status_code and body) instead of failing the step,
    so a playbook can branch on it.
    """
    method = _choice(params, 'method', EXECUTE_METHODS, 'GET')
    target = _text(params, 'endpoint', required=True)
    if '://' in target:
        if not target.startswith(graph.graph_base() + '/'):
            raise ConnectorError('endpoint must be a Graph v1.0 path (or a URL under the Graph base)')
        target = target[len(graph.graph_base()):]
    if not target.startswith('/'):
        target = '/' + target
    query = params.get('query_params')
    if isinstance(query, str) and query.strip():
        query = json.loads(query)
    if query is not None and not isinstance(query, dict):
        raise ConnectorError('query_params must be a JSON object')
    body = params.get('payload')
    if isinstance(body, str) and body.strip():
        body = json.loads(body)
    client = GraphClient(config, kwargs.get('connector_info'))
    response = client.request(method, target, params=query or None,
                              json_body=body if body not in (None, '') else None,
                              expect_json=False, allow=tuple(range(400, 600)))
    try:
        parsed = response.json() if response.content else None
    except ValueError:
        parsed = response.text[:4000]
    return {'method': method, 'endpoint': target, 'status_code': response.status_code,
            'ok': response.status_code < 400, 'body': parsed}


NEW_OPERATIONS = {
    'create_folder': create_folder,
    'move_item': move_item,
    'copy_item': copy_item,
    'list_versions': list_versions,
    'restore_version': restore_version,
    'get_list_item': get_list_item,
    'create_list_item': create_list_item,
    'update_list_item': update_list_item,
    'upload_file_large': upload_file_large,
    'execute_api_request': execute_api_request,
}


operations = {
    'health_check': health_check,
    'get_site': get_site,
    'get_lists': get_lists,
    'list_drives': list_drives,
    'get_drive': get_drive,
    'list_site_libraries': list_site_libraries,
    'list_folder': list_folder,
    'search_files': search_files,
    'get_file_metadata': get_file_metadata,
    'read_file_content': read_file_content,
    'upload_file': upload_file,
    'delete_file': delete_file,
    'list_permissions': list_permissions,
    'create_sharing_link': create_sharing_link,
    'revoke_permission': revoke_permission,
    'invite_user': invite_user,
    'audit_sharing': audit_sharing,
    'sharing_snapshot': sharing_snapshot,
    'diff_sharing_snapshot': diff_sharing_snapshot,
    'list_recent_sites': list_recent_sites,
    'get_site_governance': get_site_governance,
    'add_group_owner': add_group_owner,
    'set_group_visibility': set_group_visibility,
}
operations.update(NEW_OPERATIONS)
