"""Operations of the Microsoft SharePoint connector (2.0.0, Microsoft Graph v1.0).

Every operation takes (config, params, **kwargs) and returns a plain dict that
typed/models.py validates (OPERATION_MODELS maps operation name to model).

Files are addressed by site URL + document library + drive-relative path,
for example site_url=https://contoso.sharepoint.com/sites/soc, library=Documents,
file_path=SOC Lab Seed/report.txt. The library is optional and defaults to the
site's default document library.
"""

from __future__ import annotations

import base64
import json
from urllib.parse import urlparse

from connectors.core.connector import ConnectorError, get_logger

from . import graph
from .graph import GraphClient, encode_item_path, encode_path

logger = get_logger('microsoft-sharepoint')

MAX_AUDIT_ITEMS = 1000
DEFAULT_LIMIT = 200
ROLES_READ = ('read', 'write')
LINK_TYPES = ('view', 'edit', 'embed')
LINK_SCOPES = ('anonymous', 'organization', 'users')
EXTERNAL_MARKER = '#ext#'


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


def _context(config: dict, params: dict, kwargs: dict):
    _check_paths(params)
    client = GraphClient(config, kwargs.get('connector_info'))
    site = resolve_site(client, _text(params, 'site_url', required=True))
    drive = resolve_drive(client, site['id'], _text(params, 'library'))
    return client, site, drive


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
        'isFolder': 'folder' in item, 'childCount': (item.get('folder') or {}).get('childCount'),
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
    client = GraphClient(config, kwargs.get('connector_info'))
    return _site_out(resolve_site(client, _text(params, 'site_url', required=True)))


def get_lists(config, params, **kwargs):
    client, site, _ = _context(config, params, kwargs)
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
    site_url = _text(params, 'site_url', required=True).rstrip('/')
    hits_out, offset, total = [], 0, None
    while len(hits_out) < limit:
        size = min(max(limit - len(hits_out), 1), 100)
        body = {'requests': [{'entityTypes': ['driveItem'],
                              'query': {'queryString': '({0}) path:"{1}"'.format(query, site_url)},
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
                             _path_from_parent(resource))
            item['summary'] = hit.get('summary')
            hits_out.append(item)
        offset += len(hits)
        if total is not None and offset >= total:
            break
    hits_out = hits_out[:limit]
    return {'drive_id': drive['id'], 'query': query, 'items': hits_out, 'count': len(hits_out)}


def _path_from_parent(resource: dict) -> str:
    """Drive-relative folder path from a search hit's parentReference (empty for root)."""
    ref = resource.get('parentReference') or {}
    marker = 'root:'
    raw = ref.get('path') or ''
    if marker in raw:
        return raw.split(marker, 1)[1].lstrip('/')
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
            'attachment': attachment}


def upload_file(config, params, **kwargs):
    file_name = _text(params, 'file_name', required=True)
    attachment_ref = _text(params, 'attachment_id', required=True)
    if '/' in file_name:
        raise ConnectorError('file_name must not contain "/"')
    client, site, drive = _context(config, params, kwargs)
    folder = _text(params, 'folder_path')
    content = read_attachment(attachment_ref)
    path = (folder + '/' + file_name).strip('/') if folder else file_name
    item = client.request('PUT', _item_url(drive['id'], path) + ':/content', data=content,
                          headers={'Content-Type': 'application/octet-stream'})
    return _item_out(item, folder) | {'path': path, 'bytes': len(content)}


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


operations = {
    'health_check': health_check,
    'get_site': get_site,
    'get_lists': get_lists,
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
}
