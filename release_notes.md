# Microsoft SharePoint connector: release notes

## 2.0.0

Rebuilt on Microsoft Graph v1.0. The 1.0.0 connector authenticated with the
legacy SharePoint ACS app-only flow (appinv.aspx), which cannot be granted on
tenants created after Microsoft retired that path. 2.0.0 uses client
credentials against Entra ID and the Graph sites, drives and search APIs.

Breaking for 1.0.0 configurations: the config is now tenant_id, client_id,
client_secret, site_url (optional default), search_region, internal_domains,
verify_ssl, timeout. Create a new configuration; the 1.0.0 `site` field is gone.

Operations (14): health_check, get_site, get_lists, list_folder, search_files,
get_file_metadata, read_file_content, upload_file, delete_file,
list_permissions, create_sharing_link, revoke_permission, invite_user,
audit_sharing.

Changes against 1.0.0:
- Search uses Microsoft Search (POST /search/query with an explicit region).
  Graph's drive-level search returns 500 for application tokens on the lab tenant.
- upload_file replaces a file with the same name; no parent_id parameter.
- read_file_content keeps the 1.0.0 behaviour of storing the file as a FortiSOAR attachment.
- New: sharing exposure reads (list_permissions, audit_sharing), sharing link
  create and revoke, guest grant, and folder-level exposure audit for oversharing reviews.
- Guest detection: #EXT# in the login name, or an address outside internal_domains.
- Inputs are validated before any network call.

Required Graph application permissions (admin consent): Sites.ReadWrite.All and
Files.ReadWrite.All. Anonymous sharing links need the tenant's external sharing
policy to allow them; otherwise create_sharing_link with scope anonymous fails
with sharingDisabled.
