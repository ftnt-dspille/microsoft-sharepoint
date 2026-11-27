# Microsoft SharePoint connector: release notes

## 2.2.0

New-site governance. Four operations for Microsoft 365 groups (each carries a SharePoint
site): list recent sites created since a time, read a group's policy facts (owners,
visibility, guests, sensitivity label, naming), add an owner (retries while a new group
replicates), and set visibility Public or Private.

Playbooks: "SharePoint - New site governance" lists new groups and runs "SharePoint - Site
governance check" for each one. A missing owner is added automatically. A Public group
waits for an analyst (manual_input approval) before it is made Private. A bad name mails
the owner through graph-mail. The parent is started by hand for now: it takes created_after,
owner_upn and notify_to inputs, which a cron schedule cannot pass. A scheduled run needs
the parent to compute its own lookback window first.

Also in 2.2.0: the drift playbook checks each step's state, not just the run status.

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
