# Microsoft SharePoint connector: release notes

## 5.0.1

- Optional base-URL override fields (leave empty for the real service; set to a mock server for demos and tests). With the fields empty nothing changes.

## 5.0.0

Major version: this package now carries the whole OneDrive surface, and `microsoft-onedrive-v2`
(3.0.0) is retired. Install this version and move any OneDrive playbook to it; the four OneDrive
playbooks are in this package's `playbooks/playbooks.yaml`.

- OneDrive operations, mapped to this connector's names (every OneDrive operation has an equivalent;
  nothing was dropped): Get Item is Get File Metadata; Download File is Download File (read_file_content);
  Delete Item is Delete File; Copy File is Copy File (copy_item, with a `dst_*` target for another
  drive or user); Move Item, Create Folder, List Folder, List Versions, Restore Version, Search Files,
  Create Sharing Link, List Permissions, Revoke Permission and Execute API Request keep their behaviour.
  The parameter names differ: `file_path` for an item path, `folder_path` for a folder,
  `destination_folder_path` for a move or copy target, `folder_path` as the parent of Create Folder.
- List File Versions takes `limit` (default 200, maximum 1000), as the OneDrive operation did. The
  archive and version-rollback playbooks depend on it.
- Operation names and required parameters are unchanged from 4.0.3. The major bump records the
  retirement of the OneDrive connector, not a breaking change to this connector's operations.
- Tests: a guard checks that every parameter a connector step sends is an input of that operation.

## 4.0.3

- Search Files: files were reported as folders (search hits carry an empty folder facet), so the archive playbook never archived a match. The folder flag now tests the facet's value.

## 4.0.2

- Dropdowns: the Document Library parameter fills its dropdown from the new hidden operation
  List Site Libraries (`apiOperation`, re-fetched when Site URL changes, `apiOnchange`). The
  operation returns a plain list of library names. Not a playbook step (`visible: false`).
- Not yet: a Site or User picker and a target selector (drive / user / site). Site and user
  need list operations this connector does not have (the Graph site and user listings need
  more permissions than the app is granted), so those fields stay free text.

## 4.0.1

First build of the merged SharePoint and OneDrive connector (the 4.0.0 bundle, with the restore_version
file_path parameter declared; the box runs this build). Replaces `microsoft-onedrive-v2` (3.0.0).

One connector for SharePoint and OneDrive. It replaces `microsoft-onedrive-v2` (3.0.0), which is
superseded: install this version and move any OneDrive playbooks to it. `microsoft-onedrive-v2` is
left installed as it is; uninstall it when no playbook uses it.

- Every file and folder operation takes one target: `drive_id` (any drive), `user_id` (a personal
  OneDrive) or `site_url` with `library`. `drive_id` wins over `user_id`, which wins over `site_url`.
  `site_url` is no longer required on file operations.
- New: List Drives (a user's drives or a site's libraries), Get Drive (the drive a target names),
  Restore File Version (make an earlier version current; the replaced version stays in history).
- Copy File takes an optional destination target (`dst_drive_id`, `dst_user_id`, `dst_site_url`,
  `dst_library`). Copying to another drive reads the bytes and writes them there (the destination
  folder must exist). Without a destination target, the copy is the same server-side Graph copy as before.
- Search File scopes to the drive's web URL (the library, or the user's OneDrive web URL), so it works
  for a drive_id or user_id target too. Personal drives can return no hits on some tenants; search a library.
- OneDrive names map to these operations: Download File is Download File (`read_file_content`),
  Delete Item is Delete File (`delete_file`), Copy File is Copy File (`copy_item`), Get Item is Get File
  Metadata (`get_file_metadata`), Move Item takes `destination_folder_path` (was `dst_folder_path`),
  and every `item_path` is `file_path`. Get Item and the OneDrive copy_file are removed.
- Fixed: the search filter path no longer depends on a site URL, so a drive-only target is searchable.

## 3.0.0

- Renamed the connector to `microsoft-sharepoint-v2` (label "Microsoft SharePoint v2"). It was `microsoft-sharepoint`. Install `microsoft-sharepoint-v2` alongside `microsoft-sharepoint`: this is a separate connector, not an upgrade in place, and `microsoft-sharepoint` and its configurations are left as they are.
- Sample playbooks moved to the collection "SOC Use Cases - Microsoft SharePoint v2 connector (lab)", so they do not overwrite the `microsoft-sharepoint` playbooks.

## 2.3.1

- Create List Item and Update List Item have live success mocks (captured on a scratch list
  created with Sites.Manage.All, then removed). Both are off the live exception list.

## 2.3.0

Nine operations added, and every operation now has a typed output model, a live
success mock, a live (or recorded) error mock and an offline test. A coverage test
fails the build if any operation lacks one of them.

- Folders and files: Create Folder, Move Item (move and rename), Copy File (asynchronous
  copy, polled to completion, optional wait), List File Versions, and Upload Large File
  (Graph upload session in 320 KiB multiples, default 3200 KiB; a failed fragment cancels
  the session).
- SharePoint lists: Get List Item, Create List Item, Update List Item (fields as JSON).
- Execute Graph Request: generic Microsoft Graph v1.0 pass-through. Graph errors are
  returned as data (status_code, ok, body). Foreign hosts are refused.
- Upload File and Download File now report sha256 of the bytes sent or received, so a
  round trip can be checked without a second download.
- Fixed: Upload File and Upload Large File refuse a missing folder. Graph silently created
  the missing folder on a path upload before.
- Fixed: Create Folder refuses a missing parent (Graph silently created it before).
- Fixed: Copy File accepts the monitor URL on the site host, not only on Graph.
- Known limit: Create List Item and Update List Item are not proven live. The app cannot
  create SharePoint lists (accessDenied with Sites.ReadWrite.All), so there is no writable
  list on the lab site. Unblocking needs a tenant permission decision (Sites.Manage.All) or
  a list created by hand. The offline suite covers both operations.

Playbook: "SharePoint - File quarantine round trip" (upload to a quarantine folder, read
back and compare SHA-256 with the expected hash, organisation link, revoke, delete).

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
