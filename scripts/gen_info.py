#!/usr/bin/env python3
"""Generate info.json from the operation spec below (run from the repo root).

The spec is the single source of truth for operation names, parameters and
output shapes; tests/test_offline.py checks that info.json and operations.py
agree, and typed/models.py checks that every operation has an output model.
"""
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

CFG = [
    {"name": "tenant_id", "title": "Tenant ID", "type": "text", "required": True,
     "placeholder": "e.g. contoso.onmicrosoft.com", "description": "Microsoft Entra ID tenant (directory) ID or domain."},
    {"name": "client_id", "title": "Client ID", "type": "text", "required": True,
     "description": "Application (client) ID of the Entra ID app registration."},
    {"name": "client_secret", "title": "Client Secret", "type": "password", "required": True,
     "description": "Client secret of the app registration (Certificates & secrets)."},
    {"name": "site_url", "title": "Default Site URL", "type": "text", "required": False,
     "placeholder": "https://contoso.sharepoint.com/sites/soc",
     "description": "Optional default site. Operations take site_url as a parameter, which overrides this."},
    {"name": "internal_domains", "title": "Internal Domains", "type": "text", "required": False,
     "placeholder": "contoso.com,contoso.onmicrosoft.com",
     "description": "(Optional) Comma-separated domains of your organisation. A grantee outside them is reported as an external grantee. Without this, only guest identities (#EXT#) are external."},
    {"name": "verify_ssl", "title": "Verify SSL", "type": "checkbox", "required": False, "value": True,
     "description": "Specifies whether SSL certificates are to be verified."},
    {"name": "search_region", "title": "Search Region", "type": "text", "required": False, "value": "NAM",
     "description": "Microsoft Search region for application permissions: NAM, EUR, APC, etc. Default NAM."},
    {"name": "timeout", "title": "Timeout (seconds)", "type": "integer", "required": False, "value": 60,
     "description": "Timeout for each Graph request."},
]

P_SITE = {"title": "Site URL", "type": "text", "name": "site_url", "required": True,
          "description": "SharePoint site URL, for example https://contoso.sharepoint.com/sites/soc."}
P_LIB = {"title": "Document Library", "type": "text", "name": "library", "required": False,
         "description": "(Optional) Document library name. Default: the site's default library (Documents)."}
P_FILE = {"title": "File Path", "type": "text", "name": "file_path", "required": True,
          "description": "Path of the file inside the library, for example SOC Lab Seed/report.txt."}
P_FOLDER = {"title": "Folder Path", "type": "text", "name": "folder_path", "required": False,
            "description": "(Optional) Folder path inside the library. Default: library root."}
P_LIMIT = {"title": "Limit", "type": "integer", "name": "limit", "required": False,
           "description": "(Optional) Stop after this many items."}

OPS = [
    ("health_check", "Health Check", "Acquire a Graph token and read the root site.", "health_check", [],
     {"status": "string", "tenant_site": "string", "site_id": "string"}),
    ("get_site", "Get Site", "Read one SharePoint site by URL.", "get_site", [P_SITE],
     {"id": "string", "name": "string", "displayName": "string", "webUrl": "string"}),
    ("get_lists", "Get Lists", "List the lists and libraries of a site.", "get_lists", [P_SITE, P_LIMIT],
     {"items": "array of lists", "count": "integer"}),
    ("list_folder", "List Folder", "List the children of a folder (or the library root).", "investigation",
     [P_SITE, P_LIB, P_FOLDER, P_LIMIT], {"items": "array of drive items", "count": "integer"}),
    ("search_files", "Search Files", "Search a library by name and content (Graph drive search).", "investigation",
     [P_SITE, P_LIB, {"title": "Query", "type": "text", "name": "query", "required": True,
                      "description": "Search text. Graph matches file names and content."}, P_LIMIT],
     {"items": "array of drive items", "count": "integer"}),
    ("get_file_metadata", "Get File Metadata", "Read one file or folder by path.", "investigation",
     [P_SITE, P_LIB, P_FILE], {"id": "string", "name": "string", "path": "string", "webUrl": "string"}),
    ("read_file_content", "Download File", "Download a file and store it as a FortiSOAR attachment.", "investigation",
     [P_SITE, P_LIB, P_FILE], {"attachment": "object", "size": "integer", "name": "string"}),
    ("upload_file", "Upload File", "Upload a FortiSOAR attachment into a library, replacing a file with the same name.",
     "remediation", [P_SITE, P_LIB, P_FOLDER,
                     {"title": "File Name", "type": "text", "name": "file_name", "required": True,
                      "description": "Name of the file in SharePoint (no slashes)."},
                     {"title": "Attachment", "type": "text", "name": "attachment_id", "required": True,
                      "description": "FortiSOAR attachment id, IRI or file IRI."}],
     {"id": "string", "name": "string", "path": "string", "bytes": "integer"}),
    ("delete_file", "Delete File", "Delete a file (it moves to the site recycle bin).", "remediation",
     [P_SITE, P_LIB, P_FILE], {"deleted": "boolean", "file_path": "string"}),
    ("list_permissions", "List Permissions", "List who can reach a file and how (links and grants), with exposure flags.",
     "investigation", [P_SITE, P_LIB, P_FILE],
     {"items": "array of permissions", "count": "integer", "exposed": "boolean"}),
    ("create_sharing_link", "Create Sharing Link", "Create a view or edit link for a file (anonymous, organization or users).",
     "remediation", [P_SITE, P_LIB, P_FILE,
                     {"title": "Link Type", "type": "select", "name": "link_type", "required": False,
                      "options": ["view", "edit", "embed"], "description": "Default: view."},
                     {"title": "Scope", "type": "select", "name": "scope", "required": False,
                      "options": ["anonymous", "organization", "users"], "description": "Default: organization."}],
     {"id": "string", "linkScope": "string", "webUrl": "string", "exposure": "string"}),
    ("revoke_permission", "Revoke Permission", "Remove one permission (a link or a grant) from a file.", "remediation",
     [P_SITE, P_LIB, P_FILE,
      {"title": "Permission ID", "type": "text", "name": "permission_id", "required": True,
       "description": "Permission id from List Permissions or Audit Sharing."}],
     {"revoked": "boolean", "file_path": "string", "permission_id": "string"}),
    ("invite_user", "Grant File Access", "Grant one user read or write access to a file.", "remediation",
     [P_SITE, P_LIB, P_FILE,
      {"title": "Email", "type": "text", "name": "email", "required": True, "description": "Guest or member address."},
      {"title": "Role", "type": "select", "name": "role", "required": False, "options": ["read", "write"],
       "description": "Default: read."},
      {"title": "Send Invitation", "type": "checkbox", "name": "send_invitation", "required": False,
       "description": "Email the invitation (default off)."}],
     {"items": "array of permissions", "count": "integer", "email": "string"}),
    ("sharing_snapshot", "Sharing Snapshot", "Take a compact snapshot of the sharing of every file under a folder, for permission-drift baselines. Returns the snapshot as a JSON string.", "investigation",
     [P_SITE, P_LIB, P_FOLDER,
      {"title": "Recursive", "type": "checkbox", "name": "recursive", "required": False, "description": "Descend into sub-folders (default on)."},
      {"title": "Max Files", "type": "integer", "name": "max_items", "required": False, "description": "Snapshot at most this many files (default 200, max 1000)."}],
     {"file_count": "integer", "exposed_count": "integer", "truncated": "boolean", "snapshot": "string (JSON)"}),
    ("diff_sharing_snapshot", "Diff Sharing Snapshot", "Compare two snapshots and report drift: added and removed sharing entries, new and removed files, and the added link permissions that can be remediated.", "investigation",
     [{"title": "Previous Snapshot", "type": "text", "name": "previous", "required": True, "description": "Earlier snapshot JSON (from Sharing Snapshot)."},
      {"title": "Current Snapshot", "type": "text", "name": "current", "required": True, "description": "Current snapshot JSON (from Sharing Snapshot)."}],
     {"drift_count": "integer", "added": "array", "removed": "array", "new_files": "array", "removed_files": "array", "remediable": "array of link permissions to revoke", "guest_added": "array", "remediable_count": "integer"}),
    ("list_recent_sites", "List Recent Sites", "List Microsoft 365 groups (each with a SharePoint site) created at or after a time, newest first.", "investigation",
     [{"title": "Created After", "type": "text", "name": "created_after", "required": True, "description": "ISO 8601 date or timestamp (UTC). Groups created at or after this time are listed."}, P_LIMIT],
     {"sites": "array of groups", "count": "integer", "created_after": "string", "truncated": "boolean"}),
    ("get_site_governance", "Get Site Governance", "Policy facts for one Microsoft 365 group and its site: owners, visibility, guests, sensitivity label, naming. Findings: owner_missing, visibility_public, naming_bad, label_missing, guests_present.", "investigation",
     [{"title": "Group ID", "type": "text", "name": "group_id", "required": True, "description": "Microsoft 365 group id (GUID)."},
      {"title": "Naming Prefix", "type": "text", "name": "naming_prefix", "required": False, "description": "Required display name prefix. Default SOAR-."},
      {"title": "Require Sensitivity Label", "type": "boolean", "name": "require_label", "required": False, "description": "Report label_missing when no sensitivity label is set."}],
     {"owner_count": "integer", "owners": "array", "visibility": "string", "guest_count": "integer", "sensitivity_label": "string", "site_url": "string", "name_ok": "boolean", "findings": "array of strings", "verdict": "compliant or needs_review"}),
    ("add_group_owner", "Add Group Owner", "Add a user as an owner of a Microsoft 365 group. Retries while a new group is still replicating.", "remediation",
     [{"title": "Group ID", "type": "text", "name": "group_id", "required": True, "description": "Microsoft 365 group id (GUID)."},
      {"title": "Owner UPN", "type": "text", "name": "owner_upn", "required": True, "description": "User principal name of the new owner."},
      {"title": "Attempts", "type": "integer", "name": "attempts", "required": False, "description": "Retries while the group is not ready (10 s apart). Default 6."}],
     {"group_id": "string", "owner_upn": "string", "added": "boolean", "attempts": "integer"}),
    ("set_group_visibility", "Set Group Visibility", "Set a Microsoft 365 group's visibility to Public or Private.", "remediation",
     [{"title": "Group ID", "type": "text", "name": "group_id", "required": True, "description": "Microsoft 365 group id (GUID)."},
      {"title": "Visibility", "type": "text", "name": "visibility", "required": True, "description": "Public or Private."}],
     {"group_id": "string", "visibility": "string"}),
    ("audit_sharing", "Audit Sharing", "Walk a folder and report every file's sharing exposure. Findings are files with "
     "an anonymous or organisation link, a user link, or any guest grantee.", "investigation",
     [P_SITE, P_LIB, P_FOLDER,
      {"title": "Recursive", "type": "checkbox", "name": "recursive", "required": False,
       "description": "Descend into sub-folders (default on)."},
      {"title": "Max Files", "type": "integer", "name": "max_items", "required": False,
       "description": "Audit at most this many files (default 100, max 1000)."}],
     {"audited_count": "integer", "findings_count": "integer", "truncated": "boolean",
      "items": "array of audited files", "findings": "array of exposed files"}),
    ("create_folder", "Create Folder", "Create a folder under a folder (or the library root). Conflict behaviour fail (default) or rename.",
     "remediation", [P_SITE, P_LIB, P_FOLDER,
                     {"title": "Folder Name", "type": "text", "name": "folder_name", "required": True,
                      "description": "Name of the new folder (no slashes)."},
                     {"title": "Conflict Behavior", "type": "select", "name": "conflict_behavior", "required": False,
                      "options": ["fail", "rename"], "description": "Default: fail."}],
     {"id": "string", "name": "string", "path": "string", "webUrl": "string", "driveId": "string", "isFolder": "boolean"}),
    ("move_item", "Move Item", "Move a file or folder to another folder of the library, optionally renaming it.", "remediation",
     [P_SITE, P_LIB, P_FILE,
      {"title": "Destination Folder", "type": "text", "name": "destination_folder_path", "required": False,
       "description": "Drive-relative destination folder. Empty moves to the library root."},
      {"title": "New Name", "type": "text", "name": "new_name", "required": False, "description": "Optional new name."}],
     {"path": "string", "previous_path": "string", "name": "string", "webUrl": "string", "driveId": "string"}),
    ("copy_item", "Copy File", "Copy a file to another folder of the library. Graph copies asynchronously; with wait on (default) the connector polls until the copy completes.",
     "remediation", [P_SITE, P_LIB, P_FILE,
                     {"title": "Destination Folder", "type": "text", "name": "destination_folder_path", "required": False,
                      "description": "Drive-relative destination folder. Empty copies to the library root."},
                     {"title": "New Name", "type": "text", "name": "new_name", "required": False, "description": "Optional name for the copy."},
                     {"title": "Wait For Completion", "type": "checkbox", "name": "wait", "required": False,
                      "description": "Poll the monitor until the copy finishes (default on)."}],
     {"status": "string", "file_path": "string", "destination_path": "string", "new_item": "object"}),
    ("list_versions", "List File Versions", "List the version history of a file (newest first, as Graph returns it).", "investigation",
     [P_SITE, P_LIB, P_FILE], {"items": "array of versions", "count": "integer"}),
    ("get_list_item", "Get List Item", "Read one item of a SharePoint list with its fields.", "investigation",
     [P_SITE, {"title": "List", "type": "text", "name": "list_name", "required": True, "description": "List display name, internal name or id."},
      {"title": "Item ID", "type": "text", "name": "item_id", "required": True, "description": "List item id."}],
     {"id": "string", "list_name": "string", "fields": "object"}),
    ("create_list_item", "Create List Item", "Create an item in a SharePoint list from a JSON object of field values.", "remediation",
     [P_SITE, {"title": "List", "type": "text", "name": "list_name", "required": True, "description": "List display name, internal name or id."},
      {"title": "Fields (JSON)", "type": "text", "name": "fields", "required": True, "description": "JSON object: column internal name to value."}],
     {"id": "string", "list_name": "string", "fields": "object"}),
    ("update_list_item", "Update List Item", "Update some fields of a SharePoint list item (only the keys given change).", "remediation",
     [P_SITE, {"title": "List", "type": "text", "name": "list_name", "required": True, "description": "List display name, internal name or id."},
      {"title": "Item ID", "type": "text", "name": "item_id", "required": True, "description": "List item id."},
      {"title": "Fields (JSON)", "type": "text", "name": "fields", "required": True, "description": "JSON object of the fields to change."}],
     {"id": "string", "list_name": "string", "updated_fields": "array", "fields": "object"}),
    ("upload_file_large", "Upload Large File", "Upload a FortiSOAR attachment in chunks through a Graph upload session (for files above about 4 MB). Replaces a file with the same name.",
     "remediation", [P_SITE, P_LIB, P_FOLDER,
                     {"title": "File Name", "type": "text", "name": "file_name", "required": True, "description": "Name in SharePoint (no slashes)."},
                     {"title": "Attachment", "type": "text", "name": "attachment_id", "required": True, "description": "FortiSOAR attachment id, IRI or file IRI."},
                     {"title": "Chunk Size (KiB)", "type": "integer", "name": "chunk_size_kb", "required": False,
                      "description": "Fragment size, a multiple of 320 (default 3200)."}],
     {"id": "string", "name": "string", "path": "string", "bytes": "integer", "chunks": "integer", "sha256": "string"}),
    ("execute_api_request", "Execute Graph Request", "Call any Microsoft Graph v1.0 endpoint (pass-through). Graph errors come back as data (status_code, body).",
     "investigation", [
         {"title": "Method", "type": "select", "name": "method", "required": True, "options": ["GET", "POST", "PATCH", "PUT", "DELETE"], "description": "HTTP method."},
         {"title": "Endpoint", "type": "text", "name": "endpoint", "required": True, "description": "Path under /v1.0, for example /sites/{id}/lists. Full Graph URLs are accepted; other hosts are refused."},
         {"title": "Query Parameters (JSON)", "type": "text", "name": "query_params", "required": False, "description": "JSON object of query parameters."},
         {"title": "Payload (JSON)", "type": "text", "name": "payload", "required": False, "description": "JSON body for POST, PATCH or PUT."}],
     {"status_code": "integer", "ok": "boolean", "body": "object"}),
]



def _schema(props):
    return {"type": "object", "properties": {k: {"description": v} for k, v in props.items()}}


def build():
    info = json.loads((ROOT / "info.json").read_text())
    info["version"] = "3.0.0"
    info["label"] = "Microsoft SharePoint v2"
    info["name"] = "microsoft-sharepoint-v2"
    info["description"] = (
        "Microsoft SharePoint Online on Microsoft Graph v1.0. Sites, document libraries, folders and files (create, move, copy, version history, chunked upload); list items; any Graph call; "
        "download a file as a FortiSOAR attachment and upload one back; search a library; read who can reach a "
        "file and revoke or grant access; create sharing links; and audit a folder's sharing exposure for "
        "oversharing reviews. Application-only (client credentials): the app needs Sites.ReadWrite.All and "
        "Files.ReadWrite.All with admin consent. Replaces the legacy SharePoint ACS flow of 1.0.0.")
    info["category"] = "Content Management"
    info.pop("help_online", None)
    info["operations"] = []
    for name, title, desc, category, params, outs in OPS:
        info["operations"].append({
            "operation": name, "title": title, "description": desc, "enabled": True,
            "annotation": name, "category": category, "parameters": params,
            "output_schema": _schema(outs)})
    info["configuration"] = {"fields": CFG}
    (ROOT / "info.json").write_text(json.dumps(info, indent=2) + "\n")
    print("info.json:", len(info["operations"]), "operations")


if __name__ == "__main__":
    build()
