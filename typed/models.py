"""Pydantic models for every operation's output.

Used by tests (fixtures captured from the live tenant must validate) and by
playbook mock_result checks. The connector itself returns plain dicts; these
models are the contract, and extra keys are allowed so a Graph field added
later does not break a playbook.
"""
from __future__ import annotations

from typing import Any, Optional

from pydantic import BaseModel, ConfigDict, RootModel


class _Out(BaseModel):
    model_config = ConfigDict(extra="allow")


class Site(_Out):
    id: Optional[str] = None
    name: Optional[str] = None
    displayName: Optional[str] = None
    webUrl: Optional[str] = None
    description: Optional[str] = None
    createdDateTime: Optional[str] = None
    lastModifiedDateTime: Optional[str] = None


class Drive(_Out):
    id: Optional[str] = None
    name: Optional[str] = None
    driveType: Optional[str] = None
    webUrl: Optional[str] = None
    owner: Optional[str] = None
    quotaTotal: Optional[int] = None
    quotaUsed: Optional[int] = None


class DriveList(_Out):
    items: list[Drive]
    count: int


class LibraryNames(RootModel[list[str]]):
    """Output of the dropdown operation: a plain list of library names."""


class Health(_Out):
    status: str
    tenant_site: Optional[str] = None
    site_id: Optional[str] = None


class SharePointList(_Out):
    id: Optional[str] = None
    name: Optional[str] = None
    displayName: Optional[str] = None
    webUrl: Optional[str] = None
    template: Optional[str] = None
    hidden: Optional[bool] = None
    createdDateTime: Optional[str] = None
    lastModifiedDateTime: Optional[str] = None


class GetListsOutput(_Out):
    site: Site
    items: list[SharePointList]
    count: int


class DriveItem(_Out):
    id: Optional[str] = None
    name: str = ""
    path: str = ""
    webUrl: Optional[str] = None
    size: Optional[int] = None
    isFolder: bool = False
    childCount: Optional[int] = None
    mimeType: Optional[str] = None
    createdDateTime: Optional[str] = None
    lastModifiedDateTime: Optional[str] = None
    createdBy: Optional[str] = None
    lastModifiedBy: Optional[str] = None


class FolderListing(_Out):
    drive_id: str
    folder_path: str
    items: list[DriveItem]
    count: int


class SearchOutput(_Out):
    drive_id: str
    query: str
    items: list[DriveItem]
    count: int


class FileMetadata(DriveItem):
    driveId: str


class Attachment(_Out):
    id: Optional[Any] = None
    name: Optional[str] = None
    model_config = ConfigDict(extra="allow", populate_by_name=True)


class ReadFileOutput(_Out):
    file_path: str
    name: Optional[str] = None
    size: int
    sha256: str
    attachment: Attachment


class UploadOutput(DriveItem):
    bytes: int
    sha256: str


class DeleteOutput(_Out):
    deleted: bool
    file_path: str
    driveId: str
    note: str


class Grantee(_Out):
    kind: str
    displayName: Optional[str] = None
    email: Optional[str] = None
    id: Optional[str] = None


class Permission(_Out):
    id: Optional[str] = None
    roles: list[str] = []
    linkType: Optional[str] = None
    linkScope: Optional[str] = None
    webUrl: Optional[str] = None
    inherited: bool = False
    grantees: list[Grantee] = []
    exposure: str
    externalGrantee: bool = False
    expirationDateTime: Optional[str] = None


class PermissionsOutput(_Out):
    file_path: str
    items: list[Permission]
    count: int
    exposed: bool


class SharingLinkOutput(Permission):
    file_path: str


class RevokeOutput(_Out):
    revoked: bool
    file_path: str
    permission_id: str


class InviteOutput(_Out):
    file_path: str
    email: str
    items: list[Permission]
    count: int


class AuditedFile(DriveItem):
    permissions: list[Permission]


class AuditFinding(AuditedFile):
    exposures: list[Permission]


class AuditOutput(_Out):
    folder_path: str
    drive_id: str
    audited_count: int
    findings_count: int
    truncated: bool
    folders_pending: int
    items: list[AuditedFile]
    findings: list[AuditFinding]


class SharingSnapshot(_Out):
    folder_path: str
    drive_id: str
    file_count: int
    exposed_count: int
    truncated: bool
    snapshot: str
    snapshot_b64: str


class SnapshotDiff(_Out):
    drift_count: int
    added: list[dict]
    removed: list[dict]
    new_files: list[str]
    removed_files: list[str]
    remediable: list[dict]
    guest_added: list[str]
    remediable_count: int


class GroupSummary(_Out):
    group_id: str
    display_name: Optional[str] = None
    created: Optional[str] = None
    visibility: Optional[str] = None


class RecentSites(_Out):
    sites: list[GroupSummary]
    count: int
    created_after: str
    truncated: bool


class SiteGovernance(_Out):
    group_id: str
    display_name: str
    created: Optional[str] = None
    visibility: Optional[str] = None
    owner_count: int
    owners: list[Optional[str]]
    guest_count: int
    sensitivity_label: Optional[str] = None
    site_url: Optional[str] = None
    name_ok: bool
    findings: list[str]
    verdict: str


class OwnerAdded(_Out):
    group_id: str
    owner_upn: str
    added: bool
    attempts: int


class VisibilitySet(_Out):
    group_id: str
    visibility: str


class CreatedFolder(DriveItem):
    driveId: str
    path: str


class MovedItem(DriveItem):
    path: str
    previous_path: str
    driveId: str


class CopiedItem(_Out):
    file_path: str
    destination_path: str
    status: str
    driveId: str
    destination_drive_id: Optional[str] = None
    new_item: Optional[DriveItem] = None


class RestoredVersion(_Out):
    restored: bool
    file_path: str
    version_id: str
    driveId: str


class ItemVersion(_Out):
    id: Optional[str] = None
    lastModifiedDateTime: Optional[str] = None
    size: Optional[int] = None
    lastModifiedBy: Optional[str] = None


class VersionList(_Out):
    file_path: str
    driveId: str
    items: list[ItemVersion]
    count: int


class ListItem(_Out):
    id: Optional[str] = None
    list_id: str
    list_name: Optional[str] = None
    webUrl: Optional[str] = None
    createdDateTime: Optional[str] = None
    lastModifiedDateTime: Optional[str] = None
    fields: dict[str, Any]


class ListItemUpdated(ListItem):
    updated_fields: list[str]


class LargeUpload(DriveItem):
    path: str
    bytes: int
    chunks: int
    chunk_size_kb: int
    sha256: str


class ExecuteResult(_Out):
    method: str
    endpoint: str
    status_code: int
    ok: bool
    body: Any = None


OPERATION_MODELS: dict[str, type[BaseModel]] = {
    "health_check": Health,
    "get_site": Site,
    "get_lists": GetListsOutput,
    "list_drives": DriveList,
    "get_drive": Drive,
    "list_site_libraries": LibraryNames,
    "list_folder": FolderListing,
    "search_files": SearchOutput,
    "get_file_metadata": FileMetadata,
    "read_file_content": ReadFileOutput,
    "upload_file": UploadOutput,
    "delete_file": DeleteOutput,
    "list_permissions": PermissionsOutput,
    "create_sharing_link": SharingLinkOutput,
    "revoke_permission": RevokeOutput,
    "invite_user": InviteOutput,
    "audit_sharing": AuditOutput,
    "sharing_snapshot": SharingSnapshot,
    "diff_sharing_snapshot": SnapshotDiff,
    "list_recent_sites": RecentSites,
    "get_site_governance": SiteGovernance,
    "add_group_owner": OwnerAdded,
    "set_group_visibility": VisibilitySet,
    "create_folder": CreatedFolder,
    "move_item": MovedItem,
    "copy_item": CopiedItem,
    "list_versions": VersionList,
    "restore_version": RestoredVersion,
    "get_list_item": ListItem,
    "create_list_item": ListItem,
    "update_list_item": ListItemUpdated,
    "upload_file_large": LargeUpload,
    "execute_api_request": ExecuteResult,
}
