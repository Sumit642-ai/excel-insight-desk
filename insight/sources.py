"""Excel Insight - where the data comes from.

A "source" lists spreadsheet files and gives the widget a local copy of each one.
Today:
  FolderSource  - every Excel/CSV file in a folder (optionally its subfolders), watched for changes
  FilesSource   - files the user picked or dropped
Later (slots ready below):
  SharePointSource, GoogleDriveSource - download files through the provider's API into a local cache

Tip that works today with no code: a SharePoint library, OneDrive or Google Drive can be synced to
File Explorer (SharePoint "Sync" / "Add shortcut to My files", Google Drive for desktop). Point
FolderSource at that synced folder and the widget follows the files the team saves there.
"""
from __future__ import annotations

import os
import tempfile
from dataclasses import dataclass
from pathlib import Path

FILE_TYPES = (".xlsx", ".xlsm", ".xls", ".csv", ".tsv")
CACHE = Path(tempfile.gettempdir()) / "ExcelInsight" / "downloads"


def is_spreadsheet(p: Path) -> bool:
    name = p.name
    return (p.suffix.lower() in FILE_TYPES and not name.startswith("~$")  # Excel's lock files while a file is open
            and not name.startswith(".") and p.is_file())


@dataclass
class FileRef:
    name: str
    path: Path          # local path (for remote sources: the cached download)
    modified: float
    size: int


class Source:
    """Base class: every source can list its files, describe itself and be saved in settings."""
    kind = "base"

    def describe(self) -> str:
        raise NotImplementedError

    def list_files(self) -> list[FileRef]:
        raise NotImplementedError

    def watch_paths(self) -> list[str]:
        """Local paths the widget should watch for changes (remote sources are polled instead)."""
        return []

    def poll_seconds(self) -> int:
        """How often to re-check for changes when there is nothing to watch (0 = never)."""
        return 0

    def to_config(self) -> dict:
        raise NotImplementedError

    @staticmethod
    def from_config(cfg: dict | None) -> "Source | None":
        if not cfg:
            return None
        kinds = {c.kind: c for c in (FolderSource, FilesSource, SharePointSource, GoogleDriveSource)}
        cls = kinds.get(cfg.get("kind"))
        try:
            return cls.from_dict(cfg) if cls else None
        except (KeyError, TypeError, ValueError):
            return None


def _ref(p: Path) -> FileRef:
    st = p.stat()
    return FileRef(p.name, p, st.st_mtime, st.st_size)


class FolderSource(Source):
    kind = "folder"

    def __init__(self, folder: str | Path, subfolders: bool = False):
        self.folder, self.subfolders = Path(folder), bool(subfolders)

    def describe(self) -> str:
        return f"Folder: {self.folder.name or self.folder}"

    def list_files(self) -> list[FileRef]:
        if not self.folder.is_dir():
            raise FileNotFoundError(f"Folder not found: {self.folder}")
        it = self.folder.rglob("*") if self.subfolders else self.folder.iterdir()
        files = []
        for p in it:
            try:
                if is_spreadsheet(p):
                    files.append(_ref(p))
            except OSError:  # file vanished or no permission: skip it
                continue
        return sorted(files, key=lambda f: f.name.lower())

    def watch_paths(self) -> list[str]:
        paths = [str(self.folder)]
        if self.subfolders and self.folder.is_dir():
            paths += [str(d) for d in self.folder.rglob("*") if d.is_dir()][:200]
        return paths

    def poll_seconds(self) -> int:
        # network drives and synced cloud folders do not always report changes: re-check every 2 minutes
        return 120

    def to_config(self) -> dict:
        return {"kind": self.kind, "folder": str(self.folder), "subfolders": self.subfolders}

    @classmethod
    def from_dict(cls, d):
        return cls(d["folder"], d.get("subfolders", False))


class FilesSource(Source):
    kind = "files"

    def __init__(self, paths: list[str | Path]):
        self.paths = [Path(p) for p in paths]

    def describe(self) -> str:
        return self.paths[0].name if len(self.paths) == 1 else f"{len(self.paths)} files"

    def list_files(self) -> list[FileRef]:
        return [_ref(p) for p in self.paths if p.exists() and is_spreadsheet(p)]

    def watch_paths(self) -> list[str]:
        return [str(p) for p in self.paths if p.exists()]

    def to_config(self) -> dict:
        return {"kind": self.kind, "paths": [str(p) for p in self.paths]}

    @classmethod
    def from_dict(cls, d):
        return cls(d["paths"])


class SharePointSource(Source):
    """Reads a SharePoint document library folder through Microsoft Graph.  NOT ACTIVE YET.

    To switch it on later:
      1. IT registers an app in Microsoft Entra ID with delegated permission Files.Read.All (or Sites.Read.All)
         and gives you its client id and tenant id.
      2. pip install msal requests
      3. Fill in list_files(): sign in with msal.PublicClientApplication(client_id, authority=f".../{tenant}")
         (acquire_token_interactive the first time, then acquire_token_silent), then
         GET https://graph.microsoft.com/v1.0/sites/{host}:/sites/{site}  -> site id
         GET /sites/{site-id}/drive/root:/{folder}:/children              -> files (name, lastModifiedDateTime, id)
         GET /sites/{site-id}/drive/items/{id}/content                    -> download into CACHE/sharepoint/
         and return FileRefs pointing at the downloaded copies (only re-download when lastModifiedDateTime changes).
    Until then: sync the library to File Explorer and use FolderSource on the synced folder.
    """
    kind = "sharepoint"

    def __init__(self, site_url: str, folder: str = "", client_id: str = "", tenant_id: str = ""):
        self.site_url, self.folder, self.client_id, self.tenant_id = site_url, folder, client_id, tenant_id

    def describe(self) -> str:
        return f"SharePoint: {self.folder or self.site_url}"

    def list_files(self) -> list[FileRef]:
        raise NotImplementedError("SharePoint connection is not set up yet. For now, sync the SharePoint folder to "
                                  "File Explorer and choose it with 'Open folder…'.")

    def poll_seconds(self) -> int:
        return 300

    def to_config(self) -> dict:
        return {"kind": self.kind, "site_url": self.site_url, "folder": self.folder, "client_id": self.client_id, "tenant_id": self.tenant_id}

    @classmethod
    def from_dict(cls, d):
        return cls(d["site_url"], d.get("folder", ""), d.get("client_id", ""), d.get("tenant_id", ""))


class GoogleDriveSource(Source):
    """Reads a Google Drive folder through the Drive API.  NOT ACTIVE YET.

    To switch it on later: create an OAuth client (Desktop app) in Google Cloud, pip install google-api-python-client
    google-auth-oauthlib, then in list_files() list files in the folder (files.list with q="'<folder-id>' in parents"),
    download each changed file (files.get_media, or files.export for Google Sheets as .xlsx) into CACHE/gdrive/
    and return FileRefs for the local copies.
    Until then: install Google Drive for desktop and use FolderSource on the G: drive folder.
    """
    kind = "gdrive"

    def __init__(self, folder_id: str, credentials_file: str = ""):
        self.folder_id, self.credentials_file = folder_id, credentials_file

    def describe(self) -> str:
        return "Google Drive folder"

    def list_files(self) -> list[FileRef]:
        raise NotImplementedError("Google Drive connection is not set up yet. For now, use Google Drive for desktop "
                                  "and choose the synced folder with 'Open folder…'.")

    def poll_seconds(self) -> int:
        return 300

    def to_config(self) -> dict:
        return {"kind": self.kind, "folder_id": self.folder_id, "credentials_file": self.credentials_file}

    @classmethod
    def from_dict(cls, d):
        return cls(d["folder_id"], d.get("credentials_file", ""))


def onedrive_folders() -> list[Path]:
    """Synced OneDrive / SharePoint folders on this PC (to suggest in the folder picker)."""
    found = []
    for var in ("OneDriveCommercial", "OneDrive", "OneDriveConsumer"):
        v = os.environ.get(var)
        if v and Path(v).is_dir() and Path(v) not in found:
            found.append(Path(v))
    return found
