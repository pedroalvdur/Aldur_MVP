import os
import io
from typing import Optional, Tuple, List


# Lazy imports inside functions to avoid hard dependency at import time


def _resolve_credentials_paths():
    base = os.path.dirname(__file__)
    # Prefer MVP/Credentials if exists
    cred_dir = os.path.join(base, "Credentials")
    if not os.path.isdir(cred_dir):
        # Fallback to project-root Credentials
        cred_dir2 = os.path.join(os.path.dirname(base), "Credentials")
        cred_dir = cred_dir2 if os.path.isdir(cred_dir2) else base
    credentials_file = os.path.join(cred_dir, "credentials.json")
    token_file = os.path.join(cred_dir, "token.json")
    return credentials_file, token_file


CREDENTIALS_FILE, TOKEN_FILE = _resolve_credentials_paths()
SCOPES_RW = ["https://www.googleapis.com/auth/drive"]


def ensure_drive_credentials_rw():
    from google.oauth2.credentials import Credentials  # type: ignore
    from google_auth_oauthlib.flow import InstalledAppFlow  # type: ignore
    from google.auth.transport.requests import Request  # type: ignore

    creds = None
    if os.path.exists(TOKEN_FILE):
        try:
            creds = Credentials.from_authorized_user_file(TOKEN_FILE, SCOPES_RW)
        except Exception:
            creds = None
    if creds and creds.expired and creds.refresh_token:
        try:
            creds.refresh(Request())
        except Exception:
            creds = None
    needs_flow = False
    if not creds or not creds.valid:
        needs_flow = True
    else:
        token_scopes = set(creds.scopes or [])
        required = set(SCOPES_RW)
        if not required.issubset(token_scopes):
            needs_flow = True
    if needs_flow:
        if not os.path.exists(CREDENTIALS_FILE):
            raise FileNotFoundError("Missing credentials.json in MVP folder.")
        flow = InstalledAppFlow.from_client_secrets_file(CREDENTIALS_FILE, SCOPES_RW)
        creds = flow.run_local_server(port=0, prompt="consent", access_type="offline")
        with open(TOKEN_FILE, "w", encoding="utf-8") as fp:
            fp.write(creds.to_json())
    return creds


def build_service_rw():
    from googleapiclient.discovery import build  # type: ignore
    creds = ensure_drive_credentials_rw()
    return build("drive", "v3", credentials=creds)


def find_folder_id_by_path(service, path: str) -> Optional[str]:
    parts = [p for p in path.replace("\\", "/").split("/") if p]
    parent_id = "root"
    for name in parts:
        q = (
            f"name = '{name.replace("'", "\\'")}' and "
            f"mimeType = 'application/vnd.google-apps.folder' and "
            f"'{parent_id}' in parents and trashed = false"
        )
        resp = service.files().list(q=q, spaces="drive", fields="files(id, name)", pageSize=10).execute()
        items = resp.get("files", [])
        if not items:
            return None
        parent_id = items[0]["id"]
    return parent_id


def create_subfolder(service, parent_id: str, name: str) -> str:
    meta = {"name": name, "mimeType": "application/vnd.google-apps.folder", "parents": [parent_id]}
    created = service.files().create(body=meta, fields="id").execute()
    return created["id"]


def find_file_in_folder_by_name(service, folder_id: str, filename: str) -> Optional[Tuple[str, str]]:
    q = (
        f"name = '{filename.replace("'", "\\'")}' and "
        f"'{folder_id}' in parents and trashed = false"
    )
    resp = service.files().list(q=q, spaces="drive", fields="files(id, name, modifiedTime)", pageSize=10).execute()
    items = resp.get("files", [])
    if not items:
        return None
    items.sort(key=lambda x: x.get("modifiedTime", ""), reverse=True)
    f = items[0]
    return f["id"], f["name"]


def list_files_in_folder(service, folder_id: str, page_size: int = 100) -> List[dict]:
    resp = service.files().list(q=f"'{folder_id}' in parents and trashed = false", spaces="drive", fields="files(id, name, modifiedTime)", pageSize=page_size).execute()
    return resp.get("files", [])


def download_file(service, file_id: str, local_path: str) -> None:
    from googleapiclient.http import MediaIoBaseDownload  # type: ignore
    request = service.files().get_media(fileId=file_id)
    with io.FileIO(local_path, mode="wb") as fh:
        downloader = MediaIoBaseDownload(fh, request)
        done = False
        while not done:
            status, done = downloader.next_chunk()


def upload_or_update_file(service, folder_id: str, local_path: str, filename: str, overwrite: bool) -> Tuple[str, bool]:
    from googleapiclient.http import MediaFileUpload  # type: ignore
    existing = find_file_in_folder_by_name(service, folder_id, filename)
    media = MediaFileUpload(local_path, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", resumable=True)
    if existing and overwrite:
        file_id, _ = existing
        updated = service.files().update(fileId=file_id, media_body=media).execute()
        return updated["id"], True
    elif existing and not overwrite:
        return existing[0], False
    else:
        meta = {"name": filename, "parents": [folder_id]}
        created = service.files().create(body=meta, media_body=media, fields="id").execute()
        return created["id"], True


