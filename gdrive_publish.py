"""
Publish generated journals to Google Drive and hand out per-discipline access.

For every journal:
  1. upload the .xlsx into a new Drive folder, converting it to a Google Sheet;
  2. share it (as editor) with each teacher who has a discipline in it — Google
     emails them the link;
  3. protect every cell: each teacher may edit only their own discipline's
     cells (see google_sheets.build_access_plan), everything else only the
     owner (the administration account that signed in).

Authentication is the administration's own Google account via the standard
"Sign in with Google" browser flow (OAuth "Desktop app" client). The only scope
requested is drive.file — access to files this program itself created, nothing
else in the user's Drive. The OAuth client config (the JSON key from Google
Cloud Console) is uploaded once from the program's main page and kept in the
data folder; it can alternatively be bundled into the .exe at build time. See
INSTRUCTION.md for creating it.
"""

import json
import logging
import os
import sys
import time
import uuid
from pathlib import Path

logger = logging.getLogger(__name__)

SCOPES = ["https://www.googleapis.com/auth/drive.file"]
CLIENT_FILENAME = "google_client.json"

DRIVE = "https://www.googleapis.com/drive/v3"
DRIVE_UPLOAD = "https://www.googleapis.com/upload/drive/v3"
SHEETS = "https://sheets.googleapis.com/v4/spreadsheets"

_RETRY_STATUSES = {429, 500, 502, 503, 504}
_RETRY_REASONS = {"rateLimitExceeded", "userRateLimitExceeded", "sharingRateLimitExceeded", "backendError"}


class PublishError(Exception):
    pass


# ==========================================================================
# Sign-in
# ==========================================================================

def _client_config_paths(data_dir: Path) -> list[Path]:
    paths = [data_dir / CLIENT_FILENAME]
    if getattr(sys, "frozen", False):
        paths.append(Path(sys.executable).parent / CLIENT_FILENAME)
    bundle_dir = getattr(sys, "_MEIPASS", None)
    if bundle_dir:
        paths.append(Path(bundle_dir) / CLIENT_FILENAME)
    paths.append(Path(__file__).parent / CLIENT_FILENAME)
    return paths


def load_client_config(data_dir: Path) -> dict | None:
    """The OAuth client config ({"installed": {...}}), or None if not set up."""
    env = os.environ.get("SHEETJOURNAL_GOOGLE_CLIENT")
    if env:
        try:
            return json.loads(env)
        except ValueError:
            logger.warning("SHEETJOURNAL_GOOGLE_CLIENT is not valid JSON")
    for path in _client_config_paths(data_dir):
        if path.exists():
            try:
                with open(path, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if "installed" in data:
                    return data
            except Exception:
                logger.warning("Could not read %s", path)
    return None


def parse_client_config(raw: bytes) -> dict:
    """Validate an OAuth client JSON downloaded from Google Cloud Console.
    Raises PublishError with a user-facing explanation if it is not usable."""
    try:
        data = json.loads(raw.decode("utf-8-sig"))
    except (UnicodeDecodeError, ValueError):
        raise PublishError("Це не JSON-файл. Завантажте файл, отриманий у Google Cloud (Clients → Download JSON).")
    if not isinstance(data, dict):
        raise PublishError("Файл не схожий на ключ OAuth-клієнта Google.")
    if "web" in data:
        raise PublishError(
            "Це ключ типу «Web application». Створіть у Google Cloud клієнт типу «Desktop app» і завантажте його JSON."
        )
    if data.get("type") == "service_account":
        raise PublishError(
            "Це ключ сервісного акаунту, а потрібен OAuth-клієнт типу «Desktop app» (Clients → Create client)."
        )
    installed = data.get("installed")
    if not isinstance(installed, dict) or not installed.get("client_id") or not installed.get("client_secret"):
        raise PublishError("Файл не схожий на ключ OAuth-клієнта Google типу «Desktop app».")
    return data


class GoogleAccount:
    """The administration's signed-in Google account (token kept in data_dir)."""

    def __init__(self, data_dir: Path):
        self.data_dir = Path(data_dir)
        self.token_path = self.data_dir / "google_token.json"
        self.account_path = self.data_dir / "google_account.json"

    @property
    def configured(self) -> bool:
        return load_client_config(self.data_dir) is not None

    @property
    def client_path(self) -> Path:
        return self.data_dir / CLIENT_FILENAME

    @property
    def client_uploaded(self) -> bool:
        """Whether the key was added from the program (rather than bundled into the .exe)."""
        return self.client_path.exists()

    def set_client(self, raw: bytes) -> None:
        """Save an OAuth client JSON uploaded from the user's computer.
        A sign-in made with a previous key is dropped, since it belongs to that key."""
        data = parse_client_config(raw)
        self.data_dir.mkdir(parents=True, exist_ok=True)
        with open(self.client_path, "w", encoding="utf-8") as f:
            json.dump(data, f)
        self.logout()

    def remove_client(self) -> None:
        try:
            self.client_path.unlink(missing_ok=True)
        except OSError:
            pass
        self.logout()

    @property
    def email(self) -> str | None:
        if not self.token_path.exists() or not self.account_path.exists():
            return None
        try:
            with open(self.account_path, "r", encoding="utf-8") as f:
                return json.load(f).get("email")
        except Exception:
            return None

    def login(self, timeout_seconds: int = 300) -> str:
        """Open the browser for "Sign in with Google" and wait for the user.
        Returns the signed-in account's email."""
        from google_auth_oauthlib.flow import InstalledAppFlow

        config = load_client_config(self.data_dir)
        if config is None:
            raise PublishError("Вхід через Google не налаштовано: спершу завантажте файл ключа Google (.json).")
        flow = InstalledAppFlow.from_client_config(config, SCOPES)
        try:
            creds = flow.run_local_server(
                host="localhost",
                port=0,
                open_browser=True,
                timeout_seconds=timeout_seconds,
                authorization_prompt_message="",
                success_message="Вхід виконано. Закрийте цю вкладку й поверніться до програми «Генератор журналів».",
            )
        except Exception as exc:
            raise PublishError(f"Вхід через Google не завершено: {exc}") from exc
        if creds is None or not creds.valid:
            raise PublishError("Вхід через Google не завершено (час очікування вичерпано).")

        self.data_dir.mkdir(parents=True, exist_ok=True)
        self.token_path.write_text(creds.to_json(), encoding="utf-8")
        email = self._fetch_email(creds)
        with open(self.account_path, "w", encoding="utf-8") as f:
            json.dump({"email": email}, f, ensure_ascii=False)
        return email

    def logout(self) -> None:
        for path in (self.token_path, self.account_path):
            try:
                path.unlink(missing_ok=True)
            except OSError:
                pass

    def credentials(self):
        """Valid credentials, refreshed if needed; raises PublishError if the
        user must sign in (again)."""
        from google.auth.exceptions import RefreshError
        from google.auth.transport.requests import Request
        from google.oauth2.credentials import Credentials

        if not self.token_path.exists():
            raise PublishError("Спершу увійдіть через Google.")
        try:
            creds = Credentials.from_authorized_user_file(str(self.token_path), SCOPES)
        except ValueError as exc:
            self.logout()
            raise PublishError("Збережений вхід у Google пошкоджено — увійдіть ще раз.") from exc
        if not creds.valid:
            try:
                creds.refresh(Request())
            except RefreshError as exc:
                self.logout()
                raise PublishError("Сеанс Google завершився — увійдіть ще раз.") from exc
            self.token_path.write_text(creds.to_json(), encoding="utf-8")
        return creds

    def session(self) -> "DriveClient":
        from google.auth.transport.requests import AuthorizedSession

        return DriveClient(AuthorizedSession(self.credentials()))

    @staticmethod
    def _fetch_email(creds) -> str | None:
        from google.auth.transport.requests import AuthorizedSession

        try:
            resp = AuthorizedSession(creds).get(f"{DRIVE}/about", params={"fields": "user(emailAddress)"})
            resp.raise_for_status()
            return resp.json()["user"]["emailAddress"]
        except Exception:
            logger.exception("Could not read the signed-in account's email")
            return None


# ==========================================================================
# Drive / Sheets REST calls
# ==========================================================================

def _error_reason(resp) -> tuple[str, str]:
    try:
        err = resp.json().get("error", {})
        reasons = [e.get("reason", "") for e in err.get("errors", [])]
        return (reasons[0] if reasons else err.get("status", "")), err.get("message", resp.text)
    except ValueError:
        return "", resp.text


class DriveClient:
    def __init__(self, http, sleep=time.sleep):
        self.http = http
        self.sleep = sleep

    def _call(self, method: str, url: str, **kwargs) -> dict:
        delay = 1.0
        for attempt in range(6):
            resp = self.http.request(method, url, **kwargs)
            if resp.status_code < 400:
                return resp.json() if resp.content else {}
            reason, message = _error_reason(resp)
            retryable = resp.status_code in _RETRY_STATUSES or (resp.status_code == 403 and reason in _RETRY_REASONS)
            if not retryable or attempt == 5:
                raise PublishError(f"Google API ({resp.status_code} {reason}): {message}")
            self.sleep(delay)
            delay *= 2
        raise AssertionError("unreachable")

    def create_folder(self, name: str) -> dict:
        return self._call(
            "POST", f"{DRIVE}/files",
            params={"fields": "id,webViewLink"},
            json={"name": name, "mimeType": "application/vnd.google-apps.folder"},
        )

    def upload_as_sheet(self, xlsx_path: str, name: str, folder_id: str | None) -> dict:
        metadata = {"name": name, "mimeType": "application/vnd.google-apps.spreadsheet"}
        if folder_id:
            metadata["parents"] = [folder_id]
        boundary = f"sheetjournal-{uuid.uuid4().hex}"
        with open(xlsx_path, "rb") as f:
            media = f.read()
        body = (
            f"--{boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n".encode()
            + json.dumps(metadata).encode("utf-8")
            + f"\r\n--{boundary}\r\nContent-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n".encode()
            + media
            + f"\r\n--{boundary}--".encode()
        )
        return self._call(
            "POST", f"{DRIVE_UPLOAD}/files",
            params={"uploadType": "multipart", "fields": "id,webViewLink"},
            data=body,
            headers={"Content-Type": f"multipart/related; boundary={boundary}"},
        )

    def restrict_resharing(self, file_id: str) -> None:
        self._call("PATCH", f"{DRIVE}/files/{file_id}", params={"fields": "id"}, json={"writersCanShare": False})

    def share_as_editor(self, file_id: str, email: str, message: str) -> None:
        self._call(
            "POST", f"{DRIVE}/files/{file_id}/permissions",
            params={"sendNotificationEmail": "true", "emailMessage": message, "fields": "id"},
            json={"type": "user", "role": "writer", "emailAddress": email},
        )

    def sheet_ids(self, spreadsheet_id: str) -> dict[str, int]:
        data = self._call("GET", f"{SHEETS}/{spreadsheet_id}", params={"fields": "sheets.properties(sheetId,title)"})
        return {s["properties"]["title"]: s["properties"]["sheetId"] for s in data.get("sheets", [])}

    def batch_update(self, spreadsheet_id: str, requests: list[dict]) -> None:
        if requests:
            self._call("POST", f"{SHEETS}/{spreadsheet_id}:batchUpdate", json={"requests": requests})


# ==========================================================================
# Publishing
# ==========================================================================

def protection_requests(
    access_plan: list[dict],
    sheet_ids: dict[str, int],
    teacher_emails: dict[str, str],
    owner_email: str | None,
) -> list[dict]:
    """Turn an access plan into Sheets addProtectedRange requests."""
    owner = [owner_email] if owner_email else []
    requests = []
    for entry in access_plan:
        sheet_id = sheet_ids.get(entry["sheet"])
        if sheet_id is None:
            continue
        r0, r1, c0, c1 = entry["range"]
        grid = {"sheetId": sheet_id}
        for key, value in (("startRowIndex", r0), ("endRowIndex", r1),
                           ("startColumnIndex", c0), ("endColumnIndex", c1)):
            if value is not None:
                grid[key] = value
        discipline = entry["discipline"]
        teacher = teacher_emails.get(discipline) if discipline else None
        editors = owner + ([teacher] if teacher and teacher != owner_email else [])
        description = f"{discipline} — {teacher}" if teacher else (
            f"{discipline} — викладача не вказано" if discipline else "Лише адміністрація"
        )
        requests.append({"addProtectedRange": {"protectedRange": {
            "range": grid,
            "description": description,
            "warningOnly": False,
            "editors": {"users": editors},
        }}})
    return requests


def publish_journals(client: DriveClient, journals: list[dict], folder_name: str, owner_email: str | None) -> dict:
    """Publish several journals into one new Drive folder.

    Each journal: {"group", "title", "file_path", "access_plan",
    "disciplines": [{"name", "teacher_email"}]}.
    Returns {"folder_url", "journals": [{group, url, shared, missing, errors}]}.
    """
    folder = client.create_folder(folder_name)
    results = []
    for j in journals:
        res = {"group": j["group"], "url": None, "shared": [], "missing": [], "errors": []}
        results.append(res)
        try:
            teacher_emails: dict[str, str] = {}
            by_teacher: dict[str, list[str]] = {}
            for d in j["disciplines"]:
                email = (d.get("teacher_email") or "").strip().lower()
                if email:
                    teacher_emails[d["name"]] = email
                    by_teacher.setdefault(email, [])
                    if d["name"] not in by_teacher[email]:
                        by_teacher[email].append(d["name"])
                elif d["name"] not in res["missing"]:
                    res["missing"].append(d["name"])

            sheet = client.upload_as_sheet(j["file_path"], j["title"], folder["id"])
            res["url"] = sheet.get("webViewLink")
            client.restrict_resharing(sheet["id"])

            for email, names in by_teacher.items():
                if email == owner_email:
                    continue
                message = (
                    f"Вам надано доступ до журналу групи {j['group']}. "
                    f"Ви можете вносити оцінки з дисциплін: {', '.join(names)}."
                )
                try:
                    client.share_as_editor(sheet["id"], email, message)
                    res["shared"].append({"email": email, "disciplines": names})
                except PublishError as exc:
                    res["errors"].append(f"Не вдалося надати доступ {email}: {exc}")
                    for name in names:
                        teacher_emails.pop(name, None)

            ids = client.sheet_ids(sheet["id"])
            client.batch_update(sheet["id"], protection_requests(j["access_plan"], ids, teacher_emails, owner_email))
        except PublishError as exc:
            res["errors"].append(str(exc))
        except Exception as exc:
            logger.exception("Publishing %s failed", j["group"])
            res["errors"].append(f"Непередбачена помилка: {exc}")
    return {"folder_url": folder.get("webViewLink"), "journals": results}
