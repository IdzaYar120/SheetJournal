"""End-to-end smoke test: upload sample_data.csv, generate a journal and
download the resulting .xlsx through the Flask routes; then check the teacher
directory, the per-discipline access plan and Google Drive publishing (against
a fake Google API). Used by CI before building the desktop .exe.
Run: python smoke_test.py"""

import io
import json
import os
import re
import tempfile

os.environ.setdefault("SHEETJOURNAL_DATA_DIR", tempfile.mkdtemp())

from openpyxl import Workbook, load_workbook

from app import app
from gdrive_publish import DriveClient, publish_journals
from teachers import find_teacher

TEACHERS = [
    ("ПІБ викладача", "Дисципліна", "Пошта"),
    ("Коваленко Анна Петрівна", "Математика", "anna.kovalenko@gmail.com"),
    ("Шевчук Олег Іванович", "Фізика", "oleg.shevchuk@gmail.com"),
    ("Бондар Ірина Сергіївна", "Програмування", "iryna.bondar@gmail.com"),
]


def upload_teachers(client) -> None:
    wb = Workbook()
    for row in TEACHERS:
        wb.active.append(row)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    resp = client.post("/upload-teachers", data={"teachers_file": (buf, "teachers.xlsx")},
                       content_type="multipart/form-data", follow_redirects=True)
    assert resp.status_code == 200, resp.status_code
    assert "3 викладачів" in resp.get_data(as_text=True), "teacher directory was not saved"


def check_google_key_upload(client) -> None:
    """The OAuth client JSON can be added from the program and is validated."""
    from app import google_account

    def upload(payload: bytes):
        return client.post("/google/client", data={"client_file": (io.BytesIO(payload), "client.json")},
                           content_type="multipart/form-data", follow_redirects=True).get_data(as_text=True)

    assert "Це не JSON-файл" in upload(b"not json")
    assert "Web application" in upload(json.dumps({"web": {"client_id": "x"}}).encode())
    assert "сервісного акаунту" in upload(json.dumps({"type": "service_account"}).encode())
    assert not google_account.client_uploaded

    key = {"installed": {"client_id": "123.apps.googleusercontent.com", "client_secret": "s",
                         "auth_uri": "https://accounts.google.com/o/oauth2/auth",
                         "token_uri": "https://oauth2.googleapis.com/token"}}
    page = upload(json.dumps(key).encode())
    assert "Ключ Google збережено" in page and "Увійти через Google" in page, "key was not accepted"
    assert google_account.client_uploaded and google_account.configured

    page = client.post("/google/client/remove", follow_redirects=True).get_data(as_text=True)
    assert "Ключ Google видалено" in page and not google_account.client_uploaded


def check_matching() -> None:
    directory = [{"name": n, "discipline": d, "email": e, "groups": []} for n, d, e in TEACHERS[1:]]
    for discipline, email in (
        ("Програмування (екзамен)", "iryna.bondar@gmail.com"),
        ("Курсовий проект з програмування", "iryna.bondar@gmail.com"),
        ("Матиматика", "anna.kovalenko@gmail.com"),  # typo → fuzzy match
    ):
        match = find_teacher(directory, discipline)
        assert match and match["email"] == email, (discipline, match)
    assert find_teacher(directory, "Хімія") is None
    grouped = directory + [{"name": "Інша", "discipline": "Фізика", "email": "other@gmail.com", "groups": ["КН-21"]}]
    assert find_teacher(grouped, "Фізика", "КН-21")["email"] == "other@gmail.com"
    assert find_teacher(grouped, "Фізика", "КН-22")["email"] == "oleg.shevchuk@gmail.com"


def check_access_plan(wb, plan: list[dict], disciplines: list[dict]) -> None:
    """Every cell of every sheet is covered by exactly one protected range, and
    teachers only own cells that hold input (no formulas)."""
    assert {e["sheet"] for e in plan} == set(wb.sheetnames), "plan and workbook sheets differ"
    for ws in wb.worksheets:
        entries = [e for e in plan if e["sheet"] == ws.title]
        for row in range(1, ws.max_row + 3):
            for col in range(1, ws.max_column + 3):
                owners = [
                    e for e in entries
                    if (e["range"][0] or 0) < row <= (e["range"][1] if e["range"][1] is not None else 10**9)
                    and (e["range"][2] or 0) < col <= (e["range"][3] if e["range"][3] is not None else 10**9)
                ]
                assert len(owners) == 1, (ws.title, row, col, owners)
                value = ws.cell(row, col).value
                if owners[0]["discipline"] and ws.title.startswith(("ДОД_", "ІНДЗ")):
                    assert not (isinstance(value, str) and value.startswith("=")), (ws.title, row, col, value)
    names = {d["name"] for d in disciplines}
    assert {e["discipline"] for e in plan if e["discipline"]} == names


class FakeResponse:
    def __init__(self, payload, status=200):
        self.status_code = status
        self._payload = payload
        self.content = json.dumps(payload).encode()
        self.text = self.content.decode()

    def json(self):
        return self._payload


class FakeGoogle:
    """Records calls and answers like Drive/Sheets would."""

    def __init__(self, sheet_titles):
        self.calls = []
        self.sheet_titles = sheet_titles
        self.fail_once = True

    def request(self, method, url, **kwargs):
        self.calls.append((method, url, kwargs))
        if url.endswith("/permissions") and self.fail_once:
            self.fail_once = False  # exercise the retry path
            return FakeResponse({"error": {"errors": [{"reason": "rateLimitExceeded"}], "message": "slow down"}}, 403)
        if "/upload/" in url:
            return FakeResponse({"id": "sheet1", "webViewLink": "https://docs.google.com/spreadsheets/d/sheet1"})
        if url.endswith("/files") and method == "POST":
            return FakeResponse({"id": "folder1", "webViewLink": "https://drive.google.com/drive/folders/folder1"})
        if "sheets.googleapis.com" in url and method == "GET":
            return FakeResponse({"sheets": [{"properties": {"sheetId": i, "title": t}}
                                            for i, t in enumerate(self.sheet_titles)]})
        return FakeResponse({})


def check_publish(job: dict, sheet_titles: list[str]) -> None:
    fake = FakeGoogle(sheet_titles)
    result = publish_journals(DriveClient(fake, sleep=lambda s: None), job["journals"], job["folder_name"],
                              "admin@gmail.com")
    j = result["journals"][0]
    assert not j["errors"], j["errors"]
    assert {s["email"] for s in j["shared"]} == {e for _, _, e in TEACHERS[1:]}, j["shared"]

    upload = next(c for c in fake.calls if "/upload/" in c[1])
    assert b"application/vnd.google-apps.spreadsheet" in upload[2]["data"]
    assert any(c[0] == "PATCH" and c[2]["json"] == {"writersCanShare": False} for c in fake.calls)

    batch = next(c for c in fake.calls if c[1].endswith(":batchUpdate"))
    requests = [r["addProtectedRange"]["protectedRange"] for r in batch[2]["json"]["requests"]]
    assert len(requests) == len(job["journals"][0]["access_plan"])
    by_sheet = {}
    for r in requests:
        by_sheet.setdefault(sheet_titles[r["range"]["sheetId"]], []).append(r)
    pc_math = next(t for t in sheet_titles if t.startswith("ПК_Мат"))
    assert by_sheet[pc_math][0]["editors"]["users"] == ["admin@gmail.com", "anna.kovalenko@gmail.com"]
    assert by_sheet["СК"][0]["editors"]["users"] == ["admin@gmail.com"]
    assert all(not r["warningOnly"] for r in requests)


def main() -> None:
    check_matching()
    client = app.test_client()
    check_google_key_upload(client)
    print("OK: Google key upload validates and stores the JSON")
    upload_teachers(client)

    with open("sample_data.csv", "rb") as f:
        resp = client.post("/upload", data={"file": (f, "sample_data.csv")},
                           content_type="multipart/form-data")
    assert resp.status_code == 200, resp.status_code
    page = resp.get_data(as_text=True)
    assert 'value="anna.kovalenko@gmail.com"' in page, "teacher email was not prefilled"

    resp = client.post("/create-journal", data={
        "teacher_email_0": "anna.kovalenko@gmail.com",
        "teacher_email_1": "oleg.shevchuk@gmail.com",
        "teacher_email_2": "iryna.bondar@gmail.com",
        "teacher_email_3": "iryna.bondar@gmail.com",
    })
    assert resp.status_code == 200, resp.status_code
    page = resp.get_data(as_text=True)
    match = re.search(r'/download/[0-9a-f]+', page)
    assert match, "no download link on the success page"
    publish_url = re.search(r'/publish/[0-9a-f]+', page)
    assert publish_url, "no publish link on the success page"

    resp = client.get(match.group(0))
    assert resp.status_code == 200, resp.status_code
    wb = load_workbook(io.BytesIO(resp.data))
    print("OK:", len(wb.sheetnames), "sheets:", ", ".join(wb.sheetnames))

    resp = client.get(publish_url.group(0))
    assert resp.status_code == 200 and "Хто отримає доступ" in resp.get_data(as_text=True)

    from app import _load_publish_job
    _, job = _load_publish_job(publish_url.group(0).rsplit("/", 1)[1])
    journal = job["journals"][0]
    check_access_plan(wb, journal["access_plan"], journal["disciplines"])
    print("OK: access plan covers every cell;", len(journal["access_plan"]), "protected ranges")
    check_publish(job, wb.sheetnames)
    print("OK: publishing shares with", len(TEACHERS) - 1, "teachers and protects every range")


if __name__ == "__main__":
    main()
