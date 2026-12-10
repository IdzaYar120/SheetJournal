"""
Teacher directory ("ПІБ викладача — Дисципліна — Пошта").

The administration uploads one table per semester; it is persisted next to the
student roster and used to fill in each discipline's teacher email
automatically, so access to the published Google Sheets can be granted to the
right teacher without typing emails by hand.

Accepted formats: .xlsx/.xls/.csv (or a table inside a .docx). Columns are
found by their header (ПІБ / Дисципліна / Пошта, optionally Група); without a
recognisable header the first three columns are taken in that order. A cell may
list several disciplines separated by ";" or line breaks, and an optional
"Група" column ("МН-31, МН-32") limits a row to those groups.
"""

import csv
import datetime
import difflib
import json
import re
from pathlib import Path

EMAIL_RE = re.compile(r"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$")

# Checked in this order, so "Пошта викладача" is the email column, not the name.
_HEADER_KEYWORDS = {
    "email": ("пошт", "email", "e-mail", "mail", "gmail"),
    "group": ("груп",),
    "discipline": ("дисциплін", "предмет", "назва"),
    "name": ("піб", "викладач", "прізвище"),
}

# Words that only describe the form of control, not the subject itself — so
# "Програмування (курсова робота)" matches "Програмування".
_CONTROL_WORDS_RE = re.compile(
    r"\b(курсов\w*|робот\w*|проект\w*|проєкт\w*|екзамен\w*|залік\w*|кр|кп|екз|дз|з|із)\b"
)


# ==========================================================================
# Parsing
# ==========================================================================

def _read_rows(filepath: str) -> list[list[str]]:
    ext = Path(filepath).suffix.lower()
    if ext == ".csv":
        with open(filepath, "r", encoding="utf-8-sig", newline="") as f:
            sample = f.read(4096)
            f.seek(0)
            try:
                dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
            except csv.Error:
                dialect = csv.excel
            return [list(r) for r in csv.reader(f, dialect)]
    if ext == ".docx":
        import docx

        doc = docx.Document(filepath)
        rows = []
        for table in doc.tables:
            for row in table.rows:
                rows.append([cell.text for cell in row.cells])
        return rows

    import pandas as pd

    engine = "openpyxl" if ext == ".xlsx" else None
    df = pd.read_excel(filepath, header=None, dtype=str, engine=engine)
    return df.fillna("").values.tolist()


def _find_columns(rows: list[list[str]]) -> tuple[int, dict]:
    """Return (index of the first data row, {field: column index})."""
    for r_idx, row in enumerate(rows[:15]):
        cols = {}
        for c_idx, cell in enumerate(row):
            text = str(cell).strip().lower()
            if not text:
                continue
            for field, keywords in _HEADER_KEYWORDS.items():
                if field not in cols and any(k in text for k in keywords):
                    cols[field] = c_idx
                    break
        if {"name", "discipline", "email"} <= cols.keys():
            return r_idx + 1, cols
    return 0, {"name": 0, "discipline": 1, "email": 2}


def parse_teachers_file(filepath: str) -> dict:
    """Parse the teacher directory.

    Returns {"teachers": [{name, discipline, email, groups}], "warnings": [...],
    "error": None|str}. One entry per (teacher, discipline).
    """
    try:
        rows = _read_rows(filepath)
    except Exception as exc:
        return {"teachers": [], "warnings": [], "error": f"Не вдалося прочитати файл: {exc}"}

    rows = [[str(c).strip() if c is not None else "" for c in row] for row in rows]
    rows = [r for r in rows if any(r)]
    if not rows:
        return {"teachers": [], "warnings": [], "error": "Файл порожній."}

    start, cols = _find_columns(rows)

    def cell(row, field):
        idx = cols.get(field)
        return row[idx].strip() if idx is not None and idx < len(row) else ""

    teachers: list[dict] = []
    warnings: list[str] = []
    email_by_name: dict[str, str] = {}
    prev_name, prev_email = "", ""
    pending: list[tuple[int, str, str, list[str], str]] = []

    for line_no, row in enumerate(rows[start:], start=start + 1):
        name = re.sub(r"\s+", " ", cell(row, "name"))
        email = cell(row, "email").replace("mailto:", "").strip().lower()
        disciplines_cell = cell(row, "discipline")
        groups = [g.strip().upper() for g in re.split(r"[,;\n]", cell(row, "group")) if g.strip()]

        if not disciplines_cell:
            continue
        # Merged cells in Excel leave name/email blank on continuation rows.
        if not name and not email:
            name, email = prev_name, prev_email
        if name and email:
            email_by_name.setdefault(name.lower(), email)
        prev_name, prev_email = name, email

        for disc in re.split(r"[;\n]", disciplines_cell):
            disc = re.sub(r"\s+", " ", disc).strip(" .")
            if disc:
                pending.append((line_no, name, email, groups, disc))

    for line_no, name, email, groups, disc in pending:
        if not email:
            email = email_by_name.get(name.lower(), "")
        if not EMAIL_RE.match(email):
            who = name or "без ПІБ"
            warnings.append(
                f"Рядок {line_no}: {who} — «{disc}»: "
                + (f"некоректна пошта «{email}»" if email else "не вказано пошту")
            )
            continue
        teachers.append({"name": name, "discipline": disc, "email": email, "groups": groups})

    if not teachers:
        return {
            "teachers": [],
            "warnings": warnings,
            "error": "У файлі не знайдено жодного рядка «ПІБ — Дисципліна — Пошта» з коректною поштою.",
        }
    return {"teachers": teachers, "warnings": warnings, "error": None}


# ==========================================================================
# Persistence
# ==========================================================================

def load_teachers(path: Path) -> list[dict]:
    if not path.exists():
        return []
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f).get("teachers", [])
    except Exception:
        return []


def save_teachers(path: Path, teachers: list[dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(
            {"updated_at": datetime.datetime.now().isoformat(), "teachers": teachers},
            f, ensure_ascii=False, indent=2,
        )


# ==========================================================================
# Matching a journal discipline to a teacher
# ==========================================================================

def normalize_discipline(name: str) -> str:
    text = name.lower().replace("’", "'").replace("ʼ", "'").replace("`", "'")
    text = re.sub(r"[^\w']+", " ", text)
    text = _CONTROL_WORDS_RE.sub(" ", text)
    return re.sub(r"\s+", " ", text).strip()


def find_teacher(teachers: list[dict], discipline: str, group: str | None = None) -> dict | None:
    """Find the teacher of `discipline` for `group`.

    Returns {"name", "email", "exact"} or None. Rows restricted to specific
    groups win over rows without a group; an exact (normalized) name match wins
    over a fuzzy one, and a fuzzy match is only used when it is unambiguous.
    """
    target = normalize_discipline(discipline)
    if not target:
        return None
    group = (group or "").upper()

    candidates = [t for t in teachers if not t.get("groups") or group in t["groups"]]
    candidates.sort(key=lambda t: 0 if t.get("groups") else 1)

    for t in candidates:
        if normalize_discipline(t["discipline"]) == target:
            return {"name": t["name"], "email": t["email"], "exact": True}

    scored = []
    for t in candidates:
        other = normalize_discipline(t["discipline"])
        ratio = difflib.SequenceMatcher(None, target, other).ratio()
        if ratio >= 0.85:
            scored.append((ratio, t))
    if not scored:
        return None
    scored.sort(key=lambda x: -x[0])
    best_ratio, best = scored[0]
    rivals = {t["email"] for r, t in scored if best_ratio - r < 0.03}
    if len(rivals) > 1:
        return None
    return {"name": best["name"], "email": best["email"], "exact": False}


def fill_teacher_emails(teachers: list[dict], disciplines: list[dict], group: str | None) -> None:
    """Set teacher_email / teacher_name / teacher_exact on each discipline dict
    from the directory (leaves disciplines with no match untouched)."""
    for d in disciplines:
        match = find_teacher(teachers, d["name"], group)
        if match:
            d["teacher_email"] = match["email"]
            d["teacher_name"] = match["name"]
            d["teacher_exact"] = match["exact"]
