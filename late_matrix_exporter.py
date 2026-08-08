"""
ramzy_script.py

Pick a Google Classroom course, export every assignment/coursework item for all
students to an Excel matrix:

  - Done   — turned in on or before the Classroom due date/time
  - Missing — not turned in (or no turn-in timestamp)
  - Late by N days, M hours, K minutes — turned in after the Classroom due

  Red cell — turned in (Done or Late) but no file attached (empty hand-in).

Late duration is computed from the Classroom due datetime to the student's
turn-in time (same timezone-aware comparison as the API; due is stored in UTC).

Output: <course_name>_ramzy.xlsx  (Matrix + AssignmentMeta sheets)

Requires credentials.json and token.json.
"""

from __future__ import annotations

import json
import os
import re
import sys
import time
from datetime import datetime, timedelta, timezone

import pandas as pd
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

os.environ.setdefault("OAUTHLIB_RELAX_TOKEN_SCOPE", "1")

SCOPES = [
    "https://www.googleapis.com/auth/classroom.courses.readonly",
    "https://www.googleapis.com/auth/classroom.rosters.readonly",
    "https://www.googleapis.com/auth/classroom.coursework.students.readonly",
]

TOKEN_PATH = "token.json"
CREDENTIALS_PATH = "credentials.json"

MATRIX_SHEET = "Matrix"
META_SHEET = "AssignmentMeta"

_INVALID_FS_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')

# Transient Google API errors (503 "service unavailable", rate limits, etc.)
_RETRYABLE_HTTP = frozenset({429, 500, 502, 503, 504})
_MAX_RETRIES = 8
_INITIAL_BACKOFF_SEC = 2.0
_MAX_BACKOFF_SEC = 60.0
_PAUSE_BETWEEN_ASSIGNMENTS_SEC = 0.75


def execute_with_retry(request, *, label: str = "Classroom API"):
    """Run a googleapiclient request with exponential backoff on transient errors."""
    backoff = _INITIAL_BACKOFF_SEC
    last_error: HttpError | None = None
    for attempt in range(1, _MAX_RETRIES + 1):
        try:
            return request.execute()
        except HttpError as e:
            last_error = e
            status = getattr(e.resp, "status", None)
            if status not in _RETRYABLE_HTTP or attempt >= _MAX_RETRIES:
                raise
            print(
                f"  ! {label}: HTTP {status} (attempt {attempt}/{_MAX_RETRIES}) "
                f"— waiting {backoff:.0f}s…",
                file=sys.stderr,
            )
            time.sleep(backoff)
            backoff = min(backoff * 2, _MAX_BACKOFF_SEC)
    if last_error is not None:
        raise last_error
    raise RuntimeError("execute_with_retry failed without HttpError")


def _token_file_granted_scopes(path: str) -> set[str]:
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, json.JSONDecodeError):
        return set()
    raw = data.get("scopes")
    if raw is None:
        return set()
    if isinstance(raw, str):
        return {s for s in raw.split() if s}
    if isinstance(raw, list):
        return {str(s) for s in raw if s}
    return set()


def get_service():
    required = set(SCOPES)
    creds = None
    if os.path.exists(TOKEN_PATH):
        granted = _token_file_granted_scopes(TOKEN_PATH)
        if granted and required.issubset(granted):
            creds = Credentials.from_authorized_user_file(TOKEN_PATH, SCOPES)
        else:
            print(
                "Saved login is missing permissions. Re-authorizing…",
                file=sys.stderr,
            )

    if not creds or not creds.valid:
        if not os.path.exists(CREDENTIALS_PATH):
            print(f"Missing {CREDENTIALS_PATH}.", file=sys.stderr)
            sys.exit(1)
        flow = InstalledAppFlow.from_client_secrets_file(CREDENTIALS_PATH, SCOPES)
        creds = flow.run_local_server(port=0)
        with open(TOKEN_PATH, "w", encoding="utf-8") as token:
            token.write(creds.to_json())
    return build("classroom", "v1", credentials=creds)


def parse_rfc3339(s: str) -> datetime:
    return datetime.fromisoformat(s.replace("Z", "+00:00"))


def list_all_courses(service) -> list[dict]:
    out, page_token = [], None
    while True:
        kwargs = {}
        if page_token:
            kwargs["pageToken"] = page_token
        res = execute_with_retry(
            service.courses().list(**kwargs), label="List courses"
        )
        out.extend(res.get("courses", []))
        page_token = res.get("nextPageToken")
        if not page_token:
            break
    return out


def choose_course(courses: list[dict]) -> dict:
    if not courses:
        print("No courses found.", file=sys.stderr)
        sys.exit(1)
    print("Available classrooms:")
    for i, c in enumerate(courses):
        name = c.get("name") or "?"
        section = c.get("section") or ""
        suffix = f" — {section}" if section else ""
        print(f"  {i} — {name}{suffix}  |  ID: {c['id']}")
    raw = input("Enter classroom number: ").strip()
    try:
        idx = int(raw)
    except ValueError:
        print("Invalid number.", file=sys.stderr)
        sys.exit(1)
    if idx < 0 or idx >= len(courses):
        print("Out of range.", file=sys.stderr)
        sys.exit(1)
    return courses[idx]


def list_all_students(service, course_id: str) -> list[dict]:
    out, page_token = [], None
    while True:
        kwargs = {"courseId": course_id, "pageSize": 100}
        if page_token:
            kwargs["pageToken"] = page_token
        res = execute_with_retry(
            service.courses().students().list(**kwargs), label="List students"
        )
        out.extend(res.get("students", []))
        page_token = res.get("nextPageToken")
        if not page_token:
            break
    return out


def list_all_coursework(service, course_id: str) -> list[dict]:
    out, page_token = [], None
    while True:
        kwargs = {"courseId": course_id, "pageSize": 100}
        if page_token:
            kwargs["pageToken"] = page_token
        res = execute_with_retry(
            service.courses().courseWork().list(**kwargs), label="List coursework"
        )
        out.extend(res.get("courseWork", []))
        page_token = res.get("nextPageToken")
        if not page_token:
            break
    return out


def list_all_submissions(service, course_id: str, coursework_id: str) -> list[dict]:
    out, page_token = [], None
    while True:
        kwargs = {
            "courseId": course_id,
            "courseWorkId": coursework_id,
            "pageSize": 100,
        }
        if page_token:
            kwargs["pageToken"] = page_token
        res = execute_with_retry(
            service.courses()
            .courseWork()
            .studentSubmissions()
            .list(**kwargs),
            label=f"List submissions ({coursework_id})",
        )
        out.extend(res.get("studentSubmissions", []))
        page_token = res.get("nextPageToken")
        if not page_token:
            break
    return out


def coursework_due_datetime(work: dict) -> datetime | None:
    """Classroom due date + due time (API stores as UTC)."""
    due = work.get("dueDate")
    if not due:
        return None
    due_time = work.get("dueTime") or {"hours": 0, "minutes": 0}
    seconds = due_time.get("seconds", 0) or 0
    return datetime(
        due["year"],
        due["month"],
        due["day"],
        due_time.get("hours", 0),
        due_time.get("minutes", 0),
        seconds,
        tzinfo=timezone.utc,
    )


def turn_in_datetime(sub: dict) -> datetime | None:
    """Latest TURNED_IN time (when the student handed in for grading)."""
    last_turn_in = None
    history = sub.get("submissionHistory") or []
    if isinstance(history, dict):
        history = [history]
    if not isinstance(history, list):
        history = []

    for hist in history:
        if not isinstance(hist, dict):
            continue
        state_items = hist.get("stateHistory") or []
        if isinstance(state_items, dict):
            state_items = [state_items]
        if not isinstance(state_items, list):
            continue
        for sh in state_items:
            if not isinstance(sh, dict):
                continue
            if sh.get("state") != "TURNED_IN":
                continue
            ts = sh.get("stateTimestamp")
            if not ts:
                continue
            try:
                dt = parse_rfc3339(ts)
            except ValueError:
                continue
            if last_turn_in is None or dt > last_turn_in:
                last_turn_in = dt

    if last_turn_in is not None:
        return last_turn_in

    if (sub.get("state") or "") in ("TURNED_IN", "RETURNED"):
        ut = sub.get("updateTime")
        if ut:
            try:
                return parse_rfc3339(ut)
            except ValueError:
                return None
    return None


def is_submission_late(sub: dict, turn_in: datetime, due_dt: datetime | None) -> bool:
    explicit = sub.get("late")
    if explicit is not None:
        return bool(explicit)
    if due_dt is None:
        return False
    if turn_in.tzinfo is None:
        turn_in = turn_in.replace(tzinfo=timezone.utc)
    return turn_in.astimezone(timezone.utc) > due_dt.astimezone(timezone.utc)


def format_late_duration(turn_in: datetime, due_dt: datetime) -> str:
    """Late by whole days, hours, and minutes after Classroom due."""
    if turn_in.tzinfo is None:
        turn_in = turn_in.replace(tzinfo=timezone.utc)
    if due_dt.tzinfo is None:
        due_dt = due_dt.replace(tzinfo=timezone.utc)
    delta = turn_in.astimezone(timezone.utc) - due_dt.astimezone(timezone.utc)
    if delta <= timedelta(0):
        return "Done"

    total_minutes = int(delta.total_seconds()) // 60
    days = total_minutes // (24 * 60)
    rem = total_minutes % (24 * 60)
    hours = rem // 60
    minutes = rem % 60

    parts: list[str] = []
    if days:
        parts.append(f"{days} day{'s' if days != 1 else ''}")
    if hours:
        parts.append(f"{hours} hour{'s' if hours != 1 else ''}")
    if minutes or not parts:
        parts.append(f"{minutes} minute{'s' if minutes != 1 else ''}")
    return "Late by " + ", ".join(parts)


def submission_has_attachments(sub: dict | None) -> bool:
    """True if the student attached at least one file or link to the submission."""
    if not sub:
        return False
    asn = sub.get("assignmentSubmission")
    if not isinstance(asn, dict):
        return False
    att = asn.get("attachments") or []
    if isinstance(att, dict):
        att = [att]
    if not isinstance(att, list):
        return False
    return len(att) > 0


def submission_status_and_highlight(
    sub: dict | None,
    due_dt: datetime | None,
    work_type: str | None,
) -> tuple[str, bool]:
    """
    Returns (cell text, red_highlight).
    Red when ASSIGNMENT was turned in (Done / Late) but has no attachments.
    """
    if not sub:
        return ("Missing", False)

    state = sub.get("state") or ""
    if state not in ("TURNED_IN", "RETURNED"):
        return ("Missing", False)

    turn_in = turn_in_datetime(sub)
    if turn_in is None:
        return ("Missing", False)

    if due_dt is None:
        text = "Done"
    elif is_submission_late(sub, turn_in, due_dt):
        text = format_late_duration(turn_in, due_dt)
    else:
        text = "Done"

    is_assignment = (work_type or "") == "ASSIGNMENT"
    red = (
        is_assignment
        and not submission_has_attachments(sub)
        and (text == "Done" or text.startswith("Late"))
    )
    return (text, red)


def safe_filename(name: str) -> str:
    cleaned = _INVALID_FS_CHARS.sub("_", name).strip().strip(".")
    cleaned = re.sub(r"\s+", " ", cleaned)
    return cleaned or "Classroom"


def _timestamped_path(path: str) -> str:
    stem, ext = os.path.splitext(path)
    return f"{stem}_{datetime.now().strftime('%Y%m%d_%H%M%S')}{ext}"


def write_excel(
    matrix_df: pd.DataFrame,
    meta_df: pd.DataFrame,
    path: str,
    *,
    red_cells: set[tuple[str, str]] | None = None,
) -> str:
    from openpyxl import load_workbook
    from openpyxl.styles import PatternFill

    red_fill = PatternFill(
        start_color="FFFF6B6B", end_color="FFFF6B6B", fill_type="solid"
    )

    def apply_red_highlights(p: str) -> None:
        if not red_cells:
            return
        wb = load_workbook(p)
        ws = wb[MATRIX_SHEET]
        headers = [c.value for c in ws[1]]
        col_idx = {h: i + 1 for i, h in enumerate(headers) if h is not None}
        if "Student name" not in col_idx:
            wb.save(p)
            return
        names = list(matrix_df["Student name"])
        row_idx = {n: r + 2 for r, n in enumerate(names)}
        for name, title in red_cells:
            if name not in row_idx or title not in col_idx:
                continue
            ws.cell(row=row_idx[name], column=col_idx[title]).fill = red_fill
        wb.save(p)

    def write_once(p: str) -> None:
        with pd.ExcelWriter(p, engine="openpyxl") as writer:
            matrix_df.to_excel(writer, sheet_name=MATRIX_SHEET, index=False)
            meta_df.to_excel(writer, sheet_name=META_SHEET, index=False)
        apply_red_highlights(p)

    try:
        write_once(path)
        return path
    except PermissionError:
        alt = _timestamped_path(path)
        write_once(alt)
        print(f"Could not write '{path}' (file open?). Saved as: {alt}")
        return alt


def build_roster(students: list[dict]) -> dict[str, str]:
    roster: dict[str, str] = {}
    for s in students:
        uid = s.get("userId")
        profile = s.get("profile") or {}
        name_block = profile.get("name") or {}
        full = (name_block.get("fullName") or "").strip()
        if not full:
            given = (name_block.get("givenName") or "").strip()
            family = (name_block.get("familyName") or "").strip()
            full = f"{given} {family}".strip()
        if not full:
            full = (profile.get("emailAddress") or uid or "Unknown").strip()
        if uid:
            roster[uid] = full
    return roster


def main() -> None:
    service = get_service()

    print("Loading classrooms…")
    courses = list_all_courses(service)
    course = choose_course(courses)
    course_id = str(course["id"])
    course_name = (course.get("name") or "Course").strip()
    section = (course.get("section") or "").strip()
    course_label = f"{course_name} — {section}" if section else course_name
    print(f"\nSelected: {course_label}")

    print("Loading students…")
    students = list_all_students(service, course_id)
    roster = build_roster(students)
    print(f"Students: {len(roster)}")

    print("Loading all coursework…")
    coursework = list_all_coursework(service, course_id)

    assignments: list[dict] = []
    for work in coursework:
        title = (work.get("title") or "Untitled").strip()
        created = work.get("creationTime")
        if not created:
            continue
        due_dt = coursework_due_datetime(work)
        assignments.append(
            {
                "title": title,
                "id": work["id"],
                "work_type": work.get("workType") or "",
                "due_dt": due_dt,
                "created": parse_rfc3339(created),
            }
        )

    assignments.sort(key=lambda a: (a["due_dt"] or datetime.max.replace(tzinfo=timezone.utc), a["title"]))
    print(f"Assignments / coursework items: {len(assignments)}")

    table: dict[str, dict[str, str]] = {name: {} for name in roster.values()}
    red_cells: set[tuple[str, str]] = set()

    for item in assignments:
        title = item["title"]
        work_id = item["id"]
        due_dt = item["due_dt"]
        work_type = item["work_type"]
        print("Processing:", title)

        try:
            subs = list_all_submissions(service, course_id, work_id)
        except HttpError as e:
            print(
                f"  !! Could not load submissions for '{title}' after retries: {e}",
                file=sys.stderr,
            )
            for name in roster.values():
                table[name][title] = "(API error — re-run)"
            time.sleep(_PAUSE_BETWEEN_ASSIGNMENTS_SEC)
            continue

        sub_by_user = {s["userId"]: s for s in subs if s.get("userId")}

        for uid, name in roster.items():
            text, mark_red = submission_status_and_highlight(
                sub_by_user.get(uid), due_dt, work_type
            )
            table[name][title] = text
            if mark_red:
                red_cells.add((name, title))

        time.sleep(_PAUSE_BETWEEN_ASSIGNMENTS_SEC)

    titles = [a["title"] for a in assignments]
    rows = []
    for name in sorted(table.keys(), key=str.casefold):
        row: dict[str, str] = {"Student name": name}
        for t in titles:
            row[t] = table[name].get(t, "Missing")
        rows.append(row)

    matrix_df = pd.DataFrame(rows)
    matrix_df = matrix_df.reindex(columns=["Student name"] + titles)

    meta_rows = [
        {
            "Assignment": a["title"],
            "Type": a["work_type"],
            "Due (UTC)": a["due_dt"].isoformat() if a["due_dt"] else "",
            "Posted (UTC)": a["created"].isoformat(),
        }
        for a in assignments
    ]
    meta_df = pd.DataFrame(
        meta_rows,
        columns=["Assignment", "Type", "Due (UTC)", "Posted (UTC)"],
    )

    out_name = f"{safe_filename(course_name)}_ramzy.xlsx"
    out_path = os.path.abspath(out_name)
    saved = write_excel(matrix_df, meta_df, out_path, red_cells=red_cells)

    print("\n=== Done ===")
    print(f"Excel: {saved}")
    print(f"Rows: {len(matrix_df)} students × {len(titles)} assignments")
    if red_cells:
        print(f"Red cells (turned in without file): {len(red_cells)}")


if __name__ == "__main__":
    main()
