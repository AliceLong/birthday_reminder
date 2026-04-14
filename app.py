from __future__ import annotations

import json
import os
import subprocess
import threading
import time
import uuid
from datetime import date, datetime, timezone
from pathlib import Path
from typing import Optional

from flask import Flask, jsonify, render_template, request, send_from_directory
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get("BIRTHDAY_APP_DATA_DIR", str(BASE_DIR / "data"))).expanduser()
OUTPUT_DIR = Path(os.environ.get("BIRTHDAY_APP_OUTPUT_DIR", str(BASE_DIR / "output"))).expanduser()
SCRIPTS_DIR = Path(os.environ.get("BIRTHDAY_APP_SCRIPTS_DIR", str(BASE_DIR / "scripts"))).expanduser()
FRIENDS_FILE = DATA_DIR / "friends.json"
WORKBOOK_FILE = OUTPUT_DIR / "好友生日资料.xlsx"
ICS_FILE = OUTPUT_DIR / "好友生日提醒.ics"
SYNC_SCRIPT = SCRIPTS_DIR / "sync_calendar.py"
CALENDAR_NAME = "好友生日提醒（自动生成）"

app = Flask(__name__, template_folder=str(BASE_DIR / "templates"))
IDLE_TIMEOUT_SECONDS = 30 * 60
HEARTBEAT_GRACE_SECONDS = 5
last_frontend_activity = time.time()
activity_lock = threading.Lock()


def touch_activity() -> float:
    global last_frontend_activity
    with activity_lock:
        last_frontend_activity = time.time()
        return last_frontend_activity


def activity_age_seconds() -> int:
    with activity_lock:
        return int(time.time() - last_frontend_activity)


def idle_shutdown_worker() -> None:
    while True:
        time.sleep(30)
        idle_for = activity_age_seconds()
        if idle_for >= IDLE_TIMEOUT_SECONDS + HEARTBEAT_GRACE_SECONDS:
            print(f"前端超过 {IDLE_TIMEOUT_SECONDS // 60} 分钟无响应，后端自动关闭。", flush=True)
            os._exit(0)


def ensure_storage() -> None:
    DATA_DIR.mkdir(exist_ok=True)
    OUTPUT_DIR.mkdir(exist_ok=True)
    SCRIPTS_DIR.mkdir(exist_ok=True)
    if not FRIENDS_FILE.exists():
        FRIENDS_FILE.write_text("[]\n", encoding="utf-8")


def load_friends() -> list[dict]:
    ensure_storage()
    return json.loads(FRIENDS_FILE.read_text(encoding="utf-8"))


def save_friends(friends: list[dict]) -> None:
    FRIENDS_FILE.write_text(
        json.dumps(friends, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )


def as_bool(value: object) -> bool:
    if isinstance(value, bool):
        return value
    if isinstance(value, str):
        return value.strip().lower() in {"1", "true", "yes", "on"}
    return bool(value)


def clean_text(value: object) -> str:
    return str(value or "").strip()


def validate_month_day(month: int, day: int) -> None:
    try:
        date(2000, month, day)
    except ValueError as exc:
        raise ValueError("生日日期无效，请检查月份和日期。") from exc


def normalize_friend(payload: dict, existing: Optional[dict] = None) -> dict:
    name = clean_text(payload.get("name"))
    if not name:
        raise ValueError("姓名不能为空。")

    try:
        month = int(payload.get("birth_month"))
        day = int(payload.get("birth_day"))
    except (TypeError, ValueError) as exc:
        raise ValueError("生日月份和日期必须是数字。") from exc

    validate_month_day(month, day)

    birth_year_raw = clean_text(payload.get("birth_year"))
    birth_year = None
    if birth_year_raw:
        try:
            birth_year = int(birth_year_raw)
            date(birth_year, month, day)
        except ValueError as exc:
            raise ValueError("出生年份无效，或与生日日期不匹配。") from exc

    now = datetime.now().isoformat(timespec="seconds")
    base = existing or {}
    return {
        "id": base.get("id") or str(uuid.uuid4()),
        "name": name,
        "birth_year": birth_year,
        "birth_month": month,
        "birth_day": day,
        "favorites": clean_text(payload.get("favorites")),
        "gift_ideas": clean_text(payload.get("gift_ideas")),
        "notes": clean_text(payload.get("notes")),
        "reminder_enabled": as_bool(payload.get("reminder_enabled", True)),
        "created_at": base.get("created_at") or now,
        "updated_at": now,
    }


def next_birthday(friend: dict, today: Optional[date] = None) -> date:
    today = today or date.today()
    month = friend["birth_month"]
    day = friend["birth_day"]
    for year in range(today.year, today.year + 8):
        try:
            candidate = date(year, month, day)
        except ValueError:
            continue
        if candidate >= today:
            return candidate
    raise ValueError("无法计算下次生日。")


def birthday_label(friend: dict) -> str:
    year = friend.get("birth_year")
    if year:
        return f"{year}年{friend['birth_month']}月{friend['birth_day']}日"
    return f"{friend['birth_month']}月{friend['birth_day']}日"


def decorate_friend(friend: dict) -> dict:
    upcoming = next_birthday(friend)
    days_until = (upcoming - date.today()).days
    tone = "normal"
    if days_until <= 7:
        tone = "hot"
    elif days_until <= 30:
        tone = "warm"

    return {
        **friend,
        "birthday_label": birthday_label(friend),
        "next_birthday_label": f"{upcoming.year}年{upcoming.month}月{upcoming.day}日",
        "next_birthday_iso": upcoming.isoformat(),
        "days_until": days_until,
        "reminder_label": "已开启" if friend["reminder_enabled"] else "未开启",
        "tone": tone,
    }


def decorated_friends() -> list[dict]:
    friends = [decorate_friend(friend) for friend in load_friends()]
    return sorted(friends, key=lambda item: (item["days_until"], item["name"]))


def build_summary(friends: list[dict]) -> dict:
    next_friend = friends[0]["name"] if friends else "-"
    return {
        "total": len(friends),
        "upcoming_30": sum(1 for item in friends if item["days_until"] <= 30),
        "reminders_on": sum(1 for item in friends if item["reminder_enabled"]),
        "next_friend": next_friend,
    }


def write_workbook(friends: list[dict]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "生日总览"
    ws.sheet_view.showGridLines = False

    title_fill = PatternFill("solid", fgColor="D66B42")
    header_fill = PatternFill("solid", fgColor="1B4332")
    warm_fill = PatternFill("solid", fgColor="FFF1E6")
    hot_fill = PatternFill("solid", fgColor="FFDAD2")
    border = Border(
        left=Side(style="thin", color="D7C3B6"),
        right=Side(style="thin", color="D7C3B6"),
        top=Side(style="thin", color="D7C3B6"),
        bottom=Side(style="thin", color="D7C3B6"),
    )

    ws.merge_cells("A1:H1")
    ws["A1"] = "好友生日资料总览"
    ws["A1"].font = Font(name="Avenir Next", size=18, bold=True, color="FFFFFF")
    ws["A1"].fill = title_fill
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    summary = build_summary(friends)
    ws["A2"] = f"生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M')}"
    ws["D2"] = f"好友总数：{summary['total']}"
    ws["F2"] = f"30 天内：{summary['upcoming_30']}"
    ws["H2"] = f"提醒开启：{summary['reminders_on']}"

    headers = ["姓名", "生日", "下次生日", "剩余天数", "喜欢的东西", "礼物想法", "备注", "日历提醒"]
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=4, column=col, value=header)
        cell.fill = header_fill
        cell.font = Font(name="Avenir Next", bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for row_index, friend in enumerate(friends, start=5):
        row = [
            friend["name"],
            friend["birthday_label"],
            friend["next_birthday_label"],
            friend["days_until"],
            friend["favorites"],
            friend["gift_ideas"],
            friend["notes"],
            friend["reminder_label"],
        ]
        fill = hot_fill if friend["tone"] == "hot" else warm_fill if friend["tone"] == "warm" else None
        for col, value in enumerate(row, start=1):
            cell = ws.cell(row=row_index, column=col, value=value)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = border
            if fill:
                cell.fill = fill

    widths = [14, 16, 18, 12, 24, 24, 24, 12]
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + idx)].width = width
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:H{max(5, len(friends) + 4)}"

    month_sheet = wb.create_sheet("月份视图")
    month_sheet.sheet_view.showGridLines = False
    month_sheet.merge_cells("A1:D1")
    month_sheet["A1"] = "按月份查看"
    month_sheet["A1"].font = Font(name="Avenir Next", size=16, bold=True, color="FFFFFF")
    month_sheet["A1"].fill = header_fill
    month_sheet["A1"].alignment = Alignment(horizontal="center")
    month_sheet["A3"] = "月份"
    month_sheet["B3"] = "人数"
    month_sheet["C3"] = "姓名"
    month_sheet["D3"] = "喜欢的东西"
    for cell_ref in ("A3", "B3", "C3", "D3"):
        month_sheet[cell_ref].fill = title_fill
        month_sheet[cell_ref].font = Font(name="Avenir Next", bold=True, color="FFFFFF")
        month_sheet[cell_ref].alignment = Alignment(horizontal="center")

    month_data: dict[int, list[dict]] = {month: [] for month in range(1, 13)}
    for friend in friends:
        month_data[friend["birth_month"]].append(friend)

    for row_index, month in enumerate(range(1, 13), start=4):
        people = month_data[month]
        month_sheet.cell(row=row_index, column=1, value=f"{month} 月")
        month_sheet.cell(row=row_index, column=2, value=len(people))
        month_sheet.cell(row=row_index, column=3, value="、".join(item["name"] for item in people) or "-")
        month_sheet.cell(row=row_index, column=4, value="；".join(item["favorites"] for item in people if item["favorites"]) or "-")

    month_sheet.column_dimensions["A"].width = 10
    month_sheet.column_dimensions["B"].width = 10
    month_sheet.column_dimensions["C"].width = 30
    month_sheet.column_dimensions["D"].width = 40

    chart = BarChart()
    chart.title = "月度生日分布"
    chart.y_axis.title = "人数"
    chart.x_axis.title = "月份"
    data = Reference(month_sheet, min_col=2, min_row=3, max_row=15)
    categories = Reference(month_sheet, min_col=1, min_row=4, max_row=15)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)
    chart.height = 7
    chart.width = 12
    month_sheet.add_chart(chart, "F3")

    wb.save(WORKBOOK_FILE)


def escape_ics(text: str) -> str:
    return text.replace("\\", "\\\\").replace(";", r"\;").replace(",", r"\,").replace("\n", r"\n")


def write_ics(friends: list[dict]) -> None:
    lines = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//Codex Birthday Reminder//CN",
        "CALSCALE:GREGORIAN",
        f"X-WR-CALNAME:{escape_ics(CALENDAR_NAME)}",
    ]

    now_stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    for friend in friends:
        if not friend["reminder_enabled"]:
            continue
        next_date = date.fromisoformat(friend["next_birthday_iso"])
        start = datetime(next_date.year, next_date.month, next_date.day, 9, 0, 0)
        end = datetime(next_date.year, next_date.month, next_date.day, 10, 0, 0)
        description = "\n".join(
            part
            for part in [
                f"喜欢的东西：{friend['favorites']}" if friend["favorites"] else "",
                f"礼物想法：{friend['gift_ideas']}" if friend["gift_ideas"] else "",
                f"备注：{friend['notes']}" if friend["notes"] else "",
            ]
            if part
        )
        lines.extend(
            [
                "BEGIN:VEVENT",
                f"UID:{friend['id']}@birthday-reminder",
                f"DTSTAMP:{now_stamp}",
                f"SUMMARY:{escape_ics(friend['name'] + ' 生日')}",
                f"DTSTART:{start.strftime('%Y%m%dT%H%M%S')}",
                f"DTEND:{end.strftime('%Y%m%dT%H%M%S')}",
                "RRULE:FREQ=YEARLY",
                f"DESCRIPTION:{escape_ics(description)}" if description else "DESCRIPTION:",
                "BEGIN:VALARM",
                "ACTION:DISPLAY",
                f"DESCRIPTION:{escape_ics(friend['name'] + ' 的生日还有 5 天')}",
                "TRIGGER:-P5D",
                "END:VALARM",
                "END:VEVENT",
            ]
        )

    lines.append("END:VCALENDAR")
    ICS_FILE.write_text("\r\n".join(lines) + "\r\n", encoding="utf-8")


def generate_outputs() -> dict:
    friends = decorated_friends()
    write_workbook(friends)
    write_ics(friends)
    return {
        "friends": friends,
        "summary": build_summary(friends),
        "paths": {
            "workbook": str(WORKBOOK_FILE),
            "ics": str(ICS_FILE),
        },
    }


@app.get("/")
def index():
    touch_activity()
    return render_template("index.html", calendar_name=CALENDAR_NAME)


@app.get("/api/friends")
def get_friends():
    touch_activity()
    friends = decorated_friends()
    return jsonify({"friends": friends, "summary": build_summary(friends)})


@app.post("/api/friends")
def create_friend():
    touch_activity()
    payload = request.get_json(force=True)
    friends = load_friends()
    friend = normalize_friend(payload)
    friends.append(friend)
    save_friends(friends)
    return jsonify({"ok": True})


@app.put("/api/friends/<friend_id>")
def update_friend(friend_id: str):
    touch_activity()
    payload = request.get_json(force=True)
    friends = load_friends()
    for index, friend in enumerate(friends):
        if friend["id"] == friend_id:
            friends[index] = normalize_friend(payload, existing=friend)
            save_friends(friends)
            return jsonify({"ok": True})
    return jsonify({"error": "未找到该好友。"}), 404


@app.delete("/api/friends/<friend_id>")
def delete_friend(friend_id: str):
    touch_activity()
    friends = load_friends()
    updated = [friend for friend in friends if friend["id"] != friend_id]
    if len(updated) == len(friends):
        return jsonify({"error": "未找到该好友。"}), 404
    save_friends(updated)
    return jsonify({"ok": True})


@app.post("/api/export")
def export_files():
    touch_activity()
    result = generate_outputs()
    return jsonify({"ok": True, **result})


@app.post("/api/sync-calendar")
def sync_calendar():
    touch_activity()
    result = generate_outputs()
    process = subprocess.run(
        ["python3", str(SYNC_SCRIPT), str(FRIENDS_FILE), CALENDAR_NAME],
        cwd=BASE_DIR,
        text=True,
        capture_output=True,
        timeout=180,
    )
    if process.returncode != 0:
        return (
            jsonify(
                {
                    "error": process.stderr.strip() or "日历同步失败。",
                    "stdout": process.stdout.strip(),
                    **result,
                }
            ),
            500,
        )
    return jsonify({"ok": True, "message": process.stdout.strip(), **result})


@app.get("/downloads/<path:filename>")
def download_file(filename: str):
    touch_activity()
    return send_from_directory(OUTPUT_DIR, filename, as_attachment=True)


@app.post("/api/heartbeat")
def heartbeat():
    touch_activity()
    return jsonify({"ok": True, "idle_timeout_seconds": IDLE_TIMEOUT_SECONDS})


@app.errorhandler(ValueError)
def handle_value_error(error: ValueError):
    return jsonify({"error": str(error)}), 400


if __name__ == "__main__":
    ensure_storage()
    touch_activity()
    threading.Thread(target=idle_shutdown_worker, daemon=True).start()
    app.run(host="127.0.0.1", port=5058, debug=False)
