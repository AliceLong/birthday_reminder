from __future__ import annotations

import json
import subprocess
import sys
from datetime import date
from pathlib import Path
from typing import Optional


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
    raise ValueError(f"无法计算 {friend['name']} 的下次生日。")


def applescript_string(value: str) -> str:
    escaped = (
        value.replace("\\", "\\\\")
        .replace('"', '\\"')
        .replace("\r", " ")
        .replace("\n", " ")
    )
    return f'"{escaped}"'


def event_description(friend: dict) -> str:
    parts = []
    if friend.get("favorites"):
        parts.append(f"喜欢的东西：{friend['favorites']}")
    if friend.get("gift_ideas"):
        parts.append(f"礼物想法：{friend['gift_ideas']}")
    if friend.get("notes"):
        parts.append(f"备注：{friend['notes']}")
    return " | ".join(parts)


def build_script(friends: list[dict], calendar_name: str) -> str:
    enabled = [friend for friend in friends if friend.get("reminder_enabled")]
    lines = [
        "on makeBirthdayDate(targetYear, targetMonth, targetDay, targetHour, targetMinute)",
        "  set targetDate to current date",
        "  set year of targetDate to targetYear",
        "  set month of targetDate to targetMonth",
        "  set day of targetDate to targetDay",
        "  set hours of targetDate to targetHour",
        "  set minutes of targetDate to targetMinute",
        "  set seconds of targetDate to 0",
        "  return targetDate",
        "end makeBirthdayDate",
        "",
        'tell application "Calendar"',
        "  activate",
        f"  set calendarName to {applescript_string(calendar_name)}",
        "  set matchingCalendars to every calendar whose name is calendarName",
        "  if (count of matchingCalendars) is 0 then",
        "    set birthdayCalendar to make new calendar with properties {name:calendarName}",
        "  else",
        "    set birthdayCalendar to item 1 of matchingCalendars",
        "    tell birthdayCalendar",
        "      delete every event",
        "    end tell",
        "    if (count of matchingCalendars) is greater than 1 then",
        "      repeat with duplicateCalendar in items 2 thru -1 of matchingCalendars",
        "        delete duplicateCalendar",
        "      end repeat",
        "    end if",
        "  end if",
    ]

    for friend in enabled:
        upcoming = next_birthday(friend)
        description = event_description(friend)
        summary = f"{friend['name']} 生日"
        lines.extend(
            [
                f"  set startDate to my makeBirthdayDate({upcoming.year}, {upcoming.month}, {upcoming.day}, 9, 0)",
                f"  set endDate to my makeBirthdayDate({upcoming.year}, {upcoming.month}, {upcoming.day}, 10, 0)",
                "  tell birthdayCalendar",
                "    set newEvent to make new event with properties {" +
                f"summary:{applescript_string(summary)}, " +
                "start date:startDate, " +
                "end date:endDate, " +
                'recurrence:"FREQ=YEARLY;INTERVAL=1", ' +
                f"description:{applescript_string(description)}" +
                "}",
                "    tell newEvent",
                "      make new display alarm at end of display alarms with properties {trigger interval:-7200}",
                "    end tell",
                "  end tell",
            ]
        )

    lines.extend(
        [
            "  reload calendars",
            "end tell",
            f"return {applescript_string(f'已同步 {len(enabled)} 个生日提醒到“{calendar_name}”')}",
            "",
        ]
    )
    return "\n".join(lines)


def main() -> int:
    if len(sys.argv) < 3:
        print("用法：python3 sync_calendar.py <friends.json> <calendar_name>", file=sys.stderr)
        return 1

    friends_path = Path(sys.argv[1])
    calendar_name = sys.argv[2]
    friends = json.loads(friends_path.read_text(encoding="utf-8"))
    script = build_script(friends, calendar_name)
    process = subprocess.run(
        ["osascript", "-"],
        input=script,
        text=True,
        capture_output=True,
    )
    if process.returncode != 0:
        stderr = process.stderr.strip() or process.stdout.strip() or "苹果日历同步失败。"
        print(stderr, file=sys.stderr)
        return process.returncode
    print(process.stdout.strip())
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
