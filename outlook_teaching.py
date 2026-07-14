# -*- coding: utf-8 -*-
"""Write a teaching schedule from a QUT class-list CSV into an Outlook calendar.

Behaviour is driven entirely by a JSON config file, so the same code can be
reused for any unit/semester without editing the source:

    python outlook_teaching.py --config config_EGH413_2026se2.json

Input is the "QUTDigitalWorkplace-ClassList" CSV export with columns:
    Activity, Weeks, Activity Group Code, Class, Day, Time, Location,
    Teaching Staff, Email

For a given activity group + class there may be several rows (different staff
teaching different weeks). Each row's "Weeks" cell describes which teaching
weeks that row covers, as a contiguous range ("1-4"), a semicolon list
("1;5;7"), or a mix ("1-4;7"). Each listed week becomes its own single
appointment.

Run with --dry-run to parse the CSV and print what *would* be written without
touching Outlook.
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

# --- Outlook / COM magic numbers (named for legibility) ----------------------
# Mirrors the win32com "olXxx" enumerations. Named ints avoid depending on a
# generated makepy type library.
OL_MEETING = 1  # AppointmentItem.MeetingStatus (olMeeting)

WEEKDAYS = ["mon", "tue", "wed", "thu", "fri"]


# =============================================================================
# Configuration
# =============================================================================
@dataclass
class SemesterConfig:
    """Everything that changes between units/semesters lives here."""

    csv_file: str
    calendar_name: str          # must already exist in Outlook
    mailbox: str                # mailbox root, e.g. your primary address
    unit_name: str
    category: str
    week0_start: dt.date        # Monday of "Week 0"
    semester_break_start: int   # break falls after this teaching week number
    emails_to_add: list[str]    # only rows whose Email matches one of these are written
    num_weeks: int = 15
    reminder_minutes: Optional[int] = 15  # None disables reminders
    add_week_numbers: bool = True
    send_emails: bool = False
    clear_calendar: bool = False
    clear_passes: int = 15      # recurring items can need several delete passes

    @classmethod
    def from_json(cls, path: str | Path) -> "SemesterConfig":
        path = Path(path)
        data = json.loads(path.read_text(encoding="utf-8"))
        data["week0_start"] = dt.date.fromisoformat(data["week0_start"])
        cfg = cls(**data)
        # Resolve csv_file relative to the config file's own location (not the
        # current working directory) so the command works from anywhere once
        # installed. Absolute paths are left untouched.
        csv_path = Path(cfg.csv_file)
        if not csv_path.is_absolute():
            csv_path = (path.parent / csv_path).resolve()
        cfg.csv_file = str(csv_path)
        return cfg


@dataclass
class Activity:
    """One teaching activity parsed from a row of the class-list CSV."""

    name: str
    day: str                    # lowercase 'mon'..'fri'
    start_time: dt.time
    duration: dt.timedelta
    location: str
    weeks: list[int]            # teaching week numbers this row covers
    email: str                  # never blank (a ValueError is raised otherwise)
    staff: str = ""


# =============================================================================
# CSV parsing
# =============================================================================
REQUIRED_COLUMNS = {"Activity", "Weeks", "Class", "Day", "Time", "Location", "Email"}


def _int_or_str(value: str):
    """Return an int if the string is a plain integer (drops leading zeros),
    otherwise the stripped string."""
    value = value.strip()
    try:
        return int(value)
    except (ValueError, TypeError):
        return value


def parse_weeks(raw: Optional[str]) -> list[int]:
    """Parse a Weeks cell into a sorted list of unique week numbers.

    Accepts contiguous ranges ('1-4'), semicolon lists ('1;5;7'), and mixes
    ('1-4;7'). Raises ValueError if the cell is empty or unparseable.
    """
    if raw is None or not str(raw).strip():
        raise ValueError("Weeks cell is empty; expected e.g. '1-4' or '1;5;7'.")

    weeks: set[int] = set()
    for token in str(raw).split(";"):
        token = token.strip()
        if not token:
            continue
        if "-" in token:
            lo_str, hi_str = token.split("-", 1)
            lo, hi = int(lo_str), int(hi_str)
            if lo > hi:
                lo, hi = hi, lo
            weeks.update(range(lo, hi + 1))
        else:
            weeks.add(int(token))

    if not weeks:
        raise ValueError(f"Could not parse any weeks from {raw!r}.")
    return sorted(weeks)


def parse_activities(cfg: SemesterConfig) -> list[Activity]:
    """Read the class-list CSV into a list of Activity objects."""
    with open(cfg.csv_file, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        missing = REQUIRED_COLUMNS - set(reader.fieldnames or [])
        if missing:
            raise ValueError(f"CSV is missing required columns: {sorted(missing)}")

        activities: list[Activity] = []
        for line_no, row in enumerate(reader, start=2):  # header is line 1
            activity = (row.get("Activity") or "").strip()
            if not activity:  # blank row -> nothing to read
                continue

            class_id = (row.get("Class") or "").strip()
            base = activity.split("-")[0].strip()  # 'Lecture', 'Tutorial', ...
            name = base if "Lecture" in activity else f"{base} {_int_or_str(class_id)}"

            email = (row.get("Email") or "").strip()
            if not email:
                raise ValueError(
                    f"Row {line_no} ({activity!r}, Class {class_id!r}) has no Email."
                )

            weeks = parse_weeks(row.get("Weeks"))

            start_str, end_str = (s.strip() for s in row["Time"].split("-"))
            start = dt.datetime.strptime(start_str, "%I:%M %p")
            end = dt.datetime.strptime(end_str, "%I:%M %p")

            day = (row.get("Day") or "").strip().lower()
            if day not in WEEKDAYS:
                raise ValueError(
                    f"Row {line_no} ({activity!r}) has unsupported day {day!r}; "
                    f"expected one of {WEEKDAYS}."
                )

            activities.append(Activity(
                name=name,
                day=day,
                start_time=start.time(),
                duration=end - start,
                location=(row.get("Location") or "").strip(),
                weeks=weeks,
                email=email,
                staff=(row.get("Teaching Staff") or "").strip(),
            ))
    return activities


# =============================================================================
# Outlook helpers
# =============================================================================
def find_folder_recursive(folders, folder_name: str):
    for folder in folders:
        if folder.Name == folder_name:
            return folder
        found = find_folder_recursive(folder.Folders, folder_name)
        if found is not None:
            return found
    return None


def connect_calendar(cfg: SemesterConfig):
    """Return the target calendar COM folder, raising if it can't be found."""
    import win32com.client  # imported here so the module imports without Outlook

    namespace = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    mailbox_root = namespace.Folders(cfg.mailbox)
    calendar = find_folder_recursive(mailbox_root.Folders, cfg.calendar_name)
    if calendar is None:
        raise ValueError(
            f"Could not find Outlook calendar folder {cfg.calendar_name!r} under "
            f"mailbox {cfg.mailbox!r}. Check the folder name in Outlook, or adjust "
            "the mailbox root if the calendar is in a shared store."
        )
    return calendar


def clear_calendar(calendar, passes: int) -> None:
    """Delete every item on the calendar. Recurring items may survive a single
    pass, so we sweep several times."""
    print(f"Deleting all items from calendar {calendar.Name} ...")
    for i in range(passes):
        print(f"  pass {i + 1}")
        for item in list(calendar.Items):
            item.Delete()
    print(f"Remaining items after clear: {len(calendar.Items)}")


def existing_items(calendar, on_or_after: dt.date) -> set[tuple[str, dt.date]]:
    """Set of (subject, start-date) for items on/after a date, for idempotency."""
    items: set[tuple[str, dt.date]] = set()
    for item in calendar.Items:
        start = dt.date(item.Start.year, item.Start.month, item.Start.day)
        if start >= on_or_after:
            items.add((item.Subject, start))
    return items


# =============================================================================
# Date helpers
# =============================================================================
def teaching_week_monday(cfg: SemesterConfig, week: int) -> dt.date:
    """Calendar Monday for a teaching week number, accounting for the fact that
    the mid-semester break occupies a calendar week that isn't a teaching week."""
    calendar_week = week + (1 if week > cfg.semester_break_start else 0)
    return cfg.week0_start + dt.timedelta(weeks=calendar_week)


# =============================================================================
# Calendar writing
# =============================================================================
def write_week_markers(calendar, cfg: SemesterConfig) -> int:
    """Add all-day 'Week N' markers (and the Mid-Semester Break) to Mondays."""
    if not cfg.add_week_numbers:
        return 0

    existing = existing_items(calendar, cfg.week0_start)
    added = 0
    for n in range(cfg.num_weeks):
        monday = cfg.week0_start + dt.timedelta(weeks=n)
        is_break = n == cfg.semester_break_start + 1

        if is_break:
            subject = "Mid-Semester Break"
        else:
            # Weeks after the break shift down by one (break week isn't counted).
            offset = n > (cfg.semester_break_start + 1)
            week_num = n - 1 if offset else n
            subject = f"Week {week_num}"

        if (subject, monday) in existing:
            continue

        appt = calendar.Items.Add()
        appt.Start = monday.strftime("%Y-%m-%d")
        if is_break:
            appt.End = (monday + dt.timedelta(days=5)).strftime("%Y-%m-%d")
        appt.Subject = subject
        appt.AllDayEvent = True
        appt.ReminderSet = False
        appt.Categories = cfg.category
        appt.Save()
        added += 1

    print(f"Added {added} week marker(s) to {calendar.Name}")
    return added


def _email_matches(activity_email: str, wanted: list[str]) -> bool:
    return any(w in activity_email for w in wanted)


def write_activities(calendar, activities: list[Activity], cfg: SemesterConfig) -> int:
    """Create one single appointment per (activity, week)."""
    existing = existing_items(calendar, cfg.week0_start)
    added = 0

    for act in activities:
        if not _email_matches(act.email, cfg.emails_to_add):
            continue

        subject = f"{cfg.unit_name}-{act.name}"
        day_index = WEEKDAYS.index(act.day)

        for week in act.weeks:
            day_date = teaching_week_monday(cfg, week) + dt.timedelta(days=day_index)

            if (subject, day_date) in existing:
                print(f"Appointment {subject} on {day_date} already exists. Skipping.")
                continue

            appt = calendar.Items.Add()
            appt.Start = f"{day_date:%Y-%m-%d} {act.start_time:%H:%M}"
            appt.Subject = subject
            appt.Duration = act.duration.seconds / 60
            appt.Location = act.location
            appt.Categories = cfg.category

            if cfg.reminder_minutes is not None:
                appt.ReminderSet = True
                appt.ReminderMinutesBeforeStart = cfg.reminder_minutes
            else:
                appt.ReminderSet = False

            if cfg.send_emails:
                appt.MeetingStatus = OL_MEETING
                for recipient in act.email.split(";"):
                    appt.Recipients.Add(recipient.strip())
                appt.Recipients.ResolveAll()
                appt.Save()
                appt.Send()
            else:
                appt.Save()

            existing.add((subject, day_date))
            added += 1

    print(f"Added {added} activity item(s) to {calendar.Name}")
    return added


# =============================================================================
# Entry point
# =============================================================================
def run(cfg: SemesterConfig, dry_run: bool = False) -> None:
    activities = parse_activities(cfg)
    print(f"Parsed {len(activities)} activities from {cfg.csv_file}")

    if dry_run:
        for a in activities:
            match = "write" if _email_matches(a.email, cfg.emails_to_add) else "skip "
            dates = ", ".join(
                f"{teaching_week_monday(cfg, w) + dt.timedelta(days=WEEKDAYS.index(a.day)):%d-%b}"
                for w in a.weeks
            )
            print(f"  [{match}] {cfg.unit_name}-{a.name:<14} {a.day} "
                  f"{a.start_time:%H:%M} +{a.duration} weeks {a.weeks} "
                  f"-> {dates}  [{a.staff} <{a.email}>]")
        return

    calendar = connect_calendar(cfg)
    if cfg.clear_calendar:
        clear_calendar(calendar, cfg.clear_passes)
    write_week_markers(calendar, cfg)
    write_activities(calendar, activities, cfg)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--config", default="config_EGH413_2026se2.json",
                        help="Path to the JSON semester config.")
    parser.add_argument("--dry-run", action="store_true",
                        help="Parse the CSV and print, without touching Outlook.")
    args = parser.parse_args()

    cfg = SemesterConfig.from_json(args.config)
    run(cfg, dry_run=args.dry_run)


if __name__ == "__main__":
    main()
