# outlook-teaching

Write a teaching schedule from a QUT Digital Workplace class-list CSV into an
Outlook calendar.

## Install (editable)

From this folder, inside your Python environment:

```
pip install -e .
```

`pywin32` is the only runtime dependency (Windows only).

## Usage

```
outlook-teaching --config config_EGHXXX_YYYYseZ.json --dry-run   # preview only
outlook-teaching --config config_EGHXXX_YYYYseZ.json             # write to Outlook
```

Equivalently: `python -m outlook_teaching --config ...` or
`python outlook_teaching.py --config ...`.

## Input

A class-list CSV with columns:

```
Activity, Weeks, Activity Group Code, Class, Day, Time, Location, Teaching Staff, Email
```

`Weeks` accepts a contiguous range (`1-4`), a semicolon list (`1;5;7`), or a mix
(`1-4;7`); each listed week becomes its own appointment. `Email` must be present.

## Config

All per-semester settings live in a JSON file (see
`config_EGHXXX_YYYYseZ.json`). The `csv_file` path is resolved relative to the
config file's own location, so the command works from any working directory.
The target `calendar_name` must already exist in Outlook.
