# Project Management Dashboard (Excel + PyQt5)

A simple desktop app to manage project tasks stored in an Excel file. Includes:

- Task table with columns: ID, Task, Owner, Start, End, Status, Progress (%).
- In-table Status dropdown and Progress bar editor (0–100).
- Auto-creates `tasks.xlsx` with data validation (Status list, Progress 0–100) if missing.
- KPI summary: Total, Completed, In Progress.

## Prerequisites

- Python 3.9+ (Windows)

## Setup

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

## Run

```bash
python app.py
```

- On first run, `tasks.xlsx` will be created in the same folder.
- Use Add Task / Delete Selected / Save to Excel buttons to manage data.

## Excel File

- Location: `tasks.xlsx` (sheet: `Tasks`).
- Status allowed values: Not Started, In Progress, Blocked, Completed.
- Progress validated between 0 and 100.

## Notes

- Date format displayed as `YYYY-MM-DD` in the UI.
- You can also open/edit the Excel file directly; the app will re-apply validation when saving.
