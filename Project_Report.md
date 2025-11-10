# Project Report: Excel-Backed Project Management Desktop App (PyQt5)

## 1. Acknowledgement
We would like to thank our faculty and peers for their support and guidance throughout the development of this project. Their feedback helped shape a robust and user-friendly desktop application for project task tracking and reporting.

## 2. Abstract
This project delivers a lightweight, Excel-backed project management desktop application built with PyQt5 and pandas. It enables teams to manage tasks, assign multiple contributors via a normalized Assignments sheet, track progress, and visualize status on a dashboard. The system supports projects, tasks, subtasks, real-time UI updates, an admin ER view, and seamless Excel interoperability using openpyxl.

## 3. Introduction
- Problem: Many teams use Excel but need a richer interface for managing project tasks, teams, and status visualizations.
- Objective: Provide a desktop app that keeps Excel as the source of truth while offering:
  - Multi-project task management
  - Owner and multi-member team assignments
  - Subtasks tied to a parent task
  - Dashboard with filters and charts
  - Admin ER (entity relationship) tree view
  - Live reload from Excel
- Tech stack: Python 3, PyQt5, pandas, matplotlib, openpyxl.

## 4. Design Flow of Project
- Data Model (Excel as storage):
  - Tasks (sheet: `Tasks`)
    - Columns: `ID`, `Project`, `Task`, `Owner`, `Start`, `End`, `Status`, `Progress (%)`
  - Assignments (sheet: `Assignments`)
    - Normalized: `TaskID`, `Member`
  - Subtasks (sheet: `Subtasks`)
    - Columns: `SubID`, `TaskID`, `Subtask`, `Owner`, `Status`, `Progress (%)`
  - SubAssignments (sheet: `SubAssignments`)
    - Normalized: `SubID`, `Member`
- Core UI (PyQt5):
  - Tasks tab: CRUD for tasks, status delegate, progress delegate, project filter, team editing dialog, subtasks panel (filtered by selected task) with subtask team editing.
  - Dashboard tab: Project selector (independent), donut pie chart (Tasks by Status), bar chart (Tasks per Member), filters (status multi-select, member search, Top-N).
  - Excel Preview tab: read-only preview of `Tasks` data.
  - ER tab (Admin): Hierarchical view Project → Task → Subtask with Owner and Team columns.
  - Help & Demo tab: learn the app, Demo Mode, Guided Tour, Load Sample to Excel.
- Live Sync:
  - File watcher monitors `tasks.xlsx` for changes and reloads Tasks, Assignments, Subtasks, SubAssignments.
  - Real-time UI updates on edits and selection changes.

## 5. Code of Project (Key Components)
- Technologies: PyQt5 (UI), pandas (dataframes), matplotlib (charts), openpyxl (Excel I/O).
- Key files:
  - `app.py` — Main application with:
    - Data loading/saving: `load_tasks`, `save_tasks`, `load_assignments`, `save_assignments`, `load_subtasks`, `save_subtasks`, `load_subassignments`, `save_subassignments`.
    - Models: `DataFrameModel`, `ReadOnlyDataFrameModel`.
    - Delegates: `StatusDelegate` (combobox), `ProgressDelegate` (progress bar/SpinBox).
    - Filtering: `ProjectFilterProxyModel`, `SubtaskFilterProxyModel`.
    - UI: `MainWindow` tabs and interactions; `TeamDialog` for team editing.
    - Dashboard: `DashboardWidget` with filters and donut pie.
    - ER View: `refresh_er_view()` builds tree Project→Task→Subtask (Owner, Team).
- How to run:
  - Ensure Python 3 and dependencies installed (PyQt5, pandas, matplotlib, openpyxl).
  - Run: `python app.py`

## 6. Output of Project (User Interface & Behavior)
- Tasks Tab:
  - Add Task → row appears instantly; ID is hidden in UI but used internally.
  - Edit Team → multi-select dialog; members saved to `Assignments`.
  - Subtasks Panel → shows only subtasks of the selected task; Add/Delete updates in real time.
  - Edit Subtask Team → saved to `SubAssignments`.
- Dashboard Tab:
  - Donut pie: Tasks by Status with counts and percentages.
  - Bar chart: Tasks per Member (Owner + Team), Top-N control.
  - Filters: Project selector (independent), status checkboxes, member search.
- ER Tab:
  - Expandable tree of Project → Task → Subtask with Owner and Team for admin overview.
- Excel Preview:
  - Read-only grid of `Tasks` sheet.
- Live Reload:
  - External Excel save triggers automatic reload and UI refresh.

Note: Insert screenshots here after running the app:
- Dashboard pie + bar
- Tasks + Team dialog
- Subtasks list + Subtask Team dialog
- ER tree view

## 7. Result Analysis
- Multi-project, multi-member assignments supported via normalized sheets (`Assignments`, `SubAssignments`).
- Real-time UI: add/edit/delete reflected instantly in subtasks and team labels.
- Dashboard insights:
  - Quick understanding of status distribution and top contributors.
  - Filters help focus by project, status, and member.
- Admin visibility:
  - ER tree gives a concise view of ownership and teams across hierarchy.
- Interoperability:
  - Teams can continue using Excel; the app maintains validations and synchronizes changes.

## 8. Conclusion
The application successfully bridges Excel-based workflows and a modern UI for project tracking. It provides normalized team management, subtasks, insightful charts, and an administrative ER view while preserving Excel as the underlying datastore. The solution is extensible and user-friendly for small to medium teams.

## 9. Future Scope
- Member-centric reporting and workload balancing.
- Gantt chart for timelines (tasks and subtasks).
- Notifications and due-date reminders.
- Role management and permissions (admin vs user actions).
- Import/export templates and richer Excel validations.
- Cloud sync (OneDrive/Google Drive) and multi-user collaboration.
