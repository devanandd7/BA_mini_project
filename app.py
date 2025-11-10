import sys
import os
from datetime import datetime, timedelta

import pandas as pd
from PyQt5 import QtCore, QtGui, QtWidgets
from PyQt5.QtCore import Qt, QModelIndex
from PyQt5.QtWidgets import (
    QApplication,
    QMainWindow,
    QWidget,
    QVBoxLayout,
    QHBoxLayout,
    QPushButton,
    QLabel,
    QFileDialog,
    QTableView,
    QMessageBox,
    QStyledItemDelegate,
    QComboBox,
    QSpinBox,
    QTabWidget,
    QLineEdit,
    QFormLayout,
    QTextBrowser,
    QDialog,
    QListWidget,
    QListWidgetItem,
    QDialogButtonBox,
    QTreeWidget,
    QTreeWidgetItem,
)
from PyQt5.QtGui import QBrush, QColor
from PyQt5.QtWidgets import QHeaderView
from PyQt5.QtCore import QSortFilterProxyModel

from matplotlib.backends.backend_qt5agg import FigureCanvasQTAgg as FigureCanvas
from matplotlib.figure import Figure

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter


EXCEL_FILE = os.path.join(os.path.dirname(__file__), 'tasks.xlsx')
STATUS_OPTIONS = [
    'Not Started',
    'In Progress',
    'Blocked',
    'Completed',
]
COLUMNS = ['ID', 'Project', 'Task', 'Owner', 'Start', 'End', 'Status', 'Progress (%)']
DATE_COLUMNS = ['Start', 'End']
SUBTASK_COLUMNS = ['SubID', 'TaskID', 'Subtask', 'Owner', 'Status', 'Progress (%)']


def ensure_excel_exists(path: str):
    if os.path.exists(path):
        return
    wb = Workbook()
    ws = wb.active
    ws.title = 'Tasks'
    ws.append(COLUMNS)
    # Add demo rows with projects
    today = datetime.today().date()
    ws.append([1, 'Website Redesign', 'Initial Planning', 'Alice', today, today, 'Not Started', 0])
    ws.append([2, 'Mobile App', 'Kickoff', 'Bob', today, today, 'In Progress', 20])

    # Dynamic validation based on column letters
    status_col = get_column_letter(COLUMNS.index('Status') + 1)
    progress_col = get_column_letter(COLUMNS.index('Progress (%)') + 1)

    dv_status = DataValidation(type="list", formula1=f'"{",".join(STATUS_OPTIONS)}"', allow_blank=True)
    ws.add_data_validation(dv_status)
    dv_status.add(f'{status_col}2:{status_col}1048576')

    dv_progress = DataValidation(type="whole", operator="between", formula1="0", formula2="100", allow_blank=True)
    ws.add_data_validation(dv_progress)
    dv_progress.add(f'{progress_col}2:{progress_col}1048576')

    # Create Assignments sheet for team members
    ws_assign = wb.create_sheet('Assignments')
    ws_assign.append(['TaskID', 'Member'])
    # sample links
    ws_assign.append([1, 'Bob'])
    ws_assign.append([1, 'Charlie'])

    # Create Subtasks sheet
    ws_sub = wb.create_sheet('Subtasks')
    ws_sub.append(SUBTASK_COLUMNS)
    # Create SubAssignments sheet
    ws_sub_assign = wb.create_sheet('SubAssignments')
    ws_sub_assign.append(['SubID', 'Member'])

    wb.save(path)


def save_assignments(path: str, assignments: dict):
    # Write Assignments sheet while preserving Tasks formatting
    wb = load_workbook(path)
    if 'Assignments' in wb.sheetnames:
        ws = wb['Assignments']
        # Clear rows except header
        if ws.max_row >= 2:
            ws.delete_rows(2, ws.max_row)
    else:
        ws = wb.create_sheet('Assignments')
        ws.append(['TaskID', 'Member'])
    for tid, members in assignments.items():
        for mem in sorted(members):
            ws.append([int(tid), mem])
    wb.save(path)

def load_tasks(path: str) -> pd.DataFrame:
    ensure_excel_exists(path)
    df = pd.read_excel(path, sheet_name='Tasks')
    # Ensure columns exist and types are reasonable
    for col in COLUMNS:
        if col not in df.columns:
            if col == 'ID':
                df[col] = []
            elif col == 'Progress (%)':
                df[col] = 0
            elif col == 'Status':
                df[col] = 'Not Started'
            elif col == 'Project':
                df[col] = 'General'
            else:
                df[col] = ''
    df = df[COLUMNS]

    # Coerce dtypes
    if not df.empty:
        # ID
        try:
            df['ID'] = pd.to_numeric(df['ID'], errors='coerce').astype('Int64')
        except Exception:
            pass
        # Dates
        for c in DATE_COLUMNS:
            df[c] = pd.to_datetime(df[c], errors='coerce').dt.date
        # Progress
        df['Progress (%)'] = pd.to_numeric(df['Progress (%)'], errors='coerce').fillna(0).clip(0, 100).astype(int)
        # Status sanitize
        df['Status'] = df['Status'].where(df['Status'].isin(STATUS_OPTIONS), 'Not Started')
        # Project to string, fill missing
        df['Project'] = df['Project'].fillna('General').astype(str)

    return df

def save_subtasks(path: str, sdf: pd.DataFrame):
    # Save or overwrite Subtasks sheet with validations
    from openpyxl.utils import get_column_letter as _col
    wb = load_workbook(path)
    if 'Subtasks' in wb.sheetnames:
        ws = wb['Subtasks']
        ws.delete_rows(1, ws.max_row)
    else:
        ws = wb.create_sheet('Subtasks')
    # Header
    ws.append(SUBTASK_COLUMNS)
    # Rows
    if sdf is not None and not sdf.empty:
        for _, r in sdf.iterrows():
            ws.append([
                int(r['SubID']) if pd.notnull(r['SubID']) else '',
                int(r['TaskID']) if pd.notnull(r['TaskID']) else '',
                r['Subtask'] if pd.notnull(r['Subtask']) else '',
                r['Owner'] if pd.notnull(r['Owner']) else '',
                r['Status'] if pd.notnull(r['Status']) else 'Not Started',
                int(r['Progress (%)']) if pd.notnull(r['Progress (%)']) else 0,
            ])
    # Validations
    s_col = _col(SUBTASK_COLUMNS.index('Status') + 1)
    p_col = _col(SUBTASK_COLUMNS.index('Progress (%)') + 1)
    dv_status = DataValidation(type="list", formula1=f'"{",".join(STATUS_OPTIONS)}"', allow_blank=True)
    ws.add_data_validation(dv_status)
    dv_status.add(f'{s_col}2:{s_col}{ws.max_row}')
    dv_progress = DataValidation(type="whole", operator="between", formula1="0", formula2="100", allow_blank=True)
    ws.add_data_validation(dv_progress)
    dv_progress.add(f'{p_col}2:{p_col}{ws.max_row}')
    wb.save(path)

def load_subassignments(path: str) -> dict:
    ensure_excel_exists(path)
    try:
        df = pd.read_excel(path, sheet_name='SubAssignments')
    except Exception:
        return {}
    out = {}
    if not df.empty and 'SubID' in df.columns and 'Member' in df.columns:
        for _, row in df.iterrows():
            sid = int(row['SubID']) if pd.notnull(row['SubID']) else None
            mem = str(row['Member']) if pd.notnull(row['Member']) else None
            if sid is None or not mem:
                continue
            out.setdefault(sid, set()).add(mem)
    return out

def save_subassignments(path: str, subassign: dict):
    wb = load_workbook(path)
    if 'SubAssignments' in wb.sheetnames:
        ws = wb['SubAssignments']
        if ws.max_row >= 2:
            ws.delete_rows(2, ws.max_row)
    else:
        ws = wb.create_sheet('SubAssignments')
        ws.append(['SubID', 'Member'])
    for sid, members in subassign.items():
        for mem in sorted(members):
            ws.append([int(sid), mem])
    wb.save(path)


def load_subtasks(path: str) -> pd.DataFrame:
    ensure_excel_exists(path)
    try:
        sdf = pd.read_excel(path, sheet_name='Subtasks')
    except Exception:
        sdf = pd.DataFrame(columns=SUBTASK_COLUMNS)
    # Ensure columns
    for c in SUBTASK_COLUMNS:
        if c not in sdf.columns:
            sdf[c] = [] if c in ('SubID','TaskID') else ''
    sdf = sdf[SUBTASK_COLUMNS]
    if not sdf.empty:
        # IDs
        for idc in ('SubID','TaskID'):
            try:
                sdf[idc] = pd.to_numeric(sdf[idc], errors='coerce').astype('Int64')
            except Exception:
                pass
        sdf['Status'] = sdf['Status'].where(sdf['Status'].isin(STATUS_OPTIONS), 'Not Started')
        sdf['Progress (%)'] = pd.to_numeric(sdf['Progress (%)'], errors='coerce').fillna(0).clip(0,100).astype(int)
    return sdf


def load_assignments(path: str) -> dict:
    ensure_excel_exists(path)
    try:
        df = pd.read_excel(path, sheet_name='Assignments')
    except Exception:
        return {}
    assignments = {}
    if not df.empty and 'TaskID' in df.columns and 'Member' in df.columns:
        for _, row in df.iterrows():
            tid = int(row['TaskID']) if pd.notnull(row['TaskID']) else None
            mem = str(row['Member']) if pd.notnull(row['Member']) else None
            if tid is None or not mem:
                continue
            assignments.setdefault(tid, set()).add(mem)
    return assignments


def save_tasks(path: str, df: pd.DataFrame):
    # Save using pandas, then re-apply validation using openpyxl
    df_to_save = df.copy()
    # Ensure order and types
    df_to_save = df_to_save[COLUMNS]
    with pd.ExcelWriter(path, engine='openpyxl') as writer:
        df_to_save.to_excel(writer, sheet_name='Tasks', index=False)
        # Preserve Assignments sheet if exists by writing after (we'll rewrite in save_assignments)
    # Re-open to add validation
    wb = load_workbook(path)
    ws = wb['Tasks']

    # Clear existing validations
    ws.data_validations.dataValidation = []

    status_col = get_column_letter(COLUMNS.index('Status') + 1)
    progress_col = get_column_letter(COLUMNS.index('Progress (%)') + 1)
    dv_status = DataValidation(type="list", formula1=f'"{",".join(STATUS_OPTIONS)}"', allow_blank=True)
    ws.add_data_validation(dv_status)
    dv_status.add(f'{status_col}2:{status_col}{ws.max_row}')

    dv_progress = DataValidation(type="whole", operator="between", formula1="0", formula2="100", allow_blank=True)
    ws.add_data_validation(dv_progress)
    dv_progress.add(f'{progress_col}2:{progress_col}{ws.max_row}')

    wb.save(path)


class StatusDelegate(QStyledItemDelegate):
    def createEditor(self, parent, option, index):
        combo = QComboBox(parent)
        combo.addItems(STATUS_OPTIONS)
        return combo

    def setEditorData(self, editor, index):
        value = index.model().data(index, Qt.EditRole)
        if value in STATUS_OPTIONS:
            editor.setCurrentIndex(STATUS_OPTIONS.index(value))
        else:
            editor.setCurrentIndex(0)

    def setModelData(self, editor, model, index):
        model.setData(index, editor.currentText(), Qt.EditRole)


class ProgressDelegate(QStyledItemDelegate):
    def paint(self, painter, option, index):
        value = index.model().data(index, Qt.DisplayRole)
        try:
            progress = int(value)
        except Exception:
            progress = 0
        # Draw background
        QtWidgets.QStyledItemDelegate.paint(self, painter, option, index)
        # Draw progress bar
        rect = option.rect
        progress_rect = QtCore.QRect(rect.left()+4, rect.top()+4, rect.width()-8, rect.height()-8)
        painter.save()
        painter.setRenderHint(QtGui.QPainter.Antialiasing)
        # Bar background
        painter.setBrush(QColor(230, 230, 230))
        painter.setPen(Qt.NoPen)
        painter.drawRoundedRect(progress_rect, 4, 4)
        # Filled part
        w = int((progress / 100.0) * progress_rect.width())
        fill_rect = QtCore.QRect(progress_rect.left(), progress_rect.top(), w, progress_rect.height())
        color = QColor(76, 175, 80) if progress == 100 else QColor(33, 150, 243)
        painter.setBrush(color)
        painter.drawRoundedRect(fill_rect, 4, 4)
        # Text
        painter.setPen(Qt.black)
        painter.drawText(progress_rect, Qt.AlignCenter, f"{progress}%")
        painter.restore()

    def createEditor(self, parent, option, index):
        spin = QSpinBox(parent)
        spin.setRange(0, 100)
        return spin

    def setEditorData(self, editor, index):
        value = index.model().data(index, Qt.EditRole)
        try:
            editor.setValue(int(value))
        except Exception:
            editor.setValue(0)

    def setModelData(self, editor, model, index):
        model.setData(index, editor.value(), Qt.EditRole)


class DataFrameModel(QtCore.QAbstractTableModel):
    def __init__(self, df: pd.DataFrame):
        super().__init__()
        self._df = df

    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self._df)

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self._df.columns)

    def data(self, index, role=Qt.DisplayRole):
        if not index.isValid():
            return None
        value = self._df.iat[index.row(), index.column()]
        col = self._df.columns[index.column()]

        if role in (Qt.DisplayRole, Qt.EditRole):
            if col in DATE_COLUMNS and pd.notnull(value):
                if role == Qt.DisplayRole:
                    return value.strftime('%Y-%m-%d') if hasattr(value, 'strftime') else str(value)
                return value
            return value
        return None

    def headerData(self, section, orientation, role=Qt.DisplayRole):
        if role != Qt.DisplayRole:
            return None
        if orientation == Qt.Horizontal:
            return str(self._df.columns[section])
        else:
            return str(section + 1)

    def flags(self, index):
        if not index.isValid():
            return Qt.ItemIsEnabled
        flags = Qt.ItemIsSelectable | Qt.ItemIsEnabled | Qt.ItemIsEditable
        return flags

    def setData(self, index, value, role=Qt.EditRole):
        if role != Qt.EditRole or not index.isValid():
            return False
        row, col = index.row(), index.column()
        column_name = self._df.columns[col]
        # Validation per column
        if column_name == 'ID':
            try:
                self._df.iat[row, col] = int(value)
            except Exception:
                return False
        elif column_name in DATE_COLUMNS:
            if isinstance(value, str):
                try:
                    value = datetime.strptime(value, '%Y-%m-%d').date()
                except Exception:
                    return False
            self._df.iat[row, col] = value
        elif column_name == 'Status':
            if value not in STATUS_OPTIONS:
                return False
            self._df.iat[row, col] = value
        elif column_name == 'Progress (%)':
            try:
                iv = int(value)
                if iv < 0 or iv > 100:
                    return False
                self._df.iat[row, col] = iv
            except Exception:
                return False
        else:
            self._df.iat[row, col] = value
        self.dataChanged.emit(index, index, [Qt.DisplayRole, Qt.EditRole])
        return True

    def insertRow(self, position: int, row_values=None):
        self.beginInsertRows(QModelIndex(), position, position)
        if row_values is None:
            next_id = (self._df['ID'].max() + 1) if 'ID' in self._df.columns and not self._df['ID'].isna().all() else 1
            row_values = [
                next_id,               # ID
                'General',             # Project
                '',                    # Task
                '',                    # Owner
                datetime.today().date(),  # Start
                datetime.today().date(),  # End
                'Not Started',         # Status
                0                      # Progress (%)
            ]
        new_row = pd.DataFrame([row_values], columns=self._df.columns)
        self._df = pd.concat([self._df.iloc[:position], new_row, self._df.iloc[position:]], ignore_index=True)
        self.endInsertRows()
        return True

    def removeRow(self, position: int):
        if position < 0 or position >= len(self._df):
            return False
        self.beginRemoveRows(QModelIndex(), position, position)
        self._df = self._df.drop(self._df.index[position]).reset_index(drop=True)
        self.endRemoveRows()
        return True

    def dataframe(self):
        return self._df

    def update_dataframe(self, new_df: pd.DataFrame):
        self.beginResetModel()
        self._df = new_df
        self.endResetModel()


class ReadOnlyDataFrameModel(QtCore.QAbstractTableModel):
    def __init__(self, df: pd.DataFrame):
        super().__init__()
        self._df = df

    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self._df)

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self._df.columns)

    def data(self, index, role=Qt.DisplayRole):
        if not index.isValid():
            return None
        value = self._df.iat[index.row(), index.column()]
        if role == Qt.DisplayRole:
            if isinstance(value, (pd.Timestamp,)):
                return value.strftime('%Y-%m-%d')
            return str(value) if value is not None else ''
        return None

    def headerData(self, section, orientation, role=Qt.DisplayRole):
        if role != Qt.DisplayRole:
            return None
        if orientation == Qt.Horizontal:
            return str(self._df.columns[section])
        return str(section + 1)

    def update_df(self, df: pd.DataFrame):
        self.beginResetModel()
        self._df = df
        self.endResetModel()


class DashboardWidget(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        v = QVBoxLayout(self)
        # Project selector (independent of Tasks tab)
        proj_row = QHBoxLayout()
        proj_row.addWidget(QLabel('Project:'))
        self.cmb_project = QComboBox()
        self.cmb_project.addItem('All Projects')
        proj_row.addWidget(self.cmb_project)
        proj_row.addStretch(1)
        v.addLayout(proj_row)
        # Filters row
        filter_row = QHBoxLayout()
        # Status multi-select via checkboxes
        filter_row.addWidget(QLabel('Status:'))
        self.status_checks = {}
        for s in STATUS_OPTIONS:
            cb = QtWidgets.QCheckBox(s)
            cb.setChecked(True)
            cb.stateChanged.connect(self.on_controls_changed)
            self.status_checks[s] = cb
            filter_row.addWidget(cb)
        # Member name filter
        filter_row.addSpacing(12)
        filter_row.addWidget(QLabel('Member contains:'))
        self.member_filter = QLineEdit()
        self.member_filter.setPlaceholderText('e.g., Alice')
        self.member_filter.textChanged.connect(self.on_controls_changed)
        filter_row.addWidget(self.member_filter)
        # Top-N control
        filter_row.addSpacing(12)
        filter_row.addWidget(QLabel('Top N:'))
        self.spin_topn = QSpinBox()
        self.spin_topn.setRange(3, 30)
        self.spin_topn.setValue(10)
        self.spin_topn.valueChanged.connect(self.on_controls_changed)
        filter_row.addWidget(self.spin_topn)
        filter_row.addStretch(1)
        v.addLayout(filter_row)
        # KPI labels
        kpi_layout = QHBoxLayout()
        self.lbl_total = QLabel()
        self.lbl_completed = QLabel()
        self.lbl_inprogress = QLabel()
        kpi_layout.addWidget(self.lbl_total)
        kpi_layout.addWidget(self.lbl_completed)
        kpi_layout.addWidget(self.lbl_inprogress)
        kpi_layout.addStretch(1)
        v.addLayout(kpi_layout)

        # Charts
        self.fig = Figure(figsize=(6, 3))
        self.canvas = FigureCanvas(self.fig)
        v.addWidget(self.canvas)

        # Subplots: left pie, right bar
        self.ax_pie = self.fig.add_subplot(1, 2, 1)
        self.ax_bar = self.fig.add_subplot(1, 2, 2)

    def update_dashboard(self, df: pd.DataFrame, assignments: dict):
        # Store dataset and rebuild project list once per update
        self._df = df.copy()
        self._assignments = assignments.copy() if isinstance(assignments, dict) else {}
        projects = sorted(set(self._df['Project'].dropna().astype(str).tolist())) if 'Project' in self._df.columns else []
        current = self.cmb_project.currentText()
        self.cmb_project.blockSignals(True)
        self.cmb_project.clear()
        self.cmb_project.addItem('All Projects')
        for p in projects:
            self.cmb_project.addItem(p)
        if current and current in ['All Projects'] + projects:
            self.cmb_project.setCurrentText(current)
        else:
            self.cmb_project.setCurrentIndex(0)
        self.cmb_project.blockSignals(False)
        # After updating inputs, refresh charts
        self.refresh_charts()

    def on_controls_changed(self, *args):
        self.refresh_charts()

    def refresh_charts(self):
        if not hasattr(self, '_df'):
            return
        df = self._df
        assignments = getattr(self, '_assignments', {})
        # Apply project filter
        sel = self.cmb_project.currentText()
        view_df = df if (sel == 'All Projects' or 'Project' not in df.columns) else df[df['Project'] == sel]
        # Apply status filter
        active_status = [s for s, cb in self.status_checks.items() if cb.isChecked()]
        if active_status:
            view_df = view_df[view_df['Status'].isin(active_status)]
        # Apply member text filter (owner or any assigned member contains substring)
        mem_txt = self.member_filter.text().strip().lower()
        if mem_txt:
            keep_idx = []
            for _, row in view_df.iterrows():
                owner = str(row['Owner']).lower() if pd.notnull(row['Owner']) else ''
                if mem_txt in owner:
                    keep_idx.append(True)
                    continue
                tid = int(row['ID']) if pd.notnull(row['ID']) else None
                found = False
                if tid is not None and tid in assignments:
                    for mem in assignments[tid]:
                        if mem_txt in str(mem).lower():
                            found = True
                            break
                keep_idx.append(found)
            view_df = view_df[pd.Series(keep_idx, index=view_df.index)]

        # KPIs
        total = len(view_df)
        completed = int((view_df['Status'] == 'Completed').sum()) if total else 0
        inprog = int((view_df['Status'] == 'In Progress').sum()) if total else 0
        self.lbl_total.setText(f"Total: {total}")
        self.lbl_completed.setText(f"Completed: {completed}")
        self.lbl_inprogress.setText(f"In Progress: {inprog}")

        # Pie: Status distribution (donut, counts + percent, explode small slices)
        self.ax_pie.clear()
        status_counts = view_df['Status'].value_counts().reindex(STATUS_OPTIONS, fill_value=0)
        if status_counts.sum() > 0:
            sizes = status_counts.values
            labels = [f"{name}\n{cnt} ({cnt*100.0/max(1,total):.0f}%)" for name, cnt in zip(status_counts.index, sizes)]
            # explode small slices (<8%)
            explode = [0.06 if (total and (cnt/total) < 0.08 and cnt > 0) else 0.02 if cnt > 0 else 0 for cnt in sizes]
            wedges, _ = self.ax_pie.pie(
                sizes,
                labels=labels,
                startangle=90,
                pctdistance=0.8,
                labeldistance=1.1,
                explode=explode,
                wedgeprops=dict(width=0.35, edgecolor='white')
            )
            # Optional: center text
            self.ax_pie.text(0, 0, f"{total}\nTasks", ha='center', va='center', fontsize=9)
        self.ax_pie.set_title('Tasks by Status')

        # Bar: Tasks per Member (Owner + Team), Top-N
        self.ax_bar.clear()
        counts = {}
        for _, row in view_df.iterrows():
            owner = str(row['Owner']) if pd.notnull(row['Owner']) and str(row['Owner']).strip() else 'Unassigned'
            counts[owner] = counts.get(owner, 0) + 1
            tid = int(row['ID']) if pd.notnull(row['ID']) else None
            if tid is not None and tid in assignments:
                for mem in assignments[tid]:
                    counts[mem] = counts.get(mem, 0) + 1
        if counts:
            topn = self.spin_topn.value()
            ser = pd.Series(counts).sort_values(ascending=False).head(topn)
            self.ax_bar.bar(ser.index, ser.values, color='#2196F3')
        self.ax_bar.set_title('Tasks per Member')
        for label in self.ax_bar.get_xticklabels():
            label.set_rotation(45)
            label.set_ha('right')
        self.fig.tight_layout()
        self.canvas.draw_idle()


class ProjectFilterProxyModel(QSortFilterProxyModel):
    def __init__(self, parent=None):
        super().__init__(parent)
        self._search = ''
        self._project = 'All Projects'

    def setSearch(self, text: str):
        self._search = text.strip().lower()
        self.invalidateFilter()

    def setProject(self, project: str):
        self._project = project
        self.invalidateFilter()

    def filterAcceptsRow(self, source_row, source_parent):
        model = self.sourceModel()
        if not hasattr(model, '_df'):
            return True
        df = model._df
        task = str(df.at[source_row, 'Task']) if 'Task' in df.columns else ''
        owner = str(df.at[source_row, 'Owner']) if 'Owner' in df.columns else ''
        project = str(df.at[source_row, 'Project']) if 'Project' in df.columns else 'General'
        # Search match
        if self._search:
            combined = f"{task} {owner}".lower()
            if self._search not in combined:
                return False
        # Project match
        if self._project and self._project != 'All Projects' and project != self._project:
            return False
        return True


class SubtaskFilterProxyModel(QSortFilterProxyModel):
    def __init__(self, parent=None):
        super().__init__(parent)
        self._task_id = None

    def setTaskId(self, task_id: int):
        self._task_id = int(task_id) if task_id is not None else None
        self.invalidateFilter()

    def filterAcceptsRow(self, source_row, source_parent):
        if self._task_id is None:
            return False
        model = self.sourceModel()
        if not hasattr(model, '_df'):
            return True
        df = model._df
        if 'TaskID' not in df.columns:
            return True
        try:
            val = df.at[source_row, 'TaskID']
            if pd.isna(val):
                return False
            return int(val) == int(self._task_id)
        except Exception:
            return False


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle('Project Management Dashboard')
        self.resize(1000, 600)

        self.df = load_tasks(EXCEL_FILE)
        self.model = DataFrameModel(self.df)
        self.demo_mode = False
        self._df_backup = None
        self.assignments = load_assignments(EXCEL_FILE)
        self.subtasks_df = load_subtasks(EXCEL_FILE)
        self.subassignments = load_subassignments(EXCEL_FILE)

        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)

        self.tabs = QTabWidget()
        root.addWidget(self.tabs)

        # Dashboard Tab
        self.dashboard = DashboardWidget()
        self.tabs.addTab(self.dashboard, 'Dashboard')

        # Tasks Tab
        tasks_tab = QWidget()
        tasks_layout = QVBoxLayout(tasks_tab)

        # Filter row
        filter_layout = QHBoxLayout()
        filter_layout.addWidget(QLabel('Search:'))
        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText('Filter by Task or Owner')
        filter_layout.addWidget(self.search_edit)
        filter_layout.addStretch(1)
        tasks_layout.addLayout(filter_layout)

        # Project-aware filter proxy (Task/Owner search + Project filter)
        self.proxy = ProjectFilterProxyModel(self)
        self.proxy.setSourceModel(self.model)

        self.table = QTableView()
        self.table.setModel(self.proxy)
        self.table.setAlternatingRowColors(True)
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.setItemDelegateForColumn(COLUMNS.index('Status'), StatusDelegate(self.table))
        self.table.setItemDelegateForColumn(COLUMNS.index('Progress (%)'), ProgressDelegate(self.table))
        # Hide ID in Tasks tab
        self.table.setColumnHidden(COLUMNS.index('ID'), True)
        tasks_layout.addWidget(self.table)

        # Team info row
        team_row = QHBoxLayout()
        self.lbl_team_title = QLabel('Team:')
        self.lbl_team_members = QLabel('-')
        self.btn_edit_team = QPushButton('Edit Team')
        team_row.addWidget(self.lbl_team_title)
        team_row.addWidget(self.lbl_team_members, 1)
        team_row.addStretch(1)
        team_row.addWidget(self.btn_edit_team)
        tasks_layout.addLayout(team_row)

        # Subtasks table
        sub_hdr = QHBoxLayout()
        sub_hdr.addWidget(QLabel('Subtasks'))
        sub_hdr.addSpacing(12)
        self.lbl_subtasks_context = QLabel('(no task selected)')
        sub_hdr.addWidget(self.lbl_subtasks_context, 1)
        sub_hdr.addStretch(1)
        tasks_layout.addLayout(sub_hdr)

        self.subtask_model = DataFrameModel(self.subtasks_df)
        self.subtask_proxy = SubtaskFilterProxyModel(self)
        self.subtask_proxy.setSourceModel(self.subtask_model)
        self.subtasks_table = QTableView()
        self.subtasks_table.setModel(self.subtask_proxy)
        self.subtasks_table.setAlternatingRowColors(True)
        self.subtasks_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        # Hide technical IDs
        self.subtasks_table.setColumnHidden(SUBTASK_COLUMNS.index('SubID'), True)
        self.subtasks_table.setColumnHidden(SUBTASK_COLUMNS.index('TaskID'), True)
        # Delegates
        self.subtasks_table.setItemDelegateForColumn(SUBTASK_COLUMNS.index('Status'), StatusDelegate(self.subtasks_table))
        self.subtasks_table.setItemDelegateForColumn(SUBTASK_COLUMNS.index('Progress (%)'), ProgressDelegate(self.subtasks_table))
        tasks_layout.addWidget(self.subtasks_table)
        # Update subteam label when user changes subtask selection
        self.subtasks_table.selectionModel().currentRowChanged.connect(self.on_subtask_selection_changed)

        # Subtask buttons and team label
        sub_btns = QHBoxLayout()
        self.btn_add_subtask = QPushButton('Add Subtask')
        self.btn_delete_subtask = QPushButton('Delete Subtask')
        self.btn_edit_subteam = QPushButton('Edit Subtask Team')
        sub_btns.addWidget(self.btn_add_subtask)
        sub_btns.addWidget(self.btn_delete_subtask)
        sub_btns.addStretch(1)
        sub_btns.addWidget(self.btn_edit_subteam)
        tasks_layout.addLayout(sub_btns)

        subteam_row = QHBoxLayout()
        subteam_row.addWidget(QLabel('Subtask Team:'))
        self.lbl_subteam = QLabel('-')
        subteam_row.addWidget(self.lbl_subteam, 1)
        tasks_layout.addLayout(subteam_row)

        # Buttons
        btn_layout = QHBoxLayout()
        self.btn_add = QPushButton('Add Task')
        self.btn_delete = QPushButton('Delete Selected')
        self.btn_save = QPushButton('Save to Excel')
        self.btn_open_excel = QPushButton('Open Excel')
        btn_layout.addWidget(self.btn_add)
        btn_layout.addWidget(self.btn_delete)
        btn_layout.addStretch(1)
        btn_layout.addWidget(self.btn_open_excel)
        btn_layout.addWidget(self.btn_save)
        tasks_layout.addLayout(btn_layout)

        # Project filter row below buttons
        proj_filter_layout = QHBoxLayout()
        proj_filter_layout.addWidget(QLabel('Project:'))
        self.project_combo = QComboBox()
        proj_filter_layout.addWidget(self.project_combo)
        proj_filter_layout.addStretch(1)
        tasks_layout.addLayout(proj_filter_layout)

        self.tabs.addTab(tasks_tab, 'Tasks')

        # Excel Preview Tab (read-only)
        excel_tab = QWidget()
        excel_layout = QVBoxLayout(excel_tab)
        actions_layout = QHBoxLayout()
        self.btn_refresh_preview = QPushButton('Refresh Preview')
        actions_layout.addWidget(self.btn_refresh_preview)
        actions_layout.addStretch(1)
        excel_layout.addLayout(actions_layout)

        # initial preview model
        preview_df = load_tasks(EXCEL_FILE)
        self.preview_model = ReadOnlyDataFrameModel(preview_df)
        self.excel_preview = QTableView()
        self.excel_preview.setModel(self.preview_model)
        self.excel_preview.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.excel_preview.setAlternatingRowColors(True)
        excel_layout.addWidget(self.excel_preview)
        self.tabs.addTab(excel_tab, 'Excel Preview')

        # ER (Admin) Tab
        er_tab = QWidget()
        er_layout = QVBoxLayout(er_tab)
        er_hdr = QHBoxLayout()
        er_hdr.addWidget(QLabel('ER View: Project → Task → Subtask'))
        er_hdr.addStretch(1)
        er_layout.addLayout(er_hdr)
        self.tree_er = QTreeWidget()
        self.tree_er.setHeaderLabels(['Name', 'Type', 'Owner', 'Team'])
        self.tree_er.header().setSectionResizeMode(QHeaderView.Stretch)
        er_layout.addWidget(self.tree_er)
        self.tabs.addTab(er_tab, 'ER')

        # Help & Demo Tab
        help_tab = QWidget()
        help_layout = QVBoxLayout(help_tab)
        self.help_text = QTextBrowser()
        self.help_text.setOpenExternalLinks(True)
        self.help_text.setHtml(
            """
            <h2>How to Use</h2>
            <ol>
              <li>Go to the <b>Tasks</b> tab to add or edit tasks. Use the <b>Status</b> dropdown and <b>Progress</b> bar.</li>
              <li>Click <b>Save to Excel</b> to persist changes to <code>tasks.xlsx</code>.</li>
              <li>Click <b>Open Excel</b> to open the file in Excel; save there and the app auto-refreshes.</li>
              <li>See charts in the <b>Dashboard</b> tab. They update automatically.</li>
              <li>Use <b>Excel Preview</b> to view the current Excel data inside the app (read-only).</li>
            </ol>
            <h3>Demo Mode</h3>
            <p>Use Demo Mode to learn the app without changing your real Excel file. In Demo Mode, saving is disabled and sample data is loaded in-memory.</p>
            """
        )
        demo_row = QHBoxLayout()
        self.btn_start_demo = QPushButton('Start Demo')
        self.btn_guided_tour = QPushButton('Guided Tour')
        self.btn_load_sample_excel = QPushButton('Load Sample to Excel')
        self.btn_exit_demo = QPushButton('Exit Demo')
        self.btn_exit_demo.setEnabled(False)
        demo_row.addWidget(self.btn_start_demo)
        demo_row.addWidget(self.btn_guided_tour)
        demo_row.addWidget(self.btn_load_sample_excel)
        demo_row.addWidget(self.btn_exit_demo)
        demo_row.addStretch(1)
        help_layout.addWidget(self.help_text)
        help_layout.addLayout(demo_row)
        self.tabs.addTab(help_tab, 'Help & Demo')

        # Connections
        self.btn_add.clicked.connect(self.on_add)
        self.btn_delete.clicked.connect(self.on_delete)
        self.btn_save.clicked.connect(self.on_save)
        self.btn_open_excel.clicked.connect(self.on_open_excel)
        self.search_edit.textChanged.connect(self.on_search)
        self.btn_refresh_preview.clicked.connect(self.refresh_preview)
        self.btn_start_demo.clicked.connect(self.start_demo)
        self.btn_guided_tour.clicked.connect(self.guided_tour)
        self.btn_load_sample_excel.clicked.connect(self.load_sample_to_excel)
        self.btn_exit_demo.clicked.connect(self.exit_demo)
        self.project_combo.currentTextChanged.connect(self.on_project_changed)
        self.btn_edit_team.clicked.connect(self.on_edit_team)
        self.btn_add_subtask.clicked.connect(self.on_add_subtask)
        self.btn_delete_subtask.clicked.connect(self.on_delete_subtask)
        self.btn_edit_subteam.clicked.connect(self.on_edit_subteam)
        # Dashboard project selector: refresh charts when changed
        self.dashboard.cmb_project.currentTextChanged.connect(lambda _:
            self.dashboard.update_dashboard(self.model.dataframe(), self.assignments)
        )

        # React to model changes to update dashboard
        self.model.dataChanged.connect(self.on_model_changed)
        self.model.rowsInserted.connect(self.on_model_changed)
        self.model.rowsRemoved.connect(self.on_model_changed)
        self.model.modelReset.connect(self.on_model_changed)

        # Initial update
        self.refresh_views()
        # Selection change updates team label
        self.table.selectionModel().currentRowChanged.connect(self.on_selection_changed)

        # Watch Excel file for external changes
        self._last_excel_mtime = os.path.getmtime(EXCEL_FILE) if os.path.exists(EXCEL_FILE) else 0
        self.file_watch_timer = QtCore.QTimer(self)
        self.file_watch_timer.setInterval(1500)
        self.file_watch_timer.timeout.connect(self.check_excel_update)
        self.file_watch_timer.start()

    def refresh_views(self):
        # Dashboard uses full dataset and filters internally by its own selector
        self.dashboard.update_dashboard(self.model.dataframe(), self.assignments)
        self.refresh_preview()
        self.refresh_project_combo()
        self.update_team_label()
        self.refresh_subtask_filter()
        self.refresh_er_view()

    def on_model_changed(self, *args):
        self.refresh_views()

    def on_search(self, text: str):
        self.proxy.setSearch(text)

    def on_project_changed(self, project: str):
        self.proxy.setProject(project)
        # Dashboard remains independent
        self.dashboard.update_dashboard(self.model.dataframe(), self.assignments)

    def on_add(self):
        pos = self.model.rowCount()
        self.model.insertRow(pos)
        # Scroll to the new row
        idx = self.model.index(pos, 0)
        proxy_idx = self.proxy.mapFromSource(idx)
        self.table.scrollTo(proxy_idx)
        self.table.setCurrentIndex(proxy_idx)
        # If a specific project is selected, set the Project for the new row
        current_project = self.project_combo.currentText() if hasattr(self, 'project_combo') else 'All Projects'
        if current_project and current_project != 'All Projects':
            proj_idx = self.model.index(pos, COLUMNS.index('Project'))
            self.model.setData(proj_idx, current_project, Qt.EditRole)

    def on_delete(self):
        idx = self.table.currentIndex()
        if not idx.isValid():
            QMessageBox.information(self, 'Delete', 'Select a row to delete.')
            return
        row = idx.row()
        confirm = QMessageBox.question(self, 'Delete', f'Delete row {row+1}?')
        if confirm == QMessageBox.Yes:
            # Map proxy to source row
            source_row = self.proxy.mapToSource(idx).row()
            self.model.removeRow(source_row)

    def on_save(self):
        try:
            if self.demo_mode:
                QMessageBox.information(self, 'Demo Mode', 'Save is disabled in Demo Mode.')
                return
            save_tasks(EXCEL_FILE, self.model.dataframe())
            save_assignments(EXCEL_FILE, self.assignments)
            save_subtasks(EXCEL_FILE, self.subtask_model.dataframe())
            save_subassignments(EXCEL_FILE, self.subassignments)
            QMessageBox.information(self, 'Saved', f'Saved to {EXCEL_FILE}')
        except Exception as e:
            QMessageBox.critical(self, 'Error', f'Failed to save: {e}')

    def on_open_excel(self):
        try:
            if os.path.exists(EXCEL_FILE):
                os.startfile(EXCEL_FILE)
            else:
                # Ensure file exists then open
                save_tasks(EXCEL_FILE, self.model.dataframe())
                os.startfile(EXCEL_FILE)
        except Exception as e:
            QMessageBox.critical(self, 'Error', f'Failed to open Excel: {e}')

    def check_excel_update(self):
        try:
            if not os.path.exists(EXCEL_FILE):
                return
            mtime = os.path.getmtime(EXCEL_FILE)
            if mtime > self._last_excel_mtime:
                # Attempt to reload; Excel may still be writing, so try/except
                try:
                    new_df = load_tasks(EXCEL_FILE)
                    new_assign = load_assignments(EXCEL_FILE)
                except Exception:
                    return
                self._last_excel_mtime = mtime
                if not self.demo_mode:
                    self.model.update_dataframe(new_df)
                    self.assignments = new_assign
                # Keep selection reasonable after reset
                if self.model.rowCount() > 0:
                    idx = self.model.index(0, 0)
                    proxy_idx = self.proxy.mapFromSource(idx)
                    self.table.setCurrentIndex(proxy_idx)
                self.refresh_preview()
                self.update_team_label()
                # Update dashboard with full dataset after external change
                self.dashboard.update_dashboard(self.model.dataframe(), self.assignments)
                # Reload subtasks and subassignments
                try:
                    self.subtasks_df = load_subtasks(EXCEL_FILE)
                    self.subtask_model.update_dataframe(self.subtasks_df)
                    self.subassignments = load_subassignments(EXCEL_FILE)
                    self.refresh_subtask_filter()
                    self.refresh_er_view()
                except Exception:
                    pass
        except Exception:
            pass

    def refresh_preview(self):
        try:
            df = load_tasks(EXCEL_FILE)
        except Exception:
            df = self.model.dataframe()
        self.preview_model.update_df(df)

    def current_view_dataframe(self) -> pd.DataFrame:
        # Build a DataFrame from rows accepted by proxy
        src_df = self.model.dataframe()
        rows = []
        for r in range(self.proxy.rowCount()):
            src_idx = self.proxy.mapToSource(self.proxy.index(r, 0))
            rows.append(src_idx.row())
        return src_df.iloc[rows] if rows else src_df.iloc[0:0]

    def refresh_project_combo(self):
        # Populate projects from source df
        df = self.model.dataframe()
        projects = sorted(set(df['Project'].dropna().astype(str).tolist())) if 'Project' in df.columns else []
        current = self.project_combo.currentText() if hasattr(self, 'project_combo') else 'All Projects'
        self.project_combo.blockSignals(True)
        self.project_combo.clear()
        self.project_combo.addItem('All Projects')
        for p in projects:
            self.project_combo.addItem(p)
        # Restore selection if present
        if current and current in ['All Projects'] + projects:
            self.project_combo.setCurrentText(current)
        else:
            self.project_combo.setCurrentIndex(0)
        self.project_combo.blockSignals(False)

    def start_demo(self):
        if self.demo_mode:
            return
        # Backup current df
        self._df_backup = self.model.dataframe().copy()
        # Create demo df
        demo = self.generate_sample_project_df()
        self.model.update_dataframe(demo)
        # Demo assignments: populate some team members
        self.assignments = self.demo_assignments()
        # Demo subtasks
        self.subtasks_df = self.generate_sample_subtasks_df()
        self.subtask_model.update_dataframe(self.subtasks_df)
        self.subassignments = self.demo_subassignments()
        self.demo_mode = True
        self.btn_save.setEnabled(False)
        self.btn_start_demo.setEnabled(False)
        self.btn_guided_tour.setEnabled(True)
        self.btn_load_sample_excel.setEnabled(True)
        self.btn_exit_demo.setEnabled(True)
        self.setWindowTitle('Project Management Dashboard (Demo Mode)')
        self.refresh_views()

    def exit_demo(self):
        if not self.demo_mode:
            return
        # Restore original df
        if self._df_backup is not None:
            self.model.update_dataframe(self._df_backup)
        # Reload assignments from file when exiting demo
        self.assignments = load_assignments(EXCEL_FILE)
        self.demo_mode = False
        self.btn_save.setEnabled(True)
        self.btn_start_demo.setEnabled(True)
        self.btn_guided_tour.setEnabled(True)
        self.btn_load_sample_excel.setEnabled(True)
        self.btn_exit_demo.setEnabled(False)
        self.setWindowTitle('Project Management Dashboard')
        self.refresh_views()

    def generate_sample_project_df(self) -> pd.DataFrame:
        base = datetime.today().date()
        def offset(days: int):
            return (base + timedelta(days=days))
        tasks = [
            # Website Redesign project
            (1, 'Website Redesign', 'Project Charter', 'Alice', offset(-30), offset(-28), 'Completed', 100),
            (2, 'Website Redesign', 'Stakeholder Register', 'Bob', offset(-28), offset(-25), 'Completed', 100),
            (3, 'Website Redesign', 'Requirements Gathering', 'Charlie', offset(-25), offset(-15), 'Completed', 100),
            (4, 'Website Redesign', 'Scope Definition', 'Alice', offset(-20), offset(-10), 'Completed', 100),
            (5, 'Website Redesign', 'High-level Design', 'Dana', offset(-10), offset(-5), 'Completed', 100),
            (6, 'Website Redesign', 'Detailed Design', 'Eve', offset(-5), offset(2), 'In Progress', 70),
            (7, 'Website Redesign', 'Backend Implementation', 'Frank', offset(0), offset(10), 'In Progress', 40),
            (8, 'Website Redesign', 'Frontend Implementation', 'Grace', offset(1), offset(12), 'In Progress', 35),
            (9, 'Website Redesign', 'Integration', 'Bob', offset(13), offset(18), 'Not Started', 0),
            (10, 'Website Redesign', 'Test Plan', 'Charlie', offset(7), offset(14), 'In Progress', 20),
            (11, 'Website Redesign', 'Test Execution', 'Eve', offset(15), offset(25), 'Not Started', 0),
            (12, 'Website Redesign', 'Bug Fixing', 'Frank', offset(18), offset(28), 'Not Started', 0),
            (13, 'Website Redesign', 'UAT', 'Alice', offset(26), offset(30), 'Not Started', 0),
            (14, 'Website Redesign', 'Deployment Prep', 'Grace', offset(28), offset(32), 'Not Started', 0),
            (15, 'Website Redesign', 'Go-Live', 'Bob', offset(33), offset(33), 'Not Started', 0),
            (16, 'Website Redesign', 'Project Closure', 'Charlie', offset(34), offset(36), 'Not Started', 0),
            # Mobile App project
            (17, 'Mobile App', 'Project Charter', 'Alice', offset(-20), offset(-18), 'Completed', 100),
            (18, 'Mobile App', 'Requirements', 'Bob', offset(-18), offset(-10), 'Completed', 100),
            (19, 'Mobile App', 'UI Design', 'Grace', offset(-9), offset(-2), 'In Progress', 60),
            (20, 'Mobile App', 'API Design', 'Frank', offset(-5), offset(3), 'In Progress', 45),
            (21, 'Mobile App', 'Implementation', 'Dana', offset(0), offset(15), 'Not Started', 0),
            (22, 'Mobile App', 'Testing', 'Eve', offset(16), offset(25), 'Not Started', 0),
        ]
        return pd.DataFrame(tasks, columns=COLUMNS)

    def guided_tour(self):
        # Ensure demo mode to avoid changing user's file
        if not self.demo_mode:
            self.start_demo()
        # Step 1: Show Tasks tab
        self.tabs.setCurrentIndex(self.tabs.indexOf(self.tabs.findChild(QWidget, None)))
        self.tabs.setCurrentIndex(1)  # 0 Dashboard, 1 Tasks
        QMessageBox.information(self, 'Tour', 'This is the Tasks tab. Select a Project and add a task with the Add Task button.')
        # Step 2: Add a task
        self.on_add()
        row = self.model.rowCount() - 1
        # Fill example values
        def set_cell(r, c_name, val):
            idx = self.model.index(r, COLUMNS.index(c_name))
            self.model.setData(idx, val, Qt.EditRole)
        set_cell(row, 'Project', 'Website Redesign')
        set_cell(row, 'Task', 'Documentation')
        set_cell(row, 'Owner', 'You')
        set_cell(row, 'Start', datetime.today().date())
        set_cell(row, 'End', datetime.today().date())
        set_cell(row, 'Status', 'In Progress')
        set_cell(row, 'Progress (%)', 10)
        QMessageBox.information(self, 'Tour', 'We added a task and set Owner, Status, Dates and Progress.')
        # Step 3: Update progress
        set_cell(row, 'Progress (%)', 60)
        set_cell(row, 'Status', 'Completed')
        QMessageBox.information(self, 'Tour', 'We updated the task to Completed with 60% then to 100% later.')
        set_cell(row, 'Progress (%)', 100)
        # Step 4: Dashboard
        self.tabs.setCurrentIndex(0)
        QMessageBox.information(self, 'Tour', 'Dashboard shows a pie of Statuses and bar of Tasks per Owner.')
        # Step 5: Excel
        self.tabs.setCurrentIndex(2)
        QMessageBox.information(self, 'Tour', 'Excel Preview shows the Excel data in-app. Use Open Excel to edit externally.')
        # Step 6: Saving note
        QMessageBox.information(self, 'Tour', 'In Demo Mode, Save is disabled. Exit Demo to save to tasks.xlsx from the Tasks tab.')

    def load_sample_to_excel(self):
        # Confirm overwrite
        reply = QMessageBox.question(self, 'Overwrite Excel?', 'This will overwrite tasks.xlsx with sample project data. Continue?', QMessageBox.Yes | QMessageBox.No)
        if reply != QMessageBox.Yes:
            return
        sample = self.generate_sample_project_df()
        try:
            save_tasks(EXCEL_FILE, sample)
            save_assignments(EXCEL_FILE, self.demo_assignments())
            save_subtasks(EXCEL_FILE, self.generate_sample_subtasks_df())
            save_subassignments(EXCEL_FILE, self.demo_subassignments())
            self._last_excel_mtime = os.path.getmtime(EXCEL_FILE)
            if not self.demo_mode:
                self.model.update_dataframe(sample.copy())
                self.assignments = self.demo_assignments()
                self.subtasks_df = self.generate_sample_subtasks_df()
                self.subtask_model.update_dataframe(self.subtasks_df)
                self.subassignments = self.demo_subassignments()
            self.refresh_preview()
            QMessageBox.information(self, 'Done', 'Sample data written to tasks.xlsx.')
        except Exception as e:
            QMessageBox.critical(self, 'Error', f'Failed to write sample: {e}')

    def demo_assignments(self) -> dict:
        # Provide a consistent demo mapping for Assignments sheet
        return {
            1: {'Bob', 'Charlie'},
            6: {'Dana'},
            7: {'Eve', 'Grace'},
            10: {'Frank'},
            19: {'Alice'},
        }

    def generate_sample_subtasks_df(self) -> pd.DataFrame:
        # Build a few example subtasks for demo
        rows = []
        # Find task IDs by name
        df = self.model.dataframe()
        def tid_of(task_name):
            m = df[df['Task'] == task_name]
            return int(m.iloc[0]['ID']) if not m.empty and pd.notnull(m.iloc[0]['ID']) else None
        sid = 1
        mapping = [
            ('Frontend Implementation', ['Navbar', 'Header', 'Footer']),
            ('UI Design', ['Color Palette', 'Typography', 'Icons'])
        ]
        for tname, subs in mapping:
            tid = tid_of(tname)
            if tid is None:
                continue
            for sub in subs:
                rows.append([sid, tid, sub, '', 'Not Started', 0])
                sid += 1
        return pd.DataFrame(rows, columns=SUBTASK_COLUMNS)

    def demo_subassignments(self) -> dict:
        # Example team per subtask id
        return {
            1: {'Grace'},
            2: {'Grace'},
            3: {'Grace'},
            4: {'Alice'},
        }

    def on_selection_changed(self, current, previous):
        self.update_team_label()
        self.refresh_subtask_filter()
        self.update_subteam_label()

    def update_team_label(self):
        idx = self.table.currentIndex()
        if not idx.isValid():
            self.lbl_team_members.setText('-')
            return
        source_idx = self.proxy.mapToSource(self.proxy.index(idx.row(), 0))
        tid = self.model.dataframe().iat[source_idx.row(), self.model.dataframe().columns.get_loc('ID')]
        members = sorted(self.assignments.get(int(tid), [])) if pd.notnull(tid) else []
        self.lbl_team_members.setText('; '.join(members) if members else '(none)')

    def refresh_subtask_filter(self):
        # Filter subtasks to selected TaskID
        idx = self.table.currentIndex()
        if not idx.isValid():
            self.subtask_proxy.setTaskId(None)
            self.lbl_subtasks_context.setText('(no task selected)')
            return
        source_idx = self.proxy.mapToSource(self.proxy.index(idx.row(), 0))
        df = self.model.dataframe()
        tid = df.iat[source_idx.row(), df.columns.get_loc('ID')]
        self.subtask_proxy.setTaskId(int(tid))
        # Update context label with Task and Project
        tname = str(df.iat[source_idx.row(), df.columns.get_loc('Task')]) if 'Task' in df.columns else ''
        proj = str(df.iat[source_idx.row(), df.columns.get_loc('Project')]) if 'Project' in df.columns else 'General'
        self.lbl_subtasks_context.setText(f"of Task: {tname} (Project: {proj}, ID: {int(tid)})")

    def on_add_subtask(self):
        # Add new subtask for selected task
        idx = self.table.currentIndex()
        if not idx.isValid():
            QMessageBox.information(self, 'Subtask', 'Select a task first.')
            return
        source_idx = self.proxy.mapToSource(self.proxy.index(idx.row(), 0))
        df = self.model.dataframe()
        tid = int(df.iat[source_idx.row(), df.columns.get_loc('ID')])
        sdf = self.subtask_model.dataframe()
        next_id = (sdf['SubID'].max() + 1) if ('SubID' in sdf.columns and not sdf['SubID'].isna().all()) else 1
        new_row = pd.DataFrame([[next_id, tid, '', '', 'Not Started', 0]], columns=SUBTASK_COLUMNS)
        self.subtask_model.update_dataframe(pd.concat([sdf, new_row], ignore_index=True))
        self.refresh_subtask_filter()
        # Select the newly added subtask row in the filtered view
        sdf2 = self.subtask_model.dataframe()
        # Find the row with new SubID and TaskID
        try:
            src_row = sdf2[(sdf2['SubID'] == next_id) & (sdf2['TaskID'] == tid)].index[0]
            src_index = self.subtask_model.index(src_row, 0)
            proxy_index = self.subtask_proxy.mapFromSource(src_index)
            if proxy_index.isValid():
                self.subtasks_table.scrollTo(proxy_index)
                self.subtasks_table.setCurrentIndex(proxy_index)
        except Exception:
            pass
        self.update_subteam_label()

    def on_delete_subtask(self):
        sidx = self.subtasks_table.currentIndex()
        if not sidx.isValid():
            QMessageBox.information(self, 'Subtask', 'Select a subtask row to delete.')
            return
        src = self.subtask_proxy.mapToSource(sidx)
        row = src.row()
        sdf = self.subtask_model.dataframe()
        sid = int(sdf.iat[row, sdf.columns.get_loc('SubID')])
        # remove subassignments for this subtask
        if sid in self.subassignments:
            del self.subassignments[sid]
        self.subtask_model.update_dataframe(sdf.drop(sdf.index[row]).reset_index(drop=True))
        self.refresh_subtask_filter()

    def on_edit_subteam(self):
        sidx = self.subtasks_table.currentIndex()
        if not sidx.isValid():
            QMessageBox.information(self, 'Subtask', 'Select a subtask row first.')
            return
        src = self.subtask_proxy.mapToSource(sidx)
        sdf = self.subtask_model.dataframe()
        sid = int(sdf.iat[src.row(), sdf.columns.get_loc('SubID')])
        owner = str(sdf.iat[src.row(), sdf.columns.get_loc('Owner')]) if 'Owner' in sdf.columns else ''
        # Project from selected task
        tid = int(sdf.iat[src.row(), sdf.columns.get_loc('TaskID')])
        df = self.model.dataframe()
        proj = df.loc[df['ID'] == tid, 'Project']
        project = str(proj.iloc[0]) if not proj.empty else 'General'
        current_members = set(self.subassignments.get(sid, set()))
        dlg = TeamDialog(self.known_members(), current_members, project, owner, self)
        if dlg.exec_() == QDialog.Accepted:
            self.subassignments[sid] = set(dlg.selected_members())
            self.update_subteam_label()
            self.dashboard.update_dashboard(self.model.dataframe(), self.assignments)
            self.refresh_er_view()

    def update_subteam_label(self):
        sidx = self.subtasks_table.currentIndex()
        if not sidx.isValid():
            self.lbl_subteam.setText('-')
            return
        src = self.subtask_proxy.mapToSource(sidx)
        sdf = self.subtask_model.dataframe()
        sid = int(sdf.iat[src.row(), sdf.columns.get_loc('SubID')])
        members = sorted(self.subassignments.get(sid, []))
        self.lbl_subteam.setText('; '.join(members) if members else '(none)')

    def on_subtask_selection_changed(self, current, previous):
        self.update_subteam_label()

    def known_members(self) -> list:
        # From owners and existing assignments
        names = set()
        owners = self.model.dataframe()['Owner'].dropna().astype(str).str.strip()
        names.update({n for n in owners if n})
        # Subtask owners
        try:
            sub_owners = self.subtask_model.dataframe()['Owner'].dropna().astype(str).str.strip()
            names.update({n for n in sub_owners if n})
        except Exception:
            pass
        for mems in self.assignments.values():
            for m in mems:
                if m:
                    names.add(m)
        # Include subassignment members
        for mems in getattr(self, 'subassignments', {}).values():
            for m in mems:
                if m:
                    names.add(m)
        return sorted(names)

    def on_edit_team(self):
        idx = self.table.currentIndex()
        if not idx.isValid():
            QMessageBox.information(self, 'Team', 'Select a task row first.')
            return
        source_idx = self.proxy.mapToSource(self.proxy.index(idx.row(), 0))
        df = self.model.dataframe()
        tid = int(df.iat[source_idx.row(), df.columns.get_loc('ID')])
        project = str(df.iat[source_idx.row(), df.columns.get_loc('Project')]) if 'Project' in df.columns else 'General'
        owner = str(df.iat[source_idx.row(), df.columns.get_loc('Owner')]) if 'Owner' in df.columns else ''
        current_members = set(self.assignments.get(tid, set()))

        dlg = TeamDialog(self.known_members(), current_members, project, owner, self)
        if dlg.exec_() == QDialog.Accepted:
            self.assignments[tid] = set(dlg.selected_members())
            self.update_team_label()
            # Update dashboard with new assignments
            self.dashboard.update_dashboard(self.model.dataframe(), self.assignments)
            self.refresh_er_view()

    def refresh_er_view(self):
        # Build hierarchical tree: Project -> Task -> Subtask with owners and teams
        if not hasattr(self, 'tree_er'):
            return
        self.tree_er.clear()
        df = self.model.dataframe()
        sdf = self.subtask_model.dataframe() if hasattr(self, 'subtask_model') else pd.DataFrame(columns=SUBTASK_COLUMNS)
        # List projects
        projects = sorted(df['Project'].dropna().astype(str).unique().tolist()) if 'Project' in df.columns else []
        for project in projects:
            proj_item = QTreeWidgetItem([project, 'Project', '', ''])
            self.tree_er.addTopLevelItem(proj_item)
            df_proj = df[df['Project'] == project]
            for _, row in df_proj.iterrows():
                tid = int(row['ID']) if pd.notnull(row['ID']) else None
                task_name = str(row['Task']) if pd.notnull(row['Task']) else ''
                owner = str(row['Owner']) if pd.notnull(row['Owner']) else ''
                team = ', '.join(sorted(self.assignments.get(tid, []))) if (tid is not None and tid in self.assignments) else ''
                task_item = QTreeWidgetItem([task_name, 'Task', owner, team])
                proj_item.addChild(task_item)
                # Subtasks
                if tid is not None and not sdf.empty:
                    srows = sdf[sdf['TaskID'] == tid]
                    for __, s in srows.iterrows():
                        sname = str(s['Subtask']) if pd.notnull(s['Subtask']) else ''
                        sowner = str(s['Owner']) if pd.notnull(s['Owner']) else ''
                        sid = int(s['SubID']) if pd.notnull(s['SubID']) else None
                        steam = ', '.join(sorted(self.subassignments.get(sid, []))) if (sid is not None and sid in self.subassignments) else ''
                        sub_item = QTreeWidgetItem([sname, 'Subtask', sowner, steam])
                        task_item.addChild(sub_item)
        self.tree_er.expandAll()


class TeamDialog(QDialog):
    def __init__(self, all_members: list, selected: set, project: str, owner: str, parent=None):
        super().__init__(parent)
        self.setWindowTitle('Edit Team')
        v = QVBoxLayout(self)
        # Header: project and owner role
        hdr = QHBoxLayout()
        hdr.addWidget(QLabel(f'Project: {project}'))
        role_txt = f'Owner: {owner}' if owner else 'Owner: (none)'
        hdr.addWidget(QLabel(role_txt))
        hdr.addStretch(1)
        v.addLayout(hdr)
        self.list = QListWidget()
        # Allow typing new names as well by a small input row
        for name in all_members:
            item = QListWidgetItem(name)
            item.setFlags(item.flags() | Qt.ItemIsUserCheckable)
            item.setCheckState(Qt.Checked if name in selected else Qt.Unchecked)
            self.list.addItem(item)
        v.addWidget(self.list)

        # Button box with Add text and OK/Cancel
        self.new_member_edit = QLineEdit()
        self.new_member_edit.setPlaceholderText('Add team member and press Enter')
        v.addWidget(self.new_member_edit)
        self.new_member_edit.returnPressed.connect(self.add_new_member)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        v.addWidget(buttons)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)

    def add_new_member(self):
        name = self.new_member_edit.text().strip()
        if not name:
            return
        # Add new item checked
        item = QListWidgetItem(name)
        item.setFlags(item.flags() | Qt.ItemIsUserCheckable)
        item.setCheckState(Qt.Checked)
        self.list.addItem(item)
        self.new_member_edit.clear()

    def selected_members(self) -> list:
        out = []
        for i in range(self.list.count()):
            it = self.list.item(i)
            if it.checkState() == Qt.Checked:
                out.append(it.text())
        return out


def main():
    # High DPI attributes must be set before QApplication is created
    QtCore.QCoreApplication.setAttribute(Qt.AA_EnableHighDpiScaling)
    QtCore.QCoreApplication.setAttribute(Qt.AA_UseHighDpiPixmaps)
    app = QApplication(sys.argv)
    w = MainWindow()
    w.show()
    sys.exit(app.exec_())


if __name__ == '__main__':
    main()
