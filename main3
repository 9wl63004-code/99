import copy
import json
import os
import sys
import uuid
from datetime import date, datetime, timedelta
from pathlib import Path

from PySide6.QtCore import Qt, QDate, QRectF, QPointF, Signal
from PySide6.QtGui import (
    QColor, QFont, QFontMetrics, QPainter, QPen, QBrush, QPolygonF,
    QPainterPath,
)
from PySide6.QtWidgets import (
    QApplication, QCheckBox as QtCheckBox, QComboBox, QDateEdit, QDialog,
    QDialogButtonBox, QFileDialog, QFormLayout, QHBoxLayout,
    QHeaderView, QLabel, QLineEdit, QMainWindow, QMessageBox,
    QPushButton, QPlainTextEdit, QScrollArea, QSpinBox,
    QTableWidget, QTableWidgetItem, QToolTip, QVBoxLayout,
    QWidget, QSplitter, QColorDialog, QStyle, QStyleOptionButton,
)
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font as ExcelFont, PatternFill
from openpyxl.utils import get_column_letter


APP_DIR = Path(__file__).resolve().parent
DATA_FILE = APP_DIR / "work_progress.json"
FONT_FAMILY = "Microsoft JhengHei"

TASK_COLORS = [
    "#4FC178", "#F4A623", "#5986E8", "#D96C75",
    "#36AFC0", "#A66CC2", "#D98246", "#5D9C85",
]
PROJECT_COLORS = [
    "#E9EFF7", "#EDF4F1", "#F4F0E9",
    "#F1EDF5", "#EDF2F5", "#F6EFEF",
]
EXPANSION_COLORS = [
    "#DCEBFA", "#E6F0D8", "#FFF0CB",
    "#EADFF4", "#D9EFF1", "#F4DEDE",
]

# 狀態篩選選單的「全部」與甘特圖勾選按鈕是不同功能。
STATUS_FILTERS = [
    "全部", "已完成", "進行中", "規劃中", "未設定", "預計規劃",
]

DEFAULT_GANTT_STYLES = {
    "planned": {
        "color": "#D62828", "alpha": 220, "width": 2,
        "show": True, "show_bar": True,
    },
    "ongoing": {
        "color": "#248A54", "alpha": 210, "width": 2,
        "show": True, "show_bar": True,
    },
    "today": {
        "color": "#4691D2", "alpha": 150, "width": 2,
        "show": True,
    },
}

DEFAULT_LABEL_OPTIONS = {
    "show_status": True,
    "show_progress": True,
    "show_task_count": True,
    "show_duration": True,
}


class QCheckBox(QtCheckBox):
    """全程式使用一致的粗體勾選符號。"""

    def paintEvent(self, event):
        super().paintEvent(event)
        if not self.isChecked():
            return

        option = QStyleOptionButton()
        self.initStyleOption(option)
        rect = self.style().subElementRect(
            QStyle.SE_CheckBoxIndicator,
            option,
            self,
        )
        if rect.isNull():
            return

        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        pen = QPen(QColor("#FFFFFF"), 2.8)
        pen.setCapStyle(Qt.RoundCap)
        pen.setJoinStyle(Qt.RoundJoin)
        painter.setPen(pen)

        path = QPainterPath()
        path.moveTo(rect.left() + rect.width() * 0.22,
                    rect.top() + rect.height() * 0.52)
        path.lineTo(rect.left() + rect.width() * 0.43,
                    rect.top() + rect.height() * 0.72)
        path.lineTo(rect.left() + rect.width() * 0.80,
                    rect.top() + rect.height() * 0.28)
        painter.drawPath(path)
        painter.end()


def new_id():
    return str(uuid.uuid4())


def parse_date(value):
    if not value:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d"):
        try:
            return datetime.strptime(str(value).strip(), fmt).date()
        except ValueError:
            pass
    return None


def add_months(value, months):
    index = value.year * 12 + value.month - 1 + months
    year, month = divmod(index, 12)
    return date(year, month + 1, 1)


def ensure_shape(data):
    data.setdefault("settings", {})
    data.setdefault("holidays", [])
    data.setdefault("projects", [])

    settings = data["settings"]
    settings.setdefault("exclude_weekends", False)
    settings.setdefault("exclude_holidays", False)

    styles = settings.setdefault("gantt_styles", {})
    for key, defaults in DEFAULT_GANTT_STYLES.items():
        current = styles.setdefault(key, {})
        for name, value in defaults.items():
            current.setdefault(name, value)
    styles.pop("notes", None)

    labels = settings.setdefault("gantt_labels", {})
    for name, value in DEFAULT_LABEL_OPTIONS.items():
        labels.setdefault(name, value)

    for project in data["projects"]:
        project.setdefault("id", new_id())
        project.setdefault("name", "")
        project.setdefault("planned", False)
        project.setdefault("show_in_gantt", True)
        project.setdefault("notes", "")
        project.setdefault("tasks", [])
        for task in project["tasks"]:
            task.setdefault("id", new_id())
            task.setdefault("name", "")
            task.setdefault("start", "")
            task.setdefault("end", "")
            task.setdefault("progress", 0)
            task.setdefault("planned", False)
            task.setdefault("show_in_gantt", True)
            task.setdefault("notes", "")


def sample_data():
    today = date.today()
    return {
        "settings": {
            "exclude_weekends": False,
            "exclude_holidays": False,
            "gantt_styles": copy.deepcopy(DEFAULT_GANTT_STYLES),
            "gantt_labels": copy.deepcopy(DEFAULT_LABEL_OPTIONS),
        },
        "holidays": [],
        "projects": [{
            "id": new_id(),
            "name": "範例項目",
            "planned": False,
            "show_in_gantt": True,
            "notes": "",
            "tasks": [{
                "id": new_id(),
                "name": "範例細項",
                "start": today.isoformat(),
                "end": (today + timedelta(days=7)).isoformat(),
                "progress": 50,
                "planned": False,
                "show_in_gantt": True,
                "notes": "範例備註",
            }],
        }],
    }


class DataStore:
    def __init__(self):
        self.data = {}
        self.load()

    def load(self):
        if not DATA_FILE.exists():
            self.data = sample_data()
            self.save()
            return
        try:
            with DATA_FILE.open("r", encoding="utf-8-sig") as file:
                self.data = json.load(file)
            if not isinstance(self.data, dict):
                raise ValueError("資料檔案格式錯誤")
            ensure_shape(self.data)
        except (OSError, ValueError, json.JSONDecodeError) as error:
            QMessageBox.warning(
                None,
                "資料讀取失敗",
                f"無法讀取資料，將建立範例資料。\n\n{error}",
            )
            self.data = sample_data()
            self.save()

    def save(self):
        ensure_shape(self.data)
        temp = DATA_FILE.with_suffix(".tmp")
        with temp.open("w", encoding="utf-8") as file:
            json.dump(self.data, file, ensure_ascii=False, indent=2)
        os.replace(temp, DATA_FILE)

    def project(self, project_id):
        return next(
            (project for project in self.data["projects"]
             if project["id"] == project_id),
            None,
        )

    def task(self, task_id):
        for project in self.data["projects"]:
            for task in project["tasks"]:
                if task["id"] == task_id:
                    return project, task
        return None, None


def project_dates(project):
    starts, ends = [], []
    for task in project.get("tasks", []):
        start = parse_date(task.get("start"))
        end = parse_date(task.get("end"))
        if start:
            starts.append(start)
        if end:
            ends.append(end)
    return min(starts) if starts else None, max(ends) if ends else None


def task_range(task):
    start = parse_date(task.get("start"))
    end = parse_date(task.get("end"))
    if not start:
        return None, None
    return start, end or max(start, date.today())


def project_range(project, tasks=None):
    tasks = project.get("tasks", []) if tasks is None else tasks
    ranges = [task_range(task) for task in tasks]
    ranges = [(start, end) for start, end in ranges if start and end]
    if not ranges:
        return None, None
    return min(start for start, _ in ranges), max(end for _, end in ranges)


def average_progress(project):
    tasks = project.get("tasks", [])
    if not tasks:
        return None
    return sum(
        max(0, min(100, int(task.get("progress", 0))))
        for task in tasks
    ) / len(tasks)


def progress_label(value):
    return "未設定" if value is None else f"{round(value)}%"


def record_status(record, is_project):
    if record.get("planned"):
        return "預計規劃"
    value = (
        average_progress(record)
        if is_project
        else int(record.get("progress", 0))
    )
    if value is None:
        return "未設定"
    if value >= 100:
        return "已完成"
    return "規劃中" if value <= 0 else "進行中"


def duration_text(start_value, end_value, settings, holidays):
    start = parse_date(start_value)
    end = parse_date(end_value)
    if not start or not end or end < start:
        return "待定"

    exclude_weekends = settings.get("exclude_weekends", False)
    exclude_holidays = settings.get("exclude_holidays", False)
    if not exclude_weekends and not exclude_holidays:
        return f"{(end - start).days + 1} 日曆天"

    holiday_dates = {
        holiday.get("date", "")
        for holiday in holidays
    }
    count = 0
    current = start
    while current <= end:
        if exclude_weekends and current.weekday() >= 5:
            current += timedelta(days=1)
            continue
        if exclude_holidays and current.isoformat() in holiday_dates:
            current += timedelta(days=1)
            continue
        count += 1
        current += timedelta(days=1)
    return f"{count} 工作日"


def record_duration(record, is_project, settings, holidays):
    if is_project:
        start, end = project_dates(record)
        return duration_text(
            start.isoformat() if start else "",
            end.isoformat() if end else "",
            settings,
            holidays,
        )
    return duration_text(
        record.get("start", ""),
        record.get("end", ""),
        settings,
        holidays,
    )


def project_completion_count(project):
    tasks = project.get("tasks", [])
    done = sum(
        1 for task in tasks
        if not task.get("planned")
        and int(task.get("progress", 0)) >= 100
    )
    return done, len(tasks)


def draw_triangle(painter, x, y, expanded):
    painter.save()
    painter.setRenderHint(QPainter.Antialiasing)
    painter.setPen(Qt.NoPen)
    painter.setBrush(QColor("#248A54"))
    points = (
        [QPointF(x - 4.5, y - 2), QPointF(x + 4.5, y - 2),
         QPointF(x, y + 4)]
        if expanded else
        [QPointF(x - 2, y - 4.5), QPointF(x - 2, y + 4.5),
         QPointF(x + 4, y)]
    )
    painter.drawPolygon(QPolygonF(points))
    painter.restore()


class TriangleButton(QPushButton):
    def __init__(self, expanded=False, parent=None):
        super().__init__(parent)
        self.expanded = expanded
        self.setFixedSize(24, 24)
        self.setCursor(Qt.PointingHandCursor)
        self.setStyleSheet(
            "QPushButton{border:0;background:transparent;padding:0}"
            "QPushButton:hover{background:#E4F0E8;border-radius:4px}"
        )

    def set_expanded(self, expanded):
        self.expanded = expanded
        self.update()

    def paintEvent(self, event):
        super().paintEvent(event)
        painter = QPainter(self)
        draw_triangle(
            painter,
            self.width() / 2,
            self.height() / 2,
            self.expanded,
        )
        painter.end()


class RecordDialog(QDialog):
    def __init__(self, record=None, is_project=False, parent=None):
        super().__init__(parent)
        self.original = dict(record or {})
        self.is_project = is_project
        label = "項目" if is_project else "細項"
        self.setWindowTitle(("編輯" if record else "新增") + label)
        self.resize(520, 430)

        root = QVBoxLayout(self)
        form = QFormLayout()
        self.name = QLineEdit(self.original.get("name", ""))
        self.name.setFont(QFont(FONT_FAMILY, 9))
        self.planned = QCheckBox("預計規劃")
        self.planned.setChecked(bool(self.original.get("planned", False)))
        form.addRow(f"{label}名稱：", self.name)
        form.addRow("預計規劃：", self.planned)

        if is_project:
            start, end = project_dates(self.original)
            form.addRow(
                "最早細項開始：",
                QLabel(start.isoformat() if start else "未設定"),
            )
            form.addRow(
                "最晚細項結束：",
                QLabel(end.isoformat() if end else "未設定"),
            )
        else:
            self.start = self.make_date_edit(
                self.original.get("start", "")
            )
            self.end = self.make_date_edit(
                self.original.get("end", "")
            )
            form.addRow("開始日期：", self.start)
            form.addRow("結束日期：", self.end)
            self.progress = QSpinBox()
            self.progress.setRange(0, 100)
            self.progress.setSuffix("%")
            self.progress.setValue(
                int(self.original.get("progress", 0))
            )
            form.addRow("完成度：", self.progress)

        self.notes = QPlainTextEdit(
            self.original.get("notes", "")
        )
        self.notes.setMinimumHeight(100)
        form.addRow("備註：", self.notes)
        root.addLayout(form)

        buttons = QDialogButtonBox(
            QDialogButtonBox.Ok | QDialogButtonBox.Cancel
        )
        buttons.accepted.connect(self.validate)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

    @staticmethod
    def make_date_edit(value):
        row = QWidget()
        layout = QHBoxLayout(row)
        layout.setContentsMargins(0, 0, 0, 0)
        enabled = QCheckBox("設定")
        editor = QDateEdit()
        editor.setCalendarPopup(True)
        editor.setDisplayFormat("yyyy-MM-dd")
        editor.setMinimumDate(QDate(1900, 1, 1))
        editor.setMaximumDate(QDate(2100, 12, 31))
        parsed = parse_date(value)
        enabled.setChecked(bool(parsed))
        editor.setDate(
            QDate(parsed.year, parsed.month, parsed.day)
            if parsed else QDate.currentDate()
        )
        editor.setEnabled(bool(parsed))
        enabled.toggled.connect(editor.setEnabled)
        layout.addWidget(enabled)
        layout.addWidget(editor)
        row.enabled_checkbox = enabled
        row.date_editor = editor
        return row

    @staticmethod
    def date_value(row):
        if not row.enabled_checkbox.isChecked():
            return ""
        qdate = row.date_editor.date()
        return date(qdate.year(), qdate.month(), qdate.day()).isoformat()

    def validate(self):
        if not self.name.text().strip():
            QMessageBox.warning(self, "資料不完整", "請輸入名稱。")
            return
        if not self.is_project:
            start = self.date_value(self.start)
            end = self.date_value(self.end)
            if end and not start:
                QMessageBox.warning(
                    self, "日期錯誤", "請先設定開始日期。"
                )
                return
            if start and end and parse_date(end) < parse_date(start):
                QMessageBox.warning(
                    self, "日期錯誤", "結束日期不可早於開始日期。"
                )
                return
        self.accept()

    def result(self):
        result = dict(self.original)
        result.update({
            "id": self.original.get("id", new_id()),
            "name": self.name.text().strip(),
            "planned": self.planned.isChecked(),
            "notes": self.notes.toPlainText().strip(),
        })
        if self.is_project:
            result.setdefault("tasks", [])
            result.setdefault("show_in_gantt", True)
        else:
            result.update({
                "start": self.date_value(self.start),
                "end": self.date_value(self.end),
                "progress": self.progress.value(),
                "show_in_gantt": self.original.get(
                    "show_in_gantt", True
                ),
            })
        return result


class HolidayDialog(QDialog):
    def __init__(self, holidays, parent=None):
        super().__init__(parent)
        self.holidays = copy.deepcopy(holidays)
        self.setWindowTitle("節日管理")
        self.resize(540, 420)
        root = QVBoxLayout(self)
        actions = QHBoxLayout()
        add = QPushButton("新增")
        remove = QPushButton("刪除選取")
        imp = QPushButton("匯入 Excel")
        template = QPushButton("匯出範本")
        for button in (add, remove, imp, template):
            actions.addWidget(button)
        root.addLayout(actions)

        self.table = QTableWidget(0, 2)
        self.table.setHorizontalHeaderLabels([
            "日期（YYYY-MM-DD）", "節日名稱",
        ])
        self.table.setColumnWidth(0, 165)
        self.table.horizontalHeader().setSectionResizeMode(
            0, QHeaderView.Fixed
        )
        self.table.horizontalHeader().setSectionResizeMode(
            1, QHeaderView.Stretch
        )
        self.table.horizontalHeader().setDefaultAlignment(Qt.AlignCenter)
        self.table.verticalHeader().setDefaultSectionSize(30)
        root.addWidget(self.table, 1)

        buttons = QDialogButtonBox(
            QDialogButtonBox.Save | QDialogButtonBox.Cancel
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)
        add.clicked.connect(self.add_row)
        remove.clicked.connect(self.remove_row)
        imp.clicked.connect(self.import_excel)
        template.clicked.connect(self.export_template)
        self.load_rows()

    def load_rows(self):
        self.table.setRowCount(0)
        for item in self.holidays:
            self.add_row(item.get("date", ""), item.get("name", ""))

    def add_row(self, day="", name=""):
        row = self.table.rowCount()
        self.table.insertRow(row)
        for col, value in enumerate((day, name)):
            item = QTableWidgetItem(str(value))
            item.setTextAlignment(Qt.AlignCenter)
            self.table.setItem(row, col, item)

    def remove_row(self):
        if self.table.currentRow() >= 0:
            self.table.removeRow(self.table.currentRow())

    def import_excel(self):
        filename, _ = QFileDialog.getOpenFileName(
            self, "匯入節日 Excel", "", "Excel (*.xlsx)"
        )
        if not filename:
            return
        try:
            sheet = load_workbook(filename, data_only=True).active
            imported = []
            for row in sheet.iter_rows(min_row=2, values_only=True):
                if not row or not row[0]:
                    continue
                value = (
                    row[0].date()
                    if isinstance(row[0], datetime)
                    else row[0]
                )
                parsed = parse_date(value)
                if parsed:
                    imported.append({
                        "date": parsed.isoformat(),
                        "name": str(row[1] or ""),
                    })
            if imported:
                self.holidays.extend(imported)
                self.load_rows()
            else:
                QMessageBox.information(
                    self, "沒有資料", "沒有找到有效節日日期。"
                )
        except Exception as error:
            QMessageBox.critical(self, "匯入失敗", str(error))

    def export_template(self):
        filename, _ = QFileDialog.getSaveFileName(
            self, "匯出節日範本", "節日範本.xlsx", "Excel (*.xlsx)"
        )
        if not filename:
            return
        if not filename.lower().endswith(".xlsx"):
            filename += ".xlsx"
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "節日"
        sheet.append(["日期", "節日名稱"])
        sheet.append(["2026-01-01", "元旦"])
        sheet.column_dimensions["A"].width = 20
        sheet.column_dimensions["B"].width = 28
        try:
            workbook.save(filename)
            QMessageBox.information(
                self, "完成", f"範本已儲存：\n{filename}"
            )
        except Exception as error:
            QMessageBox.critical(self, "匯出失敗", str(error))

    def result(self):
        result = []
        for row in range(self.table.rowCount()):
            day_item = self.table.item(row, 0)
            name_item = self.table.item(row, 1)
            parsed = parse_date(
                day_item.text() if day_item else ""
            )
            if parsed:
                result.append({
                    "date": parsed.isoformat(),
                    "name": name_item.text().strip() if name_item else "",
                })
        return sorted(result, key=lambda item: item["date"])


class SearchDialog(QDialog):
    def __init__(self, projects, parent=None):
        super().__init__(parent)
        self.projects = projects
        self.results = []
        self.setWindowTitle("搜尋項目與細項")
        self.resize(820, 500)
        root = QVBoxLayout(self)

        line = QHBoxLayout()
        line.addWidget(QLabel("搜尋名稱或備註："))
        self.query = QLineEdit()
        self.query.setPlaceholderText("輸入關鍵字")
        self.query.setAlignment(Qt.AlignCenter)
        line.addWidget(self.query, 1)
        root.addLayout(line)

        self.count_label = QLabel("輸入關鍵字以搜尋")
        root.addWidget(self.count_label)
        self.table = QTableWidget(0, 4)
        self.table.setHorizontalHeaderLabels([
            "位置", "類型", "名稱", "符合內容",
        ])
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        self.table.setSelectionMode(QTableWidget.SingleSelection)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.verticalHeader().setVisible(False)
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.Stretch)
        header.setSectionResizeMode(3, QHeaderView.Stretch)
        header.setDefaultAlignment(Qt.AlignCenter)
        root.addWidget(self.table, 1)

        buttons = QDialogButtonBox()
        go = buttons.addButton(
            "移至選取資料", QDialogButtonBox.AcceptRole
        )
        close = buttons.addButton(
            "關閉", QDialogButtonBox.RejectRole
        )
        go.clicked.connect(self.accept)
        close.clicked.connect(self.reject)
        self.table.cellDoubleClicked.connect(
            lambda _row, _column: self.accept()
        )
        root.addWidget(buttons)
        self.query.textChanged.connect(self.search)
        self.search("")

    def search(self, text):
        key = text.strip().casefold()
        self.results = []
        self.table.setRowCount(0)
        if not key:
            self.count_label.setText("輸入關鍵字以搜尋")
            return

        for p_index, project in enumerate(self.projects, 1):
            self.add_match(
                key, project, "project", str(p_index),
                project.get("name", ""), project.get("notes", ""),
            )
            for t_index, task in enumerate(project["tasks"], 1):
                self.add_match(
                    key, task, "task", f"{p_index}-{t_index}",
                    task.get("name", ""), task.get("notes", ""),
                    project["id"],
                )

        self.table.setRowCount(len(self.results))
        for row, result in enumerate(self.results):
            values = [
                result["location"],
                "項目" if result["kind"] == "project" else "細項",
                result["name"],
                result["matched"],
            ]
            for column, value in enumerate(values):
                item = QTableWidgetItem(str(value))
                item.setData(Qt.UserRole, result)
                self.table.setItem(row, column, item)

        self.count_label.setText(
            f"找到 {len(self.results)} 筆符合資料"
        )
        if self.results:
            self.table.selectRow(0)

    def add_match(
        self, key, record, kind, location, name, notes,
        project_id=None,
    ):
        matched = []
        if key in str(name).casefold():
            matched.append(f"名稱：{name}")
        if key in str(notes).casefold():
            matched.append(f"備註：{notes}")
        if matched:
            self.results.append({
                "kind": kind,
                "id": record["id"],
                "project_id": project_id,
                "location": location,
                "name": name,
                "matched": "；".join(matched),
            })

    def selected_result(self):
        row = self.table.currentRow()
        return self.results[row] if 0 <= row < len(self.results) else None
class HintSettingsDialog(QDialog):
    TITLES = {
        "planned": "預計規劃",
        "ongoing": "進行中",
        "today": "當天日期",
    }

    def __init__(self, styles, labels, parent=None):
        super().__init__(parent)
        self.setWindowTitle("提示設定")
        self.setFixedWidth(620)

        self.styles = copy.deepcopy(DEFAULT_GANTT_STYLES)
        for key in self.TITLES:
            self.styles[key].update(styles.get(key, {}))
        self.labels = copy.deepcopy(labels)

        self.colors = {}
        self.alphas = {}
        self.widths = {}
        self.shows = {}
        self.bars = {}
        self.label_checks = {}

        root = QVBoxLayout(self)
        root.setContentsMargins(14, 12, 14, 12)
        root.setSpacing(6)
        root.addWidget(QLabel("甘特圖虛線與長條"))

        for key, title in self.TITLES.items():
            root.addWidget(QLabel(title))
            row = QHBoxLayout()
            row.setSpacing(8)

            color = QPushButton(self.styles[key]["color"])
            color.setFixedWidth(86)
            color.setFont(QFont(FONT_FAMILY, 9))
            color.setStyleSheet(
                f"background:{self.styles[key]['color']};"
                "color:white"
            )
            color.clicked.connect(
                lambda _checked=False, k=key:
                self.choose_color(k)
            )

            alpha = QSpinBox()
            alpha.setRange(20, 255)
            alpha.setValue(
                int(self.styles[key].get("alpha", 180))
            )
            alpha.setFixedWidth(64)
            alpha.setFont(QFont(FONT_FAMILY, 9))
            alpha.setToolTip("數值越小，線條越淡")

            width = QSpinBox()
            width.setRange(1, 6)
            width.setValue(
                int(self.styles[key].get("width", 2))
            )
            width.setSuffix(" px")
            width.setFixedWidth(72)
            width.setFont(QFont(FONT_FAMILY, 9))

            show = QCheckBox("顯示")
            show.setFont(QFont(FONT_FAMILY, 9))
            show.setChecked(
                bool(self.styles[key].get("show", True))
            )

            self.colors[key] = color
            self.alphas[key] = alpha
            self.widths[key] = width
            self.shows[key] = show

            row.addWidget(color)
            row.addWidget(QLabel("深淺"))
            row.addWidget(alpha)
            row.addWidget(QLabel("粗細"))
            row.addWidget(width)
            row.addWidget(show)

            if key in ("planned", "ongoing"):
                bar = QCheckBox("顯示 BAR 體")
                bar.setFont(QFont(FONT_FAMILY, 9))
                bar.setChecked(
                    bool(
                        self.styles[key].get(
                            "show_bar",
                            True,
                        )
                    )
                )
                self.bars[key] = bar
                row.addWidget(bar)

            row.addStretch()
            root.addLayout(row)

        root.addWidget(QLabel("甘特圖文字顯示"))
        label_row = QHBoxLayout()

        for name, title in (
            ("show_status", "狀態"),
            ("show_progress", "進度"),
            ("show_task_count", "細項數量"),
            ("show_duration", "工作日"),
        ):
            check = QCheckBox(title)
            check.setFont(QFont(FONT_FAMILY, 9))
            check.setChecked(
                bool(self.labels.get(name, True))
            )
            self.label_checks[name] = check
            label_row.addWidget(check)

        label_row.addStretch()
        root.addLayout(label_row)

        buttons = QDialogButtonBox(
            QDialogButtonBox.Save
            | QDialogButtonBox.Cancel
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

    def choose_color(self, key):
        color = QColorDialog.getColor(
            QColor(self.styles[key]["color"]),
            self,
            self.TITLES[key],
        )
        if color.isValid():
            self.styles[key]["color"] = color.name()
            self.colors[key].setText(color.name())
            self.colors[key].setStyleSheet(
                f"background:{color.name()};color:white"
            )

    def result(self):
        for key in self.TITLES:
            self.styles[key]["alpha"] = (
                self.alphas[key].value()
            )
            self.styles[key]["width"] = (
                self.widths[key].value()
            )
            self.styles[key]["show"] = (
                self.shows[key].isChecked()
            )

        for key, checkbox in self.bars.items():
            self.styles[key]["show_bar"] = (
                checkbox.isChecked()
            )

        for name, checkbox in self.label_checks.items():
            self.labels[name] = checkbox.isChecked()

        return self.styles, self.labels


class GanttHeader(QWidget):
    globalToggle = Signal()
    zoomIn = Signal(object)
    zoomOut = Signal(object)

    def __init__(self, gantt):
        super().__init__()
        self.gantt = gantt
        self.setFixedHeight(gantt.HEADER)
        self.setMouseTracking(True)
        self.dragging_divider = False

    def paintEvent(self, _event):
        g = self.gantt
        painter = QPainter(self)
        painter.fillRect(
            self.rect(),
            QColor("#F0F3F6"),
        )

        # 表頭綠三角與項目列綠三角使用相同中心高度。
        draw_triangle(
            painter,
            16,
            self.height() / 2,
            g.all_expanded(),
        )

        painter.setPen(QColor("#263238"))
        painter.setFont(
            QFont(FONT_FAMILY, 9, QFont.Bold)
        )
        painter.drawText(
            QRectF(
                30,
                0,
                g.label_width - 30,
                self.height(),
            ),
            Qt.AlignCenter,
            "項目／細項",
        )

        x = g.label_width
        for segment in g.segments:
            width = g.unit_width(segment)
            painter.setPen(
                QPen(QColor("#C7CFD8"), 1)
            )
            painter.drawLine(
                int(x),
                0,
                int(x),
                self.height(),
            )
            painter.setPen(QColor("#263238"))
            painter.setFont(
                QFont(FONT_FAMILY, 8, QFont.Bold)
            )
            painter.drawText(
                QRectF(
                    x + 2,
                    0,
                    width - 4,
                    self.height(),
                ),
                Qt.AlignCenter,
                g.segment_label(segment),
            )
            x += width

        painter.setPen(
            QPen(QColor("#AEB8C2"), 1)
        )
        painter.drawLine(
            0,
            self.height() - 1,
            self.width(),
            self.height() - 1,
        )
        painter.end()

    def mouseMoveEvent(self, event):
        x = event.position().x()

        if (
            self.dragging_divider
            and event.buttons() & Qt.LeftButton
        ):
            self.gantt.set_label_width(x)
            return

        self.setCursor(
            Qt.SplitHCursor
            if abs(x - self.gantt.label_width) <= 6
            else Qt.ArrowCursor
        )
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.LeftButton:
            self.dragging_divider = False
        super().mouseReleaseEvent(event)

    def mousePressEvent(self, event):
        x = event.position().x()

        if (
            event.button() == Qt.LeftButton
            and abs(x - self.gantt.label_width) <= 7
        ):
            self.dragging_divider = True
            return

        if event.button() == Qt.LeftButton:
            if x <= 30:
                self.globalToggle.emit()
            elif x >= self.gantt.label_width:
                segment = self.gantt.segment_at_x(x)
                if segment:
                    self.zoomIn.emit(segment)
            return

        if event.button() == Qt.RightButton:
            if x >= self.gantt.label_width:
                segment = self.gantt.segment_at_x(x)
                if segment:
                    self.zoomOut.emit(segment)
            return

        super().mousePressEvent(event)


class GanttBody(QWidget):
    editRecord = Signal(object)

    def __init__(self, gantt):
        super().__init__()
        self.gantt = gantt
        self.setMouseTracking(True)
        self.last_tooltip = ""

    def row_at(self, y):
        current = 0
        for row in self.gantt.rows:
            height = (
                self.gantt.PROJECT_H
                if row[0] == "project"
                else self.gantt.TASK_H
            )
            if current <= y < current + height:
                return row, current, height
            current += height
        return None, None, None

    def label_parts(self, row):
        g = self.gantt
        kind = row[0]
        record = row[1]
        number = row[5]
        settings = g.store.data["settings"]
        holidays = g.store.data["holidays"]
        labels = settings.get(
            "gantt_labels",
            DEFAULT_LABEL_OPTIONS,
        )

        if kind == "project":
            avg = average_progress(record)
            progress = progress_label(avg)
            status = record_status(record, True)
            done, total = project_completion_count(record)
            duration = record_duration(
                record, True, settings, holidays
            )
        else:
            progress_value = max(
                0,
                min(100, int(record.get("progress", 0)))
            )
            progress = progress_label(progress_value)
            status = record_status(record, False)
            done = None
            total = None
            duration = record_duration(
                record, False, settings, holidays
            )

        if status == "已完成":
            bracket = "【已完成】"
        elif labels.get("show_status", True):
            bracket = f"【{status}"
            if labels.get("show_progress", True):
                bracket += f"｜{progress}"
            bracket += "】"
        elif labels.get("show_progress", True):
            bracket = f"【{progress}】"
        else:
            bracket = ""

        tail = []
        if kind == "project":
            if labels.get("show_task_count", True):
                tail.append(f"{done}/{total}細項")
        if labels.get("show_duration", True):
            tail.append(duration)

        return number, bracket, record.get("name", ""), tail

    def text_layout(self, row, kind):
        number, bracket, name, tail = self.label_parts(row)

        if kind == "project":
            title = f"{number}  {bracket}  {name}"
            text_x = 55
            title_font = QFont(
                FONT_FAMILY, 9, QFont.Bold
            )
        else:
            title = f"{number}  {bracket}  {name}"
            text_x = 101
            title_font = QFont(FONT_FAMILY, 9)

        return title, text_x, title_font, tail

    def star_rect(self, row, y, height):
        record = row[1]
        if not record.get("notes"):
            return None

        kind = row[0]
        title, text_x, title_font, tail = self.text_layout(row, kind)
        metrics = QFontMetrics(title_font)
        star_x = text_x + metrics.horizontalAdvance(title) + 4
        if tail:
            star_x += 8 + QFontMetrics(
                QFont(FONT_FAMILY, 9)
            ).horizontalAdvance(
                "[" + "｜".join(tail) + "]"
            )
        star_x = min(
            star_x,
            self.gantt.label_width - 18,
        )
        return QRectF(
            star_x,
            y + (height - 18) / 2,
            18,
            18,
        )

    def diamond_rect(self, row, y, height):
        if row[0] != "project":
            return None
        project = row[1]
        if not any(
            task.get("notes", "").strip()
            for task in project.get("tasks", [])
        ):
            return None

        title, text_x, title_font, tail = self.text_layout(row, "project")
        metrics = QFontMetrics(title_font)
        diamond_x = (
            text_x
            + metrics.horizontalAdvance(title)
            + 24
        )
        if tail:
            diamond_x += 8 + QFontMetrics(
                QFont(FONT_FAMILY, 9)
            ).horizontalAdvance(
                "[" + "｜".join(tail) + "]"
            )
        diamond_x = min(
            diamond_x,
            self.gantt.label_width - 18,
        )
        return QRectF(
            diamond_x,
            y + (height - 14) / 2,
            14,
            14,
        )

    def bar_rect(self, row, y, height):
        g = self.gantt
        kind = row[0]
        record = row[1]

        if kind == "project":
            start, end = project_range(
                record,
                g.visible_tasks.get(record["id"], []),
            )
        else:
            start, end = task_range(record)

        if not start or not end:
            return None
        if end < g.start or start > g.end:
            return None

        left = max(
            g.label_width + 2,
            g.x_for_date(max(start, g.start)) + 2,
        )
        right = min(
            self.width() - 2,
            g.x_for_date(
                min(end, g.end) + timedelta(days=1)
            ) - 2,
        )
        if right <= left:
            return None

        width = max(6, right - left)
        center = (left + right) / 2
        left = max(
            g.label_width + 1,
            center - width / 2,
        )
        return QRectF(
            left,
            y + (height - 16) / 2,
            min(width, self.width() - left - 1),
            16,
        )

    def tooltip_text(self, row):
        kind = row[0]
        record = row[1]
        g = self.gantt
        settings = g.store.data["settings"]
        holidays = g.store.data["holidays"]

        if kind == "project":
            start, end = project_range(
                record,
                g.visible_tasks.get(record["id"], []),
            )
            progress = average_progress(record)
            duration = record_duration(
                record, True, settings, holidays
            )
        else:
            start, end = task_range(record)
            progress = int(record.get("progress", 0))
            duration = record_duration(
                record, False, settings, holidays
            )

        lines = [record.get("name", "")]
        if start:
            lines.append(f"開始：{start.isoformat()}")
        if end:
            lines.append(f"結束：{end.isoformat()}")
        lines.extend([
            f"進度：{progress_label(progress)}",
            f"狀態：{record_status(record, kind == 'project')}",
            f"工期：{duration}",
        ])
        if record.get("notes"):
            lines.append(f"備註：{record['notes']}")
        return "\n".join(lines)

    def mouseMoveEvent(self, event):
        position = event.position()
        row, y, height = self.row_at(position.y())

        if not row:
            QToolTip.hideText()
            self.last_tooltip = ""
            return super().mouseMoveEvent(event)

        star = self.star_rect(row, y, height)
        diamond = self.diamond_rect(row, y, height)
        rect = self.bar_rect(row, y, height)

        if diamond and diamond.contains(position):
            QToolTip.hideText()
            self.last_tooltip = ""
            return super().mouseMoveEvent(event)

        hit = None
        if star and star.contains(position):
            hit = star
        elif rect:
            candidate = QRectF(
                rect.x() - 5,
                rect.y() - 5,
                max(18, rect.width() + 10),
                rect.height() + 10,
            )
            if candidate.contains(position):
                hit = candidate

        if hit is None:
            QToolTip.hideText()
            self.last_tooltip = ""
            return super().mouseMoveEvent(event)

        text = self.tooltip_text(row)
        if text != self.last_tooltip:
            self.last_tooltip = text
            QToolTip.showText(
                event.globalPosition().toPoint(),
                text,
                self,
                hit.toRect(),
                5000,
            )
        super().mouseMoveEvent(event)

    def leaveEvent(self, event):
        QToolTip.hideText()
        self.last_tooltip = ""
        super().leaveEvent(event)

    def draw_outline(self, painter, rect, style):
        color = QColor(style.get("color", "#888888"))
        color.setAlpha(
            max(0, min(255, int(style.get("alpha", 180))))
        )
        pen = QPen(
            color,
            max(1, int(style.get("width", 2))),
            Qt.DashLine,
        )
        pen.setCosmetic(True)
        painter.setPen(pen)
        painter.setBrush(Qt.NoBrush)
        painter.drawRoundedRect(
            rect.adjusted(-2, -2, 2, 2),
            4,
            4,
        )

    def paintEvent(self, _event):
        g = self.gantt
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.fillRect(self.rect(), Qt.white)

        positions = []
        y = 0
        for row in g.rows:
            height = (
                g.PROJECT_H
                if row[0] == "project"
                else g.TASK_H
            )
            positions.append((row, y, height))

            if row[0] == "project":
                painter.fillRect(
                    QRectF(0, y, self.width(), height),
                    QColor(
                        PROJECT_COLORS[
                            row[3] % len(PROJECT_COLORS)
                        ]
                    ),
                )
            y += height

        # 日期格線。
        x = g.label_width
        for segment in g.segments:
            painter.setPen(
                QPen(QColor("#E0E5EA"), 1)
            )
            painter.drawLine(
                int(x), 0, int(x), self.height()
            )
            x += g.unit_width(segment)

        # 展開後整包黃色支線區域調整為項目編號下方。
        groups = {}
        for row, row_y, height in positions:
            if row[0] == "project":
                groups[row[2]] = {
                    "project": (row_y, height),
                    "tasks": [],
                }
            else:
                groups.setdefault(
                    row[2],
                    {"project": None, "tasks": []},
                )
                groups[row[2]]["tasks"].append(
                    (row_y, height)
                )

        for group in groups.values():
            children = group["tasks"]
            if not children or group["project"] is None:
                continue

            project_y, project_h = group["project"]
            branch_x = 48
            project_number_y = project_y + project_h - 7
            painter.setPen(
                QPen(QColor("#E2B94F"), 2)
            )
            painter.drawLine(
                branch_x,
                project_number_y,
                branch_x,
                children[-1][0]
                + children[-1][1] / 2,
            )

            for child_y, child_h in children:
                center_y = child_y + child_h / 2
                painter.drawLine(
                    branch_x,
                    center_y,
                    76,
                    center_y,
                )

        settings = g.store.data["settings"]

        for row, y, height in positions:
            kind = row[0]
            record = row[1]
            p_index = row[3]
            task_index = row[4]

            if kind == "project":
                draw_triangle(
                    painter,
                    16,
                    y + height / 2,
                    record["id"] in g.expanded,
                )
                progress = average_progress(record)
                progress_value = progress or 0
                start, end = project_range(
                    record,
                    g.visible_tasks.get(record["id"], []),
                )
                bar_color = QColor("#8D9AA8")
            else:
                start, end = task_range(record)
                progress_value = max(
                    0,
                    min(100, int(record.get("progress", 0))),
                )
                bar_color = QColor(
                    TASK_COLORS[
                        task_index % len(TASK_COLORS)
                    ]
                )

            title, text_x, title_font, tail = (
                self.text_layout(row, kind)
            )
            painter.setPen(QColor("#20252B"))
            painter.setFont(title_font)
            painter.drawText(
                QRectF(
                    text_x,
                    y,
                    g.label_width - text_x - 36,
                    height,
                ),
                Qt.AlignVCenter | Qt.AlignLeft,
                title,
            )

            if tail:
                title_metrics = QFontMetrics(title_font)
                tail_x = (
                    text_x
                    + title_metrics.horizontalAdvance(title)
                    + 8
                )
                painter.setFont(
                    QFont(FONT_FAMILY, 9)
                )
                painter.setPen(
                    QColor("#52606D")
                )
                painter.drawText(
                    QRectF(
                        tail_x,
                        y,
                        g.label_width - tail_x - 18,
                        height,
                    ),
                    Qt.AlignVCenter | Qt.AlignLeft,
                    "[" + "｜".join(tail) + "]",
                )

            star = self.star_rect(row, y, height)
            if star:
                painter.setPen(QColor("#D69E00"))
                painter.setFont(
                    QFont(FONT_FAMILY, 10, QFont.Bold)
                )
                painter.drawText(
                    star,
                    Qt.AlignCenter,
                    "★",
                )

            diamond = self.diamond_rect(row, y, height)
            if diamond:
                painter.setPen(
                    QPen(QColor("#6B7F99"), 1)
                )
                painter.setBrush(QColor("#AFC8E8"))
                points = QPolygonF([
                    QPointF(diamond.center().x(), diamond.top()),
                    QPointF(diamond.right(), diamond.center().y()),
                    QPointF(diamond.center().x(), diamond.bottom()),
                    QPointF(diamond.left(), diamond.center().y()),
                ])
                painter.drawPolygon(points)

            rect = self.bar_rect(row, y, height)
            if rect and start and end:
                status = record_status(record, kind == "project")
                if record.get("planned"):
                    style_key = "planned"
                elif status == "進行中":
                    style_key = "ongoing"
                else:
                    style_key = None

                style = (
                    g.styles.get(style_key, {})
                    if style_key
                    else {}
                )
                draw_bar = (
                    style.get("show_bar", True)
                    if style
                    else True
                )

                if draw_bar:
                    painter.setPen(Qt.NoPen)
                    painter.setBrush(QBrush(bar_color))
                    painter.drawRoundedRect(rect, 3, 3)

                    if progress_value > 0:
                        fill = (
                            QColor("#4777B8")
                            if kind == "project"
                            else bar_color.darker(125)
                        )
                        painter.setBrush(QBrush(fill))
                        painter.drawRoundedRect(
                            QRectF(
                                rect.x(),
                                rect.y(),
                                max(
                                    2,
                                    rect.width()
                                    * progress_value
                                    / 100,
                                ),
                                rect.height(),
                            ),
                            3,
                            3,
                        )

                if style and style.get("show", True):
                    self.draw_outline(
                        painter,
                        rect,
                        style,
                    )

            painter.setPen(
                QPen(QColor("#D8DEE4"), 1)
            )
            painter.drawLine(
                0,
                y + height,
                self.width(),
                y + height,
            )

        today_style = g.styles.get(
            "today",
            DEFAULT_GANTT_STYLES["today"],
        )
        today = date.today()
        if (
            today_style.get("show", True)
            and g.start <= today <= g.end
        ):
            color = QColor(
                today_style.get("color", "#4691D2")
            )
            color.setAlpha(
                max(
                    0,
                    min(
                        255,
                        int(today_style.get("alpha", 150)),
                    ),
                )
            )
            pen = QPen(
                color,
                max(
                    1,
                    int(today_style.get("width", 2)),
                ),
                Qt.DashLine,
            )
            pen.setCosmetic(True)
            painter.setPen(pen)
            today_x = int(
                g.x_for_date(today, center=True)
            )
            painter.drawLine(
                today_x,
                0,
                today_x,
                self.height(),
            )

        painter.end()

    def mousePressEvent(self, event):
        row, _y, _height = self.row_at(
            event.position().y()
        )
        if row:
            kind = row[0]
            record = row[1]

            if (
                event.button() == Qt.LeftButton
                and kind == "project"
                and event.position().x() < 30
            ):
                self.gantt.toggle_project(record["id"])
                return

            if event.button() == Qt.RightButton:
                self.editRecord.emit(
                    (kind, record["id"])
                )
                return

        super().mousePressEvent(event)
class GanttWidget(QWidget):
    editRecord = Signal(object)
    HEADER = 44
    PROJECT_H = 42
    TASK_H = 36

    def __init__(self, store):
        super().__init__()
        self.store = store
        self.label_width = 390
        self.expanded = set()
        self.rows = []
        self.segments = []
        self.expanded_groups = []
        self.visible_tasks = {}
        self.children_by_project = {}
        self.start = date.today().replace(day=1)
        self.end = date.today()
        self.zoom = "週"
        self.status_filter = "全部"
        self.styles = copy.deepcopy(
            store.data["settings"].get(
                "gantt_styles",
                DEFAULT_GANTT_STYLES,
            )
        )
        self.label_options = copy.deepcopy(
            store.data["settings"].get(
                "gantt_labels",
                DEFAULT_LABEL_OPTIONS,
            )
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)

        self.header = GanttHeader(self)
        self.header_scroll = QScrollArea()
        self.header_scroll.setWidgetResizable(False)
        self.header_scroll.setFixedHeight(self.HEADER + 2)
        self.header_scroll.setHorizontalScrollBarPolicy(
            Qt.ScrollBarAlwaysOff
        )
        self.header_scroll.setVerticalScrollBarPolicy(
            Qt.ScrollBarAlwaysOff
        )
        self.header_scroll.setWidget(self.header)
        root.addWidget(self.header_scroll)

        self.body = GanttBody(self)
        self.body_scroll = QScrollArea()
        self.body_scroll.setWidgetResizable(False)
        self.body_scroll.setWidget(self.body)
        root.addWidget(self.body_scroll, 1)

        self.header_scroll.horizontalScrollBar().valueChanged.connect(
            self.body_scroll.horizontalScrollBar().setValue
        )
        self.body_scroll.horizontalScrollBar().valueChanged.connect(
            self.header_scroll.horizontalScrollBar().setValue
        )

        self.header.globalToggle.connect(self.toggle_all)
        self.header.zoomIn.connect(self.expand_segment)
        self.header.zoomOut.connect(self.collapse_segment)
        self.body.editRecord.connect(self.editRecord)

        self.set_range(self.start, self.end)

    def set_label_width(self, value):
        self.label_width = max(
            220,
            min(800, int(value)),
        )
        self.update_geometry()

    def unit_width(self, segment):
        return {
            "年": 110,
            "半年": 100,
            "季": 96,
            "月": 90,
            "週": 82,
            "日": 54,
        }[segment["kind"]]

    def split_range(self, start, end, kind):
        result = []

        if kind == "週":
            current = start - timedelta(
                days=start.weekday()
            )
            while current <= end:
                result.append({
                    "start": max(start, current),
                    "end": min(
                        end,
                        current + timedelta(days=6),
                    ),
                    "kind": kind,
                })
                current += timedelta(days=7)
            return result

        if kind == "日":
            current = start
            while current <= end:
                result.append({
                    "start": current,
                    "end": current,
                    "kind": kind,
                })
                current += timedelta(days=1)
            return result

        months = {
            "年": 12,
            "半年": 6,
            "季": 3,
            "月": 1,
        }[kind]

        if kind == "半年":
            current = date(
                start.year,
                1 if start.month <= 6 else 7,
                1,
            )
        elif kind == "季":
            month = ((start.month - 1) // 3) * 3 + 1
            current = date(start.year, month, 1)
        elif kind == "年":
            current = date(start.year, 1, 1)
        else:
            current = date(
                start.year,
                start.month,
                1,
            )

        while current <= end:
            following = add_months(current, months)
            result.append({
                "start": max(start, current),
                "end": min(
                    end,
                    following - timedelta(days=1),
                ),
                "kind": kind,
            })
            current = following
        return result

    @staticmethod
    def group_key(segment):
        return (
            segment["start"],
            segment["end"],
            segment["kind"],
        )

    def expand_children(self, segment):
        group = next(
            (
                item
                for item in self.expanded_groups
                if item["key"] == self.group_key(segment)
            ),
            None,
        )
        if not group or segment["kind"] == "日":
            return [segment]

        child_kind = {
            "年": "半年",
            "半年": "季",
            "季": "月",
            "月": "週",
            "週": "日",
        }[segment["kind"]]

        result = []
        for child in self.split_range(
            segment["start"],
            segment["end"],
            child_kind,
        ):
            result.extend(
                self.expand_children(child)
            )
        return result

    def make_segments(self, start, end):
        result = []
        for segment in self.split_range(
            start,
            end,
            self.zoom,
        ):
            result.extend(
                self.expand_children(segment)
            )
        return result

    def set_range(self, start, end):
        if end < start:
            end = start
        if (start, end) != (self.start, self.end):
            self.expanded_groups.clear()
        self.start = start
        self.end = end
        self.segments = self.make_segments(
            start,
            end,
        )
        self.rebuild()

    def segment_at_x(self, x):
        current_x = self.label_width
        for segment in self.segments:
            width = self.unit_width(segment)
            if current_x <= x < current_x + width:
                return segment
            current_x += width
        return None

    def segment_contains_date(self, segment, group):
        return (
            group["start"] >= segment["start"]
            and group["end"] <= segment["end"]
        )

    def expand_segment(self, segment):
        if segment["kind"] == "日":
            return

        key = self.group_key(segment)
        if any(
            group["key"] == key
            for group in self.expanded_groups
        ):
            return

        level_index = {
            "年": 0,
            "半年": 1,
            "季": 2,
            "月": 3,
            "週": 4,
            "日": 5,
        }[segment["kind"]]

        self.expanded_groups.append({
            "key": key,
            "start": segment["start"],
            "end": segment["end"],
            "kind": segment["kind"],
            "level": level_index,
            "color": EXPANSION_COLORS[
                len(self.expanded_groups)
                % len(EXPANSION_COLORS)
            ],
        })

        self.segments = self.make_segments(
            self.start,
            self.end,
        )
        self.update_geometry()
        self.header.update()
        self.body.update()

    def collapse_segment(self, segment):
        levels = [
            "年",
            "半年",
            "季",
            "月",
            "週",
            "日",
        ]
        level = levels.index(segment["kind"])
        start = segment["start"]
        end = segment["end"]

        new_groups = []
        for group in self.expanded_groups:
            group_start = group["start"]
            group_end = group["end"]
            group_level = levels.index(group["kind"])

            intersects = (
                max(start, group_start)
                <= min(end, group_end)
            )
            same_or_finer_level = (
                group_level >= level
            )

            if not (
                intersects
                and same_or_finer_level
            ):
                new_groups.append(group)

        self.expanded_groups = new_groups
        self.segments = self.make_segments(
            self.start,
            self.end,
        )
        self.update_geometry()
        self.header.update()
        self.body.update()

    def segment_label(self, segment):
        start = segment["start"]
        end = segment["end"]
        kind = segment["kind"]

        if kind == "年":
            return start.strftime("%Y")
        if kind == "半年":
            return f"{start:%Y/%m}–{end:%m}"
        if kind == "季":
            quarter = (start.month - 1) // 3 + 1
            return f"{start.year} Q{quarter}"
        if kind == "月":
            return start.strftime("%Y/%m")
        if kind == "週":
            return f"{start:%m/%d}–{end:%m/%d}"
        return start.strftime("%m/%d")

    def x_for_date(self, target, center=False):
        x = self.label_width
        for segment in self.segments:
            width = self.unit_width(segment)
            after = segment["end"] + timedelta(days=1)

            if segment["start"] <= target < after:
                days = max(
                    1,
                    (after - segment["start"]).days,
                )
                offset = (
                    target - segment["start"]
                ).days + (
                    0.5 if center else 0
                )
                return x + offset / days * width

            if target == after:
                return x + width
            x += width
        return x

    def set_status_filter(self, value):
        self.status_filter = value
        self.rebuild()

    def all_expanded(self):
        ids = {
            project["id"]
            for project in self.store.data["projects"]
            if project.get("show_in_gantt", True)
        }
        return bool(ids) and ids.issubset(self.expanded)

    def rebuild(self):
        self.rows = []
        self.visible_tasks = {}
        self.children_by_project = {}
        selected = self.status_filter

        for p_index, project in enumerate(
            self.store.data["projects"]
        ):
            if not project.get("show_in_gantt", True):
                continue

            tasks = [
                task
                for task in project["tasks"]
                if task.get("show_in_gantt", True)
                and (
                    selected == "全部"
                    or record_status(task, False) == selected
                )
            ]
            project_match = (
                selected == "全部"
                or record_status(project, True) == selected
            )
            if not project_match and not tasks:
                continue

            self.visible_tasks[project["id"]] = tasks
            self.children_by_project[project["id"]] = tasks
            number = str(p_index + 1)

            self.rows.append((
                "project",
                project,
                project["id"],
                p_index,
                None,
                number,
            ))

            if project["id"] in self.expanded:
                for index, task in enumerate(tasks, 1):
                    self.rows.append((
                        "task",
                        task,
                        project["id"],
                        p_index,
                        project["tasks"].index(task),
                        f"{number}-{index}",
                    ))

        self.segments = self.make_segments(
            self.start,
            self.end,
        )
        self.update_geometry()

    def update_geometry(self):
        width = (
            self.label_width
            + sum(
                self.unit_width(segment)
                for segment in self.segments
            )
            + 4
        )
        height = sum(
            self.PROJECT_H
            if row[0] == "project"
            else self.TASK_H
            for row in self.rows
        ) + 2

        self.header.setMinimumSize(width, self.HEADER)
        self.header.resize(width, self.HEADER)
        self.body.setMinimumSize(width, height)
        self.body.resize(width, height)
        self.header.update()
        self.body.update()

    def toggle_project(self, project_id):
        if project_id in self.expanded:
            self.expanded.remove(project_id)
        else:
            self.expanded.add(project_id)
        self.rebuild()

    def toggle_all(self):
        ids = {
            project["id"]
            for project in self.store.data["projects"]
            if project.get("show_in_gantt", True)
        }
        if ids and ids.issubset(self.expanded):
            self.expanded.difference_update(ids)
        else:
            self.expanded.update(ids)
        self.rebuild()

    def jump_to(self, record):
        y = 0
        for kind, item, *_rest in self.rows:
            if (
                kind == record[0]
                and item["id"] == record[1]
            ):
                self.body_scroll.verticalScrollBar().setValue(y)
                return
            y += (
                self.PROJECT_H
                if kind == "project"
                else self.TASK_H
            )
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.store = DataStore()
        self.table_expanded = set()
        self.custom_start = date.today().replace(day=1)
        self.custom_end = date.today()
        self.previous_range = "當週"
        self.move_preview_projects = None
        self.move_preview_record = None

        self.setWindowTitle("工作進度管理工具")
        self.resize(1500, 900)
        self.setFont(QFont(FONT_FAMILY, 9))

        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)

        toolbar = QHBoxLayout()
        toolbar.addWidget(QLabel("日期範圍："))

        self.range_combo = QComboBox()
        self.range_combo.setFont(QFont(FONT_FAMILY, 9))
        self.range_combo.addItems([
            "當週",
            "當月",
            "今年",
            "全部",
            "自訂",
        ])
        self.range_combo.activated.connect(self.change_range)
        toolbar.addWidget(self.range_combo)

        toolbar.addWidget(QLabel("顯示："))
        self.status_combo = QComboBox()
        self.status_combo.setFont(QFont(FONT_FAMILY, 9))
        self.status_combo.addItems(STATUS_FILTERS)
        self.status_combo.currentTextChanged.connect(
            self.on_status_changed
        )
        toolbar.addWidget(self.status_combo)

        self.exclude_weekends = QCheckBox("工期排除週末")
        self.exclude_holidays = QCheckBox("工期排除節日")
        self.exclude_weekends.setFont(QFont(FONT_FAMILY, 9))
        self.exclude_holidays.setFont(QFont(FONT_FAMILY, 9))
        self.exclude_weekends.setChecked(
            self.store.data["settings"]["exclude_weekends"]
        )
        self.exclude_holidays.setChecked(
            self.store.data["settings"]["exclude_holidays"]
        )
        self.exclude_weekends.toggled.connect(self.save_settings)
        self.exclude_holidays.toggled.connect(self.save_settings)
        toolbar.addWidget(self.exclude_weekends)
        toolbar.addWidget(self.exclude_holidays)

        holiday_button = QPushButton("節日管理")
        holiday_button.clicked.connect(self.manage_holidays)
        toolbar.addWidget(holiday_button)

        search_button = QPushButton("搜尋…")
        search_button.clicked.connect(self.open_search)
        toolbar.addWidget(search_button)

        toolbar.addStretch()

        export_button = QPushButton("匯出 Excel")
        export_button.clicked.connect(self.export_excel)
        toolbar.addWidget(export_button)
        root.addLayout(toolbar)

        actions = QHBoxLayout()
        for text, callback in (
            ("＋新增項目", self.add_project),
            ("＋新增細項", self.add_task),
            ("編輯", self.edit_selected),
            ("刪除", self.delete_selected),
        ):
            button = QPushButton(text)
            button.setFont(QFont(FONT_FAMILY, 9))
            button.clicked.connect(callback)
            actions.addWidget(button)

        self.hint_button = QPushButton("提示設定")
        self.hint_button.clicked.connect(self.manage_hint_settings)
        actions.addWidget(self.hint_button)
        actions.addStretch()

        self.move_button = QPushButton("移動")
        self.move_button.clicked.connect(self.toggle_move_mode)
        actions.addWidget(self.move_button)

        self.move_status = QLabel("")
        actions.addWidget(self.move_status)

        self.direction_buttons = {}
        for label, direction in (
            ("↑", "up"),
            ("↓", "down"),
            ("←", "left"),
            ("→", "right"),
        ):
            button = QPushButton(label)
            button.setFixedWidth(38)
            button.setEnabled(False)
            button.clicked.connect(
                lambda _checked=False, d=direction:
                self.preview_move(d)
            )
            self.direction_buttons[direction] = button
            actions.addWidget(button)

        self.confirm_button = QPushButton("確認")
        self.confirm_button.setEnabled(False)
        self.confirm_button.clicked.connect(self.confirm_move)
        actions.addWidget(self.confirm_button)
        root.addLayout(actions)

        self.splitter = QSplitter(Qt.Vertical)
        table_panel = QWidget()
        panel_layout = QVBoxLayout(table_panel)
        panel_layout.setContentsMargins(0, 0, 0, 0)

        self.table = QTableWidget(0, 9)
        self.table.setFont(QFont(FONT_FAMILY, 9))
        self.table.setHorizontalHeaderLabels([
            "",
            "排序",
            "項目／細項",
            "開始日期",
            "結束日期",
            "工期",
            "進度",
            "狀態",
            "備註",
        ])
        self.table.setSelectionBehavior(
            QTableWidget.SelectRows
        )
        self.table.setSelectionMode(
            QTableWidget.SingleSelection
        )
        self.table.setEditTriggers(
            QTableWidget.NoEditTriggers
        )
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(38)

        header = self.table.horizontalHeader()
        header.setFixedHeight(40)
        header.setSectionResizeMode(
            QHeaderView.Interactive
        )

        for column, width in enumerate([
            88,
            60,
            350,
            110,
            110,
            110,
            80,
            110,
            250,
        ]):
            header.resizeSection(column, width)

        # 這裡名稱固定為全選；全選/反選只控制甘特圖顯示。
        self.visibility_button = QPushButton(
            "全選",
            header.viewport(),
        )
        self.visibility_button.setFixedSize(76, 30)
        self.visibility_button.setCursor(
            Qt.PointingHandCursor
        )
        self.visibility_button.setFont(
            QFont(FONT_FAMILY, 9, QFont.Bold)
        )
        self.visibility_button.setStyleSheet(
            "QPushButton {"
            "border: 1px solid #A7B1BC;"
            "border-radius: 4px;"
            "background: #FFFFFF;"
            "padding: 2px 8px;"
            "}"
            "QPushButton:hover {"
            "background: #EDF3F8;"
            "}"
        )
        self.visibility_button.clicked.connect(
            self.toggle_all_visibility
        )

        self.table_all_button = TriangleButton(
            False,
            header.viewport(),
        )
        self.table_all_button.setToolTip(
            "展開／收合表格內所有項目"
        )
        self.table_all_button.clicked.connect(
            self.toggle_all_table
        )

        header.sectionResized.connect(
            lambda *_: self.position_header_controls()
        )
        header.geometriesChanged.connect(
            self.position_header_controls
        )

        self.table.setContextMenuPolicy(
            Qt.CustomContextMenu
        )
        self.table.customContextMenuRequested.connect(
            self.table_right_click
        )
        self.table.itemClicked.connect(
            self.table_item_clicked
        )
        panel_layout.addWidget(self.table, 1)
        self.splitter.addWidget(table_panel)

        self.gantt = GanttWidget(self.store)
        self.gantt.editRecord.connect(self.edit_record)
        self.splitter.addWidget(self.gantt)
        self.splitter.setSizes([470, 380])
        root.addWidget(self.splitter, 1)

        self.refresh_gantt_range(reset_zoom=True)
        self.refresh_all()
        self.position_header_controls()

    def position_header_controls(self):
        header = self.table.horizontalHeader()

        section_x = header.sectionPosition(0)
        section_width = header.sectionSize(0)
        self.visibility_button.move(
            section_x
            + (section_width - self.visibility_button.width()) // 2,
            max(
                0,
                (
                    header.height()
                    - self.visibility_button.height()
                ) // 2,
            ),
        )

        self.table_all_button.move(
            header.sectionPosition(2) + 2,
            max(
                0,
                (
                    header.height()
                    - self.table_all_button.height()
                ) // 2,
            ),
        )

        self.visibility_button.raise_()
        self.table_all_button.raise_()

    def filtered_visibility_records(self):
        selected = self.status_combo.currentText()
        records = []

        for project in self.store.data["projects"]:
            if (
                selected == "全部"
                or record_status(project, True) == selected
            ):
                records.append(project)

            for task in project["tasks"]:
                if (
                    selected == "全部"
                    or record_status(task, False) == selected
                ):
                    records.append(task)

        return records

    def update_visibility_button(self):
        records = self.filtered_visibility_records()
        all_checked = bool(records) and all(
            item.get("show_in_gantt", True)
            for item in records
        )
        self.visibility_button.setText(
            "反選" if all_checked else "全選"
        )

    def toggle_all_visibility(self):
        records = self.filtered_visibility_records()
        if not records:
            return

        if self.visibility_button.text() == "全選":
            visible = True
        else:
            visible = False

        for item in records:
            item["show_in_gantt"] = visible

        self.store.save()
        self.refresh_table()
        self.gantt.rebuild()

    def set_visibility(self, record, visible):
        if record[0] == "project":
            project = self.store.project(record[1])
            if project:
                project["show_in_gantt"] = visible
        else:
            project, task = self.store.task(record[1])
            if project and task:
                task["show_in_gantt"] = visible
                if visible:
                    project["show_in_gantt"] = True
                    self.gantt.expanded.add(project["id"])

        self.store.save()
        self.update_visibility_button()
        self.gantt.rebuild()

    def manage_hint_settings(self):
        settings = self.store.data["settings"]
        dialog = HintSettingsDialog(
            settings.get(
                "gantt_styles",
                DEFAULT_GANTT_STYLES,
            ),
            settings.get(
                "gantt_labels",
                DEFAULT_LABEL_OPTIONS,
            ),
            self,
        )
        if dialog.exec():
            styles, labels = dialog.result()
            settings["gantt_styles"] = styles
            settings["gantt_labels"] = labels
            self.gantt.styles = copy.deepcopy(styles)
            self.gantt.label_options = copy.deepcopy(labels)
            self.store.save()
            self.gantt.body.update()

    def save_settings(self):
        settings = self.store.data["settings"]
        settings["exclude_weekends"] = (
            self.exclude_weekends.isChecked()
        )
        settings["exclude_holidays"] = (
            self.exclude_holidays.isChecked()
        )
        self.store.save()
        self.refresh_table()
        self.gantt.body.update()

    def manage_holidays(self):
        dialog = HolidayDialog(
            self.store.data["holidays"],
            self,
        )
        if dialog.exec():
            self.store.data["holidays"] = dialog.result()
            self.store.save()
            self.refresh_table()
            self.gantt.body.update()

    def on_status_changed(self, value):
        self.gantt.set_status_filter(value)
        self.apply_table_filter()
        self.update_visibility_button()

    def range_dates(self):
        today = date.today()
        label = self.range_combo.currentText()

        if label == "當週":
            start = today - timedelta(
                days=today.weekday()
            )
            return start, start + timedelta(days=6)

        if label == "當月":
            start = today.replace(day=1)
            return (
                start,
                add_months(start, 1)
                - timedelta(days=1),
            )

        if label == "今年":
            return (
                date(today.year, 1, 1),
                date(today.year, 12, 31),
            )

        if label == "自訂":
            return (
                self.custom_start,
                self.custom_end,
            )

        values = [
            parse_date(task.get(key))
            for project in self.store.data["projects"]
            for task in project["tasks"]
            for key in ("start", "end")
        ]
        values = [value for value in values if value]

        return (
            (min(values), max(values))
            if values
            else (today, today)
        )

    def default_zoom(self, start, end):
        label = self.range_combo.currentText()

        if label == "當週":
            return "日"
        if label == "當月":
            return "週"
        if label == "今年":
            return "季"
        if label == "全部":
            return "年"

        span = (end - start).days + 1
        if span <= 14:
            return "日"
        if span <= 120:
            return "週"
        if span <= 240:
            return "月"
        if span <= 550:
            return "季"
        if span <= 1100:
            return "半年"
        return "年"

    def refresh_gantt_range(self, reset_zoom=False):
        start, end = self.range_dates()
        if reset_zoom:
            self.gantt.zoom = self.default_zoom(
                start,
                end,
            )
            self.gantt.expanded_groups.clear()
        self.gantt.set_range(start, end)

    def change_range(self, _index=None):
        if self.range_combo.currentText() == "自訂":
            dialog = QDialog(self)
            dialog.setWindowTitle("自訂日期範圍")
            layout = QVBoxLayout(dialog)
            form = QFormLayout()

            start_edit = QDateEdit()
            end_edit = QDateEdit()
            for edit, value in (
                (start_edit, self.custom_start),
                (end_edit, self.custom_end),
            ):
                edit.setCalendarPopup(True)
                edit.setDisplayFormat("yyyy-MM-dd")
                edit.setDate(
                    QDate(
                        value.year,
                        value.month,
                        value.day,
                    )
                )

            form.addRow("開始日期：", start_edit)
            form.addRow("結束日期：", end_edit)
            layout.addLayout(form)

            buttons = QDialogButtonBox(
                QDialogButtonBox.Ok
                | QDialogButtonBox.Cancel
            )
            buttons.accepted.connect(dialog.accept)
            buttons.rejected.connect(dialog.reject)
            layout.addWidget(buttons)

            if not dialog.exec():
                self.range_combo.setCurrentText(
                    self.previous_range
                )
                return

            a = start_edit.date()
            b = end_edit.date()
            start = date(
                a.year(),
                a.month(),
                a.day(),
            )
            end = date(
                b.year(),
                b.month(),
                b.day(),
            )

            if end < start:
                QMessageBox.warning(
                    self,
                    "日期錯誤",
                    "結束日期不可早於開始日期。",
                )
                self.range_combo.setCurrentText(
                    self.previous_range
                )
                return

            self.custom_start = start
            self.custom_end = end

        self.previous_range = (
            self.range_combo.currentText()
        )
        self.refresh_gantt_range(reset_zoom=True)

    def refresh_all(self, keep=None, scroll_value=None):
        self.refresh_table(keep, scroll_value)
        self.gantt.set_status_filter(
            self.status_combo.currentText()
        )
        self.refresh_gantt_range()
        if keep:
            self.gantt.jump_to(keep)

    def refresh_table(self, keep=None, scroll_value=None):
        self.table.blockSignals(True)
        self.table.setRowCount(0)

        settings = self.store.data["settings"]
        holidays = self.store.data["holidays"]

        for p_index, project in enumerate(
            self.store.data["projects"],
            1,
        ):
            start, end = project_dates(project)

            self.add_row(
                ("project", project["id"]),
                project.get("show_in_gantt", True),
                str(p_index),
                project.get("name", ""),
                start.isoformat() if start else "",
                end.isoformat() if end else "",
                duration_text(
                    start.isoformat() if start else "",
                    end.isoformat() if end else "",
                    settings,
                    holidays,
                ),
                progress_label(
                    average_progress(project)
                ),
                record_status(project, True),
                project.get("notes", ""),
                True,
            )

            if project["id"] in self.table_expanded:
                for t_index, task in enumerate(
                    project["tasks"],
                    1,
                ):
                    self.add_row(
                        ("task", task["id"]),
                        task.get("show_in_gantt", True),
                        f"{p_index}-{t_index}",
                        task.get("name", ""),
                        task.get("start") or "未設定",
                        task.get("end") or "未設定",
                        duration_text(
                            task.get("start", ""),
                            task.get("end", ""),
                            settings,
                            holidays,
                        ),
                        f"{int(task.get('progress', 0))}%",
                        record_status(task, False),
                        task.get("notes", ""),
                        False,
                    )

        self.table.blockSignals(False)

        projects = self.store.data["projects"]
        self.table_all_button.set_expanded(
            bool(projects)
            and all(
                p["id"] in self.table_expanded
                for p in projects
            )
        )

        self.apply_table_filter()
        self.update_visibility_button()

        if keep:
            row = self.row_for(keep)
            if row is not None:
                self.table.selectRow(row)
                self.table.setCurrentCell(row, 1)

        if scroll_value is not None:
            self.table.verticalScrollBar().setValue(
                scroll_value
            )

        self.position_header_controls()

    def add_row(
        self,
        record,
        checked,
        number,
        name,
        start,
        end,
        duration,
        progress,
        state,
        notes,
        is_project,
    ):
        row = self.table.rowCount()
        self.table.insertRow(row)
        self.table.setRowHeight(row, 38)

        holder = QWidget()
        layout = QHBoxLayout(holder)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setAlignment(Qt.AlignCenter)

        checkbox = QCheckBox()
        checkbox.setFixedSize(20, 20)
        checkbox.setFont(
            QFont(FONT_FAMILY, 9, QFont.Bold)
        )
        checkbox.setChecked(bool(checked))
        checkbox.stateChanged.connect(
            lambda value, rec=record:
            self.set_visibility(
                rec,
                value == Qt.Checked,
            )
        )
        layout.addWidget(checkbox)
        self.table.setCellWidget(row, 0, holder)

        values = [
            number,
            "",
            start,
            end,
            duration,
            progress,
            state,
            notes,
        ]

        for column, value in enumerate(values, 1):
            item = QTableWidgetItem(str(value))
            item.setData(Qt.UserRole, record)
            item.setFont(QFont(FONT_FAMILY, 9))

            if column in (1, 3, 4, 5, 6, 7):
                item.setTextAlignment(Qt.AlignCenter)

            if is_project:
                item.setBackground(
                    QColor("#DDE8F5")
                )
                item.setFont(
                    QFont(
                        FONT_FAMILY,
                        9,
                        QFont.Bold,
                    )
                )

            if column == 8 and value:
                item.setToolTip(str(value))

            self.table.setItem(
                row,
                column,
                item,
            )

        if is_project:
            arrow = TriangleButton(
                record[1] in self.table_expanded
            )
            arrow.clicked.connect(
                lambda _checked=False, project_id=record[1]:
                self.toggle_table_project(project_id)
            )

            label = QLabel(str(name))
            label.setFont(
                QFont(FONT_FAMILY, 9, QFont.Bold)
            )

            widget = QWidget()
            label_layout = QHBoxLayout(widget)
            label_layout.setContentsMargins(6, 0, 6, 0)
            label_layout.setSpacing(10)
            label_layout.addWidget(arrow)
            label_layout.addWidget(label, 1)
            self.table.setCellWidget(
                row,
                2,
                widget,
            )
        else:
            item = QTableWidgetItem(str(name))
            item.setData(Qt.UserRole, record)
            item.setFont(QFont(FONT_FAMILY, 9))
            item.setTextAlignment(
                Qt.AlignVCenter | Qt.AlignLeft
            )
            self.table.setItem(row, 2, item)

    def apply_table_filter(self, _text=None):
        selected = self.status_combo.currentText()

        for row in range(self.table.rowCount()):
            item = self.table.item(row, 1)
            if not item:
                continue

            record = item.data(Qt.UserRole)
            if not record:
                continue

            if record[0] == "project":
                value = self.store.project(record[1])
                state = (
                    record_status(value, True)
                    if value
                    else "未設定"
                )
            else:
                _project, value = self.store.task(
                    record[1]
                )
                state = (
                    record_status(value, False)
                    if value
                    else "未設定"
                )

            self.table.setRowHidden(
                row,
                selected != "全部"
                and state != selected,
            )

    def row_for(self, record):
        for row in range(self.table.rowCount()):
            item = self.table.item(row, 1)
            if item and item.data(Qt.UserRole) == record:
                return row
        return None

    def selected_record(self):
        row = self.table.currentRow()
        item = (
            self.table.item(row, 1)
            if row >= 0
            else None
        )
        return item.data(Qt.UserRole) if item else None

    def table_item_clicked(self, item):
        record = item.data(Qt.UserRole)
        if (
            record
            and record[0] == "project"
            and item.column() == 2
        ):
            self.toggle_table_project(record[1])

    def toggle_table_project(self, project_id):
        if project_id in self.table_expanded:
            self.table_expanded.remove(project_id)
        else:
            self.table_expanded.add(project_id)
        self.refresh_table(
            ("project", project_id)
        )

    def toggle_all_table(self):
        ids = {
            project["id"]
            for project in self.store.data["projects"]
        }
        if ids and ids.issubset(self.table_expanded):
            self.table_expanded.difference_update(ids)
        else:
            self.table_expanded.update(ids)
        self.refresh_table()

    def table_right_click(self, point):
        item = self.table.itemAt(point)
        if item:
            self.table.selectRow(item.row())
            self.edit_selected()

    def add_project(self):
        dialog = RecordDialog(
            is_project=True,
            parent=self,
        )
        if dialog.exec():
            project = dialog.result()
            project["tasks"] = []
            self.store.data["projects"].append(project)
            self.store.save()
            self.refresh_all(
                ("project", project["id"])
            )

    def add_task(self):
        selected = self.selected_record()
        project = None

        if selected:
            if selected[0] == "project":
                project = self.store.project(selected[1])
            else:
                project = self.store.task(selected[1])[0]

        if project is None and self.store.data["projects"]:
            project = self.store.data["projects"][0]

        if project is None:
            QMessageBox.information(
                self,
                "先新增項目",
                "請先新增一個項目。",
            )
            return

        dialog = RecordDialog(
            is_project=False,
            parent=self,
        )
        if dialog.exec():
            task = dialog.result()
            project["tasks"].append(task)
            self.table_expanded.add(project["id"])
            self.store.save()
            self.refresh_all(
                ("task", task["id"])
            )

    def edit_record(self, record):
        kind, record_id = record

        if kind == "project":
            self.table_expanded.add(record_id)
        else:
            project, _task = self.store.task(record_id)
            if project:
                self.table_expanded.add(project["id"])

        self.refresh_table(record)
        row = self.row_for(record)
        if row is not None:
            self.table.selectRow(row)
        self.edit_selected()

    def edit_selected(self):
        record = self.selected_record()
        if not record:
            QMessageBox.information(
                self,
                "請先選取",
                "請先選取項目或細項。",
            )
            return

        if record[0] == "project":
            original = self.store.project(record[1])
            if not original:
                return

            dialog = RecordDialog(
                original,
                True,
                self,
            )
            if dialog.exec():
                updated = dialog.result()
                original.update({
                    "name": updated["name"],
                    "planned": updated["planned"],
                    "notes": updated["notes"],
                })
        else:
            _project, original = self.store.task(record[1])
            if not original:
                return

            dialog = RecordDialog(
                original,
                False,
                self,
            )
            if dialog.exec():
                original.update(dialog.result())

        self.store.save()
        self.refresh_all(record)

    def delete_selected(self):
        record = self.selected_record()
        if not record:
            return

        answer = QMessageBox.question(
            self,
            "確認刪除",
            "確定刪除選取資料？",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if answer != QMessageBox.Yes:
            return

        if record[0] == "project":
            self.store.data["projects"] = [
                project
                for project in self.store.data["projects"]
                if project["id"] != record[1]
            ]
            self.table_expanded.discard(record[1])
            self.gantt.expanded.discard(record[1])
        else:
            project, task = self.store.task(record[1])
            if project and task:
                project["tasks"].remove(task)

        self.store.save()
        self.refresh_all()

    def toggle_move_mode(self):
        if self.move_preview_projects is None:
            record = self.selected_record()
            if not record:
                QMessageBox.information(
                    self,
                    "請先選取",
                    "請先選取要移動的資料。",
                )
                return

            self.move_preview_projects = copy.deepcopy(
                self.store.data["projects"]
            )
            self.move_preview_record = record
            self.move_button.setText("取消移動")
            self.confirm_button.setEnabled(True)

            for button in self.direction_buttons.values():
                button.setEnabled(True)

            self.update_move_status()
        else:
            self.cancel_move_preview()

    def cancel_move_preview(self):
        self.move_preview_projects = None
        self.move_preview_record = None
        self.move_button.setText("移動")
        self.confirm_button.setEnabled(False)

        for button in self.direction_buttons.values():
            button.setEnabled(False)

        self.move_status.setText("")

    def preview_move(self, direction):
        if self.move_preview_projects is None:
            return

        ok, message, record = self.apply_move(
            self.move_preview_projects,
            self.move_preview_record,
            direction,
        )
        if not ok:
            QMessageBox.information(
                self,
                "無法移動",
                message,
            )
            return

        self.move_preview_record = record
        self.update_move_status()

    def update_move_status(self):
        kind, record_id = self.move_preview_record

        if kind == "project":
            item = next(
                (
                    project
                    for project in self.move_preview_projects
                    if project["id"] == record_id
                ),
                None,
            )
            if not item:
                return
            location = str(
                self.move_preview_projects.index(item) + 1
            )
        else:
            owner = next(
                (
                    project
                    for project in self.move_preview_projects
                    if any(
                        task["id"] == record_id
                        for task in project["tasks"]
                    )
                ),
                None,
            )
            if not owner:
                return
            item = next(
                task
                for task in owner["tasks"]
                if task["id"] == record_id
            )
            location = (
                f"{self.move_preview_projects.index(owner) + 1}"
                f"-"
                f"{owner['tasks'].index(item) + 1}"
            )

        self.move_status.setText(
            f"預覽位置：{location}｜"
            f"{item.get('name', '')}"
        )

    @staticmethod
    def apply_move(projects, record, direction):
        kind, record_id = record

        if kind == "project":
            index = next(
                (
                    i
                    for i, project in enumerate(projects)
                    if project["id"] == record_id
                ),
                -1,
            )
            if index < 0:
                return False, "找不到項目。", record

            if direction in ("up", "down"):
                target = (
                    index
                    + (-1 if direction == "up" else 1)
                )
                if not 0 <= target < len(projects):
                    return (
                        False,
                        "已到清單邊界。",
                        record,
                    )

                projects[index], projects[target] = (
                    projects[target],
                    projects[index],
                )
                return True, "", record

            if direction == "right":
                project = projects[index]
                if project.get("tasks"):
                    return (
                        False,
                        "此項目含有細項，不能直接降為細項。",
                        record,
                    )
                if index == 0:
                    return (
                        False,
                        "第一個項目沒有上一個項目可歸屬。",
                        record,
                    )

                parent = projects[index - 1]
                task = {
                    "id": project["id"],
                    "name": project["name"],
                    "start": "",
                    "end": "",
                    "progress": 0,
                    "planned": project.get("planned", False),
                    "show_in_gantt": project.get(
                        "show_in_gantt",
                        True,
                    ),
                    "notes": project.get("notes", ""),
                }
                parent["tasks"].append(task)
                projects.pop(index)
                return (
                    True,
                    "",
                    ("task", task["id"]),
                )

            return (
                False,
                "項目不能升為更高層級。",
                record,
            )

        owner = next(
            (
                project
                for project in projects
                if any(
                    task["id"] == record_id
                    for task in project["tasks"]
                )
            ),
            None,
        )
        if not owner:
            return False, "找不到細項。", record

        task = next(
            task
            for task in owner["tasks"]
            if task["id"] == record_id
        )
        index = owner["tasks"].index(task)

        if direction in ("up", "down"):
            target = (
                index
                + (-1 if direction == "up" else 1)
            )
            if not 0 <= target < len(owner["tasks"]):
                return (
                    False,
                    "已到細項清單邊界。",
                    record,
                )

            owner["tasks"][index], owner["tasks"][target] = (
                owner["tasks"][target],
                owner["tasks"][index],
            )
            return True, "", record

        if direction == "left":
            promoted = {
                "id": task["id"],
                "name": task["name"],
                "planned": task.get("planned", False),
                "show_in_gantt": task.get(
                    "show_in_gantt",
                    True,
                ),
                "notes": task.get("notes", ""),
                "tasks": [],
            }
            projects.insert(
                projects.index(owner) + 1,
                promoted,
            )
            owner["tasks"].remove(task)
            return (
                True,
                "",
                ("project", promoted["id"]),
            )

        return (
            False,
            "細項已是最低層級。",
            record,
        )

    def confirm_move(self):
        if self.move_preview_projects is None:
            return

        scroll = self.table.verticalScrollBar().value()
        self.store.data["projects"] = (
            self.move_preview_projects
        )
        record = self.move_preview_record

        if record[0] == "task":
            project, _task = self.store.task(record[1])
            if project:
                self.table_expanded.add(project["id"])

        self.store.save()
        self.cancel_move_preview()
        self.refresh_all(record, scroll)

    def open_search(self):
        dialog = SearchDialog(
            self.store.data["projects"],
            self,
        )
        if dialog.exec():
            result = dialog.selected_result()
            if result:
                self.jump_to_result(result)

    def jump_to_result(self, result):
        if result["kind"] == "project":
            record = ("project", result["id"])
        else:
            record = ("task", result["id"])
            self.table_expanded.add(
                result["project_id"]
            )
            self.gantt.expanded.add(
                result["project_id"]
            )

        self.refresh_table(record)
        self.gantt.rebuild()
        self.gantt.jump_to(record)

        row = self.row_for(record)
        if row is not None:
            self.table.selectRow(row)
            self.table.scrollToItem(
                self.table.item(row, 1),
                QTableWidget.PositionAtCenter,
            )

    def export_excel(self):
        filename, _ = QFileDialog.getSaveFileName(
            self,
            "匯出工作進度",
            str(
                APP_DIR
                / f"工作進度_{date.today().isoformat()}.xlsx"
            ),
            "Excel (*.xlsx)",
        )
        if not filename:
            return
        if not filename.lower().endswith(".xlsx"):
            filename += ".xlsx"

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "工作進度"
        sheet.append([
            "排序",
            "項目",
            "項目開始",
            "項目結束",
            "項目工期",
            "項目進度",
            "項目狀態",
            "細項",
            "開始日期",
            "結束日期",
            "細項工期",
            "進度",
            "細項狀態",
            "備註",
        ])

        for cell in sheet[1]:
            cell.fill = PatternFill(
                "solid",
                fgColor="4472C4",
            )
            cell.font = ExcelFont(
                name=FONT_FAMILY,
                color="FFFFFF",
                bold=True,
            )
            cell.alignment = Alignment(
                horizontal="center",
            )

        settings = self.store.data["settings"]
        holidays = self.store.data["holidays"]

        for p_index, project in enumerate(
            self.store.data["projects"],
            1,
        ):
            start, end = project_dates(project)
            avg = average_progress(project)

            if not project["tasks"]:
                sheet.append([
                    p_index,
                    project["name"],
                    start.isoformat() if start else "",
                    end.isoformat() if end else "",
                    duration_text(
                        start,
                        end,
                        settings,
                        holidays,
                    ),
                    progress_label(avg),
                    record_status(project, True),
                    "",
                    "",
                    "",
                    "",
                    "",
                    "",
                    project.get("notes", ""),
                ])

            for t_index, task in enumerate(
                project["tasks"],
                1,
            ):
                first = t_index == 1
                sheet.append([
                    p_index
                    if first
                    else f"{p_index}-{t_index}",
                    project["name"] if first else "",
                    start.isoformat()
                    if start and first
                    else "",
                    end.isoformat()
                    if end and first
                    else "",
                    duration_text(
                        start,
                        end,
                        settings,
                        holidays,
                    )
                    if first
                    else "",
                    progress_label(avg)
                    if first
                    else "",
                    record_status(project, True)
                    if first
                    else "",
                    task.get("name", ""),
                    task.get("start", ""),
                    task.get("end", ""),
                    duration_text(
                        task.get("start", ""),
                        task.get("end", ""),
                        settings,
                        holidays,
                    ),
                    f"{int(task.get('progress', 0))}%",
                    record_status(task, False),
                    task.get("notes", ""),
                ])

        widths = [
            10,
            28,
            15,
            15,
            16,
            13,
            14,
            40,
            15,
            15,
            16,
            10,
            14,
            35,
        ]

        for index, width in enumerate(widths, 1):
            sheet.column_dimensions[
                get_column_letter(index)
            ].width = width

        for row in sheet.iter_rows():
            for cell in row:
                cell.font = ExcelFont(
                    name=FONT_FAMILY,
                )
                cell.alignment = Alignment(
                    vertical="top",
                    wrap_text=True,
                )

        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions

        try:
            workbook.save(filename)
        except Exception as error:
            QMessageBox.critical(
                self,
                "匯出失敗",
                str(error),
            )
            return

        QMessageBox.information(
            self,
            "匯出完成",
            str(filename),
        )


def main():
    app = QApplication(sys.argv)
    app.setApplicationName("工作進度管理工具")
    app.setFont(QFont(FONT_FAMILY, 9))

    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
