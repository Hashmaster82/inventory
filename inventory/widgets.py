from datetime import datetime

from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
)

from .models import ISSUED, LABELS, RETIRED, STOCK


def display(key, value):
    if value is None:
        return ""
    if key == "recorded":
        return datetime.fromisoformat(value).strftime("%d.%m.%Y %H:%M:%S")
    if key in ("day", "date", "checked", "purchase") and value:
        return datetime.fromisoformat(value).strftime("%d.%m.%Y")
    return str(value)


class Grid(QAbstractTableModel):
    def __init__(self):
        super().__init__()
        self.keys = []
        self.rows = []

    def reset(self, keys, rows):
        self.beginResetModel()
        self.rows = rows
        self.keys = keys
        self.endResetModel()

    def rowCount(self, parent=QModelIndex()):
        return len(self.rows)

    def columnCount(self, parent=QModelIndex()):
        return len(self.keys)

    def headerData(self, section, orientation, role):
        if role == Qt.DisplayRole and orientation == Qt.Horizontal:
            return LABELS.get(self.keys[section], self.keys[section])

    def data(self, index, role):
        if index.isValid() and self.keys[index.column()] == "status":
            if role == Qt.BackgroundRole:
                return QColor(
                    {STOCK: "#d5f4e7", ISSUED: "#d7ecff", RETIRED: "#fbe5cd"}.get(
                        self.rows[index.row()]["status"], "#ffffff"
                    )
                )
            if role == Qt.ForegroundRole:
                return QColor("#12364c")
        if index.isValid() and role in (Qt.DisplayRole, Qt.ToolTipRole, Qt.UserRole):
            key = self.keys[index.column()]
            value = self.rows[index.row()].get(key)
            if role == Qt.UserRole:
                return value
            return display(key, value)

    def export(self, visible):
        keys = [self.keys[i] for i in visible]
        return [LABELS.get(k, k) for k in keys], [
            [display(k, row.get(k)) for k in keys] for row in self.rows
        ]


def form(parent, title, fields, initial=None, choices=None, submit=None):
    dialog = QDialog(parent)
    dialog.setWindowTitle(title)
    dialog.setMinimumWidth(440)
    layout = QFormLayout(dialog)
    inputs = {}
    for key in fields:
        value = display(key, (initial or {}).get(key))
        if choices and key in choices:
            widget = QComboBox()
            widget.addItems(choices[key])
            if value:
                widget.setCurrentText(value)
        elif key == "comments":
            widget = QPlainTextEdit(value)
            widget.setMaximumHeight(105)
        else:
            widget = QLineEdit(value)
            if key in ("day", "date", "purchase"):
                widget.setPlaceholderText("ДД.ММ.ГГГГ")
        widget.setObjectName(key)
        inputs[key] = widget
        layout.addRow(LABELS.get(key, key), widget)
    if "serial_number" in inputs and "number" in inputs:
        serial = inputs["serial_number"]
        number = inputs["number"]
        previous = serial.text().strip()

        def follow_serial(value):
            nonlocal previous
            if number.text().strip() in ("", previous):
                number.setText(value.strip())
            previous = value.strip()

        follow_serial(serial.text())
        serial.textChanged.connect(follow_serial)
        number.setPlaceholderText("По умолчанию совпадает с серийным")
        number.editingFinished.connect(lambda: follow_serial(serial.text()))
    buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
    buttons.button(QDialogButtonBox.Save).setText("Сохранить")
    buttons.button(QDialogButtonBox.Cancel).setText("Отмена")
    result = {}

    def accept():
        for key, w in inputs.items():
            result[key] = (
                w.currentText()
                if isinstance(w, QComboBox)
                else w.toPlainText()
                if isinstance(w, QPlainTextEdit)
                else w.text()
            ).strip()
        try:
            if submit:
                submit(result)
        except Exception as exc:
            QMessageBox.warning(dialog, "Не удалось сохранить", str(exc))
            return
        dialog.accept()

    buttons.accepted.connect(accept)
    buttons.rejected.connect(dialog.reject)
    layout.addRow(buttons)
    return result if dialog.exec() else None


def button(text, fn, primary=False):
    widget = QPushButton(text)
    if primary:
        widget.setObjectName("primary")
    widget.setCursor(Qt.PointingHandCursor)
    widget.clicked.connect(lambda: fn())
    return widget


def label(text, kind=""):
    widget = QLabel(text)
    widget.setTextFormat(Qt.PlainText)
    widget.setObjectName(kind)
    return widget


def style(dark):
    base, card, ink, line, muted, selected = (
        ("#101926", "#182536", "#edf4ff", "#30435b", "#a9bdd3", "#284b70")
        if dark
        else ("#f3f6fa", "#ffffff", "#172b44", "#d9e2ec", "#526881", "#dcecff")
    )
    return f"""
    QWidget {{background:{base};color:{ink};font:10pt 'Segoe UI';}}
    QLabel#title {{font-size:21pt;font-weight:700;}}
    QLabel#metric {{font-size:19pt;font-weight:700;color:#167cbb;background:{card};}}
    QLabel#muted,QStatusBar {{color:{muted};}}
    QFrame#card,QFrame#card QLabel {{background:{card};border-radius:10px;}}
    QWidget#rail,QLabel#brand,QListWidget {{background:#112944;color:#e7f2ff;border:0;}}
    QLabel#brand {{font-size:16pt;font-weight:700;padding:16px;}}
    QListWidget::item {{padding:11px 15px;margin:2px 8px;border-radius:6px;}}
    QListWidget::item:selected {{background:#235888;color:white;}}
    QPushButton,QLineEdit,QComboBox,QPlainTextEdit,QDateEdit {{background:{card};border:1px solid {line};border-radius:6px;padding:7px;}}
    QPushButton:hover {{border-color:#3582ce;}}
    QPushButton#primary {{background:#1167bf;color:white;border-color:#1167bf;font-weight:600;}}
    QPushButton#primary:hover {{background:#08559f;}}
    QTableView {{background:{card};alternate-background-color:{base};border:1px solid {line};selection-background-color:{selected};selection-color:{ink};}}
    QHeaderView::section {{background:{card};font-weight:600;color:{muted};padding:9px;border:0;border-bottom:1px solid {line};}}
    QMenu::item:selected {{background:{selected};}}
    QProgressBar {{background:{line};border:none;border-radius:4px;}}
    QProgressBar::chunk {{background:#238a95;border-radius:4px;}}
    """
