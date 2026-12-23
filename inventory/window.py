from collections import Counter

from PySide6.QtCore import QDate, QSettings, Qt, QTimer
from PySide6.QtGui import QIcon, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QDateEdit,
    QFrame,
    QHBoxLayout,
    QLineEdit,
    QListWidget,
    QMainWindow,
    QMenu,
    QProgressBar,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from .actions import CATALOG, Actions
from .database import Store
from .models import ADMIN, ASSETS, FIELDS, ISSUED, LABELS, READ, RETIRED, STOCK
from .widgets import Grid, button, display, label, style

PAGES = {
    "overview": "Обзор",
    "items": "Оборудование",
    "employees": "Сотрудники",
    "types": "Типы техники",
    "history": "История",
    "transfers": "Передачи",
    "trash": "Корзина",
    "audit": "Журнал",
    "users": "Доступ",
    "settings": "Настройки",
}
QUERIES = {
    "items": "items where deleted=0",
    "trash": "items where deleted=1",
    "history": "history order by id desc",
    "transfers": "history where sender is not null and recipient is not null and sender<>recipient order by day desc,id desc",
    "audit": "audit order by id desc",
    "overview": "audit order by id desc limit 8",
}


def clear(layout):
    while layout.count():
        item = layout.takeAt(0)
        if item.widget():
            item.widget().deleteLater()


class Window(QMainWindow, Actions):
    def __init__(self, path, create=False, settings=None, legacy_dir=""):
        super().__init__()
        self.settings = settings or QSettings("Inventory", "Inventory3")
        self.legacy_dir = legacy_dir
        self.setWindowTitle("Inventory 3.0")
        self.setWindowIcon(QIcon(str(ASSETS / "icons/app.ico")))
        self.resize(1330, 820)
        self.setMinimumSize(980, 610)
        self.page = None
        self.dark = self.settings.value("dark", False, type=bool)
        self.setStyleSheet(style(self.dark))
        host = QWidget()
        self.setCentralWidget(host)
        main = QHBoxLayout(host)
        main.setContentsMargins(0, 0, 0, 0)
        rail = QWidget()
        rail.setObjectName("rail")
        rail.setFixedWidth(194)
        side = QVBoxLayout(rail)
        side.setContentsMargins(0, 16, 0, 16)
        side.addWidget(label("Inventory  3", "brand"))
        self.nav = QListWidget()
        self.nav.addItems(list(PAGES.values()))
        side.addWidget(self.nav)
        main.addWidget(rail)
        body = QVBoxLayout()
        body.setContentsMargins(20, 18, 24, 16)
        body.setSpacing(13)
        main.addLayout(body, 1)
        top = QHBoxLayout()
        self.title = label("", "title")
        top.addWidget(self.title, 1)
        top.addWidget(button("Обновить", self.refresh))
        self.menu = QMenu(self)
        for fmt in ("xlsx", "pdf"):
            self.menu.addAction(fmt.upper(), lambda checked=False, f=fmt: self.export(f))
        self.menu.addAction("Столбцы…", self.columns)
        self.export_btn = button("Экспорт", lambda: None)
        self.export_btn.setMenu(self.menu)
        top.addWidget(self.export_btn)
        body.addLayout(top)
        self.extra = QWidget()
        self.panel = QVBoxLayout(self.extra)
        self.panel.setContentsMargins(0, 0, 0, 0)
        body.addWidget(self.extra)
        self.tools = QHBoxLayout()
        body.addLayout(self.tools)
        self.filters = QWidget()
        bar = QHBoxLayout(self.filters)
        bar.setContentsMargins(0, 0, 0, 0)
        self.field = QComboBox()
        self.search = QLineEdit()
        self.search.setClearButtonEnabled(True)
        self.search.setPlaceholderText("Поиск по таблице   Ctrl+F")
        bar.addWidget(self.field)
        bar.addWidget(self.search, 1)
        self.start = QDateEdit(QDate(1900, 1, 1))
        self.end = QDateEdit(QDate.currentDate())
        for w in (self.start, self.end):
            w.setCalendarPopup(True)
            w.setDisplayFormat("dd.MM.yyyy")
            w.dateChanged.connect(self.filter)
            bar.addWidget(w)
        body.addWidget(self.filters)
        self.grid = Grid()
        self.table = QTableView()
        self.table.setModel(self.grid)
        self.table.verticalHeader().hide()
        self.table.verticalHeader().setDefaultSectionSize(37)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.table.setShowGrid(False)
        self.table.setAlternatingRowColors(True)
        self.table.setWordWrap(False)
        h = self.table.horizontalHeader()
        h.setSectionsMovable(True)
        h.setSectionsClickable(True)
        h.setDefaultSectionSize(165)
        h.sectionClicked.connect(self.sort)
        h.setContextMenuPolicy(Qt.CustomContextMenu)
        h.customContextMenuRequested.connect(self.columns)
        body.addWidget(self.table, 1)
        self.count = label("", "muted")
        body.addWidget(self.count)
        self.search.textChanged.connect(self.filter)
        self.field.currentIndexChanged.connect(self.filter)
        self.table.doubleClicked.connect(self.details)
        self.connect_store(path, create)
        self.nav.currentRowChanged.connect(self.navigate)
        self.nav.setCurrentRow(0)
        QShortcut(QKeySequence("Ctrl+F"), self, activated=self.search.setFocus)
        QShortcut(QKeySequence("F5"), self, activated=self.refresh)
        QShortcut(
            QKeySequence("Ctrl+N"),
            self,
            activated=lambda: (
                self.edit(True) if self.page == "items" and self.store.role != READ else None
            ),
        )
        self.daily = QTimer(self)
        self.daily.timeout.connect(lambda: self.copy(True))
        self.daily.start(3600000)

    def connect_store(self, path, create):
        store = Store(path, create)
        if hasattr(self, "store"):
            self.store.db.close()
        self.store = store
        self.settings.setValue("database", str(store.path))

    def closeEvent(self, event):
        self.save_header()
        self.store.db.close()
        event.accept()

    def save_header(self):
        if self.page and self.grid.keys:
            self.settings.setValue(
                "columns/" + self.page, self.table.horizontalHeader().saveState()
            )

    def navigate(self, index):
        self.save_header()
        self.page = list(PAGES)[index]
        self.restoring_header = True
        self.order = None
        self.search.clear()
        header = self.table.horizontalHeader()
        for i in range(header.count()):
            header.showSection(i)
            header.resizeSection(i, 165)
            header.moveSection(header.visualIndex(i), i)
        self.refresh()

    def details(self):
        if self.page == "employees":
            employee = self.selected()["name"]
            self.nav.setCurrentRow(1)
            self.field.setCurrentIndex(self.field.findData("assignment"))
            self.search.setText("=" + employee)
        elif self.page == "items" and self.store.role != READ:
            self.edit()

    def refresh(self):
        s = self.store
        p = self.page
        try:
            s.reload_shared()
        except Exception:
            # Keep navigation and data in sync even when a share disappears.
            self.data = []
            self.keys = []
            self.grid.reset([], [])
            clear(self.panel)
            clear(self.tools)
            self.title.setText("База недоступна")
            self.count.clear()
            self.filters.hide()
            self.export_btn.hide()
            self.table.hide()
            self.extra.show()
            self.panel.addWidget(button("Открыть другую базу", lambda: self.switch("open")))
            self.statusBar().showMessage("Проверьте подключение к серверу и нажмите F5")
            raise
        with s.db:
            s.db.execute("begin")
            s.role = s.get_role()
            s.revision = s.version()
            if p == "users" and s.role != ADMIN:
                p = self.page = "overview"
            self.data = s.rows("select * from " + QUERIES.get(p, p)) if p != "settings" else []
            last = s.db.execute("select max(recorded) from audit").fetchone()[0]
            if p == "overview":
                stats = s.rows("select status,equipment_type from items where deleted=0")
        self.nav.item(list(PAGES).index("users")).setHidden(s.role != ADMIN)
        self.statusBar().showMessage(
            f"{'Сеть · F5' if s.shared else 'SQLite'}   •   {s.login}   /   {s.role}     •     Последняя запись   {display('recorded', last) or '—'}"
        )
        self.title.setText(PAGES[p])
        self.extra.setVisible(p in ("overview", "settings"))
        self.filters.setVisible(p not in ("overview", "settings"))
        self.export_btn.setVisible(p != "settings")
        self.table.setVisible(p != "settings")
        self.extra.setSizePolicy(
            self.extra.sizePolicy().horizontalPolicy(),
            self.extra.sizePolicy().Policy.Expanding
            if p == "settings"
            else self.extra.sizePolicy().Policy.Preferred,
        )
        self.count.setVisible(p != "settings")
        self.start.setVisible(p in ("history", "transfers"))
        self.end.setVisible(p in ("history", "transfers"))
        clear(self.panel)
        clear(self.tools)

        def tool(title, fn, primary=False):
            self.tools.addWidget(button(title, fn, primary))

        self.tools.addStretch()
        if p == "settings":
            self.preferences()
            self.grid.reset([], [])
            return
        if p == "overview":
            self.dashboard(stats)
        if s.role != READ:
            if p in CATALOG or p == "items":
                tool("+ Добавить", lambda: self.edit(True), True)
                tool("Изменить", self.edit)
                tool("В корзину" if p == "items" else "Удалить", self.remove)
            if p == "items":
                tool("Передать", lambda: self.bulk(True))
                tool("Группа", self.bulk)
            if p == "trash":
                tool("Восстановить", self.remove, True)
        if p == "items":
            tool("Вложения", self.files)
            tool("Заявка", self.ticket)
        if p in ("items", "trash"):
            self.keys = list(
                dict.fromkeys(
                    [
                        "equipment_type",
                        "model",
                        "serial_number",
                        "status",
                        "assignment",
                        "location",
                        *FIELDS,
                        "department",
                        "checked",
                        "created_datetime",
                    ]
                )
            )
        elif p in ("history", "transfers"):
            self.keys = ["serial_number", "model", "sender", "recipient", "day", "recorded"]
        elif p in CATALOG:
            self.keys = CATALOG[p]
        else:
            self.keys = ["recorded", "login", "action"]
        if self.grid.keys != self.keys or self.field.count() == 0:
            self.field.blockSignals(True)
            self.field.clear()
            self.field.addItem("Все поля", None)
            for k in self.keys:
                self.field.addItem(LABELS[k], k)
            self.field.blockSignals(False)
        self.filter()
        if not self.restoring_header:
            return
        self.restoring_header = False
        state = self.settings.value("columns/" + p)
        if state:
            self.table.horizontalHeader().restoreState(state)
        elif p in ("overview", "audit"):
            self.table.setColumnWidth(0, 185)
            self.table.setColumnWidth(2, 550)
        elif p in ("items", "trash"):
            for i, width in enumerate([135, 145, 162, 110, 180, 120]):
                self.table.setColumnWidth(i, width)

    def sort(self, i):
        key = self.keys[i]
        self.reverse = self.order == key and not self.reverse
        self.order = key
        self.filter()

    def filter(self):
        if not hasattr(self, "data") or self.page == "settings" or not hasattr(self, "keys"):
            return
        query = self.search.text().casefold()
        field = self.field.currentData()
        keys = [field] if field else self.keys
        start, end = [w.date().toString("yyyy-MM-dd") for w in (self.start, self.end)]

        def match(row):
            if "day" in row and not start <= row["day"] <= end:
                return False
            if not query:
                return True
            values = (display(k, row.get(k)).casefold() for k in keys)
            return any(v == query[1:] if query.startswith("=") else query in v for v in values)

        rows = [r for r in self.data if match(r)]
        if self.order:
            rows.sort(key=lambda r: str(r.get(self.order) or "").casefold(), reverse=self.reverse)
        self.grid.reset(self.keys, rows)
        self.count.setText(f"Показано   {len(rows)}   из   {len(self.data)}")

    def columns(self):
        menu = QMenu(self)
        for i, k in enumerate(self.keys):
            action = menu.addAction(LABELS[k])
            action.setCheckable(True)
            action.setChecked(not self.table.isColumnHidden(i))
            action.triggered.connect(
                lambda checked, n=i: self.table.setColumnHidden(n, not checked)
            )
        menu.exec(self.cursor().pos())

    def dashboard(self, stats):
        container = QWidget()
        line = QHBoxLayout(container)
        line.setContentsMargins(0, 0, 0, 0)
        counts = Counter(r["status"] for r in stats)
        for title, total in [
            ("Всего", len(stats)),
            (ISSUED, counts[ISSUED]),
            (STOCK, counts[STOCK]),
            (RETIRED, counts[RETIRED]),
        ]:
            card = QFrame()
            card.setObjectName("card")
            box = QVBoxLayout(card)
            box.addWidget(label(title, "muted"))
            box.addWidget(label(str(total), "metric"))
            line.addWidget(card)
        self.panel.addWidget(container)
        graph = QWidget()
        bars = QVBoxLayout(graph)
        for name, total in Counter(r["equipment_type"] for r in stats).most_common(5):
            row = QHBoxLayout()
            row.addWidget(label(name), 1)
            bar = QProgressBar()
            bar.setRange(0, len(stats))
            bar.setValue(total)
            bar.setFixedHeight(9)
            bar.setTextVisible(False)
            row.addWidget(bar, 4)
            row.addWidget(label(str(total)))
            bars.addLayout(row)
        self.panel.addWidget(graph)
        if not stats:
            self.panel.addWidget(
                label("Добавьте оборудование или перенесите данные в разделе «Настройки».")
            )
        self.panel.addWidget(label("Последние операции", "muted"))

    def preferences(self):
        def add(text, fn):
            self.panel.addWidget(button(text, fn))

        def path_row(title, path):
            container = QWidget()
            row = QHBoxLayout(container)
            row.setContentsMargins(0, 0, 0, 0)
            row.addWidget(label(title, "muted"))
            field = QLineEdit(str(path))
            field.setReadOnly(True)
            field.setToolTip(str(path))
            field.setCursorPosition(len(field.text()))
            row.addWidget(field, 1)
            self.panel.addWidget(container)

        path_row("База", self.store.path)
        add("Открыть другую базу", lambda: self.switch("open"))
        add("Создать пустую базу", lambda: self.switch("new"))
        if self.store.role == ADMIN:
            add("Перенести базу в локальную или сетевую папку", self.move_database)
            path_row("Копии", self.backup_dir())
            add("Выбрать каталог копий", self.choose_backup)
            add("Создать резервную копию", self.copy)
            add("Восстановить копию в новый файл", lambda: self.switch("restore"))
            add("Перенести JSON из Inventory 2", lambda: self.load(True))
            add("Импортировать Excel", lambda: self.load(False))
        if self.store.role != READ:
            add("Добавить этот ПК по данным Windows", self.computer)
        add("Стабильный релиз на GitHub", self.releases)
        add("Светлая тема" if self.dark else "Тёмная тема", self.toggle)
        self.panel.addStretch()

    def toggle(self):
        self.dark = not self.dark
        self.settings.setValue("dark", self.dark)
        self.setStyleSheet(style(self.dark))
        self.refresh()
