from pathlib import Path

from PySide6.QtWidgets import QFileDialog, QInputDialog, QMessageBox

from . import exchange
from .backup import backup, relocate, restore
from .models import ADMIN, EDIT, FIELDS, ISSUED, READ, RETIRED, STOCK, today
from .widgets import form

CATALOG = {
    "employees": ["name", "department", "position"],
    "types": ["name"],
    "users": ["login", "role"],
}


def confirm(window, text):
    return (
        QMessageBox.question(
            window, "Подтверждение", text, QMessageBox.Yes | QMessageBox.No, QMessageBox.No
        )
        == QMessageBox.Yes
    )


class Actions:
    def selected(self, many=False):
        rows = [self.grid.rows[i.row()] for i in self.table.selectionModel().selectedRows()]
        if not rows or (not many and len(rows) != 1):
            raise ValueError("Выберите строки" if many else "Выберите одну строку")
        return rows if many else rows[0]

    def names(self, table):
        return sorted(r["name"] for r in self.store.rows(f"select name from {table}"))

    def releases(self):
        import webbrowser

        webbrowser.open("https://github.com/Hashmaster82/inventory/releases/latest")

    def ticket(self):
        import webbrowser
        from urllib.parse import urlsplit

        row = self.selected()
        initial = self.store.rows("select url from tickets where asset=?", (row["id"],))
        link = initial[0]["url"] if initial else ""
        if self.store.role != READ:

            def save(data):
                url = data["link"]
                parts = urlsplit(url)
                if url and (parts.scheme != "https" or not parts.hostname or parts.username):
                    raise ValueError("Укажите HTTPS-ссылку на заявку")
                with self.store.change(f"Ссылка на заявку #{row['id']}"):
                    self.store.db.execute(
                        "insert or replace into tickets(asset,url) values (?,?)", (row["id"], url)
                    )

            data = form(self, "Система заявок", ["link"], {"link": link}, submit=save)
            if not data:
                return
            link = data["link"]
            self.refresh()
        if (
            link
            and urlsplit(link).scheme == "https"
            and confirm(self, "Открыть в браузере? " + link)
        ):
            webbrowser.open(link)

    def computer(self):
        from .system_info import local_pc

        info = local_pc()
        self.nav.setCurrentRow(1)
        self.edit(True, info)

    def edit(self, new=False, initial=None):
        row = (initial or {}) if new else self.selected()
        if self.page in CATALOG:
            key = row.get("id", row.get("login"))
            form(
                self,
                self.title.text(),
                CATALOG[self.page],
                row,
                {"role": [READ, EDIT, ADMIN]},
                lambda data: self.store.catalog(self.page, data, key),
            )
        elif self.page == "items":
            choices = {
                "equipment_type": self.names("types"),
                "assignment": [""] + self.names("employees"),
                "status": ["", STOCK, ISSUED, RETIRED],
            }

            def save(data):
                if data["assignment"] != row.get("assignment", "") and data["status"] == row.get(
                    "status"
                ):
                    data["status"] = ISSUED if data["assignment"] else STOCK
                self.store.save(data, row.get("id"))

            form(
                self,
                "Добавить оборудование" if new else "Карточка оборудования",
                FIELDS,
                row or {"date": today()},
                choices,
                save,
            )
        self.refresh()

    def remove(self):
        if self.page in CATALOG:
            row = self.selected()
            if confirm(self, "Удалить запись из справочника?"):
                self.store.catalog(
                    self.page,
                    {k: row[k] for k in CATALOG[self.page]},
                    row.get("id", row.get("login")),
                    True,
                )
        else:
            keys = [r["id"] for r in self.selected(True)]
            deleted = int(self.page != "trash")
            if confirm(
                self, ("Переместить в корзину" if deleted else "Восстановить") + f" ({len(keys)})?"
            ):
                self.store.batch(keys, {"deleted": deleted})
        self.refresh()

    def bulk(self, transfer=False):
        keys = [r["id"] for r in self.selected(True)]
        if transfer:

            def apply(data):
                data["status"] = ISSUED if data["assignment"] else STOCK
                self.store.batch(keys, data)

            form(
                self,
                f"Передача ({len(keys)}). Пустое поле означает возврат",
                ["assignment", "date"],
                {"date": today()},
                {"assignment": [""] + self.names("employees")},
                apply,
            )
        else:
            choice, ok = QInputDialog.getItem(
                self,
                "Изменить группу",
                "Поле",
                ["Кабинет", "Тип", "Списать", "Отметить проверку"],
                0,
                False,
            )
            if not ok:
                return
            if choice in ("Кабинет", "Тип"):
                key = "location" if choice == "Кабинет" else "equipment_type"
                form(
                    self,
                    f"Изменить ({len(keys)})",
                    [key],
                    choices={"equipment_type": self.names("types")},
                    submit=lambda data: self.store.batch(keys, data),
                )
            elif confirm(self, f"{choice} ({len(keys)})?"):
                self.store.batch(
                    keys,
                    {"checked": today()}
                    if choice == "Отметить проверку"
                    else {"assignment": "", "status": RETIRED, "date": today()},
                )
        self.refresh()

    def files(self):
        key = self.selected()["id"]
        files = self.store.rows("select id,name from attachments where asset=?", (key,))
        options = {str(r["id"]) + " · " + r["name"]: r for r in files}
        if self.store.role != READ:
            options["+ Прикрепить файл"] = None
        if not options:
            raise ValueError("Вложений нет")
        choice, ok = QInputDialog.getItem(
            self, "Вложения", "Сохранить копию или добавить файл", list(options), 0, False
        )
        if not ok:
            return
        row = options[choice]
        if row is None:
            path = QFileDialog.getOpenFileName(self, "Прикрепить файл")[0]
            if path:
                self.store.attach(key, Path(path))
        else:
            path = QFileDialog.getSaveFileName(self, "Сохранить как", Path(row["name"]).name)[0]
            if path:
                with open(path, "xb") as f:
                    f.write(
                        self.store.rows("select content from attachments where id=?", (row["id"],))[
                            0
                        ]["content"]
                    )
        self.refresh()

    def export(self, kind):
        path = QFileDialog.getSaveFileName(
            self, "Экспорт", self.title.text() + "." + kind, "*." + kind
        )[0]
        if not path:
            return
        target = Path(path)
        if (
            target.suffix.lower() != "." + kind
            or target.resolve() == self.store.path
            or (target.exists() and target.samefile(self.store.path))
        ):
            raise ValueError("Выберите файл с расширением ." + kind)
        head = self.table.horizontalHeader()
        visible = [
            head.logicalIndex(i)
            for i in range(head.count())
            if not head.isSectionHidden(head.logicalIndex(i))
        ]
        if not visible:
            raise ValueError("Выберите столбцы")
        args = self.grid.export(visible)
        if kind == "pdf":
            exchange.pdf(path, self.title.text(), *args)
        else:
            exchange.excel(path, *args)
        self.statusBar().showMessage("Сохранено · " + path, 6000)

    def load(self, old):
        if old:
            path = QFileDialog.getExistingDirectory(
                self, "Каталог с inventory.json", self.legacy_dir
            )
            if not path:
                return
            data = exchange.legacy(path)
        else:
            path = QFileDialog.getOpenFileName(self, "Импорт Excel", "", "Excel (*.xlsx)")[0]
            if not path:
                return
            data = {"rows": exchange.spreadsheet(path)}
        if confirm(
            self, f"Импортировать {len(data['rows'])} записей? Перед импортом будет создана копия."
        ):
            self.copy()
            self.store.import_rows(**data)
            self.refresh()
            QMessageBox.information(self, "Импорт", "Импорт завершён")

    def copy(self, daily=False):
        if self.store.role != ADMIN:
            return
        path = backup(self.store, self.backup_dir(), daily)
        if path:
            self.statusBar().showMessage("Копия · " + str(path), 10000)

    def backup_dir(self):
        return Path(
            self.settings.value(
                "backup/" + str(self.store.path), str(self.store.path.parent / "backups")
            )
        )

    def choose_backup(self):
        path = QFileDialog.getExistingDirectory(self, "Каталог копий", str(self.backup_dir()))
        if path:
            self.settings.setValue("backup/" + str(self.store.path), path)
            self.refresh()

    def move_database(self):
        source = self.store.path
        folder = QFileDialog.getExistingDirectory(
            self, "Локальная или сетевая папка базы", str(source.parent)
        )
        if not folder:
            return
        if not confirm(
            self,
            f"Перенести рабочую базу в {Path(folder) / source.name}?\n\n"
            "Добавьте коллег в разделе «Доступ» и сообщите им новый путь.\n"
            "Закройте другие экземпляры Inventory. Прежний файл останется "
            "как резервная копия. Изменения между файлами не синхронизируются.",
        ):
            return

        def remember(target):
            custom = self.settings.value("backup/" + str(source))
            if custom:
                self.settings.setValue("backup/" + str(target), custom)
            self.settings.setValue("database", str(target))
            self.settings.sync()
            if self.settings.status() != self.settings.Status.NoError:
                self.settings.setValue("database", str(source))
                raise OSError("Не удалось сохранить новый путь. Прежняя база остаётся активной.")

        self.store = relocate(self.store, folder, remember)
        self.refresh()
        QMessageBox.information(
            self, "Перенос завершён", f"Рабочая база теперь в файле\n{self.store.path}"
        )

    def switch(self, mode):
        options = "SQLite (*.sqlite3)"
        if mode == "restore":
            source = QFileDialog.getOpenFileName(self, "Копия", str(self.backup_dir()), options)[0]
            if not source:
                return
        if mode == "open":
            path = QFileDialog.getOpenFileName(self, "Открыть базу", "", options)[0]
        else:
            path = QFileDialog.getSaveFileName(
                self, "Новый файл базы", "inventory.sqlite3", options
            )[0]
        if not path:
            return
        if mode == "restore":
            restore(source, path)
        self.connect_store(path, mode == "new")
        self.nav.setCurrentRow(0)
        self.refresh()
        self.copy(True)
