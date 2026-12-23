import json
import logging
import sys
from logging.handlers import RotatingFileHandler
from pathlib import Path

from PySide6.QtCore import QSettings, QStandardPaths
from PySide6.QtWidgets import QApplication, QFileDialog, QMessageBox

from inventory.backup import restore
from inventory.models import ROOT
from inventory.window import Window


def main():
    app = QApplication(sys.argv)
    app.setApplicationName("Inventory3")
    app.setStyle("Fusion")
    if "--smoke-test" in sys.argv:
        from tempfile import TemporaryDirectory

        with TemporaryDirectory() as tmp:
            window = Window(
                Path(tmp) / "test.sqlite3",
                True,
                QSettings(str(Path(tmp) / "test.ini"), QSettings.IniFormat),
            )
            window.show()
            app.processEvents()
            window.close()
        return 0
    folder = Path(QStandardPaths.writableLocation(QStandardPaths.AppLocalDataLocation))
    folder.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        handlers=[
            RotatingFileHandler(
                folder / "inventory.log", maxBytes=500000, backupCount=3, encoding="utf8"
            )
        ]
    )

    def error(kind, exc, tb):
        logging.error("Inventory", exc_info=(kind, exc, tb))
        QMessageBox.warning(None, "Операция прервана", str(exc))

    sys.excepthook = error
    settings = QSettings("Inventory", "Inventory3")
    path = settings.value("database", str(folder / "inventory.sqlite3"))
    create = not settings.contains("database") and not Path(path).exists()
    legacy = ""
    try:
        legacy = json.loads((ROOT / "settings.json").read_text("utf-8-sig")).get(
            "data_directory", ""
        )
    except (OSError, ValueError):
        pass
    while True:
        try:
            window = Window(path, create, settings, legacy)
            break
        except Exception as exc:
            choice = QMessageBox.question(
                None,
                "Не удалось открыть базу",
                str(exc) + "\nДа — открыть другую базу. Нет — восстановить копию.",
                QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel,
                QMessageBox.Cancel,
            )
            if choice == QMessageBox.Cancel:
                return 1
            path = QFileDialog.getOpenFileName(
                None, "Выберите базу или копию", "", "SQLite (*.sqlite3)"
            )[0]
            if not path:
                return 1
            create = False
            if choice == QMessageBox.No:
                target = QFileDialog.getSaveFileName(
                    None, "Новый файл базы", "restored.sqlite3", "SQLite (*.sqlite3)"
                )[0]
                if not target:
                    return 1
                path = str(restore(path, target))
    window.show()
    try:
        window.copy(True)
    except Exception as exc:
        QMessageBox.warning(window, "Ошибка ежедневного копирования", str(exc))
    if create and legacy:
        QMessageBox.information(
            window,
            "Перенос базы",
            "Создана локальная база. Для переноса старых данных выберите Настройки → Перенести JSON из Inventory 2.",
        )
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
