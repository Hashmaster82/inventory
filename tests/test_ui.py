import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

os.environ["QT_QPA_PLATFORM"] = "offscreen"
from PySide6.QtCore import QSettings, QTimer
from PySide6.QtWidgets import QApplication, QDialogButtonBox, QLineEdit, QPlainTextEdit

from inventory.window import PAGES, Window


class UI(unittest.TestCase):
    def test_pages(self):
        app = QApplication.instance() or QApplication([])
        with tempfile.TemporaryDirectory() as tmp:
            d = Path(tmp)
            w = Window(
                d / "test.sqlite3", True, QSettings(str(d / "test.ini"), QSettings.IniFormat)
            )

            w.store.import_rows(
                [dict(serial_number="0001", equipment_type="Монитор", comments="привет" * 20)]
            )
            w.show()
            for i, page in enumerate(PAGES):
                w.nav.setCurrentRow(i)
                app.processEvents()
                self.assertEqual(w.page, page)
            w.toggle()
            w.nav.setCurrentRow(1)
            w.search.setText("0001")
            self.assertEqual(len(w.grid.rows), 1)
            w.table.selectRow(0)
            captured = []

            def save_dialog():
                dialog = app.activeModalWidget()
                captured.append(dialog.findChild(QPlainTextEdit).toPlainText())
                dialog.findChild(QDialogButtonBox).button(QDialogButtonBox.Save).click()

            QTimer.singleShot(0, save_dialog)
            w.edit()
            self.assertEqual(captured, ["привет" * 20])
            self.assertEqual(w.grid.rows[0]["comments"], captured[0])
            w.search.setText("нет")
            self.assertFalse(w.grid.rows)
            w.close()

    def test_move_and_number(self):
        app = QApplication.instance() or QApplication([])
        with tempfile.TemporaryDirectory() as tmp:
            d = Path(tmp)
            settings = QSettings(str(d / "settings.ini"), QSettings.IniFormat)
            w = Window(d / "inventory.sqlite3", True, settings)
            try:
                w.nav.setCurrentRow(1)
                numbers = []

                def fill():
                    dialog = app.activeModalWidget()
                    serial = dialog.findChild(QLineEdit, "serial_number")
                    number = dialog.findChild(QLineEdit, "number")
                    serial.setText("0001")
                    numbers.append(number.text())
                    serial.setText("0002")
                    numbers.append(number.text())
                    number.setText("ИТ-25")
                    serial.setText("0003")
                    numbers.append(number.text())
                    dialog.findChild(QDialogButtonBox).button(QDialogButtonBox.Save).click()

                QTimer.singleShot(0, fill)
                w.edit(True)
                self.assertEqual(numbers, ["0001", "0002", "ИТ-25"])
                folder = d / "Новый каталог"
                folder.mkdir()
                w.nav.setCurrentRow(list(PAGES).index("settings"))
                with (
                    patch(
                        "inventory.actions.QFileDialog.getExistingDirectory",
                        return_value=str(folder),
                    ),
                    patch("inventory.actions.confirm", return_value=True),
                    patch("inventory.actions.QMessageBox.information"),
                ):
                    w.move_database()
                # Windows TEMP may use an 8.3 alias such as RUNNER~1.
                self.assertTrue(w.store.path.samefile(folder / "inventory.sqlite3"))
                self.assertEqual(settings.value("database"), str(w.store.path))
                self.assertEqual(w.store.rows("select number from items"), [{"number": "ИТ-25"}])
                w.store.batch([1], {"location": "105"})
            finally:
                w.close()
            from inventory.database import Store

            for path, expected in [
                (d / "inventory.sqlite3", ""),
                (Path(settings.value("database")), "105"),
            ]:
                db = Store(path)
                try:
                    self.assertEqual(db.rows("select location from items")[0]["location"], expected)
                finally:
                    db.db.close()

    def test_shared_refresh_and_reconnect(self):
        app = QApplication.instance() or QApplication([])
        with (
            tempfile.TemporaryDirectory() as tmp,
            patch("inventory.shared.network_path", return_value=True),
        ):
            root = Path(tmp)
            path = root / "shared.sqlite3"
            a = Window(path, True, QSettings(str(root / "a.ini"), QSettings.IniFormat))
            b = Window(path, False, QSettings(str(root / "b.ini"), QSettings.IniFormat))
            try:
                b.nav.setCurrentRow(1)
                a.store.save(dict(equipment_type="Монитор", serial_number="001"))
                self.assertEqual(b.grid.rows, [])
                b.refresh()
                self.assertEqual(b.grid.rows[0]["number"], "001")
                self.assertIn("Сеть", b.statusBar().currentMessage())
                offline = root / "offline.sqlite3"
                path.rename(offline)
                with self.assertRaises(OSError):
                    b.refresh()
                self.assertEqual(b.grid.rows, [])
                offline.rename(path)
                b.refresh()
                app.processEvents()
                self.assertEqual(b.grid.rows[0]["number"], "001")
            finally:
                a.close()
                b.close()
