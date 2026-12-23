import sqlite3
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from inventory.backup import backup, relocate, restore
from inventory.database import Store
from inventory.exchange import excel, legacy, pdf, spreadsheet
from inventory.models import ISSUED, READ


class Cases(unittest.TestCase):
    def setUp(self):
        d = TemporaryDirectory()
        self.addCleanup(d.cleanup)
        self.dir = Path(d.name)
        self.s = self.open(self.dir / "inventory.sqlite3", True)
        self.row = dict(
            equipment_type="Монитор",
            serial_number="001",
            date="10.02.2026",
            assignment="А",
            comments="Длинный текст " * 60 + "конец",
        )

    def open(self, path, new=False):
        s = Store(path, new)
        self.addCleanup(s.db.close)
        return s

    def test_roundtrip(self):
        self.s.import_rows([self.row], employees=["Б"])
        row = self.s.rows("select * from items")[0]
        self.assertEqual(row["comments"], self.row["comments"])
        self.s.save(row | dict(serial_number="002"), row["id"])
        for person in ("Б", "А"):
            self.s.batch([1], dict(assignment=person, date=self.row["date"], status=ISSUED))
        events = self.s.rows("select * from history order by id")
        self.assertEqual(
            [(r["sender"], r["recipient"]) for r in events], [(None, "А"), ("А", "Б"), ("Б", "А")]
        )
        self.assertEqual(events[0]["serial_number"], "002")

    def test_bad_input(self):
        for data in [
            dict(date="31.02.2025"),
            dict(serial_number=" "),
            dict(assignment="", status=ISSUED),
            {},
        ]:
            with self.assertRaises(ValueError):
                self.s.import_rows([self.row, self.row | data])
            for table in ("employees", "equipment", "audit", "events"):
                self.assertFalse(self.s.rows("select * from " + table))

    def test_conflict(self):
        other = self.open(self.s.path)
        self.s.import_rows([self.row])
        with self.assertRaises(ValueError):
            other.import_rows([self.row | dict(serial_number="002")])
        self.assertEqual(
            other.rows("select serial_number from equipment"), [{"serial_number": "001"}]
        )

    def test_legacy(self):
        (self.dir / "inventory.json").write_text(
            '[{"equipment_type":"Test","serial_number":"a","assignment":"b","date":"01.01.2020"}]'
        )
        (self.dir / "history.json").write_text(
            '{"a":[{"assignment":"a","date":"01.01.2020"},{"assignment":"b","date":"01.01.2020"}]}'
        )
        self.s.import_rows(**legacy(self.dir))
        self.assertEqual(
            self.s.rows("select sender,recipient from history where id=2"),
            [dict(sender="a", recipient="b")],
        )
        with self.assertRaises(ValueError):
            self.s.import_rows(**legacy(self.dir))
        (self.dir / "inventory.json").write_text("[")
        with self.assertRaises(ValueError):
            legacy(self.dir)

    def test_backup(self):
        self.s.import_rows([self.row])
        note = self.dir / "note.txt"
        note.write_text("example")
        self.s.attach(1, note)
        folder = self.dir / "copies"
        path = backup(self.s, folder)
        self.assertIsNone(backup(self.s, folder, True))
        self.s.batch([1], {"deleted": 1})
        self.assertTrue(self.s.rows("select deleted from items")[0]["deleted"])
        with self.assertRaises(FileExistsError):
            restore(path, self.s.path)
        copy = self.open(restore(path, self.dir / "new.sqlite3"))
        self.assertFalse(copy.rows("select deleted from items")[0]["deleted"])
        self.s.batch([1], {"deleted": 0})

    def test_bad_db(self):
        file = self.dir / "bad.sqlite3"
        file.write_bytes(b"broken")
        with self.assertRaises(sqlite3.DatabaseError):
            self.open(file)
        self.assertEqual(file.read_bytes(), b"broken")

    def test_reports(self):
        data = [["Монитор", "001", "=1+2"]]
        path = self.dir / "data.xlsx"
        labels = ["Тип", "Серийный номер", "Комментарии"]
        excel(path, labels, data)
        self.assertEqual(spreadsheet(path)[0]["comments"], "=1+2")
        pdf(self.dir / "test.pdf", "Тест", labels, [["Монитор", "001", "Слово " * 2000]])
        self.assertTrue((self.dir / "test.pdf").read_bytes().startswith(b"%PDF"))

    def test_permissions(self):
        with self.s.db:
            self.s.db.execute("update users set role=?", (READ,))
        with self.assertRaises(PermissionError):
            self.s.save(self.row)

    def test_rotation(self):
        folder = self.dir / "shared"
        other = self.open(self.dir / "other" / "inventory.sqlite3", True)
        first = backup(other, folder)
        self.assertIsNotNone(backup(self.s, folder, True))
        for _ in range(30):
            backup(self.s, folder)
        self.assertTrue(first.exists())
        self.assertEqual(len(list(folder.glob("*.sqlite3"))), 31)

    def test_partial_batch_rolls_back(self):
        self.s.import_rows(
            [self.row, self.row | dict(serial_number="002", date="20.02.2026")], employees=["Б"]
        )
        with self.assertRaises(ValueError):
            self.s.batch([1, 2], dict(date="11.02.2026", assignment="Б"))
        self.assertEqual(
            self.s.rows("select distinct assignment from items"), [dict(assignment="А")]
        )
        self.assertEqual(len(self.s.rows("select * from history")), 2)

    def test_employee_ids(self):
        self.s.import_rows([self.row])
        self.s.catalog("employees", dict(name="В", department="ИТ", position="Инженер"), 1)
        self.assertEqual(self.s.rows("select recipient from history")[0]["recipient"], "В")
        self.assertEqual(self.s.rows("select department from items")[0]["department"], "ИТ")

    def test_bad_history(self):
        with self.assertRaises(ValueError):
            self.s.import_rows([self.row], history={"old": []}, legacy=True)
        self.assertFalse(self.s.rows("select * from items"))

    def test_default_numbers(self):
        self.s.import_rows([self.row, self.row | dict(serial_number="002", number="ИТ-2")])
        self.assertEqual(
            self.s.rows("select number from items order by id"),
            [{"number": "001"}, {"number": "ИТ-2"}],
        )

    def test_relocation_rejects_overwrite_and_non_admin(self):
        folder = self.dir / "new"
        folder.mkdir()
        with self.assertRaises(ValueError):
            relocate(self.s, self.dir, self.fail)
        target = folder / self.s.path.name
        target.write_bytes(b"do not overwrite")
        with self.assertRaises(FileExistsError):
            relocate(self.s, folder, self.fail)
        self.assertEqual(target.read_bytes(), b"do not overwrite")
        with self.s.db:
            self.s.db.execute("update users set role=?", (READ,))
        other = self.dir / "other"
        other.mkdir()
        with self.assertRaises(PermissionError):
            relocate(self.s, other, self.fail)
        self.assertEqual(list(other.iterdir()), [])

    def test_failed_relocation_keeps_connection(self):
        self.s.import_rows([self.row])
        folder = self.dir / "new"
        folder.mkdir()

        def refuse(path):
            raise OSError("settings unavailable")

        with self.assertRaises(OSError):
            relocate(self.s, folder, refuse)
        self.assertEqual(self.s.rows("select number from items"), [{"number": "001"}])
        self.s.batch([1], {"location": "103"})
