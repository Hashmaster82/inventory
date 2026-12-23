"""Exercise the network protocol on a temporary directory, without a live SMB server."""

import os
import subprocess
import sys
from pathlib import Path, PureWindowsPath
from tempfile import TemporaryDirectory
from unittest import TestCase, skipUnless
from unittest.mock import patch

from inventory import shared
from inventory.backup import backup, relocate, restore
from inventory.database import Store
from inventory.models import EDIT, READ


class Shared(TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name).resolve()
        self.folder = self.root / "Общая папка"
        self.folder.mkdir()
        self.path = self.folder / "inventory.sqlite3"
        network = patch(
            "inventory.shared.network_path", side_effect=lambda p: self.folder in p.parents
        )
        network.start()
        self.addCleanup(network.stop)
        self.a = self.session(self.path, True)
        self.row = {"serial_number": "001", "equipment_type": "Монитор"}

    def session(self, path, create=False):
        db = Store(path, create)
        self.addCleanup(lambda: db.db.close())
        return db

    def test_two_operators(self):
        self.a.catalog("users", dict(login=r"office\second", role=EDIT))
        with patch("inventory.database.identity", return_value=r"office\second"):
            b = self.session(self.path)
        self.a.save(self.row)
        with self.assertRaisesRegex(ValueError, "F5"):
            b.save(self.row | {"serial_number": "002"})
        b.reload_shared()
        b.save(self.row | {"serial_number": "002"})
        self.a.reload_shared()
        self.assertEqual(len(self.a.rows("select * from items")), 2)
        self.assertEqual(
            self.a.rows("select login from audit order by id desc limit 1")[0]["login"], b.login
        )
        self.a.catalog("users", dict(login=b.login, role=READ), b.login)
        b.reload_shared()
        with self.assertRaises(PermissionError):
            b.batch([1], dict(deleted=1))

    def test_writer_lock(self):
        b = self.session(self.path)
        with shared.writer(self.path):
            with self.assertRaisesRegex(OSError, "занята"):
                b.save(self.row)
        b.save(self.row)

    def test_process_writer(self):
        # The local .lock marker makes a second interpreter use the shared protocol.
        child = """from inventory.database import Store
import sys
s=Store(sys.argv[1])
try:
    s.save(dict(equipment_type='Монитор',serial_number='002'))
except OSError as e:
    if 'занята' not in str(e):raise
    sys.exit(12)
finally:
    s.db.close()
"""
        command = [sys.executable, "-X", "utf8", "-c", child, str(self.path)]
        with shared.writer(self.path):
            self.assertEqual(subprocess.run(command, timeout=15).returncode, 12)
        self.assertEqual(subprocess.run(command, timeout=15).returncode, 0)
        with self.assertRaisesRegex(ValueError, "F5"):
            self.a.save(self.row)
        self.a.reload_shared()
        self.a.save(self.row)
        self.assertEqual(len(self.a.rows("select * from items")), 2)

    def test_external_change_before_publish(self):
        before = self.path.read_bytes()
        alternate = self.session(self.folder / "other.sqlite3", True)
        alternate.save(self.row | {"serial_number": "002"})
        with self.assertRaisesRegex(ValueError, "F5"):
            with self.a.change("test"):
                self.path.write_bytes(alternate.path.read_bytes())
        self.assertNotEqual(self.path.read_bytes(), before)
        self.a.reload_shared()
        self.assertEqual(
            self.a.rows("select serial_number from items"), [dict(serial_number="002")]
        )

    def test_disconnect(self):
        old = self.path.read_bytes()
        with patch.object(Path, "replace", side_effect=OSError("connection lost")):
            with self.assertRaises(OSError):
                self.a.save(self.row)
        self.assertEqual(self.path.read_bytes(), old)
        self.assertFalse(self.a.rows("select * from items"))
        self.assertEqual(self.a.revision, 0)
        self.assertFalse(list(self.folder.glob("*.partial")))
        self.a.save(self.row)

    def test_missing_share(self):
        self.path.rename(self.folder / "offline.sqlite3")
        with self.assertRaises(OSError):
            self.a.save(self.row)
        self.assertFalse(self.path.exists())
        with self.assertRaises(OSError):
            self.a.reload_shared()

    def test_move_backup_and_restore(self):
        local = self.session(self.root / "main.sqlite3", True)
        local.save(self.row)
        dest = relocate(local, self.folder, lambda p: None)
        self.addCleanup(lambda: dest.db.close())
        self.assertTrue(dest.shared)
        self.session(dest.path).batch([1], {"location": "201"})
        copy = backup(dest, self.folder / "backups")
        with self.assertRaises(ValueError):
            dest.batch([1], {"location": "202"})
        recovered = self.session(restore(copy, self.root / "restored.sqlite3"))
        self.assertEqual(recovered.rows("select location from items"), [{"location": "201"}])
        dest.reload_shared()
        back = self.root / "local"
        back.mkdir()
        moved = relocate(dest, back, lambda p: None)
        self.addCleanup(moved.db.close)
        self.assertFalse(moved.shared)
        self.assertEqual(moved.rows("select location from items"), [{"location": "201"}])

    def test_corruption(self):
        self.path.write_bytes(b"bad")
        with self.assertRaises(ValueError):
            self.a.save(self.row)
        self.assertEqual(self.path.read_bytes(), b"bad")


@skipUnless(os.name == "nt", "Windows path detection")
class Paths(TestCase):
    def test_windows_share(self):
        self.assertTrue(shared.network_path(PureWindowsPath(r"\\files\it\base.sqlite3")))
        with patch("ctypes.windll.kernel32.GetDriveTypeW", return_value=4):
            self.assertTrue(shared.network_path(PureWindowsPath(r"Z:\base.sqlite3")))
