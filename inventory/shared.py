"""Publish complete SQLite snapshots on SMB without opening a remote SQLite pager."""

import hashlib
import os
import sqlite3
from contextlib import contextmanager
from pathlib import Path
from tempfile import NamedTemporaryFile


def lock_file(path):
    return path.with_name(path.name + ".lock")


def network_path(path):
    if os.name != "nt":
        return False
    import ctypes

    drive = path.drive
    if drive.startswith("\\\\") and not drive.startswith("\\\\?\\"):
        return True
    if drive.upper().startswith("\\\\?\\UNC\\"):
        return True
    kind = ctypes.windll.kernel32.GetDriveTypeW(path.anchor)
    if kind in (0, 1):
        raise OSError("Диск недоступен. Проверьте подключение к серверу.")
    return kind == 4


def is_shared(path):
    # A local session on the file server must use the same protocol.
    return network_path(path) or lock_file(path).exists()


@contextmanager
def writer(path):
    """The OS releases the byte-range lock on close, including process termination."""
    with lock_file(path).open("a+b", buffering=0) as handle:
        handle.seek(0)
        try:
            if os.name == "nt":
                import msvcrt

                msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl

                fcntl.flock(handle, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError as exc:
            raise OSError(
                "База занята или сервер не поддерживает блокировки. Повторите после F5."
            ) from exc
        yield


def read_image(path):
    for suffix in ("-journal", "-wal", "-shm"):
        if Path(str(path) + suffix).exists():
            raise ValueError(
                "Обнаружен журнал SQLite. Закройте другие программы и проверьте базу локально."
            )
    data = path.read_bytes()
    if not data.startswith(b"SQLite format 3\x00") or data[18:20] != b"\x01\x01":
        raise ValueError("Для сетевого режима нужна целая база SQLite без WAL.")
    return data


def memory_db(image=None):
    db = sqlite3.connect(":memory:")
    try:
        if image is not None:
            db.deserialize(image)
        db.row_factory = sqlite3.Row
        db.execute("pragma trusted_schema=off")
        db.execute("pragma foreign_keys=on")
        return db
    except Exception:
        db.close()
        raise


def publish(path, image, *, create=False, expected=None):
    """Caller holds writer(). Never truncate an existing database on the share."""
    pending = None
    try:
        with NamedTemporaryFile(
            dir=path.parent, prefix=".inventory-", suffix=".partial", delete=False
        ) as stream:
            pending = Path(stream.name)
            stream.write(image)
            stream.flush()
            os.fsync(stream.fileno())
        if pending.read_bytes() != image:
            raise OSError("Сервер не подтвердил запись полной копии базы.")
        # Recheck after staging as well, in case another program replaced the
        # file or the server dropped the lock during a long transfer.
        if expected is not None and hashlib.sha256(read_image(path)).digest() != expected:
            raise ValueError("Файл на сервере изменился во время записи. Обновите данные (F5).")
        if create:
            if os.name == "nt":
                pending.rename(path)  # Windows refuses an existing target.
            else:
                os.link(pending, path)
        else:
            pending.replace(path)
    except OSError as exc:
        raise OSError(
            "Не удалось подтвердить запись на сервер. Нажмите F5 и проверьте результат перед повтором."
        ) from exc
    finally:
        if pending is not None:
            try:
                pending.unlink(missing_ok=True)
            except OSError:
                pass
