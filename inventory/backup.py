import hashlib
import os
import re
import sqlite3
from contextlib import closing, contextmanager
from datetime import datetime
from pathlib import Path
from tempfile import NamedTemporaryFile

from . import shared
from .database import Store, verify
from .models import ADMIN


def checked_image(source):
    with closing(shared.memory_db()) as dest:
        source.backup(dest)
        verify(dest)
        return dest.serialize()


def write_copy(source, path):
    if shared.network_path(path):
        shared.publish(path, checked_image(source))
        return
    with closing(sqlite3.connect(path)) as dest:
        source.backup(dest)
        dest.execute("pragma trusted_schema=off")
        verify(dest)


def snapshot(source, target):
    target = Path(target).resolve()
    if shared.is_shared(target):
        with shared.writer(target):
            if target.exists():
                raise FileExistsError(target)
            shared.publish(target, checked_image(source), create=True)
        return target
    target.touch(exist_ok=False)
    try:
        write_copy(source, target)
    except Exception:
        target.unlink(missing_ok=True)
        raise
    return target


def backup(store, folder, daily=False):
    if store.get_role() != ADMIN:
        raise PermissionError("Требуются права администратора")
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    source_id = hashlib.sha256(os.path.normcase(str(store.path)).encode()).hexdigest()[:12]
    prefix = "inventory_" + store.path.stem + "_" + source_id + "_"

    def copies():
        return sorted(
            p
            for p in folder.iterdir()
            if re.fullmatch(re.escape(prefix) + r"\d{8}_\d{6}_\d{6}\.sqlite3", p.name)
        )

    if daily and any(p.name.startswith(prefix + stamp[:8]) for p in copies()):
        return
    target = folder / (prefix + stamp + ".sqlite3")
    with NamedTemporaryFile(dir=folder, suffix=".partial", delete=False) as temp:
        pending = Path(temp.name)
    try:
        if store.shared:
            # A scheduled backup must not acknowledge a new revision in an
            # editor that still displays an older version.
            live = Store(store.path)
            with closing(live.db):
                if live.role != ADMIN:
                    raise PermissionError("Требуются права администратора")
                write_copy(live.db, pending)
        else:
            write_copy(store.db, pending)
        pending.replace(target)
    finally:
        pending.unlink(missing_ok=True)
    for p in copies()[:-30]:
        if p.resolve() != store.path:
            p.unlink()
    return target


def restore(source, target):
    path = Path(source).resolve()
    if shared.is_shared(path):
        db = shared.memory_db(shared.read_image(path))
    else:
        db = sqlite3.connect(path.as_uri() + "?mode=ro", uri=True)
    with closing(db):
        db.execute("pragma trusted_schema=off")
        verify(db)
        return snapshot(db, target)


@contextmanager
def reserve_source(store):
    if store.shared:
        with store.exclusive_image():
            yield
    else:
        with store.db:
            store.db.execute("BEGIN IMMEDIATE")
            yield


def relocate(store, folder, remember):
    """Verify a new working copy and persist its path before releasing the old one."""
    directory = Path(folder).resolve()
    if not directory.is_dir():
        raise NotADirectoryError(directory)
    target = directory / store.path.name
    if target == store.path:
        raise ValueError("База уже находится в этом каталоге.")
    if target.exists():
        raise FileExistsError(f"Файл {target.name} уже существует. Выберите другой каталог.")

    # Keep writers out until cutover. SQLite backup needs a separate reader
    # when the first connection holds a write reservation.
    with reserve_source(store):
        if store.get_role() != ADMIN:
            raise PermissionError("Требуются права администратора")
        restore(store.path, target)
        replacement = Store(target)
        try:
            with replacement.change("Перенос базы в другой каталог", admin=True):
                pass
            remember(target)
        except Exception:
            replacement.db.close()
            raise
    store.db.close()
    return replacement
