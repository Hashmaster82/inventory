import hashlib
import json
import os
import sqlite3
from contextlib import contextmanager
from pathlib import Path

from . import shared
from .models import ADMIN, ASSETS, READ, iso, normalize, now


def identity():
    if os.name == "nt":
        import ctypes

        size = ctypes.c_ulong(512)
        name = ctypes.create_unicode_buffer(size.value)
        if not ctypes.windll.secur32.GetUserNameExW(2, name, ctypes.byref(size)):
            raise ctypes.WinError()
        return name.value.casefold()
    import pwd

    return pwd.getpwuid(os.getuid()).pw_name


def verify(db):
    if db.execute("pragma user_version").fetchone()[0] != 1:
        raise ValueError("Неподдерживаемая версия базы Inventory")
    if (
        db.execute("pragma integrity_check").fetchone()[0] != "ok"
        or db.execute("pragma foreign_key_check").fetchone()
    ):
        raise ValueError("Повреждена база данных")
    for name in (
        "items",
        "history",
        "employees",
        "users",
        "audit",
        "attachments",
        "types",
        "tickets",
    ):
        db.execute(f"SELECT * FROM {name} LIMIT 0")


class Store:
    def __init__(self, path, create=False):
        self.path = Path(path).resolve()
        self.login = identity()
        self.shared = shared.is_shared(self.path)
        if create:
            self.path.parent.mkdir(parents=True, exist_ok=True)
        if self.shared:
            image = None if create else shared.read_image(self.path)
            self.db = shared.memory_db(image)
            if image is not None:
                self.digest = hashlib.sha256(image).digest()
        else:
            if create:
                self.path.touch(exist_ok=False)
            self.db = sqlite3.connect(self.path.as_uri() + "?mode=rw", uri=True)
            self.db.row_factory = sqlite3.Row
        try:
            self.db.execute("pragma foreign_keys=on")
            self.db.execute("pragma trusted_schema=off")
            if create:
                with self.db:
                    self.db.executescript(
                        "BEGIN IMMEDIATE;"
                        + Path(__file__).with_name("schema.sql").read_text("utf8")
                    )
                    self.db.execute("insert into users values (?,?)", (self.login, ADMIN))
                    types = json.loads((ASSETS / "defaults/equipment_types.json").read_text("utf8"))
                    self.db.executemany("insert into types(name) values (?)", [(t,) for t in types])
            verify(self.db)
            self.role = self.get_role()
            self.revision = self.version()
            if create and self.shared:
                with shared.writer(self.path):
                    self._publish(create=True)
        except Exception:
            self.db.close()
            raise

    def rows(self, sql, args=()):
        return [dict(row) for row in self.db.execute(sql, args)]

    def get_role(self):
        user = self.db.execute("select role from users where login=?", (self.login,)).fetchone()
        if not user:
            raise PermissionError("Нет доступа для " + self.login)
        return user[0]

    def version(self):
        return self.db.execute("select coalesce(max(id),0) from audit").fetchone()[0]

    def _publish(self, create=False):
        image = self.db.serialize()
        shared.publish(self.path, image, create=create, expected=None if create else self.digest)
        self.digest = hashlib.sha256(image).digest()

    def reload_shared(self):
        if not self.shared:
            return
        image = shared.read_image(self.path)
        digest = hashlib.sha256(image).digest()
        if digest == self.digest:
            return
        old = self.db
        self.db = shared.memory_db(image)
        try:
            verify(self.db)
            role = self.get_role()
            revision = self.version()
        except Exception:
            self.db.close()
            self.db = old
            raise
        old.close()
        self.role, self.revision, self.digest = role, revision, digest

    @contextmanager
    def exclusive_image(self):
        with shared.writer(self.path):
            image = shared.read_image(self.path)
            if hashlib.sha256(image).digest() != self.digest:
                raise ValueError(
                    "База на сервере изменилась. Обновите данные (F5) и повторите операцию."
                )
            yield image

    @contextmanager
    def change(self, action, admin=False):
        if not self.shared:
            with self._transaction(action, admin):
                yield
            return
        with self.exclusive_image() as image:
            # Stage the transaction away from the displayed snapshot. Discard it
            # on any error, including a disconnect after the local COMMIT.
            previous = self.db
            self.db = shared.memory_db(image)
            try:
                with self._transaction(action, admin):
                    yield
                verify(self.db)
                self._publish()
            except Exception:
                self.db.close()
                self.db = previous
                self.revision = self.version()
                raise
            previous.close()

    @contextmanager
    def _transaction(self, action, admin):
        with self.db:
            self.db.execute("BEGIN IMMEDIATE")
            role = self.get_role()
            if role == READ or (admin and role != ADMIN):
                raise PermissionError("Недостаточно прав")
            # Compare after taking the write lock. An idle window never writes its cache.
            if self.version() != self.revision:
                raise ValueError("База изменена в другом окне. Обновите данные (F5).")
            yield
            revision = self.db.execute(
                "insert into audit(recorded,login,action) values (?,?,?)",
                (now(), self.login, action),
            ).lastrowid
        self.revision = revision

    def reference(self, table, name, create=False):
        if not name:
            return None
        if create:
            self.db.execute(
                f"INSERT INTO {table}(name) VALUES (?) ON CONFLICT(name) DO NOTHING", (name,)
            )
        result = self.db.execute(f"SELECT id FROM {table} WHERE name=?", (name,)).fetchone()
        if not result:
            raise ValueError("Нет в справочнике: " + name)
        return result[0]

    def event(self, key, old, new, day):
        self.db.execute(
            "insert into events(asset,previous,recipient,day,recorded) values (?,?,?,?,?)",
            (key, old, new, day, now()),
        )

    def _save(self, data, key=None, importing=False, history=()):
        row = normalize(data)
        row["type_id"] = self.reference("types", row.pop("equipment_type"), importing)
        person = row["employee_id"] = self.reference("employees", row.pop("assignment"), importing)
        old = None
        if key is None:
            row["created_datetime"] = data.get("created_datetime") or now()
            key = self.db.execute(
                f"insert into equipment({','.join(row)}) values ({','.join(':' + k for k in row)})",
                row,
            ).lastrowid
            # Stable ordering preserves multiple transfers on the same day.
            for rec in sorted(history, key=lambda r: iso(r["date"])):
                target = self.reference("employees", rec["assignment"].strip(), True)
                self.event(key, old, target, iso(rec["date"]))
                old = target
        else:
            current = self.db.execute(
                "select employee_id from equipment where id=? and deleted=0", (key,)
            ).fetchone()
            if current is None:
                raise ValueError("Запись недоступна")
            old = current[0]
            fields = ",".join(k + "=:" + k for k in row)
            self.db.execute(f"update equipment set {fields} where id=:id", dict(row, id=key))
        if old != person:
            last = self.db.execute("select max(day) from events where asset=?", (key,)).fetchone()[
                0
            ]
            if last and row["date"] < last:
                raise ValueError("Дата передачи раньше последней операции: " + row["serial_number"])
            self.event(key, old, person, row["date"])
        return key

    def save(self, data, key=None):
        with self.change(
            ("Изменение #" + str(key) if key else "Добавление") + " · " + data["serial_number"]
        ):
            return self._save(data, key)

    def batch(self, keys, updates):
        if not keys:
            raise ValueError("Выберите строки")
        with self.change(f"Групповая операция {updates} · {keys}"):
            for key in keys:
                if set(updates) <= {"deleted", "checked"}:
                    field, value = next(iter(updates.items()))
                    self.db.execute(f"update equipment set {field}=? where id=?", (value, key))
                else:
                    row = self.rows("select * from items where id=?", (key,))[0]
                    self._save(row | updates, key)

    def catalog(self, table, data, key=None, delete=False):
        allowed = {
            "employees": {"name", "department", "position"},
            "types": {"name"},
            "users": {"login", "role"},
        }
        if set(data) != allowed[table] or not (data.get("name") or data.get("login")):
            raise ValueError("Заполните название")
        if table == "users":
            data["login"] = data["login"].casefold()
            if self.login in (data["login"], key):
                raise ValueError("Нельзя изменить свою роль")
        pk = "login" if table == "users" else "id"
        with self.change(
            f"{table} {'Удаление' if delete else 'Запись'} {key} {data}", admin=table == "users"
        ):
            if delete:
                self.db.execute(f"delete from {table} where {pk}=?", (key,))
            elif key is None:
                self.db.execute(
                    f"insert into {table}({','.join(data)}) values ({','.join(':' + k for k in data)})",
                    data,
                )
            else:
                self.db.execute(
                    f"update {table} set "
                    + ",".join(k + "=:" + k for k in data)
                    + f" where {pk}=:key",
                    dict(data, key=key),
                )

    def attach(self, key, path):
        if path.stat().st_size > 20 * 1024 * 1024:
            raise ValueError("Максимум 20 МБ")
        with self.change(f"Вложение #{key} {path.name}"):
            self.db.execute(
                "insert into attachments(asset,name,content) values (?,?,?)",
                (key, path.name, path.read_bytes()),
            )

    def import_rows(self, rows, types=(), employees=(), history=None, legacy=False):
        pending = dict(history or {})
        with self.change(f"Импорт {len(rows)} записей", admin=True):
            if legacy and self.db.execute("select 1 from equipment").fetchone():
                raise ValueError("Для переноса JSON нужна пустая база")
            for table, names in [("employees", employees), ("types", types)]:
                for name in names:
                    self.reference(table, name.strip(), True)
            for n, row in enumerate(rows, 1):
                try:
                    events = pending.pop(row["serial_number"], [])
                    self._save(row, importing=True, history=events)
                except Exception as exc:
                    raise ValueError(f"Запись {n}: {exc}") from exc
            if pending:
                raise ValueError("История без оборудования: " + ", ".join(list(pending)[:10]))
