from datetime import date, datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
ASSETS = ROOT / "assets"
ADMIN, EDIT, READ = "Администратор", "Оператор", "Наблюдатель"
STOCK, ISSUED, RETIRED = "На складе", "Выдано", "Списано"
FIELDS = dict(
    equipment_type="Тип",
    model="Модель",
    serial_number="Серийный номер",
    assignment="Закрепление",
    date="Дата",
    comments="Комментарии",
    number="Инвентарный номер",
    status="Статус",
    location="Кабинет",
    purchase="Покупка",
)
LABELS = FIELDS | dict(
    checked="Проверено",
    created_datetime="Создано",
    name="Название",
    department="Отдел",
    position="Должность",
    sender="От кого",
    recipient="Кому",
    day="Дата",
    recorded="Время записи",
    login="Пользователь",
    action="Действие",
    link="Ссылка на заявку",
    role="Роль",
    asset="ID оборудования",
)


def today():
    return date.today().isoformat()


def now():
    return datetime.now().astimezone().isoformat(timespec="seconds")


def iso(value):
    if isinstance(value, date):
        return value.strftime("%Y-%m-%d")
    for fmt in ("%Y-%m-%d", "%d.%m.%Y"):
        try:
            return datetime.strptime(str(value).strip(), fmt).date().isoformat()
        except ValueError:
            pass
    raise ValueError(f"Некорректная дата «{value}». Используйте ДД.ММ.ГГГГ.")


def normalize(data):
    row = {k: str(data.get(k) or "").strip() for k in FIELDS}
    if not row["serial_number"] or not row["equipment_type"]:
        raise ValueError("Обязательны тип и серийный номер")
    row["date"] = iso(data.get("date", today()))
    row["purchase"] = iso(data["purchase"]) if row["purchase"] else None
    row["number"] = row["number"] or row["serial_number"]
    row["status"] = row["status"] or (ISSUED if row["assignment"] else STOCK)
    if row["status"] not in (STOCK, ISSUED, RETIRED):
        raise ValueError("Неизвестный статус")
    if (row["status"] == ISSUED and not row["assignment"]) or (
        row["status"] in (STOCK, RETIRED) and row["assignment"]
    ):
        raise ValueError("Проверьте статус и закрепление")
    return row
