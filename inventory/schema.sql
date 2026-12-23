PRAGMA user_version = 1;
CREATE TABLE users(login TEXT PRIMARY KEY, role TEXT NOT NULL CHECK(role IN ('Администратор','Оператор','Наблюдатель')));
CREATE TABLE employees(id INTEGER PRIMARY KEY, name TEXT UNIQUE NOT NULL, department TEXT NOT NULL DEFAULT '', position TEXT NOT NULL DEFAULT '');
CREATE TABLE types(id INTEGER PRIMARY KEY, name TEXT UNIQUE NOT NULL);
CREATE TABLE equipment(
 id INTEGER PRIMARY KEY AUTOINCREMENT,
 number TEXT UNIQUE, serial_number TEXT UNIQUE NOT NULL CHECK(length(trim(serial_number))>0),
 type_id INTEGER NOT NULL REFERENCES types, model TEXT NOT NULL,
 employee_id INTEGER REFERENCES employees, date TEXT NOT NULL,
 comments TEXT NOT NULL, location TEXT NOT NULL, status TEXT NOT NULL CHECK(status IN ('На складе','Выдано','Списано')),
 purchase TEXT, created_datetime TEXT NOT NULL,
 deleted INTEGER NOT NULL DEFAULT 0, checked TEXT, CHECK((status='Выдано')=(employee_id IS NOT NULL)));
CREATE TABLE events(
 id INTEGER PRIMARY KEY, asset INTEGER NOT NULL REFERENCES equipment,
 previous INTEGER REFERENCES employees, recipient INTEGER REFERENCES employees,
 day TEXT NOT NULL, recorded TEXT NOT NULL);
CREATE INDEX event_asset ON events(asset,id);
CREATE TABLE tickets(asset INTEGER PRIMARY KEY REFERENCES equipment,url TEXT NOT NULL);
CREATE TABLE attachments(id INTEGER PRIMARY KEY, asset INTEGER NOT NULL REFERENCES equipment, name TEXT NOT NULL, content BLOB NOT NULL);
CREATE TABLE audit(id INTEGER PRIMARY KEY AUTOINCREMENT, recorded TEXT NOT NULL, login TEXT NOT NULL, action TEXT NOT NULL);
CREATE VIEW items AS SELECT e.id, t.name AS equipment_type,e.model,e.serial_number,coalesce(p.name,'') AS assignment,e.date,e.comments,e.number,e.status,e.location,e.purchase,e.checked,e.created_datetime,e.deleted,p.department FROM equipment e JOIN types t ON t.id=e.type_id LEFT JOIN employees p ON p.id=e.employee_id;
CREATE VIEW history AS SELECT h.id,e.serial_number,e.model,a.name AS sender,b.name AS recipient,h.day,h.recorded,h.asset FROM events h JOIN equipment e ON e.id=h.asset LEFT JOIN employees a ON a.id=h.previous LEFT JOIN employees b ON b.id=h.recipient;
