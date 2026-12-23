"""Per-user Windows package. Build with 64-bit CPython 3.11."""

import msilib as m
from msilib import schema, sequence
from pathlib import Path

dist = Path(__file__).resolve().parents[1] / "dist"
source = dist / "Inventory"
if not (source / "Inventory.exe").is_file():
    raise SystemExit("Run PyInstaller first")
target = dist / "Inventory-3.0.2.msi"
db = m.init_database(
    str(target),
    schema,
    "Inventory",
    "{FBEE56D2-41CF-41C8-AA79-2E5F268819AB}",
    "3.0.2",
    "Hashmaster82",
)
m.add_tables(db, sequence)
cab = m.CAB("Inventory.cab")
feature = m.Feature(db, "Complete", "Inventory", "Inventory", 1)
feature.set_current()
root = m.Directory(db, cab, None, str(source), "TARGETDIR", "SourceDir")
local = m.Directory(db, cab, root, "", "LocalAppDataFolder", ".")
programs = m.Directory(db, cab, local, "", "ProgramsDir", "Programs")
install = m.Directory(db, cab, programs, "", "INSTALLDIR", "INVENT~1|Inventory")
menu = m.Directory(db, cab, root, "", "ProgramMenuFolder", ".")


def include(folder, path):
    for entry in sorted(path.iterdir()):
        if entry.is_dir():
            short = folder.make_short(entry.name)
            child = m.Directory(db, cab, folder, entry.name, entry.name, short + "|" + entry.name)
            include(child, entry)
        else:
            folder.add_file(entry.name)


include(install, source)
m.add_data(
    db,
    "Shortcut",
    [
        (
            "StartInventory",
            menu.logical,
            "INVENT~1|Inventory",
            install.component,
            "[INSTALLDIR]Inventory.exe",
            None,
            "Inventory",
            None,
            None,
            None,
            1,
            install.logical,
        )
    ],
)
cab.commit(db)
db.Commit()
print(target)
