import hashlib
import os
from pathlib import Path
import subprocess
import sys

REPO_DIR = Path(__file__).resolve().parent
VENV = REPO_DIR / ".venv"


def pull_latest_changes():
    print("Проверка обновлений...", flush=True)
    try:
        # Ограничиваем время сетевого запроса, не прерывая запись рабочих файлов.
        subprocess.run(
            ["git", "fetch", "origin"], cwd=REPO_DIR, check=True, timeout=15,
            env={**os.environ, "GIT_TERMINAL_PROMPT": "0", "GCM_INTERACTIVE": "never"},
        )
        subprocess.run(
            ["git", "merge", "--ff-only", "@{u}"], cwd=REPO_DIR, check=True
        )
    except (OSError, subprocess.SubprocessError) as exc:
        print(f"Обновление пропущено ({exc}). Запускаем локальную версию.", flush=True)


def sync_dependencies():
    if Path(sys.prefix) != VENV:
        print("Для автоустановки зависимостей запустите install_requirements.bat.", flush=True)
        return

    requirements = REPO_DIR / "requirements.txt"
    marker = VENV / "requirements.sha256"
    try:
        digest = hashlib.sha256(requirements.read_bytes()).hexdigest()
        if marker.exists() and marker.read_text(encoding="ascii") == digest:
            return
        print("Проверка зависимостей...", flush=True)
        subprocess.run(
            [sys.executable, "-m", "pip", "install", "--disable-pip-version-check",
             "--no-input", "--retries", "1", "--timeout", "10", "-r", str(requirements)],
            cwd=REPO_DIR, check=True,
        )
        marker.write_text(digest, encoding="ascii")
    except (OSError, subprocess.SubprocessError) as exc:
        print(f"Не удалось обновить зависимости ({exc}). Повторим при следующем запуске.",
              flush=True)
        if not marker.exists():
            sys.exit(1)


if __name__ == "__main__":
    pull_latest_changes()
    sync_dependencies()
    sys.exit(subprocess.call([sys.executable, "app.py"], cwd=REPO_DIR))
