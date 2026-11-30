"""Рабочее пространство в cookie: до 5 чатов, сутки без активности — удаление.

Структура:
  data/sessions/<workspace_id>/meta.json
  data/sessions/<workspace_id>/chats/<chat_id>/meta.json
  data/sessions/<workspace_id>/chats/<chat_id>/versions/vN/
"""

from __future__ import annotations

import json
import re
import secrets
import shutil
import zipfile
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data" / "sessions"
COOKIE_NAME = "exp_session"
TTL_SECONDS = 24 * 60 * 60
MAX_CHATS = 5
ALLOWED_SUFFIXES = {".docx", ".xlsx"}
_VERSION_RE = re.compile(r"^v(\d+)$")


class ChatLimitError(Exception):
    """Нужно подтверждение: новый чат вытеснит самый старый."""

    def __init__(self, evict: dict):
        super().__init__("Лимит чатов")
        self.evict = evict


def _now() -> datetime:
    return datetime.now(timezone.utc)


def _iso(moment: datetime | None = None) -> str:
    return (moment or _now()).astimezone(timezone.utc).isoformat()


def _parse(value: str) -> datetime:
    return datetime.fromisoformat(value)


def workspace_dir(workspace_id: str) -> Path:
    return DATA / workspace_id


def workspace_meta_path(workspace_id: str) -> Path:
    return workspace_dir(workspace_id) / "meta.json"


def chat_dir(workspace_id: str, chat_id: str) -> Path:
    return workspace_dir(workspace_id) / "chats" / chat_id


def chat_meta_path(workspace_id: str, chat_id: str) -> Path:
    return chat_dir(workspace_id, chat_id) / "meta.json"


def versions_dir(workspace_id: str, chat_id: str) -> Path:
    return chat_dir(workspace_id, chat_id) / "versions"


def version_dir(workspace_id: str, chat_id: str, version_id: str) -> Path:
    return versions_dir(workspace_id, chat_id) / version_id


def work_dir(workspace_id: str, chat_id: str) -> Path:
    return chat_dir(workspace_id, chat_id) / "work"


def _read_json(path: Path) -> dict | None:
    if not path.is_file():
        return None
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return None


def _write_json(path: Path, data: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def read_workspace(workspace_id: str) -> dict | None:
    meta = _read_json(workspace_meta_path(workspace_id))
    if meta is None:
        return None
    if "chats" not in meta:
        return None
    meta.setdefault("active_chat", None)
    meta.setdefault("chats", [])
    return meta


def write_workspace(workspace_id: str, meta: dict) -> None:
    _write_json(workspace_meta_path(workspace_id), meta)


def read_chat(workspace_id: str, chat_id: str) -> dict | None:
    meta = _read_json(chat_meta_path(workspace_id, chat_id))
    if meta is None:
        return None
    meta.setdefault("versions", [])
    meta.setdefault("active_version", None)
    meta.setdefault("messages", [])
    meta.setdefault("job", None)
    meta.setdefault("title", "Новый чат")
    return meta


def write_chat(workspace_id: str, chat_id: str, meta: dict) -> None:
    folder = chat_dir(workspace_id, chat_id)
    folder.mkdir(parents=True, exist_ok=True)
    _write_json(chat_meta_path(workspace_id, chat_id), meta)


def _default_chat_title(moment: str | None = None) -> str:
    stamp = moment or _iso()
    try:
        date = _parse(stamp).astimezone()
        return f"Чат · {date.strftime('%d.%m %H:%M')}"
    except ValueError:
        return "Новый чат"


def _title_from_text(text: str) -> str:
    cleaned = " ".join(text.strip().split())
    if not cleaned:
        return _default_chat_title()
    if len(cleaned) > 42:
        return cleaned[:41].rstrip() + "…"
    return cleaned


def _chat_summary(workspace_id: str, entry: dict) -> dict:
    chat_id = entry["id"]
    chat = read_chat(workspace_id, chat_id) or {}
    return {
        "id": chat_id,
        "title": entry.get("title") or chat.get("title") or _default_chat_title(entry.get("created_at")),
        "created_at": entry.get("created_at"),
        "last_active": entry.get("last_active") or chat.get("last_active"),
    }


def list_chats(workspace_id: str) -> list[dict]:
    meta = read_workspace(workspace_id)
    if meta is None:
        return []
    items = [_chat_summary(workspace_id, entry) for entry in meta.get("chats") or []]
    items.sort(key=lambda item: item.get("last_active") or item.get("created_at") or "", reverse=True)
    return items


def _create_empty_chat(workspace_id: str) -> dict:
    chat_id = secrets.token_urlsafe(12)
    moment = _iso()
    title = _default_chat_title(moment)
    write_chat(
        workspace_id,
        chat_id,
        {
            "id": chat_id,
            "title": title,
            "created_at": moment,
            "last_active": moment,
            "versions": [],
            "active_version": None,
            "messages": [],
            "job": None,
        },
    )
    versions_dir(workspace_id, chat_id).mkdir(parents=True, exist_ok=True)
    return {
        "id": chat_id,
        "title": title,
        "created_at": moment,
        "last_active": moment,
    }


def create_workspace() -> str:
    DATA.mkdir(parents=True, exist_ok=True)
    workspace_id = secrets.token_urlsafe(24)
    moment = _iso()
    chat = _create_empty_chat(workspace_id)
    write_workspace(
        workspace_id,
        {
            "id": workspace_id,
            "created_at": moment,
            "last_active": moment,
            "active_chat": chat["id"],
            "chats": [chat],
        },
    )
    return workspace_id


def _migrate_legacy(workspace_id: str, legacy: dict) -> dict:
    """Старая плоская сессия → workspace с одним чатом."""
    root = workspace_dir(workspace_id)
    chat_id = secrets.token_urlsafe(12)
    target = chat_dir(workspace_id, chat_id)
    target.mkdir(parents=True, exist_ok=True)

    for name in ("versions", "work"):
        src = root / name
        if src.exists():
            shutil.move(str(src), str(target / name))

    moment = legacy.get("created_at") or _iso()
    title = _default_chat_title(moment)
    messages = list(legacy.get("messages") or [])
    for message in messages:
        if message.get("role") == "user" and (message.get("text") or "").strip():
            title = _title_from_text(message["text"])
            break

    chat_meta = {
        "id": chat_id,
        "title": title,
        "created_at": moment,
        "last_active": legacy.get("last_active") or moment,
        "versions": legacy.get("versions") or [],
        "active_version": legacy.get("active_version"),
        "messages": messages,
        "job": legacy.get("job"),
    }
    write_chat(workspace_id, chat_id, chat_meta)
    workspace = {
        "id": workspace_id,
        "created_at": moment,
        "last_active": legacy.get("last_active") or moment,
        "active_chat": chat_id,
        "chats": [
            {
                "id": chat_id,
                "title": title,
                "created_at": moment,
                "last_active": chat_meta["last_active"],
            }
        ],
    }
    write_workspace(workspace_id, workspace)
    return workspace


def load_workspace(workspace_id: str) -> dict | None:
    meta = read_workspace(workspace_id)
    if meta is not None:
        return meta
    legacy = _read_json(workspace_meta_path(workspace_id))
    if legacy is None:
        return None
    if "messages" in legacy or "versions" in legacy or "job" in legacy:
        return _migrate_legacy(workspace_id, legacy)
    return None


def touch_workspace(workspace_id: str) -> dict | None:
    meta = load_workspace(workspace_id)
    if meta is None:
        return None
    meta["last_active"] = _iso()
    write_workspace(workspace_id, meta)
    return meta


def workspace_alive(workspace_id: str) -> bool:
    meta = load_workspace(workspace_id)
    if meta is None:
        return False
    try:
        last = _parse(meta["last_active"])
    except (KeyError, ValueError):
        return False
    return (_now() - last).total_seconds() <= TTL_SECONDS


def delete_workspace(workspace_id: str) -> None:
    folder = workspace_dir(workspace_id)
    if folder.is_dir():
        shutil.rmtree(folder, ignore_errors=True)


def delete_chat(workspace_id: str, chat_id: str) -> None:
    folder = chat_dir(workspace_id, chat_id)
    if folder.is_dir():
        shutil.rmtree(folder, ignore_errors=True)


def cleanup_expired() -> list[str]:
    if not DATA.is_dir():
        return []
    removed: list[str] = []
    for folder in DATA.iterdir():
        if not folder.is_dir():
            continue
        workspace_id = folder.name
        if workspace_alive(workspace_id):
            continue
        delete_workspace(workspace_id)
        removed.append(workspace_id)
    return removed


def active_chat_id(workspace_id: str) -> str | None:
    meta = load_workspace(workspace_id)
    if meta is None:
        return None
    return meta.get("active_chat")


def set_active_chat(workspace_id: str, chat_id: str) -> dict:
    meta = load_workspace(workspace_id)
    if meta is None:
        raise ValueError("Сессия не найдена")
    known = {item["id"] for item in meta.get("chats") or []}
    if chat_id not in known:
        raise ValueError("Чат не найден")
    if read_chat(workspace_id, chat_id) is None:
        raise ValueError("Чат не найден")
    meta["active_chat"] = chat_id
    meta["last_active"] = _iso()
    write_workspace(workspace_id, meta)
    return meta


def _oldest_chat_entry(meta: dict) -> dict | None:
    chats = list(meta.get("chats") or [])
    if not chats:
        return None
    return min(chats, key=lambda item: item.get("created_at") or item.get("last_active") or "")


def create_chat(workspace_id: str, *, confirm: bool = False) -> dict:
    """Создаёт чат. При лимите без confirm — ChatLimitError с данными вытесняемого."""
    meta = load_workspace(workspace_id)
    if meta is None:
        raise ValueError("Сессия не найдена")
    chats = list(meta.get("chats") or [])
    if len(chats) >= MAX_CHATS:
        oldest = _oldest_chat_entry(meta)
        assert oldest is not None
        if not confirm:
            raise ChatLimitError(_chat_summary(workspace_id, oldest))
        delete_chat(workspace_id, oldest["id"])
        chats = [item for item in chats if item["id"] != oldest["id"]]
        if meta.get("active_chat") == oldest["id"]:
            meta["active_chat"] = chats[0]["id"] if chats else None

    chat = _create_empty_chat(workspace_id)
    chats.append(chat)
    meta["chats"] = chats
    meta["active_chat"] = chat["id"]
    meta["last_active"] = chat["last_active"]
    write_workspace(workspace_id, meta)
    return meta


def _touch_chat_index(workspace_id: str, chat_id: str, *, title: str | None = None) -> None:
    meta = load_workspace(workspace_id)
    if meta is None:
        return
    moment = _iso()
    meta["last_active"] = moment
    for entry in meta.get("chats") or []:
        if entry["id"] == chat_id:
            entry["last_active"] = moment
            if title:
                entry["title"] = title
            break
    write_workspace(workspace_id, meta)


def update_chat_title_from_message(workspace_id: str, chat_id: str, text: str) -> None:
    chat = read_chat(workspace_id, chat_id)
    if chat is None:
        return
    messages = [m for m in (chat.get("messages") or []) if m.get("role") == "user"]
    # title after first user message only
    if len(messages) > 1:
        return
    title = _title_from_text(text)
    chat["title"] = title
    write_chat(workspace_id, chat_id, chat)
    _touch_chat_index(workspace_id, chat_id, title=title)


def safe_filename(name: str) -> str | None:
    cleaned = Path(name).name.strip()
    if not cleaned or cleaned.startswith("~$"):
        return None
    if Path(cleaned).suffix.lower() not in ALLOWED_SUFFIXES:
        return None
    return cleaned


def list_version_files(workspace_id: str, chat_id: str, version_id: str) -> list[str]:
    folder = version_dir(workspace_id, chat_id, version_id)
    if not folder.is_dir():
        return []
    return sorted(
        path.name
        for path in folder.iterdir()
        if path.is_file() and path.suffix.lower() in ALLOWED_SUFFIXES and not path.name.startswith("~$")
    )


def package_state(workspace_id: str, chat_id: str) -> dict:
    meta = read_chat(workspace_id, chat_id)
    if meta is None:
        return {"versions": [], "active_version": None, "files": []}
    versions = []
    for item in meta.get("versions") or []:
        version_id = item["id"]
        versions.append(
            {
                "id": version_id,
                "label": item.get("label") or version_id,
                "created_at": item.get("created_at"),
                "files": list_version_files(workspace_id, chat_id, version_id),
            }
        )
    active = meta.get("active_version")
    files = list_version_files(workspace_id, chat_id, active) if active else []
    return {"versions": versions, "active_version": active, "files": files}


def _next_version_id(meta: dict) -> str:
    numbers = []
    for item in meta.get("versions") or []:
        match = _VERSION_RE.match(str(item.get("id", "")))
        if match:
            numbers.append(int(match.group(1)))
    return f"v{(max(numbers) if numbers else 0) + 1}"


def create_version_from_uploads(
    workspace_id: str,
    chat_id: str,
    files: list[tuple[str, bytes]],
    label: str = "",
) -> dict:
    meta = read_chat(workspace_id, chat_id)
    if meta is None:
        raise ValueError("Чат не найден")
    saved: list[tuple[str, bytes]] = []
    for name, data in files:
        clean = safe_filename(name)
        if clean is None:
            continue
        if not data:
            continue
        saved.append((clean, data))
    if not saved:
        raise ValueError("Нужны файлы .docx или .xlsx")

    version_id = _next_version_id(meta)
    folder = version_dir(workspace_id, chat_id, version_id)
    if folder.exists():
        shutil.rmtree(folder)
    folder.mkdir(parents=True, exist_ok=True)
    for name, data in saved:
        (folder / name).write_bytes(data)

    moment = _iso()
    entry = {
        "id": version_id,
        "label": label.strip() or ("Загрузка" if not meta.get("versions") else f"Загрузка {version_id}"),
        "created_at": moment,
    }
    meta.setdefault("versions", []).append(entry)
    meta["active_version"] = version_id
    meta["last_active"] = moment
    write_chat(workspace_id, chat_id, meta)
    _touch_chat_index(workspace_id, chat_id)
    return package_state(workspace_id, chat_id)


def set_active_version(workspace_id: str, chat_id: str, version_id: str) -> dict:
    meta = read_chat(workspace_id, chat_id)
    if meta is None:
        raise ValueError("Чат не найден")
    known = {item["id"] for item in meta.get("versions") or []}
    if version_id not in known:
        raise ValueError("Версия не найдена")
    if not version_dir(workspace_id, chat_id, version_id).is_dir():
        raise ValueError("Папка версии отсутствует")
    meta["active_version"] = version_id
    meta["last_active"] = _iso()
    write_chat(workspace_id, chat_id, meta)
    _touch_chat_index(workspace_id, chat_id)
    return package_state(workspace_id, chat_id)


def resolve_file(workspace_id: str, chat_id: str, version_id: str, filename: str) -> Path | None:
    clean = safe_filename(filename)
    if clean is None:
        return None
    path = version_dir(workspace_id, chat_id, version_id) / clean
    return path if path.is_file() else None


def delete_file(workspace_id: str, chat_id: str, version_id: str, filename: str) -> dict:
    meta = read_chat(workspace_id, chat_id)
    if meta is None:
        raise ValueError("Чат не найден")
    known = {item["id"] for item in meta.get("versions") or []}
    if version_id not in known:
        raise ValueError("Версия не найдена")
    path = resolve_file(workspace_id, chat_id, version_id, filename)
    if path is None:
        raise ValueError("Файл не найден")
    path.unlink()
    meta["last_active"] = _iso()
    write_chat(workspace_id, chat_id, meta)
    _touch_chat_index(workspace_id, chat_id)
    return package_state(workspace_id, chat_id)


def build_zip(workspace_id: str, chat_id: str, version_id: str, target: Path) -> Path:
    folder = version_dir(workspace_id, chat_id, version_id)
    if not folder.is_dir():
        raise ValueError("Версия не найдена")
    files = list_version_files(workspace_id, chat_id, version_id)
    if not files:
        raise ValueError("В версии нет файлов")
    target.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name in files:
            archive.write(folder / name, arcname=name)
    return target


def add_message(workspace_id: str, chat_id: str, role: str, text: str) -> dict:
    meta = read_chat(workspace_id, chat_id)
    if meta is None:
        raise ValueError("Чат не найден")
    message = {"role": role, "text": text, "ts": _iso()}
    meta.setdefault("messages", []).append(message)
    meta["last_active"] = message["ts"]
    write_chat(workspace_id, chat_id, meta)
    if role == "user":
        update_chat_title_from_message(workspace_id, chat_id, text)
    else:
        _touch_chat_index(workspace_id, chat_id)
    return message


def list_messages(workspace_id: str, chat_id: str) -> list[dict]:
    meta = read_chat(workspace_id, chat_id)
    if meta is None:
        return []
    return list(meta.get("messages") or [])


def save_job(workspace_id: str, chat_id: str, job: dict | None) -> None:
    meta = read_chat(workspace_id, chat_id)
    if meta is None:
        raise ValueError("Чат не найден")
    meta["job"] = job
    meta["last_active"] = _iso()
    write_chat(workspace_id, chat_id, meta)
    _touch_chat_index(workspace_id, chat_id)


def get_job(workspace_id: str, chat_id: str) -> dict | None:
    meta = read_chat(workspace_id, chat_id)
    if meta is None:
        return None
    return meta.get("job")


def create_version_from_directory(
    workspace_id: str,
    chat_id: str,
    folder: Path,
    label: str = "",
) -> dict:
    files: list[tuple[str, bytes]] = []
    for path in package_files_like(folder):
        files.append((path.name, path.read_bytes()))
    return create_version_from_uploads(workspace_id, chat_id, files, label=label or "Правка")


def package_files_like(folder: Path) -> list[Path]:
    if not folder.is_dir():
        return []
    return sorted(
        path
        for path in folder.iterdir()
        if path.is_file() and path.suffix.lower() in ALLOWED_SUFFIXES and not path.name.startswith("~$")
    )


def copy_version_to(workspace_id: str, chat_id: str, version_id: str, destination: Path) -> None:
    source = version_dir(workspace_id, chat_id, version_id)
    if not source.is_dir():
        raise ValueError("Версия не найдена")
    if destination.exists():
        shutil.rmtree(destination)
    destination.mkdir(parents=True, exist_ok=True)
    for path in package_files_like(source):
        shutil.copy2(path, destination / path.name)


def next_version_id(workspace_id: str, chat_id: str) -> str:
    meta = read_chat(workspace_id, chat_id) or {}
    return _next_version_id(meta)
