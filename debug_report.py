"""Дамп активного чата для разбора сбоев: без API-ключей и секретов."""

from __future__ import annotations

import json
import os
import platform
import re
import sys
import zipfile
from datetime import datetime, timezone
from pathlib import Path

import sessions

_SECRET_RE = re.compile(
    r"(?i)(api[_-]?key|authorization|bearer|yandex_api_key|password|secret|token)\s*[:=]\s*([^\s,;\"']+)"
)
_BEARER_RE = re.compile(r"(?i)\bBearer\s+[A-Za-z0-9\-._~+/]+=*")


def _iso() -> str:
    return datetime.now(timezone.utc).isoformat()


def _redact_text(value: str) -> str:
    text = _SECRET_RE.sub(r"\1=[REDACTED]", value)
    return _BEARER_RE.sub("Bearer [REDACTED]", text)


def _sanitize(value):
    if isinstance(value, dict):
        out = {}
        for key, item in value.items():
            key_l = str(key).lower()
            if any(part in key_l for part in ("api_key", "password", "secret", "token", "authorization")):
                out[key] = "[REDACTED]"
            else:
                out[key] = _sanitize(item)
        return out
    if isinstance(value, list):
        return [_sanitize(item) for item in value]
    if isinstance(value, str):
        return _redact_text(value)
    return value


def _runtime_info() -> dict:
    folder = bool(os.getenv("YANDEX_FOLDER_ID", "").strip())
    model = os.getenv("YANDEX_MODEL", "").strip() or "(default from folder)"
    return {
        "python": sys.version.split()[0],
        "platform": platform.platform(),
        "yandex_api_key_set": bool(os.getenv("YANDEX_API_KEY", "").strip()),
        "yandex_folder_id_set": folder,
        "yandex_model": model,
    }


def build_report(workspace_id: str, chat_id: str) -> dict:
    workspace = sessions.load_workspace(workspace_id)
    chat = sessions.read_chat(workspace_id, chat_id)
    if workspace is None or chat is None:
        raise ValueError("Чат не найден")
    package = sessions.package_state(workspace_id, chat_id)
    job = chat.get("job")
    return {
        "generated_at": _iso(),
        "workspace": {
            "id": workspace.get("id"),
            "created_at": workspace.get("created_at"),
            "last_active": workspace.get("last_active"),
            "active_chat": workspace.get("active_chat"),
            "chats": sessions.list_chats(workspace_id),
        },
        "chat": {
            "id": chat.get("id"),
            "title": chat.get("title"),
            "created_at": chat.get("created_at"),
            "last_active": chat.get("last_active"),
            "active_version": chat.get("active_version"),
            "versions": chat.get("versions") or [],
        },
        "package": package,
        "messages": chat.get("messages") or [],
        "job": _sanitize(job) if job else None,
        "runtime": _runtime_info(),
        "note": "API-ключи и секреты в отчёт не входят. В архиве также лежат файлы версий пакета.",
    }


def write_report_zip(workspace_id: str, chat_id: str, target: Path) -> Path:
    report = build_report(workspace_id, chat_id)
    target.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr(
            "report.json",
            json.dumps(report, ensure_ascii=False, indent=2),
        )
        for item in report["package"].get("versions") or []:
            version_id = item["id"]
            folder = sessions.version_dir(workspace_id, chat_id, version_id)
            for name in item.get("files") or []:
                path = folder / name
                if path.is_file():
                    archive.write(path, arcname=f"versions/{version_id}/{name}")
        work = sessions.work_dir(workspace_id, chat_id)
        if work.is_dir():
            for path in sessions.package_files_like(work):
                archive.write(path, arcname=f"work/{path.name}")
    return target
