"""Веб-оболочка: сессии чата и статика. Запуск:

  ./venv/bin/uvicorn server:app --host 0.0.0.0 --port 8000
"""

from __future__ import annotations

import tempfile
from datetime import datetime, timezone
from pathlib import Path

from fastapi import FastAPI, File, HTTPException, Request, Response, UploadFile
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field
from starlette.background import BackgroundTask

import debug_report
import jobs
import sessions

STATIC = Path(__file__).resolve().parent / "static"

app = FastAPI(title="exp-agent")
app.mount("/static", StaticFiles(directory=STATIC), name="static")


@app.on_event("startup")
def _startup() -> None:
    sessions.DATA.mkdir(parents=True, exist_ok=True)
    sessions.cleanup_expired()


def _set_cookie(response: Response, workspace_id: str) -> None:
    response.set_cookie(
        key=sessions.COOKIE_NAME,
        value=workspace_id,
        max_age=sessions.TTL_SECONDS,
        httponly=True,
        samesite="lax",
        path="/",
    )


def resolve_workspace(request: Request) -> tuple[str, str]:
    """Возвращает (workspace_id, active_chat_id). Cookie ставит вызывающий."""
    sessions.cleanup_expired()
    raw = request.cookies.get(sessions.COOKIE_NAME, "").strip()
    if raw and sessions.workspace_alive(raw):
        meta = sessions.touch_workspace(raw)
        if meta is not None:
            chat_id = meta.get("active_chat")
            if chat_id and sessions.read_chat(raw, chat_id) is not None:
                return raw, chat_id
            chats = meta.get("chats") or []
            if chats:
                chat_id = chats[-1]["id"]
                sessions.set_active_chat(raw, chat_id)
                return raw, chat_id
    workspace_id = sessions.create_workspace()
    meta = sessions.load_workspace(workspace_id)
    assert meta is not None and meta.get("active_chat")
    return workspace_id, meta["active_chat"]


def _public_package(state: dict) -> dict:
    return {
        "active_version": state.get("active_version"),
        "files": state.get("files") or [],
        "versions": [
            {
                "id": item["id"],
                "label": item.get("label") or item["id"],
                "created_at": item.get("created_at"),
                "files": item.get("files") or [],
            }
            for item in state.get("versions") or []
        ],
    }


def _public_state(workspace_id: str, chat_id: str) -> dict:
    state = jobs.chat_state(workspace_id, chat_id)
    return {
        "ok": True,
        "package": _public_package(state["package"]),
        "messages": state["messages"],
        "job": state["job"],
        "chats": state["chats"],
        "active_chat": state["active_chat"],
        "max_chats": sessions.MAX_CHATS,
    }


class ActiveBody(BaseModel):
    version: str = Field(min_length=1)


class ChatBody(BaseModel):
    message: str = Field(min_length=1)


class NewChatBody(BaseModel):
    confirm: bool = False


class ActiveChatBody(BaseModel):
    chat: str = Field(min_length=1)


@app.get("/")
def index(request: Request):
    workspace_id, _chat_id = resolve_workspace(request)
    response = FileResponse(STATIC / "index.html")
    _set_cookie(response, workspace_id)
    return response


@app.get("/api/session")
def api_session(request: Request, response: Response):
    workspace_id, chat_id = resolve_workspace(request)
    _set_cookie(response, workspace_id)
    return _public_state(workspace_id, chat_id)


@app.post("/api/session/new")
def api_session_new(request: Request, response: Response, body: NewChatBody | None = None):
    """Новый чат в том же workspace. При лимите без confirm → 409."""
    sessions.cleanup_expired()
    payload = body or NewChatBody()
    workspace_id, chat_id = resolve_workspace(request)
    if jobs.is_running(workspace_id, chat_id):
        raise HTTPException(status_code=400, detail="Дождитесь окончания текущей правки")
    try:
        meta = sessions.create_chat(workspace_id, confirm=payload.confirm)
    except sessions.ChatLimitError as error:
        return JSONResponse(
            status_code=409,
            content={
                "need_confirm": True,
                "max_chats": sessions.MAX_CHATS,
                "evict": error.evict,
                "detail": (
                    f"Уже есть {sessions.MAX_CHATS} чатов. "
                    f"Если создать новый, будет удалён самый старый: «{error.evict.get('title') or 'чат'}»."
                ),
            },
        )
    except ValueError as error:
        raise HTTPException(status_code=400, detail=str(error)) from error
    _set_cookie(response, workspace_id)
    return _public_state(workspace_id, meta["active_chat"])


@app.post("/api/session/active")
def api_session_active(body: ActiveChatBody, request: Request, response: Response):
    workspace_id, current_chat = resolve_workspace(request)
    if jobs.is_running(workspace_id, current_chat):
        raise HTTPException(status_code=400, detail="Дождитесь окончания текущей правки")
    try:
        sessions.set_active_chat(workspace_id, body.chat.strip())
    except ValueError as error:
        raise HTTPException(status_code=404, detail=str(error)) from error
    _set_cookie(response, workspace_id)
    return _public_state(workspace_id, body.chat.strip())


@app.get("/api/package")
def api_package(request: Request, response: Response):
    workspace_id, chat_id = resolve_workspace(request)
    _set_cookie(response, workspace_id)
    return _public_package(sessions.package_state(workspace_id, chat_id))


@app.post("/api/package/upload")
async def api_upload(request: Request, response: Response, files: list[UploadFile] = File(...)):
    workspace_id, chat_id = resolve_workspace(request)
    _set_cookie(response, workspace_id)
    payload: list[tuple[str, bytes]] = []
    for item in files:
        data = await item.read()
        payload.append((item.filename or "", data))
    try:
        state = sessions.create_version_from_uploads(workspace_id, chat_id, payload)
    except ValueError as error:
        raise HTTPException(status_code=400, detail=str(error)) from error
    return _public_package(state)


@app.post("/api/package/active")
def api_active(body: ActiveBody, request: Request, response: Response):
    workspace_id, chat_id = resolve_workspace(request)
    _set_cookie(response, workspace_id)
    try:
        state = sessions.set_active_version(workspace_id, chat_id, body.version.strip())
    except ValueError as error:
        raise HTTPException(status_code=404, detail=str(error)) from error
    return _public_package(state)


@app.get("/api/package/file/{filename}")
def api_file(filename: str, request: Request, response: Response, version: str = ""):
    workspace_id, chat_id = resolve_workspace(request)
    _set_cookie(response, workspace_id)
    meta = sessions.read_chat(workspace_id, chat_id) or {}
    version_id = version.strip() or meta.get("active_version")
    if not version_id:
        raise HTTPException(status_code=404, detail="Нет активной версии")
    path = sessions.resolve_file(workspace_id, chat_id, version_id, filename)
    if path is None:
        raise HTTPException(status_code=404, detail="Файл не найден")
    return FileResponse(path, filename=path.name)


@app.delete("/api/package/file/{filename}")
def api_delete_file(filename: str, request: Request, response: Response, version: str = ""):
    workspace_id, chat_id = resolve_workspace(request)
    _set_cookie(response, workspace_id)
    meta = sessions.read_chat(workspace_id, chat_id) or {}
    version_id = version.strip() or meta.get("active_version")
    if not version_id:
        raise HTTPException(status_code=404, detail="Нет активной версии")
    try:
        state = sessions.delete_file(workspace_id, chat_id, version_id, filename)
    except ValueError as error:
        raise HTTPException(status_code=404, detail=str(error)) from error
    return _public_package(state)


@app.get("/api/package/zip")
def api_zip(request: Request, response: Response, version: str = ""):
    workspace_id, chat_id = resolve_workspace(request)
    _set_cookie(response, workspace_id)
    meta = sessions.read_chat(workspace_id, chat_id) or {}
    version_id = version.strip() or meta.get("active_version")
    if not version_id:
        raise HTTPException(status_code=404, detail="Нет активной версии")
    handle = tempfile.NamedTemporaryFile(suffix=".zip", delete=False)
    temporary = Path(handle.name)
    handle.close()
    try:
        sessions.build_zip(workspace_id, chat_id, version_id, temporary)
    except ValueError as error:
        temporary.unlink(missing_ok=True)
        raise HTTPException(status_code=404, detail=str(error)) from error

    def _cleanup() -> None:
        temporary.unlink(missing_ok=True)

    return FileResponse(
        temporary,
        filename=f"package-{version_id}.zip",
        media_type="application/zip",
        background=BackgroundTask(_cleanup),
    )


@app.get("/api/chat")
def api_chat_state(request: Request, response: Response):
    workspace_id, chat_id = resolve_workspace(request)
    _set_cookie(response, workspace_id)
    return _public_state(workspace_id, chat_id)


@app.post("/api/chat")
def api_chat_send(body: ChatBody, request: Request, response: Response):
    workspace_id, chat_id = resolve_workspace(request)
    _set_cookie(response, workspace_id)
    try:
        state = jobs.start_or_continue(workspace_id, chat_id, body.message)
    except ValueError as error:
        raise HTTPException(status_code=400, detail=str(error)) from error
    return {
        "ok": True,
        "messages": state["messages"],
        "job": state["job"],
        "package": _public_package(state["package"]),
        "chats": state["chats"],
        "active_chat": state["active_chat"],
        "max_chats": sessions.MAX_CHATS,
    }


@app.get("/api/debug-report")
def api_debug_report(request: Request, response: Response):
    workspace_id, chat_id = resolve_workspace(request)
    _set_cookie(response, workspace_id)
    handle = tempfile.NamedTemporaryFile(suffix=".zip", delete=False)
    temporary = Path(handle.name)
    handle.close()
    try:
        debug_report.write_report_zip(workspace_id, chat_id, temporary)
    except ValueError as error:
        temporary.unlink(missing_ok=True)
        raise HTTPException(status_code=404, detail=str(error)) from error

    stamp = datetime.now(timezone.utc).strftime("%Y%m%d-%H%M%S")
    short = chat_id[:8]

    def _cleanup() -> None:
        temporary.unlink(missing_ok=True)

    return FileResponse(
        temporary,
        filename=f"exp-agent-report-{short}-{stamp}.zip",
        media_type="application/zip",
        background=BackgroundTask(_cleanup),
    )


@app.get("/api/health")
def health():
    return {"ok": True}
