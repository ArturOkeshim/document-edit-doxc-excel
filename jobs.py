"""Фоновые правки пакета для веб-чатов."""

from __future__ import annotations

import secrets
import shutil
import threading
import traceback
from datetime import datetime, timezone

import agent
import sessions

_lock = threading.Lock()
_running: set[str] = set()


def _iso() -> str:
    return datetime.now(timezone.utc).isoformat()


def _job_key(workspace_id: str, chat_id: str) -> str:
    return f"{workspace_id}:{chat_id}"


def _public_job(job: dict | None) -> dict | None:
    if not job:
        return None
    return {
        "id": job.get("id"),
        "status": job.get("status"),
        "question": job.get("question") or "",
        "events": list(job.get("events") or []),
        "result": job.get("result") or "",
        "error": job.get("error") or "",
        "started_at": job.get("started_at"),
        "finished_at": job.get("finished_at"),
        "base_version": job.get("base_version"),
        "result_version": job.get("result_version"),
    }


def chat_state(workspace_id: str, chat_id: str) -> dict:
    return {
        "messages": sessions.list_messages(workspace_id, chat_id),
        "job": _public_job(sessions.get_job(workspace_id, chat_id)),
        "package": sessions.package_state(workspace_id, chat_id),
        "chats": sessions.list_chats(workspace_id),
        "active_chat": chat_id,
    }


def is_running(workspace_id: str, chat_id: str) -> bool:
    key = _job_key(workspace_id, chat_id)
    with _lock:
        if key in _running:
            return True
    job = sessions.get_job(workspace_id, chat_id) or {}
    return job.get("status") == "running"


def _append_event(workspace_id: str, chat_id: str, text: str) -> None:
    job = sessions.get_job(workspace_id, chat_id)
    if not job:
        return
    events = list(job.get("events") or [])
    events.append({"ts": _iso(), "text": text})
    job["events"] = events[-80:]
    sessions.save_job(workspace_id, chat_id, job)


def _set_job(workspace_id: str, chat_id: str, **fields) -> dict:
    job = sessions.get_job(workspace_id, chat_id) or {}
    job.update(fields)
    sessions.save_job(workspace_id, chat_id, job)
    return job


def _run_body(workspace_id: str, chat_id: str, request_text: str, resume: bool) -> None:
    key = _job_key(workspace_id, chat_id)
    work = sessions.work_dir(workspace_id, chat_id)
    try:
        job = sessions.get_job(workspace_id, chat_id) or {}
        base_version = job.get("base_version")
        if not resume:
            if not base_version:
                raise ValueError("Нет активной версии пакета")
            sessions.copy_version_to(workspace_id, chat_id, base_version, work)

        def on_event(text: str) -> None:
            _append_event(workspace_id, chat_id, text)

        with agent.bind_workspace(work, work):
            if resume:
                prompt = job.get("prompt") or ""
                answer = job.get("pending_answer") or ""
                prompt = f"{prompt}\nУточнение пользователя: {answer}"
                asked = int(job.get("asked") or 0) + 1
                reports = list(job.get("reports") or [])
                outcome = agent.run_planner(
                    request_text,
                    prompt=prompt,
                    asked=asked,
                    reports=reports,
                    on_event=on_event,
                )
            else:
                outcome = agent.run_planner(request_text, on_event=on_event)

        if outcome.status == "question":
            _set_job(
                workspace_id,
                chat_id,
                status="waiting_question",
                question=outcome.message,
                prompt=outcome.prompt,
                asked=outcome.asked,
                reports=outcome.reports,
                pending_answer="",
                finished_at=None,
            )
            sessions.add_message(
                workspace_id,
                chat_id,
                "question",
                "Нужен ваш ответ — без него правка не продолжится.\n\n" + outcome.message,
            )
            return

        if outcome.status == "error":
            _set_job(
                workspace_id,
                chat_id,
                status="error",
                error=outcome.message,
                result="",
                question="",
                finished_at=_iso(),
                prompt=outcome.prompt,
                asked=outcome.asked,
                reports=outcome.reports,
            )
            sessions.add_message(workspace_id, chat_id, "assistant", outcome.message)
            return

        if outcome.status == "refuse":
            summary = outcome.message.strip() or "Правки не требуются."
            _set_job(
                workspace_id,
                chat_id,
                status="done",
                result=summary,
                question="",
                error="",
                finished_at=_iso(),
                result_version=None,
                prompt=outcome.prompt,
                asked=outcome.asked,
                reports=outcome.reports,
            )
            sessions.add_message(workspace_id, chat_id, "assistant", summary)
            return

        next_id = sessions.next_version_id(workspace_id, chat_id)
        state = sessions.create_version_from_directory(
            workspace_id,
            chat_id,
            work,
            label=f"Правка {next_id}",
        )
        summary = outcome.message.strip() or "Правка выполнена."
        _set_job(
            workspace_id,
            chat_id,
            status="done",
            result=summary,
            question="",
            error="",
            finished_at=_iso(),
            result_version=state.get("active_version"),
            prompt=outcome.prompt,
            asked=outcome.asked,
            reports=outcome.reports,
        )
        sessions.add_message(workspace_id, chat_id, "assistant", summary)
    except Exception as error:
        _set_job(
            workspace_id,
            chat_id,
            status="error",
            error=str(error),
            finished_at=_iso(),
            trace=traceback.format_exc(),
        )
        sessions.add_message(workspace_id, chat_id, "assistant", f"Ошибка правки: {error}")
    finally:
        with _lock:
            _running.discard(key)
        job_now = sessions.get_job(workspace_id, chat_id) or {}
        if work.exists() and job_now.get("status") != "waiting_question":
            shutil.rmtree(work, ignore_errors=True)


def start_or_continue(workspace_id: str, chat_id: str, text: str) -> dict:
    text = text.strip()
    if not text:
        raise ValueError("Пустое сообщение")

    key = _job_key(workspace_id, chat_id)
    with _lock:
        if key in _running:
            raise ValueError("Дождитесь окончания текущей правки")
        job = sessions.get_job(workspace_id, chat_id)
        status = (job or {}).get("status")
        if status == "running":
            raise ValueError("Дождитесь окончания текущей правки")
        resume = status == "waiting_question"
        if not resume:
            state = sessions.package_state(workspace_id, chat_id)
            if not state.get("active_version"):
                raise ValueError("Сначала загрузите пакет документов")
            if not state.get("files"):
                raise ValueError("В активной версии нет файлов")

        _running.add(key)

    if resume:
        sessions.add_message(workspace_id, chat_id, "user", text)
        _set_job(
            workspace_id,
            chat_id,
            status="running",
            pending_answer=text,
            question="",
            finished_at=None,
            error="",
        )
        sessions.add_message(workspace_id, chat_id, "progress", "Продолжаю правку с вашим ответом…")
        request_text = (job or {}).get("request") or text
    else:
        sessions.add_message(workspace_id, chat_id, "user", text)
        job_id = secrets.token_urlsafe(8)
        base = sessions.package_state(workspace_id, chat_id)["active_version"]
        _set_job(
            workspace_id,
            chat_id,
            id=job_id,
            status="running",
            request=text,
            base_version=base,
            result_version=None,
            question="",
            pending_answer="",
            prompt="",
            asked=0,
            reports=[],
            events=[],
            result="",
            error="",
            started_at=_iso(),
            finished_at=None,
        )
        sessions.add_message(
            workspace_id,
            chat_id,
            "progress",
            "Запускаю правку. Обычно это занимает от 30 секунд до пары минут.",
        )
        request_text = text

    thread = threading.Thread(
        target=_run_body,
        args=(workspace_id, chat_id, request_text, resume),
        daemon=True,
    )
    thread.start()
    return chat_state(workspace_id, chat_id)
