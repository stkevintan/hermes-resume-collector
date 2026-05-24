from __future__ import annotations

import asyncio
import importlib.util
import logging
import os
import re
import shutil
import sys
import uuid
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from hermes_constants import get_hermes_home
from gateway.platforms.base import MessageType, _reply_anchor_for_event, _thread_metadata_for_source

try:
    from . import processor
except Exception:  # allows direct file loading in lightweight tests
    _processor_path = Path(__file__).with_name("processor.py")
    _spec = importlib.util.spec_from_file_location("resume_collector_processor", _processor_path)
    processor = importlib.util.module_from_spec(_spec)  # type: ignore[assignment]
    assert _spec and _spec.loader
    sys.modules[_spec.name] = processor
    _spec.loader.exec_module(processor)  # type: ignore[union-attr]

logger = logging.getLogger(__name__)

DEFAULT_TIMEOUT_SECONDS = 120
DEFAULT_ALLOWED_EXTENSIONS = {".pdf", ".docx", ".doc"}
TASKS: dict[str, "ResumeTask"] = {}
FINISHED_OUTPUTS: dict[str, Path] = {}
PLUGIN_LLM: Any = None


@dataclass(frozen=True)
class ResumeCollectorSettings:
    timeout_seconds: int = DEFAULT_TIMEOUT_SECONDS
    allowed_extensions: set[str] = field(default_factory=lambda: set(DEFAULT_ALLOWED_EXTENSIONS))
    send_json: bool = False
    send_xlsx: bool = True
    parse_with_llm: bool = True


@dataclass
class ResumeTask:
    job_id: str
    key: str
    source: Any
    input_dir: Path
    output_dir: Path
    debug: bool = False
    results: list[Any] = field(default_factory=list)
    processing_tasks: set[asyncio.Task] = field(default_factory=set)
    timeout_task: asyncio.Task | None = None
    lock: asyncio.Lock = field(default_factory=asyncio.Lock)
    finishing: bool = False
    finished_event: asyncio.Event = field(default_factory=asyncio.Event)


def register(ctx) -> None:
    global PLUGIN_LLM
    PLUGIN_LLM = getattr(ctx, "llm", None)
    ctx.register_hook("pre_gateway_dispatch", on_pre_gateway_dispatch)


def _bool_setting(value: Any, default: bool) -> bool:
    if isinstance(value, bool):
        return value
    if isinstance(value, str):
        lowered = value.strip().lower()
        if lowered in {"1", "true", "yes", "on"}:
            return True
        if lowered in {"0", "false", "no", "off"}:
            return False
    return default


def _settings() -> ResumeCollectorSettings:
    """Load resume_collector config with safe defaults."""
    raw: dict[str, Any] = {}
    try:
        from hermes_cli.config import load_config
        cfg = load_config()
        maybe = cfg.get("resume_collector") if isinstance(cfg, dict) else None
        if isinstance(maybe, dict):
            raw = maybe
    except Exception:
        raw = {}

    try:
        timeout = int(raw.get("timeout_seconds", DEFAULT_TIMEOUT_SECONDS))
    except Exception:
        timeout = DEFAULT_TIMEOUT_SECONDS
    timeout = max(5, min(timeout, 3600))

    raw_exts = raw.get("allowed_extensions", sorted(DEFAULT_ALLOWED_EXTENSIONS))
    allowed = set(DEFAULT_ALLOWED_EXTENSIONS)
    if isinstance(raw_exts, (list, tuple, set)):
        parsed = set()
        for ext in raw_exts:
            value = str(ext).strip().lower()
            if not value:
                continue
            parsed.add(value if value.startswith(".") else f".{value}")
        if parsed:
            allowed = parsed

    return ResumeCollectorSettings(
        timeout_seconds=timeout,
        allowed_extensions=allowed,
        send_json=_bool_setting(raw.get("send_json"), False),
        send_xlsx=_bool_setting(raw.get("send_xlsx"), True),
        parse_with_llm=_bool_setting(raw.get("parse_with_llm"), True),
    )


def _platform_name(event: Any) -> str:
    source = getattr(event, "source", None)
    platform = getattr(source, "platform", "")
    return str(getattr(platform, "value", platform) or "unknown").lower()


def _task_key(gateway: Any, event: Any) -> str:
    source = getattr(event, "source", None)
    platform = _platform_name(event)
    try:
        session_key = gateway._session_key_for_source(source)
    except Exception:
        chat_id = getattr(source, "chat_id", "")
        user_id = getattr(source, "user_id", "")
        session_key = f"{chat_id}:{user_id}"
    return f"{platform}:{session_key}"


def _is_authorized_gateway_user(event: Any, gateway: Any) -> bool:
    if not event or not gateway or getattr(event, "internal", False):
        return False
    source = getattr(event, "source", None)
    if source is None or getattr(source, "user_id", None) is None:
        return False
    try:
        return bool(gateway._is_user_authorized(source))
    except Exception:
        logger.warning("resume-collector: authorization check failed", exc_info=True)
        return False


def _parse_resume_command(text: str, *, active: bool = False) -> tuple[str, bool] | None:
    del active
    normalized = (text or "").strip().lower().replace("　", " ")
    normalized = normalized.replace("—", "--").replace("–", "--").replace("―", "--")
    normalized = re.sub(r"\s+", " ", normalized)
    # Telegram may append @BotName to slash commands.
    normalized = re.sub(r"^/resume@[a-z0-9_]+\b", "/resume", normalized)
    parts = normalized.split(" ") if normalized else []
    if len(parts) >= 2 and parts[0] == "/resume" and parts[1] == "start":
        flags = set(parts[2:])
        allowed_flags = {"--debug", "--debug=true"}
        if flags and not flags <= allowed_flags:
            return None
        return ("start", bool(flags & allowed_flags))
    if normalized == "/resume stop":
        return ("stop", False)
    return None


def _schedule(coro):
    try:
        loop = asyncio.get_running_loop()
    except RuntimeError:
        return asyncio.run(coro)
    return loop.create_task(coro)


def _active_task(gateway: Any, event: Any) -> ResumeTask | None:
    return TASKS.get(_task_key(gateway, event))


def _latest_recent_output_for_key(key: str) -> Path | None:
    path = FINISHED_OUTPUTS.get(key)
    if path and path.exists():
        return path
    return None


def _remember_finished_output(task: ResumeTask) -> None:
    FINISHED_OUTPUTS[task.key] = task.output_dir
    # Bound memory for long-lived gateway processes.
    if len(FINISHED_OUTPUTS) > 100:
        oldest_key = next(iter(FINISHED_OUTPUTS))
        FINISHED_OUTPUTS.pop(oldest_key, None)


def _extension_for_media(path: str, mime: str = "") -> str:
    ext = Path(path).suffix.lower()
    if ext:
        return ext
    mime = (mime or "").lower()
    if mime == "application/pdf":
        return ".pdf"
    if mime == "application/vnd.openxmlformats-officedocument.wordprocessingml.document":
        return ".docx"
    if mime == "application/msword":
        return ".doc"
    return ""


def _is_resume_document_event(event: Any) -> bool:
    if getattr(event, "message_type", None) != MessageType.DOCUMENT:
        return False
    return bool(getattr(event, "media_urls", None) or [])


def on_pre_gateway_dispatch(event=None, gateway=None, session_store=None, **kwargs):
    del session_store, kwargs
    if not _is_authorized_gateway_user(event, gateway):
        return {"action": "allow"}

    active = _active_task(gateway, event)
    command_info = _parse_resume_command(getattr(event, "text", "") or "", active=active is not None)
    command, debug = command_info if command_info else (None, False)

    if command == "start":
        _schedule(start_resume_task(event, gateway, debug=debug))
        return {"action": "skip", "reason": "resume task started"}

    if command == "stop":
        _schedule(stop_resume_task(event, gateway))
        return {"action": "skip", "reason": "resume task stopped"}

    if active and _is_resume_document_event(event):
        _schedule(collect_resume_documents(event, gateway))
        return {"action": "skip", "reason": "resume document collected"}

    return {"action": "allow"}


async def _send_text(gateway: Any, event: Any, text: str) -> None:
    adapter = gateway.adapters.get(event.source.platform)
    if adapter is None:
        logger.warning("resume-collector: no adapter for platform %s", event.source.platform)
        return
    metadata = _thread_metadata_for_source(event.source, _reply_anchor_for_event(event))
    await adapter.send(event.source.chat_id, text, metadata=metadata)


async def _send_document(gateway: Any, event: Any, path: Path, caption: str = "") -> None:
    adapter = gateway.adapters.get(event.source.platform)
    if adapter is None:
        logger.warning("resume-collector: no adapter for platform %s", event.source.platform)
        return
    metadata = _thread_metadata_for_source(event.source, _reply_anchor_for_event(event))
    try:
        result = await adapter.send_document(
            chat_id=event.source.chat_id,
            file_path=str(path),
            caption=caption,
            file_name=path.name,
            metadata=metadata,
        )
        if getattr(result, "success", True) is False:
            raise RuntimeError(getattr(result, "error", "send_document returned failure"))
    except Exception as exc:
        logger.warning("resume-collector: send_document failed for %s: %s", path, exc, exc_info=True)
        await adapter.send(
            event.source.chat_id,
            f"{caption}\n文件已生成，但平台发送失败。本地路径: {path}",
            metadata=metadata,
        )


def _safe_filename(name: str) -> str:
    base = Path(name or "resume").name.replace("\x00", "").strip() or "resume"
    return re.sub(r"[^\w.\- \u4e00-\u9fff]", "_", base)


async def start_resume_task(event: Any, gateway: Any, *, debug: bool = False) -> None:
    settings = _settings()
    key = _task_key(gateway, event)
    old = TASKS.pop(key, None)
    if old and old.timeout_task:
        old.timeout_task.cancel()
    if old:
        for pending in list(old.processing_tasks):
            pending.cancel()

    job_id = uuid.uuid4().hex[:12]
    root = Path(get_hermes_home()) / "resume-jobs" / job_id
    input_dir = root / "inputs"
    output_dir = root / "outputs"
    input_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)

    task = ResumeTask(job_id=job_id, key=key, source=event.source, input_dir=input_dir, output_dir=output_dir, debug=debug)
    TASKS[key] = task
    task.timeout_task = asyncio.create_task(_timeout_worker(task, gateway, event, settings.timeout_seconds))

    prefix = "已取消旧任务并创建新任务" if old else "任务创建成功"
    debug_note = "（debug：结束时会发送 JSON）" if debug else ""
    await _send_text(
        gateway,
        event,
        f"{prefix}{debug_note}，请在 {settings.timeout_seconds // 60 if settings.timeout_seconds >= 60 else settings.timeout_seconds}"
        f"{'分钟' if settings.timeout_seconds >= 60 else '秒'}内发送简历文件（支持 {'/'.join(sorted(ext.lstrip('.') for ext in settings.allowed_extensions))}）。发送 /resume stop 结束。",
    )


async def stop_resume_task(event: Any, gateway: Any) -> None:
    task = _active_task(gateway, event)
    if task is None:
        recent = _latest_recent_output_for_key(_task_key(gateway, event))
        if recent:
            await _send_text(
                gateway,
                event,
                f"当前没有进行中的简历任务。最近一个任务可能已超时自动结束。\n输出目录: {recent}",
            )
        else:
            await _send_text(gateway, event, "当前没有进行中的简历任务")
        return
    await finish_task(task, gateway, event, reason="manual")


async def _timeout_worker(task: ResumeTask, gateway: Any, event: Any, timeout_seconds: int) -> None:
    try:
        await asyncio.sleep(timeout_seconds)
        await finish_task(task, gateway, event, reason="timeout")
    except asyncio.CancelledError:
        return


async def collect_resume_documents(event: Any, gateway: Any) -> None:
    settings = _settings()
    task = _active_task(gateway, event)
    if task is None or task.finishing:
        return

    media_urls = list(getattr(event, "media_urls", None) or [])
    media_types = list(getattr(event, "media_types", None) or [])
    accepted = 0

    for idx, path_str in enumerate(media_urls):
        src = Path(path_str)
        mime = media_types[idx] if idx < len(media_types) else ""
        ext = _extension_for_media(str(src), mime)
        if ext not in settings.allowed_extensions:
            await _send_text(gateway, event, f"跳过非简历文件: {src.name}（仅支持 {'/'.join(sorted(e.lstrip('.') for e in settings.allowed_extensions))}）")
            continue
        if not src.exists() or not src.is_file():
            await _send_text(gateway, event, f"文件不可读取: {src.name}")
            continue

        accepted += 1
        dst_name = f"{len(task.processing_tasks) + accepted:03d}_{_safe_filename(src.name)}"
        if Path(dst_name).suffix.lower() != ext:
            dst_name += ext
        dst = task.input_dir / dst_name
        shutil.copy2(src, dst)

        proc_task = asyncio.create_task(_process_one(task, dst, settings=settings, gateway=gateway, event=event))
        task.processing_tasks.add(proc_task)
        proc_task.add_done_callback(lambda done, task=task: task.processing_tasks.discard(done))
        await _send_text(gateway, event, f"正在处理: {src.name}")

    if accepted == 0 and media_urls:
        logger.info("resume-collector: no accepted resume documents in event")


def _short_error(error: str, *, limit: int = 700) -> str:
    error = re.sub(r"\s+", " ", str(error or "")).strip()
    if len(error) > limit:
        return error[: limit - 1] + "…"
    return error


def _format_processing_error(file_name: str, error: str) -> str:
    return f"处理出错: {file_name}\n{_short_error(error)}"


async def _process_one(task: ResumeTask, path: Path, *, settings: ResumeCollectorSettings, gateway: Any, event: Any) -> None:
    try:
        result = await processor.process_resume_file(path, llm=PLUGIN_LLM if settings.parse_with_llm else None)
    except asyncio.CancelledError:
        logger.info("resume-collector: processing cancelled for %s", path)
        raise
    except Exception as exc:
        logger.warning("resume-collector: processing failed for %s: %s", path, exc, exc_info=True)
        result = processor.ResumeResult(file_name=path.name, file_type=path.suffix.lower(), error=str(exc))
    async with task.lock:
        task.results.append(result)
    if getattr(result, "error", ""):
        await _send_text(gateway, event, _format_processing_error(result.file_name, result.error))


async def finish_task(task: ResumeTask, gateway: Any, event: Any, reason: str = "manual") -> None:
    settings = _settings()
    current_task = asyncio.current_task()
    async with task.lock:
        if task.finishing:
            wait_for_existing = True
        else:
            task.finishing = True
            wait_for_existing = False
    if wait_for_existing:
        await task.finished_event.wait()
        return

    try:
        TASKS.pop(task.key, None)
        if task.timeout_task and task.timeout_task is not current_task:
            task.timeout_task.cancel()

        pending = list(task.processing_tasks)
        if pending:
            await _send_text(gateway, event, f"正在等待 {len(pending)} 个后台解析任务完成…")
            await asyncio.gather(*pending, return_exceptions=True)

        if not task.results:
            await _send_text(gateway, event, "任务结束，未收到任何简历文件")
            _remember_finished_output(task)
            return

        json_path = task.output_dir / "resumes.json"
        xlsx_path = task.output_dir / "简历汇总.xlsx"
        send_json = bool(settings.send_json or task.debug)
        if send_json:
            processor.export_json(task.results, json_path)
        if settings.send_xlsx:
            processor.export_xlsx(task.results, xlsx_path)

        suffix = "（超时自动结束）" if reason == "timeout" else ""
        await _send_text(gateway, event, f"共处理 {len(task.results)} 份简历{suffix}")
        if send_json:
            await _send_document(gateway, event, json_path, caption="resumes.json")
        if settings.send_xlsx:
            await _send_document(gateway, event, xlsx_path, caption="简历汇总.xlsx")
        _remember_finished_output(task)
    finally:
        task.finished_event.set()
