from __future__ import annotations

import asyncio
import importlib.util
import json
import os
import struct
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path
from types import SimpleNamespace

PLUGIN_DIR = Path(__file__).resolve().parent


def load_module(name: str, path: Path):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    assert spec and spec.loader
    sys.modules[name] = module
    spec.loader.exec_module(module)
    return module


def test_processor_supports_docx_pdf_and_exports_json_xlsx(tmp_path: Path):
    processor = load_module("resume_processor_test", PLUGIN_DIR / "processor.py")

    for suffix in (".pdf", ".docx", ".doc"):
        assert processor.allowed_resume_ext(tmp_path / f"resume{suffix}")

    result = processor.ResumeResult(
        file_name="alice.docx",
        file_type=".docx",
        content="stub content",
        entry=processor.ResumeEntry(subject="数学", name="Alice", age=30),
    )
    json_path = tmp_path / "resumes.json"
    xlsx_path = tmp_path / "简历汇总.xlsx"

    processor.export_json([result], json_path)
    processor.export_xlsx([result], xlsx_path)

    data = json.loads(json_path.read_text(encoding="utf-8"))
    assert data[0]["file_name"] == "alice.docx"
    assert data[0]["entry"]["学科"] == "数学"
    assert data[0]["entry"]["姓名"] == "Alice"

    assert xlsx_path.exists()
    with zipfile.ZipFile(xlsx_path) as zf:
        workbook = zf.read("xl/workbook.xml").decode("utf-8")
        sheet1 = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
    assert "数学" in workbook
    assert "Alice" in sheet1
    assert "序号" in sheet1


def test_processor_parses_llm_json_with_chinese_fields():
    processor = load_module("resume_processor_parse_test", PLUGIN_DIR / "processor.py")
    entry = processor.entry_from_mapping({"学科": "语文", "姓名": "张三", "年龄": "31", "手机号码": "13800000000"})
    assert entry.subject == "语文"
    assert entry.name == "张三"
    assert entry.age == 31
    assert entry.phone_number == "13800000000"


def test_processor_finds_plugin_local_markitdown(tmp_path: Path, monkeypatch):
    processor = load_module("resume_processor_markitdown_test", PLUGIN_DIR / "processor.py")
    fake_cli = tmp_path / "markitdown"
    fake_cli.write_text("#!/bin/sh\necho ok\n", encoding="utf-8")
    fake_cli.chmod(0o755)
    monkeypatch.setattr(processor, "PLUGIN_VENDOR_BIN_DIR", tmp_path)
    monkeypatch.setattr(processor, "PLUGIN_VENDOR_SCRIPT_DIR", tmp_path / "missing-bin")
    monkeypatch.setattr(processor.shutil, "which", lambda name: None)

    assert processor.find_markitdown_command() == [str(fake_cli)]


def test_processor_finds_vendor_markitdown_script(tmp_path: Path, monkeypatch):
    processor = load_module("resume_processor_vendor_markitdown_test", PLUGIN_DIR / "processor.py")
    vendor_bin = tmp_path / "vendor" / "bin"
    vendor_bin.mkdir(parents=True)
    fake_cli = vendor_bin / "markitdown"
    fake_cli.write_text("#!/bin/sh\necho ok\n", encoding="utf-8")
    fake_cli.chmod(0o755)
    monkeypatch.setattr(processor, "PLUGIN_VENDOR_BIN_DIR", tmp_path / "missing-venv-bin")
    monkeypatch.setattr(processor, "PLUGIN_VENDOR_SCRIPT_DIR", vendor_bin)
    monkeypatch.setattr(processor.shutil, "which", lambda name: None)

    assert processor.find_markitdown_command() == [str(fake_cli)]


def test_processor_subprocess_env_includes_vendor(tmp_path: Path, monkeypatch):
    processor = load_module("resume_processor_vendor_env_test", PLUGIN_DIR / "processor.py")
    vendor = tmp_path / "vendor"
    vendor.mkdir()
    monkeypatch.setattr(processor, "PLUGIN_VENDOR_DIR", vendor)
    monkeypatch.setattr(processor, "PLUGIN_DIR", tmp_path)
    monkeypatch.setenv("PYTHONPATH", "/existing/path")

    env = processor._plugin_subprocess_env()
    paths = env["PYTHONPATH"].split(os.pathsep)
    assert str(vendor) in paths
    assert "/existing/path" in paths


def build_doc_streams_for_text(text: str, *, compressed: bool = False):
    encoded = text.encode("latin-1") if compressed else text.encode("utf-16le")
    fc = 0x200 if compressed else 0x100
    word_doc_size = fc // 2 + len(encoded) + 256 if compressed else fc + len(encoded) + 256
    word_doc = bytearray(word_doc_size)
    word_doc[0:2] = struct.pack("<H", 0xA5EC)
    word_doc[0x0A:0x0C] = struct.pack("<H", 0)
    word_doc[0x20:0x22] = struct.pack("<H", 0)
    word_doc[0x22:0x24] = struct.pack("<H", 0)
    word_doc[0x24:0x26] = struct.pack("<H", 34)
    start = fc // 2 if compressed else fc
    word_doc[start:start + len(encoded)] = encoded

    cp_count = len(text)
    fc_field = fc | (1 << 30) if compressed else fc
    plc_pcd = struct.pack("<II", 0, cp_count) + b"\x00\x00" + struct.pack("<I", fc_field) + b"\x00\x00"
    clx = b"\x02" + struct.pack("<I", len(plc_pcd)) + plc_pcd
    word_doc[0x26 + 33 * 8:0x26 + 33 * 8 + 8] = struct.pack("<II", 0, len(clx))
    return bytes(word_doc), clx


def test_processor_parses_doc_piece_table_utf16_and_compressed_text():
    processor = load_module("resume_processor_doc_piece_test", PLUGIN_DIR / "processor.py")

    word_doc, clx = build_doc_streams_for_text("张三\r语文教师", compressed=False)
    assert processor.doc_parse_clx(word_doc, clx) == "张三\n语文教师"

    word_doc, clx = build_doc_streams_for_text("Alice\rMath", compressed=True)
    assert processor.doc_parse_clx(word_doc, clx) == "Alice\nMath"


def test_processor_extracts_doc_text_with_olefile_streams(tmp_path: Path, monkeypatch):
    processor = load_module("resume_processor_doc_olefile_test", PLUGIN_DIR / "processor.py")
    word_doc, table = build_doc_streams_for_text("张三\r语文教师", compressed=False)
    doc_file = tmp_path / "resume.doc"
    doc_file.write_bytes(b"fake ole container")

    class FakeOle:
        def __init__(self, path):
            self.streams = {"WordDocument": word_doc, "0Table": table}
        def exists(self, name):
            return name in self.streams
        def openstream(self, name):
            import io
            return io.BytesIO(self.streams[name])
        def close(self):
            pass

    monkeypatch.setattr(processor, "_load_olefile_module", lambda: SimpleNamespace(OleFileIO=FakeOle))
    assert processor.extract_doc_text(doc_file) == "张三\n语文教师"


def test_processor_reports_extraction_errors_without_stub_entries(tmp_path: Path, monkeypatch):
    async def scenario():
        processor = load_module("resume_processor_no_stub_extraction_test", PLUGIN_DIR / "processor.py")
        bad_pdf = tmp_path / "bad.pdf"
        bad_pdf.write_bytes(b"not a pdf")

        async def fail_extract(path):
            raise RuntimeError("extract boom")

        monkeypatch.setattr(processor, "extract_text_async", fail_extract)
        result = await processor.process_resume_file(bad_pdf, llm=None)
        assert result.content == ""
        assert result.entry is None
        assert "extract boom" in result.error

    asyncio.run(scenario())


def test_processor_reports_parse_errors_without_stub_entries(tmp_path: Path, monkeypatch):
    async def scenario():
        processor = load_module("resume_processor_no_stub_parse_test", PLUGIN_DIR / "processor.py")
        pdf = tmp_path / "resume.pdf"
        pdf.write_bytes(b"fake")

        async def fake_extract(path):
            return "张三 语文教师"

        async def fail_parse(content, llm=None):
            raise RuntimeError("parse boom")

        monkeypatch.setattr(processor, "extract_text_async", fake_extract)
        monkeypatch.setattr(processor, "parse_resume", fail_parse)
        result = await processor.process_resume_file(pdf, llm=object())
        assert result.content == "张三 语文教师"
        assert result.entry is None
        assert "parse boom" in result.error

    asyncio.run(scenario())


@dataclass
class FakeSource:
    platform: object = "telegram"
    chat_id: str = "chat-1"
    user_id: str = "user-1"
    user_name: str = "User"
    thread_id: str | None = None
    chat_type: str = "dm"


class FakeAdapter:
    def __init__(self):
        self.messages = []
        self.documents = []

    async def send(self, chat_id, content, metadata=None, **kwargs):
        self.messages.append((chat_id, content, metadata))
        return SimpleNamespace(success=True)

    async def send_document(self, chat_id, file_path, caption=None, file_name=None, metadata=None, **kwargs):
        self.documents.append((chat_id, Path(file_path).name, caption, file_name, metadata))
        return SimpleNamespace(success=True)


class FakeGateway:
    def __init__(self, adapter):
        self.adapters = {"telegram": adapter, "weixin": adapter}

    def _is_user_authorized(self, source):
        return True

    def _session_key_for_source(self, source):
        return f"{source.platform}:{source.chat_id}:{source.user_id}"


def make_event(text="", platform="telegram", media_urls=None, media_types=None):
    plugin = load_module("resume_plugin_for_event", PLUGIN_DIR / "__init__.py")
    return SimpleNamespace(
        text=text,
        message_type=plugin.MessageType.DOCUMENT if media_urls else plugin.MessageType.TEXT,
        media_urls=media_urls or [],
        media_types=media_types or [],
        source=FakeSource(platform=platform),
        internal=False,
        message_id="msg-1",
    )



def test_plugin_only_accepts_slash_resume_commands():
    plugin = load_module("resume_plugin_command_test", PLUGIN_DIR / "__init__.py")
    assert plugin._parse_resume_command("/resume start") == ("start", False)
    assert plugin._parse_resume_command("/resume start --debug") == ("start", True)
    assert plugin._parse_resume_command("/resume start —debug") == ("start", True)
    assert plugin._parse_resume_command("/resume start --debug=true") == ("start", True)
    assert plugin._parse_resume_command("/resume stop") == ("stop", False)
    assert plugin._parse_resume_command("/resume@SomeBot start") == ("start", False)
    assert plugin._parse_resume_command("resume start") is None
    assert plugin._parse_resume_command("resume stop") is None
    assert plugin._parse_resume_command("stop", active=True) is None
    assert plugin._parse_resume_command("简历开始") is None

def test_plugin_collects_pdf_docx_and_finishes_for_multiple_platforms(tmp_path: Path, monkeypatch):
    async def scenario():
        plugin = load_module("resume_plugin_test", PLUGIN_DIR / "__init__.py")
        processor = load_module("resume_processor_test2", PLUGIN_DIR / "processor.py")
        plugin.TASKS.clear()
        plugin.FINISHED_OUTPUTS.clear()
        monkeypatch.setattr(plugin, "get_hermes_home", lambda: str(tmp_path))
        monkeypatch.setattr(plugin, "_settings", lambda: plugin.ResumeCollectorSettings(timeout_seconds=60))

        async def fake_process(path: Path, llm=None):
            return processor.ResumeResult(
                file_name=path.name,
                file_type=path.suffix.lower(),
                entry=processor.ResumeEntry(subject="其他", name=path.stem),
            )

        monkeypatch.setattr(plugin.processor, "process_resume_file", fake_process)

        for platform, suffix in [("telegram", ".pdf"), ("weixin", ".docx"), ("weixin", ".doc")]:
            adapter = FakeAdapter()
            gateway = FakeGateway(adapter)
            input_file = tmp_path / f"{platform}-{suffix.strip('.')}{suffix}"
            input_file.write_bytes(b"fake resume")

            start_event = make_event("/resume start", platform=platform)
            ret = plugin.on_pre_gateway_dispatch(event=start_event, gateway=gateway)
            assert ret["action"] == "skip"
            await asyncio.sleep(0)
            assert any("任务创建成功" in msg[1] for msg in adapter.messages)

            doc_event = make_event("", platform=platform, media_urls=[str(input_file)], media_types=["application/msword"])
            ret = plugin.on_pre_gateway_dispatch(event=doc_event, gateway=gateway)
            assert ret["action"] == "skip"
            await asyncio.sleep(0.05)
            assert any("正在处理" in msg[1] for msg in adapter.messages)

            stop_event = make_event("/resume stop", platform=platform)
            ret = plugin.on_pre_gateway_dispatch(event=stop_event, gateway=gateway)
            assert ret["action"] == "skip"
            await asyncio.sleep(0.05)

            sent_names = [doc[1] for doc in adapter.documents]
            assert "resumes.json" not in sent_names
            assert "简历汇总.xlsx" in sent_names
            assert plugin.TASKS == {}

    asyncio.run(scenario())


class FailingDocumentAdapter(FakeAdapter):
    async def send_document(self, chat_id, file_path, caption=None, file_name=None, metadata=None, **kwargs):
        return SimpleNamespace(success=False, error="native send failed")


def test_plugin_send_document_falls_back_when_adapter_returns_failure(tmp_path: Path):
    async def scenario():
        plugin = load_module("resume_plugin_send_failure_test", PLUGIN_DIR / "__init__.py")
        adapter = FailingDocumentAdapter()
        gateway = FakeGateway(adapter)
        output = tmp_path / "resumes.json"
        output.write_text("[]", encoding="utf-8")
        event = make_event("/resume stop")
        await plugin._send_document(gateway, event, output, caption="resumes.json")
        assert adapter.documents == []
        assert any("平台发送失败" in msg[1] and str(output) in msg[1] for msg in adapter.messages)

    asyncio.run(scenario())


def test_plugin_settings_default_to_no_json(monkeypatch):
    plugin = load_module("resume_plugin_settings_test", PLUGIN_DIR / "__init__.py")
    import types
    fake_config = types.SimpleNamespace(load_config=lambda: {})
    monkeypatch.setitem(sys.modules, "hermes_cli.config", fake_config)
    settings = plugin._settings()
    assert settings.send_json is False
    assert settings.send_xlsx is True


def test_plugin_sends_json_only_when_started_with_debug(tmp_path: Path, monkeypatch):
    async def scenario(start_text: str) -> list[str]:
        plugin = load_module(f"resume_plugin_debug_{start_text.count('-')}_{len(start_text)}", PLUGIN_DIR / "__init__.py")
        processor = load_module(f"resume_processor_debug_{start_text.count('-')}_{len(start_text)}", PLUGIN_DIR / "processor.py")
        plugin.TASKS.clear()
        plugin.FINISHED_OUTPUTS.clear()
        monkeypatch.setattr(plugin, "get_hermes_home", lambda: str(tmp_path))
        monkeypatch.setattr(plugin, "_settings", lambda: plugin.ResumeCollectorSettings(timeout_seconds=60))

        async def fake_process(path: Path, llm=None):
            return processor.ResumeResult(
                file_name=path.name,
                file_type=path.suffix.lower(),
                entry=processor.ResumeEntry(subject="其他", name=path.stem),
            )

        monkeypatch.setattr(plugin.processor, "process_resume_file", fake_process)
        adapter = FakeAdapter()
        gateway = FakeGateway(adapter)
        input_file = tmp_path / f"debug-{len(start_text)}.pdf"
        input_file.write_bytes(b"fake resume")

        plugin.on_pre_gateway_dispatch(event=make_event(start_text), gateway=gateway)
        await asyncio.sleep(0)
        plugin.on_pre_gateway_dispatch(event=make_event("", media_urls=[str(input_file)], media_types=["application/pdf"]), gateway=gateway)
        await asyncio.sleep(0.05)
        plugin.on_pre_gateway_dispatch(event=make_event("/resume stop"), gateway=gateway)
        await asyncio.sleep(0.05)
        return [doc[1] for doc in adapter.documents]

    non_debug_names = asyncio.run(scenario("/resume start"))
    debug_names = asyncio.run(scenario("/resume start --debug"))
    assert "resumes.json" not in non_debug_names
    assert "简历汇总.xlsx" in non_debug_names
    assert "resumes.json" in debug_names
    assert "简历汇总.xlsx" in debug_names



def test_plugin_notifies_immediately_on_processing_error(tmp_path: Path, monkeypatch):
    async def scenario():
        plugin = load_module("resume_plugin_immediate_error_test", PLUGIN_DIR / "__init__.py")
        processor = load_module("resume_processor_immediate_error_test", PLUGIN_DIR / "processor.py")
        plugin.TASKS.clear()
        plugin.FINISHED_OUTPUTS.clear()
        monkeypatch.setattr(plugin, "get_hermes_home", lambda: str(tmp_path))
        monkeypatch.setattr(plugin, "_settings", lambda: plugin.ResumeCollectorSettings(timeout_seconds=60))

        async def fake_process(path: Path, llm=None):
            return processor.ResumeResult(
                file_name=path.name,
                file_type=path.suffix.lower(),
                error="markitdown failed: boom",
                entry=None,
            )

        monkeypatch.setattr(plugin.processor, "process_resume_file", fake_process)
        adapter = FakeAdapter()
        gateway = FakeGateway(adapter)
        input_file = tmp_path / "bad.pdf"
        input_file.write_bytes(b"fake resume")

        plugin.on_pre_gateway_dispatch(event=make_event("/resume start"), gateway=gateway)
        await asyncio.sleep(0)
        plugin.on_pre_gateway_dispatch(
            event=make_event("", media_urls=[str(input_file)], media_types=["application/pdf"]),
            gateway=gateway,
        )
        await asyncio.sleep(0.05)
        messages = [msg[1] for msg in adapter.messages]
        assert any("处理出错" in msg and "markitdown failed: boom" in msg for msg in messages)

    asyncio.run(scenario())


def test_plugin_timeout_auto_settles_like_stop_without_self_cancelling(tmp_path: Path, monkeypatch):
    async def scenario():
        plugin = load_module("resume_plugin_timeout_settlement_test", PLUGIN_DIR / "__init__.py")
        processor = load_module("resume_processor_timeout_settlement_test", PLUGIN_DIR / "processor.py")
        plugin.TASKS.clear()
        plugin.FINISHED_OUTPUTS.clear()
        monkeypatch.setattr(plugin, "get_hermes_home", lambda: str(tmp_path))
        monkeypatch.setattr(plugin, "_settings", lambda: plugin.ResumeCollectorSettings(timeout_seconds=60))

        async def fake_process(path: Path, llm=None):
            return processor.ResumeResult(
                file_name=path.name,
                file_type=path.suffix.lower(),
                entry=processor.ResumeEntry(subject="语文", name="TimeoutUser"),
            )

        monkeypatch.setattr(plugin.processor, "process_resume_file", fake_process)
        adapter = FakeAdapter()
        gateway = FakeGateway(adapter)
        input_file = tmp_path / "timeout.pdf"
        input_file.write_bytes(b"fake resume")

        start_event = make_event("/resume start --debug")
        await plugin.start_resume_task(start_event, gateway, debug=True)
        doc_event = make_event("", media_urls=[str(input_file)], media_types=["application/pdf"])
        await plugin.collect_resume_documents(doc_event, gateway)
        await asyncio.sleep(0.05)
        task = next(iter(plugin.TASKS.values()))
        task.timeout_task = asyncio.current_task()

        await plugin.finish_task(task, gateway, start_event, reason="timeout")

        messages = [msg[1] for msg in adapter.messages]
        sent_names = [doc[1] for doc in adapter.documents]
        assert any("共处理 1 份简历（超时自动结束）" in msg for msg in messages)
        assert "resumes.json" in sent_names
        assert "简历汇总.xlsx" in sent_names
        assert plugin.TASKS == {}
        assert plugin.FINISHED_OUTPUTS[task.key] == task.output_dir

    asyncio.run(scenario())


def test_plugin_stop_after_timeout_mentions_recent_output(tmp_path: Path, monkeypatch):
    async def scenario():
        plugin = load_module("resume_plugin_recent_output_test", PLUGIN_DIR / "__init__.py")
        plugin.TASKS.clear()
        plugin.FINISHED_OUTPUTS.clear()
        monkeypatch.setattr(plugin, "get_hermes_home", lambda: str(tmp_path))
        adapter = FakeAdapter()
        gateway = FakeGateway(adapter)
        event = make_event("/resume stop")
        key = plugin._task_key(gateway, event)
        output_dir = tmp_path / "resume-jobs" / "finished" / "outputs"
        output_dir.mkdir(parents=True)
        plugin.FINISHED_OUTPUTS[key] = output_dir

        await plugin.stop_resume_task(event, gateway)
        messages = [msg[1] for msg in adapter.messages]
        assert any("当前没有进行中的简历任务" in msg and str(output_dir) in msg for msg in messages)

    asyncio.run(scenario())

