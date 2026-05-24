from __future__ import annotations

import asyncio
import json
import logging
import os
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import zipfile
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, Iterable
from xml.sax.saxutils import escape

logger = logging.getLogger(__name__)

ENTRY_ALIASES = {
    "subject": "学科",
    "name": "姓名",
    "gender": "性别",
    "id_number": "身份证号",
    "age": "年龄",
    "ethnicity": "民族",
    "native_place": "籍贯",
    "political_status": "政治面貌",
    "highest_education": "最高学历",
    "phone_number": "手机号码",
    "professional_title": "职称",
    "work_start_date": "工作年月",
    "undergraduate_school": "毕业院校_本科",
    "undergraduate_major": "本科专业",
    "graduate_school": "毕业院校_硕士",
    "graduate_major": "硕士专业",
    "graduation_date": "毕业时间",
    "teaching_certificate": "教师资格证书类型",
    "current_employer": "现工作单位",
    "work_experience": "工作经验",
    "main_honors": "主要荣誉",
    "expected_monthly_salary": "预计税前月薪_万每月",
    "expected_annual_salary": "预计税前薪资_万每年",
    "remarks": "备注",
}
CHINESE_TO_ATTR = {v: k for k, v in ENTRY_ALIASES.items()}

HEADERS = [
    "序号", "联系结果", "学科", "姓名", "性别", "身份证号", "年龄", "民族", "籍贯", "政治面貌", "最高学历", "手机号码",
    "职称", "毕业院校（第一学历）", "专业", "毕业院校（最高学历）", "专业", "毕业时间", "教师资格证书类型", "工作\n年月",
    "现工作单位", "工作经验", "主要荣誉", "预计税前月薪\n（万/月）", "预计税前薪资\n（万/年）", "备注",
]

RESUME_PARSE_PROMPT = """你是一个简历解析助手。请从提供的简历文本中提取以下信息，并以JSON格式返回。

字段说明：
- "学科": 应聘学科，只能是 "语文"、"数学"、"英语"、"物理"、"化学"、"政治"、"生物"、"地理"、"体育"、"音乐"、"美术"、"宿管"、"其他" 之一
- "姓名": 姓名
- "性别": 只能是 "男" 或 "女"
- "身份证号": 身份证号码
- "年龄": 年龄（整数）
- "民族": 民族
- "籍贯": 籍贯
- "政治面貌": 只能是 "党员"、"预备党员"、"群众"、"团员" 之一
- "最高学历": 只能是 "本科"、"硕士"、"博士" 之一
- "手机号码": 手机号码
- "职称": 只能是 "无"、"二级教师"、"一级教师"、"高级"、"正高级" 之一
- "工作年月": 参加工作的年月，如果是应届毕业生则写"XX应届"（如"24应届"、"25应届"）
- "毕业院校_本科": 本科毕业院校
- "本科专业": 本科所学专业
- "毕业院校_硕士": 硕士毕业院校（如无则留空）
- "硕士专业": 硕士所学专业（如无则留空）
- "毕业时间": 毕业时间
- "教师资格证书类型": 只能是 "小学"、"初中"、"高中"、"中职" 之一
- "现工作单位": 当前工作单位
- "工作经验": 工作经历摘要
- "主要荣誉": 主要荣誉和奖项
- "预计税前月薪_万每月": 期望月薪（字符串）
- "预计税前薪资_万每年": 期望年薪（字符串）
- "备注": 其他备注信息

如果某个字段在简历中找不到，请将字符串字段设为空字符串""，整数字段设为0。所有字段的值类型必须严格匹配：年龄为整数，其余全部为字符串。只返回JSON，不要包含其他文字。"""

SUBJECTS = {"语文", "数学", "英语", "物理", "化学", "政治", "生物", "地理", "体育", "音乐", "美术", "宿管", "其他"}
GENDERS = {"男", "女", ""}
POLITICAL = {"党员", "预备党员", "群众", "团员", ""}
EDUCATION = {"本科", "硕士", "博士", ""}
TITLES = {"无", "二级教师", "一级教师", "高级", "正高级", ""}
CERTS = {"小学", "初中", "高中", "中职", ""}


@dataclass
class ResumeEntry:
    subject: str = "其他"
    name: str = ""
    gender: str = ""
    id_number: str = ""
    age: int = 0
    ethnicity: str = ""
    native_place: str = ""
    political_status: str = ""
    highest_education: str = ""
    phone_number: str = ""
    professional_title: str = ""
    work_start_date: str = ""
    undergraduate_school: str = ""
    undergraduate_major: str = ""
    graduate_school: str = ""
    graduate_major: str = ""
    graduation_date: str = ""
    teaching_certificate: str = ""
    current_employer: str = ""
    work_experience: str = ""
    main_honors: str = ""
    expected_monthly_salary: str = ""
    expected_annual_salary: str = ""
    remarks: str = ""

    def to_json_dict(self) -> dict[str, Any]:
        raw = asdict(self)
        return {ENTRY_ALIASES[k]: v for k, v in raw.items()}


@dataclass
class ResumeResult:
    file_name: str
    file_type: str
    content: str = ""
    error: str = ""
    entry: ResumeEntry | None = None

    def to_json_dict(self) -> dict[str, Any]:
        return {
            "file_name": self.file_name,
            "file_type": self.file_type,
            "content": self.content,
            "error": self.error,
            "entry": self.entry.to_json_dict() if self.entry else {},
        }


ALLOWED_EXTENSIONS = {".pdf", ".docx", ".doc"}
PLUGIN_DIR = Path(__file__).resolve().parent
PLUGIN_BIN_DIR = PLUGIN_DIR / "bin"
PLUGIN_VENDOR_BIN_DIR = PLUGIN_DIR / ".venv" / "bin"
PLUGIN_VENDOR_DIR = PLUGIN_DIR / "vendor"
PLUGIN_VENDOR_SCRIPT_DIR = PLUGIN_VENDOR_DIR / "bin"


def allowed_resume_ext(path: str | Path) -> bool:
    return Path(path).suffix.lower() in ALLOWED_EXTENSIONS


def _candidate_executables(names: Iterable[str]) -> list[str]:
    candidates: list[str] = []
    for name in names:
        for path in [PLUGIN_VENDOR_BIN_DIR / name, PLUGIN_VENDOR_SCRIPT_DIR / name, PLUGIN_BIN_DIR / name]:
            if path.exists():
                candidates.append(str(path))
        found = shutil.which(name)
        if found:
            candidates.append(found)
    return candidates


def find_markitdown_command() -> list[str] | None:
    """Return a plugin-local or system markitdown command.

    Prefer a CLI installed into the plugin venv, but fall back to
    `python -m markitdown` when the dependency is importable without a script.
    """
    for executable in _candidate_executables(["markitdown"]):
        return [executable]
    python_candidates = [
        PLUGIN_DIR / ".venv" / "bin" / "python",
        Path(sys.executable),
        Path("/usr/bin/python3"),
    ]
    for python in python_candidates:
        if not python.exists():
            continue
        try:
            check = subprocess.run(
                [str(python), "-c", "import importlib.util,sys; sys.exit(0 if importlib.util.find_spec('markitdown') else 1)"],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=10,
            )
        except Exception:
            continue
        if check.returncode == 0:
            return [str(python), "-m", "markitdown"]
    return None


def _clean_json_text(text: str) -> str:
    text = (text or "").strip()
    fence = re.search(r"```(?:json)?\s*(.*?)```", text, flags=re.S | re.I)
    if fence:
        text = fence.group(1).strip()
    start = text.find("{")
    end = text.rfind("}")
    if start != -1 and end != -1 and end >= start:
        text = text[start:end + 1]
    return text


def entry_from_mapping(data: dict[str, Any]) -> ResumeEntry:
    values: dict[str, Any] = {}
    for attr in ENTRY_ALIASES:
        raw_value = data.get(attr, data.get(ENTRY_ALIASES[attr], ""))
        values[attr] = raw_value
    try:
        values["age"] = int(values.get("age") or 0)
    except Exception:
        values["age"] = 0
    for key, allowed, default in [
        ("subject", SUBJECTS, "其他"),
        ("gender", GENDERS, ""),
        ("political_status", POLITICAL, ""),
        ("highest_education", EDUCATION, ""),
        ("professional_title", TITLES, ""),
        ("teaching_certificate", CERTS, ""),
    ]:
        value = str(values.get(key) or "").strip()
        values[key] = value if value in allowed else default
    for key in ENTRY_ALIASES:
        if key != "age":
            values[key] = str(values.get(key) or "")
    return ResumeEntry(**values)


def entry_from_json_text(text: str) -> ResumeEntry:
    return entry_from_mapping(json.loads(_clean_json_text(text)))


def normalize_extracted_text(text: str) -> str:
    text = (text or "").replace("\r\n", "\n").replace("\r", "\n")
    while "\n\n\n" in text:
        text = text.replace("\n\n\n", "\n\n")
    return text.strip()


def _plugin_subprocess_env() -> dict[str, str]:
    """Environment for parser sidecars installed with --target into vendor/.

    `uv pip install --target vendor` creates scripts in vendor/bin whose
    shebang points at Hermes' Python, but that Python does not automatically
    include vendor on sys.path.  Supplying PYTHONPATH makes those scripts able
    to import their colocated packages.
    """
    env = os.environ.copy()
    paths: list[str] = []
    if PLUGIN_VENDOR_DIR.exists():
        paths.append(str(PLUGIN_VENDOR_DIR))
    venv_lib = PLUGIN_DIR / ".venv" / "lib"
    if venv_lib.exists():
        paths.extend(str(p) for p in venv_lib.glob("python*/site-packages"))
    existing = env.get("PYTHONPATH")
    if existing:
        paths.append(existing)
    if paths:
        env["PYTHONPATH"] = os.pathsep.join(paths)
    return env


def _run_command(cmd: list[str], timeout: int = 120) -> str:
    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout, env=_plugin_subprocess_env())
    if proc.returncode != 0:
        raise RuntimeError(f"{cmd[0]} failed: {proc.stderr or proc.stdout}")
    return proc.stdout


async def _run_command_async(cmd: list[str], timeout: int = 120) -> str:
    """Run an external parser command without blocking the gateway event loop.

    The process is killed on timeout or task cancellation so `/resume stop`,
    gateway shutdown, or task replacement do not leave parser processes behind.
    """
    proc = await asyncio.create_subprocess_exec(
        *cmd,
        stdout=asyncio.subprocess.PIPE,
        stderr=asyncio.subprocess.PIPE,
        env=_plugin_subprocess_env(),
    )
    try:
        stdout, stderr = await asyncio.wait_for(proc.communicate(), timeout=timeout)
    except (asyncio.TimeoutError, asyncio.CancelledError):
        if proc.returncode is None:
            proc.kill()
            try:
                await proc.wait()
            except Exception:
                pass
        raise
    if proc.returncode != 0:
        output = (stderr or stdout or b"").decode(errors="replace")
        raise RuntimeError(f"{cmd[0]} failed: {output}")
    return (stdout or b"").decode(errors="replace")


def extract_docx_text(path: Path) -> str:
    parts: list[str] = []
    with zipfile.ZipFile(path) as zf:
        for name in ["word/document.xml"] + [n for n in zf.namelist() if n.startswith("word/header") or n.startswith("word/footer")]:
            if name not in zf.namelist():
                continue
            xml = zf.read(name).decode("utf-8", errors="ignore")
            xml = re.sub(r"</w:p>", "\n", xml)
            xml = re.sub(r"</w:tab>", "\t", xml)
            parts.extend(re.findall(r"<w:t[^>]*>(.*?)</w:t>", xml, flags=re.S))
    text = "".join(re.sub(r"<[^>]+>", "", p) for p in parts)
    return normalize_extracted_text(text)

def _add_plugin_venv_site_packages() -> None:
    for path in [PLUGIN_VENDOR_DIR]:
        if path.exists():
            site_path = str(path)
            if site_path not in sys.path:
                sys.path.insert(0, site_path)
    venv_lib = PLUGIN_DIR / ".venv" / "lib"
    if not venv_lib.exists():
        return
    for site_packages in venv_lib.glob("python*/site-packages"):
        site_path = str(site_packages)
        if site_path not in sys.path:
            sys.path.insert(0, site_path)


def _load_olefile_module():
    _add_plugin_venv_site_packages()
    try:
        import olefile  # type: ignore[import-not-found]
    except ImportError as exc:
        raise RuntimeError("DOC extraction requires olefile; run scripts/install-deps.sh in the resume plugin") from exc
    return olefile


def _read_ole_stream(ole: Any, name: str) -> bytes | None:
    candidates: list[Any] = [name, [name]]
    for candidate in candidates:
        try:
            if hasattr(ole, "exists") and not ole.exists(candidate):
                continue
            with ole.openstream(candidate) as stream:
                return stream.read()
        except Exception:
            continue
    return None


def _doc_control_chars_to_text(text: str) -> str:
    out: list[str] = []
    for ch in text:
        code = ord(ch)
        if code in {0x0D, 0x0B, 0x0C}:
            out.append("\n")
        elif code in {0x07, 0x09}:
            out.append("\t")
        elif code >= 0x20 or ch in {"\t", "\n"}:
            out.append(ch)
    return "".join(out)


def doc_read_piece_table(word_doc: bytes, plc_pcd: bytes) -> str:
    n = (len(plc_pcd) - 4) // 12
    if n < 1:
        raise RuntimeError("doc: empty piece table")

    parts: list[str] = []
    for i in range(n):
        cp_start = struct.unpack_from("<I", plc_pcd, i * 4)[0]
        cp_end = struct.unpack_from("<I", plc_pcd, i * 4 + 4)[0]
        count = cp_end - cp_start
        if count <= 0:
            continue

        pcd_off = (n + 1) * 4 + i * 8
        if pcd_off + 6 > len(plc_pcd):
            break
        fc_field = struct.unpack_from("<I", plc_pcd, pcd_off + 2)[0]
        compressed = bool(fc_field & (1 << 30))
        fc = fc_field & ~(1 << 30)

        if compressed:
            start = fc // 2
            if start + count > len(word_doc):
                continue
            parts.append(word_doc[start:start + count].decode("latin-1", errors="ignore"))
        else:
            byte_len = count * 2
            if fc + byte_len > len(word_doc):
                continue
            parts.append(word_doc[fc:fc + byte_len].decode("utf-16le", errors="ignore"))

    return _doc_control_chars_to_text("".join(parts))


def doc_parse_clx(word_doc: bytes, clx: bytes) -> str:
    i = 0
    while i < len(clx):
        entry_type = clx[i]
        if entry_type == 0x01:
            if i + 3 > len(clx):
                raise RuntimeError("doc: truncated Prc")
            i += 3 + struct.unpack_from("<H", clx, i + 1)[0]
        elif entry_type == 0x02:
            if i + 5 > len(clx):
                raise RuntimeError("doc: truncated Pcdt header")
            lcb = struct.unpack_from("<I", clx, i + 1)[0]
            plc_pcd = clx[i + 5:]
            if lcb > len(plc_pcd):
                raise RuntimeError("doc: PlcPcd extends beyond CLX")
            return doc_read_piece_table(word_doc, plc_pcd[:lcb])
        else:
            raise RuntimeError(f"doc: unexpected CLX entry type 0x{entry_type:02x}")
    raise RuntimeError("doc: piece table not found")


def extract_doc_text(path: Path) -> str:
    olefile = _load_olefile_module()
    ole = olefile.OleFileIO(str(path))
    try:
        streams = {
            "WordDocument": _read_ole_stream(ole, "WordDocument"),
            "0Table": _read_ole_stream(ole, "0Table"),
            "1Table": _read_ole_stream(ole, "1Table"),
        }
    finally:
        close = getattr(ole, "close", None)
        if callable(close):
            close()

    word_doc = streams.get("WordDocument")
    if not word_doc or len(word_doc) < 0x22:
        raise RuntimeError("doc: WordDocument stream missing or too short")
    if struct.unpack_from("<H", word_doc, 0)[0] != 0xA5EC:
        raise RuntimeError("doc: invalid magic number")

    table_name = "1Table" if struct.unpack_from("<H", word_doc, 0x0A)[0] & 0x0200 else "0Table"
    table_stream = streams.get(table_name)
    if table_stream is None:
        raise RuntimeError(f"doc: {table_name} stream not found")

    csw = struct.unpack_from("<H", word_doc, 0x20)[0]
    pos = 0x22 + csw * 2
    if pos + 2 > len(word_doc):
        raise RuntimeError("doc: FIB truncated")
    cslw = struct.unpack_from("<H", word_doc, pos)[0]
    pos += 2 + cslw * 4
    if pos + 2 > len(word_doc):
        raise RuntimeError("doc: FIB truncated")
    cb_rg_fc_lcb = struct.unpack_from("<H", word_doc, pos)[0]
    pos += 2

    clx_idx = 33
    if cb_rg_fc_lcb <= clx_idx:
        raise RuntimeError(f"doc: FIB too old ({cb_rg_fc_lcb} FC/LCB pairs)")
    off = pos + clx_idx * 8
    if off + 8 > len(word_doc):
        raise RuntimeError("doc: FIB truncated at CLX offset")
    fc_clx, lcb_clx = struct.unpack_from("<II", word_doc, off)
    if fc_clx + lcb_clx > len(table_stream):
        raise RuntimeError("doc: CLX extends beyond table stream")

    return normalize_extracted_text(doc_parse_clx(word_doc, table_stream[fc_clx:fc_clx + lcb_clx]))



def extract_text(path: Path) -> str:
    path = Path(path)
    ext = path.suffix.lower()
    markitdown = find_markitdown_command()
    if markitdown and ext in {".pdf", ".docx"}:
        text = normalize_extracted_text(_run_command([*markitdown, str(path)]))
        if text:
            return text
    if ext == ".docx":
        text = extract_docx_text(path)
        if text:
            return text
    if ext == ".doc":
        text = extract_doc_text(path)
        if text:
            return text
        raise RuntimeError("DOC extraction produced empty output")
    if ext == ".pdf":
        pdftotext = shutil.which("pdftotext")
        if pdftotext:
            with tempfile.NamedTemporaryFile(suffix=".txt") as out:
                _run_command([pdftotext, str(path), out.name])
                text = normalize_extracted_text(Path(out.name).read_text(errors="ignore"))
                if text:
                    return text
        raise RuntimeError("PDF extraction requires markitdown or pdftotext")
    raise RuntimeError(f"unsupported file type: {ext}")


async def extract_text_async(path: Path) -> str:
    """Async, cancellation-aware text extraction.

    Prefer plugin-local markitdown for PDF/DOCX and pure-Python olefile-based
    extraction for legacy Word Binary Format. External tools run as asyncio
    subprocesses and are killed on timeout/cancellation; pure-Python DOCX/DOC
    work is moved off the gateway event loop with asyncio.to_thread.
    """
    path = Path(path)
    ext = path.suffix.lower()
    markitdown = find_markitdown_command()
    if markitdown and ext in {".pdf", ".docx"}:
        text = normalize_extracted_text(await _run_command_async([*markitdown, str(path)]))
        if text:
            return text
    if ext == ".docx":
        text = await asyncio.to_thread(extract_docx_text, path)
        if text:
            return text
    if ext == ".doc":
        text = await asyncio.to_thread(extract_doc_text, path)
        if text:
            return text
        raise RuntimeError("DOC extraction produced empty output")
    if ext == ".pdf":
        pdftotext = shutil.which("pdftotext")
        if pdftotext:
            with tempfile.NamedTemporaryFile(suffix=".txt") as out:
                await _run_command_async([pdftotext, str(path), out.name])
                text = normalize_extracted_text(Path(out.name).read_text(errors="ignore"))
                if text:
                    return text
        raise RuntimeError("PDF extraction requires markitdown or pdftotext")
    raise RuntimeError(f"unsupported file type: {ext}")


async def parse_resume(content: str, llm: Any = None) -> ResumeEntry:
    if not content.strip():
        raise RuntimeError("empty extracted text")
    if llm is None:
        raise RuntimeError("resume LLM parser is unavailable")
    try:
        from agent.plugin_llm import PluginLlmTextInput
        result = await llm.acomplete_structured(
            instructions=RESUME_PARSE_PROMPT,
            input=[PluginLlmTextInput(text=content[:60000])],
            json_mode=True,
            schema_name="resume_entry",
            timeout=120,
            purpose="resume parsing",
        )
        if isinstance(result.parsed, dict):
            return entry_from_mapping(result.parsed)
        return entry_from_json_text(result.text)
    except Exception as exc:
        logger.warning("resume LLM parse failed: %s", exc, exc_info=True)
        raise RuntimeError(f"parse failed: {exc}") from exc


async def process_resume_file(path: Path, llm: Any = None) -> ResumeResult:
    path = Path(path)
    if not allowed_resume_ext(path):
        return ResumeResult(file_name=path.name, file_type=path.suffix.lower(), error="unsupported file type", entry=None)
    content = ""
    try:
        content = await extract_text_async(path)
        entry = await parse_resume(content, llm=llm)
        return ResumeResult(file_name=path.name, file_type=path.suffix.lower(), content=content, entry=entry)
    except Exception as exc:
        return ResumeResult(file_name=path.name, file_type=path.suffix.lower(), content=content, error=str(exc), entry=None)


def export_json(results: Iterable[ResumeResult], output_path: Path) -> Path:
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    data = [r.to_json_dict() for r in results]
    output_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return output_path


def _salary(value: str) -> float:
    try:
        return float(value) if value not in {"", None} else 0.0
    except Exception:
        return 0.0


def _row_values(index: int, result: ResumeResult) -> list[Any]:
    entry = result.entry or ResumeEntry(subject="其他", remarks=result.error)
    return [
        index, "", entry.subject, entry.name, entry.gender, entry.id_number, entry.age, entry.ethnicity, entry.native_place,
        entry.political_status, entry.highest_education, entry.phone_number, entry.professional_title, entry.undergraduate_school,
        entry.undergraduate_major, entry.graduate_school, entry.graduate_major, entry.graduation_date, entry.teaching_certificate,
        entry.work_start_date, entry.current_employer, entry.work_experience, entry.main_honors,
        _salary(entry.expected_monthly_salary), _salary(entry.expected_annual_salary), entry.remarks,
    ]


def _safe_sheet_name(name: str, used: set[str]) -> str:
    cleaned = "".join("_" if ch in r'[]:*?/\\' else ch for ch in (name or "其他")).strip() or "其他"
    cleaned = cleaned[:31]
    candidate = cleaned
    suffix = 1
    while candidate in used:
        tail = f"_{suffix}"
        candidate = f"{cleaned[:31-len(tail)]}{tail}"
        suffix += 1
    used.add(candidate)
    return candidate


def _col_name(n: int) -> str:
    out = ""
    while n:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


def _cell_xml(row: int, col: int, value: Any) -> str:
    ref = f"{_col_name(col)}{row}"
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}"><v>{value}</v></c>'
    text = escape(str(value).replace("\r\n", "\n").replace("\r", "\n"))
    return f'<c r="{ref}" t="inlineStr"><is><t>{text}</t></is></c>'


def _sheet_xml(rows: list[list[Any]]) -> str:
    row_xml = []
    for r_idx, row in enumerate(rows, start=1):
        cells = "".join(_cell_xml(r_idx, c_idx, value) for c_idx, value in enumerate(row, start=1))
        row_xml.append(f'<row r="{r_idx}">{cells}</row>')
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' + "".join(row_xml) + '</sheetData></worksheet>'


def export_xlsx(results: Iterable[ResumeResult], output_path: Path, fallback_sheet: str = "其他") -> Path:
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    grouped: dict[str, list[ResumeResult]] = {}
    for result in results:
        subject = fallback_sheet if result.error or not result.entry or not result.entry.subject else result.entry.subject
        grouped.setdefault(subject, []).append(result)
    if not grouped:
        grouped[fallback_sheet] = []

    used: set[str] = set()
    sheets: list[tuple[str, list[list[Any]]]] = []
    for subject, group in grouped.items():
        sheet_name = _safe_sheet_name(subject, used)
        rows = [HEADERS]
        for idx, result in enumerate(group, start=1):
            rows.append(_row_values(idx, result))
        sheets.append((sheet_name, rows))

    workbook_sheets = "".join(f'<sheet name="{escape(name)}" sheetId="{idx}" r:id="rId{idx}"/>' for idx, (name, _) in enumerate(sheets, start=1))
    workbook_xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' + workbook_sheets + '</sheets></workbook>'
    workbook_rels = "".join(f'<Relationship Id="rId{idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{idx}.xml"/>' for idx in range(1, len(sheets) + 1))
    workbook_rels_xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + workbook_rels + '</Relationships>'
    content_types = "".join(f'<Override PartName="/xl/worksheets/sheet{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for idx in range(1, len(sheets) + 1))
    content_types_xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' + content_types + '</Types>'
    root_rels_xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'

    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", root_rels_xml)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml)
        for idx, (_, rows) in enumerate(sheets, start=1):
            zf.writestr(f"xl/worksheets/sheet{idx}.xml", _sheet_xml(rows))
    return output_path
