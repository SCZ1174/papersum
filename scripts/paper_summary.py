#!/usr/bin/env python3
"""Utilities for the papersum skill.

The script intentionally uses only the Python standard library so the skill can
run in new project directories without installing document packages.
"""

from __future__ import annotations

import argparse
import datetime as _dt
import json
import os
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import uuid
import zipfile
import zlib
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
REL_DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
REL_CORE = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
REL_APP = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties"
NSMAP = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
}

GENERATED_MARKERS = [
    "_paper_summary.docx",
    "_paper_summary.pdf",
    "_summary.docx",
    "_summary.pdf",
    "_summary_report.docx",
    "_summary_report.pdf",
    "_论文总结.docx",
    "_论文总结.pdf",
    "paper_summary.docx",
    "paper_summary.pdf",
    "summary.docx",
    "summary.pdf",
    "summary_report.docx",
    "summary_report.pdf",
    "summarized.docx",
    "summarized.pdf",
    "论文总结.docx",
    "论文总结.pdf",
    "总结.docx",
    "总结.pdf",
    "总结报告.docx",
    "总结报告.pdf",
]
IGNORED_DIRS = {".git", ".hg", ".svn", "node_modules", "__pycache__"}
XML_INVALID_RE = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F]")

SECTION_ALIASES = {
    "highlights": ("highlights",),
    "abstract": ("abstract",),
    "introduction": ("introduction", "background"),
    "methods": ("materials and methods", "methods", "method"),
    "results": ("results",),
    "discussion": ("discussion",),
    "limitations": ("limitations", "limitation"),
    "conclusions": ("conclusions", "conclusion"),
    "figures": ("figures",),
    "graphical_abstract": ("graphical abstract",),
    "tables": ("extracted tables", "tables"),
}

STOP_SECTION_KEYS = {
    "highlights",
    "abstract",
    "introduction",
    "methods",
    "results",
    "discussion",
    "conclusions",
    "figures",
    "graphical_abstract",
    "tables",
}


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _clean_xml_text(text: str) -> str:
    return XML_INVALID_RE.sub("", text)


def _text_from_paragraph(p: ET.Element) -> str:
    parts: List[str] = []
    for node in p.iter():
        name = _local(node.tag)
        if name == "t" and node.text:
            parts.append(node.text)
        elif name == "tab":
            parts.append("\t")
        elif name in {"br", "cr"}:
            parts.append("\n")
    return re.sub(r"[ \t]+", " ", "".join(parts)).strip()


def _text_from_cell(cell: ET.Element) -> str:
    values = [_text_from_paragraph(p) for p in cell.iter(f"{W}p")]
    return " ".join(v for v in values if v).strip()


def _extract_docx(path: Path) -> Tuple[List[str], List[List[List[str]]]]:
    paragraphs: List[str] = []
    tables: List[List[List[str]]] = []
    with zipfile.ZipFile(path) as zf:
        try:
            raw = zf.read("word/document.xml")
        except KeyError as exc:
            raise ValueError(f"{path} is missing word/document.xml") from exc
    root = ET.fromstring(raw)
    body = root.find(f"{W}body")
    if body is None:
        return paragraphs, tables
    for child in body:
        tag = _local(child.tag)
        if tag == "p":
            text = _text_from_paragraph(child)
            if text:
                paragraphs.append(text)
        elif tag == "tbl":
            rows: List[List[str]] = []
            for tr in child.iter(f"{W}tr"):
                row = [_text_from_cell(tc) for tc in tr.findall(f"{W}tc")]
                if any(row):
                    rows.append(row)
            if rows:
                tables.append(rows)
    return paragraphs, tables


def _paragraphs_from_text(text: str) -> List[str]:
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+\n", "\n", text)
    chunks = re.split(r"\n\s*\n+", text)
    paragraphs: List[str] = []
    for chunk in chunks:
        cleaned = re.sub(r"[ \t]+", " ", chunk).strip()
        if cleaned:
            paragraphs.append(cleaned)
    if paragraphs:
        return paragraphs
    cleaned = re.sub(r"[ \t]+", " ", text).strip()
    return [cleaned] if cleaned else []


def _extract_pdf_with_python(path: Path) -> Tuple[List[str], int, str]:
    reader_cls = None
    backend = ""
    try:
        from pypdf import PdfReader  # type: ignore

        reader_cls = PdfReader
        backend = "pypdf"
    except Exception:
        try:
            from PyPDF2 import PdfReader  # type: ignore

            reader_cls = PdfReader
            backend = "PyPDF2"
        except Exception as exc:
            raise RuntimeError("pypdf/PyPDF2 not available") from exc

    reader = reader_cls(str(path))
    page_texts: List[str] = []
    for page in reader.pages:
        page_texts.append(page.extract_text() or "")
    return _paragraphs_from_text("\n\n".join(page_texts)), len(reader.pages), backend


def _extract_pdf_with_pdftotext(path: Path) -> Tuple[List[str], int, str]:
    executable = shutil.which("pdftotext")
    if not executable:
        raise RuntimeError("pdftotext not available")
    result = subprocess.run(
        [executable, "-layout", str(path), "-"],
        check=False,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    if result.returncode != 0:
        message = (result.stderr or result.stdout or "").strip()
        raise RuntimeError(message or f"pdftotext exited with {result.returncode}")
    return _paragraphs_from_text(result.stdout), 0, "pdftotext"


def _pdf_unescape_literal(raw: bytes) -> str:
    out = bytearray()
    i = 0
    while i < len(raw):
        ch = raw[i]
        if ch != 0x5C:
            out.append(ch)
            i += 1
            continue
        i += 1
        if i >= len(raw):
            break
        esc = raw[i]
        i += 1
        if esc in b"nrtbf":
            out.extend({ord("n"): b"\n", ord("r"): b"\r", ord("t"): b"\t", ord("b"): b"\b", ord("f"): b"\f"}[esc])
        elif esc in b"()\\":
            out.append(esc)
        elif 48 <= esc <= 55:
            digits = bytes([esc])
            for _ in range(2):
                if i < len(raw) and 48 <= raw[i] <= 55:
                    digits += bytes([raw[i]])
                    i += 1
                else:
                    break
            out.append(int(digits, 8) & 0xFF)
        elif esc in b"\r\n":
            while i < len(raw) and raw[i] in b"\r\n":
                i += 1
        else:
            out.append(esc)
    for encoding in ("utf-16-be", "utf-8", "latin-1"):
        try:
            text = bytes(out).decode(encoding)
            return text.replace("\x00", "")
        except UnicodeDecodeError:
            continue
    return bytes(out).decode("latin-1", errors="replace").replace("\x00", "")


def _pdf_literal_strings(content: bytes) -> List[str]:
    values: List[str] = []
    i = 0
    while i < len(content):
        if content[i] != 0x28:
            i += 1
            continue
        i += 1
        depth = 1
        buf = bytearray()
        while i < len(content) and depth:
            ch = content[i]
            if ch == 0x5C:
                if i + 1 < len(content):
                    buf.extend(content[i : i + 2])
                    i += 2
                else:
                    i += 1
            elif ch == 0x28:
                depth += 1
                buf.append(ch)
                i += 1
            elif ch == 0x29:
                depth -= 1
                if depth:
                    buf.append(ch)
                i += 1
            else:
                buf.append(ch)
                i += 1
        text = _pdf_unescape_literal(bytes(buf)).strip()
        if text:
            values.append(text)
    return values


def _extract_pdf_basic(path: Path) -> Tuple[List[str], int, str]:
    data = path.read_bytes()
    text_chunks: List[str] = []
    stream_pattern = re.compile(rb"<<(.*?)>>\s*stream\r?\n(.*?)\r?\nendstream", re.S)
    for match in stream_pattern.finditer(data):
        dictionary, stream = match.group(1), match.group(2)
        compact_dict = re.sub(rb"\s+", b"", dictionary)
        if (
            b"/Subtype/Image" in compact_dict
            or b"/Subtype/Type1C" in compact_dict
            or b"/FontFile" in compact_dict
            or b"/ObjStm" in compact_dict
            or b"/Metadata" in compact_dict
        ):
            continue
        if b"FlateDecode" in dictionary:
            try:
                stream = zlib.decompress(stream)
            except Exception:
                continue
        elif b"ASCII85Decode" in dictionary or b"DCTDecode" in dictionary or b"JPXDecode" in dictionary:
            continue
        if len(stream) > 1_000_000:
            continue
        if b"Tj" not in stream and b"TJ" not in stream:
            continue
        strings = _pdf_literal_strings(stream)
        if strings:
            text_chunks.append(" ".join(strings))
    if not text_chunks:
        raise RuntimeError("basic PDF stream extractor found no text")
    pages = len(re.findall(rb"/Type\s*/Page\b", data))
    return _paragraphs_from_text("\n\n".join(text_chunks)), pages, "basic_pdf"


def _extract_pdf(path: Path) -> Tuple[List[str], int, str]:
    errors: List[str] = []
    for extractor in (_extract_pdf_with_python, _extract_pdf_with_pdftotext, _extract_pdf_basic):
        try:
            paragraphs, pages, backend = extractor(path)
            if paragraphs:
                return paragraphs, pages, backend
            errors.append(f"{backend}: no text extracted")
        except Exception as exc:
            errors.append(str(exc))
    raise ValueError(
        "Could not extract text from PDF. Install pypdf/PyPDF2 or pdftotext, "
        "or provide a DOCX source. Details: " + " | ".join(errors)
    )


def _is_generated_output(path: Path) -> bool:
    name = path.name.lower()
    return any(name.endswith(marker) or name == marker for marker in GENERATED_MARKERS)


def _is_candidate_docx(path: Path) -> bool:
    name = path.name.lower()
    if not name.endswith(".docx"):
        return False
    if name.startswith("~$"):
        return False
    return not _is_generated_output(path)


def _is_candidate_pdf(path: Path) -> bool:
    name = path.name.lower()
    if not name.endswith(".pdf"):
        return False
    return not _is_generated_output(path)


def _find_docx(input_dir: Path, recursive: bool) -> List[Path]:
    files: List[Path] = []
    for path in _iter_source_files(input_dir, recursive):
        if _is_candidate_docx(path):
            files.append(path)
    return sorted(files, key=lambda p: str(p).lower())


def _find_pdf(input_dir: Path, recursive: bool) -> List[Path]:
    files: List[Path] = []
    for path in _iter_source_files(input_dir, recursive):
        if _is_candidate_pdf(path):
            files.append(path)
    return sorted(files, key=lambda p: str(p).lower())


def _iter_source_files(input_dir: Path, recursive: bool) -> Iterable[Path]:
    iterator = input_dir.rglob("*") if recursive else input_dir.iterdir()
    for path in iterator:
        if not path.is_file():
            continue
        parts = {p.lower() for p in path.parts}
        if parts & IGNORED_DIRS:
            continue
        yield path


def _make_work_dir(input_dir: Path) -> Path:
    try:
        return Path(tempfile.mkdtemp(prefix="papersum-")).resolve()
    except Exception:
        fallback = input_dir / f".papersum-tmp-{uuid.uuid4().hex}"
        fallback.mkdir(parents=True, exist_ok=False)
        return fallback.resolve()


def _resolve_work_dir(raw_work_dir: Optional[str], input_dir: Path) -> Path:
    if raw_work_dir and raw_work_dir.lower() != "auto":
        work_dir = Path(raw_work_dir).resolve()
        work_dir.mkdir(parents=True, exist_ok=True)
        return work_dir
    return _make_work_dir(input_dir)


def _resolve_input_files(input_dir: Path, raw_files: Optional[Sequence[str]], include_pdf: bool) -> List[Path]:
    if not raw_files:
        return []
    files: List[Path] = []
    for raw in raw_files:
        path = Path(raw)
        if not path.is_absolute():
            path = input_dir / path
        path = path.resolve()
        if not path.exists() or not path.is_file():
            raise SystemExit(f"Input file does not exist: {path}")
        suffix = path.suffix.lower()
        if suffix == ".docx":
            if not _is_candidate_docx(path):
                raise SystemExit(f"Input file is not a valid paper DOCX: {path}")
        elif suffix == ".pdf":
            if not include_pdf:
                raise SystemExit(f"PDF input was provided but --no-pdf is set: {path}")
            if not _is_candidate_pdf(path):
                raise SystemExit(f"Input file is not a valid paper PDF: {path}")
        else:
            raise SystemExit(f"Unsupported input file type: {path}. Use .docx or .pdf.")
        files.append(path)
    return files


def _suggest_output_stem(input_dir: Path, files: Sequence[Path]) -> str:
    if len(files) == 1:
        return f"{files[0].stem}_paper_summary"
    return f"{input_dir.name}_paper_summary"


def cmd_extract(args: argparse.Namespace) -> int:
    input_dir = Path(args.input_dir).resolve()
    if not input_dir.exists() or not input_dir.is_dir():
        raise SystemExit(f"Input directory does not exist: {input_dir}")
    work_dir = _resolve_work_dir(args.work_dir, input_dir)

    explicit_files = _resolve_input_files(input_dir, args.input_file, args.include_pdf)
    if explicit_files:
        files = explicit_files
        source_selection = "explicit_input"
        skipped_pdf_files = []
    else:
        docx_files = _find_docx(input_dir, args.recursive)
        pdf_files = _find_pdf(input_dir, args.recursive) if args.include_pdf else []
        if docx_files:
            files = docx_files
            source_selection = "docx_preferred"
            skipped_pdf_files = pdf_files
        else:
            files = pdf_files
            source_selection = "pdf_fallback"
            skipped_pdf_files = []
    if not files:
        metadata = {
            "input_dir": str(input_dir),
            "work_dir": str(work_dir),
            "recursive": bool(args.recursive),
            "include_pdf": bool(args.include_pdf),
            "source_selection": "none",
            "files": [],
            "skipped_pdf_files": [],
            "total_chars": 0,
        }
        (work_dir / "source_metadata.json").write_text(
            json.dumps(metadata, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        print(json.dumps(metadata, ensure_ascii=False))
        return 2

    md: List[str] = ["# Extracted Paper Text", "", f"Input directory: `{input_dir}`", ""]
    metadata_files = []
    total_chars = 0
    for idx, path in enumerate(files, 1):
        suffix = path.suffix.lower()
        tables: List[List[List[str]]] = []
        pages = 0
        extractor = "docx"
        if suffix == ".docx":
            paragraphs, tables = _extract_docx(path)
        elif suffix == ".pdf":
            paragraphs, pages, extractor = _extract_pdf(path)
        else:
            continue
        text = "\n\n".join(paragraphs)
        if args.max_chars_per_file and len(text) > args.max_chars_per_file:
            text = text[: args.max_chars_per_file] + "\n\n[TRUNCATED BY max_chars_per_file]"
        total_chars += len(text)
        rel = os.path.relpath(path, input_dir)
        file_meta = {
            "index": idx,
            "path": str(path),
            "relative_path": rel,
            "format": suffix.lstrip("."),
            "extractor": extractor,
            "paragraphs": len(paragraphs),
            "tables": len(tables),
            "chars": len(text),
        }
        if pages:
            file_meta["pages"] = pages
        metadata_files.append(file_meta)
        md.extend([f"## Paper {idx}: {rel}", "", text or "[No paragraph text extracted]", ""])
        if tables:
            md.append("### Extracted Tables")
            md.append("")
            for table_idx, rows in enumerate(tables, 1):
                md.append(f"Table {table_idx}:")
                for row in rows:
                    md.append("| " + " | ".join(cell.replace("|", "/") for cell in row) + " |")
                md.append("")

    extracted = work_dir / "extracted_papers.md"
    metadata = {
        "input_dir": str(input_dir),
        "work_dir": str(work_dir),
        "recursive": bool(args.recursive),
        "include_pdf": bool(args.include_pdf),
        "source_selection": source_selection,
        "explicit_input_files": [str(path) for path in explicit_files],
        "skipped_pdf_files": [str(path) for path in skipped_pdf_files],
        "files": metadata_files,
        "total_chars": total_chars,
        "extracted_markdown": str(extracted),
        "suggested_output_stem": _suggest_output_stem(input_dir, files),
    }
    extracted.write_text("\n".join(md).strip() + "\n", encoding="utf-8")
    (work_dir / "source_metadata.json").write_text(
        json.dumps(metadata, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(json.dumps(metadata, ensure_ascii=False))
    return 0


def _clip_text(text: str, max_chars: int = 1200) -> str:
    text = re.sub(r"\s+", " ", text).strip()
    if len(text) <= max_chars:
        return text
    clipped = text[:max_chars].rstrip()
    sentence_end = max(clipped.rfind("."), clipped.rfind("。"), clipped.rfind(";"), clipped.rfind("；"))
    if sentence_end > max_chars * 0.55:
        clipped = clipped[: sentence_end + 1]
    return clipped.rstrip() + "..."


def _not_reported(language: str) -> str:
    return "未报告" if language.lower().startswith("zh") else "not reported"


def _section_key(line: str) -> str:
    clean = line.strip().strip("#").strip()
    if not clean or len(clean) > 90:
        return ""
    clean = re.sub(r"^\d+(?:\.\d+)*[.)]?\s*", "", clean)
    clean = clean.strip(" :：").lower()
    for key, aliases in SECTION_ALIASES.items():
        if clean in aliases:
            return key
    return ""


def _extract_sections(text: str) -> Dict[str, str]:
    lines = text.splitlines()
    starts: List[Tuple[int, str]] = []
    for idx, line in enumerate(lines):
        key = _section_key(line)
        if key in STOP_SECTION_KEYS:
            starts.append((idx, key))
    sections: Dict[str, str] = {}
    for pos, (start, key) in enumerate(starts):
        end = starts[pos + 1][0] if pos + 1 < len(starts) else len(lines)
        content = "\n".join(lines[start + 1 : end]).strip()
        if content and key not in sections:
            sections[key] = content
    return sections


def _first_match(text: str, patterns: Sequence[str], flags: int = re.I | re.M) -> str:
    for pattern in patterns:
        match = re.search(pattern, text, flags)
        if match:
            return re.sub(r"\s+", " ", match.group(1)).strip()
    return ""


def _metadata_year(text: str) -> str:
    top = text[:2500]
    years = re.findall(r"\b(19\d{2}|20\d{2})\b", top)
    return years[0] if years else ""


def _metadata_title(text: str) -> str:
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    skip_prefixes = (
        "journal pre-proof",
        "pii:",
        "doi:",
        "reference:",
        "to appear in:",
        "received date:",
        "accepted date:",
        "please cite",
        "©",
        "highlights",
    )
    for line in lines[:40]:
        low = line.lower()
        if any(low.startswith(prefix) for prefix in skip_prefixes):
            continue
        if _section_key(line):
            continue
        if 20 <= len(line) <= 240 and len(line.split()) >= 4:
            return line
    return ""


def _metadata_authors(text: str, title: str) -> str:
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    if title in lines:
        start = lines.index(title) + 1
    else:
        start = 0
    for line in lines[start : start + 12]:
        low = line.lower()
        if any(low.startswith(prefix) for prefix in ("pii:", "doi:", "reference:", "to appear in:", "received date:", "accepted date:")):
            continue
        if "," in line and len(line) < 360 and not _section_key(line):
            return line
    cite = _first_match(text, [r"Please cite this article as:\s*(.+?)(?:,\s*" + re.escape(title) + r"|\n\n)"], flags=re.I | re.S) if title else ""
    return cite


def _sentences(text: str) -> List[str]:
    compact = re.sub(r"\s+", " ", text).strip()
    if not compact:
        return []
    parts = re.split(r"(?<=[.!?。！？；;])\s+", compact)
    return [part.strip() for part in parts if len(part.strip()) >= 25]


def _select_evidence(text: str, limit: int = 14) -> List[str]:
    terms = (
        "objective",
        "aim",
        "method",
        "model",
        "validated",
        "dataset",
        "patient",
        "population",
        "result",
        "significant",
        "dose",
        "regimen",
        "target",
        "auc",
        "mic",
        "pta",
        "limitation",
        "conclusion",
        "目的",
        "方法",
        "模型",
        "患者",
        "结果",
        "剂量",
        "局限",
        "结论",
    )
    scored: List[Tuple[int, int, str]] = []
    for idx, sentence in enumerate(_sentences(text)):
        low = sentence.lower()
        score = sum(1 for term in terms if term in low)
        score += min(4, len(re.findall(r"\b\d+(?:\.\d+)?%?|\d+\s*(?:mg|kg|h|mL|L)\b", sentence, re.I)))
        if score:
            scored.append((score, -idx, sentence))
    scored.sort(reverse=True)
    selected = sorted(scored[:limit], key=lambda item: -item[1])
    return [_clip_text(sentence, 360) for _, _, sentence in selected]


def _key_numbers(text: str, limit: int = 18) -> List[str]:
    values: List[str] = []
    value_re = re.compile(r"\b\d+(?:\.\d+)?\s*(?:%|mg/kg/day|mg/kg|mg/h/L|mg/L|h|mL|L|datasets?|studies|protocols?)\b", re.I)
    for sentence in _sentences(text):
        if not value_re.search(sentence):
            continue
        snippet = _clip_text(sentence, 320)
        if snippet not in values:
            values.append(snippet)
        if len(values) >= limit:
            break
    return values


def _clean_highlights(text: str) -> str:
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    highlights: List[str] = []
    for line in lines:
        low = line.lower()
        if len(line) > 170:
            break
        if any(token in low for token in ("department", "author", "corresponding", "orcid", "doi:", "pii:")):
            break
        highlights.append(line)
        if len(highlights) >= 6:
            break
    return "\n".join(highlights) if highlights else _clip_text(text, 600)


def _limitation_sentences(text: str) -> str:
    terms = ("limitation", "uncertainty", "not yet", "scarcity", "future research", "need to be answered")
    selected = [sentence for sentence in _sentences(text) if any(term in sentence.lower() for term in terms)]
    return " ".join(selected[:5])


def _paper_chunks(markdown: str) -> List[Dict[str, str]]:
    matches = list(re.finditer(r"^## Paper\s+(\d+):\s+(.+?)\s*$", markdown, re.M))
    if not matches:
        return [{"index": "1", "relative_path": "", "text": markdown}]
    chunks: List[Dict[str, str]] = []
    for pos, match in enumerate(matches):
        start = match.end()
        end = matches[pos + 1].start() if pos + 1 < len(matches) else len(markdown)
        chunks.append(
            {
                "index": match.group(1),
                "relative_path": match.group(2).strip(),
                "text": markdown[start:end].strip(),
            }
        )
    return chunks


def _digest_paper(chunk: Dict[str, str], max_section_chars: int) -> Dict[str, Any]:
    text = chunk["text"]
    title = _metadata_title(text)
    sections = _extract_sections(text)
    doi = _first_match(text, [r"\bDOI:\s*(\S+)", r"\bdoi:\s*(10\.\d{4,9}/\S+)"])
    journal = _first_match(text, [r"To appear in:\s*(.+)", r"Journal:\s*(.+)"])
    keywords = _first_match(text, [r"Keywords?:\s*(.+)"])
    authors = _metadata_authors(text, title)
    if "limitations" not in sections and "discussion" in sections:
        limitation_text = _limitation_sentences(sections["discussion"])
        if limitation_text:
            sections["limitations"] = limitation_text
    compact_sections = {}
    for key, value in sections.items():
        if key == "highlights":
            value = _clean_highlights(value)
        compact_sections[key] = _clip_text(value, max_section_chars)
    evidence_source = "\n\n".join(
        sections.get(key, "") for key in ("abstract", "methods", "results", "discussion", "conclusions")
    ) or text
    return {
        "index": int(chunk.get("index", "1")),
        "relative_path": chunk.get("relative_path", ""),
        "title": title,
        "authors": authors,
        "journal": journal,
        "year": _metadata_year(text),
        "doi": doi,
        "keywords": keywords,
        "chars": len(text),
        "sections": compact_sections,
        "evidence_sentences": _select_evidence(evidence_source),
        "key_numbers": _key_numbers(text),
    }


def _digest_markdown(digest: Dict[str, Any], language: str) -> str:
    zh = language.lower().startswith("zh")
    lines = ["# 论文事实包" if zh else "# Paper Digest", ""]
    for paper in digest["papers"]:
        lines.extend([f"## Paper {paper['index']}: {paper.get('relative_path') or paper.get('title')}", ""])
        field_names = [
            ("title", "题名" if zh else "Title"),
            ("authors", "作者" if zh else "Authors"),
            ("journal", "期刊" if zh else "Journal"),
            ("year", "年份" if zh else "Year"),
            ("doi", "DOI"),
            ("keywords", "关键词" if zh else "Keywords"),
        ]
        lines.extend(["| 字段 | 内容 |" if zh else "| Field | Value |", "|---|---|"])
        for key, label in field_names:
            lines.append(f"| {label} | {paper.get(key) or _not_reported(language)} |")
        lines.append("")
        lines.append("### 核心证据句" if zh else "### Evidence Sentences")
        for sentence in paper.get("evidence_sentences", []):
            lines.append(f"- {sentence}")
        lines.append("")
        if paper.get("key_numbers"):
            lines.append("### 关键数字" if zh else "### Key Numbers")
            for value in paper["key_numbers"]:
                lines.append(f"- {value}")
            lines.append("")
        for key in ("abstract", "methods", "results", "discussion", "conclusions", "limitations"):
            value = paper.get("sections", {}).get(key)
            if value:
                label = {
                    "abstract": "摘要",
                    "methods": "方法",
                    "results": "结果",
                    "discussion": "讨论",
                    "conclusions": "结论",
                    "limitations": "局限性",
                }.get(key, key)
                lines.extend([f"### {label}", value, ""])
    return "\n".join(lines).strip() + "\n"


def _image_prompt_facts(digest: Dict[str, Any], language: str) -> str:
    zh = language.lower().startswith("zh")
    lines = [
        "# 总结图事实提示" if zh else "# Summary Image Fact Brief",
        "",
        "Use these verified facts only; keep in-image text short." if not zh else "仅使用这些已核对事实；图片内文字保持短标签。",
        "",
    ]
    for paper in digest["papers"]:
        lines.append(f"## {paper.get('title') or paper.get('relative_path')}")
        for key, label in (("doi", "DOI"), ("journal", "Journal" if not zh else "期刊"), ("keywords", "Keywords" if not zh else "关键词")):
            if paper.get(key):
                lines.append(f"- {label}: {paper[key]}")
        for sentence in paper.get("evidence_sentences", [])[:7]:
            lines.append(f"- {sentence}")
        lines.append("")
    if zh:
        lines.extend(
            [
                "建议版式：4-6 个面板，覆盖背景/问题、研究设计或数据、关键方法、主要结果、机制解释、结论意义。",
                "只有空白、严重跑题、关键数字错误或整体不可读时才重生图片；轻微文字瑕疵放到 Word 正文中修正。",
            ]
        )
    else:
        lines.extend(
            [
                "Suggested layout: 4-6 panels for background/question, design/data, methods, key results, mechanism, and implications.",
                "Regenerate only for blank output, severe topic drift, wrong key numbers, or unreadable overall layout.",
            ]
        )
    return "\n".join(lines).strip() + "\n"


def _draft_summary(digest: Dict[str, Any], language: str) -> str:
    zh = language.lower().startswith("zh")
    if not digest["papers"]:
        return ""
    paper = digest["papers"][0]
    nr = _not_reported(language)
    lines: List[str] = []
    if zh:
        lines.extend(
            [
                "## 1. 题名与来源文件",
                "",
                "| 字段 | 内容 |",
                "|---|---|",
                f"| 来源文件 | {paper.get('relative_path') or nr} |",
                f"| 论文题名 | {paper.get('title') or nr} |",
                f"| 作者 | {paper.get('authors') or nr} |",
                f"| 期刊 | {paper.get('journal') or nr} |",
                f"| 年份 | {paper.get('year') or nr} |",
                f"| DOI | {paper.get('doi') or nr} |",
                f"| 关键词 | {paper.get('keywords') or nr} |",
                "",
                "## 2. 研究背景与问题",
                "",
                _clip_text(paper.get("sections", {}).get("introduction") or paper.get("sections", {}).get("abstract") or nr, 900),
                "",
                "## 3. 研究目的或假设",
                "",
                _clip_text(paper.get("sections", {}).get("abstract") or nr, 900),
                "",
                "## 4. 研究设计、数据、模型或实验路线",
                "",
                _clip_text(paper.get("sections", {}).get("methods") or nr, 1100),
                "",
                "## 5. 关键方法与技术路线",
                "",
            ]
        )
        for sentence in paper.get("evidence_sentences", [])[:6]:
            lines.append(f"- {sentence}")
        lines.extend(
            [
                "",
                "## 6. 主要结果",
                "",
                _clip_text(paper.get("sections", {}).get("results") or nr, 1200),
                "",
                "## 7. 机制、解释或概念模型",
                "",
                _clip_text(paper.get("sections", {}).get("discussion") or nr, 1000),
                "",
                "## 8. 创新点与贡献",
                "",
                _clip_text((paper.get("sections", {}).get("highlights") or "") + "\n\n" + (paper.get("sections", {}).get("discussion") or ""), 900) or nr,
                "",
                "## 9. 局限性与偏倚风险",
                "",
                _clip_text(paper.get("sections", {}).get("limitations") or paper.get("sections", {}).get("discussion") or nr, 900),
                "",
                "## 10. 实践、临床或科学意义",
                "",
                _clip_text(paper.get("sections", {}).get("conclusions") or paper.get("sections", {}).get("discussion") or nr, 900),
                "",
                "## 11. 综合结论",
                "",
                _clip_text(paper.get("sections", {}).get("conclusions") or nr, 900),
            ]
        )
    else:
        lines.extend(
            [
                "## 1. Title And Source Files",
                "",
                "| Field | Value |",
                "|---|---|",
                f"| Source file | {paper.get('relative_path') or nr} |",
                f"| Title | {paper.get('title') or nr} |",
                f"| Authors | {paper.get('authors') or nr} |",
                f"| Journal | {paper.get('journal') or nr} |",
                f"| Year | {paper.get('year') or nr} |",
                f"| DOI | {paper.get('doi') or nr} |",
                f"| Keywords | {paper.get('keywords') or nr} |",
                "",
                "## 2. Research Background And Problem",
                "",
                _clip_text(paper.get("sections", {}).get("introduction") or paper.get("sections", {}).get("abstract") or nr, 900),
                "",
                "## 3. Research Objective Or Hypothesis",
                "",
                _clip_text(paper.get("sections", {}).get("abstract") or nr, 900),
                "",
                "## 4. Study Design, Data, Model, Or Experimental Route",
                "",
                _clip_text(paper.get("sections", {}).get("methods") or nr, 1100),
                "",
                "## 5. Key Methods And Technical Route",
                "",
            ]
        )
        for sentence in paper.get("evidence_sentences", [])[:6]:
            lines.append(f"- {sentence}")
        lines.extend(
            [
                "",
                "## 6. Main Results",
                "",
                _clip_text(paper.get("sections", {}).get("results") or nr, 1200),
                "",
                "## 7. Mechanism, Interpretation, Or Conceptual Model",
                "",
                _clip_text(paper.get("sections", {}).get("discussion") or nr, 1000),
                "",
                "## 8. Innovation And Contribution",
                "",
                _clip_text((paper.get("sections", {}).get("highlights") or "") + "\n\n" + (paper.get("sections", {}).get("discussion") or ""), 900) or nr,
                "",
                "## 9. Limitations And Risk Of Bias",
                "",
                _clip_text(paper.get("sections", {}).get("limitations") or paper.get("sections", {}).get("discussion") or nr, 900),
                "",
                "## 10. Practical, Clinical, Or Scientific Implications",
                "",
                _clip_text(paper.get("sections", {}).get("conclusions") or paper.get("sections", {}).get("discussion") or nr, 900),
                "",
                "## 11. Integrated Conclusion",
                "",
                _clip_text(paper.get("sections", {}).get("conclusions") or nr, 900),
            ]
        )
    if len(digest["papers"]) > 1:
        heading = "## 12. 跨论文综合提示" if zh else "## 12. Cross-Paper Synthesis Notes"
        lines.extend(["", heading, ""])
        for other in digest["papers"][1:]:
            lines.append(f"- {other.get('relative_path')}: {other.get('title') or nr}")
    return "\n".join(lines).strip() + "\n"


def cmd_digest(args: argparse.Namespace) -> int:
    work_dir = Path(args.work_dir).resolve()
    extracted = Path(args.extracted).resolve() if args.extracted else work_dir / "extracted_papers.md"
    metadata_path = Path(args.metadata).resolve() if args.metadata else work_dir / "source_metadata.json"
    if not extracted.exists():
        raise SystemExit(f"Extracted Markdown does not exist: {extracted}")
    metadata: Dict[str, Any] = {}
    if metadata_path.exists():
        metadata = json.loads(metadata_path.read_text(encoding="utf-8"))
    markdown = extracted.read_text(encoding="utf-8")
    digest = {
        "source_metadata": metadata,
        "papers": [_digest_paper(chunk, args.max_section_chars) for chunk in _paper_chunks(markdown)],
    }
    digest_json = work_dir / "paper_digest.json"
    digest_md = work_dir / "paper_digest.md"
    image_facts = work_dir / "image_prompt_facts.md"
    draft = work_dir / "summary_draft.md"
    digest_json.write_text(json.dumps(digest, ensure_ascii=False, indent=2), encoding="utf-8")
    digest_md.write_text(_digest_markdown(digest, args.language), encoding="utf-8")
    image_facts.write_text(_image_prompt_facts(digest, args.language), encoding="utf-8")
    draft.write_text(_draft_summary(digest, args.language), encoding="utf-8")
    print(
        json.dumps(
            {
                "digest_json": str(digest_json),
                "digest_markdown": str(digest_md),
                "image_prompt_facts": str(image_facts),
                "summary_draft": str(draft),
                "papers": len(digest["papers"]),
            },
            ensure_ascii=False,
        )
    )
    return 0


def cmd_draft(args: argparse.Namespace) -> int:
    digest_path = Path(args.digest).resolve()
    out = Path(args.out).resolve()
    if not digest_path.exists():
        raise SystemExit(f"Digest JSON does not exist: {digest_path}")
    digest = json.loads(digest_path.read_text(encoding="utf-8"))
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(_draft_summary(digest, args.language), encoding="utf-8")
    print(json.dumps({"out": str(out), "digest": str(digest_path)}, ensure_ascii=False))
    return 0


def cmd_validate(args: argparse.Namespace) -> int:
    docx = Path(args.docx).resolve()
    if not docx.exists():
        raise SystemExit(f"DOCX does not exist: {docx}")
    result: Dict[str, Any] = {
        "docx": str(docx),
        "valid_zip": False,
        "has_document_xml": False,
        "media_count": 0,
        "has_heading1": False,
        "has_heading2": False,
        "has_body_text": False,
        "has_table_header": False,
        "has_table_body": False,
        "paragraphs": 0,
        "tables": 0,
        "ok": False,
    }
    try:
        with zipfile.ZipFile(docx) as zf:
            entries = {entry.filename for entry in zf.infolist()}
            result["valid_zip"] = True
            result["has_document_xml"] = "word/document.xml" in entries
            result["media_count"] = sum(1 for name in entries if name.startswith("word/media/"))
            if result["has_document_xml"]:
                xml = zf.read("word/document.xml").decode("utf-8", errors="replace")
                result["has_heading1"] = "Heading1" in xml
                result["has_heading2"] = "Heading2" in xml
                result["has_body_text"] = "BodyText" in xml
                result["has_table_header"] = "TableHeader" in xml
                result["has_table_body"] = "TableBody" in xml
                result["paragraphs"] = len(re.findall(r"<w:p[ >]", xml))
                result["tables"] = len(re.findall(r"<w:tbl[ >]", xml))
    except zipfile.BadZipFile:
        result["error"] = "bad zip file"
    required = [
        result["valid_zip"],
        result["has_document_xml"],
        result["has_heading1"],
        result["has_heading2"],
        result["has_body_text"],
    ]
    if args.expect_image:
        required.append(result["media_count"] >= 1)
    result["ok"] = bool(all(required))
    print(json.dumps(result, ensure_ascii=False))
    return 0 if result["ok"] else 1


def _image_size(path: Path) -> Tuple[int, int, str]:
    data = path.read_bytes()
    ext = path.suffix.lower().lstrip(".")
    if data.startswith(b"\x89PNG\r\n\x1a\n") and len(data) >= 24:
        width, height = struct.unpack(">II", data[16:24])
        return width, height, "png"
    if data[:3] == b"\xff\xd8\xff":
        pos = 2
        while pos < len(data):
            if data[pos] != 0xFF:
                pos += 1
                continue
            marker = data[pos + 1]
            pos += 2
            if marker in {0xD8, 0xD9}:
                continue
            if pos + 2 > len(data):
                break
            length = struct.unpack(">H", data[pos : pos + 2])[0]
            if marker in {0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF}:
                height, width = struct.unpack(">HH", data[pos + 3 : pos + 7])
                return width, height, "jpeg"
            pos += length
    if ext in {"jpg", "jpeg"}:
        return 1600, 1000, "jpeg"
    if ext == "png":
        return 1600, 1000, "png"
    raise ValueError(f"Unsupported image type: {path.suffix}. Use PNG or JPEG.")


def _emu(inches: float) -> int:
    return int(inches * 914400)


RUN_FORMATS = {
    "Heading1": {"bold": True, "color": "17365D", "size": "34"},
    "Heading2": {"bold": True, "color": "1F4E79", "size": "28"},
    "Heading3": {"bold": True, "color": "0F6B78", "size": "24"},
    "BodyText": {"color": "333333", "size": "21"},
    "ListParagraph": {"color": "333333", "size": "21"},
    "TableHeader": {"bold": True, "color": "FFFFFF", "size": "19"},
    "TableBody": {"color": "333333", "size": "19"},
}


PARAGRAPH_FORMATS = {
    "Heading1": {
        "prefix": '<w:keepNext/><w:spacing w:before="180" w:after="220"/><w:jc w:val="center"/>',
    },
    "Heading2": {
        "prefix": (
            '<w:keepNext/><w:spacing w:before="260" w:after="150"/>'
            '<w:shd w:fill="EAF2F8"/><w:ind w:left="120"/>'
            '<w:pBdr><w:left w:val="single" w:sz="18" w:space="4" w:color="1F4E79"/>'
            '<w:bottom w:val="single" w:sz="4" w:space="4" w:color="D9E2F3"/></w:pBdr>'
        ),
    },
    "Heading3": {
        "prefix": '<w:keepNext/><w:spacing w:before="170" w:after="90"/>',
    },
    "BodyText": {
        "prefix": '<w:spacing w:before="50" w:after="130" w:line="330" w:lineRule="auto"/><w:ind w:firstLine="420"/>',
    },
    "ListParagraph": {
        "prefix": '<w:spacing w:after="90" w:line="310" w:lineRule="auto"/><w:ind w:left="560" w:hanging="240"/>',
    },
    "TableHeader": {
        "prefix": '<w:spacing w:before="30" w:after="30"/><w:jc w:val="center"/>',
    },
    "TableBody": {
        "prefix": '<w:spacing w:before="30" w:after="30" w:line="270" w:lineRule="auto"/>',
    },
}


def _run(text: str, bold: bool = False, style: Optional[str] = None) -> str:
    safe = escape(_clean_xml_text(text))
    fmt = dict(RUN_FORMATS.get(style or "", {}))
    if bold:
        fmt["bold"] = True
    props_parts = ['<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Microsoft YaHei"/>']
    if fmt.get("bold"):
        props_parts.append("<w:b/>")
    if fmt.get("color"):
        props_parts.append(f'<w:color w:val="{fmt["color"]}"/>')
    if fmt.get("size"):
        props_parts.append(f'<w:sz w:val="{fmt["size"]}"/>')
    props = f"<w:rPr>{''.join(props_parts)}</w:rPr>"
    return f"<w:r>{props}<w:t xml:space=\"preserve\">{safe}</w:t></w:r>"


def _p(text: str = "", style: Optional[str] = None, align: Optional[str] = None) -> str:
    props: List[str] = []
    if style:
        props.append(f'<w:pStyle w:val="{style}"/>')
        props.append(PARAGRAPH_FORMATS.get(style, {}).get("prefix", ""))
    if align:
        props.append(f'<w:jc w:val="{align}"/>')
    ppr = f"<w:pPr>{''.join(props)}</w:pPr>" if props else ""
    return f"<w:p>{ppr}{_run(text, style=style) if text else ''}</w:p>"


def _page_break() -> str:
    return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'


def _image_fit_emus(path: Path, max_width_inches: float, max_height_inches: float = 8.9) -> Tuple[int, int, str]:
    width_px, height_px, image_kind = _image_size(path)
    width_inches = min(max_width_inches, width_px / 220.0)
    height_inches = width_inches * height_px / max(width_px, 1)
    if height_inches > max_height_inches:
        height_inches = max_height_inches
        width_inches = height_inches * width_px / max(height_px, 1)
    return _emu(width_inches), _emu(height_inches), image_kind


def _image_paragraph(width_emu: int, height_emu: int, rel_id: str, doc_id: int, name: str) -> str:
    safe_name = escape(name)
    return f'''<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:drawing>
<wp:inline distT="0" distB="0" distL="0" distR="0">
<wp:extent cx="{width_emu}" cy="{height_emu}"/>
<wp:effectExtent l="0" t="0" r="0" b="0"/>
<wp:docPr id="{doc_id}" name="{safe_name}"/>
<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>
<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
<pic:pic><pic:nvPicPr><pic:cNvPr id="{doc_id}" name="{safe_name}"/><pic:cNvPicPr/></pic:nvPicPr>
<pic:blipFill><a:blip r:embed="{rel_id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{width_emu}" cy="{height_emu}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
</pic:pic></a:graphicData></a:graphic>
</wp:inline></w:drawing></w:r></w:p>'''


def _markdown_blocks(markdown: str) -> List[str]:
    blocks: List[str] = []
    lines = markdown.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        stripped = line.strip()
        if not stripped:
            i += 1
            continue
        plain_heading = _plain_numbered_heading(stripped)
        if stripped.startswith("### "):
            blocks.append(_p(stripped[4:].strip(), "Heading3"))
        elif stripped.startswith("## "):
            heading = stripped[3:].strip()
            blocks.append(_p(heading, "Heading2"))
            if _is_source_heading(heading):
                field_lines, next_i = _collect_field_lines(lines, i + 1)
                if len(field_lines) >= 2:
                    blocks.append(_field_table_from_lines(field_lines))
                    i = next_i
                    continue
        elif stripped.startswith("# "):
            blocks.append(_p(stripped[2:].strip(), "Heading1"))
        elif plain_heading:
            blocks.append(_p(plain_heading, "Heading2"))
            if _is_source_heading(plain_heading):
                field_lines, next_i = _collect_field_lines(lines, i + 1)
                if len(field_lines) >= 2:
                    blocks.append(_field_table_from_lines(field_lines))
                    i = next_i
                    continue
        elif re.match(r"^[-*]\s+", stripped):
            blocks.append(_p("• " + re.sub(r"^[-*]\s+", "", stripped), "ListParagraph"))
        elif re.match(r"^\d+[.)]\s+", stripped):
            blocks.append(_p(stripped, "ListParagraph"))
        elif stripped.startswith("|") and stripped.endswith("|"):
            table_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                table_lines.append(lines[i].strip())
                i += 1
            blocks.append(_table_from_markdown(table_lines))
            continue
        else:
            paragraph = [stripped]
            j = i + 1
            while j < len(lines):
                nxt = lines[j].strip()
                if not nxt or nxt.startswith("#") or re.match(r"^[-*]\s+", nxt) or re.match(r"^\d+[.)]\s+", nxt) or nxt.startswith("|"):
                    break
                paragraph.append(nxt)
                j += 1
            blocks.append(_p(" ".join(paragraph), "BodyText"))
            i = j
            continue
        i += 1
    return blocks


def _is_source_heading(text: str) -> bool:
    compact = re.sub(r"^\d+[.)、\s]*", "", text).strip().lower()
    return compact in {
        "title and source files",
        "title and source file",
        "题名与来源文件",
        "题名和来源文件",
        "标题与来源文件",
        "标题和来源文件",
    }


def _plain_numbered_heading(text: str) -> str:
    if len(text) > 42:
        return ""
    if re.match(r"^\d+[.)、]\s*[^，。；:：]{2,}$", text):
        return text
    if re.match(r"^[一二三四五六七八九十]+[、.．]\s*[^，。；:：]{2,}$", text):
        return text
    return ""


def _collect_field_lines(lines: Sequence[str], start: int) -> Tuple[List[str], int]:
    fields: List[str] = []
    i = start
    while i < len(lines):
        stripped = lines[i].strip()
        if not stripped:
            i += 1
            continue
        if stripped.startswith("#") or stripped.startswith("|") or re.match(r"^[-*]\s+", stripped) or re.match(r"^\d+[.)]\s+", stripped):
            break
        if "：" not in stripped and ":" not in stripped:
            break
        fields.append(stripped)
        i += 1
    return fields, i


def _field_table_from_lines(lines: Sequence[str]) -> str:
    table_lines = ["| 项目 | 内容 |", "| --- | --- |"]
    for line in lines:
        separator = "：" if "：" in line else ":"
        key, value = line.split(separator, 1)
        key = key.strip().strip("*")
        value = value.strip()
        table_lines.append(f"| {key} | {value} |")
    return _table_from_markdown(table_lines)


def _table_from_markdown(lines: Sequence[str]) -> str:
    rows: List[List[str]] = []
    for line in lines:
        cells = [c.strip() for c in line.strip("|").split("|")]
        if cells and all(re.fullmatch(r":?-{3,}:?", c or "") for c in cells):
            continue
        rows.append(cells)
    if not rows:
        return ""
    row_xml = []
    for row_idx, row in enumerate(rows):
        cell_width = max(1600, int(9200 / max(len(row), 1)))
        cells_xml = []
        for col_idx, cell in enumerate(row):
            shading = ""
            if row_idx == 0:
                shading = '<w:shd w:fill="1F4E79"/>'
            elif col_idx == 0 and len(row) == 2:
                shading = '<w:shd w:fill="DDEBF7"/>'
            elif row_idx % 2 == 0:
                shading = '<w:shd w:fill="F7FAFC"/>'
            v_align = '<w:vAlign w:val="center"/>'
            margins = (
                '<w:tcMar><w:top w:w="110" w:type="dxa"/><w:left w:w="120" w:type="dxa"/>'
                '<w:bottom w:w="110" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tcMar>'
            )
            tc_pr = f'<w:tcPr><w:tcW w:w="{cell_width}" w:type="dxa"/>{shading}{v_align}{margins}</w:tcPr>'
            paragraph_style = "TableHeader" if row_idx == 0 else "TableBody"
            cells_xml.append(f"<w:tc>{tc_pr}{_p(cell, paragraph_style)}</w:tc>")
        cells = "".join(cells_xml)
        row_xml.append(f"<w:tr>{cells}</w:tr>")
    tbl_pr = (
        '<w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLook w:firstRow="1" w:noHBand="0" w:noVBand="1"/>'
        '<w:tblBorders><w:top w:val="single" w:sz="6" w:space="0" w:color="A6A6A6"/>'
        '<w:left w:val="single" w:sz="6" w:space="0" w:color="A6A6A6"/>'
        '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="A6A6A6"/>'
        '<w:right w:val="single" w:sz="6" w:space="0" w:color="A6A6A6"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="D9E2F3"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="D9E2F3"/></w:tblBorders></w:tblPr>'
    )
    return '<w:tbl>' + tbl_pr + "".join(row_xml) + "</w:tbl>" + _p()


def _document_xml(body_blocks: Sequence[str]) -> str:
    namespaces = " ".join(f'xmlns:{k}="{v}"' for k, v in NSMAP.items())
    sect = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>'
    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {namespaces}><w:body>{"".join(body_blocks)}{sect}</w:body></w:document>'


def _styles_xml() -> str:
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Microsoft YaHei"/><w:sz w:val="21"/><w:color w:val="1F2933"/></w:rPr></w:rPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="120" w:line="300" w:lineRule="auto"/></w:pPr><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="Microsoft YaHei"/><w:sz w:val="21"/><w:color w:val="333333"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="BodyText"><w:name w:val="Body Text"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="40" w:after="120" w:line="320" w:lineRule="auto"/><w:ind w:firstLine="420"/></w:pPr><w:rPr><w:sz w:val="21"/><w:color w:val="333333"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="BodyText"/><w:pPr><w:keepNext/><w:spacing w:before="180" w:after="220"/><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:color w:val="17365D"/><w:sz w:val="34"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="BodyText"/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="140"/><w:shd w:fill="EAF2F8"/><w:ind w:left="120"/><w:pBdr><w:left w:val="single" w:sz="16" w:space="4" w:color="1F4E79"/><w:bottom w:val="single" w:sz="4" w:space="4" w:color="D9E2F3"/></w:pBdr></w:pPr><w:rPr><w:b/><w:color w:val="1F4E79"/><w:sz w:val="28"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="BodyText"/><w:pPr><w:keepNext/><w:spacing w:before="160" w:after="80"/></w:pPr><w:rPr><w:b/><w:color w:val="0F6B78"/><w:sz w:val="24"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="BodyText"/><w:pPr><w:spacing w:after="80" w:line="300" w:lineRule="auto"/><w:ind w:left="560" w:hanging="240"/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="TableHeader"><w:name w:val="Table Header"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="20" w:after="20"/><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:color w:val="FFFFFF"/><w:sz w:val="19"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="TableBody"><w:name w:val="Table Body"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="20" w:after="20" w:line="260" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="19"/></w:rPr></w:style>
</w:styles>'''


def _content_types(image_kinds: Iterable[str]) -> str:
    image_defaults = []
    for image_kind in sorted(set(image_kinds)):
        image_ext = "jpeg" if image_kind == "jpeg" else "png"
        image_defaults.append(f'<Default Extension="{image_ext}" ContentType="image/{image_ext}"/>')
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
{''.join(image_defaults)}
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>'''


def _rels_xml() -> str:
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="{REL_DOC}" Target="word/document.xml"/>
<Relationship Id="rId2" Type="{REL_CORE}" Target="docProps/core.xml"/>
<Relationship Id="rId3" Type="{REL_APP}" Target="docProps/app.xml"/>
</Relationships>'''


def _document_rels_xml(images: Sequence[Tuple[str, str]]) -> str:
    image_rels = "".join(
        f'<Relationship Id="{escape(rel_id)}" Type="{REL_IMAGE}" Target="media/{escape(image_name)}"/>'
        for rel_id, image_name in images
    )
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
{image_rels}
</Relationships>'''


def _core_xml(title: str) -> str:
    now = _dt.datetime.now(_dt.timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")
    safe_title = escape(_clean_xml_text(title))
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<dc:title>{safe_title}</dc:title><dc:creator>Codex</dc:creator><cp:lastModifiedBy>Codex</cp:lastModifiedBy>
<dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>
</cp:coreProperties>'''


def _app_xml() -> str:
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
<Application>Codex</Application>
</Properties>'''


def cmd_build(args: argparse.Namespace) -> int:
    summary = Path(args.summary).resolve()
    image = Path(args.image).resolve() if args.image and not args.no_image else None
    out = Path(args.out).resolve()
    if not summary.exists():
        raise SystemExit(f"Summary Markdown does not exist: {summary}")
    if image is None and not args.no_image:
        raise SystemExit("Image is required unless --no-image is set.")
    if image is not None and not image.exists():
        raise SystemExit(f"Image does not exist: {image}")
    out.parent.mkdir(parents=True, exist_ok=True)

    image_kind = ""
    image_name = ""
    body_blocks: List[str] = []
    if image is not None:
        max_width_inches = float(args.max_image_width_inches)
        width_emu, height_emu, image_kind = _image_fit_emus(image, max_width_inches)
        image_ext = "jpeg" if image_kind == "jpeg" else "png"
        image_name = f"summary_image.{image_ext}"
        body_blocks.extend(
            [
                _image_paragraph(width_emu, height_emu, "rIdImage1", 1, "Paper Summary Image"),
                _page_break(),
            ]
        )
    markdown = summary.read_text(encoding="utf-8")
    if args.title:
        body_blocks.append(_p(args.title, "Heading1", "center"))
    body_blocks.extend(_markdown_blocks(markdown))

    tmp_out = out.with_suffix(out.suffix + ".tmp")
    if tmp_out.exists():
        tmp_out.unlink()
    with zipfile.ZipFile(tmp_out, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", _content_types([image_kind] if image_kind else []))
        zf.writestr("_rels/.rels", _rels_xml())
        zf.writestr("docProps/core.xml", _core_xml(args.title or out.stem))
        zf.writestr("docProps/app.xml", _app_xml())
        zf.writestr("word/document.xml", _document_xml(body_blocks))
        zf.writestr("word/styles.xml", _styles_xml())
        image_rels = [("rIdImage1", image_name)] if image_name else []
        zf.writestr("word/_rels/document.xml.rels", _document_rels_xml(image_rels))
        if image is not None:
            zf.write(image, f"word/media/{image_name}")
    shutil.move(str(tmp_out), str(out))
    print(
        json.dumps(
            {
                "out": str(out),
                "image": str(image) if image is not None else None,
                "no_image": image is None,
                "summary": str(summary),
            },
            ensure_ascii=False,
        )
    )
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Paper DOCX summary utilities")
    sub = parser.add_subparsers(dest="command", required=True)

    extract = sub.add_parser("extract", help="Extract text from .docx papers, or PDFs when no DOCX is available")
    extract.add_argument("--input-dir", default=".")
    extract.add_argument("--input-file", action="append", help="Process a specific .docx or .pdf file; repeat for multiple files")
    extract.add_argument("--work-dir", default="auto", help="Temporary work directory. Use 'auto' to create one safely.")
    extract.add_argument("--recursive", action="store_true")
    extract.add_argument("--include-pdf", dest="include_pdf", action="store_true", default=True)
    extract.add_argument("--no-pdf", dest="include_pdf", action="store_false")
    extract.add_argument("--max-chars-per-file", type=int, default=0)
    extract.set_defaults(func=cmd_extract)

    digest = sub.add_parser("digest", help="Create a compact paper digest, image facts, and summary draft from extracted text")
    digest.add_argument("--work-dir", required=True)
    digest.add_argument("--extracted", default="")
    digest.add_argument("--metadata", default="")
    digest.add_argument("--language", default="zh-CN")
    digest.add_argument("--max-section-chars", type=int, default=1400)
    digest.set_defaults(func=cmd_digest)

    draft = sub.add_parser("draft", help="Regenerate a starter summary Markdown file from paper_digest.json")
    draft.add_argument("--digest", required=True)
    draft.add_argument("--out", required=True)
    draft.add_argument("--language", default="zh-CN")
    draft.set_defaults(func=cmd_draft)

    build = sub.add_parser("build", help="Build final .docx from Markdown and optional image")
    build.add_argument("--summary", required=True)
    build.add_argument("--image", default="")
    build.add_argument("--no-image", action="store_true", help="Build a text-only DOCX without embedding a summary image")
    build.add_argument("--out", required=True)
    build.add_argument("--title", default="")
    build.add_argument("--max-image-width-inches", default="6.3")
    build.set_defaults(func=cmd_build)

    validate = sub.add_parser("validate", help="Validate a generated DOCX package and required report styles")
    validate.add_argument("--docx", required=True)
    validate.add_argument("--expect-image", action="store_true")
    validate.set_defaults(func=cmd_validate)

    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
