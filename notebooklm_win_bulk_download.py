#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Windows-optimized bulk downloader & offline bundle builder for Google NotebookLM
(via notebooklm-py).

Features:
- Full UTF-8 console & utf-8-sig CSV output (no Windows GBK/Excel garbled Chinese).
- Windows-safe filenames (illegal chars, reserved device names, MAX_PATH length guard).
- Downloads all Studio artifacts + Sources + Notes into organized numbered folders.
- Automatically rewrites embedded NotebookLM links / IDs / asset titles inside Reports & Notes
  to local relative file paths and preserves raw Markdown backups for idempotent re-runs.
- Generates Word (.docx) files with clickable local hyperlinks and embedded local images.
- Generates standalone offline .html per Report/Note (with inline video/audio/image previews)
  and a master 00_离线浏览总入口.html portal for 100% offline browsing.
- Concurrency control with random jitter + exponential backoff retries + resume support.
"""

from __future__ import annotations

import argparse
import asyncio
import csv
import html
import inspect
import json
import os
import posixpath
import random
import re
import sys
from collections import Counter
from dataclasses import asdict, dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Coroutine
from urllib.parse import quote, unquote


def configure_windows_console() -> None:
    """Force UTF-8 stdout/stderr on Windows to prevent GBK UnicodeEncodeError."""
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if stream is not None and hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


configure_windows_console()


WINDOWS_RESERVED_NAMES = {
    "CON",
    "PRN",
    "AUX",
    "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}

INVALID_WIN_CHARS_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
MULTI_SPACE_RE = re.compile(r"\s+")
NORM_TITLE_RE = re.compile(r"[\s\W_]+", re.UNICODE)

OFFLINE_ASSETS_START = "<!-- OFFLINE_ASSETS_START -->"
OFFLINE_ASSETS_END = "<!-- OFFLINE_ASSETS_END -->"
OFFLINE_BLOCK_RE = re.compile(
    rf"\n*{re.escape(OFFLINE_ASSETS_START)}.*?{re.escape(OFFLINE_ASSETS_END)}\n*",
    re.DOTALL,
)

FENCED_CODE_SPLIT_RE = re.compile(r"(^```[\s\S]*?^```|^~~~[\s\S]*?^~~~)", re.MULTILINE)
MD_LINK_RE = re.compile(r'(!?)\[([^\]]*)\]\(([^)\s]+)(?:\s+"([^"]*)")?\)')
BARE_URL_RE = re.compile(r"(?<![(\[=\"'])https?://[^\s<>\"')\]]+")

PREFERRED_FORMAT_ORDER = {
    "pptx": 0,
    "mp4": 1,
    "png": 2,
    "m4a": 3,
    "pdf": 4,
    "csv": 5,
    "md": 6,
    "html": 7,
    "docx": 8,
    "json": 9,
}

TYPE_ALIASES = {
    "source": "sources",
    "sources": "sources",
    "report": "report",
    "reports": "report",
    "note": "notes",
    "notes": "notes",
    "slide": "slides",
    "slides": "slides",
    "slide_deck": "slides",
    "slide-deck": "slides",
    "ppt": "slides",
    "pptx": "slides",
    "video": "video",
    "videos": "video",
    "cinematic_video": "video",
    "audio": "audio",
    "audios": "audio",
    "infographic": "infographic",
    "infographics": "infographic",
    "mindmap": "mindmap",
    "mindmaps": "mindmap",
    "mind_map": "mindmap",
    "mind-map": "mindmap",
    "quiz": "quiz",
    "quizzes": "quiz",
    "flashcard": "flashcards",
    "flashcards": "flashcards",
    "table": "table",
    "tables": "table",
    "data_table": "table",
    "data-table": "table",
}

ALL_TARGET_TYPES = {
    "sources",
    "report",
    "notes",
    "slides",
    "video",
    "audio",
    "infographic",
    "mindmap",
    "quiz",
    "flashcards",
    "table",
}

MEDIA_CATEGORIES = {
    "slides",
    "video",
    "audio",
    "infographic",
    "mindmap",
    "quiz",
    "flashcards",
    "table",
}

FOLDER_MAP = {
    "sources": "00_Sources",
    "report": "01_Reports",
    "notes": "02_Notes",
    "slides": "03_Slides_PPT",
    "video": "04_Videos",
    "audio": "05_Audio",
    "infographic": "06_Infographics",
    "mindmap": "07_MindMaps",
    "quiz": "08_Quizzes",
    "flashcards": "09_Flashcards",
    "table": "10_DataTables",
}

CATEGORY_LABELS = {
    "sources": "00_Sources (来源目录)",
    "report": "01_Reports (报告)",
    "notes": "02_Notes (笔记)",
    "slides": "03_Slides_PPT (幻灯片/PPT)",
    "video": "04_Videos (视频)",
    "audio": "05_Audio (音频播客)",
    "infographic": "06_Infographics (知识图解)",
    "mindmap": "07_MindMaps (思维导图)",
    "quiz": "08_Quizzes (测验)",
    "flashcards": "09_Flashcards (闪卡)",
    "table": "10_DataTables (数据表格)",
}

CATEGORY_SHORT_CN = {
    "sources": "来源目录",
    "report": "报告",
    "notes": "笔记",
    "slides": "幻灯片/PPT",
    "video": "视频",
    "audio": "音频",
    "infographic": "知识图解",
    "mindmap": "思维导图",
    "quiz": "测验",
    "flashcards": "闪卡",
    "table": "数据表格",
}


@dataclass
class AuditRecord:
    """Single item record for manifest and CSV audit reporting."""

    category: str
    title: str
    artifact_id: str
    file_format: str
    status: str  # downloaded | skipped_existing | incomplete | failed | dry_run | generated
    relative_path: str
    error: str = ""


@dataclass
class AssetGroup:
    """Logical Studio asset holding all downloaded format variants for one artifact."""

    category: str
    title: str
    artifact_id: str
    records: list[AuditRecord]

    @property
    def primary(self) -> AuditRecord:
        return self.records[0]


@dataclass
class LocalAssetIndex:
    """Lookup index of locally downloaded files for offline link rewriting."""

    by_id: dict[str, AssetGroup]
    by_id_keys_desc: list[str]
    by_norm_title: dict[str, list[AssetGroup]]
    media_assets: list[AssetGroup]


def sanitize_windows_name(name: str | None, fallback: str = "untitled", max_len: int = 65) -> str:
    """Sanitize a string into a safe Windows file or folder stem."""
    text = (name or "").strip()
    text = INVALID_WIN_CHARS_RE.sub("_", text)
    text = MULTI_SPACE_RE.sub(" ", text).strip(" .")
    if not text:
        text = fallback
    if len(text) > max_len:
        text = text[:max_len].rstrip(" .")
    if not text:
        text = fallback
    if text.upper() in WINDOWS_RESERVED_NAMES:
        text = f"_{text}"
    return text


def build_unique_stem(title: str | None, item_id: str | None, fallback: str = "item") -> str:
    """Build a collision-free, MAX_PATH-safe filename stem with a short ID suffix."""
    safe_title = sanitize_windows_name(title, fallback=fallback, max_len=65)
    short_id = sanitize_windows_name((item_id or "")[:8], fallback="noid", max_len=8)
    return f"{safe_title}_{short_id}"


def normalize_title_key(text: str | None) -> str:
    """Normalize a title by removing whitespace/punctuation and lowercasing."""
    if not text:
        return ""
    return NORM_TITLE_RE.sub("", text).lower()


def enum_or_str(value: Any) -> str:
    """Convert Enum or arbitrary object into an uppercase string label."""
    if value is None:
        return ""
    if hasattr(value, "name") and isinstance(getattr(value, "name"), str):
        return str(value.name).upper()
    if hasattr(value, "value"):
        return str(value.value).upper()
    return str(value).upper()


def normalize_artifact_kind(artifact: Any) -> str:
    """Map Artifact.kind / Artifact.type across library versions to canonical category keys."""
    raw = enum_or_str(getattr(artifact, "kind", None) or getattr(artifact, "type", None))
    raw_clean = raw.replace("-", "_").replace(" ", "_").strip()
    if "REPORT" in raw_clean or "STUDY_GUIDE" in raw_clean or "BRIEFING" in raw_clean:
        return "report"
    if "SLIDE" in raw_clean or "PPT" in raw_clean:
        return "slides"
    if "CINEMATIC" in raw_clean or "VIDEO" in raw_clean:
        return "video"
    if "AUDIO" in raw_clean or "PODCAST" in raw_clean:
        return "audio"
    if "INFOGRAPHIC" in raw_clean:
        return "infographic"
    if "MIND_MAP" in raw_clean or "MINDMAP" in raw_clean:
        return "mindmap"
    if "QUIZ" in raw_clean:
        return "quiz"
    if "FLASHCARD" in raw_clean:
        return "flashcards"
    if "DATA_TABLE" in raw_clean or "TABLE" in raw_clean:
        return "table"
    return raw_clean.lower() or "unknown"


def is_artifact_ready(artifact: Any) -> tuple[bool, str]:
    """Check whether an artifact is completed/ready to download."""
    is_completed = getattr(artifact, "is_completed", None)
    status_val = enum_or_str(getattr(artifact, "status", None))
    if is_completed is False:
        return False, status_val or "INCOMPLETE"
    if status_val in {"PROCESSING", "IN_PROGRESS", "PENDING", "QUEUED", "FAILED", "ERROR"}:
        return False, status_val
    return True, status_val or "COMPLETED"


def safe_json_default(obj: Any) -> Any:
    """JSON serializer fallback for dataclasses, enums, datetimes, and SDK models."""
    if hasattr(obj, "model_dump"):
        return obj.model_dump()
    if hasattr(obj, "dict"):
        return obj.dict()
    if hasattr(obj, "__dict__"):
        return obj.__dict__
    if hasattr(obj, "value"):
        return obj.value
    return str(obj)


def write_json(path: Path, data: Any) -> None:
    """Write UTF-8 JSON cleanly."""
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps(data, ensure_ascii=False, indent=2, default=safe_json_default),
        encoding="utf-8",
    )


def file_is_nonempty(path: Path) -> bool:
    """Return True if path exists and has size > 0."""
    return path.is_file() and path.stat().st_size > 0


async def open_client(storage_path: str | None = None) -> Any:
    """Create NotebookLMClient from storage, supporting both sync and async from_storage."""
    from notebooklm import NotebookLMClient

    kwargs: dict[str, Any] = {}
    if storage_path:
        kwargs["path"] = storage_path
    ctx = NotebookLMClient.from_storage(**kwargs)
    if inspect.isawaitable(ctx):
        ctx = await ctx
    return ctx


async def retry_async(
    operation_name: str,
    coro_factory: Callable[[], Coroutine[Any, Any, Any]],
    max_retries: int,
) -> Any:
    """Execute an async operation with exponential backoff retries."""
    last_exc: Exception | None = None
    for attempt in range(max_retries + 1):
        try:
            return await coro_factory()
        except Exception as exc:
            last_exc = exc
            if attempt >= max_retries:
                break
            delay = 2 ** (attempt + 1) + random.uniform(0.2, 0.8)
            print(
                f"  [重试 {attempt + 1}/{max_retries}] {operation_name} 失败: {exc} "
                f"-> {delay:.1f}s 后重试"
            )
            await asyncio.sleep(delay)
    assert last_exc is not None
    raise last_exc


def relative_posix_path(from_folder: str, target_rel_path: str) -> str:
    """Compute a POSIX relative path from a subfolder (e.g. '01_Reports') to target."""
    start = from_folder.strip("/") or "."
    return posixpath.relpath(target_rel_path.replace("\\", "/"), start=start)


def encode_md_url(rel_path: str) -> str:
    """Percent-encode relative paths for Markdown/HTML links while preserving POSIX slashes."""
    return quote(rel_path.replace("\\", "/"), safe="/-_.~")


def build_local_asset_index(records: list[AuditRecord]) -> LocalAssetIndex:
    """Index all successfully available local files by artifact ID and normalized title."""
    available = [
        r
        for r in records
        if r.status in {"downloaded", "skipped_existing", "generated"} and r.relative_path
    ]

    grouped_map: dict[tuple[str, str], list[AuditRecord]] = {}
    for rec in available:
        if not rec.artifact_id:
            continue
        grouped_map.setdefault((rec.category, rec.artifact_id), []).append(rec)

    groups: list[AssetGroup] = []
    for (cat, aid), recs in grouped_map.items():
        sorted_recs = sorted(
            recs,
            key=lambda x: (PREFERRED_FORMAT_ORDER.get(x.file_format.lower(), 99), x.relative_path),
        )
        groups.append(AssetGroup(category=cat, title=sorted_recs[0].title, artifact_id=aid, records=sorted_recs))

    # Prefer media assets before reports/notes when building lookups
    groups.sort(key=lambda g: (0 if g.category in MEDIA_CATEGORIES else 1, g.category, g.title))

    by_id: dict[str, AssetGroup] = {}
    short_id_counts = Counter(g.artifact_id[:8] for g in groups if len(g.artifact_id) >= 6)
    for grp in groups:
        if grp.artifact_id and grp.artifact_id not in by_id:
            by_id[grp.artifact_id] = grp
        short_id = grp.artifact_id[:8]
        if len(short_id) >= 6 and short_id_counts[short_id] == 1 and short_id not in by_id:
            by_id[short_id] = grp

    by_id_keys_desc = sorted(by_id.keys(), key=len, reverse=True)

    by_norm_title: dict[str, list[AssetGroup]] = {}
    for grp in groups:
        norm = normalize_title_key(grp.title)
        if len(norm) >= 4:
            by_norm_title.setdefault(norm, []).append(grp)

    media_assets = [g for g in groups if g.category in MEDIA_CATEGORIES]
    return LocalAssetIndex(
        by_id=by_id,
        by_id_keys_desc=by_id_keys_desc,
        by_norm_title=by_norm_title,
        media_assets=media_assets,
    )


def format_asset_link_bundle(
    grp: AssetGroup,
    current_folder: str,
    label_override: str | None = None,
    is_image: bool = False,
) -> str:
    """Format a primary Markdown link plus compact sibling format links."""
    primary = grp.primary
    rel = encode_md_url(relative_posix_path(current_folder, primary.relative_path))
    label = label_override or primary.title

    if is_image and primary.file_format.lower() in {"png", "jpg", "jpeg", "webp", "svg", "gif"}:
        return f"![{label}]({rel})"

    parts = [f"[{label}]({rel})"]
    siblings: list[str] = []
    seen_fmt = {primary.file_format.lower()}
    for sib in grp.records[1:]:
        fmt = sib.file_format.lower()
        if fmt in seen_fmt or fmt in {"json", "html"}:
            continue
        seen_fmt.add(fmt)
        sib_rel = encode_md_url(relative_posix_path(current_folder, sib.relative_path))
        siblings.append(f"[{fmt.upper()}]({sib_rel})")
        if len(siblings) >= 2:
            break
    if siblings:
        parts.append(f" ({' / '.join(siblings)})")
    return "".join(parts)


def is_google_or_placeholder_url(url: str) -> bool:
    """Check if a URL points to NotebookLM/Google or is an empty placeholder."""
    low = url.lower()
    if not low or low == "#" or low.startswith("notebooklm://"):
        return True
    return any(
        host in low
        for host in (
            "notebooklm.google.com",
            "googleusercontent.com",
            "docs.google.com",
            "drive.google.com",
            "google.com/notebook",
        )
    )


def match_id_in_url(url: str, asset_index: LocalAssetIndex) -> AssetGroup | None:
    """Find a matching local AssetGroup if url contains a known artifact ID."""
    url_low = url.lower()
    for key in asset_index.by_id_keys_desc:
        if key.lower() in url_low:
            return asset_index.by_id[key]
    return None


def strip_offline_assets_block(md_text: str) -> str:
    """Remove any previously appended offline assets block."""
    return OFFLINE_BLOCK_RE.sub("\n", md_text).rstrip() + "\n"


def title_mentioned_in_text(title_clean: str, text: str) -> bool:
    """Check whether a Studio asset title is meaningfully mentioned in report text."""
    if title_clean.isascii():
        if len(title_clean) < 6:
            return False
        pattern = rf"(?<![A-Za-z0-9_]){re.escape(title_clean)}(?![A-Za-z0-9_])"
        return re.search(pattern, text, re.IGNORECASE) is not None
    if len(title_clean) < 4:
        return False
    return title_clean.lower() in text.lower()


def rewrite_markdown_links_to_local(
    raw_md: str,
    current_folder: str,
    asset_index: LocalAssetIndex,
) -> tuple[str, list[AssetGroup], list[dict[str, str]]]:
    """
    Rewrite embedded NotebookLM URLs / artifact IDs / matched titles to local relative paths
    and append a structured offline resource panel when matches are found.
    """
    clean_md = strip_offline_assets_block(raw_md)
    segments = FENCED_CODE_SPLIT_RE.split(clean_md)

    matched_assets: dict[tuple[str, str], AssetGroup] = {}
    rewrite_events: list[dict[str, str]] = []

    def record_match(grp: AssetGroup, rule: str, original: str, new_target: str) -> None:
        matched_assets[(grp.category, grp.artifact_id)] = grp
        rewrite_events.append(
            {
                "rule": rule,
                "category": grp.category,
                "artifact_id": grp.artifact_id,
                "title": grp.title,
                "original": original,
                "local_path": new_target,
            }
        )

    def replace_md_link(match: re.Match[str]) -> str:
        bang, label, url, _title_attr = match.groups()
        is_image = bang == "!"
        if url.startswith(("./", "../", "#")):
            return match.group(0)

        grp = match_id_in_url(url, asset_index)
        rule = "id_in_md_link"
        if grp is None and is_google_or_placeholder_url(url):
            norm = normalize_title_key(label)
            if len(norm) >= 4 and norm in asset_index.by_norm_title:
                grp = asset_index.by_norm_title[norm][0]
                rule = "title_in_md_link"

        if grp is None:
            return match.group(0)

        rel_target = relative_posix_path(current_folder, grp.primary.relative_path)
        record_match(grp, rule, url, rel_target)
        return format_asset_link_bundle(grp, current_folder, label_override=label or grp.title, is_image=is_image)

    def replace_bare_url(match: re.Match[str]) -> str:
        raw_url = match.group(0)
        grp = match_id_in_url(raw_url, asset_index)
        if grp is None:
            return raw_url
        rel_target = relative_posix_path(current_folder, grp.primary.relative_path)
        record_match(grp, "bare_url_id", raw_url, rel_target)
        return format_asset_link_bundle(
            grp,
            current_folder,
            label_override=f"{grp.title} (本地离线文件)",
            is_image=False,
        )

    new_segments: list[str] = []
    for seg_idx, seg in enumerate(segments):
        # Odd indices from capturing split are fenced code blocks -> preserve untouched
        if seg_idx % 2 == 1:
            new_segments.append(seg)
            continue

        updated = MD_LINK_RE.sub(replace_md_link, seg)
        # Protect existing Markdown links before replacing bare URLs
        placeholders: list[str] = []

        def hold_md_link(m: re.Match[str]) -> str:
            placeholders.append(m.group(0))
            return f"\x00MDLINK{len(placeholders) - 1}\x00"

        masked = MD_LINK_RE.sub(hold_md_link, updated)
        masked = BARE_URL_RE.sub(replace_bare_url, masked)

        # Rule C: detect verbatim downloaded Studio media asset titles mentioned in body text
        for grp in asset_index.media_assets:
            title_clean = grp.title.strip()
            if title_mentioned_in_text(title_clean, masked):
                key = (grp.category, grp.artifact_id)
                if key not in matched_assets:
                    rel_target = relative_posix_path(current_folder, grp.primary.relative_path)
                    record_match(grp, "title_mention", title_clean, rel_target)

        for idx, original_link in enumerate(placeholders):
            masked = masked.replace(f"\x00MDLINK{idx}\x00", original_link)

        new_segments.append(masked)

    rewritten = "".join(new_segments).rstrip() + "\n"
    ordered_assets = sorted(
        matched_assets.values(),
        key=lambda g: (list(FOLDER_MAP.keys()).index(g.category) if g.category in FOLDER_MAP else 99, g.title),
    )

    if ordered_assets:
        panel_lines = [
            "",
            OFFLINE_ASSETS_START,
            "---",
            "",
            "## 📎 本报告关联的本地离线资源",
            "",
        ]
        for grp in ordered_assets:
            cat_cn = CATEGORY_SHORT_CN.get(grp.category, grp.category)
            bundle = format_asset_link_bundle(grp, current_folder, label_override=grp.title, is_image=False)
            panel_lines.append(f"- **[{cat_cn}]** {bundle}")
        portal_rel = encode_md_url(relative_posix_path(current_folder, "00_离线浏览总入口.html"))
        panel_lines.extend(
            [
                "",
                f"[← 返回离线总目录]({portal_rel})",
                OFFLINE_ASSETS_END,
                "",
            ]
        )
        rewritten = rewritten.rstrip() + "\n" + "\n".join(panel_lines)

    return rewritten, ordered_assets, rewrite_events


def add_docx_hyperlink(paragraph: Any, text: str, url: str) -> None:
    """Insert a real clickable external/local-relative hyperlink into a python-docx paragraph."""
    from docx.opc.constants import RELATIONSHIP_TYPE
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    r_id = paragraph.part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")

    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    r_pr.append(color)

    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(underline)

    new_run.append(r_pr)
    text_elem = OxmlElement("w:t")
    text_elem.text = text
    new_run.append(text_elem)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def append_inline_markdown_runs(paragraph: Any, text: str) -> None:
    """Render inline Markdown images, links, bold segments, and code spans into a Word paragraph."""
    token_re = re.compile(r'(!\[[^\]]*\]\([^)]+\)|\[[^\]]+\]\([^)]+\)|\*\*[^*]+\*\*|`[^`]+`)')
    pos = 0
    for m in token_re.finditer(text):
        if m.start() > pos:
            paragraph.add_run(text[pos : m.start()])
        token = m.group(0)
        if token.startswith("!["):
            img_m = re.match(r'^!\[([^\]]*)\]\(([^)\s]+)(?:\s+"[^"]*")?\)$', token)
            if img_m:
                alt, url = img_m.group(1), img_m.group(2)
                display_label = f"[图片: {alt or '查看图片'}]"
                try:
                    add_docx_hyperlink(paragraph, display_label, url)
                except Exception:
                    paragraph.add_run(f"{display_label} ({url})")
            else:
                paragraph.add_run(token)
        elif token.startswith("["):
            link_m = re.match(r'^\[([^\]]+)\]\(([^)\s]+)(?:\s+"[^"]*")?\)$', token)
            if link_m:
                label, url = link_m.group(1), link_m.group(2)
                try:
                    add_docx_hyperlink(paragraph, label, url)
                except Exception:
                    paragraph.add_run(f"{label} ({url})")
            else:
                paragraph.add_run(token)
        elif token.startswith("**") and token.endswith("**"):
            run = paragraph.add_run(token[2:-2])
            run.bold = True
        elif token.startswith("`") and token.endswith("`"):
            run = paragraph.add_run(token[1:-1])
            run.font.name = "Consolas"
        else:
            paragraph.add_run(token)
        pos = m.end()
    if pos < len(text):
        paragraph.add_run(text[pos:])


def convert_markdown_to_docx(md_path: Path, docx_path: Path) -> bool:
    """Convert Markdown into a clean Windows Word (.docx) with clickable links and local images."""
    try:
        from docx import Document
        from docx.oxml.ns import qn
        from docx.shared import Inches, Pt
    except ImportError:
        return False

    text = md_path.read_text(encoding="utf-8", errors="replace")
    doc = Document()

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(10.5)
    r_pr = normal_style.element.get_or_add_rPr()
    r_fonts = r_pr.get_or_add_rFonts()
    r_fonts.set(qn("w:eastAsia"), "Microsoft YaHei")

    lines = text.splitlines()
    in_code_block = False
    code_lines: list[str] = []
    table_lines: list[str] = []

    def flush_code_block() -> None:
        nonlocal code_lines
        if not code_lines:
            return
        para = doc.add_paragraph()
        run = para.add_run("\n".join(code_lines))
        run.font.name = "Consolas"
        run.font.size = Pt(9.5)
        code_lines = []

    def flush_table() -> None:
        nonlocal table_lines
        if not table_lines:
            return
        parsed_rows: list[list[str]] = []
        for idx, raw_row in enumerate(table_lines):
            stripped = raw_row.strip().strip("|")
            cells = [c.strip() for c in stripped.split("|")]
            if idx == 1 and all(set(c) <= set("-: ") for c in cells if c):
                continue
            parsed_rows.append(cells)
        table_lines = []
        if not parsed_rows:
            return
        col_count = max(len(r) for r in parsed_rows)
        if col_count == 0:
            return
        tbl = doc.add_table(rows=len(parsed_rows), cols=col_count)
        tbl.style = "Table Grid"
        for r_idx, row in enumerate(parsed_rows):
            for c_idx in range(col_count):
                val = row[c_idx] if c_idx < len(row) else ""
                cell_para = tbl.cell(r_idx, c_idx).paragraphs[0]
                append_inline_markdown_runs(cell_para, val)
                if r_idx == 0:
                    for run in cell_para.runs:
                        run.bold = True

    for raw_line in lines:
        line = raw_line.rstrip("\r\n")
        stripped = line.strip()

        if stripped in {OFFLINE_ASSETS_START, OFFLINE_ASSETS_END}:
            continue

        if stripped.startswith("```"):
            flush_table()
            if in_code_block:
                flush_code_block()
                in_code_block = False
            else:
                in_code_block = True
            continue

        if in_code_block:
            code_lines.append(line)
            continue

        if stripped.startswith("|") and "|" in stripped[1:]:
            table_lines.append(stripped)
            continue
        flush_table()

        if not stripped:
            continue

        if re.match(r"^[-*_]{3,}$", stripped):
            continue

        img_match = re.match(r"^!\[([^\]]*)\]\(([^)\s]+)\)$", stripped)
        if img_match:
            alt_text, img_rel = img_match.group(1), unquote(img_match.group(2))
            img_candidate = (md_path.parent / img_rel).resolve()
            if img_candidate.is_file() and img_candidate.suffix.lower() in {".png", ".jpg", ".jpeg", ".gif", ".bmp"}:
                try:
                    doc.add_picture(str(img_candidate), width=Inches(5.8))
                    if alt_text:
                        cap = doc.add_paragraph(alt_text)
                        if cap.runs:
                            cap.runs[0].italic = True
                    continue
                except Exception:
                    pass
            p = doc.add_paragraph()
            append_inline_markdown_runs(p, f"[{alt_text or '图片'}]({img_match.group(2)})")
            continue

        heading_match = re.match(r"^(#{1,6})\s+(.*)$", stripped)
        if heading_match:
            level = min(len(heading_match.group(1)), 4)
            heading_text = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", heading_match.group(2).strip())
            doc.add_heading(heading_text, level=level)
            continue

        if re.match(r"^[-*+]\s+", stripped):
            item_text = re.sub(r"^[-*+]\s+", "", stripped)
            p = doc.add_paragraph(style="List Bullet")
            append_inline_markdown_runs(p, item_text)
            continue

        if re.match(r"^\d+[.)]\s+", stripped):
            item_text = re.sub(r"^\d+[.)]\s+", "", stripped)
            p = doc.add_paragraph(style="List Number")
            append_inline_markdown_runs(p, item_text)
            continue

        if stripped.startswith(">"):
            quote_text = stripped.lstrip("> ").strip()
            p = doc.add_paragraph()
            append_inline_markdown_runs(p, quote_text)
            for r in p.runs:
                r.italic = True
            continue

        p = doc.add_paragraph()
        append_inline_markdown_runs(p, line)

    flush_code_block()
    flush_table()

    docx_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(docx_path))
    return True


def render_inline_html(text: str) -> str:
    """Render inline Markdown formatting (images, links, bold, code) into escaped HTML."""
    token_re = re.compile(r'(!\[[^\]]*\]\([^)]+\)|\[[^\]]+\]\([^)]+\)|\*\*[^*]+\*\*|`[^`]+`)')
    out: list[str] = []
    pos = 0
    for m in token_re.finditer(text):
        if m.start() > pos:
            out.append(html.escape(text[pos : m.start()]))
        tok = m.group(0)
        if tok.startswith("!["):
            im = re.match(r'^!\[([^\]]*)\]\(([^)\s]+)(?:\s+"[^"]*")?\)$', tok)
            if im:
                alt, src = html.escape(im.group(1)), html.escape(im.group(2), quote=True)
                out.append(f'<a href="{src}" target="_blank"><img class="inline-img" src="{src}" alt="{alt}" loading="lazy"></a>')
            else:
                out.append(html.escape(tok))
        elif tok.startswith("["):
            lm = re.match(r'^\[([^\]]+)\]\(([^)\s]+)(?:\s+"[^"]*")?\)$', tok)
            if lm:
                label, href = html.escape(lm.group(1)), html.escape(lm.group(2), quote=True)
                out.append(f'<a href="{href}">{label}</a>')
            else:
                out.append(html.escape(tok))
        elif tok.startswith("**") and tok.endswith("**"):
            out.append(f"<strong>{html.escape(tok[2:-2])}</strong>")
        elif tok.startswith("`") and tok.endswith("`"):
            out.append(f"<code>{html.escape(tok[1:-1])}</code>")
        else:
            out.append(html.escape(tok))
        pos = m.end()
    if pos < len(text):
        out.append(html.escape(text[pos:]))
    return "".join(out)


def markdown_to_html_body(md_text: str) -> str:
    """Lightweight, zero-dependency Markdown to HTML converter for offline viewing."""
    lines = md_text.splitlines()
    html_parts: list[str] = []
    in_code = False
    code_buf: list[str] = []
    table_buf: list[str] = []
    list_mode: str | None = None

    def close_list() -> None:
        nonlocal list_mode
        if list_mode:
            html_parts.append(f"</{list_mode}>")
            list_mode = None

    def flush_code() -> None:
        nonlocal code_buf
        if code_buf:
            code_str = html.escape("\n".join(code_buf))
            html_parts.append(f"<pre><code>{code_str}</code></pre>")
            code_buf = []

    def flush_table() -> None:
        nonlocal table_buf
        if not table_buf:
            return
        rows: list[list[str]] = []
        for idx, raw in enumerate(table_buf):
            cells = [c.strip() for c in raw.strip().strip("|").split("|")]
            if idx == 1 and all(set(c) <= set("-: ") for c in cells if c):
                continue
            rows.append(cells)
        table_buf = []
        if not rows:
            return
        html_parts.append('<div class="table-wrap"><table><thead><tr>')
        for cell in rows[0]:
            html_parts.append(f"<th>{render_inline_html(cell)}</th>")
        html_parts.append("</tr></thead><tbody>")
        for r in rows[1:]:
            html_parts.append("<tr>")
            for c in r:
                html_parts.append(f"<td>{render_inline_html(c)}</td>")
            html_parts.append("</tr>")
        html_parts.append("</tbody></table></div>")

    for raw in lines:
        stripped = raw.strip()
        if stripped in {OFFLINE_ASSETS_START, OFFLINE_ASSETS_END}:
            continue
        if stripped.startswith("```"):
            close_list()
            flush_table()
            if in_code:
                flush_code()
                in_code = False
            else:
                in_code = True
            continue
        if in_code:
            code_buf.append(raw)
            continue
        if stripped.startswith("|") and "|" in stripped[1:]:
            close_list()
            table_buf.append(stripped)
            continue
        flush_table()

        if not stripped:
            close_list()
            continue
        if re.match(r"^[-*_]{3,}$", stripped):
            close_list()
            html_parts.append("<hr>")
            continue
        hm = re.match(r"^(#{1,6})\s+(.*)$", stripped)
        if hm:
            close_list()
            lvl = min(len(hm.group(1)), 4)
            html_parts.append(f"<h{lvl}>{render_inline_html(hm.group(2).strip())}</h{lvl}>")
            continue
        if re.match(r"^[-*+]\s+", stripped):
            if list_mode != "ul":
                close_list()
                html_parts.append("<ul>")
                list_mode = "ul"
            item = re.sub(r"^[-*+]\s+", "", stripped)
            html_parts.append(f"<li>{render_inline_html(item)}</li>")
            continue
        if re.match(r"^\d+[.)]\s+", stripped):
            if list_mode != "ol":
                close_list()
                html_parts.append("<ol>")
                list_mode = "ol"
            item = re.sub(r"^\d+[.)]\s+", "", stripped)
            html_parts.append(f"<li>{render_inline_html(item)}</li>")
            continue

        close_list()
        if stripped.startswith(">"):
            q = stripped.lstrip("> ").strip()
            html_parts.append(f"<blockquote>{render_inline_html(q)}</blockquote>")
            continue
        html_parts.append(f"<p>{render_inline_html(raw)}</p>")

    close_list()
    flush_code()
    flush_table()
    return "\n".join(html_parts)


OFFLINE_PAGE_CSS = """
:root { --bg: #f6f8fb; --card: #ffffff; --text: #1f2937; --muted: #6b7280; --accent: #2563eb; --border: #e5e7eb; }
* { box-sizing: border-box; }
body { margin: 0; font-family: "Microsoft YaHei", "Segoe UI", system-ui, sans-serif; background: var(--bg); color: var(--text); line-height: 1.7; }
.topbar { position: sticky; top: 0; z-index: 20; background: #fff; border-bottom: 1px solid var(--border); padding: 12px 24px; display: flex; flex-wrap: wrap; gap: 10px; align-items: center; justify-content: space-between; }
.btn { display: inline-block; padding: 6px 12px; border-radius: 6px; border: 1px solid var(--border); background: #fff; color: var(--text); text-decoration: none; font-size: 13px; cursor: pointer; }
.btn:hover { border-color: var(--accent); color: var(--accent); }
.btn-primary { background: var(--accent); color: #fff; border-color: var(--accent); }
.btn-primary:hover { color: #fff; opacity: 0.92; }
.container { max-width: 980px; margin: 24px auto; padding: 0 16px 48px; }
.article { background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 28px 34px; box-shadow: 0 2px 10px rgba(0,0,0,0.03); }
.article h1, .article h2, .article h3 { color: #111827; margin-top: 1.4em; }
.article h1 { margin-top: 0; border-bottom: 2px solid var(--border); padding-bottom: 10px; }
.article a { color: var(--accent); word-break: break-all; }
.article pre { background: #0f172a; color: #e2e8f0; padding: 14px; border-radius: 8px; overflow-x: auto; }
.article code { background: #f1f5f9; padding: 2px 6px; border-radius: 4px; font-family: Consolas, monospace; font-size: 0.92em; }
.article pre code { background: transparent; padding: 0; }
.article blockquote { border-left: 4px solid var(--accent); margin: 12px 0; padding: 6px 14px; background: #eff6ff; color: #1e3a8a; }
.table-wrap { overflow-x: auto; margin: 14px 0; }
table { border-collapse: collapse; width: 100%; font-size: 14px; }
th, td { border: 1px solid var(--border); padding: 8px 10px; text-align: left; }
th { background: #f8fafc; }
.inline-img { max-width: 100%; border-radius: 8px; border: 1px solid var(--border); margin: 10px 0; }
.media-section { margin-top: 28px; }
.media-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(300px, 1fr)); gap: 16px; margin-top: 14px; }
.media-card { background: var(--card); border: 1px solid var(--border); border-radius: 10px; padding: 14px; }
.media-badge { display: inline-block; font-size: 12px; padding: 2px 8px; border-radius: 999px; background: #eff6ff; color: #1d4ed8; margin-bottom: 6px; }
.media-card video, .media-card audio { width: 100%; margin-top: 8px; border-radius: 6px; }
.media-card img { width: 100%; max-height: 240px; object-fit: contain; border-radius: 6px; border: 1px solid var(--border); margin-top: 8px; }
.links-row { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 10px; }
"""


def generate_report_offline_html(
    md_path: Path,
    html_path: Path,
    title: str,
    current_folder: str,
    matched_assets: list[AssetGroup],
    docx_path: Path | None = None,
) -> None:
    """Create a standalone 100% offline HTML page for a Report or Note with inline media players."""
    raw_md = md_path.read_text(encoding="utf-8", errors="replace")
    # Render body without duplicating the appended markdown offline block when media cards are rendered below
    body_md = strip_offline_assets_block(raw_md) if matched_assets else raw_md
    body_html = markdown_to_html_body(body_md)

    portal_rel = html.escape(encode_md_url(relative_posix_path(current_folder, "00_离线浏览总入口.html")), quote=True)
    md_name = html.escape(encode_md_url(md_path.name), quote=True)

    action_buttons = [
        f'<a class="btn btn-primary" href="{portal_rel}">← 返回离线总入口</a>',
        f'<a class="btn" href="{md_name}">打开 Markdown (.md)</a>',
    ]
    if docx_path is not None and file_is_nonempty(docx_path):
        docx_name = html.escape(encode_md_url(docx_path.name), quote=True)
        action_buttons.append(f'<a class="btn" href="{docx_name}">打开 Word (.docx)</a>')

    media_cards_html = ""
    if matched_assets:
        cards: list[str] = []
        for grp in matched_assets:
            cat_cn = html.escape(CATEGORY_SHORT_CN.get(grp.category, grp.category))
            g_title = html.escape(grp.title)
            primary_rel = html.escape(encode_md_url(relative_posix_path(current_folder, grp.primary.relative_path)), quote=True)
            preview_html = ""
            if grp.category == "video":
                preview_html = f'<video controls preload="none" src="{primary_rel}"></video>'
            elif grp.category == "audio":
                preview_html = f'<audio controls preload="none" src="{primary_rel}"></audio>'
            elif grp.category == "infographic":
                preview_html = f'<a href="{primary_rel}" target="_blank"><img src="{primary_rel}" alt="{g_title}" loading="lazy"></a>'

            btns = []
            for rec in grp.records:
                r_rel = html.escape(encode_md_url(relative_posix_path(current_folder, rec.relative_path)), quote=True)
                fmt = html.escape(rec.file_format.upper())
                btns.append(f'<a class="btn" href="{r_rel}" target="_blank">打开 {fmt}</a>')

            cards.append(
                f"""<div class="media-card">
  <span class="media-badge">{cat_cn}</span>
  <div><strong>{g_title}</strong></div>
  {preview_html}
  <div class="links-row">{''.join(btns)}</div>
</div>"""
            )
        media_cards_html = f"""
<section class="media-section">
  <h2>📎 本报告关联的本地离线资源 ({len(matched_assets)})</h2>
  <div class="media-grid">
    {''.join(cards)}
  </div>
</section>"""

    full_html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{html.escape(title)} — NotebookLM 离线版</title>
  <style>{OFFLINE_PAGE_CSS}</style>
</head>
<body>
  <div class="topbar">
    <div><strong>{html.escape(title)}</strong></div>
    <div style="display:flex;gap:8px;flex-wrap:wrap;">{' '.join(action_buttons)}</div>
  </div>
  <div class="container">
    <article class="article">
      {body_html}
    </article>
    {media_cards_html}
  </div>
</body>
</html>
"""
    html_path.parent.mkdir(parents=True, exist_ok=True)
    html_path.write_text(full_html, encoding="utf-8")


def generate_notebook_offline_portal(
    nb_dir: Path,
    nb_title: str,
    nb_id: str,
    records: list[AuditRecord],
    rewrite_events_count: int,
) -> Path:
    """Create master 00_离线浏览总入口.html at the notebook root with live search & filters."""
    available = [
        r
        for r in records
        if r.status in {"downloaded", "skipped_existing", "generated"} and r.relative_path
    ]

    # Group by (category, artifact_id or relative_path)
    grouped: dict[tuple[str, str], list[AuditRecord]] = {}
    for rec in available:
        key_id = rec.artifact_id or rec.relative_path
        grouped.setdefault((rec.category, key_id), []).append(rec)

    cat_counts: Counter[str] = Counter()
    cards_html: list[str] = []

    ordered_items = sorted(
        grouped.items(),
        key=lambda kv: (
            list(FOLDER_MAP.keys()).index(kv[0][0]) if kv[0][0] in FOLDER_MAP else 99,
            kv[1][0].title,
        ),
    )

    for (cat, _aid), recs in ordered_items:
        cat_counts[cat] += 1
        title = recs[0].title
        cat_cn = CATEGORY_SHORT_CN.get(cat, cat)

        # Preferred display link order inside portal: html > pptx > mp4 > png > m4a > pdf > docx > md > csv > json
        portal_order = {"html": 0, "pptx": 1, "mp4": 2, "png": 3, "m4a": 4, "pdf": 5, "docx": 6, "md": 7, "csv": 8, "json": 9}
        recs_sorted = sorted(recs, key=lambda x: (portal_order.get(x.file_format.lower(), 99), x.relative_path))

        primary = recs_sorted[0]
        p_rel = html.escape(encode_md_url(primary.relative_path), quote=True)

        preview = ""
        if cat == "infographic" and primary.file_format.lower() == "png":
            preview = f'<a href="{p_rel}" target="_blank"><img src="{p_rel}" alt="{html.escape(title)}" loading="lazy"></a>'
        elif cat == "video" and primary.file_format.lower() == "mp4":
            preview = f'<video controls preload="none" src="{p_rel}"></video>'
        elif cat == "audio" and primary.file_format.lower() == "m4a":
            preview = f'<audio controls preload="none" src="{p_rel}"></audio>'

        btns: list[str] = []
        for idx, rec in enumerate(recs_sorted):
            r_rel = html.escape(encode_md_url(rec.relative_path), quote=True)
            fmt_label = rec.file_format.upper()
            if rec.file_format.lower() == "html":
                fmt_label = "离线网页版 (推荐)"
            cls = "btn btn-primary" if idx == 0 else "btn"
            btns.append(f'<a class="{cls}" href="{r_rel}" target="_blank">{html.escape(fmt_label)}</a>')

        search_blob = html.escape(f"{title} {cat} {cat_cn}".lower(), quote=True)
        cards_html.append(
            f"""<div class="card item-card" data-cat="{html.escape(cat, quote=True)}" data-search="{search_blob}">
  <span class="badge">{html.escape(cat_cn)}</span>
  <div class="card-title">{html.escape(title)}</div>
  {preview}
  <div class="links-row">{''.join(btns)}</div>
</div>"""
        )

    filter_buttons = ['<button class="filter-btn active" data-filter="all">全部 (%d)</button>' % len(ordered_items)]
    for cat in FOLDER_MAP:
        if cat_counts.get(cat, 0) > 0:
            label = html.escape(CATEGORY_SHORT_CN.get(cat, cat))
            filter_buttons.append(
                f'<button class="filter-btn" data-filter="{html.escape(cat, quote=True)}">{label} ({cat_counts[cat]})</button>'
            )

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    portal_html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{html.escape(nb_title)} — NotebookLM 离线总入口</title>
  <style>
    :root {{ --bg: #f3f6fb; --card: #fff; --text: #111827; --muted: #6b7280; --accent: #2563eb; --border: #e5e7eb; }}
    * {{ box-sizing: border-box; }}
    body {{ margin: 0; font-family: "Microsoft YaHei", "Segoe UI", system-ui, sans-serif; background: var(--bg); color: var(--text); }}
    header {{ background: #fff; border-bottom: 1px solid var(--border); padding: 20px 28px; }}
    header h1 {{ margin: 0 0 6px; font-size: 22px; }}
    .meta {{ color: var(--muted); font-size: 13px; display: flex; flex-wrap: wrap; gap: 16px; }}
    .toolbar {{ max-width: 1280px; margin: 18px auto 0; padding: 0 20px; display: flex; flex-direction: column; gap: 12px; }}
    .search-box {{ width: 100%; padding: 10px 14px; font-size: 15px; border: 1px solid var(--border); border-radius: 8px; background: #fff; }}
    .filters {{ display: flex; flex-wrap: wrap; gap: 8px; }}
    .filter-btn {{ padding: 6px 12px; border: 1px solid var(--border); border-radius: 999px; background: #fff; cursor: pointer; font-size: 13px; }}
    .filter-btn.active {{ background: var(--accent); color: #fff; border-color: var(--accent); }}
    .grid {{ max-width: 1280px; margin: 18px auto 48px; padding: 0 20px; display: grid; grid-template-columns: repeat(auto-fill, minmax(310px, 1fr)); gap: 14px; }}
    .card {{ background: var(--card); border: 1px solid var(--border); border-radius: 10px; padding: 14px 16px; display: flex; flex-direction: column; justify-content: space-between; }}
    .badge {{ align-self: flex-start; font-size: 12px; padding: 2px 8px; border-radius: 999px; background: #eff6ff; color: #1d4ed8; margin-bottom: 8px; }}
    .card-title {{ font-weight: 600; font-size: 15px; word-break: break-word; }}
    .card img {{ width: 100%; max-height: 180px; object-fit: contain; border-radius: 6px; border: 1px solid var(--border); margin-top: 10px; }}
    .card video, .card audio {{ width: 100%; margin-top: 10px; border-radius: 6px; }}
    .links-row {{ display: flex; flex-wrap: wrap; gap: 6px; margin-top: 12px; }}
    .btn {{ display: inline-block; padding: 5px 10px; border-radius: 6px; border: 1px solid var(--border); background: #fff; color: var(--text); text-decoration: none; font-size: 12px; }}
    .btn:hover {{ border-color: var(--accent); color: var(--accent); }}
    .btn-primary {{ background: var(--accent); color: #fff; border-color: var(--accent); }}
    .btn-primary:hover {{ color: #fff; opacity: 0.92; }}
  </style>
</head>
<body>
  <header>
    <h1>{html.escape(nb_title)} — 完全离线浏览总入口</h1>
    <div class="meta">
      <span>笔记本 ID: {html.escape(nb_id)}</span>
      <span>共收录资产: {len(ordered_items)} 项</span>
      <span>已转换内嵌本地链接: {rewrite_events_count} 处</span>
      <span>更新时间: {now_str}</span>
      <a href="./{html.escape(encode_md_url('00_下载结果报告.csv'), quote=True)}">打开下载审计报表 (.csv)</a>
    </div>
  </header>
  <div class="toolbar">
    <input id="searchInput" class="search-box" type="search" placeholder="输入关键词实时搜索 Report、视频、PPT、图解、闪卡、测验...">
    <div class="filters" id="filterBar">
      {' '.join(filter_buttons)}
    </div>
  </div>
  <main class="grid" id="cardsGrid">
    {''.join(cards_html)}
  </main>
  <script>
    (function () {{
      var activeCat = "all";
      var input = document.getElementById("searchInput");
      var buttons = document.querySelectorAll(".filter-btn");
      var cards = document.querySelectorAll(".item-card");

      function applyFilter() {{
        var q = (input.value || "").trim().toLowerCase();
        for (var i = 0; i < cards.length; i++) {{
          var c = cards[i];
          var catMatch = activeCat === "all" || c.getAttribute("data-cat") === activeCat;
          var textMatch = !q || (c.getAttribute("data-search") || "").indexOf(q) !== -1;
          c.style.display = (catMatch && textMatch) ? "" : "none";
        }}
      }}

      for (var j = 0; j < buttons.length; j++) {{
        buttons[j].addEventListener("click", function () {{
          for (var k = 0; k < buttons.length; k++) buttons[k].classList.remove("active");
          this.classList.add("active");
          activeCat = this.getAttribute("data-filter");
          applyFilter();
        }});
      }}
      input.addEventListener("input", applyFilter);
    }})();
  </script>
</body>
</html>
"""
    portal_path = nb_dir / "00_离线浏览总入口.html"
    portal_path.write_text(portal_html, encoding="utf-8")
    return portal_path


def export_flashcards_csv(json_path: Path, csv_path: Path) -> bool:
    """Parse NotebookLM flashcard JSON into an Excel/Anki-friendly utf-8-sig CSV."""
    try:
        payload = json.loads(json_path.read_text(encoding="utf-8"))
    except Exception:
        return False

    cards: list[Any] = []
    if isinstance(payload, list):
        cards = payload
    elif isinstance(payload, dict):
        for key in ("cards", "flashcards", "items", "data"):
            val = payload.get(key)
            if isinstance(val, list):
                cards = val
                break

    rows: list[tuple[str, str]] = []
    for card in cards:
        if not isinstance(card, dict):
            continue
        front = (
            card.get("front")
            or card.get("question")
            or card.get("q")
            or card.get("term")
            or card.get("prompt")
            or ""
        )
        back = (
            card.get("back")
            or card.get("answer")
            or card.get("a")
            or card.get("definition")
            or card.get("explanation")
            or ""
        )
        if str(front).strip() or str(back).strip():
            rows.append((str(front).strip(), str(back).strip()))

    if not rows:
        return False

    csv_path.parent.mkdir(parents=True, exist_ok=True)
    with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["Front_问题", "Back_答案"])
        writer.writerows(rows)
    return True


async def export_sources(client: Any, notebook_id: str, nb_dir: Path, dry_run: bool) -> list[AuditRecord]:
    """Fetch and write sources catalog for the notebook."""
    records: list[AuditRecord] = []
    try:
        sources = (await client.sources.list(notebook_id)) or []
    except Exception as exc:
        records.append(
            AuditRecord(
                category="sources",
                title="sources_catalog",
                artifact_id="",
                file_format="json/md",
                status="failed",
                relative_path="",
                error=str(exc),
            )
        )
        return records

    if dry_run:
        records.append(
            AuditRecord(
                category="sources",
                title=f"来源清单 ({len(sources)} 个)",
                artifact_id="catalog",
                file_format="json+md",
                status="dry_run",
                relative_path="00_Sources/sources_catalog.md",
            )
        )
        return records

    src_dir = nb_dir / FOLDER_MAP["sources"]
    src_dir.mkdir(parents=True, exist_ok=True)
    json_path = src_dir / "sources_catalog.json"
    md_path = src_dir / "sources_catalog.md"
    write_json(json_path, sources)

    lines = [f"# 来源目录清单 (共 {len(sources)} 项)", ""]
    for idx, src in enumerate(sources, start=1):
        s_id = getattr(src, "id", "") or ""
        s_title = getattr(src, "title", None) or getattr(src, "name", None) or f"Source {idx}"
        s_url = getattr(src, "url", None) or getattr(src, "source_url", None) or ""
        s_kind = enum_or_str(getattr(src, "kind", None) or getattr(src, "type", None))
        lines.append(f"## {idx}. {s_title}")
        lines.append(f"- ID: `{s_id}`")
        if s_kind:
            lines.append(f"- 类型: `{s_kind}`")
        if s_url:
            lines.append(f"- 链接: {s_url}")
        lines.append("")

    md_path.write_text("\n".join(lines), encoding="utf-8")
    records.append(
        AuditRecord(
            category="sources",
            title=f"来源目录 ({len(sources)} 项)",
            artifact_id="catalog",
            file_format="md",
            status="downloaded",
            relative_path=f"{FOLDER_MAP['sources']}/sources_catalog.md",
        )
    )
    records.append(
        AuditRecord(
            category="sources",
            title=f"来源目录 ({len(sources)} 项)",
            artifact_id="catalog",
            file_format="json",
            status="downloaded",
            relative_path=f"{FOLDER_MAP['sources']}/sources_catalog.json",
        )
    )
    return records


async def export_notes(
    client: Any,
    notebook_id: str,
    nb_dir: Path,
    dry_run: bool,
    force: bool,
) -> tuple[list[AuditRecord], list[tuple[str, str, str, Path]]]:
    """Fetch and save Studio Notes as Markdown; post-processing handles rewriting/docx/html."""
    records: list[AuditRecord] = []
    md_items: list[tuple[str, str, str, Path]] = []
    if not hasattr(client, "notes") or not hasattr(client.notes, "list"):
        return records, md_items

    try:
        notes = (await client.notes.list(notebook_id)) or []
    except Exception as exc:
        records.append(
            AuditRecord(
                category="notes",
                title="notes_list",
                artifact_id="",
                file_format="md",
                status="failed",
                relative_path="",
                error=str(exc),
            )
        )
        return records, md_items

    notes_dir = nb_dir / FOLDER_MAP["notes"]
    for idx, note in enumerate(notes, start=1):
        n_id = str(getattr(note, "id", "") or f"note{idx}")
        n_title = getattr(note, "title", None) or f"Note_{idx}"
        n_content = (
            getattr(note, "content", None)
            or getattr(note, "text", None)
            or getattr(note, "body", None)
            or ""
        )
        stem = build_unique_stem(n_title, n_id, fallback=f"Note_{idx}")
        md_path = notes_dir / f"{stem}.md"
        rel_md = f"{FOLDER_MAP['notes']}/{md_path.name}"

        if dry_run:
            records.append(AuditRecord("notes", n_title, n_id, "md", "dry_run", rel_md))
            continue

        notes_dir.mkdir(parents=True, exist_ok=True)
        if file_is_nonempty(md_path) and not force:
            status = "skipped_existing"
        else:
            body = f"# {n_title}\n\n{n_content}".strip() + "\n"
            md_path.write_text(body, encoding="utf-8")
            status = "downloaded"

        records.append(AuditRecord("notes", n_title, n_id, "md", status, rel_md))
        md_items.append(("notes", n_title, n_id, md_path))

    return records, md_items


async def download_single_job(
    sem: asyncio.Semaphore,
    category: str,
    title: str,
    artifact_id: str,
    file_format: str,
    target_path: Path,
    rel_path: str,
    force: bool,
    retries: int,
    coro_factory: Callable[[Path], Coroutine[Any, Any, Any]],
) -> AuditRecord:
    """Download an artifact atomically via a .part temp file with semaphore, jitter, and retries."""
    if file_is_nonempty(target_path) and not force:
        return AuditRecord(category, title, artifact_id, file_format, "skipped_existing", rel_path)

    part_path = target_path.with_name(f"{target_path.name}.part")

    async def _attempt() -> Any:
        part_path.unlink(missing_ok=True)
        return await coro_factory(part_path)

    async with sem:
        await asyncio.sleep(random.uniform(0.2, 0.6))
        target_path.parent.mkdir(parents=True, exist_ok=True)
        try:
            await retry_async(f"{category}:{title} ({file_format})", _attempt, max_retries=retries)
            if not file_is_nonempty(part_path):
                part_path.unlink(missing_ok=True)
                return AuditRecord(
                    category,
                    title,
                    artifact_id,
                    file_format,
                    "failed",
                    rel_path,
                    "下载完成但文件为空或未生成",
                )
            os.replace(part_path, target_path)
            print(f"  [完成] [{category}] {title} -> {rel_path}")
            return AuditRecord(category, title, artifact_id, file_format, "downloaded", rel_path)
        except Exception as exc:
            part_path.unlink(missing_ok=True)
            print(f"  [失败] [{category}] {title} ({file_format}): {exc}")
            return AuditRecord(category, title, artifact_id, file_format, "failed", rel_path, str(exc))
        except BaseException:
            part_path.unlink(missing_ok=True)
            raise


def schedule_artifact_jobs(
    client: Any,
    nb_id: str,
    nb_dir: Path,
    artifacts: list[Any],
    args: argparse.Namespace,
    target_types: set[str],
    sem: asyncio.Semaphore,
    all_records: list[AuditRecord],
    md_doc_items: list[tuple[str, str, str, Path]],
) -> tuple[list[Coroutine[Any, Any, AuditRecord]], list[tuple[str, str, Path]], set[str]]:
    """Build async download tasks and post-processing queues for all eligible artifacts."""
    tasks: list[Coroutine[Any, Any, AuditRecord]] = []
    post_flashcard_json_to_csv: list[tuple[str, str, Path]] = []
    seen_mindmap_ids: set[str] = set()

    for idx, art in enumerate(artifacts, start=1):
        category = normalize_artifact_kind(art)
        if category not in target_types:
            continue

        art_id = str(getattr(art, "id", "") or f"art{idx}")
        title = getattr(art, "title", None) or f"{category}_{idx}"
        ready, status_label = is_artifact_ready(art)
        if not ready:
            all_records.append(
                AuditRecord(
                    category=category,
                    title=title,
                    artifact_id=art_id,
                    file_format="",
                    status="incomplete",
                    relative_path="",
                    error=f"资产状态未完成: {status_label}",
                )
            )
            continue

        folder = FOLDER_MAP.get(category, "98_Other")
        stem = build_unique_stem(title, art_id, fallback=category)

        if category == "mindmap":
            seen_mindmap_ids.add(art_id)

        if args.dry_run:
            all_records.append(
                AuditRecord(category, title, art_id, "auto", "dry_run", f"{folder}/{stem}.*")
            )
            continue

        def add_job(fmt: str, filename: str, factory: Callable[[Path], Coroutine[Any, Any, Any]]) -> Path:
            dest = nb_dir / folder / filename
            rel = f"{folder}/{filename}"
            tasks.append(
                download_single_job(
                    sem=sem,
                    category=category,
                    title=title,
                    artifact_id=art_id,
                    file_format=fmt,
                    target_path=dest,
                    rel_path=rel,
                    force=args.force,
                    retries=args.retries,
                    coro_factory=factory,
                )
            )
            return dest

        if category == "report":
            md_dest = add_job(
                "md",
                f"{stem}.md",
                lambda p, a_id=art_id: client.artifacts.download_report(nb_id, str(p), artifact_id=a_id),
            )
            md_doc_items.append((category, title, art_id, md_dest))

        elif category == "slides":
            if args.slide_format in ("pptx", "both"):
                add_job(
                    "pptx",
                    f"{stem}.pptx",
                    lambda p, a_id=art_id: client.artifacts.download_slide_deck(
                        nb_id, str(p), artifact_id=a_id, output_format="pptx"
                    ),
                )
            if args.slide_format in ("pdf", "both"):
                add_job(
                    "pdf",
                    f"{stem}.pdf",
                    lambda p, a_id=art_id: client.artifacts.download_slide_deck(
                        nb_id, str(p), artifact_id=a_id, output_format="pdf"
                    ),
                )

        elif category == "video":
            raw_kind = enum_or_str(getattr(art, "kind", None) or getattr(art, "type", None))
            use_cinematic = "CINEMATIC" in raw_kind and hasattr(client.artifacts, "download_cinematic_video")
            if use_cinematic:
                add_job(
                    "mp4",
                    f"{stem}.mp4",
                    lambda p, a_id=art_id: client.artifacts.download_cinematic_video(
                        nb_id, str(p), artifact_id=a_id
                    ),
                )
            else:
                add_job(
                    "mp4",
                    f"{stem}.mp4",
                    lambda p, a_id=art_id: client.artifacts.download_video(
                        nb_id, str(p), artifact_id=a_id
                    ),
                )

        elif category == "audio":
            add_job(
                "m4a",
                f"{stem}.m4a",
                lambda p, a_id=art_id: client.artifacts.download_audio(nb_id, str(p), artifact_id=a_id),
            )

        elif category == "infographic":
            add_job(
                "png",
                f"{stem}.png",
                lambda p, a_id=art_id: client.artifacts.download_infographic(
                    nb_id, str(p), artifact_id=a_id
                ),
            )

        elif category == "mindmap":
            add_job(
                "json",
                f"{stem}.json",
                lambda p, a_id=art_id: client.artifacts.download_mind_map(
                    nb_id, str(p), artifact_id=a_id
                ),
            )

        elif category == "quiz":
            add_job(
                "md",
                f"{stem}.md",
                lambda p, a_id=art_id: client.artifacts.download_quiz(
                    nb_id, str(p), artifact_id=a_id, output_format="markdown"
                ),
            )
            add_job(
                "json",
                f"{stem}.json",
                lambda p, a_id=art_id: client.artifacts.download_quiz(
                    nb_id, str(p), artifact_id=a_id, output_format="json"
                ),
            )

        elif category == "flashcards":
            add_job(
                "md",
                f"{stem}.md",
                lambda p, a_id=art_id: client.artifacts.download_flashcards(
                    nb_id, str(p), artifact_id=a_id, output_format="markdown"
                ),
            )
            json_dest = add_job(
                "json",
                f"{stem}.json",
                lambda p, a_id=art_id: client.artifacts.download_flashcards(
                    nb_id, str(p), artifact_id=a_id, output_format="json"
                ),
            )
            post_flashcard_json_to_csv.append((title, art_id, json_dest))

        elif category == "table":
            add_job(
                "csv",
                f"{stem}.csv",
                lambda p, a_id=art_id: client.artifacts.download_data_table(
                    nb_id, str(p), artifact_id=a_id
                ),
            )

    return tasks, post_flashcard_json_to_csv, seen_mindmap_ids


def run_offline_postprocessing(
    nb_dir: Path,
    nb_title: str,
    nb_id: str,
    args: argparse.Namespace,
    docx_available: bool,
    all_records: list[AuditRecord],
    md_doc_items: list[tuple[str, str, str, Path]],
    post_flashcard_json_to_csv: list[tuple[str, str, Path]],
) -> int:
    """Run CSV conversion, local link rewriting, DOCX/HTML generation, and audit output."""
    # Step 1: Post-process Flashcards JSON -> Excel/Anki utf-8-sig CSV first so CSV is indexed
    for title, art_id, json_path in post_flashcard_json_to_csv:
        if not file_is_nonempty(json_path):
            continue
        csv_path = json_path.with_suffix(".csv")
        rel_csv = f"{FOLDER_MAP['flashcards']}/{csv_path.name}"
        if file_is_nonempty(csv_path) and not args.force:
            all_records.append(AuditRecord("flashcards", title, art_id, "csv", "skipped_existing", rel_csv))
            continue
        try:
            if export_flashcards_csv(json_path, csv_path):
                all_records.append(AuditRecord("flashcards", title, art_id, "csv", "generated", rel_csv))
        except Exception as exc:
            all_records.append(AuditRecord("flashcards", title, art_id, "csv", "failed", rel_csv, str(exc)))

    # Step 2: Build complete local asset index across all downloaded formats
    asset_index = build_local_asset_index(all_records)
    raw_md_dir = nb_dir / "99_Raw_Metadata" / "raw_markdown"
    matched_map: dict[Path, list[AssetGroup]] = {}
    rewrite_log_entries: list[dict[str, Any]] = []
    rewrite_events_total = 0

    # Step 3: Preserve raw Markdown backups & rewrite embedded links -> local relative paths
    for cat, title, item_id, md_path in md_doc_items:
        if not file_is_nonempty(md_path):
            continue
        raw_backup_path = raw_md_dir / f"{cat}_{md_path.name}"
        if args.force or not file_is_nonempty(raw_backup_path):
            raw_backup_path.parent.mkdir(parents=True, exist_ok=True)
            raw_disk = md_path.read_text(encoding="utf-8", errors="replace")
            raw_backup_path.write_text(strip_offline_assets_block(raw_disk), encoding="utf-8")

        if args.rewrite_links:
            raw_source = raw_backup_path.read_text(encoding="utf-8", errors="replace")
            rewritten_md, matched_assets, events = rewrite_markdown_links_to_local(
                raw_source,
                current_folder=FOLDER_MAP[cat],
                asset_index=asset_index,
            )
            md_path.write_text(rewritten_md, encoding="utf-8")
            matched_map[md_path] = matched_assets
            if events:
                rewrite_events_total += len(events)
                rewrite_log_entries.append(
                    {
                        "category": cat,
                        "title": title,
                        "artifact_id": item_id,
                        "markdown_path": f"{FOLDER_MAP[cat]}/{md_path.name}",
                        "rewrites": events,
                    }
                )
        else:
            matched_map[md_path] = []

    if args.rewrite_links:
        write_json(nb_dir / "99_Raw_Metadata" / "link_rewrite_log.json", rewrite_log_entries)
        if rewrite_events_total > 0:
            print(f"  [离线化] 已自动转换 {rewrite_events_total} 处内嵌链接/资源引用为本地相对路径")

    # Step 4: Convert rewritten Reports & Notes Markdown -> Word (.docx) with clickable links
    docx_paths_by_md: dict[Path, Path] = {}
    if args.convert_docx and docx_available:
        for cat, title, item_id, md_path in md_doc_items:
            if not file_is_nonempty(md_path):
                continue
            docx_path = md_path.with_suffix(".docx")
            rel_docx = f"{FOLDER_MAP[cat]}/{docx_path.name}"
            if file_is_nonempty(docx_path) and not args.force and not args.rewrite_links:
                all_records.append(AuditRecord(cat, title, item_id, "docx", "skipped_existing", rel_docx))
                docx_paths_by_md[md_path] = docx_path
                continue
            try:
                if convert_markdown_to_docx(md_path, docx_path):
                    all_records.append(AuditRecord(cat, title, item_id, "docx", "generated", rel_docx))
                    docx_paths_by_md[md_path] = docx_path
            except Exception as exc:
                all_records.append(AuditRecord(cat, title, item_id, "docx", "failed", rel_docx, str(exc)))

    # Step 5: Generate standalone offline .html per Report/Note + master 00_离线浏览总入口.html
    if args.offline_html:
        for cat, title, item_id, md_path in md_doc_items:
            if not file_is_nonempty(md_path):
                continue
            html_path = md_path.with_suffix(".html")
            rel_html = f"{FOLDER_MAP[cat]}/{html_path.name}"
            try:
                generate_report_offline_html(
                    md_path=md_path,
                    html_path=html_path,
                    title=title,
                    current_folder=FOLDER_MAP[cat],
                    matched_assets=matched_map.get(md_path, []),
                    docx_path=docx_paths_by_md.get(md_path),
                )
                all_records.append(AuditRecord(cat, title, item_id, "html", "generated", rel_html))
            except Exception as exc:
                all_records.append(AuditRecord(cat, title, item_id, "html", "failed", rel_html, str(exc)))

        generate_notebook_offline_portal(
            nb_dir=nb_dir,
            nb_title=nb_title,
            nb_id=nb_id,
            records=all_records,
            rewrite_events_count=rewrite_events_total,
        )
        print("  [离线入口] 已生成 00_离线浏览总入口.html（双击即可离线查看全部报告/视频/PPT/图解/闪卡）")

    # Step 6: Write audit CSV, Markdown catalog, and manifest JSON
    write_audit_outputs(nb_dir, nb_title, nb_id, all_records, has_offline_portal=args.offline_html)
    return rewrite_events_total


async def process_notebook(
    client: Any,
    notebook: Any,
    args: argparse.Namespace,
    target_types: set[str],
    docx_available: bool,
) -> dict[str, int]:
    """Scan, download, rewrite links, convert Word/HTML, and audit one notebook."""
    nb_id = str(getattr(notebook, "id", ""))
    nb_title = getattr(notebook, "title", None) or nb_id
    nb_folder_name = build_unique_stem(nb_title, nb_id, fallback="Notebook")
    nb_dir = Path(args.output) / nb_folder_name

    print("\n" + "=" * 72)
    print(f"笔记本: {nb_title}")
    print(f"ID    : {nb_id}")
    print(f"输出  : {nb_dir.resolve()}")
    print("=" * 72)

    all_records: list[AuditRecord] = []
    md_doc_items: list[tuple[str, str, str, Path]] = []

    if "sources" in target_types:
        all_records.extend(await export_sources(client, nb_id, nb_dir, args.dry_run))

    if "notes" in target_types:
        note_records, note_md_items = await export_notes(
            client,
            nb_id,
            nb_dir,
            dry_run=args.dry_run,
            force=args.force,
        )
        all_records.extend(note_records)
        md_doc_items.extend(note_md_items)

    artifacts = (
        await retry_async(
            f"artifacts.list:{nb_id}",
            lambda: client.artifacts.list(nb_id),
            max_retries=args.retries,
        )
    ) or []

    note_mind_maps: list[Any] = []
    if "mindmap" in target_types and hasattr(client, "notes") and hasattr(client.notes, "list_mind_maps"):
        try:
            note_mind_maps = (await client.notes.list_mind_maps(nb_id)) or []
        except Exception:
            note_mind_maps = []

    if not args.dry_run:
        raw_dir = nb_dir / "99_Raw_Metadata"
        write_json(raw_dir / "artifacts_raw.json", artifacts)
        if note_mind_maps:
            write_json(raw_dir / "note_mind_maps_raw.json", note_mind_maps)

    kind_counts = Counter(normalize_artifact_kind(a) for a in artifacts)
    print("Studio 资产扫描统计:")
    for k, cnt in sorted(kind_counts.items()):
        print(f"  - {k:14s}: {cnt} 个")
    if note_mind_maps:
        print(f"  - {'mindmap(note)':14s}: {len(note_mind_maps)} 个")

    sem = asyncio.Semaphore(max(1, args.concurrency))
    tasks, post_flashcard_json_to_csv, seen_mindmap_ids = schedule_artifact_jobs(
        client=client,
        nb_id=nb_id,
        nb_dir=nb_dir,
        artifacts=artifacts,
        args=args,
        target_types=target_types,
        sem=sem,
        all_records=all_records,
        md_doc_items=md_doc_items,
    )

    if tasks:
        print(f"\n开始并发下载 {len(tasks)} 个任务 (并发数: {args.concurrency})...")
        task_results = await asyncio.gather(*tasks)
        all_records.extend(task_results)

    if "mindmap" in target_types and note_mind_maps:
        mm_dir = nb_dir / FOLDER_MAP["mindmap"]
        for idx, mm in enumerate(note_mind_maps, start=1):
            mm_id = str(getattr(mm, "id", "") or f"notemm{idx}")
            if mm_id in seen_mindmap_ids:
                continue
            mm_title = getattr(mm, "title", None) or f"MindMap_{idx}"
            stem = build_unique_stem(mm_title, mm_id, fallback="MindMap")
            mm_path = mm_dir / f"{stem}.json"
            rel_mm = f"{FOLDER_MAP['mindmap']}/{mm_path.name}"
            if args.dry_run:
                all_records.append(AuditRecord("mindmap", mm_title, mm_id, "json", "dry_run", rel_mm))
                continue
            if file_is_nonempty(mm_path) and not args.force:
                all_records.append(AuditRecord("mindmap", mm_title, mm_id, "json", "skipped_existing", rel_mm))
                continue
            try:
                if hasattr(client.artifacts, "download_mind_map"):
                    try:
                        await retry_async(
                            f"mindmap:{mm_title}",
                            lambda p=mm_path, m_id=mm_id: client.artifacts.download_mind_map(
                                nb_id, str(p), artifact_id=m_id
                            ),
                            max_retries=args.retries,
                        )
                    except Exception as dl_exc:
                        print(f"  [提示] 思维导图 [{mm_title}] API 下载失败 ({dl_exc})，已回退保存原始 JSON 快照")
                        write_json(mm_path, mm)
                else:
                    write_json(mm_path, mm)
                all_records.append(AuditRecord("mindmap", mm_title, mm_id, "json", "downloaded", rel_mm))
            except Exception as exc:
                all_records.append(AuditRecord("mindmap", mm_title, mm_id, "json", "failed", rel_mm, str(exc)))

    rewrite_events_total = 0
    if not args.dry_run:
        rewrite_events_total = run_offline_postprocessing(
            nb_dir=nb_dir,
            nb_title=nb_title,
            nb_id=nb_id,
            args=args,
            docx_available=docx_available,
            all_records=all_records,
            md_doc_items=md_doc_items,
            post_flashcard_json_to_csv=post_flashcard_json_to_csv,
        )

    tally = Counter(r.status for r in all_records)
    print("\n" + "-" * 50)
    print(f"笔记本 [{nb_title}] 汇总:")
    print(f"  成功下载   : {tally.get('downloaded', 0)}")
    print(f"  本地转换   : {tally.get('generated', 0)}")
    print(f"  跳过已有   : {tally.get('skipped_existing', 0)}")
    print(f"  转换内嵌链接: {rewrite_events_total}")
    print(f"  未完成     : {tally.get('incomplete', 0)}")
    print(f"  失败       : {tally.get('failed', 0)}")
    if args.dry_run:
        print(f"  预计任务   : {tally.get('dry_run', 0)}")
    print("-" * 50)
    return dict(tally)


def write_audit_outputs(
    nb_dir: Path,
    nb_title: str,
    nb_id: str,
    records: list[AuditRecord],
    has_offline_portal: bool = True,
) -> None:
    """Write 00_下载结果报告.csv, 00_总目录清单.md, and 99_Raw_Metadata/download_manifest.json."""
    nb_dir.mkdir(parents=True, exist_ok=True)
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    csv_path = nb_dir / "00_下载结果报告.csv"
    with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["Category", "Title", "ArtifactID", "Format", "Status", "RelativePath", "Error"])
        for rec in records:
            writer.writerow(
                [
                    rec.category,
                    rec.title,
                    rec.artifact_id,
                    rec.file_format,
                    rec.status,
                    rec.relative_path,
                    rec.error,
                ]
            )

    manifest_path = nb_dir / "99_Raw_Metadata" / "download_manifest.json"
    write_json(
        manifest_path,
        {
            "notebook_id": nb_id,
            "notebook_title": nb_title,
            "generated_at": now_str,
            "records": [asdict(r) for r in records],
        },
    )

    md_lines = [
        f"# {nb_title} — 备份总目录清单",
        "",
        f"- 笔记本 ID: `{nb_id}`",
        f"- 生成时间: {now_str}",
        "- 审计报表: [00_下载结果报告.csv](./00_下载结果报告.csv)",
    ]
    if has_offline_portal:
        md_lines.append("- 离线总入口: [00_离线浏览总入口.html](./00_离线浏览总入口.html)")
    md_lines.append("")

    grouped: dict[str, list[AuditRecord]] = {}
    for rec in records:
        grouped.setdefault(rec.category, []).append(rec)

    ordered_cats = list(FOLDER_MAP.keys()) + [k for k in grouped if k not in FOLDER_MAP]
    for cat in ordered_cats:
        items = grouped.get(cat)
        if not items:
            continue
        label = CATEGORY_LABELS.get(cat, cat)
        md_lines.append(f"## {label} ({len(items)})")
        md_lines.append("")
        for item in items:
            if item.relative_path and item.status in {"downloaded", "skipped_existing", "generated"}:
                safe_rel = encode_md_url(item.relative_path)
                md_lines.append(f"- [{item.title} ({item.file_format})](./{safe_rel}) — `{item.status}`")
            else:
                err_info = f" | {item.error}" if item.error else ""
                md_lines.append(f"- {item.title} (`{item.file_format}`) — `{item.status}`{err_info}")
        md_lines.append("")

    (nb_dir / "00_总目录清单.md").write_text("\n".join(md_lines), encoding="utf-8")


def parse_types_filter(raw_types: str | None) -> set[str]:
    """Parse --types comma-separated string into canonical target categories."""
    if not raw_types:
        return set(ALL_TARGET_TYPES)
    selected: set[str] = set()
    for token in raw_types.split(","):
        key = token.strip().lower()
        if not key:
            continue
        if key not in TYPE_ALIASES:
            valid = ", ".join(sorted(ALL_TARGET_TYPES))
            raise ValueError(f"未知类型 '{token}'，可选类型: {valid}")
        selected.add(TYPE_ALIASES[key])
    return selected or set(ALL_TARGET_TYPES)


def build_arg_parser() -> argparse.ArgumentParser:
    """Create CLI argument parser."""
    parser = argparse.ArgumentParser(
        description="Windows 专用 NotebookLM 批量下载与完全离线化工具（基于 notebooklm-py）"
    )
    parser.add_argument("--list", action="store_true", help="列出账号下所有笔记本 ID 和名称")
    parser.add_argument(
        "--notebook",
        action="append",
        dest="notebooks",
        default=[],
        help="指定要下载的笔记本 ID（可多次传入）",
    )
    parser.add_argument("--all", action="store_true", help="批量下载账号下全部笔记本")
    parser.add_argument(
        "--output",
        default="./NotebookLM_Downloads",
        help="本地保存根目录（默认: ./NotebookLM_Downloads）",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="仅扫描统计各类文件数量，不实际下载",
    )
    parser.add_argument(
        "--concurrency",
        type=int,
        default=3,
        help="并发下载数（默认: 3，建议 2-4 以防 Google 限流）",
    )
    parser.add_argument(
        "--retries",
        type=int,
        default=4,
        help="单文件失败最大重试次数（默认: 4）",
    )
    parser.add_argument(
        "--slide-format",
        choices=("both", "pdf", "pptx"),
        default="both",
        help="PPT 幻灯片导出格式（默认: both 同时下载 pdf 和 pptx）",
    )
    parser.add_argument(
        "--convert-docx",
        dest="convert_docx",
        action="store_true",
        default=True,
        help="将下载的 Report/Note Markdown 自动转为 Word (.docx)（默认开启）",
    )
    parser.add_argument(
        "--no-convert-docx",
        dest="convert_docx",
        action="store_false",
        help="关闭自动转 Word (.docx)",
    )
    parser.add_argument(
        "--rewrite-links",
        dest="rewrite_links",
        action="store_true",
        default=True,
        help="自动将 Report/Note 内嵌的 NotebookLM 链接与关联资产转为本地相对路径（默认开启）",
    )
    parser.add_argument(
        "--no-rewrite-links",
        dest="rewrite_links",
        action="store_false",
        help="关闭内嵌链接自动本地化",
    )
    parser.add_argument(
        "--offline-html",
        dest="offline_html",
        action="store_true",
        default=True,
        help="自动生成独立离线 HTML 报告及 00_离线浏览总入口.html（默认开启）",
    )
    parser.add_argument(
        "--no-offline-html",
        dest="offline_html",
        action="store_false",
        help="关闭离线 HTML 生成",
    )
    parser.add_argument(
        "--types",
        default=None,
        help="仅下载指定类型，逗号分隔，例如: report,video,slides,infographic,quiz,flashcards",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="强制覆盖已存在的同名文件（默认跳过已下载文件以支持断点续传）",
    )
    parser.add_argument(
        "--proxy",
        default=None,
        help="HTTP/HTTPS 代理地址，例如 http://127.0.0.1:7890",
    )
    parser.add_argument(
        "--storage",
        default=None,
        help="自定义 notebooklm 登录凭据文件路径（可选）",
    )
    return parser


def check_docx_available() -> bool:
    """Check whether python-docx is installed."""
    try:
        import docx  # noqa: F401
        return True
    except ImportError:
        return False


def choose_notebooks_interactively(notebooks: list[Any]) -> list[Any]:
    """Prompt user in terminal to select one or all notebooks."""
    print("\n请选择要下载的笔记本:")
    for idx, nb in enumerate(notebooks, start=1):
        print(f"  [{idx}] {getattr(nb, 'title', '') or '(无标题)'}  (ID: {getattr(nb, 'id', '')})")
    print("  [all] 全部笔记本")

    while True:
        choice = input("\n请输入序号（多个用逗号分隔）或输入 all / q 退出: ").strip()
        if choice.lower() in {"q", "quit", "exit"}:
            return []
        if choice.lower() == "all":
            return notebooks
        selected: list[Any] = []
        valid = True
        for part in choice.split(","):
            part = part.strip()
            if not part.isdigit():
                valid = False
                break
            num = int(part)
            if 1 <= num <= len(notebooks):
                selected.append(notebooks[num - 1])
            else:
                valid = False
                break
        if valid and selected:
            return selected
        print("输入无效，请重新输入序号（如 1 或 1,2 或 all）。")


async def async_main(args: argparse.Namespace) -> int:
    """Main async workflow."""
    if args.proxy:
        for env_key in ("HTTP_PROXY", "HTTPS_PROXY", "http_proxy", "https_proxy"):
            os.environ[env_key] = args.proxy
        print(f"已设置代理: {args.proxy}")

    try:
        target_types = parse_types_filter(args.types)
    except ValueError as exc:
        print(f"[错误] {exc}")
        return 2

    try:
        import notebooklm  # noqa: F401
    except ImportError:
        print('[错误] 未检测到 notebooklm-py，请先运行: pip install "notebooklm-py[browser]"')
        return 1

    docx_available = check_docx_available()
    if args.convert_docx and not docx_available:
        print("[提示] 未安装 python-docx，将仅保存 Markdown (.md) 与离线 HTML；如需 Word 请运行: pip install python-docx")

    try:
        client_cm = await open_client(args.storage)
    except Exception as exc:
        print(f"[错误] 无法加载 NotebookLM 登录状态: {exc}")
        print("请先运行 `notebooklm login`（或 `notebooklm login --browser msedge`）完成登录。")
        return 1

    async with client_cm as client:
        notebooks = (
            await retry_async(
                "notebooks.list",
                lambda: client.notebooks.list(),
                max_retries=args.retries,
            )
        ) or []
        if not notebooks:
            print("当前账号下未找到任何笔记本。")
            return 0

        if args.list:
            print(f"\n共找到 {len(notebooks)} 个笔记本:")
            for idx, nb in enumerate(notebooks, start=1):
                print(f"  {idx:2d}. {getattr(nb, 'title', '') or '(无标题)'} | ID: {getattr(nb, 'id', '')}")
            return 0

        selected: list[Any] = []
        if args.all:
            selected = list(notebooks)
        elif args.notebooks:
            id_set = {x.strip() for x in args.notebooks if x.strip()}
            selected = [nb for nb in notebooks if str(getattr(nb, "id", "")) in id_set]
            missing = id_set - {str(getattr(nb, "id", "")) for nb in selected}
            if missing:
                print(f"[警告] 以下笔记本 ID 未找到: {', '.join(sorted(missing))}")
        else:
            selected = choose_notebooks_interactively(list(notebooks))

        if not selected:
            print("未选择任何笔记本，已退出。")
            return 0

        grand_tally: Counter[str] = Counter()
        for nb in selected:
            try:
                res = await process_notebook(client, nb, args, target_types, docx_available)
                grand_tally.update(res)
            except Exception as exc:
                nb_label = getattr(nb, "title", None) or getattr(nb, "id", "unknown")
                print(f"\n[错误] 处理笔记本 [{nb_label}] 时发生异常，已跳过并继续下一本: {exc}")
                grand_tally["failed"] += 1

        print("\n" + "=" * 72)
        print("全部任务完成！总计:")
        print(
            f"  成功下载: {grand_tally.get('downloaded', 0)} | "
            f"本地转换: {grand_tally.get('generated', 0)} | "
            f"跳过已有: {grand_tally.get('skipped_existing', 0)} | "
            f"未完成: {grand_tally.get('incomplete', 0)} | "
            f"失败: {grand_tally.get('failed', 0)}"
        )
        print(f"输出目录: {Path(args.output).resolve()}")
        print("提示: 进入对应笔记本目录后，直接双击 `00_离线浏览总入口.html` 即可全离线浏览！")
        print("=" * 72)
        return 0 if grand_tally.get("failed", 0) == 0 else 1


def main() -> int:
    """CLI entry point."""
    parser = build_arg_parser()
    args = parser.parse_args()
    try:
        return asyncio.run(async_main(args))
    except KeyboardInterrupt:
        print("\n[中断] 用户已取消下载。再次运行脚本将自动从断点继续（跳过已下载文件）。")
        return 130


if __name__ == "__main__":
    raise SystemExit(main())
