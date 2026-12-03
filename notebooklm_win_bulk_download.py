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
from html.parser import HTMLParser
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

EMBED_MARKER_RE = re.compile(r"^<!--\s*NLM_EMBED:([0-9a-fA-F-]{36})\s*-->$")
EMBED_RESOLVED_RE = re.compile(r"^<!--\s*NLM_EMBED_RESOLVED:([0-9a-fA-F-]{36})\s*-->$")
EMBED_SUGGESTED_RE = re.compile(r"^<!--\s*NLM_EMBED_SUGGESTED:([0-9a-fA-F-]{36})\s*-->$")
SUGGESTED_STATUS_CODE = 5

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
    "unknown": "unknown",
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
    "unknown",
}

RAW_TYPE_CODE_MAP = {
    1: "audio",
    2: "report",
    3: "video",
    5: "mindmap",
    7: "infographic",
    8: "slides",
    9: "table",
    11: "report",  # Interactive Report / Guided View
}

UUID_RE = re.compile(
    r"\b[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\b",
    re.IGNORECASE,
)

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
    "unknown": "11_Unknown_Extra",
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
    "unknown": "11_Unknown_Extra (未分类/新增类型)",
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
    "unknown": "未分类资产",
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


def get_raw_artifact_type_code(artifact: Any, raw_row: Any = None) -> int | None:
    """Extract internal numeric artifact type code from SDK object or raw RPC row."""
    for attr in ("_artifact_type", "artifact_type", "type_code", "raw_type"):
        val = getattr(artifact, attr, None)
        if isinstance(val, int):
            return val
    if isinstance(raw_row, (list, tuple)) and len(raw_row) > 2 and isinstance(raw_row[2], int):
        return raw_row[2]
    return None


def get_raw_artifact_variant(artifact: Any, raw_row: Any = None) -> int | None:
    """Extract internal numeric artifact variant (e.g. type=4: 1=flashcards, 2=quiz, 4=mindmap)."""
    for attr in ("_variant", "variant"):
        val = getattr(artifact, attr, None)
        if isinstance(val, int):
            return val
    if (
        isinstance(raw_row, (list, tuple))
        and len(raw_row) > 9
        and isinstance(raw_row[9], (list, tuple))
        and len(raw_row[9]) > 1
        and isinstance(raw_row[9][1], (list, tuple))
        and raw_row[9][1]
        and isinstance(raw_row[9][1][0], int)
    ):
        return raw_row[9][1][0]
    return None


def normalize_artifact_kind(
    artifact: Any,
    raw_type_code: int | None = None,
    raw_row: Any = None,
) -> str:
    """Map Artifact.kind / Artifact.type and raw type codes/variants to canonical category keys."""
    raw = enum_or_str(getattr(artifact, "kind", None) or getattr(artifact, "type", None))
    raw_clean = raw.replace("-", "_").replace(" ", "_").strip()
    if "REPORT" in raw_clean or "STUDY_GUIDE" in raw_clean or "BRIEFING" in raw_clean or "GUIDED" in raw_clean:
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

    code = raw_type_code if raw_type_code is not None else get_raw_artifact_type_code(artifact, raw_row)
    if not raw_clean or raw_clean == "UNKNOWN":
        if code == 4:
            variant = get_raw_artifact_variant(artifact, raw_row)
            if variant == 1:
                return "flashcards"
            if variant == 2:
                return "quiz"
            if variant == 4:
                return "mindmap"
        if code is not None and code in RAW_TYPE_CODE_MAP:
            return RAW_TYPE_CODE_MAP[code]
        return "unknown"
    return raw_clean.lower()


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


def find_existing_local_file(target_path: Path, artifact_id: str, file_format: str) -> Path | None:
    """Return an existing non-empty local file matching target_path or its 8-char artifact ID suffix.

    Checks exact target_path first. If absent, scans target_path.parent for any
    non-empty file ending with '_{short_id}.{ext}' so renamed or slightly re-titled
    local files from previous runs are still recognized and skipped.
    """
    if file_is_nonempty(target_path):
        return target_path
    if not artifact_id or not target_path.parent.is_dir():
        return None
    short_id = sanitize_windows_name(artifact_id[:8], fallback="", max_len=8)
    ext = target_path.suffix or (f".{file_format}" if file_format else "")
    if not short_id or not ext:
        return None
    for cand in sorted(target_path.parent.glob(f"*_{short_id}{ext}")):
        if file_is_nonempty(cand):
            return cand
    return None


def load_cached_not_available(nb_dir: Path) -> set[tuple[str, str, str]]:
    """Load (category, artifact_id, file_format) tuples previously marked not_available."""
    manifest_path = nb_dir / "99_Raw_Metadata" / "download_manifest.json"
    if not manifest_path.is_file():
        return set()
    try:
        data = json.loads(manifest_path.read_text(encoding="utf-8"))
    except Exception:
        return set()
    records = data.get("records", []) if isinstance(data, dict) else []
    cached: set[tuple[str, str, str]] = set()
    for rec in records:
        if (
            isinstance(rec, dict)
            and rec.get("status") == "not_available"
            and rec.get("artifact_id")
        ):
            cached.add(
                (
                    str(rec.get("category", "")),
                    str(rec.get("artifact_id", "")),
                    str(rec.get("file_format", "")),
                )
            )
    return cached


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


NON_RETRYABLE_ERROR_PATTERNS = (
    "not available",
    "not supported",
    "no download url",
    "artifact not found",
)


def is_non_retryable_error(exc: Exception) -> bool:
    """Return True when an error indicates a permanent capability/format absence."""
    msg = str(exc).lower()
    return any(pat in msg for pat in NON_RETRYABLE_ERROR_PATTERNS)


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
            if is_non_retryable_error(exc) or attempt >= max_retries:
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
        if fmt in seen_fmt or fmt == "json":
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


def lookup_asset_by_id(asset_index: LocalAssetIndex, uid: str) -> AssetGroup | None:
    """Case-insensitive lookup in LocalAssetIndex.by_id."""
    if not uid:
        return None
    if uid in asset_index.by_id:
        return asset_index.by_id[uid]
    uid_l = uid.lower()
    for key, grp in asset_index.by_id.items():
        if key.lower() == uid_l:
            return grp
    return None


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
    suggested_meta: dict[str, dict[str, Any]] | None = None,
) -> tuple[str, list[AssetGroup], list[dict[str, str]]]:
    """
    Rewrite embedded NotebookLM placeholders / URLs / artifact IDs / matched titles
    to local relative paths in-place, and append a bottom panel only for non-inline assets.
    """
    clean_md = strip_offline_assets_block(raw_md)
    segments = FENCED_CODE_SPLIT_RE.split(clean_md)
    suggested_by_id = {k.lower(): v for k, v in (suggested_meta or {}).items()}

    matched_assets: dict[tuple[str, str], AssetGroup] = {}
    inline_embedded_keys: set[tuple[str, str]] = set()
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

    def replace_inline_embed(match: re.Match[str]) -> str:
        uid = match.group(1).strip()
        grp = lookup_asset_by_id(asset_index, uid)
        if grp is not None:
            inline_embedded_keys.add((grp.category, grp.artifact_id))
            rel_target = relative_posix_path(current_folder, grp.primary.relative_path)
            record_match(grp, "inline_embed", f"<!-- NLM_EMBED:{uid} -->", rel_target)
            if grp.category == "infographic" and grp.primary.file_format.lower() in {"png", "jpg", "jpeg", "webp", "svg", "gif"}:
                rel_img = encode_md_url(rel_target)
                return f"<!-- NLM_EMBED_RESOLVED:{uid} -->\n> **[知识图解]** {grp.title}\n>\n> ![{grp.title}]({rel_img})"
            cat_cn = CATEGORY_SHORT_CN.get(grp.category, grp.category)
            bundle = format_asset_link_bundle(grp, current_folder, label_override=grp.title, is_image=False)
            return f"<!-- NLM_EMBED_RESOLVED:{uid} -->\n> **[{cat_cn}]** {bundle}"

        smeta = suggested_by_id.get(uid.lower())
        if smeta:
            s_cat = str(smeta.get("category") or "unknown")
            cat_cn = CATEGORY_SHORT_CN.get(s_cat, s_cat)
            s_title = str(smeta.get("title") or f"关联资源 ({uid[:8]})")
            rewrite_events.append(
                {
                    "rule": "inline_embed_suggested",
                    "category": s_cat,
                    "artifact_id": uid,
                    "title": s_title,
                    "original": f"<!-- NLM_EMBED:{uid} -->",
                    "local_path": "",
                }
            )
            return f"<!-- NLM_EMBED_SUGGESTED:{uid} -->\n> **[{cat_cn} · 尚未生成]** {s_title}（原笔记本中为待生成建议项，本地无对应文件）"

        return f"<!-- NLM_EMBED_SUGGESTED:{uid} -->\n> **[未生成/未下载卡片]** 关联资源 `{uid[:8]}`（本地无对应文件）"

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

    inline_embed_line_re = re.compile(r"^<!--\s*NLM_EMBED:([0-9a-fA-F-]{36})\s*-->$", re.MULTILINE)
    new_segments: list[str] = []
    for seg_idx, seg in enumerate(segments):
        # Odd indices from capturing split are fenced code blocks -> preserve untouched
        if seg_idx % 2 == 1:
            new_segments.append(seg)
            continue

        updated = inline_embed_line_re.sub(replace_inline_embed, seg)
        updated = MD_LINK_RE.sub(replace_md_link, updated)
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
    footer_assets = [g for g in ordered_assets if (g.category, g.artifact_id) not in inline_embedded_keys]

    portal_rel = encode_md_url(relative_posix_path(current_folder, "00_离线浏览总入口.html"))
    if footer_assets:
        panel_lines = [
            "",
            OFFLINE_ASSETS_START,
            "---",
            "",
            "## 📎 本报告关联的本地离线资源",
            "",
        ]
        for grp in footer_assets:
            cat_cn = CATEGORY_SHORT_CN.get(grp.category, grp.category)
            bundle = format_asset_link_bundle(grp, current_folder, label_override=grp.title, is_image=False)
            panel_lines.append(f"- **[{cat_cn}]** {bundle}")
        panel_lines.extend(
            [
                "",
                f"[← 返回离线总目录]({portal_rel})",
                OFFLINE_ASSETS_END,
                "",
            ]
        )
        rewritten = rewritten.rstrip() + "\n" + "\n".join(panel_lines)
    elif inline_embedded_keys:
        panel_lines = [
            "",
            OFFLINE_ASSETS_START,
            "---",
            "",
            f"[← 返回离线总目录]({portal_rel})",
            OFFLINE_ASSETS_END,
            "",
        ]
        rewritten = rewritten.rstrip() + "\n" + "\n".join(panel_lines)

    return rewritten, footer_assets, rewrite_events


LATEX_SYMBOL_MAP = {
    "\\times": "×",
    "\\div": "÷",
    "\\pm": "±",
    "\\mp": "∓",
    "\\cdot": "·",
    "\\le": "≤",
    "\\leq": "≤",
    "\\ge": "≥",
    "\\geq": "≥",
    "\\ne": "≠",
    "\\neq": "≠",
    "\\approx": "≈",
    "\\sim": "∼",
    "\\dots": "…",
    "\\ldots": "…",
    "\\cdots": "⋯",
    "\\pi": "π",
    "\\angle": "∠",
    "\\triangle": "△",
    "\\circ": "°",
    "\\square": "□",
    "\\infty": "∞",
    "\\cap": "∩",
    "\\cup": "∪",
    "\\rightarrow": "→",
    "\\to": "→",
    "\\Rightarrow": "⇒",
    "\\implies": "⇒",
    "\\leftarrow": "←",
    "\\quad": " ",
    "\\qquad": "  ",
    "\\%": "%",
    "\\_": "_",
    "\\{": "{",
    "\\}": "}",
    "\\ ": " ",
    "\\,": " ",
    "\\;": " ",
    "\\!": "",
}

SUPERSCRIPT_CHARS = {
    "0": "⁰", "1": "¹", "2": "²", "3": "³", "4": "⁴",
    "5": "⁵", "6": "⁶", "7": "⁷", "8": "⁸", "9": "⁹",
    "+": "⁺", "-": "⁻", "=": "⁼", "(": "⁽", ")": "⁾",
    "n": "ⁿ", "i": "ⁱ",
}

SUBSCRIPT_CHARS = {
    "0": "₀", "1": "₁", "2": "₂", "3": "₃", "4": "₄",
    "5": "₅", "6": "₆", "7": "₇", "8": "₈", "9": "₉",
    "+": "₊", "-": "₋", "=": "₌", "(": "₍", ")": "₎",
    "a": "ₐ", "e": "ₑ", "o": "ₒ", "x": "ₓ", "n": "ₙ", "m": "ₘ", "i": "ᵢ",
}


class _LatexCursor:
    """Lightweight recursive-descent parser for elementary/Olympiad LaTeX expressions."""

    def __init__(self, src: str) -> None:
        self.src = src
        self.pos = 0
        self.n = len(src)

    def skip_ws(self) -> None:
        while self.pos < self.n and self.src[self.pos].isspace():
            self.pos += 1

    def parse_expr(self, stop_char: str | None = None) -> list[Any]:
        nodes: list[Any] = []
        while self.pos < self.n:
            self.skip_ws()
            if self.pos >= self.n:
                break
            ch = self.src[self.pos]
            if stop_char and ch == stop_char:
                self.pos += 1
                break
            atom = self.parse_atom()
            if atom is None:
                continue
            # Handle postfix _sub and ^sup in any order
            sub_node = None
            sup_node = None
            while True:
                self.skip_ws()
                if self.pos >= self.n:
                    break
                nxt = self.src[self.pos]
                if nxt == "_" and sub_node is None:
                    self.pos += 1
                    sub_node = self.parse_script_arg()
                elif nxt == "^" and sup_node is None:
                    self.pos += 1
                    sup_node = self.parse_script_arg()
                else:
                    break
            if sub_node is not None or sup_node is not None:
                nodes.append(("script", atom, sub_node, sup_node))
            else:
                nodes.append(atom)
        return nodes

    def parse_script_arg(self) -> Any:
        self.skip_ws()
        if self.pos >= self.n:
            return ("group", [])
        if self.src[self.pos] == "{":
            self.pos += 1
            return ("group", self.parse_expr("}"))
        atom = self.parse_atom()
        return atom if atom is not None else ("group", [])

    def parse_required_group(self) -> list[Any]:
        self.skip_ws()
        if self.pos < self.n and self.src[self.pos] == "{":
            self.pos += 1
            return self.parse_expr("}")
        atom = self.parse_atom()
        return [atom] if atom is not None else []

    def parse_raw_text_group(self) -> str:
        self.skip_ws()
        if self.pos >= self.n:
            return ""
        if self.src[self.pos] != "{":
            ch = self.src[self.pos]
            self.pos += 1
            return ch
        self.pos += 1
        depth = 1
        start = self.pos
        while self.pos < self.n and depth > 0:
            if self.src[self.pos] == "{":
                depth += 1
            elif self.src[self.pos] == "}":
                depth -= 1
                if depth == 0:
                    res = self.src[start : self.pos]
                    self.pos += 1
                    return res
            self.pos += 1
        return self.src[start:]

    def parse_atom(self) -> Any:
        self.skip_ws()
        if self.pos >= self.n:
            return None
        ch = self.src[self.pos]
        if ch == "{":
            self.pos += 1
            return ("group", self.parse_expr("}"))
        if ch == "}":
            self.pos += 1
            return None
        if ch == "\\":
            self.pos += 1
            if self.pos >= self.n:
                return ("op", "\\")
            nxt = self.src[self.pos]
            if not nxt.isalpha():
                self.pos += 1
                tok = "\\" + nxt
                sym = LATEX_SYMBOL_MAP.get(tok)
                if sym is not None:
                    return ("op", sym) if sym.strip() else ("space", sym)
                return ("op", nxt)
            start = self.pos
            while self.pos < self.n and self.src[self.pos].isalpha():
                self.pos += 1
            cmd = "\\" + self.src[start : self.pos]

            if cmd in {"\\left", "\\right"}:
                self.skip_ws()
                if self.pos < self.n:
                    delim = self.src[self.pos]
                    if delim == "\\":
                        self.pos += 1
                        if self.pos < self.n:
                            dch = self.src[self.pos]
                            self.pos += 1
                            return ("op", dch)
                    elif delim == ".":
                        self.pos += 1
                        return None
                    else:
                        self.pos += 1
                        return ("op", delim)
                return None

            if cmd in {"\\frac", "\\dfrac", "\\tfrac"}:
                num = self.parse_required_group()
                den = self.parse_required_group()
                return ("frac", num, den)

            if cmd == "\\sqrt":
                self.skip_ws()
                deg = None
                if self.pos < self.n and self.src[self.pos] == "[":
                    self.pos += 1
                    deg = self.parse_expr("]")
                rad = self.parse_required_group()
                return ("sqrt", deg, rad)

            if cmd == "\\dot":
                arg = self.parse_required_group()
                return ("accent", "˙", arg)

            if cmd in {"\\bar", "\\overline"}:
                arg = self.parse_required_group()
                return ("accent", "¯", arg)

            if cmd in {"\\text", "\\mathrm", "\\textbf", "\\mathbf"}:
                raw_txt = self.parse_raw_text_group()
                return ("text", raw_txt)

            if cmd == "\\underbrace":
                arg = self.parse_required_group()
                self.skip_ws()
                label = None
                if self.pos < self.n and self.src[self.pos] == "_":
                    self.pos += 1
                    label = self.parse_script_arg()
                return ("underbrace", arg, label)

            sym = LATEX_SYMBOL_MAP.get(cmd)
            if sym is not None:
                return ("op", sym) if sym.strip() else ("space", sym)
            return ("ident", cmd[1:])

        if ch.isdigit() or ch == ".":
            start = self.pos
            while self.pos < self.n and (self.src[self.pos].isdigit() or self.src[self.pos] == "."):
                self.pos += 1
            return ("num", self.src[start : self.pos])

        if ch.isalpha():
            self.pos += 1
            return ("ident", ch)

        self.pos += 1
        if ch in "+-*/=<>(),[]|!:;":
            return ("op", ch)
        return ("text", ch)


def _ast_to_mathml(node: Any) -> str:
    if isinstance(node, list):
        inner = "".join(_ast_to_mathml(c) for c in node)
        return f"<mrow>{inner}</mrow>" if len(node) != 1 else inner
    if not isinstance(node, tuple):
        return ""
    kind = node[0]
    if kind == "group":
        items = node[1]
        inner = "".join(_ast_to_mathml(c) for c in items)
        return f"<mrow>{inner}</mrow>" if len(items) != 1 else inner
    if kind == "num":
        return f"<mn>{html.escape(node[1])}</mn>"
    if kind == "ident":
        return f"<mi>{html.escape(node[1])}</mi>"
    if kind == "text":
        return f"<mtext>{html.escape(node[1])}</mtext>"
    if kind == "space":
        return "<mspace width=\"0.25em\"/>"
    if kind == "op":
        return f"<mo>{html.escape(node[1])}</mo>"
    if kind == "frac":
        return f"<mfrac>{_ast_to_mathml(node[1])}{_ast_to_mathml(node[2])}</mfrac>"
    if kind == "sqrt":
        deg, rad = node[1], node[2]
        if deg is not None:
            return f"<mroot>{_ast_to_mathml(rad)}{_ast_to_mathml(deg)}</mroot>"
        return f"<msqrt>{_ast_to_mathml(rad)}</msqrt>"
    if kind == "accent":
        mark, arg = node[1], node[2]
        return f"<mover accent=\"true\">{_ast_to_mathml(arg)}<mo>{html.escape(mark)}</mo></mover>"
    if kind == "underbrace":
        arg, label = node[1], node[2]
        base = f"<munder>{_ast_to_mathml(arg)}<mo>⏟</mo></munder>"
        if label is not None:
            return f"<munder>{base}{_ast_to_mathml(label)}</munder>"
        return base
    if kind == "script":
        base, sub_n, sup_n = node[1], node[2], node[3]
        b_ml = _ast_to_mathml(base)
        if sub_n is not None and sup_n is not None:
            return f"<msubsup>{b_ml}{_ast_to_mathml(sub_n)}{_ast_to_mathml(sup_n)}</msubsup>"
        if sub_n is not None:
            return f"<msub>{b_ml}{_ast_to_mathml(sub_n)}</msub>"
        return f"<msup>{b_ml}{_ast_to_mathml(sup_n)}</msup>"
    return ""


def latex_to_mathml(expr: str, display: bool = False) -> str:
    """Convert a LaTeX math string to native offline MathML (zero external JS/CDN)."""
    clean = (expr or "").strip()
    if not clean:
        return ""
    try:
        ast = _LatexCursor(clean).parse_expr()
        inner = "".join(_ast_to_mathml(n) for n in ast)
        disp = "block" if display else "inline"
        return f'<math xmlns="http://www.w3.org/1998/Math/MathML" display="{disp}" data-latex="{html.escape(clean, quote=True)}">{inner}</math>'
    except Exception:
        cls = "math-fallback-block" if display else "math-fallback"
        return f'<code class="{cls}">{html.escape(clean)}</code>'


def _ast_to_unicode(node: Any) -> str:
    if isinstance(node, list):
        return "".join(_ast_to_unicode(c) for c in node)
    if not isinstance(node, tuple):
        return ""
    kind = node[0]
    if kind == "group":
        return _ast_to_unicode(node[1])
    if kind in {"num", "ident", "text", "space"}:
        return node[1]
    if kind == "op":
        op = node[1]
        if op in {"+", "-", "=", "<", ">", "×", "÷", "≤", "≥", "≠", "≈", "→", "⇒"}:
            return f" {op} "
        return op
    if kind == "frac":
        n_txt = _ast_to_unicode(node[1]).strip()
        d_txt = _ast_to_unicode(node[2]).strip()
        if any(c in n_txt for c in " +-×÷"):
            n_txt = f"({n_txt})"
        if any(c in d_txt for c in " +-×÷"):
            d_txt = f"({d_txt})"
        return f"{n_txt}/{d_txt}"
    if kind == "sqrt":
        deg, rad = node[1], node[2]
        r_txt = _ast_to_unicode(rad).strip()
        if deg is not None:
            return f"{_ast_to_unicode(deg).strip()}√({r_txt})"
        return f"√({r_txt})"
    if kind == "accent":
        mark, arg = node[1], node[2]
        inner = _ast_to_unicode(arg)
        if mark == "˙":
            return "".join(f"{ch}\u0307" if not ch.isspace() else ch for ch in inner)
        return "".join(f"{ch}\u0304" if not ch.isspace() else ch for ch in inner)
    if kind == "underbrace":
        arg, label = node[1], node[2]
        base = _ast_to_unicode(arg).strip()
        if label is not None:
            return f"[{base} ({_ast_to_unicode(label).strip()})]"
        return base
    if kind == "script":
        base, sub_n, sup_n = node[1], node[2], node[3]
        out = _ast_to_unicode(base)
        if sub_n is not None:
            s = _ast_to_unicode(sub_n).strip()
            mapped = "".join(SUBSCRIPT_CHARS.get(ch, ch) for ch in s)
            out += mapped if mapped != s or len(s) == 1 else f"_{s}"
        if sup_n is not None:
            s = _ast_to_unicode(sup_n).strip()
            mapped = "".join(SUPERSCRIPT_CHARS.get(ch, ch) for ch in s)
            out += mapped if mapped != s or len(s) == 1 else f"^{s}"
        return out
    return ""


def latex_to_readable_unicode(expr: str) -> str:
    """Convert LaTeX math expression into clean readable Unicode text."""
    clean = (expr or "").strip()
    if not clean:
        return ""
    try:
        ast = _LatexCursor(clean).parse_expr()
        txt = _ast_to_unicode(ast)
        return re.sub(r" {2,}", " ", txt).strip()
    except Exception:
        return clean


def _omml_text_run(text: str) -> str:
    escaped = html.escape(text, quote=False)
    preserve = ' xml:space="preserve"' if (text.startswith(" ") or text.endswith(" ")) else ""
    return f"<m:r><m:t{preserve}>{escaped}</m:t></m:r>"


def _ast_to_omml(node: Any) -> str:
    if isinstance(node, list):
        return "".join(_ast_to_omml(c) for c in node)
    if not isinstance(node, tuple):
        return ""
    kind = node[0]
    if kind == "group":
        return _ast_to_omml(node[1])
    if kind in {"num", "ident", "text", "space", "op"}:
        val = node[1]
        if kind == "op" and val in {"+", "-", "=", "<", ">", "×", "÷", "≤", "≥", "≠", "≈", "→", "⇒"}:
            val = f" {val} "
        return _omml_text_run(val)
    if kind == "frac":
        return f"<m:f><m:num>{_ast_to_omml(node[1])}</m:num><m:den>{_ast_to_omml(node[2])}</m:den></m:f>"
    if kind == "sqrt":
        deg, rad = node[1], node[2]
        if deg is None:
            return f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>{_ast_to_omml(rad)}</m:e></m:rad>'
        return f"<m:rad><m:deg>{_ast_to_omml(deg)}</m:deg><m:e>{_ast_to_omml(rad)}</m:e></m:rad>"
    if kind == "accent":
        mark, arg = node[1], node[2]
        if mark == "˙":
            return f'<m:acc><m:accPr><m:chr m:val="&#x0307;"/></m:accPr><m:e>{_ast_to_omml(arg)}</m:e></m:acc>'
        return f'<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>{_ast_to_omml(arg)}</m:e></m:bar>'
    if kind == "underbrace":
        arg, label = node[1], node[2]
        inner = f'<m:groupChr><m:groupChrPr><m:chr m:val="&#x23DF;"/><m:pos m:val="bot"/></m:groupChrPr><m:e>{_ast_to_omml(arg)}</m:e></m:groupChr>'
        if label is not None:
            return f'<m:limLow><m:e>{inner}</m:e><m:lim>{_ast_to_omml(label)}</m:lim></m:limLow>'
        return inner
    if kind == "script":
        base, sub_n, sup_n = node[1], node[2], node[3]
        b_xml = _ast_to_omml(base) or _omml_text_run(" ")
        if sub_n is not None and sup_n is not None:
            s_xml = _ast_to_omml(sub_n) or _omml_text_run(" ")
            p_xml = _ast_to_omml(sup_n) or _omml_text_run(" ")
            return f"<m:sSubSup><m:e>{b_xml}</m:e><m:sub>{s_xml}</m:sub><m:sup>{p_xml}</m:sup></m:sSubSup>"
        if sub_n is not None:
            s_xml = _ast_to_omml(sub_n) or _omml_text_run(" ")
            return f"<m:sSub><m:e>{b_xml}</m:e><m:sub>{s_xml}</m:sub></m:sSub>"
        p_xml = _ast_to_omml(sup_n) or _omml_text_run(" ")
        return f"<m:sSup><m:e>{b_xml}</m:e><m:sup>{p_xml}</m:sup></m:sSup>"
    return ""


def append_docx_math(paragraph: Any, expr: str, display: bool = False) -> None:
    """Insert native OOXML Word equation (<m:oMath>) with readable Unicode fallback."""
    clean = (expr or "").strip()
    if not clean:
        return
    try:
        from docx.oxml import parse_xml
        from docx.oxml.ns import nsdecls

        ast = _LatexCursor(clean).parse_expr()
        inner = _ast_to_omml(ast)
        if not inner:
            raise ValueError("empty OMML")
        if display:
            xml_str = f"<m:oMathPara {nsdecls('m')}><m:oMath>{inner}</m:oMath></m:oMathPara>"
        else:
            xml_str = f"<m:oMath {nsdecls('m')}>{inner}</m:oMath>"
        paragraph._p.append(parse_xml(xml_str))
    except Exception:
        paragraph.add_run(latex_to_readable_unicode(clean))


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


INLINE_TOKEN_RE = re.compile(
    r'(!\[[^\]]*\]\([^)]+\)|\[[^\]]+\]\([^)]+\)|\*\*\*[^*\n]+\*\*\*|\*\*[^*\n]+\*\*|\*[^*\n]+\*|`[^`\n]+`|\$[^$\n]+\$)'
)


def append_inline_markdown_runs(paragraph: Any, text: str) -> None:
    """Render inline Markdown images, links, bold/italic segments, code spans, and $LaTeX$ into a Word paragraph."""
    pos = 0
    for m in INLINE_TOKEN_RE.finditer(text):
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
        elif token.startswith("***") and token.endswith("***") and len(token) > 6:
            inner = token[3:-3]
            if "$" in inner:
                append_inline_markdown_runs(paragraph, inner)
            else:
                run = paragraph.add_run(inner)
                run.bold = True
                run.italic = True
        elif token.startswith("**") and token.endswith("**") and len(token) > 4:
            inner = token[2:-2]
            if "$" in inner:
                append_inline_markdown_runs(paragraph, inner)
            else:
                run = paragraph.add_run(inner)
                run.bold = True
        elif token.startswith("*") and token.endswith("*") and len(token) > 2:
            run = paragraph.add_run(token[1:-1])
            run.italic = True
        elif token.startswith("`") and token.endswith("`"):
            run = paragraph.add_run(token[1:-1])
            run.font.name = "Consolas"
        elif token.startswith("$") and token.endswith("$") and len(token) > 2:
            append_docx_math(paragraph, token[1:-1], display=False)
        else:
            paragraph.add_run(token)
        pos = m.end()
    if pos < len(text):
        paragraph.add_run(text[pos:])


def _style_docx_callout_cell(cell: Any, bg_hex: str = "EFF6FF", border_hex: str = "2563EB") -> None:
    """Apply subtle left accent border and background shading to a single-cell Word embed card."""
    try:
        from docx.oxml import parse_xml
        from docx.oxml.ns import nsdecls

        tcPr = cell._tc.get_or_add_tcPr()
        shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg_hex}"/>')
        borders = parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="4" w:space="0" w:color="E5E7EB"/>'
            f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="E5E7EB"/>'
            f'<w:right w:val="single" w:sz="4" w:space="0" w:color="E5E7EB"/>'
            f'<w:left w:val="single" w:sz="18" w:space="0" w:color="{border_hex}"/>'
            f'</w:tcBorders>'
        )
        tcPr.append(shd)
        tcPr.append(borders)
    except Exception:
        pass


def _add_docx_inline_embed_card(
    doc: Any,
    uid: str,
    md_path: Path,
    current_folder: str,
    asset_index: LocalAssetIndex | None,
    nb_dir: Path | None,
    suggested_meta: dict[str, dict[str, Any]] | None,
) -> bool:
    """Render an in-place Word embed card/image for <!-- NLM_EMBED_RESOLVED:{uid} -->."""
    from docx.shared import Inches, Pt

    grp = lookup_asset_by_id(asset_index, uid) if asset_index is not None else None
    if grp is None:
        smeta = (suggested_meta or {}).get(uid) or (suggested_meta or {}).get(uid.lower())
        tbl = doc.add_table(rows=1, cols=1)
        cell = tbl.cell(0, 0)
        _style_docx_callout_cell(cell, bg_hex="F9FAFB", border_hex="9CA3AF")
        p = cell.paragraphs[0]
        if smeta:
            s_cat = CATEGORY_SHORT_CN.get(str(smeta.get("category") or ""), str(smeta.get("category") or "建议卡片"))
            s_title = str(smeta.get("title") or uid[:8])
            r1 = p.add_run(f"[{s_cat} · 尚未生成] {s_title}")
            r1.bold = True
            p2 = cell.add_paragraph("原 NotebookLM 笔记本中为待生成建议项，本地无对应文件。")
            if p2.runs:
                p2.runs[0].font.size = Pt(9.5)
        else:
            p.add_run(f"[未生成/未下载卡片] 关联资源 {uid[:8]}（本地无对应文件）")
        return True

    # Infographic -> embed picture directly in place
    if grp.category == "infographic" and grp.primary.file_format.lower() in {"png", "jpg", "jpeg", "gif", "bmp"}:
        img_rel = relative_posix_path(current_folder, grp.primary.relative_path)
        img_candidate = (md_path.parent / img_rel).resolve()
        if img_candidate.is_file():
            try:
                doc.add_picture(str(img_candidate), width=Inches(5.8))
                cap = doc.add_paragraph()
                r = cap.add_run(f"[知识图解] {grp.title}  ")
                r.italic = True
                add_docx_hyperlink(cap, "打开原图", encode_md_url(img_rel))
                return True
            except Exception:
                pass

    cat_cn = CATEGORY_SHORT_CN.get(grp.category, grp.category)
    tbl = doc.add_table(rows=1, cols=1)
    cell = tbl.cell(0, 0)
    _style_docx_callout_cell(cell, bg_hex="EFF6FF", border_hex="2563EB")
    p = cell.paragraphs[0]
    badge = p.add_run(f"[{cat_cn}] ")
    badge.bold = True
    title_run = p.add_run(grp.title)
    title_run.bold = True

    # Add brief local summary / stats for quiz, flashcards, mindmap when nb_dir is known
    if nb_dir is not None:
        json_rec = next((r for r in grp.records if r.file_format.lower() == "json"), None)
        if json_rec is not None:
            jpath = nb_dir / json_rec.relative_path
            if file_is_nonempty(jpath):
                try:
                    if grp.category == "quiz":
                        qdata = json.loads(jpath.read_text(encoding="utf-8"))
                        qcnt = len(qdata.get("questions") or []) if isinstance(qdata, dict) else 0
                        if qcnt:
                            cell.add_paragraph(f"包含 {qcnt} 道离线测试题（可点击下方离线网页交互作答或查看 Markdown）")
                    elif grp.category == "flashcards":
                        fc_cnt = len(extract_flashcard_pairs(jpath))
                        if fc_cnt:
                            cell.add_paragraph(f"包含 {fc_cnt} 张知识闪卡（可点击下方离线网页翻卡或导入 CSV）")
                    elif grp.category == "mindmap":
                        tree = extract_mindmap_tree_from_v9rmvd(json.loads(jpath.read_text(encoding="utf-8")))
                        if tree:
                            top_children = [str(c.get("name") or "") for c in (tree.get("children") or []) if isinstance(c, dict)]
                            summary_txt = f"根节点：{tree.get('name') or grp.title}"
                            if top_children:
                                summary_txt += " | 分支：" + "、".join(top_children[:6])
                            cell.add_paragraph(summary_txt)
                except Exception:
                    pass

    link_p = cell.add_paragraph()
    link_p.add_run("本地离线文件：")
    shown = 0
    for rec in sorted(
        grp.records,
        key=lambda x: (
            {"html": 0, "pptx": 1, "pdf": 2, "mp4": 3, "m4a": 4, "png": 5, "csv": 6, "md": 7, "json": 8}.get(
                x.file_format.lower(), 99
            ),
            x.relative_path,
        ),
    ):
        if rec.file_format.lower() == "json" and len(grp.records) > 1:
            continue
        if shown > 0:
            link_p.add_run("  |  ")
        rel = encode_md_url(relative_posix_path(current_folder, rec.relative_path))
        lbl = "离线交互网页" if rec.file_format.lower() == "html" else f"打开 {rec.file_format.upper()}"
        try:
            add_docx_hyperlink(link_p, lbl, rel)
        except Exception:
            link_p.add_run(f"{lbl} ({rel})")
        shown += 1
    return True


def convert_markdown_to_docx(
    md_path: Path,
    docx_path: Path,
    current_folder: str = "01_Reports",
    asset_index: LocalAssetIndex | None = None,
    nb_dir: Path | None = None,
    suggested_meta: dict[str, dict[str, Any]] | None = None,
) -> bool:
    """Convert Markdown into a clean Windows Word (.docx) with OMML math, in-place cards, links, and images."""
    try:
        from docx import Document
        from docx.enum.text import WD_ALIGN_PARAGRAPH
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
    in_math_block = False
    math_lines: list[str] = []
    table_lines: list[str] = []
    skip_embed_fallback_quotes = False

    def flush_code_block() -> None:
        nonlocal code_lines
        if not code_lines:
            return
        para = doc.add_paragraph()
        run = para.add_run("\n".join(code_lines))
        run.font.name = "Consolas"
        run.font.size = Pt(9.5)
        code_lines = []

    def flush_math_block() -> None:
        nonlocal math_lines
        if not math_lines:
            return
        expr = "\n".join(math_lines).strip()
        math_lines = []
        if expr:
            para = doc.add_paragraph()
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            append_docx_math(para, expr, display=True)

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

        if skip_embed_fallback_quotes:
            if stripped.startswith(">"):
                continue
            skip_embed_fallback_quotes = False

        if stripped in {OFFLINE_ASSETS_START, OFFLINE_ASSETS_END}:
            continue

        # In-place resolved/suggested embed anchors
        em_res = EMBED_RESOLVED_RE.match(stripped) or EMBED_SUGGESTED_RE.match(stripped)
        if em_res:
            flush_table()
            if asset_index is not None or EMBED_SUGGESTED_RE.match(stripped):
                uid = em_res.group(1).strip()
                if _add_docx_inline_embed_card(
                    doc, uid, md_path, current_folder, asset_index, nb_dir, suggested_meta
                ):
                    skip_embed_fallback_quotes = True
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

        # Block math $$ ... $$
        if stripped == "$$":
            flush_table()
            if in_math_block:
                flush_math_block()
                in_math_block = False
            else:
                in_math_block = True
            continue
        if in_math_block:
            math_lines.append(stripped.lstrip("> ").strip() if stripped.startswith(">") else stripped)
            continue
        if stripped.startswith("$$") and stripped.endswith("$$") and len(stripped) > 4:
            flush_table()
            para = doc.add_paragraph()
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            append_docx_math(para, stripped[2:-2], display=True)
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

        lead_spaces = len(line) - len(line.lstrip(" "))
        indent_lvl = lead_spaces // 2

        if re.match(r"^[-*+]\s+", stripped):
            item_text = re.sub(r"^[-*+]\s+", "", stripped)
            p = doc.add_paragraph(style="List Bullet")
            if indent_lvl > 0:
                p.paragraph_format.left_indent = Inches(0.25 * (indent_lvl + 1))
            append_inline_markdown_runs(p, item_text)
            continue

        num_match = re.match(r"^(\d+[.)])\s+(.*)$", stripped)
        if num_match:
            item_text = num_match.group(2)
            p = doc.add_paragraph(style="List Number")
            if indent_lvl > 0:
                p.paragraph_format.left_indent = Inches(0.25 * (indent_lvl + 1))
            append_inline_markdown_runs(p, item_text)
            continue

        if stripped.startswith(">"):
            quote_text = stripped[1:].strip()
            if quote_text == "$$":
                in_math_block = True
                continue
            if not quote_text:
                continue
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.25)
            append_inline_markdown_runs(p, quote_text)
            continue

        p = doc.add_paragraph()
        if indent_lvl > 0 and line.lstrip().startswith("$$"):
            pass
        append_inline_markdown_runs(p, stripped)

    flush_code_block()
    flush_math_block()
    flush_table()

    docx_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(docx_path))
    return True


def render_inline_html(text: str) -> str:
    """Render inline Markdown formatting (images, links, bold/italic, code, $LaTeX$) into escaped HTML."""
    out: list[str] = []
    pos = 0
    for m in INLINE_TOKEN_RE.finditer(text):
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
        elif tok.startswith("***") and tok.endswith("***") and len(tok) > 6:
            out.append(f"<strong><em>{render_inline_html(tok[3:-3])}</em></strong>")
        elif tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            out.append(f"<strong>{render_inline_html(tok[2:-2])}</strong>")
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            out.append(f"<em>{render_inline_html(tok[1:-1])}</em>")
        elif tok.startswith("`") and tok.endswith("`"):
            out.append(f"<code>{html.escape(tok[1:-1])}</code>")
        elif tok.startswith("$") and tok.endswith("$") and len(tok) > 2:
            out.append(latex_to_mathml(tok[1:-1], display=False))
        else:
            out.append(html.escape(tok))
        pos = m.end()
    if pos < len(text):
        out.append(html.escape(text[pos:]))
    return "".join(out)


def _render_html_inline_embed_card(
    uid: str,
    current_folder: str,
    asset_index: LocalAssetIndex | None,
    nb_dir: Path | None,
    suggested_meta: dict[str, dict[str, Any]] | None,
    card_seq: int,
) -> str | None:
    """Render an interactive in-place HTML card for an embedded Studio artifact."""
    grp = lookup_asset_by_id(asset_index, uid) if asset_index is not None else None
    if grp is None:
        smeta = (suggested_meta or {}).get(uid) or (suggested_meta or {}).get(uid.lower())
        if smeta:
            s_cat = CATEGORY_SHORT_CN.get(str(smeta.get("category") or ""), str(smeta.get("category") or "建议卡片"))
            s_title = html.escape(str(smeta.get("title") or uid[:8]))
            return (
                f'<div class="inline-embed-card embed-suggested">'
                f'<div class="embed-head"><span class="media-badge badge-muted">{html.escape(s_cat)} · 尚未生成</span>'
                f'<strong>{s_title}</strong></div>'
                f'<div class="embed-note">该卡片在原 NotebookLM 笔记本中为待生成建议项，本地无对应文件。</div>'
                f'</div>'
            )
        return (
            f'<div class="inline-embed-card embed-suggested">'
            f'<div class="embed-head"><span class="media-badge badge-muted">未生成/未下载</span>'
            f'<strong>关联资源 {html.escape(uid[:8])}</strong></div>'
            f'<div class="embed-note">本地无对应离线文件。</div>'
            f'</div>'
        )

    cat_cn = html.escape(CATEGORY_SHORT_CN.get(grp.category, grp.category))
    g_title = html.escape(grp.title)
    primary_rel = html.escape(encode_md_url(relative_posix_path(current_folder, grp.primary.relative_path)), quote=True)

    # Action buttons
    btns: list[str] = []
    for rec in sorted(
        grp.records,
        key=lambda x: (
            {"html": 0, "pptx": 1, "pdf": 2, "mp4": 3, "m4a": 4, "png": 5, "csv": 6, "md": 7, "json": 8}.get(
                x.file_format.lower(), 99
            ),
            x.relative_path,
        ),
    ):
        r_rel = html.escape(encode_md_url(relative_posix_path(current_folder, rec.relative_path)), quote=True)
        fmt_u = rec.file_format.upper()
        lbl = "独立网页打开" if rec.file_format.lower() == "html" else f"打开 {fmt_u}"
        cls = "btn btn-primary" if rec.file_format.lower() == "html" else "btn"
        btns.append(f'<a class="{cls}" href="{r_rel}" target="_blank">{html.escape(lbl)}</a>')

    body_widget = ""
    if grp.category == "infographic":
        body_widget = f'<div class="embed-media"><a href="{primary_rel}" target="_blank"><img class="inline-img" src="{primary_rel}" alt="{g_title}" loading="lazy"></a></div>'
    elif grp.category == "video":
        body_widget = f'<div class="embed-media"><video controls preload="none" src="{primary_rel}"></video></div>'
    elif grp.category == "audio":
        body_widget = f'<div class="embed-media"><audio controls preload="none" src="{primary_rel}"></audio></div>'
    elif grp.category == "slides":
        pdf_rec = next((r for r in grp.records if r.file_format.lower() == "pdf"), None)
        if pdf_rec is not None:
            pdf_rel = html.escape(encode_md_url(relative_posix_path(current_folder, pdf_rec.relative_path)), quote=True)
            body_widget = (
                f'<details class="embed-details"><summary>展开离线预览幻灯片 PDF</summary>'
                f'<iframe class="pdf-frame" src="{pdf_rel}" loading="lazy"></iframe></details>'
            )
    elif nb_dir is not None:
        json_rec = next((r for r in grp.records if r.file_format.lower() == "json"), None)
        if json_rec is not None:
            jpath = nb_dir / json_rec.relative_path
            if file_is_nonempty(jpath):
                try:
                    raw_obj = json.loads(jpath.read_text(encoding="utf-8"))
                    if grp.category == "quiz" and isinstance(raw_obj, dict):
                        qs = raw_obj.get("questions") or []
                        if qs:
                            w_html = render_quiz_widget_html(qs, f"emb-q-{card_seq}")
                            body_widget = (
                                f'<details class="embed-details"><summary>展开离线交互测验（共 {len(qs)} 题，点击即时判分）</summary>'
                                f'{w_html}</details>'
                            )
                    elif grp.category == "flashcards":
                        pairs = extract_flashcard_pairs(jpath)
                        if pairs:
                            w_html = render_flashcards_widget_html(pairs)
                            body_widget = (
                                f'<details class="embed-details"><summary>展开离线知识闪卡（共 {len(pairs)} 张，点击翻转）</summary>'
                                f'{w_html}</details>'
                            )
                    elif grp.category == "mindmap":
                        tree = extract_mindmap_tree_from_v9rmvd(raw_obj)
                        if tree:
                            w_html = render_mindmap_tree_html(tree, max_open_depth=2)
                            body_widget = (
                                f'<details class="embed-details" open><summary>思维导图离线互动大纲</summary>'
                                f'{w_html}</details>'
                            )
                except Exception:
                    pass

    return (
        f'<div class="inline-embed-card">'
        f'<div class="embed-head"><span class="media-badge">{cat_cn}</span><strong>{g_title}</strong></div>'
        f'{body_widget}'
        f'<div class="links-row">{"".join(btns)}</div>'
        f'</div>'
    )


def markdown_to_html_body(
    md_text: str,
    current_folder: str = "01_Reports",
    asset_index: LocalAssetIndex | None = None,
    nb_dir: Path | None = None,
    suggested_meta: dict[str, dict[str, Any]] | None = None,
) -> str:
    """Zero-dependency Markdown to HTML converter with MathML, nested lists, and in-place offline cards."""
    lines = md_text.splitlines()
    html_parts: list[str] = []
    in_code = False
    code_buf: list[str] = []
    in_math = False
    math_buf: list[str] = []
    table_buf: list[str] = []
    list_stack: list[tuple[int, str]] = []  # [(indent_level, 'ul'|'ol')]
    skip_embed_fallback_quotes = False
    card_seq = 0

    def close_lists_to(target_indent: int = -1) -> None:
        while list_stack and list_stack[-1][0] > target_indent:
            _ind, tag = list_stack.pop()
            html_parts.append(f"</{tag}>")

    def ensure_list(indent_lvl: int, tag: str) -> None:
        close_lists_to(indent_lvl)
        if not list_stack or list_stack[-1][0] < indent_lvl:
            html_parts.append(f"<{tag}>")
            list_stack.append((indent_lvl, tag))
        elif list_stack[-1][1] != tag:
            _ind, old_tag = list_stack.pop()
            html_parts.append(f"</{old_tag}>")
            html_parts.append(f"<{tag}>")
            list_stack.append((indent_lvl, tag))

    def flush_code() -> None:
        nonlocal code_buf
        if code_buf:
            code_str = html.escape("\n".join(code_buf))
            html_parts.append(f"<pre><code>{code_str}</code></pre>")
            code_buf = []

    def flush_math() -> None:
        nonlocal math_buf
        if math_buf:
            expr = "\n".join(math_buf).strip()
            math_buf = []
            if expr:
                html_parts.append(f'<div class="math-block">{latex_to_mathml(expr, display=True)}</div>')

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

        if skip_embed_fallback_quotes:
            if stripped.startswith(">"):
                continue
            skip_embed_fallback_quotes = False

        if stripped in {OFFLINE_ASSETS_START, OFFLINE_ASSETS_END}:
            continue

        em_res = EMBED_RESOLVED_RE.match(stripped) or EMBED_SUGGESTED_RE.match(stripped)
        if em_res:
            close_lists_to(-1)
            flush_table()
            if asset_index is not None or EMBED_SUGGESTED_RE.match(stripped):
                card_seq += 1
                card_html = _render_html_inline_embed_card(
                    em_res.group(1).strip(), current_folder, asset_index, nb_dir, suggested_meta, card_seq
                )
                if card_html:
                    html_parts.append(card_html)
                    skip_embed_fallback_quotes = True
            continue

        if stripped.startswith("```"):
            close_lists_to(-1)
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

        if stripped == "$$":
            if not list_stack:
                close_lists_to(-1)
            flush_table()
            if in_math:
                flush_math()
                in_math = False
            else:
                in_math = True
            continue
        if in_math:
            math_buf.append(stripped.lstrip("> ").strip() if stripped.startswith(">") else stripped)
            continue
        if stripped.startswith("$$") and stripped.endswith("$$") and len(stripped) > 4:
            flush_table()
            html_parts.append(f'<div class="math-block">{latex_to_mathml(stripped[2:-2], display=True)}</div>')
            continue

        if stripped.startswith("|") and "|" in stripped[1:]:
            close_lists_to(-1)
            table_buf.append(stripped)
            continue
        flush_table()

        if not stripped:
            close_lists_to(-1)
            continue
        if re.match(r"^[-*_]{3,}$", stripped):
            close_lists_to(-1)
            html_parts.append("<hr>")
            continue
        hm = re.match(r"^(#{1,6})\s+(.*)$", stripped)
        if hm:
            close_lists_to(-1)
            lvl = min(len(hm.group(1)), 5)
            html_parts.append(f"<h{lvl}>{render_inline_html(hm.group(2).strip())}</h{lvl}>")
            continue

        lead_spaces = len(raw) - len(raw.lstrip(" "))
        indent_lvl = lead_spaces // 2
        if re.match(r"^[-*+]\s+", stripped):
            ensure_list(indent_lvl, "ul")
            item = re.sub(r"^[-*+]\s+", "", stripped)
            html_parts.append(f"<li>{render_inline_html(item)}</li>")
            continue
        if re.match(r"^\d+[.)]\s+", stripped):
            ensure_list(indent_lvl, "ol")
            item = re.sub(r"^\d+[.)]\s+", "", stripped)
            html_parts.append(f"<li>{render_inline_html(item)}</li>")
            continue

        # Indented continuation line inside a list item
        if list_stack and lead_spaces >= 2:
            html_parts.append(f'<div class="list-cont">{render_inline_html(stripped)}</div>')
            continue

        close_lists_to(-1)
        if stripped.startswith(">"):
            q = stripped[1:].strip()
            if q == "$$":
                in_math = True
                continue
            if not q:
                continue
            html_parts.append(f"<blockquote>{render_inline_html(q)}</blockquote>")
            continue
        html_parts.append(f"<p>{render_inline_html(stripped)}</p>")

    close_lists_to(-1)
    flush_code()
    flush_math()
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
.article h1, .article h2, .article h3, .article h4, .article h5 { color: #111827; margin-top: 1.4em; }
.article h1 { margin-top: 0; border-bottom: 2px solid var(--border); padding-bottom: 10px; }
.article a { color: var(--accent); word-break: break-all; }
.article pre { background: #0f172a; color: #e2e8f0; padding: 14px; border-radius: 8px; overflow-x: auto; }
.article code { background: #f1f5f9; padding: 2px 6px; border-radius: 4px; font-family: Consolas, monospace; font-size: 0.92em; }
.article pre code { background: transparent; padding: 0; }
.article blockquote { border-left: 4px solid var(--accent); margin: 12px 0; padding: 6px 14px; background: #eff6ff; color: #1e3a8a; border-radius: 0 8px 8px 0; }
.article ul, .article ol { padding-left: 24px; }
.list-cont { margin: 4px 0 8px 18px; }
.math-block { margin: 12px 0; padding: 10px 14px; background: #f8fafc; border-radius: 8px; overflow-x: auto; text-align: center; font-size: 1.08em; }
math { font-family: "Cambria Math", "STIX Two Math", "Latin Modern Math", serif; }
.table-wrap { overflow-x: auto; margin: 14px 0; }
table { border-collapse: collapse; width: 100%; font-size: 14px; }
th, td { border: 1px solid var(--border); padding: 8px 10px; text-align: left; }
th { background: #f8fafc; }
.inline-img { max-width: 100%; border-radius: 8px; border: 1px solid var(--border); margin: 10px 0; }
.inline-embed-card { margin: 18px 0; padding: 16px 18px; border: 1px solid #bfdbfe; border-left: 4px solid var(--accent); background: #f8fbff; border-radius: 10px; }
.inline-embed-card.embed-suggested { border-color: #d1d5db; border-left: 4px dashed #9ca3af; background: #f9fafb; }
.embed-head { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; margin-bottom: 6px; }
.embed-note { font-size: 13px; color: var(--muted); }
.embed-media video, .embed-media audio { width: 100%; margin-top: 8px; border-radius: 6px; }
.embed-details { margin-top: 10px; }
.embed-details > summary { cursor: pointer; color: var(--accent); font-weight: 600; font-size: 14px; padding: 4px 0; }
.pdf-frame { width: 100%; height: 540px; border: 1px solid var(--border); border-radius: 8px; margin-top: 8px; background: #fff; }
.quiz-item { background: #fff; border: 1px solid var(--border); border-radius: 8px; padding: 12px 14px; margin: 10px 0; }
.quiz-q { margin-bottom: 8px; font-size: 14px; }
.quiz-opts { display: flex; flex-direction: column; gap: 6px; }
.quiz-opt { text-align: left; padding: 8px 10px; border-radius: 6px; border: 1px solid var(--border); background: #f9fafb; cursor: pointer; font-size: 13.5px; }
.quiz-opt:hover { border-color: var(--accent); background: #eff6ff; }
.quiz-opt.picked-ok { border-color: #16a34a; background: #dcfce7; }
.quiz-opt.picked-bad { border-color: #dc2626; background: #fee2e2; }
.quiz-rationale { margin-top: 6px; font-size: 12.5px; color: #374151; border-top: 1px dashed rgba(0,0,0,0.12); padding-top: 4px; }
.quiz-hint { margin-top: 6px; font-size: 12.5px; color: var(--muted); }
.fc-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(240px, 1fr)); gap: 10px; margin-top: 8px; }
.fc-card { background: #fff; border: 1px solid var(--border); border-radius: 8px; padding: 12px; cursor: pointer; }
.fc-card:hover { border-color: var(--accent); }
.fc-idx { font-size: 11px; color: var(--muted); margin-bottom: 4px; }
.fc-front { font-weight: 600; font-size: 14px; }
.fc-back { display: none; margin-top: 8px; padding: 8px; border-radius: 6px; background: #ecfdf5; color: #065f46; font-size: 13.5px; }
.fc-card.flipped .fc-back { display: block; }
.mm-root, .mm-list { list-style: none; margin: 4px 0; padding-left: 18px; border-left: 2px solid #dbeafe; }
.mm-root { padding-left: 0; border-left: none; }
.mm-branch, .mm-leaf { margin: 4px 0; }
summary.mm-node { cursor: pointer; font-weight: 600; padding: 3px 8px; border-radius: 6px; background: #fff; border: 1px solid var(--border); display: inline-block; font-size: 13.5px; }
.mm-leaf .mm-node { display: inline-block; padding: 2px 8px; background: #fff; border: 1px solid var(--border); border-radius: 6px; font-size: 13px; }
.mm-cnt { font-weight: 400; font-size: 11px; color: var(--muted); }
.media-section { margin-top: 28px; }
.media-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(300px, 1fr)); gap: 16px; margin-top: 14px; }
.media-card { background: var(--card); border: 1px solid var(--border); border-radius: 10px; padding: 14px; }
.media-badge { display: inline-block; font-size: 12px; padding: 2px 8px; border-radius: 999px; background: #eff6ff; color: #1d4ed8; }
.badge-muted { background: #e5e7eb; color: #4b5563; }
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
    asset_index: LocalAssetIndex | None = None,
    nb_dir: Path | None = None,
    suggested_meta: dict[str, dict[str, Any]] | None = None,
) -> None:
    """Create a standalone 100% offline HTML page for a Report or Note with MathML & in-place embeds."""
    raw_md = md_path.read_text(encoding="utf-8", errors="replace")
    body_md = strip_offline_assets_block(raw_md)
    body_html = markdown_to_html_body(
        body_md,
        current_folder=current_folder,
        asset_index=asset_index,
        nb_dir=nb_dir,
        suggested_meta=suggested_meta,
    )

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
  <script>
    function nlmQuizPick(btn) {{
      var box = btn.closest('.quiz-item');
      if (!box) return;
      box.querySelectorAll('.quiz-opt').forEach(function(b) {{
        b.classList.remove('picked-ok', 'picked-bad');
        var r = b.querySelector('.quiz-rationale');
        if (r) r.style.display = (b === btn || b.dataset.ok === '1') ? 'block' : 'none';
        if (b.dataset.ok === '1') b.classList.add('picked-ok');
      }});
      if (btn.dataset.ok !== '1') btn.classList.add('picked-bad');
    }}
  </script>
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


def _render_text_with_mathml(text: str) -> str:
    """Escape plain text while rendering inline $...$ and $$...$$ LaTeX as offline MathML."""
    if not text:
        return ""
    pattern = re.compile(r"(\$\$[\s\S]+?\$\$|\$[^$\n]+?\$)")
    out: list[str] = []
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            out.append(html.escape(text[pos : m.start()]))
        tok = m.group(0)
        if tok.startswith("$$") and tok.endswith("$$"):
            out.append(f'<div class="math-block">{latex_to_mathml(tok[2:-2], display=True)}</div>')
        else:
            out.append(latex_to_mathml(tok[1:-1], display=False))
        pos = m.end()
    if pos < len(text):
        out.append(html.escape(text[pos:]))
    return "".join(out)


def _extract_flashcard_text(val: Any) -> str:
    """Extract clean text from string or nested flashcardContentBlock dict/list."""
    if val is None:
        return ""
    if isinstance(val, str):
        return val.strip()
    if isinstance(val, dict):
        blocks = val.get("flashcardContentBlock")
        if isinstance(blocks, list):
            parts = [_extract_flashcard_text(b) for b in blocks]
            return "\n".join(p for p in parts if p).strip()
        for key in ("content", "text", "latex", "value", "markdown"):
            if key in val and val[key]:
                return _extract_flashcard_text(val[key])
        return ""
    if isinstance(val, list):
        parts = [_extract_flashcard_text(item) for item in val]
        return "\n".join(p for p in parts if p).strip()
    return str(val).strip()


def extract_flashcard_pairs(json_path: Path) -> list[tuple[str, str]]:
    """Load (front, back) text pairs from a NotebookLM flashcard JSON file."""
    try:
        payload = json.loads(json_path.read_text(encoding="utf-8"))
    except Exception:
        return []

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
        raw_front = (
            card.get("front")
            or card.get("f")
            or card.get("question")
            or card.get("q")
            or card.get("term")
            or card.get("prompt")
            or ""
        )
        raw_back = (
            card.get("back")
            or card.get("b")
            or card.get("answer")
            or card.get("a")
            or card.get("definition")
            or card.get("explanation")
            or ""
        )
        front = _extract_flashcard_text(raw_front)
        back = _extract_flashcard_text(raw_back)
        if front or back:
            rows.append((front, back))
    return rows


def export_flashcards_csv(json_path: Path, csv_path: Path) -> bool:
    """Parse NotebookLM flashcard JSON into an Excel/Anki-friendly utf-8-sig CSV."""
    rows = extract_flashcard_pairs(json_path)
    if not rows:
        return False

    csv_path.parent.mkdir(parents=True, exist_ok=True)
    with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["Front_问题", "Back_答案"])
        writer.writerows(rows)
    return True


def extract_mindmap_tree_from_v9rmvd(payload: Any) -> dict[str, Any] | None:
    """Extract hierarchical mindmap JSON ({name, children}) from v9rmvd RPC or saved JSON."""
    if isinstance(payload, dict):
        if "name" in payload and isinstance(payload.get("children"), list):
            return payload
        if "payload" in payload:
            res = extract_mindmap_tree_from_v9rmvd(payload.get("payload"))
            if res is not None:
                return res

    html_blobs: list[str] = []

    def find_html(node: Any, depth: int = 0) -> None:
        if depth > 6 or node is None:
            return
        if isinstance(node, str) and "data-app-data" in node:
            html_blobs.append(node)
        elif isinstance(node, list):
            for it in node:
                find_html(it, depth + 1)

    find_html(payload)
    for blob in html_blobs:
        m = re.search(r'data-app-data="([^"]+)"', blob)
        if not m:
            continue
        try:
            decoded = json.loads(html.unescape(m.group(1)))
            if isinstance(decoded, dict) and ("name" in decoded or "children" in decoded):
                return decoded
        except Exception:
            continue
    return None


def mindmap_tree_to_markdown(tree: dict[str, Any], title: str) -> str:
    """Convert a {name, children} mindmap tree into a clean indented Markdown outline."""
    lines = [f"# {title}", ""]

    def walk(node: dict[str, Any], depth: int) -> None:
        name = str(node.get("name") or "").strip()
        if name:
            if depth == 0:
                lines.append(f"## {name}")
                lines.append("")
            else:
                indent = "  " * (depth - 1)
                lines.append(f"{indent}- {name}")
        for child in node.get("children") or []:
            if isinstance(child, dict):
                walk(child, depth + 1)

    walk(tree, 0)
    return "\n".join(lines).rstrip() + "\n"


def render_mindmap_tree_html(tree: dict[str, Any], max_open_depth: int = 2) -> str:
    """Render an interactive collapsible HTML tree for a mindmap {name, children} dict."""
    def render_node(node: dict[str, Any], depth: int) -> str:
        label = _render_text_with_mathml(str(node.get("name") or ""))
        children = [c for c in (node.get("children") or []) if isinstance(c, dict)]
        if not children:
            return f'<li class="mm-leaf"><span class="mm-node">{label}</span></li>'
        open_attr = " open" if depth < max_open_depth else ""
        child_html = "".join(render_node(c, depth + 1) for c in children)
        return (
            f'<li class="mm-branch"><details{open_attr}>'
            f'<summary class="mm-node mm-lvl-{min(depth, 4)}">{label} <span class="mm-cnt">({len(children)})</span></summary>'
            f'<ul class="mm-list">{child_html}</ul>'
            f"</details></li>"
        )

    return f'<ul class="mm-root">{render_node(tree, 0)}</ul>'


def generate_mindmap_offline_html(
    tree: dict[str, Any],
    html_path: Path,
    title: str,
    current_folder: str,
    md_path: Path | None = None,
) -> None:
    """Generate a 100% offline interactive collapsible MindMap HTML page."""
    portal_rel = html.escape(encode_md_url(relative_posix_path(current_folder, "00_离线浏览总入口.html")), quote=True)
    buttons = [f'<a class="btn btn-primary" href="{portal_rel}">← 返回离线总入口</a>']
    if md_path is not None and file_is_nonempty(md_path):
        buttons.append(f'<a class="btn" href="{html.escape(encode_md_url(md_path.name), quote=True)}">打开 Markdown 大纲</a>')

    tree_html = render_mindmap_tree_html(tree, max_open_depth=3)
    page = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{html.escape(title)} — 离线思维导图</title>
  <style>
    :root {{ --bg: #f6f8fb; --card: #fff; --text: #1f2937; --muted: #6b7280; --accent: #2563eb; --border: #e5e7eb; }}
    * {{ box-sizing: border-box; }}
    body {{ margin: 0; font-family: "Microsoft YaHei", "Segoe UI", system-ui, sans-serif; background: var(--bg); color: var(--text); line-height: 1.65; }}
    .topbar {{ position: sticky; top: 0; z-index: 20; background: #fff; border-bottom: 1px solid var(--border); padding: 12px 24px; display: flex; flex-wrap: wrap; gap: 10px; align-items: center; justify-content: space-between; }}
    .btn {{ display: inline-block; padding: 6px 12px; border-radius: 6px; border: 1px solid var(--border); background: #fff; color: var(--text); text-decoration: none; font-size: 13px; cursor: pointer; }}
    .btn:hover {{ border-color: var(--accent); color: var(--accent); }}
    .btn-primary {{ background: var(--accent); color: #fff; border-color: var(--accent); }}
    .container {{ max-width: 1080px; margin: 24px auto; padding: 0 16px 48px; }}
    .panel {{ background: var(--card); border: 1px solid var(--border); border-radius: 12px; padding: 24px 28px; }}
    .mm-root, .mm-list {{ list-style: none; margin: 6px 0; padding-left: 20px; border-left: 2px solid #dbeafe; }}
    .mm-root {{ padding-left: 0; border-left: none; }}
    .mm-branch, .mm-leaf {{ margin: 6px 0; }}
    summary.mm-node {{ cursor: pointer; font-weight: 600; padding: 4px 8px; border-radius: 6px; background: #f8fafc; display: inline-block; }}
    summary.mm-node:hover {{ background: #eff6ff; }}
    .mm-lvl-0 {{ background: #dbeafe !important; color: #1e3a8a; font-size: 16px; }}
    .mm-lvl-1 {{ background: #eff6ff !important; color: #1d4ed8; }}
    .mm-leaf .mm-node {{ display: inline-block; padding: 3px 8px; background: #fff; border: 1px solid var(--border); border-radius: 6px; }}
    .mm-cnt {{ font-weight: 400; font-size: 12px; color: var(--muted); }}
  </style>
</head>
<body>
  <div class="topbar">
    <div><strong>🧠 {html.escape(title)}</strong></div>
    <div style="display:flex;gap:8px;flex-wrap:wrap;">
      <button class="btn" type="button" onclick="document.querySelectorAll('details').forEach(d=>d.open=true)">全部展开</button>
      <button class="btn" type="button" onclick="document.querySelectorAll('details').forEach((d,i)=>d.open=(i===0))">全部折叠</button>
      {' '.join(buttons)}
    </div>
  </div>
  <div class="container">
    <div class="panel">{tree_html}</div>
  </div>
</body>
</html>
"""
    html_path.parent.mkdir(parents=True, exist_ok=True)
    html_path.write_text(page, encoding="utf-8")


def render_quiz_widget_html(questions: list[dict[str, Any]], widget_id: str) -> str:
    """Render an offline interactive quiz block (click to check answer + rationale)."""
    if not questions:
        return '<p class="muted">暂无题目数据。</p>'
    q_blocks: list[str] = []
    for idx, q in enumerate(questions, 1):
        q_text = _render_text_with_mathml(str(q.get("question") or ""))
        hint = str(q.get("hint") or "").strip()
        opts_html: list[str] = []
        for o_idx, opt in enumerate(q.get("answerOptions") or []):
            is_ok = "1" if opt.get("isCorrect") else "0"
            o_text = _render_text_with_mathml(str(opt.get("text") or ""))
            rat = _render_text_with_mathml(str(opt.get("rationale") or ""))
            letter = chr(65 + o_idx) if o_idx < 26 else str(o_idx + 1)
            opts_html.append(
                f'<button type="button" class="quiz-opt" data-ok="{is_ok}" '
                f'onclick="nlmQuizPick(this)">'
                f'<span class="quiz-letter">{letter}.</span> <span>{o_text}</span>'
                f'<div class="quiz-rationale" style="display:none">{rat}</div>'
                f"</button>"
            )
        hint_html = (
            f'<details class="quiz-hint"><summary>查看提示</summary><div>{_render_text_with_mathml(hint)}</div></details>'
            if hint
            else ""
        )
        q_blocks.append(
            f'<div class="quiz-item" id="{html.escape(widget_id, quote=True)}-q{idx}">'
            f'<div class="quiz-q"><strong>第 {idx} 题：</strong>{q_text}</div>'
            f'<div class="quiz-opts">{"".join(opts_html)}</div>'
            f'{hint_html}'
            f"</div>"
        )
    return f'<div class="quiz-widget">{"".join(q_blocks)}</div>'


def generate_quiz_offline_html(json_path: Path, html_path: Path, title: str, current_folder: str) -> bool:
    """Generate a standalone 100% offline interactive Quiz HTML page from JSON."""
    try:
        data = json.loads(json_path.read_text(encoding="utf-8"))
    except Exception:
        return False
    questions = data.get("questions") if isinstance(data, dict) else None
    if not isinstance(questions, list) or not questions:
        return False

    portal_rel = html.escape(encode_md_url(relative_posix_path(current_folder, "00_离线浏览总入口.html")), quote=True)
    md_path = json_path.with_suffix(".md")
    buttons = [f'<a class="btn btn-primary" href="{portal_rel}">← 返回离线总入口</a>']
    if file_is_nonempty(md_path):
        buttons.append(f'<a class="btn" href="{html.escape(encode_md_url(md_path.name), quote=True)}">打开 Markdown</a>')

    widget = render_quiz_widget_html(questions, "quiz-page")
    page = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{html.escape(title)} — 离线交互测验</title>
  <style>
    :root {{ --bg: #f6f8fb; --card: #fff; --text: #1f2937; --muted: #6b7280; --accent: #2563eb; --border: #e5e7eb; }}
    * {{ box-sizing: border-box; }}
    body {{ margin: 0; font-family: "Microsoft YaHei", "Segoe UI", system-ui, sans-serif; background: var(--bg); color: var(--text); line-height: 1.65; }}
    .topbar {{ position: sticky; top: 0; z-index: 20; background: #fff; border-bottom: 1px solid var(--border); padding: 12px 24px; display: flex; flex-wrap: wrap; gap: 10px; align-items: center; justify-content: space-between; }}
    .btn {{ display: inline-block; padding: 6px 12px; border-radius: 6px; border: 1px solid var(--border); background: #fff; color: var(--text); text-decoration: none; font-size: 13px; cursor: pointer; }}
    .btn-primary {{ background: var(--accent); color: #fff; border-color: var(--accent); }}
    .container {{ max-width: 920px; margin: 24px auto; padding: 0 16px 48px; }}
    .quiz-item {{ background: var(--card); border: 1px solid var(--border); border-radius: 10px; padding: 16px 20px; margin-bottom: 14px; }}
    .quiz-q {{ margin-bottom: 10px; font-size: 15px; }}
    .quiz-opts {{ display: flex; flex-direction: column; gap: 8px; }}
    .quiz-opt {{ text-align: left; padding: 10px 12px; border-radius: 8px; border: 1px solid var(--border); background: #f9fafb; cursor: pointer; font-size: 14px; }}
    .quiz-opt:hover {{ border-color: var(--accent); background: #eff6ff; }}
    .quiz-opt.picked-ok {{ border-color: #16a34a; background: #dcfce7; }}
    .quiz-opt.picked-bad {{ border-color: #dc2626; background: #fee2e2; }}
    .quiz-rationale {{ margin-top: 6px; font-size: 13px; color: #374151; border-top: 1px dashed rgba(0,0,0,0.12); padding-top: 6px; }}
    .quiz-hint {{ margin-top: 8px; font-size: 13px; color: var(--muted); }}
  </style>
</head>
<body>
  <div class="topbar">
    <div><strong>📝 {html.escape(title)}</strong>（共 {len(questions)} 题）</div>
    <div style="display:flex;gap:8px;flex-wrap:wrap;">{' '.join(buttons)}</div>
  </div>
  <div class="container">{widget}</div>
  <script>
    function nlmQuizPick(btn) {{
      var box = btn.closest('.quiz-item');
      box.querySelectorAll('.quiz-opt').forEach(function(b) {{
        b.classList.remove('picked-ok', 'picked-bad');
        var r = b.querySelector('.quiz-rationale');
        if (r) r.style.display = (b === btn || b.dataset.ok === '1') ? 'block' : 'none';
        if (b.dataset.ok === '1') b.classList.add('picked-ok');
      }});
      if (btn.dataset.ok !== '1') btn.classList.add('picked-bad');
    }}
  </script>
</body>
</html>
"""
    html_path.parent.mkdir(parents=True, exist_ok=True)
    html_path.write_text(page, encoding="utf-8")
    return True


def render_flashcards_widget_html(pairs: list[tuple[str, str]]) -> str:
    """Render an offline click-to-flip flashcards grid."""
    if not pairs:
        return '<p class="muted">暂无闪卡数据。</p>'
    cards: list[str] = []
    for idx, (front, back) in enumerate(pairs, 1):
        cards.append(
            f'<div class="fc-card" onclick="this.classList.toggle(\'flipped\')">'
            f'<div class="fc-idx">卡片 {idx} / {len(pairs)}（点击翻转）</div>'
            f'<div class="fc-front">{_render_text_with_mathml(front)}</div>'
            f'<div class="fc-back"><strong>答案：</strong>{_render_text_with_mathml(back)}</div>'
            f"</div>"
        )
    return f'<div class="fc-grid">{"".join(cards)}</div>'


def generate_flashcards_offline_html(json_path: Path, html_path: Path, title: str, current_folder: str) -> bool:
    """Generate a standalone 100% offline interactive Flashcards HTML page."""
    pairs = extract_flashcard_pairs(json_path)
    if not pairs:
        return False

    portal_rel = html.escape(encode_md_url(relative_posix_path(current_folder, "00_离线浏览总入口.html")), quote=True)
    csv_path = json_path.with_suffix(".csv")
    md_path = json_path.with_suffix(".md")
    buttons = [f'<a class="btn btn-primary" href="{portal_rel}">← 返回离线总入口</a>']
    if file_is_nonempty(csv_path):
        buttons.append(f'<a class="btn" href="{html.escape(encode_md_url(csv_path.name), quote=True)}">打开 CSV</a>')
    if file_is_nonempty(md_path):
        buttons.append(f'<a class="btn" href="{html.escape(encode_md_url(md_path.name), quote=True)}">打开 Markdown</a>')

    widget = render_flashcards_widget_html(pairs)
    page = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{html.escape(title)} — 离线闪卡</title>
  <style>
    :root {{ --bg: #f6f8fb; --card: #fff; --text: #1f2937; --muted: #6b7280; --accent: #2563eb; --border: #e5e7eb; }}
    * {{ box-sizing: border-box; }}
    body {{ margin: 0; font-family: "Microsoft YaHei", "Segoe UI", system-ui, sans-serif; background: var(--bg); color: var(--text); line-height: 1.65; }}
    .topbar {{ position: sticky; top: 0; z-index: 20; background: #fff; border-bottom: 1px solid var(--border); padding: 12px 24px; display: flex; flex-wrap: wrap; gap: 10px; align-items: center; justify-content: space-between; }}
    .btn {{ display: inline-block; padding: 6px 12px; border-radius: 6px; border: 1px solid var(--border); background: #fff; color: var(--text); text-decoration: none; font-size: 13px; cursor: pointer; }}
    .btn-primary {{ background: var(--accent); color: #fff; border-color: var(--accent); }}
    .container {{ max-width: 1040px; margin: 24px auto; padding: 0 16px 48px; }}
    .fc-grid {{ display: grid; grid-template-columns: repeat(auto-fill, minmax(300px, 1fr)); gap: 14px; }}
    .fc-card {{ background: var(--card); border: 1px solid var(--border); border-radius: 10px; padding: 16px; cursor: pointer; transition: border-color .15s; }}
    .fc-card:hover {{ border-color: var(--accent); }}
    .fc-idx {{ font-size: 12px; color: var(--muted); margin-bottom: 8px; }}
    .fc-front {{ font-weight: 600; font-size: 15px; }}
    .fc-back {{ display: none; margin-top: 12px; padding-top: 10px; border-top: 1px dashed var(--border); color: #065f46; background: #ecfdf5; padding: 10px; border-radius: 6px; }}
    .fc-card.flipped .fc-back {{ display: block; }}
  </style>
</head>
<body>
  <div class="topbar">
    <div><strong>🗂️ {html.escape(title)}</strong>（共 {len(pairs)} 张）</div>
    <div style="display:flex;gap:8px;flex-wrap:wrap;">
      <button class="btn" type="button" onclick="document.querySelectorAll('.fc-card').forEach(c=>c.classList.add('flipped'))">全部翻面</button>
      <button class="btn" type="button" onclick="document.querySelectorAll('.fc-card').forEach(c=>c.classList.remove('flipped'))">全部隐藏</button>
      {' '.join(buttons)}
    </div>
  </div>
  <div class="container">{widget}</div>
</body>
</html>
"""
    html_path.parent.mkdir(parents=True, exist_ok=True)
    html_path.write_text(page, encoding="utf-8")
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


def find_rpc_caller(client: Any) -> Any | None:
    """Locate an internal async rpc_call method on the notebooklm-py client if available."""
    candidates = [
        getattr(getattr(client, "artifacts", None), "_core", None),
        getattr(client, "_core", None),
        getattr(getattr(getattr(client, "artifacts", None), "_web", None), "_core", None),
        getattr(client, "artifacts", None),
        client,
    ]
    for obj in candidates:
        if obj is not None and callable(getattr(obj, "rpc_call", None)):
            return obj.rpc_call
    return None


def resolve_rpc_method(attr_name: str, fallback_id: str) -> Any:
    """Resolve RPCMethod enum member when present, else fall back to raw batchexecute ID."""
    for mod_name in ("notebooklm.rpc", "notebooklm.rpc.types"):
        try:
            rpc_mod = __import__(mod_name, fromlist=["RPCMethod"])
            rpc_enum = getattr(rpc_mod, "RPCMethod", None)
            if rpc_enum is not None and hasattr(rpc_enum, attr_name):
                return getattr(rpc_enum, attr_name)
        except Exception:
            continue
    return fallback_id


def _index_raw_artifact_rows(node: Any, out: dict[str, Any]) -> None:
    """Recursively extract [artifact_id, title, type_code, ...] rows from gArtLc response."""
    if not isinstance(node, (list, tuple)):
        return
    if (
        len(node) >= 3
        and isinstance(node[0], str)
        and UUID_RE.fullmatch(node[0].strip())
        and isinstance(node[2], int)
    ):
        out[node[0].strip()] = list(node)
        return
    for item in node:
        if isinstance(item, (list, tuple)):
            _index_raw_artifact_rows(item, out)


async def fetch_raw_artifacts_map(
    client: Any,
    notebook_id: str,
    retries: int,
    include_suggested: bool = False,
) -> dict[str, Any]:
    """Fetch raw RPC artifact rows keyed by artifact ID (best-effort, never raises)."""
    try:
        rpc_call = find_rpc_caller(client)
        if include_suggested and rpc_call is not None:
            method = resolve_rpc_method("LIST_ARTIFACTS", "gArtLc")
            params_all = [[2], notebook_id, ""]

            async def _call_all() -> Any:
                try:
                    return await rpc_call(method, params_all, source_path=f"/notebook/{notebook_id}")
                except TypeError:
                    return await rpc_call(method, params_all)

            try:
                raw_all = await retry_async(f"rpc.gArtLc.all:{notebook_id}", _call_all, max_retries=retries)
                out_all: dict[str, Any] = {}
                _index_raw_artifact_rows(raw_all, out_all)
                if out_all:
                    return out_all
            except Exception:
                pass

        artifacts_api = getattr(client, "artifacts", None)
        if artifacts_api is not None and callable(getattr(artifacts_api, "_list_raw", None)):
            raw_res = await retry_async(
                f"artifacts._list_raw:{notebook_id}",
                lambda: artifacts_api._list_raw(notebook_id),
                max_retries=retries,
            )
            out: dict[str, Any] = {}
            _index_raw_artifact_rows(raw_res, out)
            if out:
                return out

        if rpc_call is None:
            return {}
        method = resolve_rpc_method("LIST_ARTIFACTS", "gArtLc")
        params = [[2], notebook_id, 'NOT artifact.status = "ARTIFACT_STATUS_SUGGESTED"']

        async def _call() -> Any:
            try:
                return await rpc_call(method, params, source_path=f"/notebook/{notebook_id}")
            except TypeError:
                return await rpc_call(method, params)

        raw_res = await retry_async(f"rpc.gArtLc:{notebook_id}", _call, max_retries=retries)
        out = {}
        _index_raw_artifact_rows(raw_res, out)
        return out
    except Exception:
        return {}


def build_suggested_meta_from_rows(raw_rows_by_id: dict[str, Any]) -> dict[str, dict[str, Any]]:
    """Extract suggested (status=5) artifact metadata keyed by artifact UUID."""
    suggested: dict[str, dict[str, Any]] = {}
    for aid, row in raw_rows_by_id.items():
        if not isinstance(row, (list, tuple)) or len(row) <= 4:
            continue
        if row[4] != SUGGESTED_STATUS_CODE:
            continue
        title = str(row[1] or f"关联卡片 ({aid[:8]})")
        t_code = row[2] if isinstance(row[2], int) else None
        variant = get_raw_artifact_variant(None, row)
        dummy = type("_DummyArt", (), {"_artifact_type": t_code, "_variant": variant})()
        cat = normalize_artifact_kind(dummy, raw_type_code=t_code, raw_row=row)
        suggested[aid] = {
            "id": aid,
            "title": title,
            "type_code": t_code,
            "variant": variant,
            "category": cat,
            "status": SUGGESTED_STATUS_CODE,
        }
    return suggested


def load_suggested_meta(nb_dir: Path) -> dict[str, dict[str, Any]]:
    """Load saved 99_Raw_Metadata/artifacts_suggested_raw.json if present."""
    p = nb_dir / "99_Raw_Metadata" / "artifacts_suggested_raw.json"
    if not file_is_nonempty(p):
        return {}
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            return data
    except Exception:
        pass
    return {}


async def fetch_interactive_artifact_payload(client: Any, notebook_id: str, art_id: str) -> Any:
    """Fetch interactive HTML / structured payload for an artifact via v9rmvd RPC or SDK helper."""
    rpc_call = find_rpc_caller(client)
    if rpc_call is not None:
        method = resolve_rpc_method("GET_INTERACTIVE_HTML", "v9rmvd")
        try:
            try:
                res = await rpc_call(method, [art_id], source_path=f"/notebook/{notebook_id}")
            except TypeError:
                res = await rpc_call(method, [art_id])
            if res is not None:
                return res
        except Exception:
            pass

    artifacts_api = getattr(client, "artifacts", None)
    if artifacts_api is not None and callable(getattr(artifacts_api, "_get_artifact_content", None)):
        try:
            return await artifacts_api._get_artifact_content(notebook_id, art_id)
        except Exception:
            pass
    return None


class SimpleHTMLToMarkdown(HTMLParser):
    """Stdlib HTML-to-Markdown converter ignoring scripts/styles and preserving structure."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.parts: list[str] = []
        self.app_data_blobs: list[str] = []
        self._skip_depth = 0
        self._in_pre = False
        self._link_href: str | None = None
        self._link_text: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        tag_l = tag.lower()
        attr_map = dict(attrs)
        app_data = attr_map.get("data-app-data")
        if app_data:
            self.app_data_blobs.append(app_data)

        if tag_l in {"script", "style", "noscript"}:
            self._skip_depth += 1
            return
        if self._skip_depth > 0:
            return

        if tag_l in {"h1", "h2", "h3", "h4", "h5", "h6"}:
            lvl = min(int(tag_l[1]), 4)
            self.parts.append(f"\n\n{'#' * lvl} ")
        elif tag_l == "p":
            self.parts.append("\n\n")
        elif tag_l == "br":
            self.parts.append("\n")
        elif tag_l == "li":
            self.parts.append("\n- ")
        elif tag_l == "blockquote":
            self.parts.append("\n\n> ")
        elif tag_l == "pre":
            self._in_pre = True
            self.parts.append("\n\n```\n")
        elif tag_l == "code" and not self._in_pre:
            self.parts.append("`")
        elif tag_l in {"strong", "b"}:
            self.parts.append("**")
        elif tag_l == "a":
            self._link_href = attr_map.get("href") or ""
            self._link_text = []
        elif tag_l == "img":
            src = (attr_map.get("src") or "").strip()
            alt = (attr_map.get("alt") or "图片").strip()
            if src:
                self.parts.append(f"\n![{alt}]({src})\n")

    def handle_endtag(self, tag: str) -> None:
        tag_l = tag.lower()
        if tag_l in {"script", "style", "noscript"}:
            if self._skip_depth > 0:
                self._skip_depth -= 1
            return
        if self._skip_depth > 0:
            return

        if tag_l in {"h1", "h2", "h3", "h4", "h5", "h6", "p", "blockquote"}:
            self.parts.append("\n")
        elif tag_l == "pre":
            self._in_pre = False
            self.parts.append("\n```\n")
        elif tag_l == "code" and not self._in_pre:
            self.parts.append("`")
        elif tag_l in {"strong", "b"}:
            self.parts.append("**")
        elif tag_l == "a" and self._link_href is not None:
            label = "".join(self._link_text).strip() or self._link_href
            href = self._link_href.strip()
            self._link_href = None
            self._link_text = []
            if href:
                self.parts.append(f"[{label}]({href})")
            else:
                self.parts.append(label)

    def handle_data(self, data: str) -> None:
        if self._skip_depth > 0:
            return
        if self._link_href is not None:
            self._link_text.append(data)
            return
        if self._in_pre:
            self.parts.append(data)
        else:
            collapsed = re.sub(r"[ \t\r\n]+", " ", data)
            if collapsed:
                self.parts.append(collapsed)

    def get_markdown(self) -> str:
        raw = "".join(self.parts)
        raw = re.sub(r"\n{3,}", "\n\n", raw)
        return raw.strip()


def _looks_like_html(text: str) -> bool:
    low = text.lstrip()[:300].lower()
    return any(
        tok in low
        for tok in ("<!doctype html", "<html", "<article", "<section", "<div", "<h1", "<h2", "<p>")
    )


def _looks_like_prose_or_md(text: str) -> bool:
    s = text.strip()
    if not s or _looks_like_html(s):
        return False
    if s.startswith(("{", "[", "http://", "https://", "data:")):
        return False
    if UUID_RE.fullmatch(s):
        return False
    if re.fullmatch(r"[A-Za-z0-9+/=_-]{40,}", s):
        return False
    if re.search(r"[\u4e00-\u9fff]", s):
        return len(s) >= 8
    return len(s) >= 20 and bool(re.search(r"\s", s))


def _wrap_inline_style(text: str, marker: str) -> str:
    """Wrap non-empty text with Markdown inline marker while keeping outer whitespace outside."""
    if not text or not text.strip():
        return text
    lead_len = len(text) - len(text.lstrip())
    trail_len = len(text) - len(text.rstrip())
    lead = text[:lead_len]
    trail = text[len(text) - trail_len :] if trail_len else ""
    core = text[lead_len : len(text) - trail_len if trail_len else len(text)]
    return f"{lead}{marker}{core}{marker}{trail}"


def render_ast_run(run: Any) -> tuple[str, bool]:
    """Render a single NotebookLM interactive report AST run.

    Returns (rendered_text, is_display_math).
    """
    if not isinstance(run, list) or len(run) < 3:
        return "", False
    payload = run[2]
    if not isinstance(payload, list) or not payload:
        return "", False
    text = payload[0]
    if not isinstance(text, str):
        return "", False

    style = payload[1] if len(payload) > 1 and isinstance(payload[1], list) else []
    math_flag = style[9] if len(style) > 9 else None
    is_code = len(style) > 7 and style[7] is True
    is_bold = len(style) > 0 and style[0] is True
    is_italic = len(style) > 1 and style[1] is True

    if math_flag == 2:
        expr = text.strip()
        return (expr, True) if expr else ("", False)

    if math_flag == 1:
        expr = text.strip()
        if not expr:
            return text, False
        lead_len = len(text) - len(text.lstrip())
        trail_len = len(text) - len(text.rstrip())
        lead = text[:lead_len]
        trail = text[len(text) - trail_len :] if trail_len else ""
        return f"{lead}${expr}${trail}", False

    if is_code:
        lead_len = len(text) - len(text.lstrip())
        trail_len = len(text) - len(text.rstrip())
        lead = text[:lead_len]
        trail = text[len(text) - trail_len :] if trail_len else ""
        core = text[lead_len : len(text) - trail_len if trail_len else len(text)]
        if "`" in core:
            return f"{lead}`` {core} ``{trail}", False
        return f"{lead}`{core}`{trail}", False

    out = text
    if is_bold and is_italic:
        out = _wrap_inline_style(out, "***")
    elif is_bold:
        out = _wrap_inline_style(out, "**")
    elif is_italic:
        out = _wrap_inline_style(out, "*")
    return out, False


def _locate_interactive_ast_nodes(payload: Any) -> list[Any] | None:
    """Locate doc[34][0][0][0] AST node list from a v9rmvd payload or raw_row."""
    candidates: list[Any] = []
    if isinstance(payload, list):
        if payload and isinstance(payload[0], list):
            candidates.append(payload[0])
        candidates.append(payload)

    for doc in candidates:
        if not isinstance(doc, list) or len(doc) <= 34:
            continue
        d34 = doc[34]
        if not isinstance(d34, list) or not d34:
            continue
        layer1 = d34[0]
        if not isinstance(layer1, list) or not layer1:
            continue
        layer2 = layer1[0]
        if not isinstance(layer2, list) or not layer2:
            continue
        nodes = layer2[0]
        if isinstance(nodes, list) and nodes:
            return nodes
    return None


def parse_interactive_report_ast(payload: Any, title: str) -> tuple[str, list[str]] | None:
    """Parse NotebookLM interactive report (type=11) rich-text AST into lossless Markdown + ordered embed UUIDs."""
    nodes = _locate_interactive_ast_nodes(payload)
    if not nodes:
        return None

    blocks: list[tuple[str, str]] = []  # (kind: 'list'|'other', markdown_text)
    embedded_uuids: list[str] = []
    seen_embed_uuids: set[str] = set()

    for node in nodes:
        if not isinstance(node, list):
            continue

        # Embedded Studio card node: len >= 13 and node[12] == [uuid, ...]
        if (
            len(node) >= 13
            and isinstance(node[12], list)
            and node[12]
            and isinstance(node[12][0], str)
            and UUID_RE.fullmatch(node[12][0].strip())
        ):
            uid = node[12][0].strip()
            uid_l = uid.lower()
            if uid_l not in seen_embed_uuids:
                seen_embed_uuids.add(uid_l)
                embedded_uuids.append(uid)
            blocks.append(("other", f"<!-- NLM_EMBED:{uid} -->"))
            continue

        # Horizontal rule node: len == 12 and node[2] is None
        if len(node) == 12 and node[2] is None:
            blocks.append(("other", "---"))
            continue

        # Rich-text block node: [start, end, [runs, meta?, ..., list_meta?]]
        if len(node) < 3 or not isinstance(node[2], list) or not node[2]:
            continue

        body = node[2]
        runs = body[0]
        if not isinstance(runs, list):
            continue

        meta = body[1] if len(body) > 1 and isinstance(body[1], list) else []
        list_meta = body[3] if len(body) > 3 and isinstance(body[3], list) else None

        # Split runs into inline segments and display-math blocks preserving order
        segments: list[tuple[str, str]] = []  # ('inline' | 'display_math', text)
        inline_buf: list[str] = []
        for r in runs:
            txt, is_dm = render_ast_run(r)
            if not txt:
                continue
            if is_dm:
                joined_inline = "".join(inline_buf).strip()
                if joined_inline:
                    segments.append(("inline", joined_inline))
                inline_buf = []
                segments.append(("display_math", txt))
            else:
                inline_buf.append(txt)
        tail_inline = "".join(inline_buf).strip()
        if tail_inline:
            segments.append(("inline", tail_inline))

        if not segments:
            continue

        # 1) List item
        if list_meta and len(list_meta) >= 4 and isinstance(list_meta[3], dict):
            indent_lvl = list_meta[2] if isinstance(list_meta[2], int) and list_meta[2] >= 0 else 0
            indent = "  " * indent_lvl
            props = list_meta[3]
            list_type = props.get("102")
            raw_marker = str(props.get("101") or "").strip()
            if list_type == 2:
                marker = raw_marker if raw_marker else "1."
                if marker.isdigit():
                    marker = f"{marker}."
                prefix = f"{indent}{marker}"
            else:
                prefix = f"{indent}-"

            first_kind, first_val = segments[0]
            if first_kind == "display_math" and len(segments) == 1:
                item_lines = [f"{prefix} $${first_val}$$"]
            else:
                if first_kind == "display_math":
                    item_lines = [f"{prefix} $${first_val}$$"]
                else:
                    item_lines = [f"{prefix} {first_val}"]
                for skind, sval in segments[1:]:
                    if skind == "display_math":
                        item_lines.append(f"{indent}  $$")
                        item_lines.append(f"{indent}  {sval}")
                        item_lines.append(f"{indent}  $$")
                    else:
                        item_lines.append(f"{indent}  {sval}")
            blocks.append(("list", "\n".join(item_lines)))
            continue

        # 2) Heading
        heading_code = meta[1] if len(meta) > 1 and isinstance(meta[1], int) else None
        heading_map = {5: "##", 6: "###", 7: "####", 8: "#####"}
        if heading_code in heading_map:
            heading_text = " ".join(sval for _, sval in segments).strip()
            if heading_text:
                blocks.append(("other", f"{heading_map[heading_code]} {heading_text}"))
            continue

        # 3) Callout / Blockquote
        is_quote = len(meta) > 2 and meta[2] is True
        if is_quote:
            q_lines: list[str] = []
            for skind, sval in segments:
                if skind == "display_math":
                    q_lines.append("> $$")
                    q_lines.append(f"> {sval}")
                    q_lines.append("> $$")
                else:
                    q_lines.append(f"> {sval}")
            blocks.append(("other", "\n".join(q_lines)))
            continue

        # 4) Standard paragraph (may contain inline text + display math blocks)
        for skind, sval in segments:
            if skind == "display_math":
                blocks.append(("other", f"$$\n{sval}\n$$"))
            else:
                blocks.append(("other", sval))

    if not blocks:
        return None

    # Deduplicate redundant leading title line if identical to report title
    first_kind, first_txt = blocks[0]
    if first_kind == "other" and normalize_title_key(first_txt.lstrip("# ")) == normalize_title_key(title):
        if not first_txt.lstrip().startswith("# "):
            blocks = blocks[1:]

    out_parts: list[str] = []
    prev_kind: str | None = None
    for kind, txt in blocks:
        if not out_parts:
            out_parts.append(txt)
        elif prev_kind == "list" and kind == "list":
            out_parts.append("\n" + txt)
        else:
            out_parts.append("\n\n" + txt)
        prev_kind = kind

    body = "".join(out_parts).strip()
    if not body:
        return None
    if not body.lstrip().startswith("# "):
        body = f"# {title}\n\n{body}"
    return body.rstrip() + "\n", embedded_uuids


def extract_interactive_report_content(
    payload: Any,
    raw_row: Any,
    title: str,
    nb_id: str,
    art_id: str,
) -> tuple[str, str | None, list[str]]:
    """Extract Markdown text, raw HTML, and embedded artifact UUIDs from RPC payload."""
    # Prefer lossless rich-text AST extraction (type=11 Interactive Reports)
    ast_res = parse_interactive_report_ast(payload, title)
    if ast_res is None and raw_row is not None:
        ast_res = parse_interactive_report_ast(raw_row, title)
    if ast_res is not None:
        md_ast, embed_uuids = ast_res
        return md_ast, None, embed_uuids

    html_candidates: list[str] = []
    text_blocks: list[str] = []
    seen_texts: set[str] = set()

    def walk(node: Any, depth: int = 0) -> None:
        if depth > 12 or node is None:
            return
        if isinstance(node, str):
            s = node.strip()
            if not s:
                return
            if (s.startswith("{") or s.startswith("[")) and len(s) > 2:
                try:
                    parsed = json.loads(s)
                    walk(parsed, depth + 1)
                    return
                except Exception:
                    pass
            if _looks_like_html(s):
                html_candidates.append(s)
                return
            if _looks_like_prose_or_md(s) and s not in seen_texts:
                seen_texts.add(s)
                text_blocks.append(s)
        elif isinstance(node, (list, tuple)):
            for item in node:
                walk(item, depth + 1)
        elif isinstance(node, dict):
            for val in node.values():
                walk(val, depth + 1)

    walk(payload)
    if raw_row is not None:
        walk(raw_row)

    best_html: str | None = max(html_candidates, key=len) if html_candidates else None
    md_parts: list[str] = []

    if best_html:
        parser = SimpleHTMLToMarkdown()
        try:
            parser.feed(best_html)
            parser.close()
        except Exception:
            pass
        for blob in parser.app_data_blobs:
            walk(blob)
        converted = parser.get_markdown()
        if converted:
            md_parts.append(converted)

    if not md_parts and text_blocks:
        md_parts.extend(text_blocks)

    body = "\n\n".join(p for p in md_parts if p).strip()
    if not body:
        return "", best_html, []

    if not body.lstrip().startswith("#"):
        body = f"# {title}\n\n{body}"

    return body.rstrip() + "\n", best_html, []


async def download_report_smart(
    client: Any,
    nb_id: str,
    art_id: str,
    title: str,
    raw_type_code: int | None,
    raw_row: Any,
    write_path: Path,
    nb_dir: Path,
    stem: str,
) -> None:
    """Download standard reports via SDK or Interactive Reports (type_code=11) via v9rmvd."""
    if raw_type_code != 11:
        try:
            await client.artifacts.download_report(nb_id, str(write_path), artifact_id=art_id)
            if file_is_nonempty(write_path):
                return
        except Exception:
            pass

    payload = await fetch_interactive_artifact_payload(client, nb_id, art_id)
    if payload is not None:
        write_json(nb_dir / "99_Raw_Metadata" / "interactive_raw" / f"{stem}.json", payload)

    md_text, raw_html, _refs = extract_interactive_report_content(payload, raw_row, title, nb_id, art_id)
    if raw_html:
        raw_html_path = nb_dir / FOLDER_MAP["report"] / f"{stem}_google_raw.html"
        raw_html_path.parent.mkdir(parents=True, exist_ok=True)
        raw_html_path.write_text(raw_html, encoding="utf-8")

    if md_text:
        write_path.write_text(md_text, encoding="utf-8")
        return

    if raw_type_code == 11:
        try:
            await client.artifacts.download_report(nb_id, str(write_path), artifact_id=art_id)
            if file_is_nonempty(write_path):
                return
        except Exception:
            pass

    fallback_obj = payload if payload is not None else raw_row
    if fallback_obj is not None:
        dumped = json.dumps(fallback_obj, ensure_ascii=False, indent=2, default=safe_json_default)
        write_path.write_text(f"# {title}\n\n```json\n{dumped}\n```\n", encoding="utf-8")


async def download_mindmap_smart(
    client: Any,
    nb_id: str,
    art_id: str,
    title: str,
    raw_type_code: int | None,
    write_path: Path,
) -> None:
    """Download MindMap JSON via v9rmvd (type=4, variant=4) or SDK download_mind_map (type=5)."""
    if raw_type_code == 4:
        payload = await fetch_interactive_artifact_payload(client, nb_id, art_id)
        tree = extract_mindmap_tree_from_v9rmvd(payload)
        if tree is not None:
            write_json(write_path, tree)
            return
        if payload is not None:
            write_json(write_path, payload)
            return

    try:
        await client.artifacts.download_mind_map(nb_id, str(write_path), artifact_id=art_id)
        if file_is_nonempty(write_path):
            return
    except Exception:
        payload = await fetch_interactive_artifact_payload(client, nb_id, art_id)
        tree = extract_mindmap_tree_from_v9rmvd(payload)
        if tree is not None:
            write_json(write_path, tree)
            return
        raise


async def download_unknown_smart(
    client: Any,
    nb_id: str,
    art_id: str,
    title: str,
    raw_type_code: int | None,
    raw_row: Any,
    artifact: Any,
    write_path: Path,
) -> None:
    """Preserve any future unmapped NotebookLM artifact type as JSON (and MD if text exists)."""
    payload = await fetch_interactive_artifact_payload(client, nb_id, art_id)
    record_obj = {
        "id": art_id,
        "title": title,
        "raw_type_code": raw_type_code,
        "artifact": artifact,
        "raw_row": raw_row,
        "payload": payload,
    }
    write_json(write_path, record_obj)
    md_text, _raw_html, _refs = extract_interactive_report_content(payload, raw_row, title, nb_id, art_id)
    if md_text:
        clean_name = write_path.name[:-5] if write_path.name.endswith(".part") else write_path.name
        md_extra = write_path.with_name(f"{Path(clean_name).stem}.md")
        md_extra.write_text(md_text, encoding="utf-8")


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
            if category == "slides" and file_format == "pptx" and is_non_retryable_error(exc):
                print(f"  [跳过] [slides] {title} (pptx): 谷歌端未提供 PPTX 源（已改用同目录 PDF）")
                return AuditRecord(category, title, artifact_id, file_format, "not_available", rel_path, str(exc))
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
    raw_rows_by_id: dict[str, Any],
    args: argparse.Namespace,
    target_types: set[str],
    sem: asyncio.Semaphore,
    all_records: list[AuditRecord],
    md_doc_items: list[tuple[str, str, str, Path]],
    cached_not_available: set[tuple[str, str, str]] | None = None,
) -> tuple[list[Coroutine[Any, Any, AuditRecord]], list[tuple[str, str, Path]], set[str]]:
    """Build async download tasks and post-processing queues for all eligible artifacts."""
    tasks: list[Coroutine[Any, Any, AuditRecord]] = []
    post_flashcard_json_to_csv: list[tuple[str, str, Path]] = []
    seen_mindmap_ids: set[str] = set()
    na_cache = cached_not_available or set()

    for idx, art in enumerate(artifacts, start=1):
        art_id = str(getattr(art, "id", "") or f"art{idx}")
        raw_row = raw_rows_by_id.get(art_id)
        raw_code = get_raw_artifact_type_code(art, raw_row)
        category = normalize_artifact_kind(art, raw_type_code=raw_code, raw_row=raw_row)
        if category not in target_types:
            continue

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

        folder = FOLDER_MAP.get(category, "11_Unknown_Extra")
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
            if not args.force:
                existing = find_existing_local_file(dest, art_id, fmt)
                if existing is not None:
                    existing_rel = f"{folder}/{existing.name}"
                    all_records.append(
                        AuditRecord(category, title, art_id, fmt, "skipped_existing", existing_rel)
                    )
                    return existing
                if (category, art_id, fmt) in na_cache:
                    all_records.append(
                        AuditRecord(
                            category,
                            title,
                            art_id,
                            fmt,
                            "not_available",
                            rel,
                            "已缓存: 谷歌端无该格式",
                        )
                    )
                    return dest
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
                lambda p, a_id=art_id, t=title, rc=raw_code, rr=raw_row, st=stem: download_report_smart(
                    client=client,
                    nb_id=nb_id,
                    art_id=a_id,
                    title=t,
                    raw_type_code=rc,
                    raw_row=rr,
                    write_path=p,
                    nb_dir=nb_dir,
                    stem=st,
                ),
            )
            md_doc_items.append((category, title, art_id, md_dest))

        elif category == "unknown":
            add_job(
                "json",
                f"{stem}.json",
                lambda p, a_id=art_id, t=title, rc=raw_code, rr=raw_row, art_obj=art: download_unknown_smart(
                    client=client,
                    nb_id=nb_id,
                    art_id=a_id,
                    title=t,
                    raw_type_code=rc,
                    raw_row=rr,
                    artifact=art_obj,
                    write_path=p,
                ),
            )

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
                lambda p, a_id=art_id, t=title, rc=raw_code: download_mindmap_smart(
                    client=client,
                    nb_id=nb_id,
                    art_id=a_id,
                    title=t,
                    raw_type_code=rc,
                    write_path=p,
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
    suggested_meta: dict[str, dict[str, Any]] | None = None,
    fresh_md_paths: set[Path] | None = None,
    force_regen_derived: bool = False,
) -> int:
    """Run CSV/MindMap/Quiz/Flashcard offline exports, in-place link rewriting, DOCX/HTML generation, and audit."""
    regen_derived = bool(args.force or force_regen_derived)
    existing_keys = {(r.category, r.artifact_id, r.file_format.lower()) for r in all_records if r.artifact_id}

    # Step 1a: Flashcards JSON -> Excel/Anki utf-8-sig CSV
    for title, art_id, json_path in post_flashcard_json_to_csv:
        if not file_is_nonempty(json_path):
            continue
        csv_path = json_path.with_suffix(".csv")
        rel_csv = f"{FOLDER_MAP['flashcards']}/{csv_path.name}"
        if file_is_nonempty(csv_path) and not regen_derived:
            if ("flashcards", art_id, "csv") not in existing_keys:
                all_records.append(AuditRecord("flashcards", title, art_id, "csv", "skipped_existing", rel_csv))
                existing_keys.add(("flashcards", art_id, "csv"))
            continue
        try:
            if export_flashcards_csv(json_path, csv_path):
                all_records.append(AuditRecord("flashcards", title, art_id, "csv", "generated", rel_csv))
                existing_keys.add(("flashcards", art_id, "csv"))
        except Exception as exc:
            all_records.append(AuditRecord("flashcards", title, art_id, "csv", "failed", rel_csv, str(exc)))

    # Step 1b: MindMaps JSON -> Markdown outline + offline interactive HTML
    mindmap_records = [
        r for r in list(all_records)
        if r.category == "mindmap" and r.file_format.lower() == "json" and r.status in {"downloaded", "skipped_existing", "generated"}
    ]
    for rec in mindmap_records:
        json_path = nb_dir / rec.relative_path
        if not file_is_nonempty(json_path):
            continue
        try:
            raw_obj = json.loads(json_path.read_text(encoding="utf-8"))
        except Exception:
            continue
        tree = extract_mindmap_tree_from_v9rmvd(raw_obj)
        if tree is None:
            continue
        md_path = json_path.with_suffix(".md")
        rel_md = f"{FOLDER_MAP['mindmap']}/{md_path.name}"
        if not file_is_nonempty(md_path) or regen_derived:
            md_path.write_text(mindmap_tree_to_markdown(tree, rec.title), encoding="utf-8")
            if ("mindmap", rec.artifact_id, "md") not in existing_keys:
                all_records.append(AuditRecord("mindmap", rec.title, rec.artifact_id, "md", "generated", rel_md))
                existing_keys.add(("mindmap", rec.artifact_id, "md"))
        elif ("mindmap", rec.artifact_id, "md") not in existing_keys:
            all_records.append(AuditRecord("mindmap", rec.title, rec.artifact_id, "md", "skipped_existing", rel_md))
            existing_keys.add(("mindmap", rec.artifact_id, "md"))

        if args.offline_html:
            html_path = json_path.with_suffix(".html")
            rel_html = f"{FOLDER_MAP['mindmap']}/{html_path.name}"
            try:
                generate_mindmap_offline_html(
                    tree=tree,
                    html_path=html_path,
                    title=rec.title,
                    current_folder=FOLDER_MAP["mindmap"],
                    md_path=md_path,
                )
                if ("mindmap", rec.artifact_id, "html") not in existing_keys:
                    all_records.append(AuditRecord("mindmap", rec.title, rec.artifact_id, "html", "generated", rel_html))
                    existing_keys.add(("mindmap", rec.artifact_id, "html"))
            except Exception as exc:
                all_records.append(AuditRecord("mindmap", rec.title, rec.artifact_id, "html", "failed", rel_html, str(exc)))

    # Step 1c: Quizzes & Flashcards JSON -> standalone offline interactive HTML
    if args.offline_html:
        quiz_records = [
            r for r in list(all_records)
            if r.category == "quiz" and r.file_format.lower() == "json" and r.status in {"downloaded", "skipped_existing", "generated"}
        ]
        for rec in quiz_records:
            json_path = nb_dir / rec.relative_path
            if not file_is_nonempty(json_path):
                continue
            html_path = json_path.with_suffix(".html")
            rel_html = f"{FOLDER_MAP['quiz']}/{html_path.name}"
            if file_is_nonempty(html_path) and not regen_derived:
                if ("quiz", rec.artifact_id, "html") not in existing_keys:
                    all_records.append(AuditRecord("quiz", rec.title, rec.artifact_id, "html", "skipped_existing", rel_html))
                    existing_keys.add(("quiz", rec.artifact_id, "html"))
                continue
            try:
                if generate_quiz_offline_html(json_path, html_path, rec.title, FOLDER_MAP["quiz"]):
                    if ("quiz", rec.artifact_id, "html") not in existing_keys:
                        all_records.append(AuditRecord("quiz", rec.title, rec.artifact_id, "html", "generated", rel_html))
                        existing_keys.add(("quiz", rec.artifact_id, "html"))
            except Exception as exc:
                all_records.append(AuditRecord("quiz", rec.title, rec.artifact_id, "html", "failed", rel_html, str(exc)))

        fc_records = [
            r for r in list(all_records)
            if r.category == "flashcards" and r.file_format.lower() == "json" and r.status in {"downloaded", "skipped_existing", "generated"}
        ]
        for rec in fc_records:
            json_path = nb_dir / rec.relative_path
            if not file_is_nonempty(json_path):
                continue
            html_path = json_path.with_suffix(".html")
            rel_html = f"{FOLDER_MAP['flashcards']}/{html_path.name}"
            if file_is_nonempty(html_path) and not regen_derived:
                if ("flashcards", rec.artifact_id, "html") not in existing_keys:
                    all_records.append(AuditRecord("flashcards", rec.title, rec.artifact_id, "html", "skipped_existing", rel_html))
                    existing_keys.add(("flashcards", rec.artifact_id, "html"))
                continue
            try:
                if generate_flashcards_offline_html(json_path, html_path, rec.title, FOLDER_MAP["flashcards"]):
                    if ("flashcards", rec.artifact_id, "html") not in existing_keys:
                        all_records.append(AuditRecord("flashcards", rec.title, rec.artifact_id, "html", "generated", rel_html))
                        existing_keys.add(("flashcards", rec.artifact_id, "html"))
            except Exception as exc:
                all_records.append(AuditRecord("flashcards", rec.title, rec.artifact_id, "html", "failed", rel_html, str(exc)))

    # Step 2: Build complete local asset index across all downloaded & derived formats
    asset_index = build_local_asset_index(all_records)
    raw_md_dir = nb_dir / "99_Raw_Metadata" / "raw_markdown"
    matched_map: dict[Path, list[AssetGroup]] = {}
    rewrite_log_entries: list[dict[str, Any]] = []
    rewrite_events_total = 0

    downloaded_md_ids = {
        (r.category, r.artifact_id)
        for r in all_records
        if r.file_format.lower() == "md" and r.status == "downloaded"
    }
    fresh_set = {p.resolve() for p in (fresh_md_paths or set())}

    # Step 3: Preserve raw Markdown backups & rewrite embedded links/cards -> local relative paths
    for cat, title, item_id, md_path in md_doc_items:
        if not file_is_nonempty(md_path):
            continue
        raw_backup_path = raw_md_dir / f"{cat}_{md_path.name}"
        is_fresh = (cat, item_id) in downloaded_md_ids or md_path.resolve() in fresh_set
        if args.force or is_fresh or not file_is_nonempty(raw_backup_path):
            raw_backup_path.parent.mkdir(parents=True, exist_ok=True)
            raw_disk = md_path.read_text(encoding="utf-8", errors="replace")
            raw_backup_path.write_text(strip_offline_assets_block(raw_disk), encoding="utf-8")

        if args.rewrite_links:
            raw_source = raw_backup_path.read_text(encoding="utf-8", errors="replace")
            rewritten_md, matched_assets, events = rewrite_markdown_links_to_local(
                raw_source,
                current_folder=FOLDER_MAP[cat],
                asset_index=asset_index,
                suggested_meta=suggested_meta,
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

    # Step 4: Convert rewritten Reports & Notes Markdown -> Word (.docx) with OMML math & in-place cards
    docx_paths_by_md: dict[Path, Path] = {}
    if args.convert_docx and docx_available:
        for cat, title, item_id, md_path in md_doc_items:
            if not file_is_nonempty(md_path):
                continue
            docx_path = md_path.with_suffix(".docx")
            rel_docx = f"{FOLDER_MAP[cat]}/{docx_path.name}"
            if file_is_nonempty(docx_path) and not args.force and not args.rewrite_links and not regen_derived:
                all_records.append(AuditRecord(cat, title, item_id, "docx", "skipped_existing", rel_docx))
                docx_paths_by_md[md_path] = docx_path
                continue
            try:
                if convert_markdown_to_docx(
                    md_path,
                    docx_path,
                    current_folder=FOLDER_MAP[cat],
                    asset_index=asset_index,
                    nb_dir=nb_dir,
                    suggested_meta=suggested_meta,
                ):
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
                    asset_index=asset_index,
                    nb_dir=nb_dir,
                    suggested_meta=suggested_meta,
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

    raw_rows_by_id: dict[str, Any] = {}
    need_raw_rpc = any(
        normalize_artifact_kind(a) in {"unknown", "report"} or get_raw_artifact_type_code(a) in {4, 11}
        for a in artifacts
    )
    if need_raw_rpc or "report" in target_types:
        raw_rows_by_id = await fetch_raw_artifacts_map(client, nb_id, args.retries, include_suggested=True)

    suggested_meta = build_suggested_meta_from_rows(raw_rows_by_id) if raw_rows_by_id else {}
    if not suggested_meta and not args.dry_run:
        suggested_meta = load_suggested_meta(nb_dir)

    if not args.dry_run:
        raw_dir = nb_dir / "99_Raw_Metadata"
        write_json(raw_dir / "artifacts_raw.json", artifacts)
        if raw_rows_by_id:
            write_json(raw_dir / "artifacts_raw_rpc.json", raw_rows_by_id)
        if suggested_meta:
            write_json(raw_dir / "artifacts_suggested_raw.json", suggested_meta)
        if note_mind_maps:
            write_json(raw_dir / "note_mind_maps_raw.json", note_mind_maps)

    kind_counts: Counter[str] = Counter()
    interactive_report_count = 0
    unknown_type_codes: Counter[str] = Counter()
    for a in artifacts:
        a_id = str(getattr(a, "id", ""))
        raw_row = raw_rows_by_id.get(a_id)
        r_code = get_raw_artifact_type_code(a, raw_row)
        k = normalize_artifact_kind(a, raw_type_code=r_code, raw_row=raw_row)
        kind_counts[k] += 1
        if k == "report" and r_code == 11:
            interactive_report_count += 1
        elif k == "unknown":
            unknown_type_codes[str(r_code if r_code is not None else "none")] += 1

    print("Studio 资产扫描统计:")
    for k, cnt in sorted(kind_counts.items()):
        extra = ""
        if k == "report" and interactive_report_count > 0:
            extra = f" (含交互式报告 type=11: {interactive_report_count} 个)"
        print(f"  - {k:14s}: {cnt} 个{extra}")
    if unknown_type_codes:
        print(f"  [提示] 仍有未映射的 type_code: {dict(unknown_type_codes)}（将自动保存到 11_Unknown_Extra/）")
    if note_mind_maps:
        print(f"  - {'mindmap(note)':14s}: {len(note_mind_maps)} 个")

    sem = asyncio.Semaphore(max(1, args.concurrency))
    cached_na = set() if (args.force or args.dry_run) else load_cached_not_available(nb_dir)
    records_before_schedule = len(all_records)
    tasks, post_flashcard_json_to_csv, seen_mindmap_ids = schedule_artifact_jobs(
        client=client,
        nb_id=nb_id,
        nb_dir=nb_dir,
        artifacts=artifacts,
        raw_rows_by_id=raw_rows_by_id,
        args=args,
        target_types=target_types,
        sem=sem,
        all_records=all_records,
        md_doc_items=md_doc_items,
        cached_not_available=cached_na,
    )
    pre_status_counts = Counter(r.status for r in all_records[records_before_schedule:])
    pre_skipped = pre_status_counts.get("skipped_existing", 0)
    pre_cached_na = pre_status_counts.get("not_available", 0)
    if not args.dry_run:
        print(
            f"  下载前本地防重检查: 已存在跳过 {pre_skipped} 个"
            + (f" | 已知无该格式跳过 {pre_cached_na} 个" if pre_cached_na else "")
            + f" | 本次需联网下载 {len(tasks)} 个"
        )

    if tasks:
        print(f"\n开始并发下载 {len(tasks)} 个任务 (并发数: {args.concurrency})...")
        task_results = await asyncio.gather(*tasks)
        all_records.extend(task_results)
    elif not args.dry_run:
        print("\n[跳过] 所有目标文件本地均已存在或无需重复下载，直接更新离线索引与链接...")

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
            suggested_meta=suggested_meta,
        )

    tally = Counter(r.status for r in all_records)
    print("\n" + "-" * 50)
    print(f"笔记本 [{nb_title}] 汇总:")
    print(f"  成功下载   : {tally.get('downloaded', 0)}")
    print(f"  本地转换   : {tally.get('generated', 0)}")
    print(f"  跳过已有   : {tally.get('skipped_existing', 0)}")
    print(f"  转换内嵌链接: {rewrite_events_total}")
    if tally.get("not_available", 0) > 0:
        print(f"  无该格式   : {tally.get('not_available', 0)}")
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


def discover_local_notebook_dirs(output_root: Path, notebook_ids: list[str] | None = None) -> list[Path]:
    """Find downloaded notebook folders under output_root containing 99_Raw_Metadata."""
    if not output_root.is_dir():
        return []
    filter_ids = {x.strip().lower() for x in (notebook_ids or []) if x.strip()}
    dirs: list[Path] = []
    for sub in sorted(output_root.iterdir()):
        if not sub.is_dir():
            continue
        raw_dir = sub / "99_Raw_Metadata"
        if not raw_dir.is_dir():
            continue
        if filter_ids:
            nb_id = ""
            manifest_p = raw_dir / "download_manifest.json"
            if file_is_nonempty(manifest_p):
                try:
                    nb_id = str(json.loads(manifest_p.read_text(encoding="utf-8")).get("notebook_id") or "")
                except Exception:
                    nb_id = ""
            if nb_id.lower() not in filter_ids and not any(sub.name.lower().endswith(f"_{fid[:8]}") for fid in filter_ids):
                continue
        dirs.append(sub)
    return dirs


def rebuild_notebook_offline(
    nb_dir: Path,
    args: argparse.Namespace,
    docx_available: bool,
) -> dict[str, int]:
    """Rebuild reports, mindmaps, CSVs, Word, HTML, and portal purely offline from 99_Raw_Metadata."""
    raw_dir = nb_dir / "99_Raw_Metadata"
    manifest_p = raw_dir / "download_manifest.json"
    manifest_data: dict[str, Any] = {}
    if file_is_nonempty(manifest_p):
        try:
            manifest_data = json.loads(manifest_p.read_text(encoding="utf-8"))
        except Exception:
            manifest_data = {}

    nb_id = str(manifest_data.get("notebook_id") or "")
    nb_title = str(manifest_data.get("notebook_title") or nb_dir.name)
    old_records = manifest_data.get("records") if isinstance(manifest_data.get("records"), list) else []

    print("\n" + "=" * 72)
    print(f"[离线重建] 笔记本: {nb_title}")
    print(f"目录      : {nb_dir.resolve()}")
    print("=" * 72)

    # Build artifact metadata lookup (by full ID, 8-char suffix, and stem)
    meta_by_id: dict[str, tuple[str, str]] = {}
    meta_by_short: dict[str, tuple[str, str]] = {}

    def register_meta(aid: str, title: str) -> None:
        if not aid:
            return
        meta_by_id[aid] = (aid, title)
        meta_by_short.setdefault(aid[:8].lower(), (aid, title))

    arts_p = raw_dir / "artifacts_raw.json"
    if file_is_nonempty(arts_p):
        try:
            for item in json.loads(arts_p.read_text(encoding="utf-8")):
                if isinstance(item, dict) and item.get("id"):
                    register_meta(str(item["id"]), str(item.get("title") or item["id"]))
        except Exception:
            pass

    note_mm_p = raw_dir / "note_mind_maps_raw.json"
    if file_is_nonempty(note_mm_p):
        try:
            for item in json.loads(note_mm_p.read_text(encoding="utf-8")):
                if isinstance(item, dict) and item.get("id"):
                    register_meta(str(item["id"]), str(item.get("title") or item["id"]))
        except Exception:
            pass

    for rec in old_records:
        if isinstance(rec, dict) and rec.get("artifact_id"):
            register_meta(str(rec["artifact_id"]), str(rec.get("title") or rec["artifact_id"]))

    def resolve_id_and_title(file_stem: str, fallback_title: str) -> tuple[str, str]:
        if "_" in file_stem:
            suffix = file_stem.rsplit("_", 1)[-1].lower()
            if suffix in meta_by_short:
                return meta_by_short[suffix]
        return file_stem, fallback_title

    # 1. Migrate any type=4 variant=4 mindmaps out of 11_Unknown_Extra -> 07_MindMaps
    unknown_dir = nb_dir / FOLDER_MAP["unknown"]
    mm_dir = nb_dir / FOLDER_MAP["mindmap"]
    migrated_count = 0
    if unknown_dir.is_dir():
        for jf in sorted(unknown_dir.glob("*.json")):
            try:
                obj = json.loads(jf.read_text(encoding="utf-8"))
            except Exception:
                continue
            if not isinstance(obj, dict):
                continue
            tree = extract_mindmap_tree_from_v9rmvd(obj)
            if tree is None:
                continue
            aid = str(obj.get("id") or "")
            title = str(obj.get("title") or jf.stem)
            if aid:
                register_meta(aid, title)
            stem = build_unique_stem(title, aid, fallback="mindmap") if aid else jf.stem
            mm_dir.mkdir(parents=True, exist_ok=True)
            dest_json = mm_dir / f"{stem}.json"
            write_json(dest_json, tree)
            jf.unlink(missing_ok=True)
            jf.with_suffix(".md").unlink(missing_ok=True)
            migrated_count += 1
    if migrated_count:
        print(f"  [迁移] 已将 {migrated_count} 份交互式思维导图从 11_Unknown_Extra 迁移到 07_MindMaps/")

    # 2. Re-parse 99_Raw_Metadata/interactive_raw/*.json into lossless 01_Reports/*.md
    reports_dir = nb_dir / FOLDER_MAP["report"]
    ir_dir = raw_dir / "interactive_raw"
    fresh_md_paths: set[Path] = set()
    reparsed_count = 0
    if ir_dir.is_dir():
        reports_dir.mkdir(parents=True, exist_ok=True)
        for ir_file in sorted(ir_dir.glob("*.json")):
            try:
                payload = json.loads(ir_file.read_text(encoding="utf-8"))
            except Exception:
                continue
            aid, title = resolve_id_and_title(ir_file.stem, ir_file.stem)
            if isinstance(payload, list) and payload and isinstance(payload[0], list):
                if len(payload[0]) > 0 and isinstance(payload[0][0], str) and UUID_RE.fullmatch(payload[0][0]):
                    aid = payload[0][0]
                if len(payload[0]) > 1 and isinstance(payload[0][1], str) and payload[0][1].strip():
                    title = payload[0][1].strip()
                register_meta(aid, title)

            md_text, _raw_html, _refs = extract_interactive_report_content(payload, None, title, nb_id, aid)
            if md_text:
                md_dest = reports_dir / f"{ir_file.stem}.md"
                md_dest.write_text(md_text, encoding="utf-8")
                fresh_md_paths.add(md_dest)
                reparsed_count += 1
    if reparsed_count:
        print(f"  [重解析] 已从原始 AST 无损重建 {reparsed_count} 份交互式报告 Markdown")

    # 3. Rebuild current AuditRecord list from disk + preserved non-generated audit entries
    all_records: list[AuditRecord] = []
    md_doc_items: list[tuple[str, str, str, Path]] = []
    post_flashcard_json_to_csv: list[tuple[str, str, Path]] = []

    sources_dir = nb_dir / FOLDER_MAP["sources"]
    for fmt in ("md", "json"):
        sp = sources_dir / f"sources_catalog.{fmt}"
        if file_is_nonempty(sp):
            all_records.append(AuditRecord("sources", "来源目录", "catalog", fmt, "skipped_existing", f"{FOLDER_MAP['sources']}/{sp.name}"))

    scan_specs = [
        ("notes", FOLDER_MAP["notes"], {"md"}),
        ("slides", FOLDER_MAP["slides"], {"pptx", "pdf"}),
        ("quiz", FOLDER_MAP["quiz"], {"md", "json"}),
        ("infographic", FOLDER_MAP["infographic"], {"png"}),
        ("flashcards", FOLDER_MAP["flashcards"], {"md", "json"}),
        ("mindmap", FOLDER_MAP["mindmap"], {"json"}),
        ("video", FOLDER_MAP["video"], {"mp4"}),
        ("audio", FOLDER_MAP["audio"], {"m4a"}),
        ("table", FOLDER_MAP["table"], {"csv"}),
        ("report", FOLDER_MAP["report"], {"md"}),
        ("unknown", FOLDER_MAP["unknown"], {"json"}),
    ]
    for cat, folder, exts in scan_specs:
        d = nb_dir / folder
        if not d.is_dir():
            continue
        for p in sorted(d.iterdir()):
            if not p.is_file() or p.stat().st_size <= 0:
                continue
            ext = p.suffix.lstrip(".").lower()
            if ext not in exts:
                continue
            aid, title = resolve_id_and_title(p.stem, p.stem)
            rel = f"{folder}/{p.name}"
            status = "generated" if p in fresh_md_paths else "skipped_existing"
            all_records.append(AuditRecord(cat, title, aid, ext, status, rel))
            if cat in {"report", "notes"} and ext == "md":
                md_doc_items.append((cat, title, aid, p))
            elif cat == "flashcards" and ext == "json":
                post_flashcard_json_to_csv.append((title, aid, p))

    # Preserve non-available / incomplete records from prior manifest (e.g. legacy slides missing PPTX)
    seen_rec_keys = {(r.category, r.artifact_id, r.file_format.lower()) for r in all_records}
    for rec in old_records:
        if not isinstance(rec, dict):
            continue
        st = str(rec.get("status") or "")
        if st not in {"not_available", "incomplete"}:
            continue
        cat = str(rec.get("category") or "")
        aid = str(rec.get("artifact_id") or "")
        fmt = str(rec.get("file_format") or "")
        if (cat, aid, fmt.lower()) not in seen_rec_keys:
            all_records.append(
                AuditRecord(
                    category=cat,
                    title=str(rec.get("title") or ""),
                    artifact_id=aid,
                    file_format=fmt,
                    status=st,
                    relative_path=str(rec.get("relative_path") or ""),
                    error=str(rec.get("error") or ""),
                )
            )

    suggested_meta = load_suggested_meta(nb_dir)
    rewrite_events_total = run_offline_postprocessing(
        nb_dir=nb_dir,
        nb_title=nb_title,
        nb_id=nb_id,
        args=args,
        docx_available=docx_available,
        all_records=all_records,
        md_doc_items=md_doc_items,
        post_flashcard_json_to_csv=post_flashcard_json_to_csv,
        suggested_meta=suggested_meta,
        fresh_md_paths=fresh_md_paths,
        force_regen_derived=True,
    )

    tally = Counter(r.status for r in all_records)
    print(
        f"  [重建完成] 生成: {tally.get('generated', 0)} | "
        f"转换内嵌引用: {rewrite_events_total} | 失败: {tally.get('failed', 0)}"
    )
    return dict(tally)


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
        "--rebuild-offline",
        action="store_true",
        help="纯离线重建本地报告 Markdown / Word / HTML / 思维导图与总入口（无需登录或联网）",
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

    docx_available = check_docx_available()
    if args.convert_docx and not docx_available:
        print("[提示] 未安装 python-docx，将仅保存 Markdown (.md) 与离线 HTML；如需 Word 请运行: pip install python-docx")

    if args.rebuild_offline:
        out_root = Path(args.output)
        nb_dirs = discover_local_notebook_dirs(out_root, args.notebooks)
        if not nb_dirs:
            print(f"[错误] 在 {out_root.resolve()} 下未找到可离线重建的笔记本目录（需包含 99_Raw_Metadata）。")
            return 1
        grand_tally: Counter[str] = Counter()
        for nb_dir in nb_dirs:
            try:
                res = rebuild_notebook_offline(nb_dir, args, docx_available)
                grand_tally.update(res)
            except Exception as exc:
                print(f"\n[错误] 离线重建 [{nb_dir.name}] 失败: {exc}")
                grand_tally["failed"] += 1
        print("\n" + "=" * 72)
        print(
            f"离线重建完成！生成: {grand_tally.get('generated', 0)} | "
            f"失败: {grand_tally.get('failed', 0)}"
        )
        print("提示: 进入对应笔记本目录后，直接双击 `00_离线浏览总入口.html` 即可全离线浏览！")
        print("=" * 72)
        return 0 if grand_tally.get("failed", 0) == 0 else 1

    try:
        import notebooklm  # noqa: F401
    except ImportError:
        print('[错误] 未检测到 notebooklm-py，请先运行: pip install "notebooklm-py[browser]"')
        return 1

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
        extra_na = f" | 无该格式: {grand_tally.get('not_available', 0)}" if grand_tally.get("not_available", 0) > 0 else ""
        print(
            f"  成功下载: {grand_tally.get('downloaded', 0)} | "
            f"本地转换: {grand_tally.get('generated', 0)} | "
            f"跳过已有: {grand_tally.get('skipped_existing', 0)}{extra_na} | "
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
