#!/usr/bin/env python3
"""Antigravity PreInvocation hook for pure in-memory .docx parsing.

Reads the hook payload from stdin, inspects the conversation's transcriptPath
for newly uploaded .docx attachments in USER_INPUT steps that have not yet been
parsed in this conversation, parses them in memory via docx_parser, and injects
a systemMessage with the structured content and LaTeX formulas.

Creates zero temporary files or state files on disk.
"""

from __future__ import annotations

import json
import os
import sys
from typing import List, Set
from urllib.parse import unquote, urlparse

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx_parser import parse_docx

DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
DOC_MIME = "application/msword"


def _normalize_uri_to_path(uri: str) -> str:
    if not uri:
        return ""
    if uri.lower().startswith("file://"):
        parsed = urlparse(uri)
        p = unquote(parsed.path)
        # Windows file:///C:/... -> C:/...
        if len(p) >= 3 and p[0] == "/" and p[2] == ":":
            p = p[1:]
        return p
    return uri


def _is_docx(mime_type: str, path: str) -> bool:
    if (mime_type or "").lower() == DOCX_MIME:
        return True
    return path.lower().endswith(".docx")


def _is_legacy_doc(mime_type: str, path: str) -> bool:
    if (mime_type or "").lower() == DOC_MIME:
        return True
    return path.lower().endswith(".doc")


def _collect_markers(obj: object, out: Set[str]) -> None:
    if isinstance(obj, str):
        if '[docx-reader:parsed uri="' not in obj:
            return
        idx = 0
        marker = '[docx-reader:parsed uri="'
        while True:
            pos = obj.find(marker, idx)
            if pos == -1:
                break
            start = pos + len(marker)
            end = obj.find('"]', start)
            if end == -1:
                break
            out.add(obj[start:end])
            idx = end + 2
    elif isinstance(obj, dict):
        for v in obj.values():
            _collect_markers(v, out)
    elif isinstance(obj, list):
        for v in obj:
            _collect_markers(v, out)


def _find_unparsed_word_media(transcript_path: str) -> List[tuple[str, str]]:
    """Return list of (uri, kind) where kind is 'docx' or 'doc'."""
    if not transcript_path or not os.path.isfile(transcript_path):
        return []

    parsed_uris: Set[str] = set()
    latest_user_word: List[tuple[str, str]] = []

    try:
        with open(transcript_path, "r", encoding="utf-8", errors="replace") as fh:
            for line in fh:
                line = line.strip()
                if not line:
                    continue
                try:
                    entry = json.loads(line)
                except json.JSONDecodeError:
                    continue

                _collect_markers(entry, parsed_uris)

                if entry.get("type") == "USER_INPUT":
                    media = entry.get("media") or []
                    current: List[tuple[str, str]] = []
                    for item in media:
                        if not isinstance(item, dict):
                            continue
                        uri = item.get("uri") or ""
                        mime = item.get("mime_type") or ""
                        local_path = _normalize_uri_to_path(uri)
                        if not uri:
                            continue
                        if _is_docx(mime, local_path):
                            current.append((uri, "docx"))
                        elif _is_legacy_doc(mime, local_path):
                            current.append((uri, "doc"))
                    # Only inspect media from the most recent USER_INPUT turn
                    latest_user_word = current
    except OSError:
        return []

    return [(u, k) for (u, k) in latest_user_word if u not in parsed_uris]


def main() -> int:
    raw = sys.stdin.buffer.read().decode("utf-8", errors="replace").strip()
    if not raw:
        sys.stdout.buffer.write(b"{}\n")
        return 0

    try:
        payload = json.loads(raw)
    except json.JSONDecodeError:
        sys.stdout.buffer.write(b"{}\n")
        return 0

    transcript_path = payload.get("transcriptPath") or ""
    items = _find_unparsed_word_media(transcript_path)
    if not items:
        sys.stdout.buffer.write(b"{}\n")
        return 0

    inject_steps = []
    for uri, kind in items:
        local_path = _normalize_uri_to_path(uri)
        header = f'[docx-reader:parsed uri="{uri}"]'
        if kind == "doc":
            msg = (
                f"{header}\n原文件路径: {local_path}\n"
                "[提示] 该文件为旧版二进制 .doc 格式，纯内存解析插件仅支持 .docx。"
            )
        else:
            try:
                parsed_text = parse_docx(local_path)
                msg = f"{header}\n原文件路径: {local_path}\n\n{parsed_text}"
            except Exception as exc:
                msg = f"{header}\n原文件路径: {local_path}\n解析失败: {exc}"
        inject_steps.append({"systemMessage": {"systemMessage": msg}})

    out = json.dumps({"injectSteps": inject_steps}, ensure_ascii=False).encode("utf-8") + b"\n"
    sys.stdout.buffer.write(out)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
