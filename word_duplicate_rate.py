#!/usr/bin/env python3
"""Compare two Word .docx files and calculate repeated-content rates.

A text segment is considered duplicated when at least 13 consecutive characters
are exactly the same in both documents. The script extracts visible paragraph and
table-cell text from each .docx file, finds all duplicated character positions
that belong to matching runs of the configured length, and reports duplicate
rates for each document plus an overall rate.
"""

from __future__ import annotations

import argparse
import io
import json
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable
from xml.etree import ElementTree as ET

WORD_TEXT_TAG = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t"
WORD_BREAK_TAG = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}br"
WORD_TAB_TAG = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tab"
DEFAULT_MIN_MATCH = 13


@dataclass(frozen=True)
class DuplicateAnalysis:
    """Result of comparing two documents."""

    doc1_chars: int
    doc2_chars: int
    doc1_duplicate_chars: int
    doc2_duplicate_chars: int
    doc1_duplicate_rate: float
    doc2_duplicate_rate: float
    overall_duplicate_rate: float
    min_match_length: int


def extract_docx_text(path: str | Path) -> str:
    """Extract text from a .docx file without third-party dependencies.

    The extraction reads ``word/document.xml`` and concatenates Word text nodes.
    Tab and line-break elements are preserved as whitespace so they can still
    participate in exact matching when both documents contain them.
    """

    docx_path = Path(path)
    if not docx_path.exists():
        raise FileNotFoundError(f"Word document not found: {docx_path}")

    try:
        with zipfile.ZipFile(docx_path) as archive:
            xml_bytes = archive.read("word/document.xml")
    except KeyError as exc:
        raise ValueError(f"{docx_path} is not a valid .docx file: missing word/document.xml") from exc
    except zipfile.BadZipFile as exc:
        raise ValueError(f"{docx_path} is not a valid .docx zip archive") from exc

    return extract_docx_text_from_xml(xml_bytes)


def extract_docx_text_from_bytes(content: bytes, source_name: str = "uploaded document") -> str:
    """Extract text from uploaded .docx bytes."""

    try:
        with zipfile.ZipFile(io.BytesIO(content)) as archive:
            xml_bytes = archive.read("word/document.xml")
    except KeyError as exc:
        raise ValueError(f"{source_name} is not a valid .docx file: missing word/document.xml") from exc
    except zipfile.BadZipFile as exc:
        raise ValueError(f"{source_name} is not a valid .docx zip archive") from exc

    return extract_docx_text_from_xml(xml_bytes)


def extract_docx_text_from_xml(xml_bytes: bytes) -> str:
    """Extract visible text from a Word document.xml payload."""

    root = ET.fromstring(xml_bytes)
    parts: list[str] = []
    for element in root.iter():
        if element.tag == WORD_TEXT_TAG and element.text:
            parts.append(element.text)
        elif element.tag == WORD_TAB_TAG:
            parts.append("\t")
        elif element.tag == WORD_BREAK_TAG:
            parts.append("\n")
    return "".join(parts)


def _matching_positions(source: str, target: str, min_match_length: int) -> set[int]:
    """Return source character indexes included in exact matches with target."""

    if min_match_length <= 0:
        raise ValueError("min_match_length must be greater than 0")
    if len(source) < min_match_length or len(target) < min_match_length:
        return set()

    target_windows = {
        target[index : index + min_match_length]
        for index in range(len(target) - min_match_length + 1)
    }

    duplicated: set[int] = set()
    index = 0
    last_window_start = len(source) - min_match_length
    while index <= last_window_start:
        window = source[index : index + min_match_length]
        if window not in target_windows:
            index += 1
            continue

        end = index + min_match_length
        while end < len(source) and source[end - min_match_length + 1 : end + 1] in target_windows:
            end += 1
        duplicated.update(range(index, end))
        index = end

    return duplicated


def analyze_texts(text1: str, text2: str, min_match_length: int = DEFAULT_MIN_MATCH) -> DuplicateAnalysis:
    """Calculate duplicate rates for two text strings."""

    doc1_matches = _matching_positions(text1, text2, min_match_length)
    doc2_matches = _matching_positions(text2, text1, min_match_length)

    doc1_chars = len(text1)
    doc2_chars = len(text2)
    doc1_duplicate_chars = len(doc1_matches)
    doc2_duplicate_chars = len(doc2_matches)
    total_chars = doc1_chars + doc2_chars
    total_duplicate_chars = doc1_duplicate_chars + doc2_duplicate_chars

    return DuplicateAnalysis(
        doc1_chars=doc1_chars,
        doc2_chars=doc2_chars,
        doc1_duplicate_chars=doc1_duplicate_chars,
        doc2_duplicate_chars=doc2_duplicate_chars,
        doc1_duplicate_rate=doc1_duplicate_chars / doc1_chars if doc1_chars else 0.0,
        doc2_duplicate_rate=doc2_duplicate_chars / doc2_chars if doc2_chars else 0.0,
        overall_duplicate_rate=total_duplicate_chars / total_chars if total_chars else 0.0,
        min_match_length=min_match_length,
    )


def analyze_docx_files(doc1: str | Path, doc2: str | Path, min_match_length: int = DEFAULT_MIN_MATCH) -> DuplicateAnalysis:
    """Extract two Word documents and calculate their duplicate rates."""

    return analyze_texts(extract_docx_text(doc1), extract_docx_text(doc2), min_match_length)


def _format_percent(value: float) -> str:
    return f"{value * 100:.2f}%"


def _print_human_readable(result: DuplicateAnalysis) -> None:
    print(f"连续完全相同判定阈值: {result.min_match_length} 字")
    print(f"文档1总字数: {result.doc1_chars}")
    print(f"文档1重复字数: {result.doc1_duplicate_chars}")
    print(f"文档1重复率: {_format_percent(result.doc1_duplicate_rate)}")
    print(f"文档2总字数: {result.doc2_chars}")
    print(f"文档2重复字数: {result.doc2_duplicate_chars}")
    print(f"文档2重复率: {_format_percent(result.doc2_duplicate_rate)}")
    print(f"整体重复率: {_format_percent(result.overall_duplicate_rate)}")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="比对两个 Word .docx 文档，计算连续重复内容的重复率。")
    parser.add_argument("doc1", help="第一个 Word .docx 文档路径")
    parser.add_argument("doc2", help="第二个 Word .docx 文档路径")
    parser.add_argument("-n", "--min-match-length", type=int, default=DEFAULT_MIN_MATCH, help="判定重复的最短连续相同字数，默认 13")
    parser.add_argument("--json", action="store_true", help="以 JSON 格式输出结果")
    return parser


def main(argv: Iterable[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    try:
        result = analyze_docx_files(args.doc1, args.doc2, args.min_match_length)
    except (OSError, ValueError, ET.ParseError) as exc:
        print(f"错误: {exc}", file=sys.stderr)
        return 1

    if args.json:
        print(json.dumps(result.__dict__, ensure_ascii=False, indent=2))
    else:
        _print_human_readable(result)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
