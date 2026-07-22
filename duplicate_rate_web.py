#!/usr/bin/env python3
"""Small web app for comparing two uploaded Word .docx documents.

Run locally or in Codex Cloud with:
    python duplicate_rate_web.py --host 0.0.0.0 --port 8000
"""

from __future__ import annotations

import argparse
import html
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any

from word_duplicate_rate import DEFAULT_MIN_MATCH, analyze_texts, extract_docx_text_from_bytes

MAX_UPLOAD_BYTES = 25 * 1024 * 1024
BOUNDARY_PREFIX = b"--"

PAGE_TEMPLATE = """<!doctype html>
<html lang=\"zh-CN\">
<head>
  <meta charset=\"utf-8\">
  <meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">
  <title>Word 文档重复率分析</title>
  <style>
    :root {{
      color-scheme: light;
      --bg: #f5f7fb;
      --card: #ffffff;
      --primary: #2563eb;
      --primary-dark: #1d4ed8;
      --text: #172033;
      --muted: #64748b;
      --border: #dbe3ef;
      --error-bg: #fef2f2;
      --error-text: #991b1b;
      --success-bg: #eff6ff;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      min-height: 100vh;
      font-family: -apple-system, BlinkMacSystemFont, \"Segoe UI\", sans-serif;
      background: radial-gradient(circle at top left, #dbeafe, transparent 32rem), var(--bg);
      color: var(--text);
    }}
    main {{ max-width: 980px; margin: 0 auto; padding: 48px 20px; }}
    .hero {{ margin-bottom: 28px; }}
    h1 {{ font-size: clamp(2rem, 4vw, 3.3rem); line-height: 1.08; margin: 0 0 14px; }}
    p {{ color: var(--muted); font-size: 1.05rem; line-height: 1.7; }}
    .card {{ background: rgba(255,255,255,.92); border: 1px solid var(--border); border-radius: 24px; box-shadow: 0 24px 70px rgba(15, 23, 42, .12); padding: 28px; }}
    form {{ display: grid; gap: 22px; }}
    .upload-grid {{ display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 18px; }}
    label.file-box {{ display: grid; gap: 12px; padding: 20px; border: 1.5px dashed #93c5fd; border-radius: 18px; background: #f8fbff; }}
    label span {{ font-weight: 700; }}
    input[type=file], input[type=number] {{ width: 100%; font: inherit; }}
    input[type=number] {{ border: 1px solid var(--border); border-radius: 12px; padding: 11px 12px; }}
    .settings {{ display: grid; grid-template-columns: 240px 1fr; gap: 18px; align-items: end; }}
    button {{ border: 0; border-radius: 14px; padding: 13px 18px; font-size: 1rem; font-weight: 700; color: white; background: var(--primary); cursor: pointer; }}
    button:hover {{ background: var(--primary-dark); }}
    .note {{ margin: 0; font-size: .95rem; }}
    .error {{ margin-top: 18px; padding: 16px 18px; border-radius: 16px; background: var(--error-bg); color: var(--error-text); }}
    .results {{ margin-top: 24px; display: grid; gap: 16px; }}
    .result-grid {{ display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 14px; }}
    .metric {{ background: var(--success-bg); border: 1px solid #bfdbfe; border-radius: 18px; padding: 18px; }}
    .metric strong {{ display: block; font-size: 2rem; margin-bottom: 6px; color: #1e3a8a; }}
    .metric span {{ color: var(--muted); }}
    table {{ width: 100%; border-collapse: collapse; overflow: hidden; border-radius: 16px; }}
    th, td {{ padding: 12px 14px; border-bottom: 1px solid var(--border); text-align: left; }}
    th {{ color: #334155; background: #f8fafc; }}
    @media (max-width: 760px) {{ .upload-grid, .settings, .result-grid {{ grid-template-columns: 1fr; }} }}
  </style>
</head>
<body>
  <main>
    <section class=\"hero\">
      <h1>Word 文档重复率分析</h1>
      <p>上传两个不同的 <strong>.docx</strong> 文档。系统会提取正文内容，按“连续 N 个字完全相同即重复”的规则计算两个文档及整体重复率，默认 N=13。</p>
    </section>
    <section class=\"card\">
      <form method=\"post\" enctype=\"multipart/form-data\">
        <div class=\"upload-grid\">
          <label class=\"file-box\"><span>文档 1</span><input type=\"file\" name=\"doc1\" accept=\".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document\" required></label>
          <label class=\"file-box\"><span>文档 2</span><input type=\"file\" name=\"doc2\" accept=\".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document\" required></label>
        </div>
        <div class=\"settings\">
          <label><span>最短连续相同字数</span><input type=\"number\" name=\"min_match_length\" value=\"{min_match_length}\" min=\"1\" step=\"1\"></label>
          <button type=\"submit\">开始分析</button>
        </div>
        <p class=\"note\">文件仅在本次请求中读取，不会保存到仓库或磁盘。单次上传总大小限制为 {max_mb} MB。</p>
      </form>
      {message}
    </section>
  </main>
</body>
</html>
"""


def _percent(value: float) -> str:
    return f"{value * 100:.2f}%"


def _render_results(result: Any, doc1_name: str, doc2_name: str) -> str:
    rows = [
        ("文档 1", doc1_name, result.doc1_chars, result.doc1_duplicate_chars, _percent(result.doc1_duplicate_rate)),
        ("文档 2", doc2_name, result.doc2_chars, result.doc2_duplicate_chars, _percent(result.doc2_duplicate_rate)),
    ]
    table_rows = "".join(
        "<tr>"
        f"<td>{html.escape(label)}</td>"
        f"<td>{html.escape(name)}</td>"
        f"<td>{chars}</td>"
        f"<td>{duplicate_chars}</td>"
        f"<td>{rate}</td>"
        "</tr>"
        for label, name, chars, duplicate_chars, rate in rows
    )
    return f"""
      <div class=\"results\">
        <div class=\"result-grid\">
          <div class=\"metric\"><strong>{_percent(result.doc1_duplicate_rate)}</strong><span>文档 1 重复率</span></div>
          <div class=\"metric\"><strong>{_percent(result.doc2_duplicate_rate)}</strong><span>文档 2 重复率</span></div>
          <div class=\"metric\"><strong>{_percent(result.overall_duplicate_rate)}</strong><span>整体重复率</span></div>
        </div>
        <table>
          <thead><tr><th>项目</th><th>文件名</th><th>总字数</th><th>重复字数</th><th>重复率</th></tr></thead>
          <tbody>{table_rows}</tbody>
        </table>
      </div>
    """


def _render_error(message: str) -> str:
    return f'<div class="error">{html.escape(message)}</div>'


def _parse_content_disposition(value: str) -> dict[str, str]:
    parts = [part.strip() for part in value.split(";")]
    result: dict[str, str] = {}
    for part in parts[1:]:
        if "=" not in part:
            continue
        key, raw = part.split("=", 1)
        result[key.lower()] = raw.strip().strip('"')
    return result


def _parse_multipart(body: bytes, content_type: str) -> dict[str, tuple[str, bytes]]:
    _, _, params = content_type.partition("boundary=")
    boundary = params.strip().strip('"')
    if not boundary:
        raise ValueError("请求缺少 multipart boundary")

    delimiter = BOUNDARY_PREFIX + boundary.encode("utf-8")
    fields: dict[str, tuple[str, bytes]] = {}
    for section in body.split(delimiter):
        section = section.strip(b"\r\n")
        if not section or section == b"--":
            continue
        if section.endswith(b"--"):
            section = section[:-2].rstrip(b"\r\n")
        header_blob, separator, payload = section.partition(b"\r\n\r\n")
        if not separator:
            continue
        headers = header_blob.decode("utf-8", errors="replace").split("\r\n")
        disposition = ""
        for header in headers:
            name, _, value = header.partition(":")
            if name.lower() == "content-disposition":
                disposition = value.strip()
                break
        metadata = _parse_content_disposition(disposition)
        field_name = metadata.get("name")
        if not field_name:
            continue
        fields[field_name] = (metadata.get("filename", ""), payload.rstrip(b"\r\n"))
    return fields


class DuplicateRateHandler(BaseHTTPRequestHandler):
    server_version = "DuplicateRateHTTP/1.0"

    def do_GET(self) -> None:
        self._send_page()

    def do_POST(self) -> None:
        try:
            length = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            self._send_page(_render_error("请求大小无效。"), HTTPStatus.BAD_REQUEST)
            return
        if length > MAX_UPLOAD_BYTES:
            self._send_page(_render_error("上传文件过大，请减小文件后重试。"), HTTPStatus.REQUEST_ENTITY_TOO_LARGE)
            return

        content_type = self.headers.get("Content-Type", "")
        body = self.rfile.read(length)
        try:
            fields = _parse_multipart(body, content_type)
            doc1_name, doc1_bytes = fields["doc1"]
            doc2_name, doc2_bytes = fields["doc2"]
            min_match_raw = fields.get("min_match_length", ("", str(DEFAULT_MIN_MATCH).encode()))[1]
            min_match_length = int(min_match_raw.decode("utf-8", errors="replace") or DEFAULT_MIN_MATCH)
            if min_match_length < 1:
                raise ValueError("最短连续相同字数必须大于 0。")
            if not doc1_bytes or not doc2_bytes:
                raise ValueError("请上传两个非空的 .docx 文档。")
            text1 = extract_docx_text_from_bytes(doc1_bytes, doc1_name or "文档1")
            text2 = extract_docx_text_from_bytes(doc2_bytes, doc2_name or "文档2")
            result = analyze_texts(text1, text2, min_match_length)
        except (KeyError, ValueError) as exc:
            self._send_page(_render_error(f"分析失败：{exc}"), HTTPStatus.BAD_REQUEST)
            return

        self._send_page(_render_results(result, doc1_name or "文档1", doc2_name or "文档2"), min_match_length=min_match_length)

    def do_OPTIONS(self) -> None:
        self.send_response(HTTPStatus.NO_CONTENT)
        self.send_header("Allow", "GET, POST, OPTIONS")
        self.end_headers()

    def _send_page(
        self,
        message: str = "",
        status: HTTPStatus = HTTPStatus.OK,
        min_match_length: int = DEFAULT_MIN_MATCH,
    ) -> None:
        page = PAGE_TEMPLATE.format(
            message=message,
            min_match_length=min_match_length,
            max_mb=MAX_UPLOAD_BYTES // 1024 // 1024,
        ).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(page)))
        self.end_headers()
        self.wfile.write(page)

    def log_message(self, format: str, *args: Any) -> None:
        print(f"{self.address_string()} - {format % args}")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="启动 Word 文档重复率分析网页。")
    parser.add_argument("--host", default="0.0.0.0", help="监听地址，默认 0.0.0.0")
    parser.add_argument("--port", type=int, default=8000, help="监听端口，默认 8000")
    return parser


def main() -> int:
    args = build_parser().parse_args()
    server = ThreadingHTTPServer((args.host, args.port), DuplicateRateHandler)
    print(f"Word 文档重复率分析页面已启动：http://{args.host}:{args.port}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n服务已停止。")
    finally:
        server.server_close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
