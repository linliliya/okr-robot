#!/usr/bin/env python3
"""短视频制作台的本机 HTTP 服务。"""
import argparse
import errno
import json
import os
import re
import sqlite3
import sys
import uuid
import webbrowser
from contextlib import closing
from datetime import date
from http.client import HTTPConnection, HTTPException
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DEFAULT_DB = Path.home() / "Library/Application Support/Aurange/video-production/videos.sqlite3"
STATUSES = ("规划中", "大纲中", "脚本中", "录音录屏中", "剪辑中", "待上线", "已上线")
DELIVERIES = {
    "outlineDate": "大纲提交日期",
    "scriptDate": "脚本提交日期",
    "videoDate": "视频提交日期",
    "confirmDate": "视频确认日期",
}
DATE_LABELS = {**DELIVERIES, "expectedPublishDate": "预期发布日", "publishDate": "实际发布日"}
MILESTONES = {
    "outlineState": ("outlineDate",),
    "scriptState": ("scriptDate",),
    "videoState": ("videoDate",),
    "confirmState": ("confirmDate",),
    "publishState": ("expectedPublishDate", "publishDate"),
}
PROGRESS = ("待完成", "已完成", "不涉及")
FIELDS = ("title", "type", "status", *DATE_LABELS, *MILESTONES, "notes")
ASSETS = {
    "index.html": "text/html",
    "app.js": "text/javascript",
    "editor.js": "text/javascript",
    "calendar.js": "text/javascript",
    "milestones.js": "text/javascript",
    "app.css": "text/css",
    "editor.css": "text/css",
    "calendar.css": "text/css",
}
SERVICE = "aurange-video-production"


class RequestError(Exception):
    def __init__(self, status, message):
        super().__init__(message)
        self.status = status


def initialize(db):
    db.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
    with closing(sqlite3.connect(db)) as conn, conn:
        conn.execute("PRAGMA journal_mode=WAL")
        conn.execute("BEGIN IMMEDIATE")
        conn.execute("""
            CREATE TABLE IF NOT EXISTS videos (
                id TEXT PRIMARY KEY,
                version INTEGER NOT NULL,
                title TEXT NOT NULL,
                type TEXT NOT NULL,
                status TEXT NOT NULL,
                outlineDate TEXT NOT NULL,
                scriptDate TEXT NOT NULL,
                videoDate TEXT NOT NULL,
                publishDate TEXT NOT NULL,
                notes TEXT NOT NULL
            )
        """)
        columns = {row[1] for row in conn.execute("PRAGMA table_info(videos)")}
        for field in ("confirmDate", "expectedPublishDate", *MILESTONES):
            if field not in columns:
                default = "待完成" if field in MILESTONES else ""
                conn.execute(f"ALTER TABLE videos ADD COLUMN {field} TEXT NOT NULL DEFAULT '{default}'")
        if "expectedPublishDate" not in columns:
            conn.execute("""
                UPDATE videos SET expectedPublishDate = publishDate, publishDate = '', version = version + 1
                WHERE status <> '已上线' AND publishDate <> ''
            """)
            conn.execute("""
                UPDATE videos SET publishState = '已完成', version = version + 1
                WHERE type = '商单' AND status = '已上线'
            """)


def validated_record(body):
    values = {field: body.get(field, "待完成" if field in MILESTONES else "") for field in FIELDS}
    if values["type"] not in ("商单", "日常"):
        raise RequestError(400, "请选择商单或日常。")
    if values["status"] not in STATUSES:
        raise RequestError(400, "请选择有效的制作状态。")
    for field in ("title", "notes"):
        if not isinstance(values[field], str):
            raise RequestError(400, "标题和备注应为文字。")
        values[field] = values[field].strip()
    if not values["title"]:
        raise RequestError(400, "请填写视频标题。")
    commercial = values["type"] == "商单"
    for state, dates in MILESTONES.items():
        if not commercial:
            values[state] = "待完成"
        if values[state] not in PROGRESS:
            raise RequestError(400, "请选择有效的环节状态。")
        if values[state] == "不涉及" or (not commercial and state != "publishState"):
            for field in dates:
                values[field] = ""
    for field, label in DATE_LABELS.items():
        value = values[field]
        if value in ("", None):
            values[field] = ""
            continue
        if not isinstance(value, str) or not re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", value):
            raise RequestError(400, f"{label}格式应为 YYYY-MM-DD。")
        try:
            date.fromisoformat(value)
        except ValueError as exc:
            raise RequestError(400, f"请填写有效的{label}。") from exc
    if values["publishDate"]:
        values["publishState"] = "已完成"
    return values


def version_number(body):
    version = body.get("version")
    if type(version) is not int or not 1 <= version < 2**63:
        raise RequestError(400, "缺少有效的版本号，请刷新页面后重试。")
    return version


def write_record(conn, method, record_id, body):
    if method == "POST":
        record = {"id": str(uuid.uuid4()), "version": 1, **validated_record(body)}
        columns = ", ".join(record)
        params = ", ".join("?" for _ in record)
        conn.execute(f"INSERT INTO videos ({columns}) VALUES ({params})", tuple(record.values()))
        return 201, record

    version = version_number(body)
    if method == "PUT":
        # Older clients send only the fields that existed when they were opened.
        # Read under the same lock as the version-checked update.
        conn.execute("BEGIN IMMEDIATE")
        conn.row_factory = sqlite3.Row
        saved = conn.execute("SELECT * FROM videos WHERE id = ?", (record_id,)).fetchone()
        if saved is None:
            raise RequestError(404, "这条视频已被删除，请刷新页面。")
        if saved["version"] != version:
            raise RequestError(409, "这条视频已在其他页面更新，请刷新后核对最新内容。")
        record = validated_record({**dict(saved), **body})
        assignments = ", ".join(f"{field} = ?" for field in FIELDS)
        changed = conn.execute(
            f"UPDATE videos SET {assignments}, version = version + 1 WHERE id = ? AND version = ?",
            (*record.values(), record_id, version),
        )
        response = (200, {"id": record_id, "version": version + 1, **record})
    else:
        changed = conn.execute("DELETE FROM videos WHERE id = ? AND version = ?", (record_id, version))
        response = (204, None)
    if changed.rowcount == 0:
        if conn.execute("SELECT 1 FROM videos WHERE id = ?", (record_id,)).fetchone():
            raise RequestError(409, "这条视频已在其他页面更新，请刷新后核对最新内容。")
        raise RequestError(404, "这条视频已被删除，请刷新页面。")
    return response


class Handler(BaseHTTPRequestHandler):
    def reply(self, status, content=b"", content_type="application/json; charset=utf-8"):
        self.send_response(status)
        if status != 204:
            self.send_header("Content-Type", content_type)
            self.send_header("Content-Length", str(len(content)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("X-Frame-Options", "DENY")
        self.end_headers()
        if self.command != "HEAD" and content:
            self.wfile.write(content)

    def json_reply(self, status, data):
        self.reply(status, json.dumps(data, ensure_ascii=False).encode("utf-8"))

    def json_body(self):
        if self.headers.get_content_type() != "application/json":
            raise RequestError(415, "请求内容需要使用 JSON。")
        try:
            length = int(self.headers.get("Content-Length", ""))
        except ValueError as exc:
            raise RequestError(400, "请求长度无效。") from exc
        if not 0 < length <= 1024 * 1024:
            raise RequestError(413, "请将视频记录控制在 1 MB 以内。")
        try:
            body = json.loads(self.rfile.read(length).decode("utf-8"))
            if not isinstance(body, dict):
                raise ValueError()
            # SQLite TEXT 只能存储有效的 Unicode 文本。
            json.dumps(body, ensure_ascii=False).encode("utf-8")
        except (ValueError, RecursionError) as exc:
            raise RequestError(400, "请求内容格式无效。") from exc
        return body

    def dispatch(self):
        port = self.server.server_port
        host = self.headers.get("Host")
        if host not in (f"127.0.0.1:{port}", f"localhost:{port}"):
            raise RequestError(403, "请使用本机看板地址访问。")
        origin = self.headers.get("Origin")
        if origin is not None and origin != "http://" + host:
            raise RequestError(403, "请从本机看板页面访问。")
        if self.headers.get("Sec-Fetch-Site") == "cross-site" and self.headers.get("Sec-Fetch-Mode") != "navigate":
            raise RequestError(403, "请从本机看板页面访问。")

        path = self.path.partition("?")[0]
        listing = path == "/api/videos"
        item = re.fullmatch(r"/api/videos/([a-zA-Z0-9-]+)", path)
        reading = self.command in ("GET", "HEAD")
        if reading and path == "/api/health":
            self.json_reply(200, {"service": SERVICE})
            return
        if reading and path in ("/", *("/" + name for name in ASSETS)):
            name = path[1:] or "index.html"
            try:
                content = (ROOT / name).read_bytes()
            except FileNotFoundError as exc:
                raise RequestError(404, "找不到页面资源。") from exc
            self.reply(200, content, ASSETS[name] + "; charset=utf-8")
            return
        if not (listing or item):
            raise RequestError(404, "找不到这个地址。")
        if listing and reading:
            with closing(sqlite3.connect(self.server.db)) as conn:
                conn.row_factory = sqlite3.Row
                records = [dict(row) for row in conn.execute("SELECT * FROM videos ORDER BY rowid DESC")]
            self.json_reply(200, records)
            return
        if not (listing and self.command == "POST" or item and self.command in ("PUT", "DELETE")):
            raise RequestError(405, "该地址不支持此操作。")
        body = self.json_body()
        with closing(sqlite3.connect(self.server.db)) as conn, conn:
            status, data = write_record(conn, self.command, item.group(1) if item else None, body)
        if status == 204:
            self.reply(status)
        else:
            self.json_reply(status, data)

    def handle_request(self):
        try:
            self.dispatch()
        except RequestError as exc:
            self.json_reply(exc.status, {"error": str(exc)})
        except sqlite3.Error:
            self.json_reply(503, {"error": "数据库暂时无法读写，请稍后重试。"})

    do_GET = do_HEAD = do_POST = do_PUT = do_DELETE = do_OPTIONS = handle_request


def already_running(port):
    with closing(HTTPConnection("127.0.0.1", port, timeout=2)) as conn:
        try:
            conn.request("GET", "/api/health")
            response = conn.getresponse()
            return response.status == 200 and json.loads(response.read(1024)) == {"service": SERVICE}
        except (OSError, HTTPException, ValueError):
            return False


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--port", type=int, default=5186)
    parser.add_argument("--db", type=Path, default=DEFAULT_DB)
    parser.add_argument("--open", action="store_true", help="在浏览器中打开制作台")
    args = parser.parse_args()
    os.umask(0o077)
    url = f"http://127.0.0.1:{args.port}/"
    try:
        server = ThreadingHTTPServer(("127.0.0.1", args.port), Handler)
    except OSError as exc:
        if exc.errno == errno.EADDRINUSE:
            if already_running(args.port):
                print(f"制作台已在运行：{url}")
                if args.open:
                    webbrowser.open(url)
                return
            sys.exit(f"{args.port} 端口正被其他程序使用。")
        raise
    with server:
        server.db = args.db.expanduser().resolve()
        initialize(server.db)
        url = f"http://127.0.0.1:{server.server_port}/"
        print(f"制作台已启动：{url}\n按 Ctrl+C 可结束服务。", flush=True)
        if args.open:
            webbrowser.open(url)
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass


if __name__ == "__main__":
    main()
