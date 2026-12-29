"""
xlsql 局域网协作 HTTP 服务（零额外第三方依赖，基于标准库 ThreadingHTTPServer）。

核心价值：
- 彻底避免把 SQLite .db 放进 SMB/共享文件夹导致炸库；
- 唯一本机持有 SQLite，所有人（浏览器网页表格 / 远程 Excel / 本地 AI 子代理）共享同一数据源与业务规则；
- 每个客户端独立携带拉取快照，多人编辑不同行互不干扰，改到同一行精准触发乐观锁冲突拦截；
- 内置访问口令、表级只读、防误删开关与 JSONL 审计留痕日志。
"""

from __future__ import annotations

from dataclasses import asdict
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
import mimetypes
from pathlib import Path
import socket
import threading
from typing import Any
from urllib.parse import parse_qs, unquote, urlparse

from xlsql.excel_app import ExcelSQLiteApp
from xlsql.sync_engine import (
    commit_table_rows,
    get_db_health_report,
    get_fk_option_values,
    list_tables_and_views,
    pull_table_with_snapshot,
    pull_view,
    read_audit_logs,
)

STATIC_DIR = Path(__file__).resolve().parent / "static"


def get_lan_ips() -> list[str]:
    """获取本机可用的局域网 IPv4 地址，方便直接发给同事访问。"""
    ips: list[str] = []
    try:
        # 通过 UDP connect 探测默认出口网卡 IP（不发真实网络包）
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        try:
            s.connect(("8.8.8.8", 80))
            ip = s.getsockname()[0]
            if ip and not ip.startswith("127."):
                ips.append(ip)
        finally:
            s.close()
    except OSError:
        pass

    try:
        for info in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET):
            ip = info[4][0]
            if ip and not ip.startswith("127.") and ip not in ips:
                ips.append(ip)
    except OSError:
        pass
    return ips


class XlsqlHTTPServer(ThreadingHTTPServer):
    allow_reuse_address = True

    def __init__(
        self,
        server_address: tuple[str, int],
        app: ExcelSQLiteApp,
        token: str | None = None,
    ):
        self.app = app
        self.token = token or ""
        self.write_lock = threading.Lock()
        super().__init__(server_address, XlsqlRequestHandler)


class XlsqlRequestHandler(BaseHTTPRequestHandler):
    server: XlsqlHTTPServer

    def log_message(self, format: str, *args: Any) -> None:
        # 精简终端日志，仅输出 API 写入或错误，保持清爽
        if args and str(args[0]).startswith("POST"):
            super().log_message(format, *args)

    def _send_json(self, payload: Any, status: int = HTTPStatus.OK) -> None:
        raw = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(raw)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(raw)

    def _send_file(self, file_path: Path) -> None:
        if not file_path.exists() or not file_path.is_file():
            self.send_error(HTTPStatus.NOT_FOUND, "File not found")
            return
        mime, _ = mimetypes.guess_type(str(file_path))
        if file_path.suffix == ".js":
            mime = "application/javascript; charset=utf-8"
        elif file_path.suffix == ".css":
            mime = "text/css; charset=utf-8"
        elif file_path.suffix == ".html":
            mime = "text/html; charset=utf-8"
        data = file_path.read_bytes()
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", mime or "application/octet-stream")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _check_auth(self, query: dict[str, list[str]]) -> bool:
        expected = self.server.token
        if not expected:
            return True
        provided = self.headers.get("X-Xlsql-Token", "").strip()
        if not provided and "token" in query:
            provided = query["token"][0].strip()
        return provided == expected

    def _read_json_body(self) -> dict[str, Any]:
        length = int(self.headers.get("Content-Length", "0") or "0")
        if length <= 0:
            return {}
        raw = self.rfile.read(length)
        return json.loads(raw.decode("utf-8"))

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path
        query = parse_qs(parsed.query)

        # 静态网页与离线 vendor JS/CSS
        if path in ("/", "/index.html"):
            self._send_file(STATIC_DIR / "index.html")
            return
        if path.startswith("/static/"):
            rel = unquote(path[len("/static/"):]).lstrip("/")
            candidate = (STATIC_DIR / rel).resolve()
            if STATIC_DIR.resolve() not in candidate.parents and candidate != STATIC_DIR.resolve():
                self.send_error(HTTPStatus.FORBIDDEN, "Forbidden")
                return
            self._send_file(candidate)
            return

        # API 鉴权
        if path.startswith("/api/"):
            if not self._check_auth(query):
                self._send_json(
                    {"ok": False, "auth_required": True, "message": "访问口令不正确或未填写，请输入口令后重试。"},
                    status=HTTPStatus.UNAUTHORIZED,
                )
                return

        app = self.server.app
        assert app.db_path is not None

        try:
            if path == "/api/info":
                tables, views = list_tables_and_views(app.db_path)
                table_items = [
                    {
                        "name": t,
                        "readonly": t in app.readonly_tables,
                        "allow_delete": app.allow_delete and (t not in app.no_delete_tables),
                    }
                    for t in tables
                ]
                self._send_json(
                    {
                        "ok": True,
                        "db_name": app.db_path.name,
                        "title": app.title,
                        "auth_required": bool(self.server.token),
                        "tables": table_items,
                        "views": views,
                    }
                )
                return

            if path.startswith("/api/tables/"):
                table_name = unquote(path[len("/api/tables/"):]).strip("/")
                tables, _ = list_tables_and_views(app.db_path)
                if table_name not in tables:
                    self._send_json({"ok": False, "message": f"表不存在: {table_name}"}, status=HTTPStatus.NOT_FOUND)
                    return
                headers, rows, schema, snapshot = pull_table_with_snapshot(
                    app.db_path, table_name, save_snapshot=False
                )
                fk_options = get_fk_option_values(app.db_path, schema)
                self._send_json(
                    {
                        "ok": True,
                        "table": table_name,
                        "headers": headers,
                        "rows": rows,
                        "columns": [
                            {
                                "name": c.name,
                                "col_type": c.col_type,
                                "notnull": c.notnull,
                                "pk": c.pk,
                                "is_generated": c.is_generated,
                                "is_rowid": c.name == "_rowid_",
                                "dflt_value": c.dflt_value,
                            }
                            for c in schema.columns
                        ],
                        "pk_columns": schema.pk_columns,
                        "is_integer_pk": schema.is_integer_pk,
                        "fk_options": fk_options,
                        "check_enums": schema.check_enums,
                        "readonly": table_name in app.readonly_tables,
                        "allow_delete": app.allow_delete and (table_name not in app.no_delete_tables),
                        "snapshot": snapshot,
                    }
                )
                return

            if path.startswith("/api/views/"):
                view_name = unquote(path[len("/api/views/"):]).strip("/")
                _, views = list_tables_and_views(app.db_path)
                if view_name not in views:
                    self._send_json({"ok": False, "message": f"视图不存在: {view_name}"}, status=HTTPStatus.NOT_FOUND)
                    return
                headers, rows = pull_view(app.db_path, view_name)
                self._send_json({"ok": True, "view": view_name, "headers": headers, "rows": rows})
                return

            if path == "/api/health":
                self._send_json({"ok": True, "report": get_db_health_report(app.db_path)})
                return

            if path == "/api/audit":
                limit = int(query.get("limit", ["50"])[0])
                self._send_json({"ok": True, "logs": read_audit_logs(app.db_path, limit=min(limit, 200))})
                return

            self._send_json({"ok": False, "message": f"未知路径: {path}"}, status=HTTPStatus.NOT_FOUND)
        except Exception as exc:
            self._send_json({"ok": False, "message": f"服务端异常：{exc}"}, status=HTTPStatus.INTERNAL_SERVER_ERROR)

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path
        query = parse_qs(parsed.query)

        if not self._check_auth(query):
            self._send_json(
                {"ok": False, "auth_required": True, "message": "访问口令不正确或未填写。"},
                status=HTTPStatus.UNAUTHORIZED,
            )
            return

        app = self.server.app
        assert app.db_path is not None

        try:
            if path.startswith("/api/tables/") and path.endswith("/commit"):
                table_name = unquote(path[len("/api/tables/"):-len("/commit")]).strip("/")
                tables, _ = list_tables_and_views(app.db_path)
                if table_name not in tables:
                    self._send_json({"ok": False, "message": f"表不存在: {table_name}"}, status=HTTPStatus.NOT_FOUND)
                    return

                if table_name in app.readonly_tables:
                    self._send_json(
                        {"ok": False, "message": f"权限拦截：表 [{table_name}] 已设为只读，禁止通过局域网修改！", "error_rows": []},
                        status=HTTPStatus.FORBIDDEN,
                    )
                    return

                body = self._read_json_body()
                headers = body.get("headers") or []
                rows = body.get("rows") or []
                snapshot = body.get("snapshot")
                actor = str(body.get("actor") or "anonymous").strip() or "anonymous"
                client_ip = self.client_address[0]
                allow_del = app.allow_delete and (table_name not in app.no_delete_tables)

                with self.server.write_lock:
                    res = commit_table_rows(
                        db_path=app.db_path,
                        table_name=table_name,
                        excel_headers=headers,
                        excel_rows=rows,
                        start_excel_row=2,
                        before_commit_hooks=app._collect_hooks(app._before_hooks, table_name),
                        after_commit_hooks=app._collect_hooks(app._after_hooks, table_name),
                        snapshot_override=snapshot if isinstance(snapshot, dict) else {},
                        allow_delete=allow_del,
                        actor=actor,
                        client_ip=client_ip,
                        record_audit=True,
                    )
                self._send_json(asdict(res))
                return

            self._send_json({"ok": False, "message": f"未知接口: {path}"}, status=HTTPStatus.NOT_FOUND)
        except Exception as exc:
            self._send_json({"ok": False, "message": f"提交异常：{exc}", "error_rows": []}, status=HTTPStatus.INTERNAL_SERVER_ERROR)


def create_server(
    app: ExcelSQLiteApp,
    host: str = "0.0.0.0",
    port: int = 8765,
    token: str | None = None,
) -> XlsqlHTTPServer:
    if app.db_path is None or not app.db_path.exists():
        raise FileNotFoundError(f"找不到要共享的 SQLite 数据库文件: {app.db_path}")
    return XlsqlHTTPServer((host, port), app=app, token=token)


def run_server(
    app: ExcelSQLiteApp,
    host: str = "0.0.0.0",
    port: int = 8765,
    token: str | None = None,
) -> None:
    srv = create_server(app, host=host, port=port, token=token)
    assert app.db_path is not None
    lan_ips = get_lan_ips()
    print("=" * 60)
    print(f"xlsql 局域网协作服务已启动！数据库: {app.db_path}")
    print(f"  本机访问 : http://127.0.0.1:{port}")
    for ip in lan_ips:
        print(f"  局域网访问: http://{ip}:{port}   (发给同事浏览器直接打开)")
        print(f"  远程Excel: xlsql http://{ip}:{port}" + (f" --token {token}" if token else ""))
    if token:
        print(f"  访问口令 : {token}")
    if app.readonly_tables:
        print(f"  只读保护 : {', '.join(sorted(app.readonly_tables))}")
    if not app.allow_delete or app.no_delete_tables:
        print(f"  防误删   : {'全局禁止删行' if not app.allow_delete else ', '.join(sorted(app.no_delete_tables))}")
    print("  按 Ctrl+C 停止服务（Windows 首次开放局域网请放行防火墙端口）")
    print("=" * 60)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\n[xlsql] 局域网服务已停止。")
    finally:
        srv.server_close()
