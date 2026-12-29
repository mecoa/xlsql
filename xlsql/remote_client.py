"""
远程 Excel (xlwings) 客户端：让局域网同事也能用本地 Microsoft Excel 双向连接 `xlsql serve`。

用法：
    xlsql http://192.168.1.100:8765 --token 1234 --actor 小王
"""

from __future__ import annotations

import getpass
import json
from pathlib import Path
import tkinter as tk
from tkinter import messagebox
from typing import Any
from urllib.error import HTTPError, URLError
from urllib.parse import quote, urlparse
from urllib.request import Request, urlopen

from xlsql.excel_app import (
    ERROR_BG_RGB,
    GENERATED_HEADER_RGB,
    HEADER_BG_RGB,
    VIEW_HEADER_BG_RGB,
    _col_letter,
)
from xlsql.sync_engine import CommitResult


class RemoteExcelSQLiteApp:
    """通过局域网 HTTP 连接 `xlsql serve` 的本地 Excel 前端。"""

    def __init__(
        self,
        server_url: str,
        token: str = "",
        actor: str | None = None,
    ):
        self.server_url = server_url.rstrip("/")
        self.token = token
        self.actor = actor or getpass.getuser()
        self._snapshots: dict[str, dict[str, Any]] = {}
        self._table_meta: dict[str, dict[str, Any]] = {}
        self._views: list[str] = []
        self.db_name: str = "remote.db"

        parsed = urlparse(self.server_url)
        safe_host = (parsed.hostname or "remote").replace(".", "_")
        port = parsed.port or 80
        cache_dir = Path.cwd() / ".sync_cache"
        cache_dir.mkdir(exist_ok=True)
        self.excel_path = cache_dir / f"remote_{safe_host}_{port}.xlsx"

    def _request_json(self, method: str, path: str, payload: dict[str, Any] | None = None) -> dict[str, Any]:
        url = f"{self.server_url}{path}"
        headers = {"Accept": "application/json"}
        if self.token:
            headers["X-Xlsql-Token"] = self.token
        data = None
        if payload is not None:
            data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            headers["Content-Type"] = "application/json; charset=utf-8"

        req = Request(url, data=data, headers=headers, method=method)
        try:
            with urlopen(req, timeout=15) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except HTTPError as he:
            raw = he.read().decode("utf-8", errors="replace")
            try:
                return json.loads(raw)
            except Exception:
                raise RuntimeError(f"服务器返回 HTTP {he.code}: {raw}") from he
        except URLError as ue:
            raise RuntimeError(f"无法连接局域网服务 {self.server_url}: {ue.reason}") from ue

    def fetch_info(self) -> dict[str, Any]:
        info = self._request_json("GET", "/api/info")
        if not info.get("ok"):
            raise RuntimeError(info.get("message", "无法连接服务器"))
        self.db_name = info["db_name"]
        self._views = info.get("views", [])
        return info

    def build_workbook(self) -> Path:
        import openpyxl
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.worksheet.datavalidation import DataValidation

        info = self.fetch_info()
        wb = openpyxl.Workbook()
        wb.remove(wb.active)

        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        gen_fill = PatternFill(start_color="607286", end_color="607286", fill_type="solid")
        view_fill = PatternFill(start_color="2E7548", end_color="2E7548", fill_type="solid")
        header_font = Font(name="Microsoft YaHei UI", size=10, bold=True, color="FFFFFF")
        body_font = Font(name="Microsoft YaHei UI", size=10)

        for t_info in info["tables"]:
            tname = t_info["name"]
            tdata = self._request_json("GET", f"/api/tables/{quote(tname)}")
            self._snapshots[tname] = tdata["snapshot"]
            self._table_meta[tname] = tdata

            headers = tdata["headers"]
            rows = tdata["rows"]
            cols = tdata["columns"]
            ws = wb.create_sheet(title=tname[:31])
            ws.append(headers)
            for row in rows:
                ws.append(row)

            for c_idx, col in enumerate(cols, start=1):
                cell = ws.cell(row=1, column=c_idx)
                cell.fill = gen_fill if (col["is_generated"] or col["is_rowid"] or tdata["readonly"]) else header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if "TEXT" in col["col_type"]:
                    for r_idx in range(2, len(rows) + 2):
                        ws.cell(row=r_idx, column=c_idx).number_format = "@"

            for r_idx in range(2, len(rows) + 2):
                for c_idx in range(1, len(headers) + 1):
                    ws.cell(row=r_idx, column=c_idx).font = body_font

            ws.freeze_panes = "A2"
            if headers:
                ws.auto_filter.ref = f"A1:{_col_letter(len(headers))}{max(len(rows) + 1, 2)}"
            for c_idx, h in enumerate(headers, start=1):
                max_len = max([len(str(h)) * 1.5] + [len(str(r[c_idx - 1] or "")) * 1.3 for r in rows])
                ws.column_dimensions[_col_letter(c_idx)].width = min(max(max_len + 4, 12), 36)

            # 自动挂上服务端返回的外键与 CHECK 下拉列表
            all_dropdowns: dict[str, list[Any]] = {}
            all_dropdowns.update(tdata.get("check_enums", {}))
            all_dropdowns.update(tdata.get("fk_options", {}))
            for col_name, opts in all_dropdowns.items():
                if col_name in headers and opts:
                    formula_str = '"' + ",".join(str(x) for x in opts) + '"'
                    if len(formula_str) <= 255:
                        col_l = _col_letter(headers.index(col_name) + 1)
                        dv = DataValidation(type="list", formula1=formula_str, allow_blank=True)
                        ws.add_data_validation(dv)
                        dv.add(f"{col_l}2:{col_l}1000")

        for vname in info["views"]:
            vdata = self._request_json("GET", f"/api/views/{quote(vname)}")
            headers, rows = vdata["headers"], vdata["rows"]
            ws = wb.create_sheet(title=vname[:31])
            ws.append(headers)
            for row in rows:
                ws.append(row)
            for c_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=1, column=c_idx)
                cell.fill = view_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            ws.freeze_panes = "A2"

        wb.save(self.excel_path)
        return self.excel_path

    def get_or_open_book(self):
        import xlwings as xw

        if not self.excel_path.exists():
            self.build_workbook()
        target_name = self.excel_path.name.lower()
        for app in xw.apps:
            for bk in app.books:
                if bk.name.lower() == target_name:
                    return bk
        return xw.Book(str(self.excel_path))

    def _write_sheet(self, sheet, headers: list[str], rows: list[list], cols: list[dict] | None = None, readonly: bool = False) -> None:
        used = sheet.used_range
        if used is not None:
            used.clear_contents()
            used.color = None
        sheet.range("A1").value = headers
        if rows:
            if cols:
                for idx, col in enumerate(cols, start=1):
                    if "TEXT" in col["col_type"]:
                        col_l = _col_letter(idx)
                        sheet.range(f"{col_l}2:{col_l}{len(rows) + 50}").number_format = "@"
            sheet.range("A2").value = rows
        if cols is None:
            rng = sheet.range((1, 1), (1, len(headers)))
            rng.color = VIEW_HEADER_BG_RGB
            rng.api.Font.Bold = True
            rng.api.Font.Color = 0xFFFFFF
        else:
            for idx, col in enumerate(cols, start=1):
                c = sheet.range((1, idx))
                c.color = GENERATED_HEADER_RGB if (col["is_generated"] or col["is_rowid"] or readonly) else HEADER_BG_RGB
                c.api.Font.Bold = True
                c.api.Font.Color = 0xFFFFFF
        sheet.autofit("columns")

    def refresh_all(self, book=None) -> str:
        if book is None:
            book = self.get_or_open_book()
        info = self.fetch_info()
        sheet_names = {s.name for s in book.sheets}
        summary: list[str] = []

        for t_info in info["tables"]:
            tname = t_info["name"]
            tdata = self._request_json("GET", f"/api/tables/{quote(tname)}")
            self._snapshots[tname] = tdata["snapshot"]
            self._table_meta[tname] = tdata
            sname = tname[:31]
            sheet = book.sheets[sname] if sname in sheet_names else book.sheets.add(name=sname)
            sheet_names.add(sname)
            self._write_sheet(sheet, tdata["headers"], tdata["rows"], cols=tdata["columns"], readonly=tdata["readonly"])
            summary.append(f"{tname}({len(tdata['rows'])}行)")

        for vname in info["views"]:
            vdata = self._request_json("GET", f"/api/views/{quote(vname)}")
            sname = vname[:31]
            sheet = book.sheets[sname] if sname in sheet_names else book.sheets.add(name=sname, after=book.sheets[-1])
            sheet_names.add(sname)
            self._write_sheet(sheet, vdata["headers"], vdata["rows"], cols=None)

        return "已从局域网服务器刷新：" + "、".join(summary)

    def commit_active_sheet(self, book=None) -> CommitResult:
        if book is None:
            book = self.get_or_open_book()
        sheet = book.sheets.active
        sname = sheet.name
        table_match = next((t for t in self._table_meta if t[:31] == sname), None)
        if table_match is None:
            return CommitResult(ok=False, message=f"[{sname}] 是只读视图或非服务端表，无法提交。")

        used = sheet.used_range
        if used is None:
            return CommitResult(ok=False, message="当前工作表为空。")
        last_row, last_col = used.last_cell.row, used.last_cell.column
        headers = sheet.range((1, 1), (1, last_col)).options(ndim=1).value
        if not isinstance(headers, list):
            headers = [headers]
        rows = [] if last_row < 2 else sheet.range((2, 1), (last_row, last_col)).options(ndim=2).value

        # 序列化 datetime/date（避免 JSON 编码失败）
        clean_rows: list[list[Any]] = []
        for r in rows:
            clean_r = []
            for v in r:
                if hasattr(v, "strftime"):
                    clean_r.append(v.strftime("%Y-%m-%d") if getattr(v, "hour", 0) == 0 and getattr(v, "minute", 0) == 0 else v.strftime("%Y-%m-%d %H:%M:%S"))
                else:
                    clean_r.append(v)
            clean_rows.append(clean_r)

        if clean_rows and headers:
            sheet.range((2, 1), (len(clean_rows) + 1, len(headers))).color = None

        resp = self._request_json(
            "POST",
            f"/api/tables/{quote(table_match)}/commit",
            payload={
                "headers": headers,
                "rows": clean_rows,
                "snapshot": self._snapshots.get(table_match, {}),
                "actor": self.actor,
            },
        )
        res = CommitResult(
            ok=bool(resp.get("ok")),
            inserted=int(resp.get("inserted", 0)),
            updated=int(resp.get("updated", 0)),
            deleted=int(resp.get("deleted", 0)),
            skipped=int(resp.get("skipped", 0)),
            message=str(resp.get("message", "")),
            error_rows=list(resp.get("error_rows") or []),
        )
        if not res.ok:
            col_count = max(len(headers), 1)
            for r_num in res.error_rows:
                if r_num >= 2:
                    sheet.range((r_num, 1), (r_num, col_count)).color = ERROR_BG_RGB
            if res.error_rows:
                try:
                    sheet.range((res.error_rows[0], 1)).select()
                except Exception:
                    pass
            return res

        # 成功后回刷最新表和视图
        self.refresh_all(book)
        return res

    def run(self) -> None:
        self.build_workbook()
        book = self.get_or_open_book()
        self.refresh_all(book)

        root = tk.Tk()
        root.title(f"xlsql 远程控制台 - {self.db_name}")
        root.attributes("-topmost", True)
        root.resizable(False, False)
        root.configure(bg="#F5F7FA")

        screen_w = root.winfo_screenwidth()
        win_w, win_h = 340, 250
        root.geometry(f"{win_w}x{win_h}+{screen_w - win_w - 30}+80")

        status_var = tk.StringVar(value=f"已连服务器：{self.server_url}\n操作人：{self.actor}")

        tk.Label(
            root,
            text=f"🌐 {self.db_name} ({self.actor})",
            font=("Microsoft YaHei UI", 10, "bold"),
            bg="#1F4E78",
            fg="white",
            pady=8,
        ).pack(fill=tk.X)

        btn_frame = tk.Frame(root, bg="#F5F7FA", padx=12, pady=8)
        btn_frame.pack(fill=tk.BOTH, expand=True)

        def _safe(fn):
            try:
                fn()
            except Exception as exc:
                err_text = str(exc)
                if "-2147418111" in err_text or "rejected by callee" in err_text.lower():
                    friendly = "Excel 正处于单元格编辑状态，请先按一下回车（Enter）或 Esc 再点按钮！"
                    status_var.set(friendly)
                    messagebox.showwarning("请先退出编辑", friendly, parent=root)
                    return
                status_var.set(f"异常：{exc}")
                messagebox.showerror("操作失败", str(exc), parent=root)

        def on_refresh():
            _safe(lambda: status_var.set(self.refresh_all()))

        def on_commit():
            def _do():
                res = self.commit_active_sheet()
                status_var.set(res.message)
                if res.ok:
                    messagebox.showinfo("提交成功", res.message, parent=root)
                else:
                    messagebox.showwarning("已被服务器拦截并回滚", res.message, parent=root)
            _safe(_do)

        def on_health():
            def _do():
                data = self._request_json("GET", "/api/health")
                rep = data["report"]
                msg = (
                    f"服务器：{self.server_url}\n"
                    f"模式：{rep['journal_mode'].upper()} | 外键：{'开' if rep['foreign_keys'] else '关'}\n"
                    f"索引数：{len(rep['indexes'])} | 触发器数：{len(rep['triggers'])} | 外键违规：{len(rep['foreign_key_violations'])}"
                )
                messagebox.showinfo("服务端 SQLite 状态", msg, parent=root)
            _safe(_do)

        btn_style = {"font": ("Microsoft YaHei UI", 10), "pady": 5, "cursor": "hand2", "relief": tk.GROOVE}
        tk.Button(btn_frame, text="🔄 从局域网服务器刷新", bg="#E8F1FA", command=on_refresh, **btn_style).pack(fill=tk.X, pady=3)
        tk.Button(btn_frame, text="💾 提交当前表到服务器", bg="#DDF3E4", command=on_commit, **btn_style).pack(fill=tk.X, pady=3)
        tk.Button(btn_frame, text="🔍 检查服务器库状态", bg="#FFFFFF", command=on_health, **btn_style).pack(fill=tk.X, pady=3)

        tk.Label(
            root,
            textvariable=status_var,
            font=("Microsoft YaHei UI", 8),
            bg="#EAEFF5",
            fg="#2C3E50",
            justify=tk.LEFT,
            wraplength=315,
            anchor="w",
            padx=10,
            pady=6,
        ).pack(fill=tk.X, side=tk.BOTTOM)

        root.mainloop()
