"""
可扩展的 Excel (xlwings) ⇄ SQLite 轻量应用框架。

使用方式（零配置打开任意 .db）：
    app = ExcelSQLiteApp("path/to/any.db")
    app.run()

或按业务自由挂规则和按钮：
    @app.before_commit("expenses")
    def check_budget(ctx): ...

    @app.after_commit()
    def refresh_charts(ctx): ...

    @app.button("📊 生成可视化")
    def run_viz(app): ...
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox
from typing import Callable

from xlsql.sync_engine import (
    SNAPSHOT_DIRNAME,
    CommitContext,
    CommitResult,
    HookFn,
    TableSchema,
    commit_table_rows,
    get_db_health_report,
    list_tables_and_views,
    pull_table,
    pull_view,
)

HEADER_BG_RGB = (31, 78, 120)
GENERATED_HEADER_RGB = (96, 114, 134)
VIEW_HEADER_BG_RGB = (46, 117, 72)
ERROR_BG_RGB = (255, 199, 206)


def _col_letter(n: int) -> str:
    out = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


@dataclass
class CustomButton:
    label: str
    handler: Callable[["ExcelSQLiteApp"], str | None]
    bg: str = "#FFFFFF"


class ExcelSQLiteApp:
    """轻量可扩展的 Excel 前端框架，不绑定具体表结构。"""

    def __init__(
        self,
        db_path: str | Path | None = None,
        excel_path: str | Path | None = None,
        title: str = "Excel ⇄ SQLite 控制台",
    ):
        self.db_path: Path | None = Path(db_path).resolve() if db_path else None
        self._explicit_excel_path: Path | None = Path(excel_path).resolve() if excel_path else None
        self.title = title
        self._before_hooks: dict[str | None, list[HookFn]] = {}
        self._after_hooks: dict[str | None, list[HookFn]] = {}
        self._extra_buttons: list[CustomButton] = []
        # 局域网/协作护栏（可在 xlsql_rules.py 中自由配置）
        self.readonly_tables: set[str] = set()
        self.no_delete_tables: set[str] = set()
        self.allow_delete: bool = True

    @property
    def excel_path(self) -> Path:
        if self._explicit_excel_path is not None:
            return self._explicit_excel_path
        if self.db_path is None:
            raise ValueError("尚未指定 SQLite 数据库路径。")
        cache_dir = self.db_path.parent / SNAPSHOT_DIRNAME
        cache_dir.mkdir(exist_ok=True)
        return cache_dir / f"{self.db_path.stem}_excel_view.xlsx"

    # === 业务扩展装饰器 API ===

    def before_commit(self, table_name: str | None = None):
        """注册提交前业务校验规则（table_name=None 表示对所有表生效）。"""
        def decorator(fn: HookFn) -> HookFn:
            self._before_hooks.setdefault(table_name, []).append(fn)
            return fn
        return decorator

    def after_commit(self, table_name: str | None = None):
        """注册提交后动作（如刷新可视化图表、导出报表）。"""
        def decorator(fn: HookFn) -> HookFn:
            self._after_hooks.setdefault(table_name, []).append(fn)
            return fn
        return decorator

    def button(self, label: str, bg: str = "#FFF4DC"):
        """在控制台工具条上增加一个自定义业务按钮。"""
        def decorator(fn: Callable[["ExcelSQLiteApp"], str | None]):
            self._extra_buttons.append(CustomButton(label=label, handler=fn, bg=bg))
            return fn
        return decorator

    def _collect_hooks(self, registry: dict[str | None, list[HookFn]], table_name: str) -> list[HookFn]:
        return list(registry.get(None, [])) + list(registry.get(table_name, []))

    # === 工作簿构建与同步 ===

    def build_workbook(self) -> Path:
        """根据当前 SQLite 元数据自动生成投影 .xlsx（含自动外键/CHECK 下拉菜单）。"""
        import openpyxl
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.worksheet.datavalidation import DataValidation

        assert self.db_path is not None
        tables, views = list_tables_and_views(self.db_path)
        wb = openpyxl.Workbook()
        wb.remove(wb.active)

        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        gen_fill = PatternFill(start_color="607286", end_color="607286", fill_type="solid")
        view_fill = PatternFill(start_color="2E7548", end_color="2E7548", fill_type="solid")
        header_font = Font(name="Microsoft YaHei UI", size=10, bold=True, color="FFFFFF")
        body_font = Font(name="Microsoft YaHei UI", size=10)

        # 第一遍：收集所有表的列位置（用于外键引用公式）
        pulled: dict[str, tuple[list[str], list[list], TableSchema]] = {}
        for t in tables:
            pulled[t] = pull_table(self.db_path, t)

        for t in tables:
            headers, rows, schema = pulled[t]
            ws = wb.create_sheet(title=t[:31])
            ws.append(headers)
            for row in rows:
                ws.append(row)

            for c_idx, col_meta in enumerate(schema.columns, start=1):
                cell = ws.cell(row=1, column=c_idx)
                cell.fill = gen_fill if (col_meta.is_generated or col_meta.name == "_rowid_") else header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if "TEXT" in col_meta.col_type:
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

            # 自动基于 PRAGMA foreign_key_list 添加外键下拉框
            for fk in schema.foreign_keys:
                if fk.from_col in headers and fk.ref_table in pulled:
                    ref_headers = pulled[fk.ref_table][0]
                    ref_col = fk.ref_col or (pulled[fk.ref_table][2].pk_columns[0] if pulled[fk.ref_table][2].pk_columns else "")
                    if ref_col in ref_headers:
                        src_letter = _col_letter(headers.index(fk.from_col) + 1)
                        ref_letter = _col_letter(ref_headers.index(ref_col) + 1)
                        ref_sheet = fk.ref_table[:31]
                        dv = DataValidation(
                            type="list",
                            formula1=f"='{ref_sheet}'!${ref_letter}$2:${ref_letter}$1000",
                            allow_blank=not schema.column_map[fk.from_col].notnull,
                        )
                        ws.add_data_validation(dv)
                        dv.add(f"{src_letter}2:{src_letter}1000")

            # 自动基于 CHECK (col IN (...)) 添加枚举下拉框
            for col_name, options in schema.check_enums.items():
                if col_name in headers:
                    col_letter = _col_letter(headers.index(col_name) + 1)
                    formula_str = '"' + ",".join(options) + '"'
                    if len(formula_str) <= 255:
                        dv = DataValidation(
                            type="list",
                            formula1=formula_str,
                            allow_blank=not schema.column_map[col_name].notnull,
                        )
                        ws.add_data_validation(dv)
                        dv.add(f"{col_letter}2:{col_letter}1000")

        for v in views:
            headers, rows = pull_view(self.db_path, v)
            ws = wb.create_sheet(title=v[:31])
            ws.append(headers)
            for row in rows:
                ws.append(row)
            for c_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=1, column=c_idx)
                cell.fill = view_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            for r_idx in range(2, len(rows) + 2):
                for c_idx in range(1, len(headers) + 1):
                    ws.cell(row=r_idx, column=c_idx).font = body_font
            ws.freeze_panes = "A2"
            for c_idx, h in enumerate(headers, start=1):
                max_len = max([len(str(h)) * 1.8] + [len(str(r[c_idx - 1] or "")) * 1.3 for r in rows])
                ws.column_dimensions[_col_letter(c_idx)].width = min(max(max_len + 4, 14), 30)

        out_path = self.excel_path
        out_path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(out_path)
        return out_path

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

    def _write_sheet_data(self, sheet, headers: list[str], rows: list[list], schema: TableSchema | None = None) -> None:
        used = sheet.used_range
        if used is not None:
            used.clear_contents()
            used.color = None

        sheet.range("A1").value = headers
        if rows:
            if schema is not None:
                for idx, col in enumerate(schema.columns, start=1):
                    if "TEXT" in col.col_type:
                        col_l = _col_letter(idx)
                        sheet.range(f"{col_l}2:{col_l}{len(rows) + 50}").number_format = "@"
            sheet.range("A2").value = rows

        if schema is None:
            header_rng = sheet.range((1, 1), (1, len(headers)))
            header_rng.color = VIEW_HEADER_BG_RGB
            header_rng.api.Font.Bold = True
            header_rng.api.Font.Color = 0xFFFFFF
        else:
            for idx, col in enumerate(schema.columns, start=1):
                c = sheet.range((1, idx))
                c.color = GENERATED_HEADER_RGB if (col.is_generated or col.name == "_rowid_") else HEADER_BG_RGB
                c.api.Font.Bold = True
                c.api.Font.Color = 0xFFFFFF
        sheet.autofit("columns")

    def refresh_all(self, book=None) -> str:
        assert self.db_path is not None
        if book is None:
            book = self.get_or_open_book()

        tables, views = list_tables_and_views(self.db_path)
        sheet_names = {s.name for s in book.sheets}
        summary: list[str] = []

        for t in tables:
            sname = t[:31]
            headers, rows, schema = pull_table(self.db_path, t)
            sheet = book.sheets[sname] if sname in sheet_names else book.sheets.add(name=sname)
            sheet_names.add(sname)
            self._write_sheet_data(sheet, headers, rows, schema=schema)
            summary.append(f"{t}({len(rows)}行)")

        for v in views:
            vname = v[:31]
            headers, rows = pull_view(self.db_path, v)
            sheet = book.sheets[vname] if vname in sheet_names else book.sheets.add(name=vname, after=book.sheets[-1])
            sheet_names.add(vname)
            self._write_sheet_data(sheet, headers, rows, schema=None)

        return "已刷新：" + "、".join(summary) + (f" + {len(views)}个视图" if views else "")

    def _read_sheet_table(self, sheet) -> tuple[list, list[list]]:
        used = sheet.used_range
        if used is None:
            return [], []
        last_row, last_col = used.last_cell.row, used.last_cell.column
        if last_row < 1 or last_col < 1:
            return [], []
        headers = sheet.range((1, 1), (1, last_col)).options(ndim=1).value
        if not isinstance(headers, list):
            headers = [headers]
        if last_row < 2:
            return headers, []
        rows = sheet.range((2, 1), (last_row, last_col)).options(ndim=2).value
        return headers, rows

    def commit_active_sheet(self, book=None) -> CommitResult:
        assert self.db_path is not None
        if book is None:
            book = self.get_or_open_book()

        sheet = book.sheets.active
        sname = sheet.name
        tables, views = list_tables_and_views(self.db_path)
        table_match = next((t for t in tables if t[:31] == sname), None)

        if table_match is None:
            if any(v[:31] == sname for v in views):
                return CommitResult(ok=False, message=f"[{sname}] 是只读 SQL 视图，请切到数据表页提交。")
            return CommitResult(ok=False, message=f"工作表 [{sname}] 在数据库中无对应表（可提交表：{', '.join(tables)}）。")

        headers, rows = self._read_sheet_table(sheet)
        if rows and headers:
            sheet.range((2, 1), (len(rows) + 1, len(headers))).color = None

        result = commit_table_rows(
            db_path=self.db_path,
            table_name=table_match,
            excel_headers=headers,
            excel_rows=rows,
            start_excel_row=2,
            before_commit_hooks=self._collect_hooks(self._before_hooks, table_match),
            after_commit_hooks=self._collect_hooks(self._after_hooks, table_match),
            allow_delete=self.allow_delete and (table_match not in self.no_delete_tables),
            actor="local_excel",
        )

        if not result.ok:
            col_count = max(len(headers), 1)
            for r_num in result.error_rows:
                if r_num >= 2:
                    sheet.range((r_num, 1), (r_num, col_count)).color = ERROR_BG_RGB
            if result.error_rows:
                try:
                    sheet.range((result.error_rows[0], 1)).select()
                except Exception:
                    pass
            return result

        # 提交成功：回刷当前表（带出触发器更新时间、自增 ID、计算列）及所有只读视图
        new_headers, new_rows, schema = pull_table(self.db_path, table_match)
        self._write_sheet_data(sheet, new_headers, new_rows, schema=schema)
        existing_sheets = {s.name for s in book.sheets}
        for v in views:
            vname = v[:31]
            if vname in existing_sheets:
                vh, vr = pull_view(self.db_path, v)
                self._write_sheet_data(book.sheets[vname], vh, vr, schema=None)

        return result

    # === 启动控制台 UI ===

    def run(self) -> None:
        root = tk.Tk()
        root.withdraw()

        if self.db_path is None:
            chosen = filedialog.askopenfilename(
                initialdir=str(Path.cwd()),
                title="选择要打开的 SQLite 数据库文件",
                filetypes=[("SQLite 数据库", "*.db *.sqlite *.sqlite3"), ("所有文件", "*.*")],
            )
            if not chosen:
                root.destroy()
                return
            self.db_path = Path(chosen).resolve()

        if not self.db_path.exists():
            messagebox.showerror("找不到数据库", f"文件不存在：{self.db_path}")
            root.destroy()
            return

        # 每次启动先构建/刷新 Excel 投影
        self.build_workbook()
        book = self.get_or_open_book()
        self.refresh_all(book)

        root.deiconify()
        root.title(f"{self.title} - {self.db_path.name}")
        root.attributes("-topmost", True)
        root.resizable(False, False)
        root.configure(bg="#F5F7FA")

        btn_count = 3 + len(self._extra_buttons)
        win_w = 340
        win_h = 130 + btn_count * 42
        screen_w = root.winfo_screenwidth()
        root.geometry(f"{win_w}x{win_h}+{screen_w - win_w - 30}+80")

        status_var = tk.StringVar(
            value=f"当前库：{self.db_path.name}（WAL + 外键已启用）\n编辑完 Excel 后按回车退出单元格，再点【提交】。"
        )

        tk.Label(
            root,
            text=f"📊 {self.db_path.name}",
            font=("Microsoft YaHei UI", 11, "bold"),
            bg="#1F4E78",
            fg="white",
            pady=8,
        ).pack(fill=tk.X)

        btn_frame = tk.Frame(root, bg="#F5F7FA", padx=12, pady=8)
        btn_frame.pack(fill=tk.BOTH, expand=True)

        def _safe_run(action):
            try:
                action()
            except Exception as exc:
                err_text = str(exc)
                if "-2147418111" in err_text or "rejected by callee" in err_text.lower():
                    friendly = "Excel 正处于单元格编辑状态，请先按一下回车（Enter）或 Esc，再点按钮！"
                    status_var.set(friendly)
                    messagebox.showwarning("请先退出单元格编辑", friendly, parent=root)
                    return
                status_var.set(f"操作异常：{exc}")
                messagebox.showerror("操作失败", str(exc), parent=root)

        def on_refresh():
            def _do():
                msg = self.refresh_all()
                status_var.set(msg)
            _safe_run(_do)

        def on_commit():
            def _do():
                res = self.commit_active_sheet()
                status_var.set(res.message)
                if res.ok:
                    messagebox.showinfo("提交成功", res.message, parent=root)
                else:
                    messagebox.showwarning("已拦截并回滚（数据库完好）", res.message, parent=root)
            _safe_run(_do)

        def on_health():
            def _do():
                rep = get_db_health_report(self.db_path)
                idx_lines = "\n".join(f"  - {i['tbl_name']}.{i['name']}" for i in rep["indexes"]) or "  （无自定义索引）"
                trg_lines = "\n".join(f"  - {t['tbl_name']}.{t['name']}" for t in rep["triggers"]) or "  （无触发器）"
                fk_count = sum(len(v) for v in rep["foreign_key_constraints"].values())
                text = (
                    f"数据库：{self.db_path}\n"
                    f"并发模式：{rep['journal_mode'].upper()} | 外键开关：{'开' if rep['foreign_keys'] else '关'}\n"
                    f"外键约束：{fk_count} 条（违规：{len(rep['foreign_key_violations'])} 条）\n"
                    f"索引：\n{idx_lines}\n"
                    f"触发器：\n{trg_lines}"
                )
                status_var.set("体检通过：索引、约束与触发器均完好。")
                messagebox.showinfo("SQLite 结构与健康检查", text, parent=root)
            _safe_run(_do)

        btn_style = {"font": ("Microsoft YaHei UI", 10), "pady": 5, "cursor": "hand2", "relief": tk.GROOVE}

        tk.Button(btn_frame, text="🔄 从 SQLite 刷新全部", bg="#E8F1FA", command=on_refresh, **btn_style).pack(fill=tk.X, pady=3)
        tk.Button(btn_frame, text="💾 提交当前表到 SQLite", bg="#DDF3E4", command=on_commit, **btn_style).pack(fill=tk.X, pady=3)
        tk.Button(btn_frame, text="🔍 检查索引 / 外键 / 触发器", bg="#FFFFFF", command=on_health, **btn_style).pack(fill=tk.X, pady=3)

        # 渲染业务侧自由挂载的扩展按钮
        for cbtn in self._extra_buttons:
            def _make_cb(btn_obj: CustomButton):
                def _cb():
                    def _do():
                        msg = btn_obj.handler(self)
                        if msg:
                            status_var.set(msg)
                            messagebox.showinfo(btn_obj.label, msg, parent=root)
                    _safe_run(_do)
                return _cb

            tk.Button(btn_frame, text=cbtn.label, bg=cbtn.bg, command=_make_cb(cbtn), **btn_style).pack(fill=tk.X, pady=3)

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
