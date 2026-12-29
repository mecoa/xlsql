"""
xlsql 命令行入口（通过 `uv tool install -e .` 全局安装，可在任意业务工作目录直接启动）。

常用命令：
    xlsql                                # 自动发现当前目录 .db 与 xlsql_rules.py 并用本地 Excel 打开
    xlsql budget.db                      # 直接打开指定 SQLite 文件
    xlsql http://192.168.1.100:8765      # 用本地 Excel 远程连接同事开启的局域网服务
    xlsql serve                          # 启动局域网共享服务（浏览器网页 Excel + 远程 Excel 双端支持）
    xlsql serve --token 1234 --readonly departments --no-delete
    xlsql init-rules                     # 在当前目录生成 xlsql_rules.py 业务规则模板
    xlsql check [budget.db]              # 终端体检 SQLite 的 WAL / 外键 / 索引 / 触发器
"""

from __future__ import annotations

import argparse
import importlib.util
from pathlib import Path
import sys
from types import ModuleType

from xlsql.excel_app import ExcelSQLiteApp
from xlsql.remote_client import RemoteExcelSQLiteApp
from xlsql.server import run_server
from xlsql.sync_engine import get_db_health_report

DEFAULT_RULES_FILENAME = "xlsql_rules.py"
DB_EXTENSIONS = (".db", ".sqlite", ".sqlite3")

RULES_TEMPLATE = '''"""
当前业务目录的 xlsql 规则配置文件。
在该目录直接运行 `xlsql` 或 `xlsql serve` 时会自动加载本文件。

可用能力：
  - app.readonly_tables.add("主表名")   : 局域网协作时禁止修改主表
  - app.no_delete_tables.add("明细表")  : 禁止删行（只允许新增和修改）
  - @app.before_commit("表名")          : 事务内自定义业务校验（抛 BusinessRuleError 自动回滚并标红）
  - @app.after_commit()                 : 提交成功后自动执行（例如刷新可视化脚本）
  - @app.button("按钮名")               : 往本地悬浮控制台上添加自定义按钮
"""

from pathlib import Path
from xlsql import BusinessRuleError, CommitContext, ExcelSQLiteApp


def configure(app: ExcelSQLiteApp) -> None:
    """xlsql 启动时自动调用本函数，把你的业务规则挂到 app 上。"""
    # app.title = "我的业务台账"
{db_hint}

    # 局域网协作护栏（按需取消注释）：
    # app.readonly_tables.add("departments")
    # app.no_delete_tables.add("expenses")

    # 示例 1：提交前校验（把表名和字段名改成你自己的即可启用）
    # @app.before_commit("your_table")
    # def check_something(ctx: CommitContext) -> None:
    #     for row_num, row in ctx.inserted_rows:
    #         if (row.get("amount") or 0) > 50000 and not row.get("note"):
    #             raise BusinessRuleError("大额记录必须填写备注！", error_rows=[row_num])

    # 示例 2：提交后自动触发可视化脚本
    # @app.after_commit()
    # def run_viz_after_save(ctx: CommitContext) -> None:
    #     import subprocess
    #     subprocess.Popen(["python", "viz.py"])
'''


def find_db_files(directory: Path) -> list[Path]:
    found: list[Path] = []
    for p in sorted(directory.iterdir(), key=lambda x: x.name.lower()):
        if p.is_file() and p.suffix.lower() in DB_EXTENSIONS:
            found.append(p.resolve())
    return found


def resolve_db_path(explicit_db: str | None, cwd: Path) -> Path | None:
    if explicit_db:
        p = Path(explicit_db)
        return (p if p.is_absolute() else (cwd / p)).resolve()
    candidates = find_db_files(cwd)
    if len(candidates) == 1:
        return candidates[0]
    return None


def _load_rules_module(rules_path: Path, cwd: Path) -> ModuleType:
    cwd_str = str(cwd)
    added_sys_path = False
    if cwd_str not in sys.path:
        sys.path.insert(0, cwd_str)
        added_sys_path = True
    try:
        spec = importlib.util.spec_from_file_location("xlsql_user_rules", rules_path)
        if spec is None or spec.loader is None:
            raise RuntimeError(f"无法加载规则文件: {rules_path}")
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        return mod
    finally:
        if added_sys_path and sys.path and sys.path[0] == cwd_str:
            sys.path.pop(0)


def build_app(
    explicit_db: str | None = None,
    rules_file: str | None = None,
    raw: bool = False,
    cwd: Path | None = None,
) -> ExcelSQLiteApp:
    """根据当前工作目录自动发现数据库与规则文件，组装出可运行的 ExcelSQLiteApp。"""
    work_dir = (cwd or Path.cwd()).resolve()
    resolved_db = resolve_db_path(explicit_db, work_dir)

    rules_path: Path | None = None
    if not raw:
        if rules_file:
            rp = Path(rules_file)
            rules_path = (rp if rp.is_absolute() else (work_dir / rp)).resolve()
            if not rules_path.exists():
                raise FileNotFoundError(f"指定的规则文件不存在: {rules_path}")
        else:
            default_rules = work_dir / DEFAULT_RULES_FILENAME
            if default_rules.exists():
                rules_path = default_rules

    if rules_path is None:
        return ExcelSQLiteApp(db_path=resolved_db, title=f"xlsql - {work_dir.name}")

    mod = _load_rules_module(rules_path, work_dir)

    if hasattr(mod, "configure") and callable(mod.configure):
        app = ExcelSQLiteApp(db_path=resolved_db, title=f"xlsql - {work_dir.name}")
        mod.configure(app)
        if explicit_db and resolved_db is not None:
            app.db_path = resolved_db
        elif app.db_path is None:
            app.db_path = resolve_db_path(None, work_dir)
        return app

    if hasattr(mod, "app") and isinstance(mod.app, ExcelSQLiteApp):
        app = mod.app
        if explicit_db and resolved_db is not None:
            app.db_path = resolved_db
        elif app.db_path is None:
            app.db_path = resolve_db_path(None, work_dir)
        return app

    raise RuntimeError(
        f"规则文件 {rules_path.name} 中未找到 `configure(app)` 函数或 `app = ExcelSQLiteApp(...)` 对象。"
    )


def cmd_init_rules(db_arg: str | None, force: bool, cwd: Path) -> int:
    target = cwd / DEFAULT_RULES_FILENAME
    if target.exists() and not force:
        print(f"当前目录已存在 {target.name}（如需覆盖请加 --force）。")
        return 1

    detected = resolve_db_path(db_arg, cwd)
    if detected:
        rel_name = detected.name if detected.parent == cwd else str(detected)
        db_hint = f'    # app.db_path = Path(__file__).parent / "{rel_name}"'
    else:
        db_hint = '    # app.db_path = Path(__file__).parent / "your_data.db"'

    target.write_text(RULES_TEMPLATE.format(db_hint=db_hint), encoding="utf-8")
    print(f"已生成业务规则模板: {target}")
    print("现在编辑该文件加入你的规则，然后在此目录运行 `xlsql` 或 `xlsql serve` 即可生效！")
    return 0


def cmd_check(db_arg: str | None, cwd: Path) -> int:
    db_path = resolve_db_path(db_arg, cwd)
    if db_path is None:
        candidates = find_db_files(cwd)
        if not candidates:
            print("当前目录未找到 .db / .sqlite 文件，请指定路径：xlsql check <数据库路径>")
        else:
            names = ", ".join(p.name for p in candidates)
            print(f"当前目录存在多个数据库（{names}），请指定要检查的一个：xlsql check <文件名>")
        return 1
    if not db_path.exists():
        print(f"找不到数据库文件: {db_path}")
        return 1

    rep = get_db_health_report(db_path)
    print(f"数据库文件 : {db_path}")
    print(f"日志模式   : {rep['journal_mode'].upper()}")
    print(f"外键开关   : {'ON' if rep['foreign_keys'] else 'OFF'}")
    print(f"数据表 ({len(rep['tables'])}) : {', '.join(rep['tables']) or '无'}")
    print(f"只读视图({len(rep['views'])}): {', '.join(rep['views']) or '无'}")
    print(f"索引 ({len(rep['indexes'])})   :")
    for idx in rep["indexes"]:
        print(f"  - {idx['tbl_name']}.{idx['name']}")
    print(f"触发器 ({len(rep['triggers'])}) :")
    for trg in rep["triggers"]:
        print(f"  - {trg['tbl_name']}.{trg['name']}")
    print(f"外键违规   : {len(rep['foreign_key_violations'])} 条")
    return 0 if not rep["foreign_key_violations"] else 2


def cmd_serve(args_list: list[str], cwd: Path) -> int:
    sub = argparse.ArgumentParser(
        prog="xlsql serve",
        description="启动局域网协作服务：同事可通过浏览器零安装编辑表格，或通过 `xlsql http://IP:PORT` 连本地 Excel。",
    )
    sub.add_argument("db", nargs="?", help="SQLite 数据库路径（省略时自动发现当前目录唯一 .db）")
    sub.add_argument("--host", default="0.0.0.0", help="监听地址（默认 0.0.0.0 供局域网访问）")
    sub.add_argument("-p", "--port", type=int, default=8765, help="监听端口（默认 8765）")
    sub.add_argument("-t", "--token", default="", help="可选：设置局域网访问口令（防路人误入）")
    sub.add_argument("--readonly", default="", help="可选：逗号分隔的只读表名，如 departments,config")
    sub.add_argument("--no-delete", action="store_true", help="全局禁止通过局域网删除已有记录（防误删）")
    sub.add_argument("-r", "--rules", help="指定业务规则文件（默认自动加载当前目录 xlsql_rules.py）")
    sub.add_argument("--raw", action="store_true", help="忽略当前目录 xlsql_rules.py")
    ns = sub.parse_args(args_list)

    try:
        app = build_app(explicit_db=ns.db, rules_file=ns.rules, raw=ns.raw, cwd=cwd)
    except Exception as exc:
        print(f"[xlsql serve] 启动失败：{exc}", file=sys.stderr)
        return 1

    if app.db_path is None:
        candidates = find_db_files(cwd)
        if not candidates:
            print("[xlsql serve] 当前目录未找到 .db / .sqlite 文件，请指定路径：xlsql serve <数据库路径>", file=sys.stderr)
        else:
            names = ", ".join(p.name for p in candidates)
            print(f"[xlsql serve] 当前目录存在多个数据库（{names}），请明确指定：xlsql serve <文件名>", file=sys.stderr)
        return 1

    if ns.readonly:
        for t in ns.readonly.split(","):
            t_clean = t.strip()
            if t_clean:
                app.readonly_tables.add(t_clean)
    if ns.no_delete:
        app.allow_delete = False

    run_server(app, host=ns.host, port=ns.port, token=ns.token or None)
    return 0


def main(argv: list[str] | None = None) -> int:
    args_list = list(sys.argv[1:] if argv is None else argv)
    cwd = Path.cwd().resolve()

    if args_list and args_list[0] == "serve":
        return cmd_serve(args_list[1:], cwd)

    if args_list and args_list[0] == "init-rules":
        sub = argparse.ArgumentParser(prog="xlsql init-rules", description="在当前工作目录生成 xlsql_rules.py 业务规则模板")
        sub.add_argument("db", nargs="?", help="可选：默认关联的 SQLite 数据库文件")
        sub.add_argument("--force", action="store_true", help="覆盖已存在的 xlsql_rules.py")
        ns = sub.parse_args(args_list[1:])
        return cmd_init_rules(ns.db, ns.force, cwd)

    if args_list and args_list[0] == "check":
        sub = argparse.ArgumentParser(prog="xlsql check", description="检查 SQLite 索引、外键、WAL 与触发器状态")
        sub.add_argument("db", nargs="?", help="可选：要检查的 SQLite 数据库文件")
        ns = sub.parse_args(args_list[1:])
        return cmd_check(ns.db, cwd)

    parser = argparse.ArgumentParser(
        prog="xlsql",
        description="在当前工作目录直接以 Microsoft Excel 打开并双向同步 SQLite（亦支持连接局域网 `xlsql serve`）。",
        epilog=(
            "子命令：\n"
            "  xlsql serve [db]      启动局域网协作服务（内置网页 Excel + 远程 Excel 支持）\n"
            "  xlsql init-rules      在当前目录生成 xlsql_rules.py 业务规则模板\n"
            "  xlsql check [db]      检查数据库索引、外键与 WAL 状态"
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("target", nargs="?", help="本地 .db 文件路径，或远程服务地址（如 http://192.168.1.100:8765）")
    parser.add_argument("-r", "--rules", help="指定业务规则文件（默认自动加载当前目录 xlsql_rules.py）")
    parser.add_argument("--raw", action="store_true", help="忽略当前目录 xlsql_rules.py，以纯通用模式打开")
    parser.add_argument("-t", "--token", default="", help="连接远程服务时的访问口令")
    parser.add_argument("--actor", default="", help="连接远程服务时的操作人花名（默认本机用户名）")
    ns = parser.parse_args(args_list)

    # 远程局域网 Excel 客户端模式：xlsql http://192.168.x.x:8765
    if ns.target and (ns.target.startswith("http://") or ns.target.startswith("https://")):
        remote = RemoteExcelSQLiteApp(
            server_url=ns.target,
            token=ns.token,
            actor=ns.actor or None,
        )
        remote.run()
        return 0

    try:
        app = build_app(explicit_db=ns.target, rules_file=ns.rules, raw=ns.raw, cwd=cwd)
    except Exception as exc:
        print(f"[xlsql] 启动失败：{exc}", file=sys.stderr)
        return 1

    app.run()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
