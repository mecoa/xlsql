"""
纯通用 SQLite 行级 Diff 同步内核（零业务表硬编码）。

核心特性：
1. 严格通过 SQLite 元数据自省（sqlite_master / PRAGMA table_xinfo / foreign_key_list）适配任意数据库。
2. 自动跳过 GENERATED 计算列；对无显式主键的普通表自动退化使用隐式 rowid。
3. 强制开启 WAL、foreign_keys=ON、busy_timeout=5000，与后台 AI 子代理无锁并发。
4. 仅对实际变动的行发出精准 INSERT / UPDATE / DELETE，完整保护索引、约束与触发器。
5. 预留业务扩展钩子（before_commit_hooks / after_commit_hooks），可自由挂载自定义业务规则。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
import json
from pathlib import Path
import re
import sqlite3
from typing import Any, Callable


SNAPSHOT_DIRNAME = ".sync_cache"


class BusinessRuleError(Exception):
    """自定义业务规则校验失败时抛出，可指定在 Excel 中标红的行号列表（1-based）。"""

    def __init__(self, message: str, error_rows: list[int] | None = None):
        super().__init__(message)
        self.message = message
        self.error_rows = error_rows or []


@dataclass
class ColumnMeta:
    cid: int
    name: str
    col_type: str
    notnull: bool
    dflt_value: Any
    pk: int           # 0=非主键; >=1 为主键顺序
    hidden: int = 0   # 0=普通列; 2=VIRTUAL计算列; 3=STORED计算列

    @property
    def is_generated(self) -> bool:
        return self.hidden in (2, 3)


@dataclass
class ForeignKeyMeta:
    from_col: str
    ref_table: str
    ref_col: str
    on_update: str
    on_delete: str


@dataclass
class TableSchema:
    name: str
    columns: list[ColumnMeta]
    pk_columns: list[str]
    is_integer_pk: bool      # 单列 INTEGER PRIMARY KEY（可留空自增）
    uses_rowid: bool         # 表无显式主键时，自动借用隐藏 _rowid_
    foreign_keys: list[ForeignKeyMeta] = field(default_factory=list)
    check_enums: dict[str, list[str]] = field(default_factory=dict)

    @property
    def column_names(self) -> list[str]:
        return [c.name for c in self.columns]

    @property
    def column_map(self) -> dict[str, ColumnMeta]:
        return {c.name: c for c in self.columns}


@dataclass
class CommitContext:
    """传递给业务钩子（before_commit / after_commit）的上下文。"""

    db_path: Path
    table_name: str
    schema: TableSchema
    conn: sqlite3.Connection
    actor: str = "local"
    inserted_rows: list[tuple[int, dict[str, Any]]] = field(default_factory=list)
    updated_rows: list[tuple[int, dict[str, Any], dict[str, Any]]] = field(default_factory=list)
    deleted_rows: list[dict[str, Any]] = field(default_factory=list)


@dataclass
class CommitResult:
    ok: bool
    inserted: int = 0
    updated: int = 0
    deleted: int = 0
    skipped: int = 0
    message: str = ""
    error_rows: list[int] = field(default_factory=list)


HookFn = Callable[[CommitContext], None]


def open_db(db_path: Path) -> sqlite3.Connection:
    """以 WAL 并发安全 + 严格外键约束模式打开任意 SQLite 数据库。"""
    conn = sqlite3.connect(db_path, timeout=5.0, isolation_level=None)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode = WAL;")
    conn.execute("PRAGMA foreign_keys = ON;")
    conn.execute("PRAGMA busy_timeout = 5000;")
    return conn


def list_tables_and_views(db_path: Path) -> tuple[list[str], list[str]]:
    """动态列出库中所有用户表与只读视图（过滤 sqlite_ 内部表）。"""
    conn = open_db(db_path)
    try:
        tables = [
            r[0]
            for r in conn.execute(
                "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY rowid"
            ).fetchall()
        ]
        views = [
            r[0]
            for r in conn.execute(
                "SELECT name FROM sqlite_master WHERE type='view' ORDER BY rowid"
            ).fetchall()
        ]
        return tables, views
    finally:
        conn.close()


def _parse_check_enums(create_sql: str | None) -> dict[str, list[str]]:
    """从建表 DDL 中轻量提取 `CHECK (col IN ('a', 'b'))` 枚举值，供 Excel 自动生成下拉菜单。"""
    if not create_sql:
        return {}
    enums: dict[str, list[str]] = {}
    pattern = re.compile(
        r"CHECK\s*\(\s*[\"`\[]?(\w+)[\"`\]]?\s+IN\s*\(([^)]+)\)\s*\)",
        re.IGNORECASE,
    )
    for col, raw_list in pattern.findall(create_sql):
        items = re.findall(r"'([^']*)'", raw_list)
        if items:
            enums[col] = items
    return enums


def get_table_schema(conn: sqlite3.Connection, table_name: str) -> TableSchema:
    """通过 PRAGMA table_xinfo + foreign_key_list + sqlite_master 完整自省表结构。"""
    rows = conn.execute(f'PRAGMA table_xinfo("{table_name}")').fetchall()
    if not rows:
        raise ValueError(f"数据库中不存在表: {table_name}")

    cols = [
        ColumnMeta(
            cid=r["cid"],
            name=r["name"],
            col_type=(r["type"] or "").upper(),
            notnull=bool(r["notnull"]),
            dflt_value=r["dflt_value"],
            pk=int(r["pk"]),
            hidden=int(r["hidden"]),
        )
        for r in rows
        if int(r["hidden"]) in (0, 2, 3)  # 保留普通列与计算列
    ]
    pk_cols = [c.name for c in sorted((c for c in cols if c.pk > 0), key=lambda x: x.pk)]

    uses_rowid = False
    if not pk_cols:
        # 兼容无显式主键的普通表：探测是否支持隐式 _rowid_
        try:
            conn.execute(f'SELECT _rowid_ FROM "{table_name}" LIMIT 1')
            uses_rowid = True
            cols.insert(
                0,
                ColumnMeta(
                    cid=-1,
                    name="_rowid_",
                    col_type="INTEGER",
                    notnull=False,
                    dflt_value=None,
                    pk=1,
                    hidden=0,
                ),
            )
            pk_cols = ["_rowid_"]
        except sqlite3.Error:
            uses_rowid = False

    is_integer_pk = (
        len(pk_cols) == 1
        and next(c for c in cols if c.name == pk_cols[0]).col_type == "INTEGER"
    )

    fks = [
        ForeignKeyMeta(
            from_col=r["from"],
            ref_table=r["table"],
            ref_col=r["to"] or "",
            on_update=r["on_update"],
            on_delete=r["on_delete"],
        )
        for r in conn.execute(f'PRAGMA foreign_key_list("{table_name}")').fetchall()
    ]

    ddl_row = conn.execute(
        "SELECT sql FROM sqlite_master WHERE type='table' AND name=?",
        (table_name,),
    ).fetchone()
    check_enums = _parse_check_enums(ddl_row["sql"] if ddl_row else None)

    return TableSchema(
        name=table_name,
        columns=cols,
        pk_columns=pk_cols,
        is_integer_pk=is_integer_pk,
        uses_rowid=uses_rowid,
        foreign_keys=fks,
        check_enums=check_enums,
    )


def get_db_health_report(db_path: Path) -> dict[str, Any]:
    """检查数据库 WAL 状态、外键开关、索引、外键约束与触发器清单。"""
    conn = open_db(db_path)
    try:
        journal_mode = conn.execute("PRAGMA journal_mode;").fetchone()[0]
        foreign_keys = conn.execute("PRAGMA foreign_keys;").fetchone()[0]
        indexes = [
            dict(r)
            for r in conn.execute(
                "SELECT name, tbl_name, sql FROM sqlite_master WHERE type='index' ORDER BY tbl_name, name"
            ).fetchall()
        ]
        triggers = [
            dict(r)
            for r in conn.execute(
                "SELECT name, tbl_name FROM sqlite_master WHERE type='trigger' ORDER BY tbl_name, name"
            ).fetchall()
        ]
        tables, views = list_tables_and_views(db_path)
        fk_details: dict[str, list[dict[str, Any]]] = {}
        for t in tables:
            fks = [dict(r) for r in conn.execute(f'PRAGMA foreign_key_list("{t}")').fetchall()]
            if fks:
                fk_details[t] = fks
        fk_violations = [dict(r) for r in conn.execute("PRAGMA foreign_key_check;").fetchall()]
        return {
            "journal_mode": journal_mode,
            "foreign_keys": bool(foreign_keys),
            "tables": tables,
            "views": views,
            "indexes": indexes,
            "triggers": triggers,
            "foreign_key_constraints": fk_details,
            "foreign_key_violations": fk_violations,
        }
    finally:
        conn.close()


def normalize_value(val: Any, col: ColumnMeta | None = None) -> Any:
    """将 Excel 单元格值与 SQLite 列类型对齐，避免 100.0 vs 100 等假 diff。"""
    if val is None:
        if col and col.notnull and col.dflt_value is not None:
            if str(col.dflt_value).strip() in ("''", '""'):
                return ""
        return None

    if isinstance(val, datetime):
        if val.hour == 0 and val.minute == 0 and val.second == 0:
            return val.strftime("%Y-%m-%d")
        return val.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(val, date):
        return val.strftime("%Y-%m-%d")

    if isinstance(val, str):
        stripped = val.strip()
        if stripped == "":
            if col and col.notnull and col.dflt_value is not None:
                if str(col.dflt_value).strip() in ("''", '""'):
                    return ""
            return None
        if col:
            if "INT" in col.col_type:
                try:
                    return int(float(stripped))
                except ValueError:
                    return stripped
            if any(k in col.col_type for k in ("REAL", "FLOA", "DOUB", "NUM")):
                try:
                    return float(stripped)
                except ValueError:
                    return stripped
        return stripped

    if isinstance(val, bool):
        return int(val)

    if isinstance(val, float):
        if col and "INT" in col.col_type and val.is_integer():
            return int(val)
        if col and "TEXT" in col.col_type:
            return str(int(val)) if val.is_integer() else str(val)
        return val

    if isinstance(val, int):
        if col and any(k in col.col_type for k in ("REAL", "FLOA", "DOUB")):
            return float(val)
        if col and "TEXT" in col.col_type:
            return str(val)
        return val

    return val


def values_equal(a: Any, b: Any, col: ColumnMeta | None = None) -> bool:
    na = normalize_value(a, col)
    nb = normalize_value(b, col)
    if isinstance(na, (int, float)) and isinstance(nb, (int, float)):
        return abs(float(na) - float(nb)) < 1e-9
    return na == nb


def _pk_key(row_dict: dict[str, Any], schema: TableSchema) -> str:
    parts = [normalize_value(row_dict.get(k), schema.column_map[k]) for k in schema.pk_columns]
    return json.dumps(parts, ensure_ascii=False)


def _snapshot_path(db_path: Path) -> Path:
    cache_dir = db_path.parent / SNAPSHOT_DIRNAME
    cache_dir.mkdir(exist_ok=True)
    return cache_dir / f"{db_path.stem}.snapshots.json"


def _load_all_snapshots(db_path: Path) -> dict[str, Any]:
    sp = _snapshot_path(db_path)
    if not sp.exists():
        return {}
    try:
        return json.loads(sp.read_text(encoding="utf-8"))
    except Exception:
        return {}


def _save_table_snapshot(db_path: Path, table_name: str, snapshot_map: dict[str, dict[str, Any]]) -> None:
    data = _load_all_snapshots(db_path)
    data[table_name] = snapshot_map
    _snapshot_path(db_path).write_text(
        json.dumps(data, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def _select_col_expr(col: ColumnMeta) -> str:
    return '_rowid_ AS "_rowid_"' if col.name == "_rowid_" else f'"{col.name}"'


def _audit_log_path(db_path: Path) -> Path:
    cache_dir = db_path.parent / SNAPSHOT_DIRNAME
    cache_dir.mkdir(exist_ok=True)
    return cache_dir / f"{db_path.stem}.audit.jsonl"


def append_audit_log(
    db_path: Path,
    table_name: str,
    actor: str,
    client_ip: str,
    ctx: CommitContext,
) -> None:
    """将每次成功提交的变更明细（含旧值->新值）追加写入审计日志。"""
    changes: list[dict[str, Any]] = []
    for _row_num, row_data in ctx.inserted_rows:
        changes.append({"op": "INSERT", "new": row_data})
    for _row_num, old_row, new_row in ctx.updated_rows:
        diff = {
            k: {"old": old_row.get(k), "new": new_row.get(k)}
            for k in new_row
            if k not in ctx.schema.pk_columns
            and k in ctx.schema.column_map
            and not ctx.schema.column_map[k].is_generated
            and not values_equal(old_row.get(k), new_row.get(k), ctx.schema.column_map[k])
        }
        pk_info = {k: old_row.get(k) for k in ctx.schema.pk_columns}
        changes.append({"op": "UPDATE", "pk": pk_info, "diff": diff})
    for del_row in ctx.deleted_rows:
        changes.append({"op": "DELETE", "old": del_row})

    if not changes:
        return

    entry = {
        "ts": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "actor": actor or "anonymous",
        "ip": client_ip,
        "table": table_name,
        "inserted": len(ctx.inserted_rows),
        "updated": len(ctx.updated_rows),
        "deleted": len(ctx.deleted_rows),
        "changes": changes,
    }
    with _audit_log_path(db_path).open("a", encoding="utf-8") as f:
        f.write(json.dumps(entry, ensure_ascii=False) + "\n")


def read_audit_logs(db_path: Path, limit: int = 50) -> list[dict[str, Any]]:
    """读取最近 N 条审计日志（最新在前）。"""
    path = _audit_log_path(db_path)
    if not path.exists():
        return []
    lines = path.read_text(encoding="utf-8").splitlines()
    out: list[dict[str, Any]] = []
    for line in reversed(lines[-limit:]):
        try:
            out.append(json.loads(line))
        except Exception:
            continue
    return out


def get_fk_option_values(db_path: Path, schema: TableSchema, max_options: int = 500) -> dict[str, list[Any]]:
    """根据外键元数据动态查询父表可选值，供网页/远程前端渲染下拉列表。"""
    if not schema.foreign_keys:
        return {}
    conn = open_db(db_path)
    try:
        options: dict[str, list[Any]] = {}
        for fk in schema.foreign_keys:
            try:
                ref_col = fk.ref_col
                if not ref_col:
                    ref_schema = get_table_schema(conn, fk.ref_table)
                    if not ref_schema.pk_columns:
                        continue
                    ref_col = ref_schema.pk_columns[0]
                rows = conn.execute(
                    f'SELECT DISTINCT "{ref_col}" FROM "{fk.ref_table}" '
                    f'WHERE "{ref_col}" IS NOT NULL ORDER BY "{ref_col}" LIMIT ?',
                    (max_options,),
                ).fetchall()
                options[fk.from_col] = [r[0] for r in rows]
            except sqlite3.Error:
                continue
        return options
    finally:
        conn.close()


def pull_table_with_snapshot(
    db_path: Path,
    table_name: str,
    save_snapshot: bool = True,
) -> tuple[list[str], list[list[Any]], TableSchema, dict[str, dict[str, Any]]]:
    """从任意 SQLite 表拉取数据并返回该次拉取的独立快照（支持多客户端独立并发）。"""
    conn = open_db(db_path)
    try:
        schema = get_table_schema(conn, table_name)
        if not schema.pk_columns:
            raise ValueError(f"表 {table_name} 是 WITHOUT ROWID 且无显式主键，无法安全同步。")
        order_clause = ", ".join("_rowid_" if c == "_rowid_" else f'"{c}"' for c in schema.pk_columns)
        cols_clause = ", ".join(_select_col_expr(c) for c in schema.columns)
        db_rows = conn.execute(f'SELECT {cols_clause} FROM "{table_name}" ORDER BY {order_clause}').fetchall()

        snapshot_map: dict[str, dict[str, Any]] = {}
        rows_out: list[list[Any]] = []
        for r in db_rows:
            row_dict = {c.name: normalize_value(r[c.name], c) for c in schema.columns}
            snapshot_map[_pk_key(row_dict, schema)] = row_dict
            rows_out.append([row_dict[c.name] for c in schema.columns])

        if save_snapshot:
            _save_table_snapshot(db_path, table_name, snapshot_map)
        return schema.column_names, rows_out, schema, snapshot_map
    finally:
        conn.close()


def pull_table(db_path: Path, table_name: str) -> tuple[list[str], list[list[Any]], TableSchema]:
    """从任意 SQLite 表拉取数据并保存本地拉取快照。"""
    headers, rows, schema, _ = pull_table_with_snapshot(db_path, table_name, save_snapshot=True)
    return headers, rows, schema


def pull_view(db_path: Path, view_name: str) -> tuple[list[str], list[list[Any]]]:
    """拉取只读视图数据。"""
    conn = open_db(db_path)
    try:
        cur = conn.execute(f'SELECT * FROM "{view_name}"')
        headers = [desc[0] for desc in cur.description]
        rows = [list(r) for r in cur.fetchall()]
        return headers, rows
    finally:
        conn.close()


def translate_sqlite_error(err: Exception) -> str:
    """通用 SQLite 错误信息中文翻译（不硬编码任何业务表名）。"""
    msg = str(err)
    if "FOREIGN KEY constraint failed" in msg:
        return "外键约束拦截：填写的关联值在父表中不存在，或该记录正被子表引用禁止删除。"
    if "UNIQUE constraint failed" in msg:
        detail = msg.split(":", 1)[-1].strip()
        return f"唯一索引冲突：字段 {detail} 存在重复值。"
    if "CHECK constraint failed" in msg:
        detail = msg.split(":", 1)[-1].strip()
        return f"规则校验未通过（CHECK 约束）：不满足 [{detail}]。"
    if "NOT NULL constraint failed" in msg:
        detail = msg.split(":", 1)[-1].strip()
        return f"必填项不能为空：{detail}。"
    if "locked" in msg.lower():
        return "数据库写入正忙（超时 5 秒），请稍后重试。"
    return f"数据库拒绝写入：{msg}"


def commit_table_rows(
    db_path: Path,
    table_name: str,
    excel_headers: list[Any],
    excel_rows: list[list[Any]],
    start_excel_row: int = 2,
    before_commit_hooks: list[HookFn] | None = None,
    after_commit_hooks: list[HookFn] | None = None,
    snapshot_override: dict[str, dict[str, Any]] | None = None,
    allow_delete: bool = True,
    actor: str = "local",
    client_ip: str = "local",
    record_audit: bool = True,
) -> CommitResult:
    """
    通用行级 Diff 提交：
    - 仅更新修改过的行与列，自动跳过 GENERATED 计算列，留空字段走数据库原生 DEFAULT
    - 自动执行乐观锁并发冲突检测
    - 在同一事务内执行 DML 与自定义业务校验钩子（before_commit_hooks），任一失败即全量回滚
    - 事务提交成功后执行 after_commit_hooks（如触发可视化脚本）
    """
    conn = open_db(db_path)
    try:
        schema = get_table_schema(conn, table_name)
        if not schema.pk_columns:
            return CommitResult(ok=False, message=f"表 {table_name} 无主键且不支持 rowid，无法提交。")

        # 允许用户在 Excel 右侧自由添加辅助公式列，同步时自动忽略非库列
        header_to_idx: dict[str, int] = {}
        for idx, h in enumerate(excel_headers):
            if h is not None:
                h_str = str(h).strip()
                if h_str in schema.column_map:
                    header_to_idx[h_str] = idx

        missing_pk = [pk for pk in schema.pk_columns if pk not in header_to_idx]
        if missing_pk:
            return CommitResult(
                ok=False,
                message=f"Excel 表头缺少主键列 {missing_pk}，请先点击【刷新】恢复。",
                error_rows=[1],
            )

        if snapshot_override is not None:
            snapshot_map: dict[str, dict[str, Any]] = snapshot_override
        else:
            snapshot_map = _load_all_snapshots(db_path).get(table_name, {})

        parsed_rows: list[tuple[int, dict[str, Any]]] = []
        seen_pks: dict[str, int] = {}
        for offset, raw_row in enumerate(excel_rows):
            excel_row_num = start_excel_row + offset
            row_dict: dict[str, Any] = {}
            all_empty = True
            for col_name, idx in header_to_idx.items():
                raw_val = raw_row[idx] if idx < len(raw_row) else None
                norm_val = normalize_value(raw_val, schema.column_map[col_name])
                row_dict[col_name] = norm_val
                if norm_val is not None and norm_val != "":
                    all_empty = False
            if all_empty:
                continue

            pk_vals = [row_dict.get(k) for k in schema.pk_columns]
            if all(v is not None for v in pk_vals):
                pk_k = _pk_key(row_dict, schema)
                if pk_k in seen_pks:
                    return CommitResult(
                        ok=False,
                        message=f"Excel 内主键重复：第 {seen_pks[pk_k]} 行与第 {excel_row_num} 行主键值相同。",
                        error_rows=[seen_pks[pk_k], excel_row_num],
                    )
                seen_pks[pk_k] = excel_row_num

            parsed_rows.append((excel_row_num, row_dict))

        pk_where = " AND ".join(
            ("_rowid_ = ?" if k == "_rowid_" else f'"{k}" = ?') for k in schema.pk_columns
        )
        cols_clause = ", ".join(_select_col_expr(c) for c in schema.columns)

        ctx = CommitContext(db_path=db_path, table_name=table_name, schema=schema, conn=conn, actor=actor)
        skipped = 0

        conn.execute("BEGIN IMMEDIATE;")
        try:
            present_snapshot_pks: set[str] = set()

            for excel_row_num, row_dict in parsed_rows:
                pk_vals = [row_dict.get(k) for k in schema.pk_columns]
                is_blank_auto_pk = schema.is_integer_pk and pk_vals[0] is None
                pk_k = None if is_blank_auto_pk else _pk_key(row_dict, schema)

                if is_blank_auto_pk or pk_k not in snapshot_map:
                    # === INSERT ===
                    insert_cols: list[str] = []
                    insert_vals: list[Any] = []
                    for col in schema.columns:
                        if col.is_generated or col.name not in header_to_idx:
                            continue
                        if col.name == "_rowid_":
                            continue  # 隐式 rowid 交给 SQLite 自动分配
                        val = row_dict[col.name]
                        if schema.is_integer_pk and col.name == schema.pk_columns[0] and val is None:
                            continue
                        if val is None and col.dflt_value is not None:
                            continue  # 留空交给数据库原生 DEFAULT（例如默认时间/默认状态）
                        insert_cols.append(col.name)
                        insert_vals.append(val)

                    if insert_cols:
                        col_sql = ", ".join(f'"{c}"' for c in insert_cols)
                        q_sql = ", ".join("?" for _ in insert_cols)
                        sql = f'INSERT INTO "{table_name}" ({col_sql}) VALUES ({q_sql})'
                    else:
                        sql = f'INSERT INTO "{table_name}" DEFAULT VALUES'

                    try:
                        conn.execute(sql, insert_vals)
                    except sqlite3.Error as exc:
                        conn.execute("ROLLBACK;")
                        return CommitResult(
                            ok=False,
                            message=f"第 {excel_row_num} 行新增失败：{translate_sqlite_error(exc)}",
                            error_rows=[excel_row_num],
                        )
                    ctx.inserted_rows.append((excel_row_num, row_dict))
                else:
                    # === UPDATE（仅变动列） ===
                    present_snapshot_pks.add(pk_k)
                    snap_row = snapshot_map[pk_k]
                    changed_cols: dict[str, Any] = {}
                    for col_name in header_to_idx:
                        col_meta = schema.column_map[col_name]
                        if col_name in schema.pk_columns or col_meta.is_generated:
                            continue
                        if not values_equal(row_dict[col_name], snap_row.get(col_name), col_meta):
                            changed_cols[col_name] = row_dict[col_name]

                    if not changed_cols:
                        skipped += 1
                        continue

                    # 乐观锁并发冲突检测
                    cur_db_row = conn.execute(
                        f'SELECT {cols_clause} FROM "{table_name}" WHERE {pk_where}',
                        pk_vals,
                    ).fetchone()
                    if cur_db_row is None:
                        conn.execute("ROLLBACK;")
                        return CommitResult(
                            ok=False,
                            message=f"并发冲突：第 {excel_row_num} 行（主键={pk_vals}）已被后台删除，请先【刷新】。",
                            error_rows=[excel_row_num],
                        )
                    for col in schema.columns:
                        if col.is_generated:
                            continue
                        if not values_equal(cur_db_row[col.name], snap_row.get(col.name), col):
                            conn.execute("ROLLBACK;")
                            return CommitResult(
                                ok=False,
                                message=(
                                    f"并发冲突：第 {excel_row_num} 行（主键={pk_vals}）在您拉取后已被后台修改"
                                    f"（字段 {col.name} 当前值为 {cur_db_row[col.name]!r}）。已拦截提交，请先【刷新】！"
                                ),
                                error_rows=[excel_row_num],
                            )

                    set_sql = ", ".join(f'"{c}" = ?' for c in changed_cols)
                    params = list(changed_cols.values()) + pk_vals
                    try:
                        conn.execute(f'UPDATE "{table_name}" SET {set_sql} WHERE {pk_where}', params)
                    except sqlite3.Error as exc:
                        conn.execute("ROLLBACK;")
                        return CommitResult(
                            ok=False,
                            message=f"第 {excel_row_num} 行更新失败：{translate_sqlite_error(exc)}",
                            error_rows=[excel_row_num],
                        )
                    ctx.updated_rows.append((excel_row_num, snap_row, row_dict))

            # === DELETE ===
            deleted_pks = [pk_k for pk_k in snapshot_map if pk_k not in present_snapshot_pks]
            if deleted_pks and not allow_delete:
                conn.execute("ROLLBACK;")
                return CommitResult(
                    ok=False,
                    message=f"防误删拦截：表 [{table_name}] 已禁止删除已有记录（本次试图删除 {len(deleted_pks)} 行）。请先【刷新】恢复被删行！",
                )
            for pk_k in deleted_pks:
                snap_row = snapshot_map[pk_k]
                pk_vals = [snap_row[k] for k in schema.pk_columns]
                cur_db_row = conn.execute(
                    f'SELECT {cols_clause} FROM "{table_name}" WHERE {pk_where}',
                    pk_vals,
                ).fetchone()
                if cur_db_row is not None:
                    for col in schema.columns:
                        if col.is_generated:
                            continue
                        if not values_equal(cur_db_row[col.name], snap_row.get(col.name), col):
                            conn.execute("ROLLBACK;")
                            return CommitResult(
                                ok=False,
                                message=f"并发冲突：您删除的行（主键={pk_vals}）刚刚被后台修改，已拦截提交，请先【刷新】。",
                            )
                    try:
                        conn.execute(f'DELETE FROM "{table_name}" WHERE {pk_where}', pk_vals)
                    except sqlite3.Error as exc:
                        conn.execute("ROLLBACK;")
                        return CommitResult(
                            ok=False,
                            message=f"删除主键={pk_vals} 失败：{translate_sqlite_error(exc)}",
                        )
                    ctx.deleted_rows.append(snap_row)

            # === 执行自定义业务规则校验钩子（在事务提交前，失败自动回滚！） ===
            has_changes = bool(ctx.inserted_rows or ctx.updated_rows or ctx.deleted_rows)
            if has_changes and before_commit_hooks:
                for hook in before_commit_hooks:
                    try:
                        hook(ctx)
                    except BusinessRuleError as bre:
                        conn.execute("ROLLBACK;")
                        return CommitResult(
                            ok=False,
                            message=f"业务规则拦截：{bre.message}",
                            error_rows=bre.error_rows,
                        )

            conn.execute("COMMIT;")
        except Exception:
            conn.execute("ROLLBACK;")
            raise

        # 仅本地单客户端模式刷新本地磁盘快照；多客户端模式由调用方各自拉取最新快照
        if snapshot_override is None:
            pull_table(db_path, table_name)

        # 记录审计日志
        if record_audit and (ctx.inserted_rows or ctx.updated_rows or ctx.deleted_rows):
            append_audit_log(db_path, table_name, actor=actor, client_ip=client_ip, ctx=ctx)

        # 执行提交后钩子（如触发可视化重绘）
        if (ctx.inserted_rows or ctx.updated_rows or ctx.deleted_rows) and after_commit_hooks:
            for hook in after_commit_hooks:
                hook(ctx)

        ins, upd, dele = len(ctx.inserted_rows), len(ctx.updated_rows), len(ctx.deleted_rows)
        if ins == 0 and upd == 0 and dele == 0:
            return CommitResult(
                ok=True,
                skipped=skipped,
                message=f"表 [{table_name}] 没有改动，未向数据库发送写操作。",
            )
        return CommitResult(
            ok=True,
            inserted=ins,
            updated=upd,
            deleted=dele,
            skipped=skipped,
            message=f"提交成功！[{table_name}] 新增 {ins} 行，更新 {upd} 行，删除 {dele} 行，跳过未改 {skipped} 行。",
        )
    finally:
        conn.close()
