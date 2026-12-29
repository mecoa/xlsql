"""
示例业务规则文件（放在业务工作目录下命名为 `xlsql_rules.py`）。
只要在该目录直接运行 `xlsql`，工具就会自动加载本文件中的规则与按钮。
"""

from datetime import datetime
from pathlib import Path

from xlsql import BusinessRuleError, CommitContext, ExcelSQLiteApp, open_db
from init_demo_db import init_db


def rule_large_amount_requires_note(ctx: CommitContext) -> None:
    """规则 1：单笔大额报销（> 50,000）必须填写备注说明。"""
    touched_rows = [
        (row_num, row_data) for row_num, row_data in ctx.inserted_rows
    ] + [
        (row_num, new_data) for row_num, _old, new_data in ctx.updated_rows
    ]
    for row_num, row in touched_rows:
        amount = row.get("amount") or 0
        note = (row.get("note") or "").strip()
        if amount > 50000 and not note:
            raise BusinessRuleError(
                f"第 {row_num} 行报销金额（{amount:,.2f} 元）超过 50,000 元，必须在 note 列填写审批/用途说明！",
                error_rows=[row_num],
            )


def rule_dept_budget_cap(ctx: CommitContext) -> None:
    """规则 2：跨表校验 —— 部门「已批准」报销总额不得超过年度预算。"""
    over = ctx.conn.execute(
        """
        SELECT d.dept_code, d.dept_name, d.annual_budget,
               ROUND(COALESCE(SUM(e.amount), 0), 2) AS approved_total
        FROM departments d
        JOIN expenses e ON e.dept_code = d.dept_code AND e.status = '已批准'
        GROUP BY d.dept_code
        HAVING approved_total > d.annual_budget
        """
    ).fetchall()
    if over:
        first = over[0]
        bad_depts = {r["dept_code"] for r in over}
        bad_rows = [
            row_num
            for row_num, row in (
                ctx.inserted_rows + [(rn, nd) for rn, _, nd in ctx.updated_rows]
            )
            if row.get("dept_code") in bad_depts
        ]
        raise BusinessRuleError(
            f"[{first['dept_name']}({first['dept_code']})] 已批准报销总额 {first['approved_total']:,.2f} 元，"
            f"超过年度预算 {first['annual_budget']:,.2f} 元！请调整金额或先在 departments 表追加预算。",
            error_rows=bad_rows,
        )


def configure(app: ExcelSQLiteApp) -> None:
    """xlsql 自动调用入口：挂载业务规则、提交后动作与自定义按钮。"""
    app.title = "预算与报销台账（含自定义规则）"
    # 局域网共享给同事时，按需取消注释以下两行即可保护主表/防误删：
    # app.readonly_tables.add("departments")
    # app.no_delete_tables.add("expenses")
    if app.db_path is None:
        default_db = Path(__file__).resolve().parent / "demo.db"
        if not default_db.exists():
            init_db(default_db)
        app.db_path = default_db

    app.before_commit("expenses")(rule_large_amount_requires_note)
    app.before_commit("expenses")(rule_dept_budget_cap)

    @app.after_commit()
    def on_data_saved(ctx: CommitContext) -> None:
        # 可在此调用你的可视化脚本，如：subprocess.Popen(["python", "viz.py"])
        print(f"[after_commit] 表 {ctx.table_name} 已落盘，可在此刷新可视化图表。")

    @app.button("🤖 模拟 AI 子代理后台写库", bg="#FFF4DC")
    def btn_simulate_ai(cur_app: ExcelSQLiteApp) -> str:
        assert cur_app.db_path is not None
        conn = open_db(cur_app.db_path)
        now_dt = datetime.now()
        tag = now_dt.strftime("%H%M%S") + f"-{now_dt.microsecond // 1000:03d}"
        try:
            conn.execute("BEGIN IMMEDIATE;")
            pending = conn.execute(
                "SELECT id, expense_no, note FROM expenses WHERE status = '待审核' ORDER BY id LIMIT 1"
            ).fetchone()
            if pending:
                conn.execute(
                    "UPDATE expenses SET status = '已批准', note = ? WHERE id = ?",
                    (f"{pending['note']} [AI {tag} 自动复核]".strip(), pending["id"]),
                )
                act = f"审批通过了 {pending['expense_no']}（触发器已自动更新 updated_at）"
            else:
                act = "当前无待审核单据"

            new_no = f"EXP-AI-{tag}"
            conn.execute(
                """
                INSERT INTO expenses (expense_no, dept_code, expense_date, category, amount, status, note)
                VALUES (?, 'TECH', ?, '办公', 680.0, '待审核', 'AI子代理自动入库')
                """,
                (new_no, now_dt.strftime("%Y-%m-%d")),
            )
            conn.execute("COMMIT;")
            return f"AI 子代理写入成功（零锁冲突）：{act}；并新增 {new_no}。\n点【刷新】可立即同步到 Excel！"
        except Exception:
            conn.execute("ROLLBACK;")
            raise
        finally:
            conn.close()

    @app.button("♻️ 重置示例数据库", bg="#FDECEC")
    def btn_reset_demo(cur_app: ExcelSQLiteApp) -> str:
        assert cur_app.db_path is not None
        init_db(cur_app.db_path)
        msg = cur_app.refresh_all()
        return "示例库已重置。" + msg
