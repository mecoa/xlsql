"""
初始化示例 SQLite 数据库（部门预算与费用报销台账）。

重点展示如何把“自动时间戳、勾稽约束、计算列”下沉到 SQLite 原生能力，
让前端同步框架完全零耦合：
1. WAL 并发模式（读写不互斥，AI 子代理后台写库不锁 Excel）
2. SQLite 原生 AFTER UPDATE TRIGGER 自动维护 updated_at（不管 Excel 还是 AI 改库都会自动更新）
3. SQLite 原生 GENERATED ALWAYS AS 计算列（同步内核通过 table_xinfo 自动跳过写入）
4. 外键约束 + CHECK 约束 + 唯一索引 + 组合索引 + 只读汇总视图
"""

from pathlib import Path
import sqlite3

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "demo.db"

SCHEMA_SQL = """
PRAGMA journal_mode = WAL;
PRAGMA foreign_keys = ON;
PRAGMA busy_timeout = 5000;

DROP VIEW IF EXISTS v_dept_budget_summary;
DROP TRIGGER IF EXISTS trg_departments_updated_at;
DROP TRIGGER IF EXISTS trg_expenses_updated_at;
DROP TABLE IF EXISTS expenses;
DROP TABLE IF EXISTS departments;

-- 父表：部门与年度预算（含 SQLite 原生 VIRTUAL 计算列 budget_wan）
CREATE TABLE departments (
    dept_code     TEXT PRIMARY KEY,
    dept_name     TEXT NOT NULL UNIQUE,
    manager       TEXT NOT NULL,
    annual_budget REAL NOT NULL CHECK (annual_budget >= 0),
    budget_wan    REAL GENERATED ALWAYS AS (ROUND(annual_budget / 10000.0, 2)) VIRTUAL,
    updated_at    TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
);

-- 原生触发器：任意客户端（Excel / AI子代理 / SQLite命令行）更新行时自动刷新时间
CREATE TRIGGER trg_departments_updated_at
AFTER UPDATE ON departments
FOR EACH ROW
WHEN NEW.updated_at = OLD.updated_at
BEGIN
    UPDATE departments
    SET updated_at = datetime('now', 'localtime')
    WHERE dept_code = NEW.dept_code;
END;

-- 子表：费用报销明细
CREATE TABLE expenses (
    id           INTEGER PRIMARY KEY AUTOINCREMENT,
    expense_no   TEXT NOT NULL UNIQUE,
    dept_code    TEXT NOT NULL
                 REFERENCES departments(dept_code)
                 ON UPDATE CASCADE
                 ON DELETE RESTRICT,
    expense_date TEXT NOT NULL
                 CHECK (expense_date GLOB '[0-9][0-9][0-9][0-9]-[0-9][0-9]-[0-9][0-9]'),
    category     TEXT NOT NULL
                 CHECK (category IN ('差旅', '采购', '市场', '办公', '人力')),
    amount       REAL NOT NULL CHECK (amount > 0),
    status       TEXT NOT NULL DEFAULT '待审核'
                 CHECK (status IN ('待审核', '已批准', '已驳回')),
    note         TEXT NOT NULL DEFAULT '',
    updated_at   TEXT NOT NULL DEFAULT (datetime('now', 'localtime'))
);

CREATE TRIGGER trg_expenses_updated_at
AFTER UPDATE ON expenses
FOR EACH ROW
WHEN NEW.updated_at = OLD.updated_at
BEGIN
    UPDATE expenses
    SET updated_at = datetime('now', 'localtime')
    WHERE id = NEW.id;
END;

-- 业务查询索引
CREATE INDEX idx_expenses_dept_date ON expenses(dept_code, expense_date);
CREATE INDEX idx_expenses_status ON expenses(status);

-- 只读汇总视图
CREATE VIEW v_dept_budget_summary AS
SELECT
    d.dept_code                                                        AS 部门编码,
    d.dept_name                                                        AS 部门名称,
    d.annual_budget                                                    AS 年度预算,
    ROUND(COALESCE(SUM(CASE WHEN e.status = '已批准' THEN e.amount ELSE 0 END), 0), 2) AS 已批准支出,
    ROUND(COALESCE(SUM(CASE WHEN e.status = '待审核' THEN e.amount ELSE 0 END), 0), 2) AS 待审核支出,
    ROUND(d.annual_budget - COALESCE(SUM(CASE WHEN e.status = '已批准' THEN e.amount ELSE 0 END), 0), 2) AS 预算剩余,
    ROUND(
        CASE WHEN d.annual_budget > 0
             THEN 100.0 * COALESCE(SUM(CASE WHEN e.status = '已批准' THEN e.amount ELSE 0 END), 0) / d.annual_budget
             ELSE 0 END,
        2
    )                                                                  AS 执行率百分比
FROM departments d
LEFT JOIN expenses e ON e.dept_code = d.dept_code
GROUP BY d.dept_code, d.dept_name, d.annual_budget
ORDER BY d.dept_code;
"""

SEED_DEPARTMENTS = [
    ("SALES", "销售部", "张敏", 500000.0),
    ("TECH", "研发部", "李明", 800000.0),
    ("OPS", "运营部", "王芳", 300000.0),
    ("HR", "人事部", "赵强", 200000.0),
]

SEED_EXPENSES = [
    ("EXP-2026-001", "SALES", "2026-11-02", "差旅", 4200.0, "已批准", "华东客户拜访机票酒店"),
    ("EXP-2026-002", "SALES", "2026-11-08", "市场", 18500.0, "已批准", "行业展会展位物料"),
    ("EXP-2026-003", "TECH", "2026-11-10", "采购", 36000.0, "已批准", "GPU 算力服务器扩容"),
    ("EXP-2026-004", "TECH", "2026-11-15", "办公", 2800.0, "待审核", "开发团队显示器采购"),
    ("EXP-2026-005", "OPS", "2026-11-18", "市场", 12000.0, "待审核", "双十一活动投放复盘"),
    ("EXP-2026-006", "HR", "2026-11-20", "人力", 9500.0, "已批准", "秋招校招宣讲费用"),
]


def init_db(db_path: Path = DB_PATH) -> Path:
    conn = sqlite3.connect(db_path)
    try:
        conn.executescript(SCHEMA_SQL)
        conn.executemany(
            "INSERT INTO departments (dept_code, dept_name, manager, annual_budget) VALUES (?, ?, ?, ?)",
            SEED_DEPARTMENTS,
        )
        conn.executemany(
            "INSERT INTO expenses (expense_no, dept_code, expense_date, category, amount, status, note) VALUES (?, ?, ?, ?, ?, ?, ?)",
            SEED_EXPENSES,
        )
        conn.commit()
    finally:
        conn.close()
    return db_path


if __name__ == "__main__":
    p = init_db()
    print(f"已初始化示例数据库（含原生 Trigger 与计算列）: {p}")
