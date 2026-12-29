"""
自动化测试：验证 xlsql 本地核心、业务规则插件、CLI 自动发现，以及局域网 HTTP 协作服务全链路。
"""

import json
from pathlib import Path
import tempfile
import threading
from urllib.error import HTTPError
from urllib.request import Request, urlopen

from init_demo_db import init_db
from xlsql import ExcelSQLiteApp, commit_table_rows, get_db_health_report, open_db, pull_table, pull_view
from xlsql.cli import build_app, cmd_check, cmd_init_rules
from xlsql.remote_client import RemoteExcelSQLiteApp
from xlsql.server import create_server
from xlsql.sync_engine import get_table_schema
from xlsql_rules import rule_dept_budget_cap, rule_large_amount_requires_note


def _http_json(base_url: str, path: str, method: str = "GET", payload: dict | None = None, token: str = "") -> tuple[int, dict]:
    headers = {"Accept": "application/json"}
    if token:
        headers["X-Xlsql-Token"] = token
    data = None
    if payload is not None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        headers["Content-Type"] = "application/json; charset=utf-8"
    req = Request(f"{base_url}{path}", data=data, headers=headers, method=method)
    try:
        with urlopen(req, timeout=10) as resp:
            return resp.status, json.loads(resp.read().decode("utf-8"))
    except HTTPError as he:
        return he.code, json.loads(he.read().decode("utf-8"))


def run_all_tests() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        db_path = tmp_dir / "test.db"
        init_db(db_path)

        # 1. 元数据自省
        conn = open_db(db_path)
        dept_schema = get_table_schema(conn, "departments")
        exp_schema = get_table_schema(conn, "expenses")
        conn.close()
        assert dept_schema.column_map["budget_wan"].is_generated is True
        assert any(fk.from_col == "dept_code" and fk.ref_table == "departments" for fk in exp_schema.foreign_keys)
        assert exp_schema.check_enums["category"] == ["差旅", "采购", "市场", "办公", "人力"]
        print("[PASS] 1. 元数据自省通过（外键、CHECK 枚举、VIRTUAL 计算列）")

        # 2. 原生 Trigger 自动更新时间 + 跳过计算列
        conn = open_db(db_path)
        conn.execute("UPDATE departments SET updated_at = '2020-01-01 00:00:00' WHERE dept_code = 'HR'")
        conn.close()
        d_headers, d_rows, _ = pull_table(db_path, "departments")
        edited_d = [list(r) for r in d_rows]
        hr_idx = next(i for i, r in enumerate(edited_d) if r[0] == "HR")
        edited_d[hr_idx][3] = 250000.0
        res_d = commit_table_rows(db_path, "departments", d_headers, edited_d)
        assert res_d.ok and res_d.updated == 1, res_d
        _, d_rows_after, _ = pull_table(db_path, "departments")
        hr_after = next(r for r in d_rows_after if r[0] == "HR")
        assert hr_after[4] == 25.0 and hr_after[5] != "2020-01-01 00:00:00"
        print("[PASS] 2. 原生 Trigger 自动更新时间 + 计算列自动重算通过")

        # 3. 无主键表隐式 _rowid_ 同步
        conn = open_db(db_path)
        conn.execute("CREATE TABLE legacy_notes (title TEXT NOT NULL, content TEXT)")
        conn.execute("INSERT INTO legacy_notes VALUES ('备忘1', '旧内容A')")
        conn.close()
        n_headers, n_rows, n_schema = pull_table(db_path, "legacy_notes")
        assert n_schema.uses_rowid
        edited_n = [list(r) for r in n_rows]
        edited_n[0][2] = "已更新"
        edited_n.append([None, "备忘2", "新增"])
        res_n = commit_table_rows(db_path, "legacy_notes", n_headers, edited_n)
        assert res_n.ok and res_n.updated == 1 and res_n.inserted == 1
        print("[PASS] 3. 无显式主键表自动退化 _rowid_ 同步通过")

        # 4. 业务规则插件（大额无备注 + 跨表预算超支回滚）
        e_headers, e_rows, _ = pull_table(db_path, "expenses")
        bad_large = [list(r) for r in e_rows] + [[None, "EXP-BIG-1", "TECH", "2026-12-01", "采购", 60000.0, "待审核", "", None]]
        res_big = commit_table_rows(
            db_path, "expenses", e_headers, bad_large,
            before_commit_hooks=[rule_large_amount_requires_note, rule_dept_budget_cap],
        )
        assert not res_big.ok and "超过 50,000" in res_big.message
        bad_over = [list(r) for r in e_rows] + [[None, "EXP-OVER-1", "HR", "2026-12-01", "人力", 245000.0, "已批准", "超支", None]]
        res_over = commit_table_rows(
            db_path, "expenses", e_headers, bad_over,
            before_commit_hooks=[rule_large_amount_requires_note, rule_dept_budget_cap],
        )
        assert not res_over.ok and "超过年度预算" in res_over.message
        print("[PASS] 4. 业务规则插件（大额无备注 + 跨表预算超支回滚）通过")

        # 5. CLI 工作目录自动发现
        app_plain = build_app(cwd=tmp_dir)
        assert app_plain.db_path == db_path.resolve()
        assert cmd_init_rules(None, force=False, cwd=tmp_dir) == 0
        assert cmd_check(None, cwd=tmp_dir) == 0
        print("[PASS] 5. CLI 工作目录自动发现（init-rules / check）通过")

        # 6. 局域网 HTTP 服务全链路测试（静态资产 / 口令鉴权 / 多同事并行 / 只读与防误删护栏 / 业务规则 / 审计日志 / 远程 Excel 客户端）
        srv_app = ExcelSQLiteApp(db_path=db_path, title="局域网协作测试")
        srv_app.readonly_tables.add("departments")
        srv_app.no_delete_tables.add("expenses")
        srv_app.before_commit("expenses")(rule_large_amount_requires_note)
        srv_app.before_commit("expenses")(rule_dept_budget_cap)

        srv = create_server(srv_app, host="127.0.0.1", port=0, token="secret123")
        port = srv.server_address[1]
        base_url = f"http://127.0.0.1:{port}"
        thread = threading.Thread(target=srv.serve_forever, daemon=True)
        thread.start()
        try:
            # 6a. 静态首页与离线 Jspreadsheet CE 资源
            with urlopen(f"{base_url}/", timeout=5) as r:
                assert r.status == 200 and "jspreadsheet" in r.read().decode("utf-8")
            for asset in ("jspreadsheet.min.js", "jspreadsheet.min.css", "jsuites.min.js", "jsuites.min.css"):
                with urlopen(f"{base_url}/static/vendor/{asset}", timeout=5) as r:
                    assert r.status == 200 and len(r.read()) > 5000

            # 6b. 口令鉴权
            st_noauth, d_noauth = _http_json(base_url, "/api/info")
            assert st_noauth == 401 and d_noauth["auth_required"] is True
            st_ok, d_info = _http_json(base_url, "/api/info", token="secret123")
            assert st_ok == 200 and d_info["ok"] is True

            # 6c. 同事 A（小王）与同事 B（小李）同时拉取 expenses（各自持有独立 snapshot）
            _, data_a = _http_json(base_url, "/api/tables/expenses", token="secret123")
            _, data_b = _http_json(base_url, "/api/tables/expenses", token="secret123")
            assert set(data_a["fk_options"]["dept_code"]) == {"HR", "OPS", "SALES", "TECH"}

            # 同事 A 改第 1 行 (id=1) 并提交
            rows_a = [list(r) for r in data_a["rows"]]
            rows_a[0][7] = "小王更新了第1行"
            _, res_a = _http_json(
                base_url, "/api/tables/expenses/commit", method="POST", token="secret123",
                payload={"headers": data_a["headers"], "rows": rows_a, "snapshot": data_a["snapshot"], "actor": "小王"},
            )
            assert res_a["ok"] is True and res_a["updated"] == 1, res_a

            # 同事 B 基于更早快照改第 2 行 (id=2) -> 不冲突、绝不覆盖小王改的第 1 行！
            rows_b = [list(r) for r in data_b["rows"]]
            rows_b[1][7] = "小李更新了第2行"
            _, res_b = _http_json(
                base_url, "/api/tables/expenses/commit", method="POST", token="secret123",
                payload={"headers": data_b["headers"], "rows": rows_b, "snapshot": data_b["snapshot"], "actor": "小李"},
            )
            assert res_b["ok"] is True and res_b["updated"] == 1, res_b

            # 验证两人的修改都保留在 SQLite 里
            _, data_check = _http_json(base_url, "/api/tables/expenses", token="secret123")
            assert data_check["rows"][0][7] == "小王更新了第1行"
            assert data_check["rows"][1][7] == "小李更新了第2行"

            # 同事 B 用旧快照去改第 1 行 (已被小王改过) -> 必须触发并发冲突！
            rows_b_stale = [list(r) for r in data_b["rows"]]
            rows_b_stale[0][7] = "小李覆盖测试"
            _, res_conflict = _http_json(
                base_url, "/api/tables/expenses/commit", method="POST", token="secret123",
                payload={"headers": data_b["headers"], "rows": rows_b_stale, "snapshot": data_b["snapshot"], "actor": "小李"},
            )
            assert res_conflict["ok"] is False and "并发冲突" in res_conflict["message"] and res_conflict["error_rows"] == [2]

            # 6d. 只读主表护栏（departments）+ 防误删护栏（expenses）+ 业务规则护栏
            st_ro, res_ro = _http_json(
                base_url, "/api/tables/departments/commit", method="POST", token="secret123",
                payload={"headers": [], "rows": [], "snapshot": {}, "actor": "小李"},
            )
            assert st_ro == 403 and "只读" in res_ro["message"]

            rows_del = [list(r) for r in data_check["rows"][1:]]  # 删掉第 1 行
            _, res_nodel = _http_json(
                base_url, "/api/tables/expenses/commit", method="POST", token="secret123",
                payload={"headers": data_check["headers"], "rows": rows_del, "snapshot": data_check["snapshot"], "actor": "小李"},
            )
            assert res_nodel["ok"] is False and "防误删拦截" in res_nodel["message"]

            rows_over = [list(r) for r in data_check["rows"]] + [
                [None, "EXP-LAN-OVER", "HR", "2026-12-22", "人力", 245000.0, "已批准", "局域网超支测试", None]
            ]
            _, res_lan_rule = _http_json(
                base_url, "/api/tables/expenses/commit", method="POST", token="secret123",
                payload={"headers": data_check["headers"], "rows": rows_over, "snapshot": data_check["snapshot"], "actor": "小李"},
            )
            assert res_lan_rule["ok"] is False and "超过年度预算" in res_lan_rule["message"]

            # 6e. 审计日志验证
            _, audit_resp = _http_json(base_url, "/api/audit?limit=10", token="secret123")
            actors = [entry["actor"] for entry in audit_resp["logs"]]
            assert "小王" in actors and "小李" in actors, actors

            # 6f. 远程 Excel 客户端构建工作簿验证
            remote_app = RemoteExcelSQLiteApp(base_url, token="secret123", actor="小张")
            remote_xlsx = remote_app.build_workbook()
            assert remote_xlsx.exists()
            print("[PASS] 6. 局域网协作全链路通过（离线静态网页 / 口令 / 多同事并行不互盖 / 冲突拦截 / 只读防删 / 审计日志 / 远程Excel客户端）")
        finally:
            srv.shutdown()
            srv.server_close()

        # 7. 最终索引、触发器与视图完整性验证
        health = get_db_health_report(db_path)
        assert len(health["foreign_key_violations"]) == 0
        vh, vr = pull_view(db_path, "v_dept_budget_summary")
        assert len(vr) == 4 and "执行率百分比" in vh
        print("[PASS] 7. 所有索引、外键、触发器与视图完好无损！")


if __name__ == "__main__":
    run_all_tests()
