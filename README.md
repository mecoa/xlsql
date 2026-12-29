# `xlsql` — Excel ⇄ SQLite 本地 & 局域网协作工具

通过 `uv tool install -e .` 安装到全局后，在任意业务工作目录直接敲命令启动：

## 日常命令

```powershell
# 1. 本地打开当前目录的 .db（自动加载本目录 xlsql_rules.py）
xlsql

# 2. 启动局域网协作服务（同事浏览器零安装打开，自带离线 Jspreadsheet 类 Excel 表格）
xlsql serve
xlsql serve --port 8765 --token 1234 --readonly departments --no-delete

# 3. 局域网同事用自己的本地 Microsoft Excel 远程连接
xlsql http://192.168.1.100:8765 --token 1234 --actor 小王

# 4. 在新业务目录生成 xlsql_rules.py 规则模板
xlsql init-rules

# 5. 终端快速体检数据库的 WAL / 外键 / 索引 / 触发器
xlsql check
```

## 局域网安全护栏

- **绝不走 SMB 共享文件夹**：唯一本机持有 `.db`，所有局域网并发写入经由 `xlsql serve` 串行进入本机 SQLite（WAL + `BEGIN IMMEDIATE` + 乐观锁），永不炸库；
- **独立客户端快照**：同事 A 和同事 B 同时开表改不同行互不覆盖，改同一行精准触发冲突拦截并标红；
- **口令 + 权限 + 留痕**：支持 `--token` 口令、`--readonly` 保护主表、`--no-delete` 防误删、以及自动写入 `.sync_cache/<db>.audit.jsonl` 的操作审计日志（网页端右上角可直接查看）。
