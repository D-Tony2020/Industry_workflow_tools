# CLI / MCP 参考（v1.3.0）

所有命令输出 UTF-8 JSON。退出码：`0` 成功且无红色问题；`1` 有红色问题 / 比对不一致；`2` 参数或运行错误（JSON 含 `error`、`traceback`）。

## 调用方式

| 环境 | 写法 |
|---|---|
| 源码（开发 / 云端 Agent） | `cd factory_order_tool && python cli.py <命令> ...`（不加 `--out` 时打印到 stdout） |
| 安装包（Windows 现场） | `订单转换工具.exe <命令> ... --out result.json`（无控制台窗口程序，**必须** `--out`） |
| MCP（开发侧 Agent） | `pip install -r requirements-mcp.txt`；`claude mcp add order-tool -- python <仓库>/factory_order_tool/tools/mcp_server.py` |

`--out` 可放在子命令前或后。

## 命令

| 命令 | MCP 工具 | 作用 | 关键输出字段 |
|---|---|---|---|
| `version` | `version` | 版本 | `version`, `build_date` |
| `parse <pdf>` | `parse_pdf` | 解析 + 自检 + 校验 | `header`, `items[]`, `warnings`, `issues[]` |
| `convert <pdf> [--mapping X] [--xlsx Y]` | `convert` | 解析 + 映射（+ 导出 Excel） | `rows[]`, `unmapped[]`, `stats`, `blocking`, `xlsx` |
| `check-drawings <pdf> --drawing-dir D [--mapping X] [--apply]` | `check_drawings`（仅 dry-run） | 图纸版本比对；默认不动「待打印」 | `stats`, `results[]`, `bad_names[]` |
| `diagnose <pdf> [--bundle DIR]` | `diagnose` | 逐页拆解（表格项次 / 污染行 / 孤儿行 / 兜底锚点）+ 全部字段；可生成诊断包 | `pages[]`, `issues`, `snapshot`, `items`, `bundle` |
| `mapping-stats [--mapping X]` | `mapping_stats` | 映射表条数与冲突 | `entries`, `yy_entries`, `yy_conflicts` |
| `golden <pdf>... [--update]` | `golden` | 与 `<pdf>.expected.json` 逐字段比对；`--update` 重写快照 | `results[].diffs[]` |
| `selftest` | `selftest` | 安装包自检 | `ok`, `checks[]` |

`issues[]` 元素：`{level: "red"|"yellow", code, seq, message}`，代码表见 `docs/ARCHITECTURE.md` §5。

## 典型用法

```bash
# 客户报「识别报错」：先看哪一页、哪条路径出的问题
python cli.py diagnose /mnt/user-data/uploads/客户.pdf > /tmp/diag.json

# 看导出结果是否正确（映射用仓库里的映射表快照）
python cli.py convert 客户.pdf --xlsx /tmp/out.xlsx

# 发版前全量样本回归
python cli.py golden tests/samples/*.pdf
```
