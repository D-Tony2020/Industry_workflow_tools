# 架构说明（v1.3.0）

## 1. 模块与依赖方向

```
main.py (Tk 界面)  ─┐
cli.py  (命令行)   ─┼─> pipeline.py ─> pdf_parser.py ─> validator.py
tools/mcp_server.py ┘        │                └─> config.py (KNOWN_UNITS 等)
                             ├─> code_mapper.py (映射表读取 + 生成导出行)
                             └─> excel_writer.py (19 列导入模板)
drawing_checker.py   图纸版本比对 + 合并打印（main / cli 直接调用）
diagnostics.py       逐页诊断 + 诊断包 zip
selftest.py          安装包自检（内置样本 selftest/selftest_sample.pdf）
app_logging.py       日志（<程序目录>/logs/app.log，滚动 1MB×5）+ 未捕获异常写日志
version.py / config.py  版本号唯一来源 / 配置常量
build.py             打包（PyInstaller → 完整包/升级包 → 自检 → zip）
```

`pipeline.py` 不依赖 tkinter，CLI / CI / Agent 都从这里进。界面只负责展示与交互。

## 2. 主流程

```
PDF ─parse─> header + items + warnings(含 issues) ─apply_mapping─> rows ─export─> 工厂 ERP Excel
```

## 3. 采购单 PDF 结构（生久科技 ERP 导出，电子 PDF，非扫描件）

- 表头：编号、采购单号（PM71-GS-…）、供应商、采购日期、联系人、付款条件。
- 表格 6 列（偶尔 7 列，多一空列），每项 = 主行 + 备注行：

```
主行: [项次, "YY编号 规格\n品名\n图号", 空, "单价\n数量\n单位", "含税金额\n到货日期\n税率", 理论交期("日期\n版本号")]
备注: [空, "SA…/SB… 需求x/x - - -WW：yyyy/mm/dd", 空, 空, 空, 空]
```

- 末尾合计行：`合计数量: …`、`采购总含税金额: …`（对账依据）。
- 「理论交期」列（v1.2.9 起的新版式）= 日期 + 图纸版本号；老版式该列是客户手填版本号的「交期回复」。

## 4. 解析的三道防线（pdf_parser.py）

1. **表格主路径** `_parse_table`：pdfplumber `extract_tables`。识别正常主行、项次 cell 被整行文本污染的主行
   （`_parse_polluted_main_row`），丢项次的孤儿主行/断裂子表直接丢弃交给兜底（避免污染上一项）。
   单价列定位：含 `PCS` 或最后一行是 `KNOWN_UNITS` 中的单位；金额列：含 `%`。
2. **文本兜底** `_parse_text_fallback`：基于 `extract_text` 的锚点行正则，兼容老版式与生久新版式。
   触发条件：某页表格路径 0 个 YY 项；或项次自检发现缺失（全文重扫，按 (项次, YY) 去重补缺）。
3. **自检 + 校验** `_post_validate` → `validator.validate`：项次从 1 连续、合计数量/金额对账、逐项校验。

历史上触发过的版式问题：备注折成两行导致表格线断裂（久益11-16 第 8~11 项、久益12-12 第 5~6 项），
样本在 `factory_order_tool/tests/samples/`。

## 5. 校验问题代码（warnings["issues"]，validator.py）

| code | 等级 | 含义 |
|---|---|---|
| SEQ_MISSING_UNRESOLVED | red | 项次缺失且兜底补不回 |
| SEQ_RECOVERED | yellow | 项次缺失，兜底已补回（结果可信） |
| SEQ_DUPLICATE | red | 同一项次出现多次 |
| QTY_TOTAL_MISMATCH / AMOUNT_TOTAL_MISMATCH | red | 合计对账失败 |
| NO_TOTALS | yellow | 找不到合计行，无法对账 |
| YY_MISSING | red | 缺客户料号 |
| QTY_INVALID | red | 数量为空/非数字 |
| PRICE_INVALID / AMOUNT_INVALID | yellow | 单价/金额无法识别 |
| LINE_AMOUNT_MISMATCH | yellow | 单价×数量 ≠ 含税金额（容差 max(0.05, 0.5%)） |
| UNIT_UNKNOWN | yellow | 单位不在 `config.KNOWN_UNITS` |
| DATE_INVALID | yellow | 出货日期无法解析 |

`warnings["has_warning"]` = 存在红色问题。界面：红色 → 红条 + 弹窗 + 导出前二次确认（默认「否」）；只有黄色 → 黄条。
校验层**只报警不改值**。

## 6. 映射表（mapping_table.xlsx，程序同目录）

- 多 sheet「已下订单料号清单」，每个 sheet：第 1 行标题，含「久益料号」的行是表头，之后为数据。
- 固定列位置：B 列 久益料号（产品编号，如 J00010038）、C 列 客户料号（映射键，生久为 YY…）、D 列 品名规格。
- 读取规则：`code_mapper.load_mapping_table`，客户料号数字型会转整数字符串；同一键后出现的覆盖先出现的。
- `cli.py mapping-stats` 可检查 YY 料号冲突。

## 7. 导出规则（code_mapper.apply_mapping + excel_writer，19 列「导入产品明细模板」）

| 列 | 值 |
|---|---|
| 产品编号 | 映射表久益料号（未映射为空，界面标红） |
| 产品规格 | PDF 客户料号 YY… |
| 数量 | int(采购数量) + `QUANTITY_SAFETY_MARGIN`(5) |
| 计划开始时间 | 今天 yyyy/mm/dd |
| 计划结束时间 | PDF 到货日期；早于今天则为今天 |
| 工单分类 | `生产工单` |
| 其余 13 列 | 空 |

## 8. 图纸版本比对（drawing_checker.py）

- 订单版本 = 「理论交期/交期回复」列中的版本号 token（跳过日期，统一大写）。
- 本地版本 = 图纸库（一层目录）文件名中的版本号：去掉 J/YY 编号后取有 token 边界的 `[A-Z][/.]?\d+`，退而取纯字母。
  推荐命名 `J00016025 YY60030362-A01.pdf`。
- 状态：match（复制到「待打印」）/ mismatch / no_drawing / bad_name / no_version / skipped。
- 合并打印用 pypdfium2，顺序由 `config.PRINT_REVERSE_ORDER` 控制。

## 9. 部署形态

- PyInstaller `--onedir --windowed`，~60MB。完整包含映射表；升级包不含映射表，带 `升级.bat` + `upgrade.ps1`。
- 升级助手：检测程序未运行 → 整目录备份为 `<目录>-backup-<时间戳>` → 迁移白名单数据 → 部署新版。回滚 = 删除新目录、备份改回原名。
- 程序目录不可写时，日志退到 `%LOCALAPPDATA%\订单转换工具\logs`。
