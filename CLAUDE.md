# 项目：Industry Workflow Tools

工厂生产流程辅助工具集合。当前唯一子工具：`factory_order_tool/`（工厂订单转换工具，当前 v1.3.0）。

> 本文件是给**无上下文的 Agent** 的入口。先读这里，再按需读 `docs/`。
> 工作模式：所有执行者都是 Agent，人（Dean）只转发客户问题、接收安装包。不要要求人去敲命令。

## 一句话

宁波市久益电子（工厂，我方客户）收到宁波生久科技（下游采购方）的采购单 PDF，
本工具把 PDF 解析出来、把生久料号（`YY…`）映射成久益工厂编号（`J…`），导出工厂 ERP「导入产品明细模板」Excel；
另带图纸版本比对 + 合并打印。Windows 10/11 工厂电脑上以 PyInstaller onedir 包运行。

## 必读文档

| 文档 | 内容 |
|---|---|
| `docs/RUNBOOK.md` | **每次迭代的标准流程（SOP）**、打包、取安装包、交付、回滚 |
| `docs/ARCHITECTURE.md` | 模块、数据流、PDF 结构、解析防线、校验问题代码、映射与导出规则 |
| `docs/CLI.md` | CLI / MCP 原子操作（parse / convert / diagnose / golden / selftest …） |
| `docs/SAMPLES.md` | 样本库规范（真实客户 PDF + golden 期望快照） |
| `docs/issues/` | 历次客户问题登记（原话、截图、根因、对应版本） |
| `factory_order_tool/CHANGELOG.md` | 开发版变更记录（随包发给客户） |
| `factory_order_tool/release/release_notes/` | 每版给客户看的中文更新说明 |

## 最常用命令（在 `factory_order_tool/` 下）

```bash
pip install -r requirements-dev.txt          # 依赖全部锁定版本
python -m pytest tests -q                    # 全量回归（含 golden 样本；有 tk+显示时含界面冒烟）
python cli.py diagnose <客户.pdf>             # 复现客户问题的第一步
python cli.py golden tests/samples/*.pdf     # 样本逐字段比对
```

Linux 云端跑界面冒烟测试：`xvfb-run -a /usr/bin/python3.12 -m pytest tests -q`（/usr/bin/python3.12 自带 tkinter）。

## 不可违反的约定

1. **只加检测，不轻易改取值**：`pdf_parser.py` 的取值逻辑经多轮真实单据打磨。改动必须先有失败的样本/测试，
   且全部 golden 样本逐字段零差异（或逐条说明差异原因）。
2. **每份客户反馈的 PDF 都进样本库**（`tests/samples/` + `.expected.json`），见 `docs/SAMPLES.md`。
3. 版本号唯一来源 `factory_order_tool/version.py`；配置常量集中在 `config.py`（含 `KNOWN_UNITS` 单位表）。
4. 打包只走 `build.py`（GitHub Actions `build-windows` 或本地 `build.bat`），不要手工 PyInstaller。
5. `release/升级.bat`、`build.bat` 必须**纯 ASCII、无 BOM**；`release/upgrade.ps1` 必须 **UTF-8 with BOM**、文件名 ASCII。
6. `mapping_table.xlsx` 是业务数据快照（2026-03-01），客户现场版本以客户电脑上的为准；升级包不携带映射表，
   升级助手按 `release/user_data_files.txt` 白名单迁移用户数据（映射表 / settings.json / logs）。
7. 不加新功能、不改界面布局，除非 Dean 明确提出需求。
