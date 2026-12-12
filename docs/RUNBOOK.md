# 运维迭代 SOP（Sustaining Engineering Runbook）

适用：Dean 把客户的 Bug / 问题 / 需求转进项目后，Agent 按本流程闭环，最终交回安装包。
原则：先复现、先写失败测试、最小修复、全量回归、自动打包自检，再交付。

## 0. 前置

```bash
cd factory_order_tool
pip install -r requirements-dev.txt
python -m pytest tests -q            # 开工前必须全绿；不绿先停下报告
```

## 1. 登记

- 新建 `docs/issues/<yyyy-mm-dd>-<简述>.md`：客户原话、截图（存同目录 `assets/`）、客户使用的版本号、附件文件名。
- 客户 PDF 放入 `tests/samples/`（命名规则见 `docs/SAMPLES.md`）。缺原件时先向 Dean 要，**没有原件不改解析逻辑**。

## 2. 复现

```bash
python cli.py diagnose tests/samples/<新>.pdf      # 看哪一页、哪条路径（表格 / 污染行 / 孤儿行 / 兜底锚点）出的问题
python cli.py convert tests/samples/<新>.pdf --xlsx /tmp/out.xlsx
```

若需要客户当时的版本行为：`git show v<旧版本>:factory_order_tool/pdf_parser.py > /tmp/old/pdf_parser.py` 后单独跑。
确认能复现客户截图里的现象（项数、告警文字、对账数字），写进 issue 文档。

## 3. 先写失败的测试

- PDF 类问题：生成 golden 快照并**手工改正**错误字段（见 `docs/SAMPLES.md` 第 3 步），`pytest` 应当失败。
- 逻辑类问题：在对应 `tests/test_*.py` 加最小用例。

## 4. 最小修复

- 只改必要的代码；解析取值逻辑的任何改动都要在 CHANGELOG 写清「为什么老样本不受影响」。
- 新的可疑情形优先在 `validator.py` 加检测（只报警），而不是改取值。

## 5. 全量回归

```bash
python -m pytest tests -q                                   # 单元 + golden + CLI
xvfb-run -a /usr/bin/python3.12 -m pytest tests -q          # 云端含界面冒烟（Windows CI 自动包含）
python cli.py golden tests/samples/*.pdf                    # 退出码 0 才算过
```

## 6. 发版文件

1. `version.py`：修复 → 末位 +1（1.3.0 → 1.3.1）；新增能力 → 中位 +1；同步 `BUILD_DATE`。
2. `CHANGELOG.md`：开发版记录（客户反馈 / 根因 / 修复 / 验证 / 已知遗留），格式参照已有条目。
3. `release/release_notes/v<版本>.txt`：**给客户看的大白话**，3~8 行，只写「修了什么、客户要注意什么」，不写技术细节。
   打包时会作为 `更新说明.txt` 放进完整包和升级包。

## 7. 打包（GitHub Actions）

- 推送分支 → 工作流 `build-windows` 自动：测试 → PyInstaller → 完整包/升级包 → **安装包自检** → 打包版 exe 跑全部 golden 样本 →
  **模拟客户双击「升级.bat」升级**（校验映射表/设置被保留、生成备份）→ 上传 artifact `order-tool-packages`。
- 任一步失败即不可交付。查看：
  ```bash
  gh api 'repos/D-Tony2020/industry_workflow_tools/actions/runs?branch=<分支>&per_page=1' --jq '.workflow_runs[0]|{id,status,conclusion,html_url}'
  ```
- 本地备用：Windows 上双击 `build.bat`（需 Python 3.10 + py launcher），产物在 `dist/`。

## 8. 取安装包并交付

CI 在分支推送时把安装包发布为预览版 Release `v<版本>-preview`（每次覆盖），推送 tag `v<版本>` 时发布正式 Release。
Release 资产用 ASCII 文件名：`OrderTool_v<版本>_upgrade.zip`（升级包）、`OrderTool_v<版本>_full.zip`（完整包）、`build_info.json`。

```bash
TAG=v1.3.0-preview
gh api repos/D-Tony2020/industry_workflow_tools/releases/tags/$TAG --jq '.assets[]|"\(.id) \(.name)"'
gh api -H "Accept: application/octet-stream" repos/D-Tony2020/industry_workflow_tools/releases/assets/<asset_id> > /tmp/OrderTool_upgrade.zip
```

（Actions artifact 也有同样内容，但其下载域名在云端 Agent 环境被网络策略拦截，所以以 Release 为准。）
交付前把文件名改回中文：`订单转换工具_v<版本>_升级包.zip` / `订单转换工具_v<版本>_完整包.zip`。

- 把 `订单转换工具_v<版本>_升级包.zip`（老客户）和 `完整包.zip`（首次部署 / 应急）放到项目文件 `/mnt/project-files/releases/v<版本>/`，
  附上 `更新说明.txt`，在线程里交给 Dean；Dean 电脑已连接时可直接写入他指定的文件夹。
- 开 PR（模板见历史 PR），合并后打 tag：`git tag v<版本> && git push origin v<版本>`。

## 9. 客户侧

- 升级：解压升级包 → 关闭旧程序 → 双击「升级.bat」→ 选旧部署目录（脚本自动备份 + 迁移映射表/设置/日志）。
- 回滚：关闭程序 → 删除当前目录 → 把 `<目录>-backup-<时间戳>` 改回原名。
- 再出问题：请客户在界面点「导出诊断包」，把 zip（含原 PDF、解析诊断、日志、环境信息）发回 → 回到第 1 步。

## 10. 关闭

客户确认后在 issue 文档末尾记「已在 v<版本> 解决，客户确认日期」。
