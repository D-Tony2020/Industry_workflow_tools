"""工厂订单PDF转Excel工具 - 主界面

v1.3.0: 业务逻辑统一走 pipeline（与 CLI 共用）；红色告警导出前二次确认；
        全局异常兜底 + 日志 + 「导出诊断包」；带参数启动时进入命令行模式（见 cli.py）。
"""
import os
import sys
import json
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from version import VERSION, APP_NAME, BUILD_DATE
from config import MAPPING_TABLE_PATH, APP_DIR, DRAWING_PRINT_FOLDER
import pipeline
import validator
from app_logging import get_logger, get_log_dir, install_excepthook
from code_mapper import load_mapping_table, apply_mapping, get_mapping_stats
from excel_writer import write_output_excel
from drawing_checker import check_drawings, get_check_stats, merge_and_print

# 用户设置文件（与exe同目录）
SETTINGS_PATH = os.path.join(APP_DIR, "settings.json")


def _load_settings():
    """读取用户设置"""
    if os.path.exists(SETTINGS_PATH):
        try:
            with open(SETTINGS_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            get_logger().warning("settings.json 读取失败", exc_info=True)
    return {}


def _save_settings(data):
    """保存用户设置"""
    try:
        with open(SETTINGS_PATH, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        get_logger().warning("settings.json 保存失败", exc_info=True)

# 预览表格显示的列
PREVIEW_COLUMNS = [
    "产品编号",
    "_产品名称",
    "产品规格",
    "数量",
    "计划开始时间",
    "计划结束时间",
    "工单分类",
    "_映射状态",
]

PREVIEW_HEADERS = {
    "产品编号": "工厂编号",
    "_产品名称": "产品名称",
    "产品规格": "客户料号",
    "数量": "数量",
    "计划开始时间": "开始日期",
    "计划结束时间": "交货日期",
    "工单分类": "工单分类",
    "_映射状态": "状态",
}

# 图纸比对结果表列
DRAWING_COLUMNS = [
    "yy_code",
    "order_version",
    "local_version",
    "status",
    "message",
]

DRAWING_HEADERS = {
    "yy_code": "客户料号",
    "order_version": "订单版本",
    "local_version": "本地版本",
    "status": "状态",
    "message": "说明",
}

# 状态中文显示
STATUS_LABELS = {
    "match": "匹配",
    "mismatch": "不匹配",
    "no_drawing": "无图纸",
    "no_version": "无版本",
    "bad_name": "命名不规范",
    "skipped": "跳过",
}

# 待处理图纸的状态分组配置（显示顺序、标题、操作说明）
_ACTIONABLE_GROUPS = [
    {
        "status": "mismatch",
        "title": "版本不匹配",
        "hint": "请下载最新版本替换",
    },
    {
        "status": "no_drawing",
        "title": "缺失图纸",
        "hint": "请下载并保存到图纸库",
    },
    {
        "status": "bad_name",
        "title": "命名不规范",
        "hint": "请按以下文件名重命名",
    },
]


class OrderConverterApp:
    """主应用程序"""

    def __init__(self, root):
        self.root = root
        self.root.title(f"{APP_NAME} v{VERSION}")
        self.root.geometry("1150x900")
        self.root.minsize(950, 700)

        # 数据
        self.pdf_path = tk.StringVar()
        self.drawing_dir = tk.StringVar()
        self.header_info = {}
        self.output_rows = []
        self.mapping = {}
        self.drawing_results = []
        self.issues = []          # v1.3.0 校验层问题清单
        self.blocking = False     # v1.3.0 存在红色问题 → 导出前二次确认
        self.status_text = tk.StringVar(value="就绪 - 请选择PDF文件")

        # 加载用户设置（图纸库路径等）
        settings = _load_settings()
        saved_dir = settings.get("drawing_dir", "")
        if saved_dir and os.path.isdir(saved_dir):
            self.drawing_dir.set(saved_dir)

        self._build_ui()
        self._load_mapping()

    def _build_ui(self):
        """构建界面"""
        # ===== 顶部 - 文件选择区 =====
        top_frame = ttk.LabelFrame(self.root, text="文件操作", padding=10)
        top_frame.pack(fill=tk.X, padx=10, pady=(10, 5))

        ttk.Label(top_frame, text="PDF文件:").pack(side=tk.LEFT)
        ttk.Entry(top_frame, textvariable=self.pdf_path, width=65).pack(
            side=tk.LEFT, padx=5, fill=tk.X, expand=True
        )
        ttk.Button(top_frame, text="选择PDF", command=self._select_pdf).pack(
            side=tk.LEFT, padx=2
        )
        ttk.Button(top_frame, text="解析并映射", command=self._parse_pdf).pack(
            side=tk.LEFT, padx=2
        )

        # ===== 工具栏 =====
        tool_frame = ttk.Frame(self.root)
        tool_frame.pack(fill=tk.X, padx=10, pady=2)

        self.open_mapping_btn = tk.Button(
            tool_frame, text="打开映射表(Excel)", command=self._open_mapping_table
        )
        self.open_mapping_btn.pack(side=tk.LEFT, padx=2)
        self.reload_mapping_btn = tk.Button(
            tool_frame,
            text="重新加载映射表",
            command=lambda: self._load_mapping(auto_reprocess=True),
        )
        self.reload_mapping_btn.pack(side=tk.LEFT, padx=2)

        self.mapping_label = ttk.Label(tool_frame, text="映射表: 未加载")
        self.mapping_label.pack(side=tk.LEFT, padx=10)

        ttk.Button(
            tool_frame, text="导出工厂Excel", command=self._export_excel
        ).pack(side=tk.RIGHT, padx=2)
        ttk.Button(tool_frame, text="关于", command=self._show_about).pack(
            side=tk.RIGHT, padx=2
        )
        ttk.Button(
            tool_frame, text="导出诊断包", command=self._export_diagnostics
        ).pack(side=tk.RIGHT, padx=2)

        # ===== 解析告警条（v1.2.5）默认隐藏 =====
        # 当 PDF 解析自检（项次连续性 / 合计对账）发现异常时显示
        self.warning_frame = tk.Frame(self.root, bg="#FDECEA", bd=1, relief=tk.SOLID)
        self.warning_label = tk.Label(
            self.warning_frame,
            text="",
            bg="#FDECEA",
            fg="#B00000",
            font=("Microsoft YaHei", 10, "bold"),
            anchor="w",
            padx=10,
            pady=6,
            justify="left",
            wraplength=1100,
        )
        self.warning_label.pack(fill=tk.X)
        # 不立即 pack 这个 warning_frame；解析告警时调用 _show_warning_bar() 才显示

        # ===== 中间 - 数据预览表格 =====
        table_frame = ttk.LabelFrame(self.root, text="数据预览", padding=5)
        table_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        # 持有引用便于 warning_frame 用 before= 参数定位
        self._preview_outer_frame = table_frame

        # Treeview + 滚动条（序号列 + 数据列）
        preview_tree_cols = ["_seq"] + list(PREVIEW_COLUMNS)
        self.tree = ttk.Treeview(
            table_frame, columns=preview_tree_cols, show="headings", height=12
        )

        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(
            table_frame, orient="horizontal", command=self.tree.xview
        )
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        # 序号列
        self.tree.heading("_seq", text="序号")
        self.tree.column("_seq", width=45, minwidth=35, anchor=tk.CENTER)

        col_widths = {
            "产品编号": 110,
            "_产品名称": 250,
            "产品规格": 110,
            "数量": 60,
            "计划开始时间": 90,
            "计划结束时间": 90,
            "工单分类": 80,
            "_映射状态": 60,
        }
        for col in PREVIEW_COLUMNS:
            self.tree.heading(col, text=PREVIEW_HEADERS.get(col, col))
            self.tree.column(col, width=col_widths.get(col, 80), minwidth=40)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

        # 配置tag颜色
        self.tree.tag_configure("unmapped", background="#FFC7CE")
        self.tree.tag_configure("mapped", background="#C6EFCE")

        # ===== 图纸比对区 =====
        drawing_frame = ttk.LabelFrame(self.root, text="图纸版本比对", padding=10)
        drawing_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        # 图纸库路径选择
        dir_row = ttk.Frame(drawing_frame)
        dir_row.pack(fill=tk.X, pady=(0, 5))

        ttk.Label(dir_row, text="图纸库:").pack(side=tk.LEFT)
        ttk.Entry(dir_row, textvariable=self.drawing_dir, width=55).pack(
            side=tk.LEFT, padx=5, fill=tk.X, expand=True
        )
        ttk.Button(
            dir_row, text="选择图纸库", command=self._select_drawing_dir
        ).pack(side=tk.LEFT, padx=2)

        # 按钮行
        btn_row = ttk.Frame(drawing_frame)
        btn_row.pack(fill=tk.X, pady=(0, 5))

        self.check_btn = tk.Button(
            btn_row, text="图纸比对", command=self._check_drawings
        )
        self.check_btn.pack(side=tk.LEFT, padx=2)

        self.print_all_btn = ttk.Button(
            btn_row,
            text="一键全部打印",
            command=self._batch_print,
            state=tk.DISABLED,
        )
        self.print_all_btn.pack(side=tk.LEFT, padx=2)

        ttk.Button(
            btn_row,
            text="打开待打印文件夹",
            command=self._open_print_folder,
        ).pack(side=tk.LEFT, padx=2)

        # 待处理图纸命名按钮（初始隐藏，比对后按需显示）
        self.naming_btn = ttk.Button(
            btn_row,
            text="查看待处理图纸",
            command=self._show_naming_helper,
        )
        # 初始不pack，比对后有待处理项时才显示

        self.drawing_stats_label = ttk.Label(btn_row, text="")
        self.drawing_stats_label.pack(side=tk.LEFT, padx=10)

        # 比对结果 Treeview（序号列 + 数据列）
        tree_container = ttk.Frame(drawing_frame)
        tree_container.pack(fill=tk.BOTH, expand=True)

        drawing_tree_cols = ["_seq"] + list(DRAWING_COLUMNS)
        drawing_col_widths = {
            "_seq": 45,
            "yy_code": 120,
            "order_version": 80,
            "local_version": 80,
            "status": 80,
            "message": 350,
        }

        self.drawing_tree = ttk.Treeview(
            tree_container,
            columns=drawing_tree_cols,
            show="headings",
            height=8,
        )
        dvsb = ttk.Scrollbar(
            tree_container, orient="vertical", command=self.drawing_tree.yview
        )
        dhsb = ttk.Scrollbar(
            tree_container, orient="horizontal", command=self.drawing_tree.xview
        )
        self.drawing_tree.configure(
            yscrollcommand=dvsb.set, xscrollcommand=dhsb.set
        )

        # 序号列
        self.drawing_tree.heading("_seq", text="序号")
        self.drawing_tree.column("_seq", width=45, minwidth=35, anchor=tk.CENTER)

        for col in DRAWING_COLUMNS:
            self.drawing_tree.heading(col, text=DRAWING_HEADERS.get(col, col))
            self.drawing_tree.column(
                col, width=drawing_col_widths.get(col, 80), minwidth=40
            )

        self.drawing_tree.grid(row=0, column=0, sticky="nsew")
        dvsb.grid(row=0, column=1, sticky="ns")
        dhsb.grid(row=1, column=0, sticky="ew")
        tree_container.grid_rowconfigure(0, weight=1)
        tree_container.grid_columnconfigure(0, weight=1)

        # 配置图纸比对tag颜色
        self.drawing_tree.tag_configure("match", background="#C6EFCE")
        self.drawing_tree.tag_configure("mismatch", background="#FFC7CE")
        self.drawing_tree.tag_configure("no_version", background="#FFFFCC")
        self.drawing_tree.tag_configure("no_drawing", background="#D9D9D9")
        self.drawing_tree.tag_configure("bad_name", background="#FFE0B2")
        self.drawing_tree.tag_configure("skipped", background="#E8E8E8")

        # ===== 底部 - 状态栏 =====
        status_frame = ttk.Frame(self.root)
        status_frame.pack(fill=tk.X, padx=10, pady=(0, 10))
        ttk.Label(status_frame, textvariable=self.status_text).pack(side=tk.LEFT)
        ttk.Label(status_frame, text=f"v{VERSION}", foreground="gray").pack(
            side=tk.RIGHT
        )

    # ========== 按钮高亮 ==========

    @staticmethod
    def _highlight_btn(btn, text=None):
        """将 tk.Button 设为醒目状态（红底白字 + ⚠ 前缀）"""
        if text:
            btn.config(text=f"⚠ {text}")
        btn.config(bg="#E74C3C", fg="white", activebackground="#C0392B",
                   activeforeground="white")

    _BTN_DEFAULTS = None

    @classmethod
    def _unhighlight_btn(cls, btn, text=None):
        """将 tk.Button 恢复为默认状态

        v1.3.0: 默认配色取自一个新建按钮的实际值（Windows 上即 SystemButtonFace），
        不再硬编码 Windows 专有颜色名（非 Windows 环境会抛异常，导致映射表被误判为加载失败）。
        """
        if text:
            btn.config(text=text)
        if cls._BTN_DEFAULTS is None:
            probe = tk.Button(btn.master)
            cls._BTN_DEFAULTS = {
                k: probe.cget(k)
                for k in ("bg", "fg", "activebackground", "activeforeground")
            }
            probe.destroy()
        btn.config(**cls._BTN_DEFAULTS)

    # ========== 解析告警条 (v1.2.5) ==========

    def _show_warning_bar(self, text):
        """显示红底告警条（在数据预览上方）"""
        self.warning_label.config(text=text)
        # pack 在 数据预览 LabelFrame 之前
        self.warning_frame.pack(
            fill=tk.X, padx=10, pady=(2, 0), before=self._preview_outer_frame
        )

    def _hide_warning_bar(self):
        """隐藏告警条"""
        self.warning_frame.pack_forget()
        self.warning_label.config(text="")

    # ========== 订单转换功能 ==========

    def _select_pdf(self):
        """选择PDF文件"""
        path = filedialog.askopenfilename(
            title="选择采购单PDF",
            filetypes=[("PDF文件", "*.pdf *.PDF"), ("所有文件", "*.*")],
        )
        if path:
            self.pdf_path.set(path)

    def _parse_pdf(self):
        """解析PDF并应用映射"""
        path = self.pdf_path.get().strip()
        if not path or not os.path.exists(path):
            messagebox.showwarning("提示", "请先选择有效的PDF文件")
            return

        self.status_text.set("正在解析PDF...")
        self.root.update()
        # 每次解析前先重置告警条
        self._hide_warning_bar()

        log = get_logger()
        log.info("开始解析: %s", path)
        self.issues, self.blocking = [], False
        try:
            res = pipeline.parse(path)
            self.header_info, items, warnings = res["header"], res["items"], res["warnings"]
        except Exception as e:
            log.exception("PDF 解析失败: %s", path)
            messagebox.showerror(
                "解析错误",
                f"PDF解析失败:\n{e}\n\n请点击右上角「导出诊断包」，把生成的 zip 发给开发支持。",
            )
            self.status_text.set("解析失败")
            return

        self.issues = warnings.get("issues", [])
        self.blocking = validator.has_red(self.issues)
        log.info(
            "解析完成: %d 项, 问题 %s, 对账 qty %s/%s amount %s/%s",
            len(items), validator.summarize(self.issues),
            warnings.get("actual_total_qty"), warnings.get("expected_total_qty"),
            warnings.get("actual_total_amount"), warnings.get("expected_total_amount"),
        )
        for issue in self.issues:
            log.info("校验问题 %s", issue)

        if not items:
            messagebox.showwarning("提示", "未从PDF中解析到任何订单数据")
            self.status_text.set("未解析到数据")
            return

        # 应用映射
        self.output_rows, unmapped = apply_mapping(items, self.mapping)
        total, mapped, failed = get_mapping_stats(self.output_rows)

        # 刷新表格
        self._refresh_table()

        self.status_text.set(
            f"解析完成: 共{total}条 | 映射成功{mapped}条 | 未映射{failed}条"
        )

        # ===== v1.2.5 解析自检告警 =====
        # 即使最终全部补全（fallback_recovered != [] 且 fallback_unresolved == []），
        # 也要让用户知道发生过兜底，便于排查源 PDF 是否有结构异常。
        self._handle_parse_warnings(warnings)

        if unmapped:
            self._highlight_btn(self.open_mapping_btn, "打开映射表(Excel)")
            unique_unmapped = sorted(set(unmapped))
            unmapped_str = "\n".join(unique_unmapped)
            messagebox.showinfo(
                "映射提醒",
                f"以下{len(unique_unmapped)}个料件编号未找到映射:\n\n{unmapped_str}\n\n"
                f"请在映射表中添加后，点击「重新加载映射表」再重新解析",
            )
        else:
            self._unhighlight_btn(self.open_mapping_btn, "打开映射表(Excel)")

    def _handle_parse_warnings(self, warnings):
        """处理解析层自检 + 校验层结果（v1.3.0 统一由 warnings["issues"] 驱动）。

          - 红色问题（项次补不回 / 合计对账失败 / 项次重复 / 数量无法识别 / 缺料号）:
            红色告警条 + 强制弹窗；导出时需二次确认
          - 只有黄色问题（兜底已补回 / 无合计行 / 单行金额不一致 / 未知单位 / 日期异常）:
            黄色提示条，不弹窗、不拦截
        """
        issues = warnings.get("issues", [])
        if not issues:
            return  # 一切正常，无告警

        reds = [i for i in issues if i["level"] == validator.RED]
        yellows = [i for i in issues if i["level"] != validator.RED]
        max_lines = 6
        lines = [f"⚠ {i['message']}" for i in reds] + [f"⚙ {i['message']}" for i in yellows]
        if len(lines) > max_lines:
            lines = lines[:max_lines] + [f"……另有 {len(lines) - max_lines} 条，详见日志或诊断包"]
        self.warning_label.config(text="\n".join(lines))
        if reds:
            self.warning_frame.config(bg="#FDECEA")
            self.warning_label.config(bg="#FDECEA", fg="#B00000")
        else:
            self.warning_frame.config(bg="#FFF8E1")
            self.warning_label.config(bg="#FFF8E1", fg="#7A5A00")
        self.warning_frame.pack(
            fill=tk.X, padx=10, pady=(2, 0), before=self._preview_outer_frame
        )

        if reds:
            body = "\n\n".join(i["message"] for i in reds[:10])
            if len(reds) > 10:
                body += f"\n\n……等共 {len(reds)} 条"
            messagebox.showwarning(
                "解析自检告警",
                f"{body}\n\n请用 PDF 阅读器对照原文件核对。"
                f"如确认是工具识别问题，请点「导出诊断包」发给开发支持。",
            )

    def _refresh_table(self):
        """刷新预览表格"""
        for row in self.tree.get_children():
            self.tree.delete(row)

        for idx, row_data in enumerate(self.output_rows, start=1):
            values = [idx] + [row_data.get(col, "") for col in PREVIEW_COLUMNS]
            tag = "mapped" if row_data.get("_映射状态") == "已映射" else "unmapped"
            self.tree.insert("", tk.END, values=values, tags=(tag,))

    def _load_mapping(self, auto_reprocess=False):
        """加载映射表

        参数:
            auto_reprocess: bool - 加载成功后是否自动重新解析并比对
                            用户点击"重新加载映射表"时为True，初始化时为False
        """
        if not os.path.exists(MAPPING_TABLE_PATH):
            self.mapping = {}
            self.mapping_label.config(
                text=f"映射表: 未找到 ({MAPPING_TABLE_PATH})"
            )
            self.status_text.set(
                f"映射表文件不存在，请将料号清单Excel放到: {MAPPING_TABLE_PATH}"
            )
            return

        try:
            self.mapping = load_mapping_table()
            count = len(self.mapping)
            self.mapping_label.config(text=f"映射表: 已加载 {count} 条")
            self.status_text.set(f"映射表已加载: {count}条映射规则")
            get_logger().info("映射表已加载: %d 条 (%s)", count, MAPPING_TABLE_PATH)
        except Exception as e:
            get_logger().exception("映射表加载失败: %s", MAPPING_TABLE_PATH)
            self.mapping = {}
            self.mapping_label.config(text="映射表: 加载失败")
            messagebox.showerror(
                "错误",
                f"映射表加载失败:\n{e}\n\n常见原因：文件损坏或格式被改动。"
                f"可从升级时自动生成的备份目录中找回旧的 mapping_table.xlsx。",
            )
            return
        # 加载成功，取消"重新加载"高亮（放在 try 之外: 界面问题不应让映射表被判为加载失败）
        self._unhighlight_btn(self.reload_mapping_btn, "重新加载映射表")

        # 自动重新处理链: 映射表重载 → 重新解析PDF → 重新比对图纸
        if auto_reprocess and self.pdf_path.get().strip():
            self._parse_pdf()
            # 解析成功且图纸库已配置时，自动触发比对
            if self.output_rows and self.drawing_dir.get().strip():
                self._check_drawings()

    def _open_mapping_table(self):
        """用系统默认程序打开映射表"""
        if not os.path.exists(MAPPING_TABLE_PATH):
            messagebox.showwarning(
                "提示",
                f"映射表文件不存在:\n{MAPPING_TABLE_PATH}\n\n"
                f"请将料号清单Excel文件复制到该位置并命名为 mapping_table.xlsx",
            )
            return

        try:
            os.startfile(MAPPING_TABLE_PATH)
        except Exception:
            try:
                subprocess.Popen(["start", "", MAPPING_TABLE_PATH], shell=True)
            except Exception as e:
                messagebox.showerror(
                    "错误",
                    f"无法打开映射表:\n{e}\n\n文件位置: {MAPPING_TABLE_PATH}",
                )
                return

        # 打开后：取消自身高亮，引导用户点"重新加载映射表"
        self._unhighlight_btn(self.open_mapping_btn, "打开映射表(Excel)")
        self._highlight_btn(self.reload_mapping_btn, "重新加载映射表")

    def _export_excel(self):
        """导出为工厂系统Excel"""
        if not self.output_rows:
            messagebox.showwarning("提示", "没有数据可导出，请先解析PDF")
            return

        # v1.3.0: 存在红色问题时导出需二次确认（默认按钮为「否」）
        if self.blocking:
            reds = [i["message"] for i in self.issues if i["level"] == validator.RED]
            ok = messagebox.askyesno(
                "确认导出",
                "本单解析存在以下问题，导出的数据可能不完整或有误：\n\n"
                + "\n".join(f"• {m}" for m in reds[:8])
                + "\n\n确定仍要导出吗？",
                icon="warning",
                default="no",
            )
            get_logger().warning("红色告警下导出，用户选择: %s", "继续" if ok else "取消")
            if not ok:
                return

        # 默认文件名
        order_no = self.header_info.get("采购单号", "订单")
        default_name = f"工厂订单_{order_no}.xlsx"

        path = filedialog.asksaveasfilename(
            title="保存工厂系统Excel",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel文件", "*.xlsx")],
        )
        if not path:
            return

        try:
            write_output_excel(self.output_rows, path)
            get_logger().info("导出成功: %s (%d 行)", path, len(self.output_rows))
            self.status_text.set(f"导出成功: {path}")
            messagebox.showinfo("成功", f"Excel已导出:\n{path}")
        except PermissionError:
            get_logger().warning("导出失败（文件被占用）: %s", path)
            messagebox.showerror(
                "导出错误", f"导出失败：文件可能正在被 Excel 打开。\n请关闭该文件后重试。\n\n{path}"
            )
        except Exception as e:
            get_logger().exception("导出失败: %s", path)
            messagebox.showerror("导出错误", f"导出失败:\n{e}")

    # ========== 图纸比对功能 ==========

    def _select_drawing_dir(self):
        """选择图纸库目录并持久化保存"""
        path = filedialog.askdirectory(title="选择图纸库文件夹")
        if path:
            self.drawing_dir.set(path)
            # 持久化保存
            settings = _load_settings()
            settings["drawing_dir"] = path
            _save_settings(settings)

    def _check_drawings(self):
        """执行图纸版本比对"""
        if not self.output_rows:
            messagebox.showwarning("提示", "请先解析PDF订单数据")
            return

        drawing_dir = self.drawing_dir.get().strip()
        if not drawing_dir or not os.path.isdir(drawing_dir):
            messagebox.showwarning("提示", "请先选择有效的图纸库文件夹")
            return

        self.status_text.set("正在比对图纸版本...")
        self.root.update()

        # 待打印文件夹在图纸库下
        print_folder = os.path.join(drawing_dir, DRAWING_PRINT_FOLDER)

        try:
            self.drawing_results, bad_names = check_drawings(
                self.output_rows, drawing_dir, print_folder
            )
        except Exception as e:
            messagebox.showerror("比对错误", f"图纸比对失败:\n{e}")
            self.status_text.set("图纸比对失败")
            return

        # 刷新图纸比对表格
        self._refresh_drawing_table()

        # 按钮文案切换为工作流引导
        self.check_btn.config(text="我已完成最新图纸文件下载")

        # 统计
        stats = get_check_stats(self.drawing_results)

        stat_parts = [f"{stats['match']}匹配"]
        if stats["mismatch"]:
            stat_parts.append(f"{stats['mismatch']}不匹配")
        if stats["no_version"]:
            stat_parts.append(f"{stats['no_version']}无版本")
        if stats["no_drawing"]:
            stat_parts.append(f"{stats['no_drawing']}无图纸")
        if stats.get("bad_name"):
            stat_parts.append(f"{stats['bad_name']}命名不规范")

        self.drawing_stats_label.config(
            text="比对: " + " | ".join(stat_parts)
        )

        # 显示/隐藏"查看待处理图纸"按钮（任一非match状态均显示）
        actionable_count = (
            stats["mismatch"] + stats["no_drawing"] + stats.get("bad_name", 0)
        )
        if actionable_count > 0:
            self.naming_btn.pack(side=tk.LEFT, padx=2)
        else:
            self.naming_btn.pack_forget()

        # 判断是否可以启用一键打印：仅当所有YY产品均为 match 或 skipped 时
        non_match = (
            stats["mismatch"]
            + stats["no_drawing"]
            + stats["no_version"]
            + stats.get("bad_name", 0)
        )
        if non_match == 0 and stats["match"] > 0:
            self.print_all_btn.config(state=tk.NORMAL)
            self._unhighlight_btn(self.check_btn, "我已完成最新图纸文件下载")
            self.status_text.set(
                f"图纸比对完成: 全部匹配！共{stats['match']}个图纸已复制到待打印文件夹"
            )
        else:
            self.print_all_btn.config(state=tk.DISABLED)
            # 有待处理项 → 高亮"已完成下载"按钮引导用户操作
            if actionable_count > 0:
                self._highlight_btn(self.check_btn, "我已完成最新图纸文件下载")
            if stats["mismatch"] > 0:
                self.status_text.set(
                    f"图纸比对完成: {stats['mismatch']}个版本不匹配，请更新后重新比对"
                )
            elif stats["no_version"] > 0:
                # v1.2.6: 缺订单版本号是工作流前置步骤未做，比对结果不可信
                self.status_text.set(
                    f"图纸比对暂停: {stats['no_version']}项缺订单版本号，"
                    f"请先去客户系统查最新版本填入 PDF 交期回复列"
                )
            else:
                self.status_text.set("图纸比对完成")

        # 检查是否有未映射物料 → 高亮"打开映射表"
        code_map = {
            row.get("产品规格", "").strip(): row.get("产品编号", "").strip()
            for row in self.output_rows
        }
        has_unmapped = any(
            not code_map.get(r["yy_code"])
            for r in self.drawing_results
            if r.get("status") in ("mismatch", "no_drawing", "bad_name")
        )
        if has_unmapped:
            self._highlight_btn(self.open_mapping_btn, "打开映射表(Excel)")

        # v1.2.6: 缺订单版本号 → 显式引导用户去客户系统查询并填回 PDF
        no_version_codes = [
            r["yy_code"]
            for r in self.drawing_results
            if r.get("status") == "no_version"
        ]
        if no_version_codes:
            sample = no_version_codes[:15]
            sample_str = "\n  ".join(sample)
            suffix = (
                f"\n  ...等共 {len(no_version_codes)} 项"
                if len(no_version_codes) > 15
                else ""
            )
            messagebox.showwarning(
                "需先填写订单版本号",
                f"以下 {len(no_version_codes)} 项尚未提供订单版本号，"
                f"无法判定客户是否要求最新图纸：\n\n"
                f"  {sample_str}{suffix}\n\n"
                f"工作流：\n"
                f"  1. 用 PDF 编辑器（Acrobat / Foxit / WPS）打开本订单 PDF\n"
                f"  2. 去客户（生久）ERP 系统查询每项的最新版本号\n"
                f"  3. 把版本号填入 PDF 表格最右侧的「交期回复」列\n"
                f"  4. 保存 PDF 后回到本工具：重新选择该 PDF →「解析并映射」→「图纸比对」\n\n"
                f"说明：自 v1.2.6 起，本工具不再用本地映射表的版本号当作订单版本，\n"
                f"必须以客户系统的最新版本为准，否则比对结果不可信。"
            )

        # 命名不规范提示
        if bad_names:
            names_str = "\n".join(bad_names[:20])
            suffix = f"\n...等共{len(bad_names)}个文件" if len(bad_names) > 20 else ""
            messagebox.showwarning(
                "命名提醒",
                f"以下图纸文件不符合标准命名规则，无法自动提取版本号：\n\n"
                f"{names_str}{suffix}\n\n"
                f"标准格式: 工厂编号 客户料号-版本号.pdf\n"
                f"示例: J00016025 YY60030362-A01.pdf\n\n"
                f"可选: 末尾可追加产品类型（导线或其他）\n"
                f"示例: J00016025 YY60030362-A01导线.pdf",
            )

        # 比对完成后自动弹出待处理图纸弹窗
        if actionable_count > 0:
            self._show_naming_helper()

    def _refresh_drawing_table(self):
        """刷新图纸比对结果表格"""
        for row in self.drawing_tree.get_children():
            self.drawing_tree.delete(row)

        for idx, result in enumerate(self.drawing_results, start=1):
            values = [idx] + [result.get(col, "") for col in DRAWING_COLUMNS]
            status = result.get("status", "")
            # 将status列替换为中文（序号偏移+1）
            status_idx = DRAWING_COLUMNS.index("status") + 1  # +1 因为序号列
            values[status_idx] = STATUS_LABELS.get(status, status)
            tag = status if status else "skipped"
            self.drawing_tree.insert("", tk.END, values=values, tags=(tag,))

    def _show_naming_helper(self):
        """显示待处理图纸规范命名助手弹窗（单表 + 状态分色 + 映射补全）"""
        # 筛选所有待处理的结果（mismatch / no_drawing / bad_name）
        actionable_statuses = {"mismatch", "no_drawing", "bad_name"}
        status_order = {"mismatch": 0, "no_drawing": 1, "bad_name": 2}
        actionable = sorted(
            [
                r for r in self.drawing_results
                if r.get("status") in actionable_statuses and r.get("suggested_name")
            ],
            key=lambda r: status_order.get(r.get("status"), 99),
        )

        if not actionable:
            messagebox.showinfo("提示", "没有需要处理的图纸")
            return

        # 构建工厂编号映射（从映射表补全）
        code_map = {}
        for row in self.output_rows:
            yy = row.get("产品规格", "").strip()
            jy = row.get("产品编号", "").strip()
            if yy and jy:
                code_map[yy] = jy

        # 检查未映射的物料
        unmapped_yy = [
            r["yy_code"] for r in actionable if r["yy_code"] not in code_map
        ]

        # 处理方式映射
        action_labels = {
            "mismatch": "下载最新版",
            "no_drawing": "下载图纸",
            "bad_name": "重命名",
        }

        # 统计各组数量（用于标题）
        group_counts = {}
        for r in actionable:
            s = r.get("status")
            group_counts[s] = group_counts.get(s, 0) + 1

        group_summary = []
        for g in _ACTIONABLE_GROUPS:
            cnt = group_counts.get(g["status"], 0)
            if cnt:
                group_summary.append(f"{cnt}个{g['title']}")

        # ===== 创建弹窗 =====
        win = tk.Toplevel(self.root)
        win.title("待处理图纸 — 规范命名参考")
        win.geometry("820x480")
        win.minsize(700, 350)
        win.transient(self.root)
        win.grab_set()

        # 顶部说明
        ttk.Label(
            win,
            text=f"以下图纸需要处理（{' | '.join(group_summary)}），"
            f"请按规范命名下载或重命名后保存到图纸库：",
            wraplength=780,
        ).pack(padx=15, pady=(15, 2), anchor=tk.W)

        ttk.Label(
            win,
            text="命名格式: 工厂编号 客户料号-版本号.pdf  （可选末尾追加产品类型）",
            foreground="gray",
        ).pack(padx=15, pady=(0, 5), anchor=tk.W)

        # 未映射物料警告
        if unmapped_yy:
            warn_frame = tk.Frame(win, bg="#FFF3CD")
            warn_frame.pack(fill=tk.X, padx=15, pady=(0, 5))
            tk.Label(
                warn_frame,
                text=f"⚠ 以下 {len(unmapped_yy)} 个物料未在映射表中找到工厂编号，"
                f"请先更新映射表：{', '.join(unmapped_yy)}",
                bg="#FFF3CD",
                fg="#856404",
                wraplength=770,
                justify=tk.LEFT,
            ).pack(padx=10, pady=6, anchor=tk.W)

        # ===== 表格区 =====
        table_frame = ttk.Frame(win)
        table_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=(0, 5))

        cols = ("seq", "action", "factory_code", "yy_code", "version", "filename")
        headers = {
            "seq": "序号",
            "action": "处理方式",
            "factory_code": "工厂编号",
            "yy_code": "客户料号",
            "version": "版本号",
            "filename": "规范文件名",
        }
        col_widths = {
            "seq": 40,
            "action": 80,
            "factory_code": 95,
            "yy_code": 120,
            "version": 55,
            "filename": 380,
        }
        col_anchors = {
            "seq": tk.CENTER,
            "action": tk.CENTER,
        }

        tree = ttk.Treeview(
            table_frame, columns=cols, show="headings",
            height=min(len(actionable) + 1, 15),
        )
        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        for col in cols:
            tree.heading(col, text=headers[col])
            tree.column(
                col,
                width=col_widths.get(col, 80),
                minwidth=30,
                anchor=col_anchors.get(col, tk.W),
            )

        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

        # 配置行颜色（与主表一致）
        tree.tag_configure("mismatch", background="#FFC7CE")
        tree.tag_configure("no_drawing", background="#D9D9D9")
        tree.tag_configure("bad_name", background="#FFE0B2")

        # 填充数据
        all_names = []
        for idx, r in enumerate(actionable, start=1):
            status = r.get("status", "")
            yy_code = r["yy_code"]
            version = r.get("order_version", "")
            factory_code = code_map.get(yy_code, "???")
            name = r["suggested_name"]
            action = action_labels.get(status, "")
            all_names.append(name)
            tree.insert(
                "", tk.END,
                values=(idx, action, factory_code, yy_code, version, name),
                tags=(status,),
            )

        # ---- 鼠标附近自动消失气泡 ----
        def _show_toast(text, x, y):
            """在 (x, y) 屏幕坐标附近弹出小气泡，1.2秒后自动消失"""
            t = tk.Toplevel(win)
            t.overrideredirect(True)
            t.attributes("-topmost", True)
            t.geometry(f"+{x + 12}+{y - 28}")
            lbl = tk.Label(
                t, text=text, bg="#323232", fg="white",
                font=("", 9), padx=8, pady=4,
            )
            lbl.pack()
            t.after(1200, t.destroy)

        # 双击复制规范文件名
        def on_double_click(event):
            sel = tree.selection()
            if sel:
                vals = tree.item(sel[0])["values"]
                name = vals[5]  # filename 在第6列（index 5）
                win.clipboard_clear()
                win.clipboard_append(str(name))
                _show_toast("已复制", event.x_root, event.y_root)

        tree.bind("<Double-1>", on_double_click)

        # ===== 底部按钮 =====
        btn_frame = ttk.Frame(win)
        btn_frame.pack(fill=tk.X, padx=15, pady=(5, 15))

        def copy_all():
            text = "\n".join(all_names)
            win.clipboard_clear()
            win.clipboard_append(text)
            # 气泡显示在按钮附近
            x = win.winfo_rootx() + win.winfo_width() - 100
            y = win.winfo_rooty() + win.winfo_height() - 40
            _show_toast(f"已复制 {len(all_names)} 条", x, y)

        tk.Label(
            btn_frame,
            text="提示: 双击任意行可复制该行规范文件名",
            fg="#CC0000",
            font=("", 9, "bold"),
        ).pack(side=tk.LEFT, padx=2)

        ttk.Button(btn_frame, text="一键复制全部", command=copy_all).pack(
            side=tk.RIGHT, padx=2
        )
        ttk.Button(btn_frame, text="关闭", command=win.destroy).pack(
            side=tk.RIGHT, padx=2
        )

    def _batch_print(self):
        """一键全部打印（合并为单个PDF，保证打印顺序与表格一致）"""
        drawing_dir = self.drawing_dir.get().strip()
        if not drawing_dir:
            return

        print_folder = os.path.join(drawing_dir, DRAWING_PRINT_FOLDER)
        if not os.path.isdir(print_folder):
            messagebox.showwarning("提示", "待打印文件夹不存在")
            return

        # 从比对结果中提取有序的已匹配文件路径（与表格顺序一致）
        ordered_paths = []
        for r in self.drawing_results:
            if r.get("status") == "match" and r.get("drawing_path"):
                basename = os.path.basename(r["drawing_path"])
                copy_path = os.path.join(print_folder, basename)
                if os.path.isfile(copy_path):
                    ordered_paths.append(copy_path)

        if not ordered_paths:
            messagebox.showwarning("提示", "待打印文件夹中没有PDF文件")
            return

        self.status_text.set("正在合并图纸...")
        self.root.update()

        count, merged_path = merge_and_print(ordered_paths)

        if count == 0:
            messagebox.showerror("错误", "图纸合并或打印失败，请重试")
            self.status_text.set("打印失败")
            return

        self.status_text.set(f"已发送 {count} 个图纸到打印机（合并打印）")

        # 确认弹窗：用户确认打印成功后清理合并文件
        if merged_path:
            ok = messagebox.askyesno(
                "打印确认",
                f"已将 {count} 个图纸合并发送到打印机\n"
                f"打印顺序与表格一致\n\n"
                f"打印是否成功？\n"
                f"（确认后将自动清理临时合并文件）",
            )
            if ok:
                # 延迟清理：PDF阅读器可能仍锁定文件，轮询重试删除
                self._deferred_cleanup(merged_path)
                self.status_text.set(f"打印完成: {count} 个图纸")
            else:
                self.status_text.set(
                    f"合并文件已保留: {merged_path}"
                )

    def _deferred_cleanup(self, path, retries=10, interval=3000):
        """延迟清理临时文件（PDF阅读器可能仍锁定文件）

        每隔 interval 毫秒尝试删除一次，最多重试 retries 次。
        """
        try:
            os.remove(path)
            return  # 删除成功
        except Exception:
            if retries > 0:
                self.root.after(
                    interval,
                    lambda: self._deferred_cleanup(path, retries - 1, interval),
                )

    def _open_print_folder(self):
        """打开待打印文件夹"""
        drawing_dir = self.drawing_dir.get().strip()
        if not drawing_dir:
            messagebox.showwarning("提示", "请先选择图纸库文件夹")
            return

        print_folder = os.path.join(drawing_dir, DRAWING_PRINT_FOLDER)
        os.makedirs(print_folder, exist_ok=True)

        try:
            os.startfile(print_folder)
        except Exception:
            try:
                subprocess.Popen(["start", "", print_folder], shell=True)
            except Exception as e:
                messagebox.showerror(
                    "错误", f"无法打开文件夹:\n{e}\n\n路径: {print_folder}"
                )

    # ========== 诊断 (v1.3.0) ==========

    def _export_diagnostics(self):
        """生成诊断包 zip（当前 PDF + 解析诊断 + 环境信息 + 日志），供客户发给开发支持"""
        import diagnostics

        path = self.pdf_path.get().strip()
        if path and not os.path.isfile(path):
            path = ""
        out_dir = os.path.join(APP_DIR, "诊断包")
        self.status_text.set("正在生成诊断包...")
        self.root.update()
        try:
            zip_path = diagnostics.build_bundle(path, out_dir) if path else None
            if zip_path is None:
                # 没选 PDF 时只打包日志与环境信息
                zip_path = diagnostics.build_bundle("", out_dir)
        except Exception as e:
            get_logger().exception("诊断包生成失败")
            messagebox.showerror("错误", f"诊断包生成失败:\n{e}\n\n日志目录: {get_log_dir()}")
            return
        get_logger().info("诊断包已生成: %s", zip_path)
        self.status_text.set(f"诊断包已生成: {zip_path}")
        messagebox.showinfo(
            "诊断包已生成",
            f"已生成诊断包：\n{zip_path}\n\n请把这个 zip 文件发给开发支持。",
        )
        try:
            os.startfile(out_dir)
        except Exception:
            pass

    def report_callback_exception(self, exc, val, tb):
        """Tk 回调中未捕获的异常：写日志 + 中文弹窗（原先在无控制台模式下被静默吞掉）"""
        get_logger().error("界面操作异常", exc_info=(exc, val, tb))
        try:
            messagebox.showerror(
                "程序出错",
                f"操作时发生错误：\n{val}\n\n"
                f"请点击右上角「导出诊断包」，把生成的 zip 发给开发支持。",
            )
        except Exception:
            pass

    # ========== 通用 ==========

    def _show_about(self):
        """显示关于信息"""
        messagebox.showinfo(
            "关于",
            f"{APP_NAME}\n\n"
            f"版本: v{VERSION}\n"
            f"构建日期: {BUILD_DATE}\n\n"
            f"功能:\n"
            f"  1. 客户采购单PDF → 工厂系统Excel\n"
            f"  2. 图纸版本比对 + 一键打印\n\n"
            f"图纸命名规则: 工厂编号 客户料号-版本号.pdf\n"
            f"映射表: {MAPPING_TABLE_PATH}\n\n"
            f"如遇问题请联系开发人员并提供版本号",
        )


def main(argv=None):
    argv = sys.argv[1:] if argv is None else argv
    # v1.3.0: 带命令行参数时进入 CLI 模式（Agent / CI / 自检用，见 cli.py / docs/CLI.md）
    if argv and argv[0] in _cli_commands():
        import cli
        sys.exit(cli.main(argv))

    install_excepthook()
    get_logger().info("启动 %s v%s (%s)", APP_NAME, VERSION, APP_DIR)
    root = tk.Tk()

    # Windows高分屏DPI感知
    try:
        from ctypes import windll

        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

    # 使用系统主题
    style = ttk.Style()
    available_themes = style.theme_names()
    if "vista" in available_themes:
        style.theme_use("vista")
    elif "clam" in available_themes:
        style.theme_use("clam")

    app = OrderConverterApp(root)
    root.report_callback_exception = app.report_callback_exception
    root.mainloop()


def _cli_commands():
    import cli
    return set(cli.COMMANDS) | {"-h", "--help", "--out"}


if __name__ == "__main__":
    main()
