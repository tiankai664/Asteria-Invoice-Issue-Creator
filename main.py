# -*- coding: utf-8 -*-
"""
main.py - CustomTkinter GUI 入口
邮件发票解析系统：后端自动化 + 前端 GUI

功能：
- 时间配置区：设置搜索邮件的精确起止时间
- 数据展示区：分页展示数据库中的邮件、附件、发票等表格
- 状态提示：显示当前配置、上次运行时间等
- 后台定时线程：按 RUN_INTERVAL_MINUTES 自动执行

依赖：
    pip install customtkinter openpyxl

运行：
    python main.py
"""

import json
import os
import sys
import threading
from datetime import datetime

# 确保项目根目录在 sys.path 中
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import customtkinter as ctk
from tkinter import ttk

from constants import (
    CONFIG_JSON_PATH, RUN_INTERVAL_MINUTES, BASE_DIR
)
from db_manager import DatabaseManager
from email_worker import (
    run_single_task, load_config_json, save_config_json, init_logger
)
from report_generator import generate_report


class InvoiceApp(ctk.CTk):
    """邮件发票解析系统 GUI 主窗口"""

    def __init__(self):
        super().__init__()

        # 窗口配置
        self.title("邮件发票解析系统")
        self.geometry("1100x750")
        self.minsize(900, 600)

        # 设置外观
        ctk.set_appearance_mode("System")  # 跟随系统主题
        ctk.set_default_color_theme("blue")

        # 数据库实例
        self.db = DatabaseManager()

        # 后台运行状态
        self.is_running = False
        self.last_run_time = "尚未运行"
        self.last_run_result = None
        self.auto_timer = None

        # 初始化日志
        init_logger()

        # 构建界面
        self._build_ui()

        # 加载已有配置
        self._load_config()

        # 启动后台定时线程
        self._start_auto_run()

    # ======================== UI 构建 ========================

    def _build_ui(self):
        """构建完整的 GUI 界面"""
        # 顶部标题栏
        title_frame = ctk.CTkFrame(self, fg_color="transparent")
        title_frame.pack(fill="x", padx=15, pady=(10, 5))
        ctk.CTkLabel(
            title_frame, text="📧 邮件发票解析系统",
            font=ctk.CTkFont(size=20, weight="bold")
        ).pack(side="left")

        # 状态标签
        self.status_label = ctk.CTkLabel(
            title_frame, text="● 就绪",
            font=ctk.CTkFont(size=12), text_color="green"
        )
        self.status_label.pack(side="right")

        # ---- 时间配置区 ----
 #       config_frame = ctk.CTkLabelFrame(self, text="⏰ 时间配置", padx=10, pady=10)
 # 外层 Frame
        config_frame = ctk.CTkFrame(self, corner_radius=8)
        config_frame.pack(fill="x", padx=15, pady=5)

# 标题 Label（模拟 LabelFrame 的标题）
        title_label = ctk.CTkLabel(config_frame, text="⏰ 时间配置", font=("", 14, "bold"))
        title_label.grid(row=0, column=0, columnspan=4, sticky="w", padx=10, pady=5)

   

        # 开始时间
        ctk.CTkLabel(config_frame, text="开始时间：").grid(row=0, column=0, padx=5, pady=5, sticky="e")
        self.start_time_entry = ctk.CTkEntry(
            config_frame, width=220,
            placeholder_text="YYYY-MM-DD HH:MM:SS"
        )
        self.start_time_entry.grid(row=0, column=1, padx=5, pady=5)

        # 结束时间
        ctk.CTkLabel(config_frame, text="结束时间：").grid(row=0, column=2, padx=5, pady=5, sticky="e")
        self.end_time_entry = ctk.CTkEntry(
            config_frame, width=220,
            placeholder_text="YYYY-MM-DD HH:MM:SS"
        )
        self.end_time_entry.grid(row=0, column=3, padx=5, pady=5)

        # 按钮区
        btn_frame = ctk.CTkFrame(config_frame, fg_color="transparent")
        btn_frame.grid(row=1, column=0, columnspan=4, pady=5)

        self.save_btn = ctk.CTkButton(
            btn_frame, text="💾 保存配置", width=120,
            command=self._save_config
        )
        self.save_btn.pack(side="left", padx=5)

        self.run_btn = ctk.CTkButton(
            btn_frame, text="▶ 立即执行一次", width=140,
            fg_color="#28a745", hover_color="#218838",
            command=self._run_once
        )
        self.run_btn.pack(side="left", padx=5)

        self.report_btn = ctk.CTkButton(
            btn_frame, text="📊 生成报告", width=120,
            fg_color="#17a2b8", hover_color="#138496",
            command=self._generate_report
        )
        self.report_btn.pack(side="left", padx=5)

        self.refresh_btn = ctk.CTkButton(
            btn_frame, text="🔄 刷新数据", width=120,
            command=self._refresh_all_tables
        )
        self.refresh_btn.pack(side="left", padx=5)

        # ---- 信息栏 ----
        info_frame = ctk.CTkFrame(self, fg_color="transparent")
        info_frame.pack(fill="x", padx=15, pady=2)

        self.info_label = ctk.CTkLabel(
            info_frame,
            text=f"定时间隔：{RUN_INTERVAL_MINUTES} 分钟 | 上次运行：尚未运行",
            font=ctk.CTkFont(size=11), text_color="gray"
        )
        self.info_label.pack(side="left")

        self.result_label = ctk.CTkLabel(
            info_frame,
            text="",
            font=ctk.CTkFont(size=11), text_color="gray"
        )
        self.result_label.pack(side="right")

        # ---- 数据展示区（Tabview） ----
        self.tabview = ctk.CTkTabview(self)
        self.tabview.pack(fill="both", expand=True, padx=15, pady=(5, 15))

        # 创建 4 个 Tab
        self.tab_batch = self.tabview.add("运行批次")
        self.tab_email = self.tabview.add("邮件日志")
        self.tab_attachment = self.tabview.add("附件记录")
        self.tab_invoice = self.tabview.add("发票清单")

        # 每个 Tab 内创建 Treeview 表格
        self._create_treeview(self.tab_batch, "batch")
        self._create_treeview(self.tab_email, "email")
        self._create_treeview(self.tab_attachment, "attachment")
        self._create_treeview_invoice(self.tab_invoice)

        # 初始加载数据
        self.after(100, self._refresh_all_tables)

    def _create_treeview(self, parent, table_type):
        """创建通用 Treeview 表格"""
        # 定义各表的列
        columns_map = {
            "batch": {
                "columns": ("run_id", "start_time", "end_time", "fetched_emails",
                           "total_attachments", "parsed_invoices", "new_invoices",
                           "duplicate_count", "error_count", "status"),
                "headers": ("批次ID", "开始时间", "结束时间", "检索邮件",
                           "附件总数", "解析发票", "新增发票",
                           "重复发票", "异常附件", "状态"),
                "widths": (60, 150, 150, 70, 70, 70, 70, 70, 70, 70),
            },
            "email": {
                "columns": ("id", "email_uid", "folder", "sender", "subject",
                           "received_date", "attachment_count", "processed_time", "status"),
                "headers": ("ID", "邮件UID", "文件夹", "发件人", "主题",
                           "接收日期", "附件数", "处理时间", "状态"),
                "widths": (40, 80, 80, 150, 200, 140, 50, 140, 60),
            },
            "attachment": {
                "columns": ("id", "email_uid", "folder", "filename", "file_md5",
                           "file_size", "is_parsed", "invoice_hash", "parse_error", "created_time"),
                "headers": ("ID", "邮件UID", "文件夹", "文件名", "文件MD5",
                           "文件大小", "已解析", "发票哈希", "解析错误", "创建时间"),
                "widths": (40, 80, 80, 150, 200, 70, 50, 200, 200, 140),
            },
        }

        cfg = columns_map.get(table_type, {})

        # Treeview 容器
        tree_frame = ctk.CTkFrame(parent, fg_color="transparent")
        tree_frame.pack(fill="both", expand=True, padx=5, pady=5)

        # 滚动条
        scrollbar_y = ttk.Scrollbar(tree_frame, orient="vertical")
        scrollbar_x = ttk.Scrollbar(tree_frame, orient="horizontal")

        tree = ttk.Treeview(
            tree_frame,
            columns=cfg.get("columns", ()),
            show="headings",
            yscrollcommand=scrollbar_y.set,
            xscrollcommand=scrollbar_x.set,
            height=15
        )

        scrollbar_y.config(command=tree.yview)
        scrollbar_x.config(command=tree.xview)

        # 设置列标题和宽度
        headers = cfg.get("headers", ())
        widths = cfg.get("widths", ())
        for col, header in zip(cfg.get("columns", ()), headers):
            tree.heading(col, text=header)
            idx = list(cfg.get("columns", ())).index(col)
            width = widths[idx] if idx < len(widths) else 100
            tree.column(col, width=width, minwidth=50)

        # 布局
        tree.grid(row=0, column=0, sticky="nsew")
        scrollbar_y.grid(row=0, column=1, sticky="ns")
        scrollbar_x.grid(row=1, column=0, sticky="ew")
        tree_frame.grid_rowconfigure(0, weight=1)
        tree_frame.grid_columnconfigure(0, weight=1)

        # 保存引用
        if table_type == "batch":
            self.tree_batch = tree
        elif table_type == "email":
            self.tree_email = tree
        elif table_type == "attachment":
            self.tree_attachment = tree

    def _create_treeview_invoice(self, parent):
        """创建发票清单表格（带筛选功能）"""
        # 筛选栏
        filter_frame = ctk.CTkFrame(parent, fg_color="transparent")
        filter_frame.pack(fill="x", padx=5, pady=(5, 0))

        ctk.CTkLabel(filter_frame, text="筛选：").pack(side="left", padx=5)
        self.invoice_filter_var = ctk.StringVar(value="all")
        filter_options = [("全部", "all"), ("新增", "new"), ("重复", "duplicate")]
        for text, value in filter_options:
            ctk.CTkRadioButton(
                filter_frame, text=text, variable=self.invoice_filter_var,
                value=value, command=self._refresh_invoice_table
            ).pack(side="left", padx=5)

        # Treeview
        tree_frame = ctk.CTkFrame(parent, fg_color="transparent")
        tree_frame.pack(fill="both", expand=True, padx=5, pady=5)

        scrollbar_y = ttk.Scrollbar(tree_frame, orient="vertical")
        scrollbar_x = ttk.Scrollbar(tree_frame, orient="horizontal")

          # 新列定义：去掉 invoice_code，增加 record_type 和 original_invoice_id
        columns = ("id", "invoice_number", "invoice_date", "total_amount",
               "seller_name", "buyer_name", "source_email_uid",
               "record_type", "original_invoice_id", "created_time")
        # columns = ("id", "invoice_code", "invoice_number", "invoice_date",
        #            "total_amount", "seller_name", "buyer_name", "confidence",
        #            "source_email_uid", "is_duplicate", "created_time")
        headers = ("ID", "发票号码", "开票日期", "价税合计",
                 "销售方", "购买方", "来源邮件",
                    "记录类型", "关联原始ID", "创建时间")
        # widths = (40, 100, 100, 100, 80, 120, 120, 60, 80, 60, 140)
        widths = (50, 120, 100, 100, 150, 150, 80, 80, 100, 140)

        self.tree_invoice = ttk.Treeview(
            tree_frame,
            columns=columns,
            show="headings",
            yscrollcommand=scrollbar_y.set,
            xscrollcommand=scrollbar_x.set,
            height=15
        )

        scrollbar_y.config(command=self.tree_invoice.yview)
        scrollbar_x.config(command=self.tree_invoice.xview)

        for col, header in zip(columns, headers):
            self.tree_invoice.heading(col, text=header)
            idx = list(columns).index(col)
            self.tree_invoice.column(col, width=widths[idx], minwidth=50)

        self.tree_invoice.grid(row=0, column=0, sticky="nsew")
        scrollbar_y.grid(row=0, column=1, sticky="ns")
        scrollbar_x.grid(row=1, column=0, sticky="ew")
        tree_frame.grid_rowconfigure(0, weight=1)
        tree_frame.grid_columnconfigure(0, weight=1)
    

    # ======================== 数据刷新 ========================

    def _refresh_all_tables(self):
        """刷新所有表格数据"""
        self._refresh_batch_table()
        self._refresh_email_table()
        self._refresh_attachment_table()
        self._refresh_invoice_table()
        self._update_info_bar()

    def _clear_treeview(self, tree):
        """清空 Treeview"""
        for item in tree.get_children():
            tree.delete(item)

    def _refresh_batch_table(self):
        """刷新运行批次表"""
        self._clear_treeview(self.tree_batch)
        data = self.db.query_all('batch_run', limit=200)
        for row in data:
            self.tree_batch.insert("", "end", values=(
                row.get('run_id', ''),
                row.get('start_time', ''),
                row.get('end_time', ''),
                row.get('fetched_emails', 0),
                row.get('total_attachments', 0),
                row.get('parsed_invoices', 0),
                row.get('new_invoices', 0),
                row.get('duplicate_count', 0),
                row.get('error_attachment_count', 0),
                row.get('status', ''),
            ))

    def _refresh_email_table(self):
        """刷新邮件日志表"""
        self._clear_treeview(self.tree_email)
        data = self.db.query_all('email_log', limit=500)
        for row in data:
            self.tree_email.insert("", "end", values=(
                row.get('id', ''),
                row.get('email_uid', ''),
                row.get('folder', ''),
                row.get('sender', ''),
                row.get('subject', ''),
                row.get('received_date', ''),
                row.get('attachment_count', 0),
                row.get('processed_time', ''),
                row.get('status', ''),
            ))

    def _refresh_attachment_table(self):
        """刷新附件记录表"""
        self._clear_treeview(self.tree_attachment)
        data = self.db.query_all('attachment_log', limit=500)
        for row in data:
            self.tree_attachment.insert("", "end", values=(
                row.get('id', ''),
                row.get('email_uid', ''),
                row.get('folder', ''),
                row.get('filename', ''),
                row.get('file_md5', ''),
                row.get('file_size', 0),
                "是" if row.get('is_parsed') else "否",
                row.get('invoice_hash', ''),
                row.get('parse_error', ''),
                row.get('created_time', ''),
            ))

    def _refresh_invoice_table(self):
        """刷新发票清单表（支持新增、重复、全部视图）"""
        self._clear_treeview(self.tree_invoice)
        filter_type = self.invoice_filter_var.get()
        # data = self.db.query_invoices(filter_type, limit=500)

        if filter_type == 'duplicate':
            data = self.db.query_duplicate_invoices(limit=500)
            for row in data:
              # 加下面这行打印
 #            print("DEBUG 重复行数据:", dict(row))
             self.tree_invoice.insert("", "end", values=(
                row.get('dup_id', ''),
                row.get('invoice_number', ''),
                row.get('invoice_date', ''),
                row.get('total_amount', 0),
                row.get('seller_name', ''),
                row.get('buyer_name', ''),
                row.get('source_email_uid', ''),
                "重复",
                row.get('original_invoice_id', ''),
                row.get('dup_created_time', ''),
            ))
        elif filter_type == 'new':
            data = self.db.query_invoices(filter_type='new', limit=500)
            for row in data:
              self.tree_invoice.insert("", "end", values=(
                row.get('id', ''),
                row.get('invoice_number', ''),
                row.get('invoice_date', ''),
                row.get('total_amount', 0),
                row.get('seller_name', ''),
                row.get('buyer_name', ''),
                row.get('source_email_uid', ''),
                "原始",
                "",  # 新发票无关联ID
                row.get('created_time', ''),
            ))
        else:  # all
            data = self.db.query_all_invoices_with_duplicates(limit=1000)
            for row in data:
             print("全部视图行数据:", dict(row))  # 👈 加这行
             self.tree_invoice.insert("", "end", values=(
                row.get('id', ''),
                row.get('invoice_number', ''),
                row.get('invoice_date', ''),
                row.get('total_amount', 0),
                row.get('seller_name', ''),
                row.get('buyer_name', ''),
                row.get('source_email_uid', ''),
                row.get('record_type', ''),
                row.get('original_invoice_id', '') or '',
                row.get('created_time', ''),
            ))


    def _update_info_bar(self):
        """更新底部信息栏"""
        latest = self.db.get_latest_batch()
        if latest:
            self.last_run_time = latest.get('end_time', latest.get('start_time', '未知'))
            self.info_label.configure(
                text=f"定时间隔：{RUN_INTERVAL_MINUTES} 分钟 | "
                     f"上次运行：{self.last_run_time}"
            )
            self.result_label.configure(
                text=f"邮件 {latest.get('fetched_emails', 0)} | "
                     f"附件 {latest.get('total_attachments', 0)} | "
                     f"发票 {latest.get('parsed_invoices', 0)}"
            )

    # ======================== 配置管理 ========================

    def _load_config(self):
        """从 config.json 加载时间配置"""
        config = load_config_json()
        start = config.get("search_time_start", "")
        end = config.get("search_time_end", "")
        if start:
            self.start_time_entry.insert(0, start)
        if end:
            self.end_time_entry.insert(0, end)

    def _save_config(self):
        """保存时间配置到 config.json"""
        start = self.start_time_entry.get().strip()
        end = self.end_time_entry.get().strip()
        save_config_json(start, end)
        print(f"✅ 配置已保存：{start} ~ {end}")
        self.status_label.configure(text="● 配置已保存", text_color="#17a2b8")
        self.after(3000, lambda: self.status_label.configure(
            text="● 就绪", text_color="green"
        ))

    # ======================== 任务执行 ========================

    def _run_once(self):
        """立即执行一次抓取任务"""
        if self.is_running:
            self.status_label.configure(text="● 任务执行中...", text_color="orange")
            return

        # 先保存配置
        self._save_config()

        # 在后台线程执行
        self.is_running = True
        self.run_btn.configure(state="disabled", text="⏳ 执行中...")
        self.status_label.configure(text="● 正在执行任务...", text_color="orange")

    #    thread = threading.Thread(target=self._run_task_thread, daemon=True)
    #    thread.start()
        self._run_task_thread()

    def _run_task_thread(self):
        """后台执行任务线程"""
        try:
            result = run_single_task(db=self.db)
            self.last_run_result = result

            # 生成报告
            report_path = generate_report(db=self.db)

            # 更新 UI（必须在主线程）
            self.after(0, self._on_task_complete, result, report_path)
        except Exception as e:
            print(f"❌ 任务执行异常：{e}")
            self.after(0, self._on_task_error, str(e))

    def _on_task_complete(self, result, report_path):
        """任务完成回调"""
        self.is_running = False
        self.run_btn.configure(state="normal", text="▶ 立即执行一次")

        msg = (f"✅ 任务完成 | 邮件 {result.get('fetched_emails', 0)} | "
               f"附件 {result.get('total_attachments', 0)} | "
               f"发票 {result.get('parsed_invoices', 0)}")
        if report_path:
            msg += f" | 报告已生成"

        self.status_label.configure(text="● 任务完成", text_color="green")
        self.result_label.configure(text=msg)

        # 刷新表格
        self._refresh_all_tables()

    def _on_task_error(self, error_msg):
        """任务出错回调"""
        self.is_running = False
        self.run_btn.configure(state="normal", text="▶ 立即执行一次")
        self.status_label.configure(text="● 任务失败", text_color="red")
        self.result_label.configure(text=f"❌ {error_msg}")

    def _generate_report(self):
        """手动生成报告"""
        self.status_label.configure(text="● 正在生成报告...", text_color="orange")
        thread = threading.Thread(target=self._report_thread, daemon=True)
        thread.start()

    def _report_thread(self):
        """后台生成报告线程"""
        try:
            report_path = generate_report(db=self.db)
            if report_path:
                self.after(0, lambda: self.status_label.configure(
                    text=f"● 报告已生成", text_color="green"
                ))
            else:
                self.after(0, lambda: self.status_label.configure(
                    text="● 报告生成失败", text_color="red"
                ))
        except Exception as e:
            self.after(0, lambda: self.status_label.configure(
                text=f"● 报告生成失败: {e}", text_color="red"
            ))

    # ======================== 定时自动运行 ========================

    def _start_auto_run(self):
        """启动后台定时自动运行"""
        interval_ms = RUN_INTERVAL_MINUTES * 60 * 1000
        self.auto_timer = self.after(interval_ms, self._auto_run_tick)
        print(f"⏰ 定时任务已启动，间隔 {RUN_INTERVAL_MINUTES} 分钟")

    def _auto_run_tick(self):
        """定时触发"""
        if not self.is_running:
            print(f"⏰ 定时任务触发：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
            self._run_once()

        # 重新设置定时器
        interval_ms = RUN_INTERVAL_MINUTES * 60 * 1000
        self.auto_timer = self.after(interval_ms, self._auto_run_tick)

    def destroy(self):
        """窗口关闭时的清理"""
        try:
            self.db.close()
        except Exception:
            pass
        super().destroy()


# ======================== 程序入口 ========================
if __name__ == "__main__":
    app = InvoiceApp()
    app.mainloop()
