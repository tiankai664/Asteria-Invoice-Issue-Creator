# -*- coding: utf-8 -*-
"""
constants.py - 全局硬编码配置常量
所有固定配置直接在此文件中定义，不再使用 config.ini
仅搜索邮件的精确起止时间通过前端 GUI 写入 config.json
"""

import sys
from pathlib import Path

# ======================== 基础路径 ========================
BASE_DIR = Path(sys.executable).parent if getattr(sys, 'frozen', False) else Path(__file__).parent
SAVE_DIR = str(BASE_DIR / "invoices")          # 发票保存目录
TEMP_DIR = str(BASE_DIR / "temp")              # 临时解压目录
DB_PATH = str(BASE_DIR / "invoice_audit.db")   # SQLite 数据库路径
CONFIG_JSON_PATH = str(BASE_DIR / "config.json")  # GUI 配置文件路径
LOG_FILE = str(BASE_DIR / "程序完整日志.log")   # 日志文件路径
DUPLICATE_JSON_PATH = str(BASE_DIR / "duplicate_records.json")  # 附件去重记录

# ======================== 邮箱配置（多组，逗号分隔） ========================
# 请根据实际情况修改以下配置
EMAIL_USERS = [
     "15200806388@139.com",
    # "user2@139.com",
]
EMAIL_PWDS = [
     "d803b8c64d4614ad3b00",

    # "password2",
]
IMAP_SERVERS = [
     "imap.139.com",
    # "imap.139.com",
]
IMAP_PORTS = [
      143,
    # 993,
]

# ======================== 搜索配置 ========================
SEARCH_UNSEEN = True           # True=仅搜索未读邮件，False=搜索全部
SEARCH_LAST_HOURS = 24         # 兜底：无精确时间时按最近N小时搜索
MERCHANT_KEYWORDS = [          # 发件人关键词（空列表=不筛选发件人）
    # "发票",
    # "invoice",
]
INVOICE_KEYWORDS = [           # 附件文件名关键词（空列表=处理所有PDF/OFD）
    # "发票",
    # "invoice",
]
INCLUDE_SPAM_FOLDER = True     # True=包含垃圾邮件文件夹

# ======================== 定时配置 ========================
RUN_INTERVAL_MINUTES = 30      # 定时轮询间隔（分钟）
MAX_RETRY_TIMES = 3            # IMAP 连接最大重试次数

# ======================== 7-Zip 配置 ========================
# RAR 解压依赖 7-Zip，请填写 7z.exe 的完整路径
SEVEN_ZIP_PATH = r"C:\Program Files\7-Zip\7z.exe"
