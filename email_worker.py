# -*- coding: utf-8 -*-
"""
email_worker.py - 邮件处理后端模块
重构自原脚本，保留所有核心能力，新增 SQLite 全链路审计 + 票面去重

核心能力：
- 多邮箱 IMAP 连接（收件箱 + 垃圾文件夹）
- 按发件人、未读状态、时间范围筛选邮件
- ZIP/RAR 解压、PDF/OFD 发票提取
- 附件 MD5 去重 + 邮件 UID 去重
- 票面信息去重（基于发票代码/号码）
- SQLite 全链路记录
"""

import base64
import ctypes
import email
import hashlib
import imaplib
import json
import os
import shutil
import subprocess
import sys
import threading
import time
import zipfile
from datetime import datetime, timedelta
from email.header import decode_header
from pathlib import Path
import re   # 用于金额字符串清洗
from constants import *
from db_manager import DatabaseManager
from invoice_parser import batch_extract_invoices, compute_invoice_hash


# ======================== 全局变量 ========================
log_enabled = True  # True=记录日志，False=暂停日志
downloaded_count = 0
processed_email_ids = []


# ======================== 日志系统（保留原逻辑） ========================
class SmartLogger:
    """安全日志输出（不卡顿 + 可开关）"""

    def __init__(self, log_path):
        self.terminal = sys.stdout
        self.log_file = open(log_path, "a", encoding="utf-8", buffering=1)

    def write(self, msg):
        self.terminal.write(msg)
        if log_enabled and msg.strip() != "":
            self.log_file.write(msg)
            if not msg.endswith("\n"):
                self.log_file.write("\n")
            self.log_file.flush()

    def flush(self):
        pass


def esc_listener():
    """监听 ESC 键：暂停/恢复日志"""
    global log_enabled
    while True:
        if ctypes.windll.user32.GetAsyncKeyState(27) & 0x8000:
            log_enabled = not log_enabled
            status = "已暂停" if not log_enabled else "已恢复"
            print(f"\n【系统】日志记录{status}，邮件抓取任务继续运行...")
            time.sleep(1)
        time.sleep(0.1)


def init_logger():
    """初始化日志系统"""
    global log_enabled
    sys.stdout = SmartLogger(LOG_FILE)
    threading.Thread(target=esc_listener, daemon=True).start()
    print("【启动完成】日志运行中 | ESC=暂停/恢复日志")


# ======================== 配置管理 ========================

def load_config_json():
    """从 config.json 读取 GUI 配置的时间范围"""
    default = {"search_time_start": "", "search_time_end": ""}
    if not os.path.exists(CONFIG_JSON_PATH):
        return default
    try:
        with open(CONFIG_JSON_PATH, 'r', encoding='utf-8') as f:
            data = json.load(f)
        return {
            "search_time_start": data.get("search_time_start", ""),
            "search_time_end": data.get("search_time_end", ""),
        }
    except Exception:
        return default


def save_config_json(start_time, end_time):
    """保存时间配置到 config.json"""
    config = {
        "search_time_start": start_time,
        "search_time_end": end_time,
    }
    with open(CONFIG_JSON_PATH, 'w', encoding='utf-8') as f:
        json.dump(config, f, ensure_ascii=False, indent=2)


# ======================== 去重记录管理 ========================

def load_duplicate_records():
    """加载附件 MD5 去重记录"""
    default_records = {
        "processed_email_ids": [],
        "attachment_md5": {}
    }
    if not os.path.exists(DUPLICATE_JSON_PATH):
        return default_records
    try:
        with open(DUPLICATE_JSON_PATH, 'r', encoding='utf-8') as f:
            content = f.read().strip()
            if not content:
                return default_records
            data = json.loads(content)
            for key in default_records:
                if key not in data:
                    data[key] = default_records[key]
            return data
    except (json.JSONDecodeError, Exception):
        return default_records


def save_duplicate_records(records):
    """保存去重记录"""
    with open(DUPLICATE_JSON_PATH, 'w', encoding='utf-8') as f:
        json.dump(records, f, ensure_ascii=False, indent=2)


# ======================== 工具函数 ========================

def imap_utf7_encode(s):
    """IMAP UTF-7 编码（兼容中文文件夹名称）"""
    if not s:
        return s
    b64 = base64.b64encode(s.encode('utf-16be')).decode('ascii').replace('/', ',').rstrip('=')
    return f'&{b64}-'


SPAM_FOLDER = imap_utf7_encode("垃圾邮件")


def calculate_file_md5(file_data):
    """计算文件二进制数据的 MD5"""
    return hashlib.md5(file_data).hexdigest()


def decode_str(s):
    """解码邮件标题/文件名的编码"""
    try:
        decoded, encoding = decode_header(s)[0]
        if isinstance(decoded, bytes):
            return decoded.decode(encoding or "utf-8")
        return decoded
    except Exception:
        return s


def init_dir():
    """初始化保存目录和临时目录"""
    if not os.path.exists(SAVE_DIR):
        os.makedirs(SAVE_DIR)
        print(f"✅ 已创建保存目录：{SAVE_DIR}")
    if not os.path.exists(TEMP_DIR):
        os.makedirs(TEMP_DIR)


def safe_save_file(file_data, save_dir, original_filename):
    """保存文件（同名则跳过）"""
    if not os.path.exists(save_dir):
        os.makedirs(save_dir)
    file_path = os.path.join(save_dir, original_filename)
    if os.path.exists(file_path):
        print(f"ℹ️ 文件已存在，跳过保存：{original_filename}")
        return None
    with open(file_path, 'wb') as f:
        f.write(file_data)
    print(f"✅ 初次保存文件：{original_filename}")
    return file_path


# ======================== 压缩包处理 ========================

def is_zip_file(filename):
    return filename.lower().endswith(".zip")


def is_rar_file(filename):
    return filename.lower().endswith(".rar")


def extract_invoice_from_zip(zip_path, save_dir):
    """解压 ZIP 文件，提取 PDF/OFD 发票"""
    extracted_invoices = []
    try:
        with zipfile.ZipFile(zip_path, 'r') as zf:
            for file_info in zf.infolist():
                if file_info.is_dir():
                    continue
                filename = file_info.filename
                is_target_file = False
                is_pdf_ofd = filename.lower().endswith((".pdf", ".ofd"))
                if not INVOICE_KEYWORDS:
                    if is_pdf_ofd:
                        is_target_file = True
                else:
                    if (any(keyword in filename for keyword in INVOICE_KEYWORDS) and is_pdf_ofd):
                        is_target_file = True
                if is_target_file:
                    file_data = zf.read(file_info)
                    final_path = safe_save_file(file_data, save_dir, os.path.basename(filename))
                    if final_path:
                        extracted_invoices.append(final_path)
                        print(f"✅ 从zip提取文件：{os.path.basename(final_path)}")
                    else:
                        print(f"ℹ️ 文件已存在，跳过：{filename}")
        os.remove(zip_path)
        print(f"🗑️ 已删除压缩包：{os.path.basename(zip_path)}")
    except Exception as e:
        print(f"❌ zip解压失败：{e}")
    return extracted_invoices


def extract_invoice_from_rar(rar_path, save_dir):
    """用 7-Zip 解压 RAR 文件，提取 PDF/OFD 发票"""
    extracted_invoices = []
    temp_unzip_dir = os.path.join(TEMP_DIR, f"rar_temp_{int(time.time())}")
    try:
        os.makedirs(temp_unzip_dir, exist_ok=True)
        cmd = [SEVEN_ZIP_PATH, "x", rar_path, f"-o{temp_unzip_dir}", "-y"]
        # ✅ 使用 errors='replace' 避免 UnicodeDecodeError
        result = subprocess.run(cmd, capture_output=True, text=True,
                                encoding='utf-8', errors='replace')
        if result.returncode == 0:
            print(f"✅ 成功解压rar文件：{os.path.basename(rar_path)}")
            for root, dirs, files in os.walk(temp_unzip_dir):
                for filename in files:
                    is_target_file = False
                    is_pdf_ofd = filename.lower().endswith((".pdf", ".ofd"))
                    if not INVOICE_KEYWORDS:
                        if is_pdf_ofd:
                            is_target_file = True
                    else:
                        if (any(keyword in filename for keyword in INVOICE_KEYWORDS) and is_pdf_ofd):
                            is_target_file = True
                    if is_target_file:
                        temp_file_path = os.path.join(root, filename)
                        with open(temp_file_path, 'rb') as f:
                            file_data = f.read()
                        final_path = safe_save_file(file_data, save_dir, filename)
                        # ✅ 只在成功保存时才加入列表，并安全打印
                        if final_path:
                            extracted_invoices.append(final_path)
                            print(f"✅ 从rar提取文件：{os.path.basename(final_path)}")
                        else:
                            print(f"ℹ️ 文件已存在，跳过：{filename}")
            os.remove(rar_path)
            print(f"🗑️ 已删除rar压缩包：{os.path.basename(rar_path)}")
        else:
            print(f"❌ rar解压失败：{result.stderr}")
    except Exception as e:
        print(f"❌ rar解压异常：{e}")
    finally:
        if os.path.exists(temp_unzip_dir):
            shutil.rmtree(temp_unzip_dir)
    return extracted_invoices


# ======================== IMAP 连接 ========================

def connect_email(email_user, email_pwd, imap_server, imap_port):
    """连接邮箱 IMAP 服务器（带重试）"""
    retry_times = 0
    while retry_times < MAX_RETRY_TIMES:
        try:
            if imap_port == 993:
                mail = imaplib.IMAP4_SSL(imap_server, imap_port)
            else:
                mail = imaplib.IMAP4(imap_server, imap_port)
            mail.login(email_user, email_pwd)
            print(f"✅ {datetime.now()} 成功登录邮箱：{email_user}")
            return mail
        except imaplib.IMAP4.error as e:
            retry_times += 1
            print(f"❌ {email_user} 登录失败（第{retry_times}次重试）：{e}")
            time.sleep(2)
        except Exception as e:
            retry_times += 1
            print(f"❌ {email_user} 连接失败（第{retry_times}次重试）：{e}")
            time.sleep(2)
    print(f"❌ {email_user} 多次重试仍无法连接，跳过该邮箱")
    return None


# ======================== 邮件搜索 ========================

# ========== 新增 ==========
# 原逻辑：无秒级时间筛选函数
# 新逻辑：新增函数校验邮件INTERNALDATE是否在精确时间范围内
def is_email_in_time_range(mail, email_id, start_time, end_time):
    """
    校验邮件的精确时间是否在[start_time, end_time]范围内（秒级）
    修复：decode报错、时区东八区、时间匹配问题
    """
    try:
        # ------------- 修复 1：永远不调用 decode()！-------------
        eid = str(email_id)

        status, data = mail.fetch(email_id, "(INTERNALDATE)")
        if status != "OK" or not data or len(data) < 1 or len(data[0]) < 2:
            return False

        raw_date = data[0][1].decode().strip()
        date_str = raw_date.split(' +')[0].strip()
        email_time = datetime.strptime(date_str, "%d-%b-%Y %H:%M:%S")

        # ========================
        # 🔥 必须 +8 小时 → 东八区北京时间
        # ========================
        email_time = email_time + timedelta(hours=8)

        print(f"✅ 邮件ID {eid} | 北京时间: {email_time} | 筛选范围: {start_time} ~ {end_time}")
        
        return start_time <= email_time <= end_time

    except Exception as e:
        # ========================
        # 🔥 修复 decode 报错
        # ========================
 #       print(f"⚠️ 解析邮件 {email_id} 时间失败：{e}")
        return False


def get_search_criteria(start_time_str, end_time_str):
    """构建 IMAP 邮件搜索条件"""
    criteria_list = []

    if start_time_str and end_time_str:
        try:
            if len(start_time_str) == 10:
                start_time_str += " 00:00:00"
            if len(end_time_str) == 10:
                end_time_str += " 23:59:59"
            start_time = datetime.strptime(start_time_str, "%Y-%m-%d %H:%M:%S")
            end_time = datetime.strptime(end_time_str, "%Y-%m-%d %H:%M:%S")
            end_time = end_time + timedelta(days=1)  # 结束日期自动+1天
            criteria_list.append(f'SINCE "{start_time.strftime("%d-%b-%Y")}"')
            criteria_list.append(f'BEFORE "{end_time.strftime("%d-%b-%Y")}"')
            print(f"📌 时间粗筛条件：{start_time.date()} 至 {end_time.date()}")
        except Exception as e:
            print(f"⚠️ 自定义时间解析失败：{e}，将使用最近小时检索")
            start_time_str = end_time_str = ""
    else:
        if SEARCH_LAST_HOURS > 0:
            past_time = datetime.now() - timedelta(hours=SEARCH_LAST_HOURS)
            imap_date = past_time.strftime("%d-%b-%Y")
            criteria_list.append(f'SINCE "{imap_date}"')

    if SEARCH_UNSEEN:
        criteria_list.append("UNSEEN")

    return f'({" ".join(criteria_list)})' if criteria_list else "ALL"


def search_new_emails(mail, include_spam, start_time_str, end_time_str):
    """搜索符合条件的新邮件（粗筛 + 秒级精筛）"""
    try:
        target_start = None
        target_end = None
        if start_time_str and end_time_str:
            try:
                if len(start_time_str) == 10:
                    start_time_str += " 00:00:00"
                if len(end_time_str) == 10:
                    end_time_str += " 23:59:59"
                target_start = datetime.strptime(start_time_str, "%Y-%m-%d %H:%M:%S")
                target_end = datetime.strptime(end_time_str, "%Y-%m-%d %H:%M:%S")
            except Exception:
                target_start = None
                target_end = None

        folders = ["INBOX"]
        if include_spam:
            folders.append(SPAM_FOLDER)

        email_task_list = []
        for folder in folders:
            try:
                mail.select(folder, readonly=True)
                search_criteria = get_search_criteria(start_time_str, end_time_str)
                print(f"\n🔍 {datetime.now()} 检索文件夹 {folder}，条件：{search_criteria}")
                status, data = mail.search(None, search_criteria)
                if status == "OK" and data[0]:
                    email_ids = data[0].split()
                    print(f"🔍 文件夹 {folder} 粗筛到 {len(email_ids)} 封邮件")

                    # filtered_ids = []
                    # if target_start and target_end:
                    #     for eid in email_ids:
                    #         if is_email_in_time_range(mail, eid, target_start, target_end):
                    #             filtered_ids.append(eid)
                    # else:
                    #     filtered_ids = email_ids

                    for eid in email_ids:
                         email_task_list.append({
                             "email_id": eid,
                             "folder": folder
                         })
                    print(f"✅ 文件夹 {folder} 待处理 {len(email_ids)} 封邮件")
            except Exception as e:
                print(f"⚠️ 文件夹 {folder} 异常：{e}")

        print(f"📝 总待处理邮件：{len(email_task_list)} 封")
        return email_task_list
    except Exception as e:
        print(f"❌ 搜索异常：{e}")
        return []


def mark_email_as_read(mail, email_id):
    """标记邮件为已读"""
    try:
        mail.store(email_id, '+FLAGS', '\\Seen')
        processed_email_ids.append(email_id.decode())
        print(f"   ✅ 邮件 {email_id.decode()} 已标记为已读")
    except Exception as e:
        print(f"⚠️ 标记已读失败：{e}")


# ======================== 核心：邮件附件解析（全链路审计） ========================

def parse_email_attachments(mail, email_id, username, folder_name, db):
    """
    解析单封邮件，下载发票附件，并记录到 SQLite

    全链路记录：
    1. 附件 → attachment_log
    2. 发票解析 → invoices（票面去重）
    3. 邮件 → email_log
    """
    global downloaded_count

    # 加载去重记录
    duplicate_records = load_duplicate_records()
    if "processed_email_ids" not in duplicate_records:
        duplicate_records["processed_email_ids"] = []
    if "attachment_md5" not in duplicate_records:
        duplicate_records["attachment_md5"] = {}

    # 生成唯一邮件标记
    email_id_str = email_id.decode()
    unique_email_key = f"{username}|{folder_name}|{email_id_str}"

    # 检查是否已处理
    if unique_email_key in duplicate_records["processed_email_ids"]:
        print(f"[去重] 邮件 {unique_email_key} 已处理，跳过")
        return 0, 0, 0  # attachments_count, invoices_count, errors_count

    try:
        status, data = mail.fetch(email_id, "(RFC822)")
        if status != "OK" or not data or not data[0]:
            print(f"❌ 无法获取邮件 {email_id_str} 内容，跳过")
            return 0, 0, 0

        raw_email = data[0][1]
        if not raw_email:
            print(f"❌ 邮件 {unique_email_key} 无正文，跳过")
            return 0, 0, 0

        msg = email.message_from_bytes(raw_email)
        email_subject = decode_str(msg["Subject"])
        email_sender = decode_str(msg["From"])

        # 发件人筛选
        if MERCHANT_KEYWORDS and not any(keyword in email_sender for keyword in MERCHANT_KEYWORDS):
            print(f"ℹ️ 发件人不符合筛选条件，跳过邮件：{email_subject}")
            duplicate_records["processed_email_ids"].append(unique_email_key)
            save_duplicate_records(duplicate_records)
            return 0, 0, 0

        print(f"\n📧 处理邮件：标题={email_subject} | 发件人={email_sender}")

        attachments = []
        total_invoices = 0
        total_errors = 0

        # 遍历所有附件
        for part in msg.walk():
            if part.get_content_maintype() == 'multipart' or part.get('Content-Disposition') is None:
                continue
            filename = part.get_filename()
            if not filename:
                continue
            filename = decode_str(filename)
            print(f"🔍 发现附件：{filename}")

            file_data = part.get_payload(decode=True)
            if not file_data:
                print(f"ℹ️ 附件内容为空，跳过：{filename}")
                continue

            # 处理 ZIP 压缩包
            if is_zip_file(filename):
                print(f"📦 检测到zip压缩包，开始解压...")
                temp_zip_path = os.path.join(TEMP_DIR, filename)
                with open(temp_zip_path, 'wb') as f:
                    f.write(file_data)
                invoices_files = extract_invoice_from_zip(temp_zip_path, SAVE_DIR)
                # 对解压出的文件进行全链路审计和发票解析
                for inv_file in invoices_files:
                    if inv_file is None:
                        continue
                    attachments.append(inv_file)
                    downloaded_count += 1
                    # 记录附件日志
                    try:
                        with open(inv_file, 'rb') as f:
                            inv_data = f.read()
                        inv_md5 = calculate_file_md5(inv_data)
                        att_id = db.insert_attachment_log(
                            email_uid=email_id_str,
                            folder=folder_name,
                            filename=os.path.basename(inv_file),
                            file_md5=inv_md5,
                            file_size=len(inv_data)
                        )
                        # 发票解析 + 票面去重
                        if att_id:
                            try:
                                invoice_list = batch_extract_invoices(inv_file)
                                if invoice_list:
                                    invoice_info = invoice_list[0]   # 单文件解析时取第一个
                                    # ====== 金额清洗 ======
                                    amount_str = invoice_info.get('价税合计', '0')
                                    amount_clean = re.sub(r'[^\d.]', '', amount_str)
                                    try:
                                        total_amount = float(amount_clean)
                                    except:
                                        total_amount = 0.0
                                    # ======================
                                    invoice_hash = compute_invoice_hash(invoice_info)
                               
                                    if invoice_hash:
                                        existing_id = db.find_invoice_by_hash(invoice_hash)
#                                         if existing_id:
#                                             db.insert_duplicate_invoice(
#  #                                               invoice_code=invoice_info.get('invoice_code', ''),
#                                                 invoice_number=invoice_info.get('发票号码', ''),
#                                                 invoice_date=invoice_info.get('开票日期', ''),
#                                                 total_amount=total_amount,
#                                                 seller_name=invoice_info.get('销售方名称', ''),
#                                                 buyer_name=invoice_info.get('购买方名称', ''),
#                                                 invoice_hash=invoice_hash,
#                                                 confidence=invoice_info.get('confidence', 0),
#                                                 source_email_uid=email_id_str,
#                                                 source_attachment_id=att_id,
#                                                 duplicate_of_id=existing_id
#                                             )
#                                             db.update_attachment_parsed(att_id, invoice_hash, 1)
#                                             print(f"🔄 [ZIP] 票面去重：发票 {invoice_info.get('发票号码')} 已存在")
#                                             total_invoices += 1
                                        if existing_id:
                                            db.insert_duplicate_record(
                                            original_invoice_id=existing_id,
                                            invoice_hash=invoice_hash,
                                            source_email_uid=email_id_str,
                                            # invoice_number=invoice_info.get('发票号码', ''),
                                            # invoice_date=invoice_info.get('开票日期', ''),                                          
                                            # total_amount=total_amount,
                                            source_attachment_id=att_id
                                          )
                                            print("DEBUG: 准备写入重复记录，original_invoice_id =", existing_id)
                                            db.update_attachment_parsed(att_id, invoice_hash, 1)
                                            print(f"🔄 [ZIP] 票面去重：发票  {invoice_info.get('发票号码')} 已存在 (ID={existing_id})，已记录重复")
                                            total_invoices += 1   # 如果你想统计重复也算一次处理
                                        else:
                                            db.insert_invoice(
 #                                               invoice_code=invoice_info.get('invoice_code', ''),
                                                invoice_number=invoice_info.get('发票号码', ''),
                                                invoice_date=invoice_info.get('开票日期', ''),
                                                total_amount=total_amount,
                                                seller_name=invoice_info.get('销售方名称', ''),
                                                buyer_name=invoice_info.get('购买方名称', ''),
                                                invoice_hash=invoice_hash,
                                                confidence=invoice_info.get('confidence', 0),
                                                source_email_uid=email_id_str,
                                                source_attachment_id=att_id
                                            )
                                            db.update_attachment_parsed(att_id, invoice_hash, 1)
                                            print(f"🆕 [ZIP] 新发票：{invoice_info.get('发票号码')}")
                                            total_invoices += 1
                                else:
                                    error_msg = "解析结果为空"  # ✅ 修正：不引用 invoice_info
                                    db.update_attachment_parsed(att_id, None, 0, error_msg)
                                    total_errors += 1
                            except Exception as parse_err:
                                db.update_attachment_parsed(att_id, None, 0, str(parse_err))
                                total_errors += 1
                    except Exception as e:
                        print(f"⚠️ [ZIP] 附件审计异常：{e}")

            # 处理 RAR 压缩包
            elif is_rar_file(filename):
                print(f"📦 检测到rar压缩包，开始解压...")
                temp_rar_path = os.path.join(TEMP_DIR, filename)
                with open(temp_rar_path, 'wb') as f:
                    f.write(file_data)
                invoices_files = extract_invoice_from_rar(temp_rar_path, SAVE_DIR)
                # 对解压出的文件进行全链路审计和发票解析
                for inv_file in invoices_files:
                    if inv_file is None:
                        continue
                    attachments.append(inv_file)
                    downloaded_count += 1
                    try:
                        with open(inv_file, 'rb') as f:
                            inv_data = f.read()
                        inv_md5 = calculate_file_md5(inv_data)
                        att_id = db.insert_attachment_log(
                            email_uid=email_id_str,
                            folder=folder_name,
                            filename=os.path.basename(inv_file),
                            file_md5=inv_md5,
                            file_size=len(inv_data)
                        )
                        if att_id:
                            try:
                                invoice_list = batch_extract_invoices(inv_file)
                                if invoice_list :
                                    invoice_info = invoice_list[0]
                                    # ====== 新增：金额清洗，转为 float ======
                                    amount_str = invoice_info.get('价税合计', '0')
                                    amount_clean = re.sub(r'[^\d.]', '', amount_str)
                                    try:
                                        total_amount = float(amount_clean)
                                    except:
                                        total_amount = 0.0
                                    # ====================================
                                    invoice_hash = compute_invoice_hash(invoice_info)
                                    if invoice_hash:
                                        existing_id = db.find_invoice_by_hash(invoice_hash)
#                                         if existing_id:
#                                             db.insert_duplicate_invoice(
#   #                                              invoice_code=invoice_info.get('invoice_code', ''),
#                                                 invoice_number=invoice_info.get('发票号码', ''),
#                                                 invoice_date=invoice_info.get('开票日期', ''),
#                                                 total_amount=total_amount,          # ✅ 使用清洗后的数值,
#                                                 seller_name=invoice_info.get('销售方名称', ''),
#                                                 buyer_name=invoice_info.get('购买方名称', ''),
#                                                 invoice_hash=invoice_hash,
#                                                 confidence=invoice_info.get('confidence', 0),
#                                                 source_email_uid=email_id_str,
#                                                 source_attachment_id=att_id,
#                                                 duplicate_of_id=existing_id
#                                             )
#                                             db.update_attachment_parsed(att_id, invoice_hash, 1)
#                                             print(f"🔄 [RAR] 票面去重：发票 {invoice_info.get('发票号码')} 已存在")
#                                             total_invoices += 1
                                        if existing_id:
                                            db.insert_duplicate_record(
                                            original_invoice_id=existing_id,
                                            invoice_hash=invoice_hash,
                                            source_email_uid=email_id_str,
                                            # invoice_number=invoice_info.get('发票号码', ''),
                                            # invoice_date=invoice_info.get('开票日期', ''),                                          
                                            # total_amount=total_amount,
                                            source_attachment_id=att_id
                                          )
                                            db.update_attachment_parsed(att_id, invoice_hash, 1)
                                            print(f"🔄 [RAR] 票面去重：发票  {invoice_info.get('发票号码')} 已存在 (ID={existing_id})，已记录重复")
                                            total_invoices += 1   # 如果你想统计重复也算一次处理
                                        else:
                                            db.insert_invoice(
 #                                               invoice_code=invoice_info.get('invoice_code', ''),
                                                invoice_number=invoice_info.get('发票号码', ''),
                                                invoice_date=invoice_info.get('开票日期', ''),
                                                total_amount=total_amount,
                                                seller_name=invoice_info.get('销售方名称', ''),
                                                buyer_name=invoice_info.get('购买方名称', ''),
                                                invoice_hash=invoice_hash,
                                                confidence=invoice_info.get('confidence', 0),
                                                source_email_uid=email_id_str,
                                                source_attachment_id=att_id
                                            )
                                            db.update_attachment_parsed(att_id, invoice_hash, 1)
                                            print(f"🆕 [RAR] 新发票：{invoice_info.get('发票号码')}")
                                            total_invoices += 1
                                else:
                                    # ====== 修正：直接给出错误消息，不引用 invoice_info ======
                                    error_msg = "解析结果为空" 
                                    db.update_attachment_parsed(att_id, None, 0, error_msg)
                                    total_errors += 1
                            except Exception as parse_err:
                                db.update_attachment_parsed(att_id, None, 0, str(parse_err))
                                total_errors += 1
                    except Exception as e:
                        print(f"⚠️ [RAR] 附件审计异常：{e}")

            # 处理 PDF/OFD 发票
            elif filename.lower().endswith((".pdf", ".ofd")):
                if not INVOICE_KEYWORDS or any(keyword in filename for keyword in INVOICE_KEYWORDS):
                    file_md5 = calculate_file_md5(file_data)

                    # MD5 去重
                    if file_md5 in duplicate_records.get("attachment_md5", {}):
                        print(f"ℹ️ 附件已存在（MD5去重），跳过：{filename}")
                        continue

                    file_path = safe_save_file(file_data, SAVE_DIR, filename)
                    if file_path is None:
                        continue

                    attachments.append(file_path)
                    downloaded_count += 1
                    duplicate_records["attachment_md5"][file_md5] = os.path.basename(file_path)

                    # ---- 全链路审计：记录附件 ----
                    att_id = db.insert_attachment_log(
                        email_uid=email_id_str,
                        folder=folder_name,
                        filename=filename,
                        file_md5=file_md5,
                        file_size=len(file_data)
                    )

                    # ---- 发票解析 + 票面去重 ----
                    if att_id and file_path:
                        try:
                            invoice_list = batch_extract_invoices(file_path)
                            if invoice_list:
                                invoice_info = invoice_list[0]   # 单文件调用时取第一个元素
                                 # ====== 金额清洗 ======
                                amount_str = invoice_info.get('价税合计', '0')
                                amount_clean = re.sub(r'[^\d.]', '', amount_str)
                                try:
                                    total_amount = float(amount_clean)
                                except:
                                    total_amount = 0.0
                                # ======================
                                invoice_hash = compute_invoice_hash(invoice_info)
                                if invoice_hash:
                                    existing_id = db.find_invoice_by_hash(invoice_hash)
  #                                  if existing_id:
 #                                       # 重复发票
#                                         db.insert_duplicate_invoice(
#  #                                           invoice_code=invoice_info.get('invoice_code', ''),
#                                             invoice_number=invoice_info.get('发票号码', ''),
#                                             invoice_date=invoice_info.get('开票日期', ''),
#                                             total_amount=total_amount,
#                                             seller_name=invoice_info.get('销售方名称', ''),
#                                             buyer_name=invoice_info.get('购买方名称', ''),
#                                             invoice_hash=invoice_hash,
#                                             confidence=invoice_info.get('confidence', 0),
#                                             source_email_uid=email_id_str,
#                                             source_attachment_id=att_id,
#                                             duplicate_of_id=existing_id
#                                         )
#                                         db.update_attachment_parsed(att_id, invoice_hash, 1)
#                                         print(f"🔄 票面去重：发票 {invoice_info.get('发票号码')} 已存在 (ID={existing_id})")
#                                         total_invoices += 1
                                    if existing_id:
                                            db.insert_duplicate_record(
                                            original_invoice_id=existing_id,
                                            invoice_hash=invoice_hash,
                                            source_email_uid=email_id_str,
                                            # invoice_number=invoice_info.get('发票号码', ''),
                                            # invoice_date=invoice_info.get('开票日期', ''),                                          
                                            # total_amount=total_amount,
                                            source_attachment_id=att_id
                                          )
                                            db.update_attachment_parsed(att_id, invoice_hash, 1)
                                            print(f"🔄 票面去重：发票 {invoice_info.get('发票号码')} 已存在 (ID={existing_id})，已记录重复")
                                            total_invoices += 1   # 如果你想统计重复也算一次处理
                                    else:
                                        # 新发票
                                        db.insert_invoice(
 #                                           invoice_code=invoice_info.get('invoice_code', ''),
                                            invoice_number=invoice_info.get('发票号码', ''),
                                            invoice_date=invoice_info.get('开票日期', ''),
                                            total_amount=total_amount,
                                            seller_name=invoice_info.get('销售方名称', ''),
                                            buyer_name=invoice_info.get('购买方名称', ''),
                                            invoice_hash=invoice_hash,
                                            confidence=invoice_info.get('confidence', 0),
                                            source_email_uid=email_id_str,
                                            source_attachment_id=att_id
                                        )
                                        db.update_attachment_parsed(att_id, invoice_hash, 1)
                                        print(f"🆕 新发票：{invoice_info.get('发票号码')} | 金额：{total_amount}")
                                        total_invoices += 1
                            else:
                                # 解析失败或置信度过低
                                error_msg = "解析结果为空" 
                                db.update_attachment_parsed(att_id, None, 0, error_msg)
                                total_errors += 1
                        except Exception as parse_err:
                            db.update_attachment_parsed(att_id, None, 0, str(parse_err))
                            total_errors += 1
                            print(f"⚠️ 发票解析异常：{parse_err}")
            else:
                print(f"ℹ️ 跳过非PDF/OFD文件：{filename}")

        # 标记已读
        if attachments:
            mark_email_as_read(mail, email_id)

        # 记录邮件已处理
        duplicate_records["processed_email_ids"].append(unique_email_key)
        save_duplicate_records(duplicate_records)

        # ---- 全链路审计：记录邮件日志 ----
        db.insert_email_log(
            email_uid=email_id_str,
            folder=folder_name,
            sender=email_sender,
            subject=email_subject,
            received_date=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            attachment_count=len(attachments),
            status='processed'
        )

        return len(attachments), total_invoices, total_errors

    except Exception as e:
        import traceback
        print(f"❌ 解析邮件 {unique_email_key} 附件出错：{e}\n{traceback.format_exc()}")
        return 0, 0, 1


# ======================== 单次任务执行 ========================

def run_single_task(db=None):
    """
    单次执行完整任务

    参数:
        db: DatabaseManager 实例（如果外部传入则复用）

    返回:
        dict: 本次运行的统计数据
    """
    global downloaded_count, processed_email_ids
    downloaded_count = 0
    processed_email_ids = []

    # 初始化目录
    init_dir()

    # 初始化数据库
    if db is None:
        db = DatabaseManager()

    # 读取时间配置
    config = load_config_json()
    start_time_str = config.get("search_time_start", "")
    end_time_str = config.get("search_time_end", "")

    # 创建批次记录
    run_id = db.create_batch_run(datetime.now().strftime("%Y-%m-%d %H:%M:%S"))

    total_fetched = 0
    total_attachments = 0
    total_invoices = 0
    total_new_invoices = 0
    total_duplicates = 0
    total_errors = 0

    # 运行前记录发票总数（用于计算本次增量）
    try:
        cursor_before = db.conn.execute(
            "SELECT COUNT(*) as cnt FROM invoices WHERE is_duplicate = 0"
        )
        count_new_before = cursor_before.fetchone()['cnt']
        cursor_before2 = db.conn.execute(
            "SELECT COUNT(*) as cnt FROM invoices WHERE is_duplicate = 1"
        )
        count_dup_before = cursor_before2.fetchone()['cnt']
    except Exception:
        count_new_before = 0
        count_dup_before = 0

    # 遍历所有邮箱
    for idx, email_user in enumerate(EMAIL_USERS):
        if idx >= len(EMAIL_PWDS) or idx >= len(IMAP_SERVERS) or idx >= len(IMAP_PORTS):
            print(f"❌ {email_user} 配置不完整，跳过")
            continue

        email_pwd = EMAIL_PWDS[idx]
        imap_server = IMAP_SERVERS[idx]
        imap_port = IMAP_PORTS[idx]

        mail = connect_email(email_user, email_pwd, imap_server, imap_port)
        if not mail:
            continue

        try:
            email_task_list = search_new_emails(mail, INCLUDE_SPAM_FOLDER,
                                                start_time_str, end_time_str)
            if not email_task_list:
                print(f"📭 {email_user} 暂无符合条件的邮件")
                continue

            total_fetched += len(email_task_list)

            for task in email_task_list:
                eid = task["email_id"]
                folder = task["folder"]
                mail.select(folder)
                att_count, inv_count, err_count = parse_email_attachments(
                    mail, eid, email_user, folder, db
                )
                total_attachments += att_count
                total_invoices += inv_count
                total_errors += err_count
        finally:
            try:
                mail.logout()
                print(f"🔌 {email_user} 已断开连接")
            except Exception:
                pass

    # 统计本次新增 vs 重复（增量计算）
    try:
        cursor = db.conn.execute(
            "SELECT COUNT(*) as cnt FROM invoices WHERE is_duplicate = 0"
        )
        total_new_invoices = cursor.fetchone()['cnt'] - count_new_before
        cursor = db.conn.execute("SELECT COUNT(*) as cnt FROM duplicate_invoices")
        
        total_duplicates = cursor.fetchone()['cnt'] - count_dup_before
    except Exception:
        pass

    # 更新批次记录
    db.update_batch_run(
        run_id=run_id,
        end_time=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        fetched_emails=total_fetched,
        total_attachments=total_attachments,
        parsed_invoices=total_invoices,
        new_invoices=total_new_invoices,
        duplicate_count=total_duplicates,
        error_attachment_count=total_errors,
        status='success'
    )

    # 输出统计
    print(f"\n📊 本次任务完成 | 检索邮件：{total_fetched} 封 | "
          f"下载附件：{total_attachments} 个 | 解析发票：{total_invoices} 张")
    print(f"📁 发票保存路径：{os.path.abspath(SAVE_DIR)}")

    # 清理临时目录
    if os.path.exists(TEMP_DIR):
        shutil.rmtree(TEMP_DIR)
        print(f"🗑️ 已清理临时目录：{TEMP_DIR}")

    return {
        'run_id': run_id,
        'fetched_emails': total_fetched,
        'total_attachments': total_attachments,
        'parsed_invoices': total_invoices,
        'new_invoices': total_new_invoices,
        'duplicate_count': total_duplicates,
        'error_count': total_errors,
    }
