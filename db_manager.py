# -*- coding: utf-8 -*-
"""
db_manager.py - SQLite 数据库管理模块
负责建表、插入、查询等所有数据库操作
共 4 张表：email_log, attachment_log, invoices, batch_run
"""

import sqlite3
from datetime import datetime
from constants import DB_PATH


class DatabaseManager:
    """SQLite 数据库管理器"""

    def __init__(self, db_path=None):
        self.db_path = db_path or DB_PATH
        self.conn = None
        self._connect()
        self._create_tables()

    def _connect(self):
        """建立数据库连接"""
        self.conn = sqlite3.connect(self.db_path, check_same_thread=False)
        self.conn.row_factory = sqlite3.Row  # 查询结果以字典形式返回
        self.conn.execute("PRAGMA journal_mode=WAL")  # 提升并发性能

    def _create_tables(self):
        """程序启动时自动建表（IF NOT EXISTS）"""
        cursor = self.conn.cursor()

        # 1. 邮件日志表
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS email_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                email_uid TEXT NOT NULL,
                folder TEXT,
                sender TEXT,
                subject TEXT,
                received_date TEXT,
                attachment_count INTEGER,
                processed_time TEXT DEFAULT (datetime('now','localtime')),
                status TEXT DEFAULT 'processed',
                UNIQUE(email_uid, folder)
            )
        """)

        # 2. 附件日志表
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS attachment_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                email_uid TEXT NOT NULL,
                folder TEXT,
                filename TEXT,
                file_md5 TEXT,
                file_size INTEGER,
                is_parsed INTEGER DEFAULT 0,
                invoice_hash TEXT,
                parse_error TEXT,
                created_time TEXT DEFAULT (datetime('now','localtime'))
            )
        """)

        # 3. 发票清单表
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS invoices (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                
                invoice_number TEXT,
                invoice_date TEXT,
                total_amount REAL,
                seller_name TEXT,
                buyer_name TEXT,
                invoice_hash TEXT NOT NULL UNIQUE,
                confidence REAL DEFAULT 1.0,
                source_email_uid TEXT,
                source_attachment_id INTEGER,
                is_duplicate INTEGER DEFAULT 0,
                duplicate_of_id INTEGER,
                created_time TEXT DEFAULT (datetime('now','localtime'))
            )
        """)

        # 4. 批次运行记录表
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS batch_run (
                run_id INTEGER PRIMARY KEY AUTOINCREMENT,
                start_time TEXT,
                end_time TEXT,
                fetched_emails INTEGER,
                total_attachments INTEGER,
                parsed_invoices INTEGER,
                new_invoices INTEGER,
                duplicate_count INTEGER,
                error_attachment_count INTEGER,
                status TEXT DEFAULT 'success'
            )
        """)
        #0518 重复发票表
        cursor.execute("""
        CREATE TABLE IF NOT EXISTS duplicate_invoices (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                original_invoice_id INTEGER NOT NULL,      -- 指向 invoices.id
                invoice_hash TEXT NOT NULL,
                source_email_uid TEXT,
                source_attachment_id INTEGER,
               
                created_time TEXT DEFAULT (datetime('now','localtime')),
                FOREIGN KEY (original_invoice_id) REFERENCES invoices(id)
)
    """)
        self.conn.commit()
    def query_duplicate_invoices(self, limit=500):
       """
      查询所有重复发票记录，关联主发票信息
       """
       try:
        cursor = self.conn.execute("""
            SELECT 
                d.id AS dup_id,
                d.original_invoice_id,          -- ✅ 加上这一行
                d.invoice_hash,
                d.source_email_uid,
                d.source_attachment_id,
                d.created_time AS dup_created_time,
                i.invoice_number,
                i.invoice_date,
                i.total_amount,
                i.seller_name,
                i.buyer_name
            FROM duplicate_invoices d
            LEFT JOIN invoices i ON d.original_invoice_id = i.id
            ORDER BY d.id DESC
            LIMIT ?
        """, (limit,))
        return [dict(row) for row in cursor.fetchall()]
       except Exception as e:
        print(f"❌ 查询重复发票失败：{e}")
        return []

    # def query_all_invoices_with_duplicates(self, limit=1000):
    #   """
    #   获取“全部发票视图”：原始发票 + 重复发票（标记类型）
    #   """
    #   try:
    #     cursor = self.conn.execute("""
    #         SELECT 
    #             i.id AS id,
    #             i.invoice_number,
    #             i.invoice_date,
    #             i.total_amount,
    #             i.seller_name,
    #             i.buyer_name,
    #             i.source_email_uid,
    #             i.invoice_hash,
    #             i.created_time,
    #             '原始' AS record_type
    #         FROM invoices i
    #         WHERE i.is_duplicate = 0
            
    #         UNION ALL
            
    #         SELECT 
    #             d.id AS id,
    #             i.invoice_number,
    #             i.invoice_date,
    #             i.total_amount,
    #             i.seller_name,
    #             i.buyer_name,
    #             d.source_email_uid,
    #             d.invoice_hash,
    #             d.created_time,
    #             '重复' AS record_type
    #             d.original_invoice_id           -- 关键！指向原始发票的主键 ID
    #         FROM duplicate_invoices d
    #         LEFT JOIN invoices i ON d.original_invoice_id = i.id
    #         ORDER BY created_time DESC
    #         LIMIT ?
    #     """, (limit,))
    #     return [dict(row) for row in cursor.fetchall()]
    #   except Exception as e:
    #     print(f"❌ 查询全部发票失败：{e}")
    #     return []
    def query_all_invoices_with_duplicates(self, limit=1000):
        try:
          cursor = self.conn.execute("""
            SELECT 
                i.id AS id,
                i.invoice_number,
                i.invoice_date,
                i.total_amount,
                i.seller_name,
                i.buyer_name,
                i.source_email_uid,
                i.created_time,
                '原始' AS record_type,
                NULL AS original_invoice_id
            FROM invoices i
            WHERE i.is_duplicate = 0
            
            UNION ALL
            
            SELECT 
                d.id AS id,
                i2.invoice_number,
                i2.invoice_date,
                i2.total_amount,
                i2.seller_name,
                i2.buyer_name,
                d.source_email_uid,
                d.created_time,
                '重复' AS record_type,
                d.original_invoice_id
            FROM duplicate_invoices d
            LEFT JOIN invoices i2 ON d.original_invoice_id = i2.id
            ORDER BY created_time DESC
            LIMIT ?
        """, (limit,))
          return [dict(row) for row in cursor.fetchall()]
        except Exception as e:
          print(f"❌ 查询全部发票失败：{e}")
          return []
       

       

    # ======================== email_log 操作 ========================

    def insert_email_log(self, email_uid, folder, sender, subject,
                         received_date, attachment_count, status='processed'):
        """插入邮件日志记录"""
        try:
            self.conn.execute("""
                INSERT OR IGNORE INTO email_log
                (email_uid, folder, sender, subject, received_date,
                 attachment_count, processed_time, status)
                VALUES (?, ?, ?, ?, ?, ?, datetime('now','localtime'), ?)
            """, (email_uid, folder, sender, subject, received_date,
                  attachment_count, status))
            self.conn.commit()
        except Exception as e:
            print(f"❌ 插入邮件日志失败：{e}")

    # ======================== attachment_log 操作 ========================

    def insert_attachment_log(self, email_uid, folder, filename,
                              file_md5, file_size):
        """插入附件日志记录，返回自增 ID"""
        try:
            cursor = self.conn.execute("""
                INSERT INTO attachment_log
                (email_uid, folder, filename, file_md5, file_size, created_time)
                VALUES (?, ?, ?, ?, ?, datetime('now','localtime'))
            """, (email_uid, folder, filename, file_md5, file_size))
            self.conn.commit()
            return cursor.lastrowid
        except Exception as e:
            print(f"❌ 插入附件日志失败：{e}")
            return None

    def update_attachment_parsed(self, attachment_id, invoice_hash,
                                 is_parsed=1, parse_error=None):
        """更新附件的解析状态"""
        try:
            self.conn.execute("""
                UPDATE attachment_log
                SET is_parsed = ?, invoice_hash = ?, parse_error = ?
                WHERE id = ?
            """, (is_parsed, invoice_hash, parse_error, attachment_id))
            self.conn.commit()
        except Exception as e:
            print(f"❌ 更新附件解析状态失败：{e}")

    # ======================== invoices 操作 ========================

    def find_invoice_by_hash(self, invoice_hash):
        """根据 invoice_hash 查找是否已存在"""
        try:
            cursor = self.conn.execute(
                "SELECT id FROM invoices WHERE invoice_hash = ?",
                (invoice_hash,))
            row = cursor.fetchone()
            return row['id'] if row else None
        except Exception as e:
            print(f"❌ 查询发票失败：{e}")
            return None

    def insert_invoice(self, invoice_number, invoice_date,
                       total_amount, seller_name, buyer_name,
                       invoice_hash, confidence, source_email_uid,
                       source_attachment_id):
        """插入新发票记录"""
        try:
            # ✅ 添加这两行
            params = (invoice_number, invoice_date, total_amount, seller_name, buyer_name, invoice_hash, confidence, source_email_uid, source_attachment_id)
            print(f"DEBUG: insert_invoice 参数个数 = {len(params)}")   # 应该输出 9
            cursor = self.conn.execute("""
                INSERT INTO invoices
                (invoice_number, invoice_date, total_amount,
                 seller_name, buyer_name, invoice_hash, confidence,
                 source_email_uid, source_attachment_id,
                 is_duplicate, created_time)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 0, datetime('now','localtime'))
            """, ( invoice_number, invoice_date, total_amount,
                  seller_name, buyer_name, invoice_hash, confidence,
                  source_email_uid, source_attachment_id))
            params = (invoice_number, invoice_date, total_amount,
                  seller_name, buyer_name, invoice_hash, confidence,
                  source_email_uid, source_attachment_id)  # 所有参数
           
            self.conn.commit()
            return cursor.lastrowid
        except Exception as e:
            print(f"❌ 插入发票记录失败：{e}")
            return None

    # def insert_duplicate_invoice(self, invoice_number,
    #                              invoice_date, total_amount, seller_name,
    #                              buyer_name, invoice_hash, confidence,
    #                              source_email_uid, source_attachment_id,
    #                              duplicate_of_id):
    #     """插入重复发票记录"""
    #     try:
    #         cursor = self.conn.execute("""
    #             INSERT INTO invoices
    #             ( invoice_number, invoice_date, total_amount,
    #              seller_name, buyer_name, invoice_hash, confidence,
    #              source_email_uid, source_attachment_id,
    #              is_duplicate, duplicate_of_id, created_time)
    #             VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?, datetime('now','localtime'))
    #         """, ( invoice_number, invoice_date, total_amount,
    #               seller_name, buyer_name, invoice_hash, confidence,
    #               source_email_uid, source_attachment_id, duplicate_of_id))
    #         self.conn.commit()
    #         return cursor.lastrowid
    #     except Exception as e:
    #         print(f"❌ 插入重复发票记录失败：{e}")
    #         return None
    def insert_duplicate_invoice(self, *args, **kwargs):
     import traceback
     traceback.print_stack()
     raise RuntimeError("旧方法 insert_duplicate_invoice 被调用了！请立即检查调用栈并修改为 insert_duplicate_record")
    def insert_duplicate_record(self, original_invoice_id, invoice_hash,
                            source_email_uid, source_attachment_id):
        try:
            self.conn.execute("""
            INSERT INTO duplicate_invoices
            (original_invoice_id, invoice_hash, source_email_uid, source_attachment_id)
            VALUES (?, ?, ?, ?)
        """, (original_invoice_id, invoice_hash, source_email_uid, source_attachment_id))
            self.conn.commit()
        except Exception as e:
            print(f"❌ 插入重复记录失败：{e}")

    # ======================== batch_run 操作 ========================

    def create_batch_run(self, start_time):
        """创建批次运行记录，返回 run_id"""
        try:
            cursor = self.conn.execute("""
                INSERT INTO batch_run (start_time, status)
                VALUES (?, 'running')
            """, (start_time,))
            self.conn.commit()
            return cursor.lastrowid
        except Exception as e:
            print(f"❌ 创建批次记录失败：{e}")
            return None

    def update_batch_run(self, run_id, end_time, fetched_emails,
                         total_attachments, parsed_invoices,
                         new_invoices, duplicate_count,
                         error_attachment_count, status='success'):
        """更新批次运行记录"""
        try:
            self.conn.execute("""
                UPDATE batch_run SET
                    end_time = ?,
                    fetched_emails = ?,
                    total_attachments = ?,
                    parsed_invoices = ?,
                    new_invoices = ?,
                    duplicate_count = ?,
                    error_attachment_count = ?,
                    status = ?
                WHERE run_id = ?
            """, (end_time, fetched_emails, total_attachments,
                  parsed_invoices, new_invoices, duplicate_count,
                  error_attachment_count, status, run_id))
            self.conn.commit()
        except Exception as e:
            print(f"❌ 更新批次记录失败：{e}")

    # ======================== 查询操作 ========================

    def query_all(self, table_name, limit=500):
        """通用查询：获取指定表的所有数据"""
        try:
            # batch_run 表的主键是 run_id，其他表是 id
            order_by = "run_id" if table_name == "batch_run" else "id"
            cursor = self.conn.execute(
                f"SELECT * FROM {table_name} ORDER BY {order_by} DESC LIMIT ?",
                (limit,))
            return [dict(row) for row in cursor.fetchall()]
        except Exception as e:
            print(f"❌ 查询 {table_name} 失败：{e}")
            return []

    def query_invoices(self, filter_type='all', limit=500):
        """
        查询发票清单
        filter_type: 'all'=全部, 'new'=新增, 'duplicate'=重复
        """
        try:
            if filter_type == 'new':
                cursor = self.conn.execute(
                    "SELECT * FROM invoices WHERE is_duplicate = 0 ORDER BY id DESC LIMIT ?",
                    (limit,))
            elif filter_type == 'duplicate':
                cursor = self.conn.execute(
                    "SELECT * FROM invoices WHERE is_duplicate = 1 ORDER BY id DESC LIMIT ?",
                    (limit,))
            else:
                cursor = self.conn.execute(
                    "SELECT * FROM invoices ORDER BY id DESC LIMIT ?", (limit,))
            return [dict(row) for row in cursor.fetchall()]
        except Exception as e:
            print(f"❌ 查询发票失败：{e}")
            return []

    def get_latest_batch(self):
        """获取最近一次批次运行记录"""
        try:
            cursor = self.conn.execute(
                "SELECT * FROM batch_run ORDER BY run_id DESC LIMIT 1")
            row = cursor.fetchone()
            return dict(row) if row else None
        except Exception as e:
            print(f"❌ 查询最近批次失败：{e}")
            return None

    # def get_statistics(self):
    #     """获取数据库统计概览"""
        # try:
        #     stats = {}
        #     tables = ['email_log', 'attachment_log', 'invoices', 'batch_run']
        #     for table in tables:
        #         cursor = self.conn.execute(f"SELECT COUNT(*) as cnt FROM {table}")
        #         row = cursor.fetchone()
        #         stats[table] = row['cnt'] if row else 0
        #     # 新增发票数
        #     cursor = self.conn.execute(
        #         "SELECT COUNT(*) as cnt FROM invoices WHERE is_duplicate = 0")
        #     stats['new_invoices'] = cursor.fetchone()['cnt']
        #     # 重复发票数
        #     cursor = self.conn.execute(
        #         "SELECT COUNT(*) as cnt FROM invoices WHERE is_duplicate = 1")
        #     stats['duplicate_invoices'] = cursor.fetchone()['cnt']
        #     return stats
        # except Exception as e:
        #     print(f"❌ 获取统计信息失败：{e}")
        #     return {}
    def get_statistics(self):
        """获取数据库统计概览"""   
        try:
         stats = {}
         tables = ['email_log', 'attachment_log', 'invoices', 'batch_run', 'duplicate_invoices']
         for table in tables:
            cursor = self.conn.execute(f"SELECT COUNT(*) as cnt FROM {table}")
            row = cursor.fetchone()
            stats[table] = row['cnt'] if row else 0
        # 新增发票数（主表中 is_duplicate=0 的数量）
         cursor = self.conn.execute("SELECT COUNT(*) as cnt FROM invoices WHERE is_duplicate = 0")
         stats['new_invoices'] = cursor.fetchone()['cnt']
        # 重复发票数
         cursor = self.conn.execute("SELECT COUNT(*) as cnt FROM duplicate_invoices")
         stats['duplicate_invoices'] = cursor.fetchone()['cnt']
         return stats
        except Exception as e:
         print(f"❌ 获取统计信息失败：{e}")
         return {}

    
    def close(self):
        """关闭数据库连接"""
        if self.conn:
            self.conn.close()
