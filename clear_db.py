import sqlite3

def clear_all_tables():
    # 你的数据库文件路径
    DB_FILE = "invoice_audit.db"

    # 所有需要清空的表（和你程序里的表完全对应）
    TABLES = [
        "attachment_log",
        "invoices",
        "email_log",
        "batch_run",
        "sqlite_sequence",
        "duplicate_invoices"
    ]

    try:
        conn = sqlite3.connect(DB_FILE)
        cursor = conn.cursor()

        print("⚠️  开始清空所有表数据...")

        # 依次清空所有表
        for table in TABLES:
            try:
                cursor.execute(f"DELETE FROM {table}")
                print(f"✅ 已清空表：{table}")
            except Exception as e:
                print(f"❌ 清空表 {table} 失败：{e}")

        # 🔥 先提交事务！修复关键！
        conn.commit()
        # 压缩数据库，释放空间
        conn.execute("VACUUM")
        conn.commit()

        print("\n🎉 所有表数据已全部清空完成！")
        print("📌 现在数据库是全新空白状态！")

    except Exception as e:
        print(f"💥 数据库操作失败：{e}")
    finally:
        conn.close()

if __name__ == "__main__":
    clear_all_tables()