# 邮件发票解析系统

一款基于 Python + CustomTkinter 开发的桌面应用程序，用于自动化从邮件中提取发票附件、解析票面信息、去重管理，并提供可视化数据展示和审计追踪功能。

---

## 功能特性

### 核心功能

| 功能模块 | 描述 |
|---------|------|
| **多邮箱支持** | 支持配置多个 IMAP 邮箱账号，同时监控收件箱和垃圾邮件文件夹 |
| **智能搜索** | 支持按发件人关键词、未读状态、精确时间范围筛选邮件 |
| **压缩包处理** | 自动解压 ZIP/RAR 压缩包，提取其中的 PDF/OFD 发票文件 |
| **全链路审计** | SQLite 数据库完整记录邮件、附件、发票的处理过程 |
| **票面去重** | 基于发票代码+号码生成唯一哈希，自动识别重复发票 |
| **定时执行** | 后台定时轮询，自动执行邮件抓取任务 |

### 数据展示

- **运行批次**：查看每次任务执行的统计概览
- **邮件日志**：查看已处理的邮件详情（发件人、主题、附件数等）
- **附件记录**：查看所有附件的处理状态（是否已解析、发票哈希等）
- **发票清单**：查看新增和重复的发票详情（代码、号码、金额、销售方等）

### 报告生成

自动生成 Excel 报告，包含 5 个 Sheet：
1. **处理概览** - 批次统计 + 邮件覆盖率
2. **邮件处理明细** - 所有邮件日志
3. **新增发票清单** - 本次运行新增的发票
4. **重复发票详情** - 重复发票及重复来源
5. **异常附件清单** - 解析失败或置信度过低的附件

---

## 系统架构

```
邮件发票解析系统
├── constants.py          # 全局配置常量（邮箱、路径、参数等）
├── db_manager.py         # SQLite 数据库管理（4张表）
├── invoice_parser.py     # 发票解析模块（模拟/真实OCR接口）
├── email_worker.py       # 邮件处理后端（IMAP连接、下载、解析）
├── report_generator.py   # Excel 报告生成
└── main.py              # CustomTkinter GUI 入口
```

### 数据库设计

| 表名 | 用途 |
|------|------|
| `email_log` | 记录每封已处理邮件的基本信息 |
| `attachment_log` | 记录每个附件的 MD5、解析状态、发票哈希 |
| `invoices` | 记录解析出的发票详情（代码、号码、金额、去重标记） |
| `batch_run` | 记录每次任务执行的统计信息 |

---

## 安装与运行

### 环境要求

- Python 3.8+
- Windows 操作系统（使用 `ctypes.windll` 监听 ESC 键）

### 安装依赖

```bash
pip install customtkinter openpyxl
```

### 配置邮箱

编辑 `constants.py`，填写实际的邮箱配置：

```python
# 邮箱配置（多组，逗号分隔）
EMAIL_USERS = [
    "your_email@139.com",
]
EMAIL_PWDS = [
    "your_password",
]
IMAP_SERVERS = [
    "imap.139.com",
]
IMAP_PORTS = [
    993,
]

# 7-Zip 路径（用于解压 RAR）
SEVEN_ZIP_PATH = r"C:\Program Files\7-Zip\7z.exe"
```

### 启动程序

```bash
python main.py
```

---

## 使用指南

### 1. 配置搜索时间范围

在 GUI 界面的"时间配置"区域：
- **开始时间**：输入格式 `YYYY-MM-DD HH:MM:SS`（如 `2024-01-01 00:00:00`）
- **结束时间**：输入格式 `YYYY-MM-DD HH:MM:SS`（如 `2024-01-31 23:59:59`）
- 点击 **"保存配置"** 按钮保存

### 2. 执行抓取任务

- 点击 **"立即执行一次"** 按钮，立即启动邮件抓取
- 或等待后台定时任务自动执行（默认 30 分钟间隔）

### 3. 查看数据

点击下方的 Tab 标签切换视图：
- **运行批次**：查看历史任务执行记录
- **邮件日志**：查看已处理的邮件列表
- **附件记录**：查看附件处理状态
- **发票清单**：查看发票详情（支持筛选：全部/新增/重复）

### 4. 生成报告

点击 **"生成报告"** 按钮，自动生成 Excel 报告文件。

### 5. 日志控制

- **ESC 键**：暂停/恢复日志输出（程序继续运行）
- **Ctrl+C**：终止程序并保存完整日志

---

## 发票解析接口

当前使用 **模拟解析函数**（`invoice_parser.py`），基于文件名哈希生成模拟发票数据。

### 对接真实 OCR/API

如需对接真实的发票识别服务，请修改 `invoice_parser.py` 中的 `parse_invoice_content()` 函数：

```python
def parse_invoice_content(file_path):
    """
    【⚠️ 替换位置】在此处替换为真实发票解析逻辑
    例如：调用 OCR API、增值税发票查验接口等
    """
    # 示例代码结构：
    import requests
    try:
        with open(file_path, 'rb') as f:
            files = {'file': f}
            resp = requests.post('https://your-api.com/invoice/parse',
                               files=files, timeout=30)
            result = resp.json()
            if result.get('code') == 0:
                data = result['data']
                return {
                    'invoice_code': data.get('invoice_code', ''),
                    'invoice_number': data.get('invoice_number', ''),
                    'invoice_date': data.get('invoice_date', ''),
                    'total_amount': float(data.get('total_amount', 0)),
                    'seller_name': data.get('seller_name', ''),
                    'buyer_name': data.get('buyer_name', ''),
                    'confidence': float(data.get('confidence', 0.8)),
                }
    except Exception as e:
        print(f"❌ 发票解析 API 调用失败：{e}")
        return None
```

---

## 文件说明

### 生成的文件

| 文件/目录 | 说明 |
|----------|------|
| `invoice_audit.db` | SQLite 数据库文件 |
| `config.json` | GUI 配置（搜索时间范围） |
| `duplicate_records.json` | 附件 MD5 去重记录 |
| `程序完整日志.log` | 运行日志 |
| `invoices/` | 下载的发票文件存储目录 |
| `temp/` | 临时解压目录（自动清理） |
| `report_YYYYMMDD_HHMMSS.xlsx` | 生成的 Excel 报告 |

---

## 常见问题

### Q1: 邮箱登录失败

**现象**：`LOGIN errno:1423, Account or password incorrect`

**解决**：
- 检查 `constants.py` 中的邮箱账号和密码是否正确
- 部分邮箱需要使用"授权码"而非登录密码
- 确认 IMAP 服务已开启

### Q2: 没有数据展示

**现象**：表格中没有任何数据

**排查步骤**：
1. 检查 `constants.py` 中的邮箱配置是否正确
2. 检查时间范围是否设置正确（开始时间 ≤ 结束时间）
3. 检查 `MERCHANT_KEYWORDS` 和 `INVOICE_KEYWORDS` 是否过于严格
4. 查看控制台日志，确认是否有邮件被检索到

### Q3: RAR 文件无法解压

**现象**：`rar解压失败` 或 `rar解压异常`

**解决**：
- 确认 `SEVEN_ZIP_PATH` 指向正确的 7z.exe 路径
- 安装 7-Zip 软件：https://www.7-zip.org/

### Q4: 如何修改定时间隔

编辑 `constants.py`：

```python
RUN_INTERVAL_MINUTES = 30  # 修改为需要的分钟数
```

---

## 技术栈

- **GUI 框架**：CustomTkinter
- **数据库**：SQLite3
- **邮件协议**：IMAP4 (SSL)
- **Excel 生成**：openpyxl
- **压缩包处理**：zipfile + 7-Zip

---

## 版本历史

| 版本 | 日期 | 说明 |
|------|------|------|
| v2.0 | 2024 | 重构为 GUI 版本，新增 SQLite 审计、票面去重 |
| v1.4 | 2024 | 原脚本版本（命令行） |

---

## 许可证

MIT License
