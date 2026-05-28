
import os
import configparser
import zipfile

import xml.etree.ElementTree as ET

# 导入需要的工具包
import pdfplumber  # 解析PDF的核心工具
import pandas as pd  # 生成Excel的工具
import re  # 辅助提取文字的小工具
# 【0316新增】批量获取文件路径的工具，用于扫描文件夹下所有PDF
from glob import glob 
# -*- coding: utf-8 -*-
"""
invoice_parser.py - 发票解析模块
负责解析 PDF/OFD 发票文件，提取票面信息

当前为模拟解析函数，标注了替换位置，便于后续对接真实发票识别 API/OCR
"""

import hashlib
import os
from datetime import datetime, timedelta


# def parse_invoice_content(file_path):
#     """
#     解析发票文件内容，提取票面信息

#     【⚠️ 模拟解析函数 - 替换位置】
#     当前环境无真实 OCR/API，此处为模拟实现。
#     后续对接真实发票识别时，替换此函数内部逻辑即可。

#     参数:
#         file_path: 发票文件路径（PDF/OFD）

#     返回:
#         dict: {
#             'invoice_code': '发票代码',        # 如 '031002100311'
#             'invoice_number': '发票号码',       # 如 '24912077'
#             'invoice_date': '开票日期',         # 如 '2024-01-15'
#             'total_amount': 价税合计(元),       # 如 1234.56
#             'seller_name': '销售方名称',
#             'buyer_name': '购买方名称',
#             'confidence': 置信度(0.0~1.0)       # 如 0.95
#         }
#         解析失败返回 None
#     """
#     # =====================================================================
#     # 【⚠️ 替换开始】在此处替换为真实发票解析逻辑
#     # 例如：调用 OCR API、增值税发票查验接口等
#     #
#     # 示例（对接真实 API 时的代码结构）：
#     #   import requests
#     #   try:
#     #       with open(file_path, 'rb') as f:
#     #           files = {'file': f}
#     #           resp = requests.post('https://your-api.com/invoice/parse',
#     #                                files=files, timeout=30)
#     #           result = resp.json()
#     #           if result.get('code') == 0:
#     #               data = result['data']
#     #               return {
#     #                   'invoice_code': data.get('invoice_code', ''),
#     #                   'invoice_number': data.get('invoice_number', ''),
#     #                   'invoice_date': data.get('invoice_date', ''),
#     #                   'total_amount': float(data.get('total_amount', 0)),
#     #                   'seller_name': data.get('seller_name', ''),
#     #                   'buyer_name': data.get('buyer_name', ''),
#     #                   'confidence': float(data.get('confidence', 0.8)),
#     #               }
#     #   except Exception as e:
#     #       print(f"❌ 发票解析 API 调用失败：{e}")
#     #       return None
#     # =====================================================================

#     # ---------- 模拟解析逻辑（模拟数据，非真实解析） ----------
#     if not os.path.exists(file_path):
#         print(f"⚠️ 发票文件不存在：{file_path}")
#         return None

#     filename = os.path.basename(file_path).lower()

#     # 模拟：仅对 PDF/OFD 文件进行"解析"
#     if not (filename.endswith('.pdf') or filename.endswith('.ofd')):
#         return None

#     # 模拟：随机生成发票信息（基于文件名的哈希，保证同一文件结果一致）
#     name_hash = hashlib.md5(os.path.basename(file_path).encode('utf-8')).hexdigest()

#     # 模拟发票代码（10-12位数字）
#     invoice_code = f"{int(name_hash[:4], 16) % 9000 + 1000:04d}" \
#                    f"{int(name_hash[4:8], 16) % 900000 + 100000:06d}"

#     # 模拟发票号码（8位数字）
#     invoice_number = f"{int(name_hash[8:16], 16) % 90000000 + 10000000:08d}"

#     # 模拟开票日期（最近 365 天内随机）
#     days_ago = int(name_hash[16:20], 16) % 365
#     invoice_date = (datetime.now() - timedelta(days=days_ago)).strftime("%Y-%m-%d")

#     # 模拟金额（10 ~ 50000 元之间）
#     total_amount = round(
#         (int(name_hash[20:28], 16) % 49990 + 10) / 100.0 * 100, 2
#     )

#     # 模拟置信度（0.7 ~ 1.0 之间）
#     confidence = round(0.7 + (int(name_hash[28:], 16) % 30) / 100.0, 2)

#     return {
#         'invoice_code': invoice_code,
#         'invoice_number': invoice_number,
#         'invoice_date': invoice_date,
#         'total_amount': total_amount,
#         'seller_name': f'模拟销售方_{name_hash[:4].upper()}',
#         'buyer_name': f'模拟购买方_{name_hash[4:8].upper()}',
#         'confidence': confidence,
#     }

#     # =====================================================================
#     # 【⚠️ 替换结束】
#     # =====================================================================

#0429新增 封装 OFD 解析为「与 PDF 对齐的函数」
def extract_ofd_invoice_info(ofd_path):
    """
    解析OFD发票，返回和PDF解析函数完全一致的字典结构
    """
    invoice_info = {
        "发票文件名": "",
        "发票格式": "OFD",  # 标记格式
        "发票类型": "",
        "发票号码": "",
        "开票日期": "",
        "销售方名称": "",
        "购买方名称": "",
        "项目名称": "",
        "单位": "",
        "税率": "",
        "价税合计": "",
        "购买方纳税人识别号": "",
        "销售方纳税人识别号": "",
        "省份":"",
        "商户编号": "",
        "收到预付卡结算款": "",
     #   "序号": ""  # 预留排序用
    }
    try:
        # 复制你ofd_min_test里的核心解析逻辑到这里
        # 注意：把解析结果赋值到invoice_info对应字段
         # ========== 步骤1：打开OFD，查看所有内部文件 ==========
    
        with zipfile.ZipFile(ofd_path, 'r') as zf:
            all_files = zf.namelist()
            Name_Document=None
            Name_template_Document = None  # ✅ 新增默认值
            print("\n✅ 步骤1：OFD内部所有文件列表")
            for f in all_files:
                print(f"   {f}")
                if  f=='Doc_0/Document.xml':
                    Name_Document=f
                
                if  f=='Doc_0/Tpls/Tpl_0/Content.xml':
                    Name_template_Document=f
                  

            # ========== 步骤2：查找发票XML ==========
            invoice_xml = None
            xml_name = ""
            for name in all_files:
                if name.endswith(".xml") and any(k in name for k in ["invoice", "Doc_0", "original"]):
                    with zf.open(name) as f:
                        invoice_xml = f.read().decode("utf-8", errors="ignore")
                    xml_name = name
                    break
            
            print(f"\n✅ 步骤2：找到的XML文件 = {xml_name}")

            with zf.open(xml_name) as f:
                page_text_tags = f.read().decode("utf-8", errors="ignore")
            
     #       print(f"page_text_tags为{page_text_tags}")
     #       Doc_0/Document.xml
     #       with zf.open(Name_Document) as f:
     #           Document_xml = f.read().decode("utf-8", errors="ignore")
     #       print(f"Doc_0/Document.xml为{Document_xml}")
            with zf.open(Name_template_Document) as f:
                Document_template_xml = f.read().decode("utf-8", errors="ignore")
    #        print(f"Doc_0/Tpls/Tpl_0/Content.xml为{Document_template_xml}")
           
            if not invoice_xml:
            
                print("❌ 错误：未找到发票XML，测试终止")
                return
            print("✅ XML内容读取成功")
            # ✅ 0515新增：若找不到模板文件，直接返回空
            if not Name_template_Document:
                print("❌ 错误：未找到模板文件 Doc_0/Tpls/Tpl_0/Content.xml，无法提取发票类型")
                return {}
            # 后续使用 Name_template_Document 时确保安全
            with zf.open(Name_template_Document) as f:
                Document_template_xml = f.read().decode("utf-8", errors="ignore")

            # ========== 步骤3：提取字段对应的ID ==========
            print("\n✅ 步骤3：提取 字段→ID 映射")
            mapping = {}
            # 匹配你的XML格式：<ofd:InvoiceNo><ofd:ObjectRef>6922</ofd:ObjectRef>
            # 1. 普通字段（单ID）
            rules = {
                "发票号码": r"<ofd:InvoiceNo>.*?(\d+)<",
                "开票日期": r"<ofd:IssueDate>.*?(\d+)<",
                "销售方名称": r"<ofd:SellerName>.*?(\d+)<",
                "销售方纳税人识别号": r"<ofd:SellerTaxID>.*?(\d+)<",
                 # 👇 新增正规字段
                "项目名称": r"<ofd:Item>.*?(\d+)<",
                "单位": r"<ofd:MeasurementDimension>.*?(\d+)<",
                "税率": r"<ofd:TaxScheme>.*?(\d+)<",
                "购买方名称": r"<ofd:BuyerName>.*?(\d+)<",
                "购买方纳税人识别号":r"<ofd:BuyerTaxID>.*?(\d+)<",
 #               "价税合计": r"<ofd:TaxInclusiveTotalAmount>.*?(\d+)<"
            }
            for key, pattern in rules.items():
                match = re.search(pattern, invoice_xml, re.DOTALL)
                mapping[key] = match.group(1) if match else "未找到"
                print(f"   {key} → ID: {mapping[key]}")
            
            # 2. 🔥 价税合计（双ID，特殊处理！）
            total_pattern = r"<ofd:TaxInclusiveTotalAmount>(.*?)</ofd:TaxInclusiveTotalAmount>"
            total_match = re.search(total_pattern, invoice_xml, re.DOTALL)
            if total_match:
                # 提取所有数字ID
                total_ids = re.findall(r"(\d+)<", total_match.group(1))
                mapping["价税合计"] = total_ids  # 存列表：['6935','6936']
                print(f"   价税合计 → ID列表: {total_ids}")

            # ========== 步骤4：读取页面文本Content.xml ==========
            print("\n✅ 步骤4：查找页面文本文件")
            page_text = ""
            for name in all_files:
                if "Page_" in name and "Content.xml" in name:
                    print(f"   找到页面文件：{name}")
                    with zf.open(name) as f:
                        page_text = f.read().decode("utf-8", errors="ignore")
                    break
    #        print(f"page_text为{page_text}")
             # ====================== 0429 对发票内容进行格式化 ======================    
            raw_lines=re.split(r'\n',page_text)
            clean_lines = [line.replace(" ", "") for line in raw_lines if line.strip()]
#            for line in clean_lines:  # 自动逐行往下走！！！
#              line = line.strip()
#              print(f" 每一行line内容为：{line}")

            clean_text = "\n".join(clean_lines)  # 无任何空格的干净文本
#            for line in clean_text:
#              print(f" 每一行line内容为：{line}")
          
#            print(f" 格式化ofd内容为：{clean_text}")
            # ========== 步骤5：根据ID查真正的文字 ==========
            print("\n✅ 步骤5：根据ID提取真实文本")
             # ==========0422：找一找发票类型 ==========
#            tree = ET.parse(Document_template_xml)
#            root = tree.getroot()
            try:
              root = ET.fromstring(Document_template_xml)
              ns = {'ofd': 'http://www.ofdspec.org/2016'}
              text_obj = root.find(".//ofd:TextObject[@ID='3']", ns)
              if text_obj is not None:
                text_code = text_obj.find('.//ofd:TextCode', ns)
              if text_code is not None:
                invoice_type = text_code.text.strip()
            except Exception as e:
                print(f"   提取发票类型失败：{e}")
            print(invoice_type)  # 电子发票（普通发票）
            # ==========0422：找一找发票类型 ==========
            
            invoice_info["发票类型"] = invoice_type
            print(f"   发票类型：{invoice_type}")
            def get_text_by_id(content, obj_id):
                if not obj_id or not content:
                    return "无"
                # 匹配OFD标准文本格式
                pattern = f'ID="{obj_id}".*?Text.*?>([^<]+)<'
                res = re.search(pattern, content, re.DOTALL)
                return res.group(1).strip() if res else "未找到文本"

 #           for key, obj_id in mapping.items():
 #               result[key] = get_text_by_id(page_text, obj_id)
 #               print(f"   {key}：{result[key]}")
           # 普通字段赋值
 #           result["发票号码"] = get_text_by_id(page_text, mapping.get("发票号码"))
 #           result["开票日期"] = get_text_by_id(page_text, mapping.get("开票日期"))
 #           result["销售方名称"] = get_text_by_id(page_text, mapping.get("销售方名称"))
 #           result["销售方税号"] = get_text_by_id(page_text, mapping.get("销售方税号"))
        #新增购买方纳税人识别号
            for k in ["发票号码","开票日期","销售方名称","销售方纳税人识别号","项目名称","单位","税率","购买方名称","购买方纳税人识别号"]:
                invoice_info[k] = get_text_by_id(clean_text, mapping[k])


            # 🔥 价税合计：多ID文本拼接
            total_text = ""
            for tid in mapping.get("价税合计", []):
                total_text += get_text_by_id(clean_text, tid)
            invoice_info["价税合计"] = total_text
            # 👇0422 新增野字段（备注里直接搜）
            # 商户编号
            match = re.search(r"商户编号[:：]*(\d+)", clean_text)
            invoice_info["商户编号"] = match.group(1) if match else ""
            # 省份
            pattern_province = r"(北京|北京市|天津|天津市|上海|上海市|重庆|重庆市|香港|澳门|" \
                   r"河北|河北省|山西|山西省|辽宁|辽宁省|吉林|吉林省|黑龙江|黑龙江省|" \
                   r"江苏|江苏省|浙江|浙江省|安徽|安徽省|福建|福建省|江西|江西省|山东|山东省|" \
                   r"河南|河南省|湖北|湖北省|湖南|湖南省|广东|广东省|海南|海南省|四川|四川省|" \
                   r"贵州|贵州省|云南|云南省|陕西|陕西省|甘肃|甘肃省|青海|青海省|台湾|台湾省|" \
                   r"内蒙古|内蒙古自治区|广西|广西壮族自治区|西藏|西藏自治区|宁夏|宁夏回族自治区|新疆|新疆维吾尔自治区)"
            match = re.search(pattern_province, clean_text)
            invoice_info["省份"] = match.group(1) if match else ""
            # 预付卡日期
            match = re.search(r"收到预付卡结算款[:：]*(\d+)", clean_text)
          #  temp_tax_paid=re.findall(r'收到预付卡结算款?[：:+-]?([，元0-9年.月日]+)', clean_text)
           

            invoice_info["收到预付卡结算款"] = match.group(1) if match else ""
            invoice_info["发票文件名"] = os.path.basename(ofd_path)
        # （以下省略OFD解析逻辑，直接复用你已验证的代码）
        # 例如：
        # invoice_info["发票号码"] = 解析出的号码
        # invoice_info["省份"] = 解析出的省份
        # ...
    except Exception as e:
        print(f"❌ 【{os.path.basename(ofd_path)}】OFD解析失败：{e}")
        return {}
    return invoice_info





def extract_invoice_info(pdf_path):
    """
    提取电子发票的关键信息（含优化后的开票日期提取）
    :param pdf_path: 电子发票PDF文件路径
    :return: 提取到的发票信息字典
    """
    # 初始化要提取的字段（默认空值）
    invoice_info = {
        "发票文件名": "",  # ✅ 我加的：新增字段
        "发票类型": "",
        "发票号码": "",
        "开票日期": "",
        "销售方名称": "",
        "购买方名称": "",                       # ✅ 0324我加的：新增购买方名称
        "项目名称": "",                  
        "单位": "",                  # ✅ 0420我加的：项目名称、单位
        "税率": "",
        "价税合计": "" ,
        "购买方纳税人识别号": "",
        "销售方纳税人识别号": "",
        "省份":"",
        "商户编号": "",
        "收到预付卡结算款": "",       
    }
    
    try:
        # 打开PDF文件
        with pdfplumber.open(pdf_path) as pdf:
            # 读取发票第一页（电子发票只有1页）
            page = pdf.pages[0]
            # 提取页面所有文字
            # 提取普通文本+表单域文本
            all_text = page.extract_text() 
            # 🟡【0316修改】增加判断：如果PDF没文字，直接报错（批量不崩）
            if not all_text:
                raise Exception("PDF无可提取文本")
            invoice_info["发票文件名"] = os.path.basename(pdf_path)
             # ====================== 对发票内容进行格式化 ======================    
            raw_lines=re.split(r'\n',all_text)
 #           print(f" 格式化发票内容为：{raw_lines}")
            clean_lines = [line.replace(" ", "") for line in raw_lines if line.strip()]
            clean_text = "\n".join(clean_lines)  # 无任何空格的干净文本
 #           print(f" 格式化发票内容为：{clean_text}")
            # ====================================================================
            invoice_info["发票文件名"] = os.path.basename(pdf_path)
            # ==========================0317改造==========================================
  # ====================================================================
            invoice_info["发票文件名"] = os.path.basename(pdf_path)
 #           print(f" 发票内容为：{all_text}")
            tax_type=re.split(r'\n',all_text)[0]
            print(f" 电子发票类型为：{tax_type}")
            invoice_info["发票类型"] =  tax_type
            #print(f" 发票内容字符串为：{tmp}")
 #           content=re.findall(r'税 额(.*)合 计',all_text,flags=re.DOTALL)
 #           print(f"content匹配原始结果：{content}")
 #           print(f" content内容为：{content}")
            # 发票号码
            hm=re.findall(r'发票号码：(\d+)',clean_text)
            print(f" 发票号码内容为：{hm}")
            if not hm:
                hm = re.findall(r'(\d{20})', clean_text)
#            print(f" 发票号码内容为：{hm}")
            invoice_info["发票号码"] =  hm[0].strip() if hm else ""
            # 开票日期
            kprq=re.findall(r'开票日期：(.*)',clean_text)
            print(f" 开票日期内容为：{kprq}")
            if not kprq or kprq[0].strip() == "":
              kprq = re.findall(r'(\d{4}年\d{2}月\d{2}日)', clean_text)
 #           print(f" 开票日期内容为：{kprq}")
            invoice_info["开票日期"] =  kprq[0].strip() if kprq else ""
#销售方信息这边的名称
            sc=re.findall(r'销名称：(.*)', clean_text)
 #           print(f" 销售方信息内容为：{sc}")
            if not sc:
                sc = re.findall(r'中移支付有限公司(.*)', clean_text)
            invoice_info["销售方名称"] =  sc[0].strip() if sc else ""
            invoice_info["购买方名称"] = extract_purchaser_advanced(clean_text)
            print(f" 购买方信息内容为：{invoice_info['购买方名称']}")
            print(f" 销售方信息内容为：{invoice_info['销售方名称']}")
 #           pattern = r'统一社会信用代码/纳税人识别号：([0-9]{18})'
#            nsrsbh=re.findall(pattern,all_text,flags=re.DOTALL)[1]
            nsrsbh = re.findall(r'([A-Z0-9]{18})', clean_text)
#            nsrsbh = re.findall(pattern,clean_text,flags=re.DOTALL)[1]
            print("纳税人识别号匹配结果：", nsrsbh)  # 看这里输出几个！
            invoice_info["购买方纳税人识别号"] =  nsrsbh[1] if len(nsrsbh) >= 2 else ""
            invoice_info["销售方纳税人识别号"] =  nsrsbh[2] if len(nsrsbh) >= 2 else ""
            #税率
            taxrate=re.findall(r'(\d{1,2}%|免税|不征税)',all_text)
            print(f" 税率为：{taxrate}")
            invoice_info["税率"] =  taxrate[0].strip() if taxrate else ""
            tax_total=re.findall(r'小写\D*(\¥\d+\.\d+)',clean_text)
            print(f" 价税合计：{tax_total}")
 #           print(f" 纳税人识别号为：{nsrsbh}")
            invoice_info["价税合计"] =  tax_total[0].strip()
            # num_commercial =  re.findall(r'(888\d+)', clean_text, re.S)
            # invoice_info["商户编号"] =  num_commercial[0].strip() if num_commercial else ""
            # print(f" 商户编号为：{num_commercial}")
            # ====================== 0317商户编号匹配逻辑：逆序遍历行，匹配 888 开头 15 位数字，首次命中即提取======================    
            num_commercial= ""
            for line in reversed(clean_lines):
  #            print(f" line为：{line}")
              match = re.search(r'888\d{12}', line)
              if match:
                num_commercial = match.group()  # 拿到结果
                break  # 找到第一个就停止！ # ✅ 正确：只有找到才 break！
  #          invoice_info["商户编号"] =  num_commercial[0].strip() if num_commercial else ""

            print(f" 商户编号为：{num_commercial}")
            invoice_info["商户编号"] =  num_commercial
 # ====================== 0317商户编号匹配逻辑：逆序遍历行，匹配 888 开头 15 位数字，首次命中即提取====================== 
            temp_tax_paid=re.findall(r'收到预付卡结算款?[：:+-]?([，元0-9年.月日]+)', clean_text)
            print(f" temp_tax_paid为：{temp_tax_paid}")
            # 先打印temp_tax_paid的类型
            print(f"temp_tax_paid类型：{type(temp_tax_paid)}")
            # 万能写法，兼容列表/字符串
            if isinstance(temp_tax_paid, list):
              temp_tax_paid = "".join(temp_tax_paid)
            temp = []
            # 逆序遍历所有字符
            # ====================== 0324预付卡结算款逻辑重构：逆序遍历→遇到元和逗号停止→还原顺序、2、对于+号和没有款的情况进行了优化======================
            for char in reversed(temp_tax_paid):
               print(f"当前遍历字符：{char}")  # 逐字符打印，看是否遇到"元"
#              if char == "元" or char == "，":
#                break
               # 遇到 元 或 ， 都跳过，但不停止！！！
               if char in ("元", "，", ",", " "):
                continue
               temp.append(char)
               # 取到6位数字就停（202602是6位）
               if len(temp) >= 6:
                break
#              temp.append(char)
#            print(f" temp为：{temp}")
# 反转恢复顺序
            tax_prepaid = ''.join(reversed(temp)).strip()
            invoice_info["收到预付卡结算款"] =  tax_prepaid
            print(f" 预付为：{tax_prepaid}")

            #0324 加入省份信息  0402逆序遍历
            # pattern1 = r"(北京市|天津市|上海市|重庆市|香港|澳门|" \
            # r"河北省|山西省|辽宁省|吉林省|黑龙江省|" \
            # r"江苏省|浙江省|安徽省|福建省|江西省|山东省|" \
            # r"河南省|湖北省|湖南省|广东省|海南省|四川省|" \
            # r"贵州省|云南省|陕西省|甘肃省|青海省|台湾省|" \
            # r"内蒙古|广西|西藏|宁夏|新疆)"
            pattern_province = r"(北京|北京市|天津|天津市|上海|上海市|重庆|重庆市|香港|澳门|" \
                   r"河北|河北省|山西|山西省|辽宁|辽宁省|吉林|吉林省|黑龙江|黑龙江省|" \
                   r"江苏|江苏省|浙江|浙江省|安徽|安徽省|福建|福建省|江西|江西省|山东|山东省|" \
                   r"河南|河南省|湖北|湖北省|湖南|湖南省|广东|广东省|海南|海南省|四川|四川省|" \
                   r"贵州|贵州省|云南|云南省|陕西|陕西省|甘肃|甘肃省|青海|青海省|台湾|台湾省|" \
                   r"内蒙古|内蒙古自治区|广西|广西壮族自治区|西藏|西藏自治区|宁夏|宁夏回族自治区|新疆|新疆维吾尔自治区)"
            
            info_province = ""
            for line in reversed(clean_lines):
             
              match = re.search(pattern_province, line)
              if match:
                 info_province = match.group()  # 拿到结果
                 break  # 找到第一个就停止！ # ✅ 正确：只有找到才 break！

            # 容错处理：避免索引越界
            # 赋值（安全）
            invoice_info["省份"] = info_province
           
            province_map = {
        "重庆": "重庆市", "北京": "北京市", "上海": "上海市", "天津": "天津市",
        "河北": "河北省", "山西": "山西省", "辽宁": "辽宁省", "吉林": "吉林省",
        "黑龙江": "黑龙江省", "江苏": "江苏省", "浙江": "浙江省", "安徽": "安徽省",
        "福建": "福建省", "江西": "江西省", "山东": "山东省", "河南": "河南省",
        "湖北": "湖北省", "湖南": "湖南省", "广东": "广东省", "海南": "海南省",
        "四川": "四川省", "贵州": "贵州省", "云南": "云南省", "陕西": "陕西省",
        "甘肃": "甘肃省", "青海": "青海省", "台湾": "台湾省", "内蒙古": "内蒙古自治区",
        "广西": "广西壮族自治区", "西藏": "西藏自治区", "宁夏": "宁夏回族自治区", "新疆": "新疆维吾尔自治区"
    }
            invoice_info["省份"] = province_map.get(invoice_info["省份"], invoice_info["省份"])
        print(f" 省份信息为：{info_province}")
        #############====================== 0402 添加商品和单价====================== 
        items_goods=extract_all_pages(pdf_path)
 #       print(f"items_goods为{items_goods}")
        clean_items_goods,items_unit=item_unit_process_data(items_goods)
        invoice_info["项目名称"] =  ",".join(clean_items_goods) if clean_items_goods else ""
        invoice_info["单位"] =  ",".join(items_unit) if items_unit else ""
        print(f" 项目名称为：{clean_items_goods}")
        print(f" 单位为：{items_unit}")
        #
  #      extracted = extract_item_info(items_goods)  # 你之前的提取函数 
  #      name_str, unit_str = join_item_info(extracted)  # 现在的拼接函数
       
    # 打印结果
 #       print(f"纯项目名称: {name_str}")
 #       print(f"单位：{unit_str}")

        

    # 🟡【修改】日志加上文件名，批量时知道正在解析哪一张
        print(f"✅ 【{invoice_info['发票文件名']}】提取完成！")   
    # except Exception as e:
    #     print(f"\n❌ 提取失败：{e}")
# 🟡【修改】新增专门捕获“字段匹配失败”（批量不崩）
    except IndexError as e:
        print(f"❌ 【{os.path.basename(pdf_path)}】提取失败：字段匹配失败")
        return {}
    
    # 🟡【修改】所有异常都返回空，不中断批量
    except Exception as e:
        print(f"❌ 【{os.path.basename(pdf_path)}】提取失败：{e}")
        return {}
    
    return invoice_info

# def save_to_excel(info_list, excel_folder):
#     """
#     把提取的信息保存成Excel文件
#     :param info_dict: 提取到的发票信息
#     :param excel_path: 输出Excel的路径
#     """
#     # 🟢【新增】判断：没有数据就不生成空表格
#     if not info_list:
#         print("❌ 无有效数据可保存")
#         return
#     # 🟡【修改】原来只支持单条，现在支持 批量列表
#     excel_path = os.path.join(excel_folder, "发票批量提取结果.xlsx")
#     df = pd.DataFrame(info_list)
#     # 0317新增：指定列顺序
#     if 'columns' in globals() and columns:
#         df = df[columns]

    # ======================
    # 🔥 关键修复：按原始顺序去重，不打乱排序
    # ======================
    # 1. 记录发票号码第一次出现的位置
    # seen = set()
    # keep_mask = []
    # for idx, num in enumerate(df["发票号码"]):
    #     if num not in seen:
    #         seen.add(num)
    #         keep_mask.append(True)
    #     else:
    #         keep_mask.append(False)

    # # 2. 按原始顺序，只保留第一次出现的发票号码
    # df_dedup = df[keep_mask].copy()

    # # ======================
    # # 写入两个Sheet
    # # ======================
    # with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
    #     # Sheet1：原始全部数据（原样输出）
    #     df.to_excel(writer, sheet_name="全部发票", index=False)
    #     # Sheet2：按原始顺序去重
    #     df_dedup.to_excel(writer, sheet_name="去重后清单", index=False)

    # print(f"\n✅ 批量提取结果已保存到：{excel_path}")
    # print(f"✅ Sheet1 原始数据：{len(df)} 条")
    # print(f"✅ Sheet2 去重后数据：{len(df_dedup)} 条")
#     df.to_excel(excel_path, index=False)
#     print(f"\n✅ 批量提取结果已保存到：{excel_path}")
#     print(f"✅ 共成功提取 {len(info_list)} 张发票")
#     # 保存到Excel（index=False 去掉多余的行号）
#     # 保存到Excel（index=False 去掉多余的行号）
#     df.to_excel(excel_path, index=False)
# #    print(f"\n✅ Excel已保存到：{excel_path}")
#     # 🟢【新增】批量完成后提示总数
#     print(f"\n✅ 批量提取结果已保存到：{excel_path}")
#     print(f"✅ 共成功提取 {len(info_list)} 张发票")


# 🟢【0515 适应发票处理文件】
def batch_extract_invoices(input_path):
    """
    解析单个发票文件 或 文件夹内的所有PDF/OFD发票
    - 如果传入文件路径 → 返回包含该文件解析结果的列表
    - 如果传入文件夹路径 → 返回文件夹内所有发票解析结果的列表
    - 路径不存在 → 抛出异常
    - 没有任何可解析文件 → 返回空列表 []
    """
    if not os.path.exists(input_path):
        raise FileNotFoundError(f"路径不存在: {input_path}")

    # 如果是单个文件，直接解析后包装成列表返回
    if os.path.isfile(input_path):
        file_path = input_path
        file_name = os.path.basename(file_path)
        file_format = get_file_format(file_path)
        data = None
        if file_format == "pdf":
            data = extract_invoice_info(file_path)
            if data:
                data["发票格式"] = "PDF"
        elif file_format == "ofd":
            data = extract_ofd_invoice_info(file_path)
        else:
            print(f"❌ 不支持的文件格式: {file_name}")
            return []

        if data:
            has_empty = any(v.strip() in ("", "未找到文本", "未找到") for v in data.values())
            if has_empty:
                print(f"⚠️ 文件 {file_name} 存在空字段，仍记录但可能不完整")
            return [data]
        else:
            print(f"❌ 文件 {file_name} 解析失败")
            return []

    # 否则按文件夹处理
    pdf_files = glob(os.path.join(input_path, "*.pdf"))
    ofd_files = glob(os.path.join(input_path, "*.ofd"))
    target_files = sorted(pdf_files + ofd_files)

    if not target_files:
        print(f"❌ 文件夹里没有PDF/OFD文件")
        return []

    print(f"✅ 共找到 {len(target_files)} 个发票文件（PDF+OFD），开始批量解析...\n")
    all_invoice_data = []
    fail_records = []

    for file_path in target_files:
        file_name = os.path.basename(file_path)
        file_format = get_file_format(file_path)
        data = None
        if file_format == "pdf":
            data = extract_invoice_info(file_path)
            if data:
                data["发票格式"] = "PDF"
        elif file_format == "ofd":
            data = extract_ofd_invoice_info(file_path)
        else:
            fail_records.append([file_name, "未知格式"])
            continue

        if data:
            has_empty = any(v.strip() in ("", "未找到文本", "未找到") for v in data.values())
            if has_empty:
                fail_records.append([file_name, "存在空字段"])
            all_invoice_data.append(data)
        else:
            fail_records.append([file_name, "解析异常/无内容"])

    if fail_records:
        print(f"⚠️ 解析失败文件数: {len(fail_records)}")
        for rec in fail_records:
            print(f"   - {rec[0]}：{rec[1]}")

    return all_invoice_data

# ========== 0317新增：文件名排序 + 序号列 ==========
def sort_key(info):
        """生成排序key：先按文件名数字，再按文件名"""
        filename = info.get("发票文件名", "")
        nums = re.findall(r'\d+', filename)
        num = int(nums[0]) if nums else 0  # 无数字归为0，排在最后
        return (num, filename)

# 🟡0316【修改】原来写的是单个文件路径
# 现在改成 文件夹路径 + 批量输出Excel
# ====================== 只需改这里 ======================
#PDF_FOLDER_PATH = r"D:\2026年2月\发票下载"   # 🟢 文件夹路径
#EXCEL_OUTPUT_PATH = r"D:\2026年2月\发票下载\批量发票结果.xlsx"  # 输出Excel路径
# ====================================================================

# ====================== 0324 提取单页的项目名称+单位第二遍====================== 
#单页提取代码（逐行往下走，全部收集）
def get_all_between_header_and_total(page_text):
 #   lines = page_text.splitlines()  # 把一页切成一行行列表
    raw_lines=re.split(r'\n',page_text)
    clean_lines = [line.replace(" ", "") for line in raw_lines if line.strip()]
  #          clean_text = "\n".join(clean_lines)  # 无任何空格的干净文本
    result_lines = []              # 存放所有中间内容
    collect = False                # 开关：是否开始收集

    for line in clean_lines:  # 自动逐行往下走！！！
        line = line.strip()

        # ========== 1. 遇到表头，打开开关，开始收集 ==========
        if "项目名称规格型号单位" in line:
            collect = True
            continue  # 跳过表头本身，不保存

        # ========== 2. 遇到合计/小计，关闭开关，结束 ==========
        if "合计" in line or "小计" in line:
            collect = False
            break  # 退出循环，不再往下走

        # ========== 3. 开关打开 → 所有内容都保存 ==========
        if collect:
            result_lines.append(line)

    # 把所有行拼成一段
    return "\n".join(result_lines)

#多页发票（每页都提取） 提取包含项目名称和单位的字符串
def extract_all_pages(pdf_path):
    all_content = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ""
            content = get_all_between_header_and_total(text)
            all_content.append(content)
        

    return "\n\n==== 新页 ====\n".join(all_content)
# ====================== 0420 提取单页的项目名称+单位第二遍====================== 
def split_by_three_stars(s):
    s = s.replace("\n", "")  # 去掉换行
    result = []
    
    while s:
        # 找前 3 个 * 的位置
        stars = []
        for idx, char in enumerate(s):
            if char == "*":
                stars.append(idx)
                if len(stars) == 3:
                    break
        
        if len(stars) < 3:
            result.append(s)
            break
        
        # 截取到第三个 * 之前
        cut = stars[2]
        part = s[:cut]
        result.append(part)
        s = s[cut:]
    
    return result

# ==========================================
# 步骤2：拆分每一段（最关键！完全按你要的规则）
# 规则：
# 找到第一个数字 → 数字前面的最后一个字 = 列表2
# 数字前面的所有内容 + 数字后面的所有文字 = 列表1
# ==========================================
def parse_item(text):
    # 找到第一个数字出现的位置
    match = re.search(r"\d{3}", text)  # <-- 这里改成 \d{3} = 连续3个数字
    if not match:
        return text.strip(), ""
    
    num_pos = match.start()  # 第一个数字的位置
    before = text[:num_pos]  # 数字前面的所有文字
    after = text[num_pos:]   # 数字及后面内容
    
    # 去掉数字、小数点、百分号等乱七八糟的东西
    after_clean = re.sub(r"[\d\.%]+", "", after).strip()
    
    # 第二段 = 数字前面的最后一个字符
    item2 = before[-1] if before else ""
    
    # 第一段 = 数字前面的文字（去掉最后一个字符） + 清理后的后面文字
    item1 = (before[:-1] + after_clean).strip()
    
    return item1, item2

# ==========================================
# 主函数 对发票的项目名称和单位数据进行提取
# ==========================================
def item_unit_process_data(data):
    parts = split_by_three_stars(data)
    list1 = []
    list2 = []
    
    for p in parts:
        a, b = parse_item(p)
        list1.append(a)
        list2.append(b)
    
    return list1, list2

# ===============0421：增加购买方名称===========================
def extract_purchaser_advanced(text):
    """增强版：匹配公司全称/简称，兼容所有发票格式"""
    if not text:
        return "0"
    
    # 支持匹配多个别名（正则 | 分隔）
    company_pattern = r"中移支付(有限公司)?"
    
    # 查找
    match = re.search(company_pattern, text, re.I)
    if match:
        return "中移支付有限公司"  # 统一标准名称
    else:
        return "0"
#0429 新增「文件格式识别」函数

def get_file_format(file_path):
    """
    识别文件格式：返回 'pdf'/'ofd'/'unknown'
    """
    # 优先按后缀判断（最可靠）
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".pdf":
        return "pdf"
    elif ext == ".ofd":
        return "ofd"
    # 兜底：按文件头（防止后缀错误）
    try:
        with open(file_path, "rb") as f:
            header = f.read(8)
            if header.startswith(b"%PDF"):
                return "pdf"
            elif header.startswith(b"PK"):  # OFD本质是zip包
                return "ofd"
    except:
        pass
    return "unknown"


# ==========================
# 🔥 0429空字段精准定位测试（专门查 OFD3 哪个字段空）
# ==========================
def check_empty_fields(data, file_name):
    print(f"\n===== 【空字段检查】{file_name} =====")
    empty_fields = []
    for k, v in data.items():
        val = str(v).strip()
        if val == "" or val == "未找到文本" or val == "未找到":
            print(f"❌ {k} = 空")
            empty_fields.append(k)
        else:
            print(f"✅ {k} = {v}")
    if not empty_fields:
        print("✅ 无空字段！")
    else:
        print(f"\n🎯 最终空字段：{empty_fields}")
    return empty_fields




def compute_invoice_hash(invoice_info):
    """
    根据发票信息生成唯一哈希值，用于票面去重

    规则：
    - 有发票代码时：MD5(发票代码 + 发票号码)
    - 无发票代码时：MD5(发票号码 + 日期(YYYY-MM-DD) + 价税合计(保留两位小数))

    参数:
        invoice_info: parse_invoice_content 返回的字典

    返回:
        str: MD5 哈希字符串
    """
    if not invoice_info:
        return None

 #   code = invoice_info.get('invoice_code', '').strip()
    number = invoice_info.get('发票号码', '').strip()
    date = invoice_info.get('开票日期', '').strip()
    amount_raw = invoice_info.get('价税合计', '0')
    # 去除货币符号、逗号等
     # ✅ 强制转为字符串，去掉所有非数字和小数点字符
    amount_str = str(amount_raw)
    amount_clean = re.sub(r'[^\d.]', '', amount_str)
    if amount_clean == '' or amount_clean == '.':
        amount_clean = '0'
    try:
        amount = float(amount_clean)
    except:
        amount = 0.0
   
        # 无发票代码：MD5(号码 + 日期 + 金额)
    raw = f"{number}{date}{amount:.2f}"

    return hashlib.md5(raw.encode('utf-8')).hexdigest()
