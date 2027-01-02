# -*- coding: utf-8 -*-
"""
extract_utils.py
=================
多供應商帳單擷取系統：共用核心引擎 (供應商無關)

流程：辨識哪間供應商帳單 → 選取對應的帳單辨識系統 → 擷取欄位 → 跟正確答案比對算正確率

架構：
  - 這支檔案只放「跟供應商無關」的共用邏輯：PDF文字擷取、供應商辨識/註冊表、
    迴圈找最佳擷取設定、比對評分、Excel讀寫。
  - 每個供應商專屬的辨識規則 (detect) 與擷取規則 (parse) 放在 suppliers.py，
    透過 register_supplier() 註冊進本檔案的 SUPPLIER_REGISTRY。
  - 新增第 21 家、22 家...供應商時，只需要在 suppliers.py 多寫一組
    detect()/parse() 並呼叫 register_supplier()，不用改這支檔案，
    也不用改 app.py。

標準欄位 (不管哪個供應商，擷取結果都要對應同一套欄位代碼，這樣才能放進
同一份 Excel、用同一套比對/查核邏輯)：
  invoice_date, invoice_no, supplier, consignee, order_no, arrive_date,
  onboard_date, bl_no, mbl_no, port_of_loading, port_of_discharge, volume,
  vessel, container_no, shipper  → 每張帳單「共用」一次 (抬頭欄位)
  description, amount   → 每筆費用明細各一列 (一張帳單可能有多筆費用)
"""

import re
import io
import os
import sys
import json
import hashlib
import math
import datetime
import calendar
import threading
from collections import OrderedDict, Counter
from concurrent.futures import ThreadPoolExecutor
from typing import Callable, Dict, List, Optional, Tuple, Union

import pdfplumber
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

try:
    import pytesseract
    from PIL import ImageOps
    _OCR_AVAILABLE = True
except ImportError:
    pytesseract = None
    ImageOps = None
    _OCR_AVAILABLE = False

# 本機版打包成 .exe (PyInstaller) 時，會把精簡版 Tesseract 一起包進去
# (放在解壓目錄的 tesseract/ 底下，見 D:\資誠local執行\*.spec)，有的話優先
# 使用，讓沒有安裝 Tesseract 的電腦也能辨識掃描檔。雲端 Streamlit 版與
# 直接執行 .py 時不受影響，照舊從 PATH 找系統安裝的 Tesseract。
_BUNDLED_TESSERACT_DIR = os.path.join(getattr(sys, "_MEIPASS", ""), "tesseract")
if pytesseract is not None and getattr(sys, "frozen", False) and \
        os.path.isfile(os.path.join(_BUNDLED_TESSERACT_DIR, "tesseract.exe")):
    pytesseract.pytesseract.tesseract_cmd = os.path.join(_BUNDLED_TESSERACT_DIR, "tesseract.exe")
    os.environ["TESSDATA_PREFIX"] = os.path.join(_BUNDLED_TESSERACT_DIR, "tessdata")

# OCR 語言模型 (2026-11-16)：本機 tessdata 只裝了 eng，掃描頁的越南文標點/字母
# 常被誤判 (例如 "Symbol" 讀成 "Syinbol")，加裝 vie 後明顯改善 (使用者實測
# MAERSK 掃描頁)。eng+vie 對純數字、印尼文等其他供應商沒有負面影響 (tesseract
# 多語言模式只是多一份字典輔助辨識，不影響其他語言字元的辨識)，所有 OCR
# 呼叫統一用這個常數，不用依供應商國家分流。
# 2026-12-28 試過全域加裝 chi_sim/chi_tra 給中國供應商用，結果反而讓一堆跟
# 中文無關的供應商 (BD04/BD05/BD07/BD11/CH100/DHL/DHL_EXPRESS_VN) OCR 準確率
# 大幅下降 (tesseract 字典一次載入 4 種語言，辨識行為整個改變，不是單純
# 多一份字典輔助而已，跟 eng+vie 兩種語言時的情況不一樣)。改成中國供應商
# 自己的 OCR 呼叫才指定中文語言 (見 suppliers_china_streamlit.py 的
# _CH_OCR_LANG)，這個全域常數維持原樣不動。
_OCR_LANG = "eng+vie"

NA = "N/A"  # 抓不到值時，一律填這個 (使用者需求)
# 供應商規則專用：這一列的 invoice_date「已確認沒有」(不是還沒抓到，是答案已經
# 驗證過這個版面本來就沒有日期，例如 VINH_HUNG_LONG 壓車表、VAT 獨立列)，不要被
# _fill_missing_invoice_date() 的第 2/3 項備援覆蓋。寫入 Excel 前一律還原成 NA
# 顯示 (使用者 2026-11-19：發票日期備援順序擴充時發現，只用 NA 會被誤蓋)
NA_CONFIRMED = "__NA_CONFIRMED__"

# ---------------------------------------------------------------------------
# 1. 標準欄位定義
# ---------------------------------------------------------------------------

HEADER_FIELD_CODES: List[str] = [
    "invoice_date", "invoice_no", "supplier", "consignee", "order_no",
    "arrive_date", "onboard_date", "bl_no", "mbl_no", "port_of_loading",
    "port_of_discharge", "volume", "vessel", "container_no", "shipper",
]
# 注意：vat 是「每筆費用明細各自可能不同」的欄位 (同一張帳單裡，有些費用
# 有 VAT、有些沒有)，所以歸在 ITEM_FIELD_CODES (跟 description/amount 一樣
# 逐筆列出)，不是 HEADER_FIELD_CODES (整張帳單共用一次)。
ITEM_FIELD_CODES: List[str] = ["description", "amount", "vat"]

# 費用名稱同義合併表：轉檔時 (parse_invoice_pdf()) 直接把拼字/縮寫/大小寫不同、
# 但實際是同一種費用的品名合併成統一寫法，避免同一種費用在報表上四散成好幾種
# 名稱 (使用者 2026-12-04 要求：轉檔當下就合併，不要等到彙總報表才處理)。
# {供應商 KEY: {原始品名 (match 到 PDF 文字的那個值): 合併後的品名}}。
# 跨供應商通用的機制，但資料逐家累積，目前只有 KH01_OPL_USD (柬埔寨
# Oriental 物流) 有對照表；沒有列在這裡的供應商/品名
# 完全不受影響。刻意不合併同一張帳單上會「同時出現」的不同費用，例如
# KH01 的 "DOCUMENT FEE" 跟 "DOCUMENT (B/L) FEE" 是兩筆不同費用，不合併；
# 柬埔寨端跟 VN (越南過境) 端的同類費用也刻意分開 (不同路段的費用)。
_KH01_DESC_ALIASES = {
    "DOCUMENT (BL) FEE": "DOCUMENT (B/L) FEE",
    "DOCUMENT BL FEE": "DOCUMENT (B/L) FEE",
    "DOCUMENT B/L FEE": "DOCUMENT (B/L) FEE",
    "X RAY": "X-RAY FEE",
    "X-RAY": "X-RAY FEE",
    "IMPORT CLEARANCE FEE": "IMPORT CLEARANCE",
    "HANDLING CHARGE": "HANDLING FEE",
    "LOCAL CHARGE FEE": "LOCAL CHARGE",
    "TERMINAL HNDL CHARGE": "TERMINAL HANDLING CHARGE",
    "TERMINAL HNDL CHG": "TERMINAL HANDLING CHARGE",
    "PICK UP FEE": "PICK UP CHARGE",
    "GATE CHARGE": "GATE FEE",
    "ECS FEES": "ECS FEE",
    "IMPORT PERMIT FEE": "IMPORT PERMIT",
    "TRUCKING CHARGE": "TRUCK CHARGE",
    "CUSTOMS DECLARATION IN VN": "CUSTOMS DECLARATION FEE IN VN",
    "CUSTOM DECLARATION FEE IN VN": "CUSTOMS DECLARATION FEE IN VN",
    "VN CUSTOM DECLARATATION FEE": "CUSTOMS DECLARATION FEE IN VN",
    "VN CUSTOMS DECLARATION": "CUSTOMS DECLARATION FEE IN VN",
    "BORDER GATE FEE IN VN": "VN BORDER GATE FEE",
    "TRUCKING FEE 2.5T": "TRUCKING FEE",
    "TRUCKING FEE 5T": "TRUCKING FEE",
    "Automated Manifest System filing Fee": "AMS FEE",
    "TRUCK CHARGE IN VN": "VN TRUCK CHARGE",
    "VN TRUCKING FEE": "VN TRUCK CHARGE",
    "VN CUSTOM CLEARANCE": "VN CUSTOMS CLEARANCE",
    "VN CLEARANCE": "VN CUSTOMS CLEARANCE",
    "CUSTOMS CLEARANCE IN VN": "VN CUSTOMS CLEARANCE",
    "CUSTOMS CLEARANCE FEE IN VN": "VN CUSTOMS CLEARANCE",
    "VN DOCUMENT BL FEE": "VN DOCUMENT (B/L) FEE",
    "VN CUSTOM DECLARATION": "CUSTOMS DECLARATION FEE IN VN",
    "CUSTOMS CLEARANCE": "CUSTOM CLEARANCE",
    "EXTRA TRUCKING 1.5T": "EXTRA TRUCKING",
    "EXTRA TRUCKING 5T": "EXTRA TRUCKING",
    "EXTRA TRUCKING 2.5T": "EXTRA TRUCKING",
    "EXTRA TRUCKING CTNR 45'": "EXTRA TRUCKING",
    "FUEL SURCHARGE 20'+40'": "FUEL SURCHARGE",
    "FUEL SURCHARGE 20'/40'": "FUEL SURCHARGE",
    "FUEL SURCHARGE 1.5T,5T": "FUEL SURCHARGE",
    "FUEL SURCHARGE 1.5T 5T": "FUEL SURCHARGE",
    "EXTRA FUEL SURCHARGE 20' +40'": "EXTRA FUEL SURCHARGE",
    "EXTRA FUEL SURCHARGE 1.5T/5T": "EXTRA FUEL SURCHARGE",
    "EXTRA FUEL SURCHARGE 2.5T": "EXTRA FUEL SURCHARGE",
    "EXTRA FUEL SURCHARGE 5T": "EXTRA FUEL SURCHARGE",
    "GATE FEE-SHIPPER WH": "GATE FEE AT SHIPPER WH",
    "GATE CHARGE-SHIPPER'S WH": "GATE FEE AT SHIPPER WH",
    "GATE CHARGE-SHIPPER WH": "GATE FEE AT SHIPPER WH",
    "GATE FEE -SHIPPER WH": "GATE FEE AT SHIPPER WH",
    "GATE CHARGE-SHIPPER'S WAR": "GATE FEE AT SHIPPER WH",
    "EXPRESS IMPORT PERMIT": "EXPRESS IMPORT PERMIT FEE",
    "EXPORT CLEARANCE": "EXPORT CLEARANCE FEE",
    "POL THC": "POL-THC",
    "CFS FEE (EXWORK)": "CFS CHG (EXWORK)",
    "EXTRA OVERTIMES INSPECTION": "OT INSPECTION FEE",
}
# 印尼 YJE_TATA (PT TATA HARMONI SARANATAMA) 的 "AE - AGENCY FEE (PER AWB)"：
# OCR/人工輸入把 "AWB" 打成好幾種錯字，2026-11 手動整併印尼大表時逐一發現
# (使用者 2026-12-04 要求搬進轉檔規則，不要只改報表)。
_TATA_DESC_ALIASES = {
    "AE - AGENCY FEE (PER WB)": "AE - AGENCY FEE (PER AWB)",
    "AE - AGENCY FEE (PE AWB)": "AE - AGENCY FEE (PER AWB)",
    "AE - AGENCY FEE (PER ABW)": "AE - AGENCY FEE (PER AWB)",
    "AE - AGENCY FEE (EPR AWB)": "AE - AGENCY FEE (PER AWB)",
}
# 印尼 HANDAL (PT. Handal Mandiri Transindo) 的 "CUSTOM CLEARANCE - LAUT"：
# 同一個打字錯誤 (來源同上)。
_HANDAL_DESC_ALIASES = {
    "CUSTOM CLEARANCE - LAU": "CUSTOM CLEARANCE - LAUT",
}
# 越南 YUSEN (YUSEN LOGISTICS (VIETNAM)) 的 "B/L FEE"：同一筆費用兩種寫法，
# 使用者 2026-11 指定統一用較短的 "B/L FEE" (來源同上)。
_YUSEN_DESC_ALIASES = {
    "B/L FEE (ORG)": "B/L FEE",
}
# 越南 TIMES_CARGO (Times Cargo Logistic Co., Ltd - TCL) 的 "D/O"：同一筆費用
# 兩種寫法，統一用較短的 "D/O" (來源同上)。
_TIMES_CARGO_DESC_ALIASES = {
    "D/O - Delivery Order Fee": "D/O",
}
# 緬甸 MM02 (ORIENTAL POWER LOGISTICS，曜捷運通，工作表序號 2)：OCEAN
# FREIGHT/EXW LOCAL HANDLING/VALUE PROTECTION 拼字錯誤或格式不一致，
# TRUCKING FEE/CHARGE 跟 TRUCK CHARGE 是同義詞，POL Documentation Fee
# (DOC) 有無 POL 字首都算同一筆，B/L CHG 是 DOCUMENT (B/L) FEE 的縮寫，
# DG CGO EXTRA CHG/HAZARDOUS ADDITIONAL CHARGE/PSA DG SURCHARGE/DG
# SURCHARGE 都是同一種危險品附加費 (使用者 2026-12-10 確認)。括號內客戶/
# 據點代碼 (EXW-xxx、PT.xxx) 使用者 2026-12-10 要求整個拿掉，同一種費用
# 全部併成一個名稱 (這個決定只適用 MM02，其他供應商的 DESC_ALIASES 仍然
# 保留客戶代碼，不要照搬)；不碰 "(O/F)"/"(DOC)"/"(B/L)" 這種屬於費用本身
# 縮寫的括號。COMBINE BL FEE 是不同性質的費用，不合併。
_MM02_DESC_ALIASES = {
    "Ocean Freight": "OCEAN FREIGHT(O/F)",
    "O/F": "OCEAN FREIGHT(O/F)",
    "Ocean Freight (O/F)": "OCEAN FREIGHT(O/F)",
    "OCEAN FREIGHT": "OCEAN FREIGHT(O/F)",
    "OCEAN FREIGHT (O/F)": "OCEAN FREIGHT(O/F)",
    "COEAN FREIGHT(O/F)": "OCEAN FREIGHT(O/F)",
    "Ocean Freight(O/F)": "OCEAN FREIGHT(O/F)",
    "OCEAN FREIGHT(O/F0": "OCEAN FREIGHT(O/F)",
    "OCEAN FREIGJT(O/F)": "OCEAN FREIGHT(O/F)",
    "OCEAN FRIEGHT(O/F)": "OCEAN FREIGHT(O/F)",
    "EXW/LOCAL HANDING": "EXW/LOCAL HANDLING",
    "EXW / Local Handling": "EXW/LOCAL HANDLING",
    "EXW / LOCAL HANDLING": "EXW/LOCAL HANDLING",
    "EXW /LOCAL HANDLING": "EXW/LOCAL HANDLING",
    "EXW/ LOCAL HANDING": "EXW/LOCAL HANDLING",
    "VALUE PRETECTION": "VALUE PROTECTION",
    "VALUE PROTECT": "VALUE PROTECTION",
    "TRUCKING FEE": "TRUCK CHARGE",
    "TRUCKING CHARGE": "TRUCK CHARGE",
    "TRUCKING": "TRUCK CHARGE",
    "Documentation Fee (DOC)": "POL Documentation Fee (DOC)",
    "POL DOCUMENTATION FEE": "POL Documentation Fee (DOC)",
    "B/L CHG": "DOCUMENT (B/L) FEE",
    "HAZARDOUS ADDITIONAL CHARGE": "DG CGO EXTRA CHG",
    "PSA DG SURCHARGE": "DG CGO EXTRA CHG",
    "DG SURCHARGE": "DG CGO EXTRA CHG",
    "DOCUMENT (B/L) FEE(EXW- BSN)": "DOCUMENT (B/L) FEE(EXW-BSN)",
    "CUSTOM CLEARANCE(EXW- BSN)": "CUSTOM CLEARANCE(EXW-BSN)",
    "DOCUMENT (B/L) FEE(EXW- O2)": "DOCUMENT (B/L) FEE(EXW-O2)",
    "CUSTOM CLEARANCE(EXW- PT.LIANHUA)": "CUSTOM CLEARANCE(EXW-PT.LIANHUA)",
    "FUEL SURCHARGE(EXW- PT.LIANHUA)": "FUEL SURCHARGE(EXW-PT.LIANHUA)",
    "CUSTOM CLEARANCE(EXW- PT.PELANGI)": "CUSTOM CLEARANCE(EXW-PT.PELANGI)",
    "FUEL SURCHARGE(EXW- PT.PRLANGI)": "FUEL SURCHARGE(EXW-PT.PELANGI)",
    "CUSTOM CLEARANCE(EXW- PT.DINASIRA)": "CUSTOM CLEARANCE(EXW-PT.DINASIRA)",
    "FUEL SURCHARGE(EXW- PT.DINASIRA)": "FUEL SURCHARGE(EXW-PT.DINASIRA)",
    "TRUCK CHARGE(EXW- PT.LIANHUA)": "TRUCK CHARGE(EXW-PT.LIANHUA)",
    "TRUCK CHARGE(EXW- PT.PELANGI)": "TRUCK CHARGE(EXW-PT.PELANGI)",
    "TRUCK CHARGE(EXW- PT.DINASIRA)": "TRUCK CHARGE(EXW-PT.DINASIRA)",
    "POL-CFS CHG(EXW- PT.LIANHUA)": "POL-CFS CHG(EXW-PT.LIANHUA)",
    "POL-CUSTOM CLEARANCE(EXW- PT.LIANHUA)": "POL-CUSTOM CLEARANCE(EXW-PT.LIANHUA)",
    "POL CFS CHG(PT.LIANHUA)": "POL-CFS CHG(PT.LIANHUA)",
    "POL CUSTOM CLEARANCE(PT.LIANHUA)": "POL-CUSTOM CLEARANCE(PT.LIANHUA)",
    "POL DOCUMENT (B/L) FEE(PT.LIANHUA)": "POL-DOCUMENT (B/L) FEE(PT.LIANHUA)",
    "POL CFS CHG(PT.PELANGI)": "POL-CFS CHG(PT.PELANGI)",
    "POL CUSTOM CLEARANCE(PT.PELANGI)": "POL-CUSTOM CLEARANCE(PT.PELANGI)",
    "POL DOCUMENT (B/L) FEE(PT.PELANGI)": "POL-DOCUMENT (B/L) FEE(PT.PELANGI)",
    "POL THC+LOCAL": "POL-THC+LOCAL",
    # 括號內客戶/據點代碼拿掉，同一種費用全部併成一個名稱 (使用者 2026-12-10
    # 要求；跟上面「不拿掉客戶代碼」的決定相反，MM02 專屬，其他供應商不受影響)。
    # 不碰 "(O/F)"/"(DOC)"/"(B/L)" 這種屬於費用本身縮寫的括號。
    "TRUCK CHARGE(PT.LIANHUA)": "TRUCK CHARGE",
    "EDI(PT.LIANHUA)": "EDI",
    "TRUCK CHARGE(EXW-BSN)": "TRUCK CHARGE",
    "CFS CHG(PT.LIANHUA)": "CFS CHG",
    "CUSTOM CLEARANCE(PT.LIANHUA)": "CUSTOM CLEARANCE",
    "CFS CHG(EXW-BSN)": "CFS CHG",
    "DOCUMENT (B/L) FEE(EXW-BSN)": "DOCUMENT (B/L) FEE",
    "CUSTOM CLEARANCE(EXW-BSN)": "CUSTOM CLEARANCE",
    "GATE CHARGE(EXW-BSN)": "GATE CHARGE",
    "FUEL SURCHARGE(EXW-BSN)": "FUEL SURCHARGE",
    "CFS CHG(EXW-O2)": "CFS CHG",
    "DOCUMENT (B/L) FEE(EXW-O2)": "DOCUMENT (B/L) FEE",
    "CUSTOM CLEARANCE(EXW-O2)": "CUSTOM CLEARANCE",
    "TRUCK CHARGE(EXW-O2)": "TRUCK CHARGE",
    "FUEL SURCHARGE(EXW-O2)": "FUEL SURCHARGE",
    "GATE CHARGE(EXW-O2)": "GATE CHARGE",
    "TRUCK CHARGE(DUKSUNG)": "TRUCK CHARGE",
    "TRUCK CHARGE(EXW-PT.LIANHUA)": "TRUCK CHARGE",
    "EDI(EXW-PT.LIANHUA)": "EDI",
    "FUEL SURCHARGE(PT.LIANHUA)": "FUEL SURCHARGE",
    "FUEL SURCHARGE(DUKSUNG)": "FUEL SURCHARGE",
    "POL-CFS CHG(EXW-BSN)": "POL-CFS CHG",
    "POL-DOCUMENT (B/L) FEE(EXW-BSN)": "POL-DOCUMENT (B/L) FEE",
    "POL-CUSTOM CLEARANCE(EXW-BSN)": "POL-CUSTOM CLEARANCE",
    "POL-GATE CHARGE(EXW-BSN)": "POL-GATE CHARGE",
    "CFS CHG(EXW-PT.PELANGI)": "CFS CHG",
    "CUSTOM CLEARANCE(EXW-PT.PELANGI)": "CUSTOM CLEARANCE",
    "TRUCK CHARGE(EXW-PT.PELANGI)": "TRUCK CHARGE",
    "FUEL SURCHARGE(EXW-PT.PELANGI)": "FUEL SURCHARGE",
    "EDI(EXW-PT.PELANGI)": "EDI",
    "CFS CHG(EXW-PT.LIANHUA)": "CFS CHG",
    "CUSTOM CLEARANCE(EXW-PT.LIANHUA)": "CUSTOM CLEARANCE",
    "FUEL SURCHARGE(EXW-PT.LIANHUA)": "FUEL SURCHARGE",
    "CFS CHG(EXW-PT.DINASIRA)": "CFS CHG",
    "CUSTOM CLEARANCE(EXW-PT.DINASIRA)": "CUSTOM CLEARANCE",
    "TRUCK CHARGE(EXW-PT.DINASIRA)": "TRUCK CHARGE",
    "FUEL SURCHARGE(EXW-PT.DINASIRA)": "FUEL SURCHARGE",
    "EDI(EXW-PT.DINASIRA)": "EDI",
    "CFS CHG(PT.DINASIRA)": "CFS CHG",
    "CUSTOM CLEARANCE(PT.DINASIRA)": "CUSTOM CLEARANCE",
    "TRUCK CHARGE(PT.DINASIRA)": "TRUCK CHARGE",
    "EDI(PT.DINASIRA)": "EDI",
    "DOCUMENT (B/L) FEE(PT.DINASIRA)": "DOCUMENT (B/L) FEE",
    "DOCUMENT (B/L) FEE(PT.LIANHUA)": "DOCUMENT (B/L) FEE",
    "POL-CFS CHG(PT.LIANHUA)": "POL-CFS CHG",
    "POL-CUSTOM CLEARANCE(PT.LIANHUA)": "POL-CUSTOM CLEARANCE",
    "POL-DOCUMENT (B/L) FEE(PT.LIANHUA)": "POL-DOCUMENT (B/L) FEE",
    "POL-CFS CHG(PT.PELANGI)": "POL-CFS CHG",
    "POL-CUSTOM CLEARANCE(PT.PELANGI)": "POL-CUSTOM CLEARANCE",
    "TRUCK CHARGE(PT.PELANGI)": "TRUCK CHARGE",
    "EDI(PT.PELANGI)": "EDI",
    "POL-DOCUMENT (B/L) FEE(PT.PELANGI)": "POL-DOCUMENT (B/L) FEE",
    "POL-CFS CHG(EXW-PT.LIANHUA)": "POL-CFS CHG",
    "POL-CUSTOM CLEARANCE(EXW-PT.LIANHUA)": "POL-CUSTOM CLEARANCE",
    "POL-DOCUMENT (B/L) FEE(EXW-PT.LIANHUA)": "POL-DOCUMENT (B/L) FEE",
    "CFS CHG(J&V)": "CFS CHG",
    "CUSTOM CLEARANCE(J&V)": "CUSTOM CLEARANCE",
    "TRUCK CHARGE(J&V)": "TRUCK CHARGE",
    "FUEL SURCHARGE(J&V)": "FUEL SURCHARGE",
    "CFS CHG(AVERY)": "CFS CHG",
    "CUSTOM CLEARANCE(AVERY)": "CUSTOM CLEARANCE",
    "TRUCK CHARGE(AVERY)": "TRUCK CHARGE",
    "BRIDGE TOLL FEE(AVERY)": "BRIDGE TOLL FEE",
    "FUEL SURCHARGE(AVERY)": "FUEL SURCHARGE",
    "CFS CHG(JORN TECH)": "CFS CHG",
    "CUSTOM CLEARANCE(JORN TECH)": "CUSTOM CLEARANCE",
    "TRUCK CHARGE(JORN TECH)": "TRUCK CHARGE",
    "FUEL SURCHARGE(JORN TECH)": "FUEL SURCHARGE",
    "CFS CHG(DONGSHIN)": "CFS CHG",
    "CUSTOM CLEARANCE+CFS+DO(FROM DONGSHIN'S W/H)DONGSHIN": "CUSTOM CLEARANCE+CFS+DO",
    "TRUCK CHARGE(DONGSHIN)": "TRUCK CHARGE",
    "BRIDGE TOLL FEE(DONGSHIN)": "BRIDGE TOLL FEE",
    "FUEL SURCHARGE(DONGSHIN)": "FUEL SURCHARGE",
}
DESCRIPTION_ALIASES: Dict[str, Dict[str, str]] = {
    "KH01_OPL_USD": _KH01_DESC_ALIASES,
    "YJE_TATA": _TATA_DESC_ALIASES,
    "HANDAL": _HANDAL_DESC_ALIASES,
    "YUSEN": _YUSEN_DESC_ALIASES,
    "TIMES_CARGO": _TIMES_CARGO_DESC_ALIASES,
    "MM02": _MM02_DESC_ALIASES,
}


def _normalize_descriptions(key: Optional[str], rows: List[Dict]) -> None:
    """依 DESCRIPTION_ALIASES 原地合併同義品名；沒有對照表的供應商不受影響。"""
    aliases = DESCRIPTION_ALIASES.get(key)
    if not aliases:
        return
    for row in rows:
        desc = row.get("description")
        if desc in aliases:
            row["description"] = aliases[desc]

# 完整欄位順序 (輸出 Excel 用，對應使用者最新範本的欄位順序：
# INVOICE DATE, INVOICE NO, SUPPLIER, CONSIGNEE, Description, AMOUNT, VAT,
# Order No., Arrive Date, on board date, B/L NO., MBL NO., Port of Loading,
# Port of discharge, Volume, Vessel, Container no., Shipper, 檔名)
# 注意：file_name (檔名) 不是從帳單擷取出來的值，是轉檔時的來源檔名
# (由呼叫端在輸出前填進每一列，見 app.py/verify_app.py 的 __supplier_label
# 同一處)，所以不放進 HEADER_FIELD_CODES/ITEM_FIELD_CODES，不影響
# parse_xxx()、compare_rows()、quality_score() 等既有邏輯。
FIELD_CODES: List[str] = [
    "invoice_date", "invoice_no", "supplier", "consignee", "description",
    "amount", "vat", "order_no", "arrive_date", "onboard_date", "bl_no",
    "mbl_no", "port_of_loading", "port_of_discharge", "volume", "vessel",
    "container_no", "shipper", "file_name",
]

# 標準欄位裡「值的語意是日期」的欄位（不管哪個供應商，parse_xxx() 吐出來
# 的字串格式可能不一樣，但這三欄的值都代表一個日期）。使用者要求：轉檔
# 結果 Excel 裡這幾欄一律要是「真正的 Excel 日期儲存格」(不是純文字)，
# 顯示成 "Aug-10-2026" 這種「英文月縮寫-日-年」格式，見 _coerce_to_date()/
# DATE_DISPLAY_NUMBER_FORMAT。
DATE_FIELD_CODES: Tuple[str, ...] = ("invoice_date", "arrive_date", "onboard_date")

# Excel 自訂數字格式字串：mmm=英文月份縮寫 (Jan/Feb/…)、dd=兩位數日、
# yyyy=四位數年，用減號分隔，對應使用者要求的顯示方式 "Aug-10-2026"。
DATE_DISPLAY_NUMBER_FORMAT = "mmm-dd-yyyy"

DISPLAY_HEADERS: Dict[str, str] = {
    "invoice_date":      "INVOICE DATE\n發票日期",
    "invoice_no":        "INVOICE NO\n發票號碼",
    "supplier":          "SUPPLIER\n供應商名稱",
    "consignee":         "CONSIGNEE\n集團公司名稱",
    "description":       "Description\n費用名稱",
    "amount":            "AMOUNT\n金額",
    "vat":               "VAT\n稅額",
    "order_no":          "Order No.",
    "arrive_date":       "Arrive Date\n到達日",
    "onboard_date":      "on board date\n開船日",
    "bl_no":             "B/L NO.\n提單號碼",
    "mbl_no":            "MBL NO.\n主提單號碼",
    "port_of_loading":   "Port of Loading\n啟運港",
    "port_of_discharge": "Port of discharge\n目的港",
    "volume":            "Volume\n材積",
    "vessel":             "Vessel\n船名",
    "container_no":      "Container no.\n貨櫃號碼",
    "shipper":           "Shipper\n出貨方",
    "file_name":         "檔名",
}


# ---------------------------------------------------------------------------
# 2. PDF 文字擷取 (可調參數，供迴圈嘗試不同設定用)
# ---------------------------------------------------------------------------

# 掃描檔 (沒有文字層的 PDF，例如 DHL 帳單是掃描件轉存的 PDF) OCR 快取：
# key 是 (pdf_path, page_index)，value 是 OCR 出來的文字。OCR 本身不受
# pdfplumber_kwargs (x_tolerance 等只對「有文字層」的 PDF 有意義) 影響，
# find_best_extraction() 會用不同的 kwargs 重複呼叫這支函式最多 20 次，
# 用快取避免同一頁被重複 OCR 20 次、白白浪費時間。
_OCR_TEXT_CACHE: Dict[Tuple[str, int], str] = {}
# OCR 快取上限 (每頁約數 KB 文字)：批次跑很久也不會無限制長大 (2026-11-03)
_OCR_CACHE_LIMIT = 2000
_OCR_CACHE_LOCK = threading.Lock()

# 中文供應商 (CH07 等) 專用的語言包，只在下面的「補 OCR」用，不動全域
# _OCR_LANG：試過把 chi_sim/chi_tra 加進全域常數，結果一堆跟中文無關的
# 供應商 (BD/CH100/DHL/DHL_EXPRESS_VN) 準確率大幅下降 (2026-12-28 實測，
# tesseract 同時載入 4 種語言字典，辨識行為整個改變，不是單純多一份字典
# 輔助而已)。
_CN_OCR_LANG = "eng+chi_sim+chi_tra"
_OCR_CN_TEXT_CACHE: Dict[Tuple[str, int], str] = {}

# OCR 硬碟快取 (2026-11-06)：同一份掃描檔第二次以後 (重跑回歸、重新轉檔、規則修正後重跑) 不用再 OCR。
# 鍵值 = 檔案路徑 + 大小 + 修改時間 + 模式 + 頁碼。改了 OCR 前處理時把 _OCR_DISK_VERSION 加一，舊快取就不會再用。
# 只存「有辨識出文字」的結果：OCR 失敗 (空字串) 不存，避免暫時性錯誤被永久記住。
# 關閉：環境變數 INVOICE_OCR_DISK_CACHE=0；位置：INVOICE_OCR_CACHE_DIR (預設 使用者資料夾\.invoice_ocr_cache)。
_OCR_DISK_VERSION = "4"  # 2026-12-28：_OCR_LANG 加裝 chi_sim/chi_tra 後發現傷其他供應商，退回 eng+vie，舊快取要失效重新 OCR
_OCR_DISK_ON = os.environ.get("INVOICE_OCR_DISK_CACHE", "1") != "0"
_OCR_DISK_DIR = os.environ.get("INVOICE_OCR_CACHE_DIR") or os.path.join(
    os.path.expanduser("~"), ".invoice_ocr_cache")


def _disk_ocr_path(pdf_path: str, mode: str, page_index: int) -> Optional[str]:
    try:
        st = os.stat(pdf_path)
    except OSError:
        return None
    ident = f"{_OCR_DISK_VERSION}|{os.path.abspath(pdf_path)}|{st.st_size}|{st.st_mtime_ns}|{mode}|{page_index}"
    digest = hashlib.sha1(ident.encode("utf-8")).hexdigest()
    return os.path.join(_OCR_DISK_DIR, digest[:2], digest + ".json")


def _disk_ocr_get(pdf_path: str, mode: str, page_index: int):
    """讀硬碟快取；沒有或讀取失敗回傳 None (呼叫端照常 OCR)。"""
    if not _OCR_DISK_ON:
        return None
    path = _disk_ocr_path(pdf_path, mode, page_index)
    if not path or not os.path.exists(path):
        return None
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)["v"]
    except Exception:  # noqa: BLE001  快取檔壞掉就當作沒有
        return None


def _disk_ocr_put(pdf_path: str, mode: str, page_index: int, value) -> None:
    """寫硬碟快取 (先寫暫存檔再 rename，多個程序同時寫不會寫壞)。寫入失敗不影響擷取。"""
    if not _OCR_DISK_ON:
        return
    path = _disk_ocr_path(pdf_path, mode, page_index)
    if not path:
        return
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        tmp = f"{path}.{os.getpid()}.{threading.get_ident()}.tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump({"v": value}, f, ensure_ascii=False)
        os.replace(tmp, path)
    except Exception:  # noqa: BLE001
        pass


def _cache_put(cache: Dict, key, value) -> None:
    """寫入 OCR 快取；超過上限就丟掉最早放進去的一筆 (dict 保持插入順序)。"""
    with _OCR_CACHE_LOCK:
        cache[key] = value
        while len(cache) > _OCR_CACHE_LIMIT:
            cache.pop(next(iter(cache)), None)


def _ocr_page_text(pdf_path: str, page_index: int, page) -> str:
    """對「沒有文字層」的單一頁面做 OCR，回傳辨識出來的文字。

    掃描件常常整頁被掃描成歪的或轉了 90/180/270 度 (例如 DHL 帳單第 2 頁)，
    直接 OCR 轉錯方向的圖片只會得到亂碼，所以先用 pytesseract 的方向偵測
    (image_to_osd) 抓出建議的旋轉角度，轉正後再正式辨識文字。方向偵測本身
    有時會失敗 (太乾淨的圖、文字太少)，失敗就當作不用轉直接 OCR，不要讓
    整個擷取流程掛掉。
    """
    cache_key = (pdf_path, page_index)
    cached = _OCR_TEXT_CACHE.get(cache_key)
    if cached is not None:
        return cached
    disk = _disk_ocr_get(pdf_path, "hi300", page_index)
    if disk is not None:
        _cache_put(_OCR_TEXT_CACHE, cache_key, disk)
        return disk

    text = ""
    if _OCR_AVAILABLE:
        try:
            image = page.to_image(resolution=300).original
            try:
                osd = pytesseract.image_to_osd(image)
                m = re.search(r"Rotate:\s*(\d+)", osd)
                rotate_by = int(m.group(1)) if m else 0
            except Exception:
                rotate_by = 0
            if rotate_by:
                # 方向偵測會誤判：MAERSK 掃描 Faktur Pajak (04002500040780943) 正的頁被判
                # 轉 180 度，轉過去只讀到亂碼。兩個方向都算 OCR 平均信心，取高的
                rotated = image.rotate(-rotate_by, expand=True)
                if _ocr_confidence(image) > _ocr_confidence(rotated):
                    rotate_by = 0
                else:
                    image = rotated
            text = pytesseract.image_to_string(image, lang=_OCR_LANG) or ""
        except Exception:
            text = ""

    _cache_put(_OCR_TEXT_CACHE, cache_key, text)
    if text.strip():
        _disk_ocr_put(pdf_path, "hi300", page_index, text)
    return text


def _ocr_page_text_cn(pdf_path: str, page_index: int, page) -> str:
    """眼 _ocr_page_text() 一樣，但用中文語言包 (_CN_OCR_LANG)。只在整份 PDF
    用 eng+vie 完全辨識不出任何供應商時 (見 extract_pages_from_pdf()) 當第二
    次嘗試，才會呼叫到，不影響其他供應商既有的辨識結果。"""
    cache_key = (pdf_path, page_index)
    cached = _OCR_CN_TEXT_CACHE.get(cache_key)
    if cached is not None:
        return cached
    disk = _disk_ocr_get(pdf_path, "cnhi400", page_index)
    if disk is not None:
        _cache_put(_OCR_CN_TEXT_CACHE, cache_key, disk)
        return disk

    text = ""
    if _OCR_AVAILABLE:
        try:
            image = page.to_image(resolution=400).original
            text = pytesseract.image_to_string(image, lang=_CN_OCR_LANG, config="--psm 3") or ""
        except Exception:
            text = ""

    _cache_put(_OCR_CN_TEXT_CACHE, cache_key, text)
    if text.strip():
        _disk_ocr_put(pdf_path, "cnhi400", page_index, text)
    return text


def _ocr_confidence(image) -> float:
    """tesseract 逐字信心的平均值 (0~100)。轉錯方向的圖約 20 出頭，正的約 35 以上。"""
    data = pytesseract.image_to_data(image, output_type=pytesseract.Output.DICT)
    confs = [float(c) for c, w in zip(data["conf"], data["text"]) if w.strip() and float(c) >= 0]
    return sum(confs) / len(confs) if confs else 0.0


# 掃描檔省算力 (使用者規定，所有供應商適用)：掃描頁先用低解析度、不做轉向
# 偵測快速 OCR；認得出是帳單頁的才用 _ocr_page_text() 高解析度重做，其他頁
# (提單、條款、領料單等附件) 直接用低解析度的文字。
_OCR_FAST_DPI = 150
_OCR_FAST_CACHE: Dict[Tuple[str, int], Tuple[str, bool]] = {}


def _ocr_page_fast(pdf_path: str, page_index: int, page) -> Tuple[str, bool]:
    """低解析度 OCR，回傳 (文字, 是否轉向)。轉向的頁 (例如 DHL 第 2 頁) 低解析度
    讀出來是亂碼、判斷不了，呼叫端一律改用高解析度。"""
    cache_key = (pdf_path, page_index)
    cached = _OCR_FAST_CACHE.get(cache_key)
    if cached is not None:
        return cached
    disk = _disk_ocr_get(pdf_path, "fast150", page_index)
    if disk is not None:
        result = (disk[0], bool(disk[1]))
        _cache_put(_OCR_FAST_CACHE, cache_key, result)
        return result
    result = ("", False)
    if _OCR_AVAILABLE:
        try:
            result = _fast_ocr_image(page.to_image(resolution=_OCR_FAST_DPI).original)
        except Exception:
            result = ("", False)
    _cache_put(_OCR_FAST_CACHE, cache_key, result)
    if result[0].strip():
        _disk_ocr_put(pdf_path, "fast150", page_index, [result[0], result[1]])
    return result


def _fast_ocr_image(image) -> Tuple[str, bool]:
    """低解析度影像 OCR，回傳 (文字, 是否轉向)。只做 tesseract，不碰 pdfplumber，
    可以放在執行緒裡跑。"""
    text = pytesseract.image_to_string(image, lang=_OCR_LANG) or ""
    rotated = False
    # 轉向偵測每頁約 1 秒，比低解析度 OCR 還貴：只有讀出來像亂碼的頁才做
    if _looks_garbled(text):
        try:
            m = re.search(r"Rotate:\s*(\d+)", pytesseract.image_to_osd(image))
            rotated = bool(m and int(m.group(1)))
        except Exception:
            rotated = False
    return text, rotated


# 低解析度 OCR 的執行緒數 (一半實體核心)。tesseract 是另外開的程序，執行緒之間
# 不會互相卡住 (pytesseract 等待子程序時會釋放 GIL)。
_OCR_THREADS = max(1, (os.cpu_count() or 2) // 2)


def _prefetch_fast_ocr(pdf_path: str, page_indexes: List[int]) -> None:
    """掃描頁的低解析度 OCR 用多執行緒同時跑，結果放進 _OCR_FAST_CACHE，之後
    呼叫 _ocr_page_fast() 直接命中快取。分工：頁面渲染在主執行緒依序做
    (pdfium 不保證多執行緒安全，平行渲染曾造成 DSV 無訊息中止)，tesseract
    OCR 才平行 (它是另外開的程序)。分批渲染，不會同時把全部頁面影像放進記憶體。
    個別頁失敗就略過，之後仍由循序路徑處理。"""
    todo = [i for i in page_indexes if (pdf_path, i) not in _OCR_FAST_CACHE]
    if len(todo) < 2 or not _OCR_AVAILABLE:
        return
    batch = _OCR_THREADS * 2
    try:
        with ThreadPoolExecutor(max_workers=_OCR_THREADS) as executor, \
                pdfplumber.open(pdf_path) as pdf:
            for start in range(0, len(todo), batch):
                images = []
                for i in todo[start:start + batch]:
                    try:
                        images.append((i, pdf.pages[i].to_image(resolution=_OCR_FAST_DPI).original))
                    except Exception:
                        pass
                ocr = executor.map(lambda item: _fast_ocr_image(item[1]), images)
                for (i, _), res in zip(images, ocr):
                    _cache_put(_OCR_FAST_CACHE, (pdf_path, i), res)
    except Exception:
        pass


_OCR_PSM_CACHE: Dict[Tuple[str, int, int], str] = {}
# 指定 psm 的頁用 400 dpi：GALUH 掃描帳單在 300 dpi 會把 117.580.000 讀成
# 417.580.000、整欄金額讀不到 (使用者 2026-10-25 要求掃描檔也要到等級高)
_OCR_PSM_DPI = 400


def _ocr_page_with_psm(pdf_path: str, page_index: int, psm: int, contrast: bool = False,
                        threshold: bool = False, lang: Optional[str] = None) -> str:
    """用指定的版面分析模式 (tesseract --psm) 高解析度重新 OCR 一頁。例如
    GALUH 的金額欄跟費用名稱分得很開，預設模式會漏掉整欄金額，psm 6 (整頁
    當成一個文字區塊) 才讀得到。供應商用 register_supplier(ocr_psm=6) 指定。
    threshold：手寫註記/打勾/畫線蓋在印刷字上面時 (顏色通常比印刷黑字淺)，
    灰階+自動對比還是讀不乾淨，二值化 (黑白閾值 130，只留深色印刷字，淺色
    手寫痕跡變白) 常常才讀得到 (2026-11-21 抽查 DHL_VN FEB.2026 有人工核章
    劃記的帳單)。
    lang (可選)：預設 None 用全域 _OCR_LANG (eng+vie)；中國供應商帳單是純
    中文表格時 (例如 CH02 格式 B/C) 傳 _CN_OCR_LANG，psm 6 才能把「幣種/
    費用明細/單價/總價」這種多欄表格逐列讀對 (2026-12-28 實測：psm 3 會把
    整欄項目名稱、整欄金額分開讀成兩段，列與列對不起來)。"""
    lang = lang or _OCR_LANG
    cache_key = (pdf_path, page_index, psm, contrast, threshold, lang)
    cached = _OCR_PSM_CACHE.get(cache_key)
    if cached is not None:
        return cached
    text = ""
    if _OCR_AVAILABLE:
        try:
            with pdfplumber.open(pdf_path) as pdf:
                image = pdf.pages[page_index].to_image(resolution=_OCR_PSM_DPI).original
            if threshold:
                image = image.convert("L").point(lambda x: 0 if x < 130 else 255, "1")
            elif contrast:
                # 灰階 + 自動對比 (contrast=True)：見 invoice_text() 的自我檢查
                from PIL import ImageOps
                image = ImageOps.autocontrast(image.convert("L"))
            text = pytesseract.image_to_string(image, lang=lang, config=f"--psm {psm}") or ""
        except Exception:
            text = ""
    _cache_put(_OCR_PSM_CACHE, cache_key, text)
    return text


def invalidate_ocr_cache(pdf_path: str) -> None:
    """清掉這份 PDF 的 OCR 快取 (記憶體 + 硬碟)，強制下次重新辨識。

    硬碟快取的設計本來就不存「OCR 完全失敗」(空字串) 的結果，避免暫時性
    錯誤被永久記住；但沒有涵蓋「OCR 只辨識出一部分」(非空字串，但漏了
    其中幾段) 的狀況，一旦發生就會被永久快取、每次重新轉檔都讀到同一份
    不完整的結果 (2026-11-22 VN04 DHL_EXPRESS_VN：合併多筆 AWB 的掃描帳單，
    批次處理 (同時處理 4 份) 下 OCR 偶爾漏讀其中幾段，結果被快取住，稽核
    一直不過，重新轉檔也沒用)。用途：金額稽核沒過時，呼叫這支清掉快取，
    讓 assess_pdf() 可以重新 OCR 一次再稽核。"""
    for cache in (_OCR_TEXT_CACHE, _OCR_FAST_CACHE, _OCR_ENHANCED_TEXT_CACHE, _OCR_CN_TEXT_CACHE):
        for k in [k for k in cache if k[0] == pdf_path]:
            cache.pop(k, None)
    for k in [k for k in _OCR_PSM_CACHE if k[0] == pdf_path]:
        _OCR_PSM_CACHE.pop(k, None)
    abspath = os.path.abspath(pdf_path)
    for cache in (_PAGES_CACHE, _CUSTOM_PAGES_CACHE, _FORCE_OCR_PAGES_CACHE):
        for k in [k for k in cache if k[0] == abspath]:
            cache.pop(k, None)
    try:
        with pdfplumber.open(pdf_path) as pdf:
            page_count = len(pdf.pages)
    except Exception:
        page_count = 0
    for i in range(page_count):
        for mode in ("hi300", "fast150", "enh300", "cnhi400"):
            disk_path = _disk_ocr_path(pdf_path, mode, i)
            if disk_path and os.path.exists(disk_path):
                try:
                    os.remove(disk_path)
                except OSError:
                    pass


def limited_pages(pdf):
    """抽樣/診斷用：環境變數 INVOICE_MAX_PAGES (例如 50) 有設定時只讀前 N 頁
    (使用者 2026-10-28：超過 50 頁的 PDF 抽樣時只跑約 50 頁)。正式轉檔不設定，讀整份。"""
    limit = os.environ.get("INVOICE_MAX_PAGES", "").strip()
    return pdf.pages[:int(limit)] if limit.isdigit() and int(limit) > 0 else pdf.pages


def _scanned_page_indexes(pdf_path: str) -> List[int]:
    """沒有文字層的頁 (掃描頁)。"""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            return [i for i, p in enumerate(limited_pages(pdf)) if not (p.extract_text() or "").strip()]
    except Exception:
        return []


def _looks_garbled(text: str) -> bool:
    """OCR 文字像亂碼：有一定字數，但「3 個字母以上的英文字」不到一半 (轉向頁
    讀出來多是 "S3XV1"、"O6L'E" 這種片段)。"""
    tokens = text.split()
    if len(tokens) < 20:
        return False
    words = sum(1 for t in tokens if re.fullmatch(r"[A-Za-z]{3,}[.,:;]?", t))
    return words / len(tokens) < 0.5


def _page_needs_full_ocr(fast: Tuple[str, bool]) -> bool:
    """要用高解析度重做的頁：轉向的頁 (低解析度判斷不了)，以及低解析度就認得
    出供應商或抬頭是 Faktur Pajak 的頁 (擷取與稅務發票判斷要用)。"""
    text, rotated = fast
    key = detect_supplier(text)
    if key and SUPPLIER_REGISTRY.get(key, {}).get("page_text"):
        # 這家供應商的 page_text 會自己 OCR (例如 CargoWise 掃描頁用 400 dpi)，
        # 偵測用低解析度就夠，不要再多做一次高解析度 (YUSEN 29 頁省約 50 秒)
        return rotated
    return (rotated or key is not None
            or text.upper().lstrip().startswith("FAKTUR PAJAK"))


def extract_text_from_pdf(pdf_path: str, **pdfplumber_kwargs) -> str:
    """讀取 PDF 全部頁面文字並合併成一個字串。

    帳單大多是「可編輯 PDF」，pdfplumber 可以直接抓到文字層。若遇到沒有
    文字層的掃描檔 (例如某一頁整頁都是圖片)，該頁會改用 OCR (見
    _ocr_page_text()) 辨識文字，不用另外設定，系統會自動判斷每一頁要不要
    用 OCR。

    pdfplumber_kwargs 轉給 page.extract_text()，例如 x_tolerance、
    y_tolerance、layout。不同供應商/不同份 PDF 的版面留白不盡相同，同一組
    參數不一定每份都是最佳解，因此開放參數化，讓 find_best_extraction()
    可以多試幾組，挑出效果最好的。

    全文 = 各頁文字 (extract_pages_from_pdf()) 用換行合併，兩者共用同一份
    快取，同一份 PDF 不管先呼叫哪一支都只解析一次。
    """
    return "\n".join(extract_pages_from_pdf(pdf_path, **pdfplumber_kwargs))


_OCR_ENHANCED_TEXT_CACHE: Dict[Tuple[str, int], str] = {}


def _ocr_page_text_enhanced(pdf_path: str, page_index: int, page) -> str:
    """跟 _ocr_page_text() 一樣會先偵測/校正旋轉角度，但額外先把圖片轉成
    灰階 + 自動對比 (PIL ImageOps.autocontrast) 再做 OCR。

    實測這組前處理可以明顯降低數字誤判的機率 (例如 HANDAL 掃描版帳單原本
    OCR 常把 "14" 誤讀成 "44"，加上這個前處理後正確率明顯提升)。只給
    force_ocr=True 的供應商用獨立的函式/快取，不影響 _ocr_page_text()
    原本給『沒有文字層』的一般掃描件供應商 (例如 DHL) 使用的既有行為。
    """
    cache_key = (pdf_path, page_index)
    cached = _OCR_ENHANCED_TEXT_CACHE.get(cache_key)
    if cached is not None:
        return cached
    disk = _disk_ocr_get(pdf_path, "enh300", page_index)
    if disk is not None:
        _cache_put(_OCR_ENHANCED_TEXT_CACHE, cache_key, disk)
        return disk

    text = ""
    if _OCR_AVAILABLE:
        try:
            image = page.to_image(resolution=300).original
            try:
                osd = pytesseract.image_to_osd(image)
                m = re.search(r"Rotate:\s*(\d+)", osd)
                rotate_by = int(m.group(1)) if m else 0
            except Exception:
                rotate_by = 0
            if rotate_by:
                image = image.rotate(-rotate_by, expand=True)
            image = ImageOps.autocontrast(image.convert("L"))
            text = pytesseract.image_to_string(image, lang=_OCR_LANG) or ""
        except Exception:
            text = ""

    _cache_put(_OCR_ENHANCED_TEXT_CACHE, cache_key, text)
    if text.strip():
        _disk_ocr_put(pdf_path, "enh300", page_index, text)
    return text


_FORCE_OCR_PAGES_CACHE: "OrderedDict[tuple, List[str]]" = OrderedDict()
_FORCE_OCR_PAGES_CACHE_SIZE = 8


def extract_pages_from_pdf_force_ocr(pdf_path: str) -> List[str]:
    """跟 extract_pages_from_pdf() 類似，但『不管 pdfplumber 有沒有抓到文字
    層，每一頁一律強制用 OCR 辨識』，不看文字層內容。

    用途：少數供應商的 PDF 雖然有文字層 (不是空白)，但那個文字層本身就是
    亂碼 (字型編碼有問題，數字/字母會被讀錯，例如 "3,892,040" 被讀成
    "3,g92,o4o"，8 被讀成 g、0 被讀成 o)。一般流程 (extract_pages_from_pdf())
    只在『文字層完全是空白』時才會改用 OCR，遇到這種『有文字層但是亂碼』
    的狀況不會觸發，會悄悄把錯誤的數字寫進 Excel，不會有任何警告。

    第一次發現這個狀況的供應商是 HANDAL (PT. Handal Mandiri Transindo) 的
    掃描版帳單。透過 register_supplier(..., force_ocr=True) 讓特定供應商
    一律呼叫這個函式，不受一般『先試文字層』的邏輯影響；其他供應商不受
    影響。

    ⚠️ 同一家供應商可能同時有「真正掃描的版型」跟「原生可編輯 PDF 的版型」
    兩種帳單 (HANDAL 就是這樣：月結單是掃描件，但部分單張發票是乾淨的
    原生 PDF，完全沒有文字層亂碼問題)。如果整頁都強制 OCR，乾淨版型反而
    會被 OCR 的版面重新切行方式搞亂 (OCR 看到的是『渲染後的圖片』，欄位
    斷行方式跟 pdfplumber 原生文字層不一樣，容易把不同欄位的文字黏在一起)。
    因此這裡逐頁判斷：只有『整頁幾乎被一張大圖片蓋住』(page.images 裡有
    覆蓋面積 >= 90% 頁面的圖片，也就是真正的掃描頁) 才強制 OCR；沒有這種
    滿版圖片的頁面 (原生文字 PDF) 一律直接用 pdfplumber 的文字層，不做
    OCR，避免把乾淨版型的文字搞亂。

    這支函式不吃 pdfplumber_kwargs (OCR 不受 x_tolerance/y_tolerance 影響)，
    但呼叫端 (find_best_extraction() 嘗試多組參數、audit_invoice_totals())
    一次轉檔仍會呼叫好幾次，每次結果必定相同；整份結果直接快取，不用每次
    都重新開檔、逐頁判斷是不是掃描頁 (HANDAL 2026-11-16 實測：改之前一份
    PDF 轉檔要重複做滿版判斷 6 次，改完只做 1 次，每次省約 0.5 秒)。
    """
    key = _pages_cache_key(pdf_path, {})
    if key in _FORCE_OCR_PAGES_CACHE:
        _FORCE_OCR_PAGES_CACHE.move_to_end(key)
        return list(_FORCE_OCR_PAGES_CACHE[key])
    pages_text = []
    with pdfplumber.open(pdf_path) as pdf:
        for i, page in enumerate(limited_pages(pdf)):
            if _page_is_scanned_image(page):
                text = _ocr_page_text_enhanced(pdf_path, i, page)
            else:
                text = page.extract_text() or ""
            pages_text.append(text)
    _FORCE_OCR_PAGES_CACHE[key] = pages_text
    while len(_FORCE_OCR_PAGES_CACHE) > _FORCE_OCR_PAGES_CACHE_SIZE:
        _FORCE_OCR_PAGES_CACHE.popitem(last=False)
    return list(pages_text)


def _page_is_scanned_image(page, coverage_threshold: float = 0.9) -> bool:
    """判斷這一頁是不是『整頁被一張掃描圖片蓋住』(真正的掃描件)，而不是
    『原生文字 PDF 單純也有插圖』。用頁面裡最大那張圖片的面積占頁面總面積
    的比例來判斷，預設 90% 以上才算掃描頁。"""
    try:
        page_area = float(page.width) * float(page.height)
        if page_area <= 0:
            return False
        for im in page.images:
            img_w = float(im.get("x1", 0)) - float(im.get("x0", 0))
            img_h = float(im.get("y1", 0)) - float(im.get("y0", 0))
            if img_w <= 0 or img_h <= 0:
                continue
            if (img_w * img_h) / page_area >= coverage_threshold:
                return True
    except Exception:
        return False
    return False


# 同一份 PDF 在一次轉檔裡會被讀好幾次 (擷取 parse_invoice_pdf()、金額稽核
# audit_invoice_totals()、稅務發票判斷 standalone_tax_invoice_owner()、
# multi_page 供應商逐頁擷取)。pdfplumber 解析是整個流程最慢的一步 (實測
# MAERSK 每份約 180ms，佔總時間 4 成以上是在重複解析)，所以把每頁文字快取
# 起來，同一份 PDF 只解析一次。只留最近幾份，批次處理上萬份也不會佔記憶體；
# key 含檔案修改時間與大小，同一路徑換成別的檔案 (例如網頁上傳的暫存檔)
# 不會讀到舊內容。
_PAGES_CACHE: "OrderedDict[tuple, List[str]]" = OrderedDict()
_PAGES_CACHE_SIZE = 8


def _pages_cache_key(pdf_path: str, pdfplumber_kwargs: Dict) -> tuple:
    try:
        st = os.stat(pdf_path)
        identity = (st.st_mtime_ns, st.st_size)
    except OSError:
        identity = None
    kwargs = tuple(sorted((k, repr(v)) for k, v in pdfplumber_kwargs.items()))
    return os.path.abspath(pdf_path), identity, kwargs


def _stamp_only_scan(page, text: str) -> bool:
    """整頁掃描圖上只疊了少量文字層，當成掃描頁 OCR。例：OPL "JKTHCSE2510070J" 只有蓋章
    "CFS-CFS HCM-12"；"HARDASES跨月份更新帳單" 只有打字的 MESSR (273 字)。
    文字少於 300 字，而且有一張圖片蓋住 90% 以上的頁面。2026-10-30 抽樣 350 份 PDF
    (印尼 Top15 + 越南，每家 20 份)，其他供應商沒有一頁符合，不會多做 OCR。"""
    if len(text.strip()) >= 300:
        return False
    area = float(page.width * page.height) or 1.0
    return any((img["x1"] - img["x0"]) * (img["bottom"] - img["top"]) / area >= 0.9
               for img in page.images)


def _remap_symbol_font_pua(text: str) -> str:
    """部分供應商的 PDF 用了把字元編碼位移到 Private Use Area 的符號字型
    (碼位 = 0xF000 + 原始 ASCII 碼，例如 'D' 0x44 變成 U+F044)，pdfplumber
    會原樣讀出這些碼位，肉眼看起來像空白、detect_supplier() 也比對不到任何
    關鍵字。整頁文字大半落在這個位移範圍 (U+F020~U+F07E) 時才換回原本的
    ASCII；正常文件不會用到這個區段，換回來不影響其他供應商。
    (2026-11-10 抽樣 VN04 DHL-VNPT「IB TARIFF OF DHL SERVICES」月結單)
    """
    if not text:
        return text
    shifted = sum(1 for ch in text if 0xF020 <= ord(ch) <= 0xF07E)
    if shifted < len(text) * 0.5:
        return text
    return "".join(chr(ord(ch) - 0xF000) if 0xF020 <= ord(ch) <= 0xF07E else ch for ch in text)


def extract_pages_from_pdf(pdf_path: str, **pdfplumber_kwargs) -> List[str]:
    """跟 extract_text_from_pdf() 一樣，但個別回傳『每一頁』的文字 (不合併成
    一個字串)。給 multi_page 供應商 (一份 PDF 裡有好幾張各自獨立的發票，
    一頁一張) 逐頁辨識/擷取用。同樣會對沒有文字層的頁面自動改用 OCR。

    Excel 帳單 (見 is_spreadsheet()) 回傳每個「顯示中」工作表的文字，第一
    段以 SHEET_TEXT_MARK 開頭，detect_supplier() 據此只比對 Excel 供應商。
    """
    if is_spreadsheet(pdf_path):
        return [sheet_text(name, rows) for name, rows in read_spreadsheet(pdf_path).sheets]

    key = _pages_cache_key(pdf_path, pdfplumber_kwargs)
    if key in _PAGES_CACHE:
        _PAGES_CACHE.move_to_end(key)
        return list(_PAGES_CACHE[key])

    pages_text = []
    with pdfplumber.open(pdf_path) as pdf:
        scanned = []
        for i, page in enumerate(limited_pages(pdf)):
            text = _remap_symbol_font_pua(page.extract_text(**pdfplumber_kwargs) or "")
            if not text.strip() or _stamp_only_scan(page, text):
                scanned.append(i)
                text = ""
            pages_text.append(text)
            # 頁數多的 PDF (例如 388 頁) 不釋放快取會佔用數 GB 記憶體，讀完一頁就釋放
            # (需要時 pdfplumber 會再解析；只有掃描頁之後的 OCR 會再用到頁面物件)
            if not (i in scanned) and hasattr(page, "flush_cache"):
                page.flush_cache()
        text_key = detect_supplier("\n".join(pages_text)) if scanned and len(scanned) < len(pages_text) else None
        if text_key and SUPPLIER_REGISTRY.get(text_key, {}).get("page_text"):
            # 文字層已經認得出供應商，而且這家的 page_text 會自己 OCR 掃描頁：
            # 這裡不用再 OCR (掃描頁留空字串，由 supplier_pages() 補上)
            scanned = []
        entry = SUPPLIER_REGISTRY.get(text_key, {}) if text_key else {}
        if entry.get("ocr_attachments") is False and entry.get("invoice_page") \
                and any(t.strip() and entry["invoice_page"](t) for t in pages_text):
            # 文字層已經有帳單頁，掃描頁只是附件 (見 register_supplier 的 ocr_attachments)：
            # 不 OCR，留空字串
            scanned = []
        if scanned:
            # 沒有文字層的掃描頁：先低解析度，認得出是帳單頁的再高解析度重做；
            # 低解析度一頁都認不出 (例如整份掃歪) 時全部用高解析度，跟以前一樣
            _prefetch_fast_ocr(pdf_path, scanned)
            fast = {i: _ocr_page_fast(pdf_path, i, pdf.pages[i]) for i in scanned}
            full = [i for i in scanned if _page_needs_full_ocr(fast[i])]
            if not any(detect_supplier(fast[i][0]) for i in scanned):
                full = scanned
            for i in scanned:
                pages_text[i] = (_ocr_page_text(pdf_path, i, pdf.pages[i]) if i in full
                                 else fast[i][0])
            if not any(detect_supplier(pages_text[i]) for i in scanned):
                # eng+vie 完全辨識不出任何供應商：可能是中文帳單 (CH07 等)，
                # 加中文語言包重試一次。只在這裡才用中文 OCR，不影響其他
                # 供應商已經辨識成功的結果 (2026-12-28)。
                cn_text = {i: _ocr_page_text_cn(pdf_path, i, pdf.pages[i]) for i in scanned}
                if any(detect_supplier(cn_text[i]) for i in scanned):
                    for i in scanned:
                        pages_text[i] = cn_text[i]

    _PAGES_CACHE[key] = pages_text
    while len(_PAGES_CACHE) > _PAGES_CACHE_SIZE:
        _PAGES_CACHE.popitem(last=False)
    return list(pages_text)


# ---------------------------------------------------------------------------
# 2b. Excel 帳單 (越南供應商常用 Excel 對帳表請款，不是 PDF)
# ---------------------------------------------------------------------------
# 只讀「顯示中」的工作表：供應商常把舊的工作副本 (例如 "(2)"、"CHECK XE"、
# "THEO BG"、"gốc") 隱藏起來留在同一個檔案裡，那些不是這次請款的內容。
# Excel 供應商用 register_supplier(..., sheet_parse=..., sheet_totals=...)
# 註冊：detect 一樣吃文字 (sheet_text() 的結果)，parse/稽核則直接拿結構化
# 的儲存格 (SheetBook)，不用從文字再切欄位。

SPREADSHEET_SUFFIXES = (".xlsx", ".xlsm", ".xls")
# Excel 帳單轉成的文字開頭會帶這個標記，detect_supplier() 看到就只比對
# Excel 供應商 (避免 PDF 供應商的關鍵字，例如備註欄的 "DHL"，誤判)
SHEET_TEXT_MARK = "[[SPREADSHEET]]"


class SheetBook:
    """一份 Excel 帳單：file_name 檔名、sheets [(工作表名稱, 列資料)] (只含
    顯示中的工作表；列資料是各儲存格的值，日期為 datetime)。"""

    def __init__(self, path: str, sheets: List[Tuple[str, List[list]]]):
        self.path = path
        self.file_name = os.path.basename(path)
        self.sheets = sheets


def is_spreadsheet(path) -> bool:
    return str(path).lower().endswith(SPREADSHEET_SUFFIXES)


_BOOK_CACHE: "OrderedDict[tuple, SheetBook]" = OrderedDict()


def read_spreadsheet(path: str) -> SheetBook:
    """讀 Excel 帳單的顯示中工作表 (xlsx/xls 都支援，用 python-calamine)。
    跟 PDF 一樣快取最近幾份，擷取、稽核、驗證時不會重複讀檔。"""
    from python_calamine import CalamineWorkbook, SheetVisibleEnum

    key = _pages_cache_key(path, {})
    if key in _BOOK_CACHE:
        _BOOK_CACHE.move_to_end(key)
        return _BOOK_CACHE[key]
    wb = CalamineWorkbook.from_path(path)
    sheets = []
    for meta in wb.sheets_metadata:
        if meta.visible != SheetVisibleEnum.Visible:
            continue
        rows = wb.get_sheet_by_name(meta.name).to_python(skip_empty_area=False)
        sheets.append((meta.name, rows))
    book = SheetBook(path, sheets)
    _BOOK_CACHE[key] = book
    while len(_BOOK_CACHE) > _PAGES_CACHE_SIZE:
        _BOOK_CACHE.popitem(last=False)
    return book


def sheet_text(name: str, rows: List[list]) -> str:
    """工作表轉成文字 (每列一行，儲存格用 ' | ' 隔開)，給 detect/驗證/顯示用。"""
    lines = [f"{SHEET_TEXT_MARK} [{name}]"]
    for row in rows:
        cells = [str(v).strip() for v in row if v not in (None, "")]
        if cells:
            lines.append(" | ".join(cells))
    return "\n".join(lines)


def excel_formula_issues(path: str) -> Optional[List[Dict]]:
    """檢查 Excel 帳單 (xlsx) 顯示中工作表的合計公式：欄位自己的直向
    =SUM(X3:X259) 範圍，有沒有漏掉下面的明細列 (例如明細到第 277 列，合計
    只加到第 259 列)。回傳問題清單 (同一列、同一個漏算範圍的欄合併成一筆)：
      {"sheet", "row", "end", "last", "formula", "missing": {欄: 漏算金額}}
    .xls 舊格式讀不到公式，回傳 None (呼叫端顯示「無法檢查」)。"""
    if not str(path).lower().endswith((".xlsx", ".xlsm")):
        return None
    from openpyxl import load_workbook as _load
    from openpyxl.utils import column_index_from_string

    # 公式前面可能有多餘的 "+" (例 '=+SUM(AB3:AB6)')，跟同一列其他欄的
    # '=SUM(...)' 不一致也要認得出來 (2026-11-23 RỒNG Á CHÂU POU PHONG：
    # AB8 用 '=+SUM(AB3:AB6)' 漏掉最後一列，其他欄都是 SUBTOTAL 到最後一列)
    sum_re = re.compile(r"^=\+?SUM\(\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)\)$", re.I)
    values = dict(read_spreadsheet(path).sheets)
    wb = _load(path, read_only=True, data_only=False)
    issues: List[Dict] = []
    try:
        for ws in wb.worksheets:
            if ws.sheet_state != "visible" or ws.title not in values:
                continue
            filled: Dict[str, List[int]] = {}   # 欄 -> 有內容的列號
            sums = []                           # (列, 欄, 起, 迄, 公式)
            formulas: Dict[Tuple[int, str], str] = {}   # (列, 欄) -> 公式
            for row in ws.iter_rows():
                for cell in row:
                    v = getattr(cell, "value", None)
                    if v is None or v == "":
                        continue
                    col = cell.column_letter
                    filled.setdefault(col, []).append(cell.row)
                    if isinstance(v, str) and v.startswith("="):
                        formulas[(cell.row, col)] = v.replace(" ", "")
                    m = sum_re.match(v) if isinstance(v, str) else None
                    if m and m.group(1).upper() == m.group(3).upper() == col:
                        sums.append((cell.row, col, int(m.group(2)), int(m.group(4)), v))
            grid = values[ws.title]
            grouped: Dict[tuple, Dict] = {}
            for f_row, col, start, end, formula in sums:
                data_rows = [r for r in filled.get(col, []) if start <= r < f_row]
                last = max(data_rows, default=end)
                if last <= end:
                    continue
                c = column_index_from_string(col) - 1
                missing = 0.0
                for r in range(end + 1, last + 1):
                    v = grid[r - 1][c] if r - 1 < len(grid) and c < len(grid[r - 1]) else None
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        missing += v
                g = grouped.setdefault((f_row, end, last), {
                    "sheet": ws.title, "row": f_row, "end": end, "last": last,
                    "formula": formula, "missing": {}})
                g["missing"][col] = missing
            issues.extend(grouped.values())
            issues.extend(_rate_total_issues(ws.title, formulas, sums, grid))
            issues.extend(_row_gap_issues(ws.title, formulas, grid))
            issues.extend(_row_double_count_issues(ws.title, formulas, grid))
            issues.extend(_embedded_subtotal_issues(ws.title, sums, grid))
            issues.extend(_hardcoded_total_issues(ws.title, formulas, sums, grid))
            issues.extend(_hardcoded_row_total_issues(ws.title, formulas, grid))
            issues.extend(_col_start_gap_issues(ws.title, sums, grid))
            # 公式沒有存計算結果 (用程式產生、沒在 Excel 開過的 xlsx)：讀不到金額，
            # 使用者 2026-10-27 規定標 ERROR
            blank = [f"{col}{r}" for (r, col) in formulas
                     if (lambda v: v is None or v == "")(
                         grid[r - 1][column_index_from_string(col) - 1]
                         if r - 1 < len(grid) and column_index_from_string(col) - 1 < len(grid[r - 1])
                         else None)]
            # 少數公式本來就算出空白 (=IF(…,"",…))：一半以上的公式都沒有值才算
            if len(blank) >= 3 and len(blank) * 2 >= len(formulas):
                issues.append({"kind": "uncached", "sheet": ws.title, "cells": blank})
            # 公式參照已刪除的欄/列，變成 #REF! 錯誤 (2026-11-23 RỒNG Á CHÂU FCL-ADC
            # MAR.26：P13 '=RF!#REF!'，連帶拖累 P18 '=SUM(P2:P16)' 整欄合計也變成
            # #REF!)：這種壞公式快取的值是空字串，不是文字 "#REF!"
            # (python_calamine 讀出來是 '')，要從公式文字本身判斷
            ref_err = [f"{col}{r}" for (r, col), v in formulas.items() if "#REF!" in v.upper()]
            if ref_err:
                issues.append({"kind": "ref_error", "sheet": ws.title, "cells": ref_err})
    finally:
        wb.close()
    return issues


# 合計列用「同一列其他欄 × 稅率」算的公式，例如 E360 '=D360*8%'
_RATE_RE = re.compile(r"^=\+?(?:ROUND\()?\$?([A-Z]{1,3})\$?(\d+)\*([\d.]+%?)", re.I)


def _rate_total_issues(sheet: str, formulas: Dict[Tuple[int, str], str],
                       sums: List[tuple], grid: List[list]) -> List[Dict]:
    """合計列的稅額用「淨額合計 × 稅率」算 (=D360*8%)，不是加總明細稅額：
    明細有一列沒填稅額 (例如 E357 空白、D357 有金額) 時，合計稅額就跟
    明細加總對不上。回傳 {"kind": "rate", "sheet", "row", "col", "formula",
    "detail_sum", "total", "blank": [沒填稅額的儲存格]}。"""
    from openpyxl.utils import column_index_from_string

    def num(r, c):
        v = grid[r - 1][c] if r - 1 < len(grid) and c < len(grid[r - 1]) else None
        return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None

    issues = []
    sum_range = {(r, col): (start, end) for r, col, start, end, _f in sums}
    for (f_row, col), formula in formulas.items():
        m = _RATE_RE.match(formula)
        if not m or int(m.group(2)) != f_row or m.group(1).upper() == col:
            continue
        base = m.group(1).upper()
        if (f_row, base) not in sum_range:
            continue                      # 只看合計列 (淨額欄是 =SUM 的那一列)
        start, end = sum_range[(f_row, base)]
        c, b = column_index_from_string(col) - 1, column_index_from_string(base) - 1
        if all(num(r, c) is None for r in range(start, end + 1)):
            # 明細列在這一欄完全沒有稅額：是表格旁的手算格，不是帳單的稅額欄
            # (使用者 2026-10-28：DWIHARTA "rekap 202602" P293 =+N293*11% 不算帳單內容)
            continue
        detail = sum(num(r, c) or 0 for r in range(start, end + 1))
        total = num(f_row, c)
        if total is None or abs(total - detail) <= 1:
            continue
        blank = [f"{col}{r}" for r in range(start, end + 1)
                 if num(r, b) and num(r, c) is None and (r, col) not in formulas]
        issues.append({"kind": "rate", "sheet": sheet, "row": f_row, "col": col,
                       "formula": formula, "detail_sum": detail, "total": total,
                       "blank": blank, "start": start, "end": end})
    return issues


# 每列合計 (橫向) 只加一段欄位 + 幾個單格，例如 AI3 '=SUM(AC3:AH3)+AA3'。
# 單格也可能寫在 SUM 前面 (2026-11-23 RỒNG Á CHÂU IKEA EXPORT：Z9 '=R9+SUM(T9:Y9)')，
# 所以前後都要接受 "+單格"。
_ROW_SUM_RE = re.compile(
    r"^=\+?((?:\$?[A-Z]{1,3}\$?\d+\+)*)SUM\(\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)\)"
    r"((?:\+\$?[A-Z]{1,3}\$?\d+)*)$", re.I)
# 費用欄表頭 (漏在合計左邊的欄要是費用欄才算)；數量/重量/費率類的欄不算
_FEE_HEADER_RE = re.compile(r"FEE|CHARGE|PH[IÍ]|FREIGHT|CUSTOM|SURCHARGE|TRUCKING|SERVICE", re.I)
# FEET (貨櫃呎數，例如 40) 含有 "FEE"，不是費用，要排除 (PSS 2026-10-31：F 欄 40 被當成漏算費用)
_NOT_FEE_HEADER_RE = re.compile(r"KG|CBM|WEIGHT|QTY|QUANTITY|RATE|%|DATE|NGÀY|\bNO\b|SỐ|CONT|20'|40'|FEET", re.I)


def _row_gap_issues(sheet: str, formulas: Dict[Tuple[int, str], str], grid: List[list]) -> List[Dict]:
    """每列合計公式漏了費用欄 (2026-10-29 RỒNG Á CHÂU 抽樣：FCL 表 AI '=SUM(AC:AH)+AA'
    漏 Z extra custom sheet、AB SERVICE FEE；LCL 表 AW '=SUM(AL:AV)' 漏 AK TRUCKING FEE)：
    該列的合計就少算這幾欄。漏的欄要有金額，且是：(a) 公式範圍中間沒被加到的欄，
    或 (b) 緊接在範圍左邊、表頭是費用名稱的欄。同一張表、同一欄、同一組漏算欄合併成一筆：
    {"kind": "row_gap", "sheet", "col", "formula", "rows": [列號], "missing": {欄: 漏算金額}}。"""
    from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl

    def num(r, c):
        v = grid[r - 1][c - 1] if r - 1 < len(grid) and c - 1 < len(grid[r - 1]) else None
        return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None

    def header(c, before):
        for r in range(min(before, 10) - 1, 0, -1):
            v = grid[r - 1][c - 1] if r - 1 < len(grid) and c - 1 < len(grid[r - 1]) else None
            if isinstance(v, str) and v.strip():
                return v.strip()
        return ""

    # 每一列被公式用到的欄 (同列的 TOTAL 欄可能把合計欄漏的費用加回去，例如
    # '=AL3+AD3+AB3'，那就不是漏算)。只算「加法」用途：乘/除 (例如 VAT 欄
    # '=AK3*0.08' 只是拿 AK 算稅額，AK 本身並沒有被算進任何總額) 不算
    # (2026-11-23 RỒNG Á CHÂU POU SUNG IM "LCL+LOCAL - IMPORT" 答案：AW3
    # '=SUM(AL3:AV3)' 漏掉左邊 AK (TRUCKING FEE)，因為 AV3 '=AK3*0.08' 引用
    # 了 AK，以前誤判成「AK 已經被加進別的欄」而沒有列出來)
    used: Dict[int, set] = {}
    for (r, own), f in formulas.items():
        u = f.upper()
        cols = set()
        for a, ra, b, rb in re.findall(r"\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)", u):
            if int(ra) == r == int(rb):
                cols |= set(range(ci(a), ci(b) + 1))
        for m in re.finditer(r"(?<![A-Z:$])\$?([A-Z]{1,3})\$?(\d+)(?![\d:])", u):
            a, ra = m.group(1), m.group(2)
            if int(ra) != r:
                continue
            if u[:m.start()].endswith(("*", "/")) or u[m.end():].startswith(("*", "/")):
                continue
            cols.add(ci(a))
        used.setdefault(r, {})[ci(own)] = cols

    grouped: Dict[tuple, Dict] = {}
    for (f_row, col), formula in formulas.items():
        m = _ROW_SUM_RE.match(formula)
        if not m or int(m.group(3)) != f_row or int(m.group(5)) != f_row:
            continue
        refs = set(range(ci(m.group(2).upper()), ci(m.group(4).upper()) + 1))
        refs |= {ci(re.sub(r"[\d$+]", "", t).upper()) for t in m.group(1).split("+") if t}
        refs |= {ci(re.sub(r"[\d$+]", "", t).upper()) for t in m.group(6).split("+") if t}
        lo, hi = min(refs), max(refs)
        gaps = [j for j in range(lo, hi + 1) if j not in refs
                and not _NOT_FEE_HEADER_RE.search(header(j, f_row))]
        j = lo - 1
        while j >= 1 and num(f_row, j) is not None and _FEE_HEADER_RE.search(header(j, f_row)) \
                and not _NOT_FEE_HEADER_RE.search(header(j, f_row)):
            gaps.append(j)
            j -= 1
        elsewhere = set().union(*(cs for own, cs in used.get(f_row, {}).items() if own != ci(col)))
        missing = {gl(j): num(f_row, j) for j in sorted(gaps) if num(f_row, j) and j not in elsewhere}
        if not missing:
            continue
        key = (col, tuple(missing))
        g = grouped.setdefault(key, {"kind": "row_gap", "sheet": sheet, "col": col,
                                     "formula": formula, "rows": [], "missing": {}})
        g["rows"].append(f_row)
        for c, v in missing.items():
            g["missing"][c] = g["missing"].get(c, 0.0) + v
    return list(grouped.values())


def _row_double_count_issues(sheet: str, formulas: Dict[Tuple[int, str], str],
                             grid: list) -> List[Dict]:
    """同一列有兩個橫向 SUM 公式，範圍大的那個把範圍小的那個 (本身也是公式) 也
    算進去：範圍小的明細被加了兩次 (一次是原始值，一次是小 SUM 的結果又被
    算進大 SUM)，總額變成接近兩倍 (2026-11-23 VN21 ORIENTAL_USD 抽查 POUYUEN
    T11-2025：U18 '=SUM(H18:T18)'，範圍內 T18 本身是 '=SUM(J18:S18)'，
    J~S 的明細因此被算了兩次，180 變成 360)。這是 _embedded_subtotal_issues()
    的橫向版本 (那個檢查的是同一欄、不同列；這裡是同一列、不同欄)。回傳
    {"kind": "row_double_count", "sheet", "row", "outer_cell", "outer_formula",
    "inner_cell", "inner_formula", "extra"}。"""
    from openpyxl.utils import column_index_from_string as ci

    def num(r, c):
        v = grid[r - 1][c - 1] if r - 1 < len(grid) and c - 1 < len(grid[r - 1]) else None
        return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None

    by_row: Dict[int, List[tuple]] = {}
    for (r, col), f in formulas.items():
        m = _ROW_SUM_RE.match(f)
        if not m or int(m.group(3)) != r or int(m.group(5)) != r:
            continue
        by_row.setdefault(r, []).append((col, ci(m.group(2).upper()), ci(m.group(4).upper()), f))

    issues = []
    for r, entries in by_row.items():
        for outer_col, o_start, o_end, outer_f in entries:
            for inner_col, i_start, i_end, inner_f in entries:
                if inner_col == outer_col:
                    continue
                inner_idx = ci(inner_col)
                if not (o_start <= inner_idx <= o_end and o_start <= i_start and i_end <= o_end):
                    continue
                extra = sum(num(r, c) or 0 for c in range(i_start, i_end + 1))
                if extra:
                    issues.append({"kind": "row_double_count", "sheet": sheet, "row": r,
                                   "outer_cell": f"{outer_col}{r}", "outer_formula": outer_f,
                                   "inner_cell": f"{inner_col}{r}", "inner_formula": inner_f,
                                   "extra": extra})
    return issues


def _embedded_subtotal_issues(sheet: str, sums: list, grid: list) -> List[Dict]:
    """合計公式的 SUM 範圍裡夾了一列小計 (這一列本身就是範圍內其他列的加總)，
    小計被重複算進最終合計，總額變成接近兩倍 (2026-11-18 SAIGON_TRANSPORT
    "File RAF AIR" 抽樣：F81 '=SUM(F13:F79)'，範圍內第 64 列本身是 F13:F63
    的小計，F81 算出來的總額變成正確值的 2 倍)。回傳
    {"kind": "embedded_subtotal", "sheet", "row", "col", "formula",
    "subtotal_row", "subtotal_value"}。"""
    from openpyxl.utils import column_index_from_string

    issues = []
    for f_row, col, start, end, formula in sums:
        c = column_index_from_string(col) - 1
        vals = {}
        for r in range(start, end + 1):
            v = grid[r - 1][c] if r - 1 < len(grid) and c < len(grid[r - 1]) else None
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                vals[r] = v
        if len(vals) < 4:
            continue   # 列太少時，某一列剛好等於其他列加總的機率不低，不算這個檢查
        total_all = sum(vals.values())
        for r, v in vals.items():
            rest = total_all - v
            # 數量/件數欄常常是個位數小整數，剛好等於其他列加總只是巧合
            # (2026-11-18 抽樣 RONG_A_CHAU/VINH_HUNG_LONG 誤判：小計只有 0~5)。
            # 金額欄的小計通常是四位數以上，拉高門檻排除這種巧合
            if rest >= 1000 and abs(v - rest) <= 1:
                issues.append({"kind": "embedded_subtotal", "sheet": sheet, "row": f_row,
                               "col": col, "formula": formula, "subtotal_row": r,
                               "subtotal_value": v})
                break
    return issues


def _hardcoded_total_issues(sheet: str, formulas: Dict[Tuple[int, str], str],
                            sums: list, grid: list) -> List[Dict]:
    """合計列裡同一列其他欄都是 SUM 公式，這一欄卻是寫死的數字，且跟同一
    範圍的明細加總不符 (2026-11-18 SAIGON_TRANSPORT POUYUEN T03/T04 抽樣：
    Local Charge 欄的合計是兩個月份共用的同一個舊數字，沒有跟著當月資料
    更新)。回傳 {"kind": "hardcoded_total", "sheet", "row", "col", "value",
    "detail_sum", "start", "end"}。"""
    from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl

    issues = []
    by_row: Dict[int, List[tuple]] = {}
    for f_row, col, start, end, formula in sums:
        by_row.setdefault(f_row, []).append((col, start, end))
    for f_row, siblings in by_row.items():
        if len(siblings) < 2:
            continue   # 至少兩欄都用公式，才夠篤定這一列是合計列
        sibling_cols = {ci(c) for c, _, _ in siblings}
        cmin, cmax = min(sibling_cols), max(sibling_cols)
        start = min(s for _, s, _ in siblings)
        end = max(e for _, _, e in siblings)
        for c in range(cmin, cmax + 1):
            if c in sibling_cols:
                continue
            col = gl(c)
            if (f_row, col) in formulas:
                continue   # 這欄自己也有公式，不是我們要找的「寫死數字」
            v = grid[f_row - 1][c - 1] if f_row - 1 < len(grid) and c - 1 < len(grid[f_row - 1]) else None
            if not isinstance(v, (int, float)) or isinstance(v, bool):
                continue
            detail = sum(
                grid[r - 1][c - 1] for r in range(start, end + 1)
                if r - 1 < len(grid) and c - 1 < len(grid[r - 1])
                and isinstance(grid[r - 1][c - 1], (int, float))
                and not isinstance(grid[r - 1][c - 1], bool))
            if abs(v - detail) > 1:
                issues.append({"kind": "hardcoded_total", "sheet": sheet, "row": f_row, "col": col,
                               "value": v, "detail_sum": detail, "start": start, "end": end})
    return issues


def _hardcoded_row_total_issues(sheet: str, formulas: Dict[Tuple[int, str], str],
                                grid: List[list]) -> List[Dict]:
    """同一欄在別的列都是「橫向」列加總公式 (例 '=SUM(X5:AE5)')，這一列卻是
    寫死的數字 (通常是 0)，跟這一列自己的費用加總對不上 (2026-11-23 RỒNG Á
    CHÂU POU PHONG T2.2026 "NHAP FCL DOT 1" 答案：AG5 寫死 0，同一欄其他列
    都是公式；這一列 X5/Y5 本身有金額，合計卻漏算成 0，整張發票的列合計
    因此少了這一列)。這是 _hardcoded_total_issues() 的橫向版本 (那個檢查的
    是「直向」SUM 欄合計被同一列寫死的數字取代；這裡反過來，是「橫向」
    列合計欄被同一欄某幾列寫死的數字取代)。回傳 {"kind": "hardcoded_row_total",
    "sheet", "row", "col", "value", "detail_sum", "start_col", "end_col"}。"""
    from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl

    def num(r, c):
        v = grid[r - 1][c - 1] if r - 1 < len(grid) and c - 1 < len(grid[r - 1]) else None
        return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None

    by_col: Dict[str, List[tuple]] = {}
    for (r, col), f in formulas.items():
        m = _ROW_SUM_RE.match(f)
        if m and int(m.group(3)) == r and int(m.group(5)) == r:
            by_col.setdefault(col, []).append((r, ci(m.group(2).upper()), ci(m.group(4).upper())))
    issues = []
    for col, entries in by_col.items():
        if len(entries) < 2:
            continue   # 至少兩列都用公式，才夠篤定這一欄本來應該每列都是公式
        own = ci(col)
        offsets = {(own - s, own - e) for _, s, e in entries}
        if len(offsets) != 1:
            continue   # 每列參照範圍的相對位置不一致，不夠篤定，跳過
        off_start, off_end = next(iter(offsets))
        rows_with_formula = {r for r, _, _ in entries}
        lo, hi = min(rows_with_formula), max(rows_with_formula)
        for r in range(lo, hi + 1):
            if r in rows_with_formula or (r, col) in formulas:
                continue
            v = num(r, own)
            if v is None:
                continue
            start_c, end_c = own - off_start, own - off_end
            detail = sum(num(r, c) or 0 for c in range(start_c, end_c + 1))
            if detail and abs(v - detail) > 1:
                issues.append({"kind": "hardcoded_row_total", "sheet": sheet, "row": r, "col": col,
                               "value": v, "detail_sum": detail,
                               "start_col": gl(start_c), "end_col": gl(end_c)})
    return issues


def _col_start_gap_issues(sheet: str, sums: list, grid: list) -> List[Dict]:
    """同一個合計列裡，各欄 SUM 範圍理應從同一列開始，這一欄卻從更晚的列
    開始，漏算開頭幾列 (2026-11-23 RỒNG Á CHÂU AIR-ADC JUL.25：M48
    '=SUM(M5:M46)'，同一列其他欄都是 '=SUM(X2:X46)'，M 欄漏算第 2~4 列的
    SERVICE FEE)。這是現有「SUM 範圍漏掉後面幾列」檢查的對稱版本 (漏掉
    前面幾列)。回傳 {"kind": "col_start_gap", "sheet", "row", "col",
    "formula", "expected_start", "start", "missing": {欄: 漏算金額}}。"""
    from openpyxl.utils import column_index_from_string

    issues = []
    by_row: Dict[int, List[tuple]] = {}
    for f_row, col, start, end, formula in sums:
        by_row.setdefault(f_row, []).append((col, start, end, formula))
    for f_row, siblings in by_row.items():
        if len(siblings) < 2:
            continue   # 至少兩欄都用公式，才夠篤定這幾欄的起始列應該一致
        min_start = min(s for _, s, _, _ in siblings)
        for col, start, end, formula in siblings:
            if start <= min_start:
                continue
            c = column_index_from_string(col) - 1
            missing = 0.0
            for r in range(min_start, start):
                v = grid[r - 1][c] if r - 1 < len(grid) and c < len(grid[r - 1]) else None
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    missing += v
            if missing:
                issues.append({"kind": "col_start_gap", "sheet": sheet, "row": f_row, "col": col,
                               "formula": formula, "expected_start": min_start, "start": start,
                               "missing": {col: missing}})
    return issues


def format_formula_issue(issue: Dict) -> str:
    """公式問題 -> 說明文字 (給驗證異常、轉檔總表、查驗結果用)。"""
    if issue.get("kind") == "col_start_gap":
        missing = issue["missing"][issue["col"]]
        return (f"原帳單問題 (Excel 公式有誤)：[{issue['sheet'].strip()}] {issue['col']}{issue['row']} "
                f"用 {issue['formula']} 計算，同一列其他欄的合計都是從第 {issue['expected_start']} 列"
                f"開始，這一欄從第 {issue['start']} 列才開始，漏算第 "
                f"{issue['expected_start']}~{issue['start'] - 1} 列；漏算 {missing:,.2f}")
    if issue.get("kind") == "row_gap":
        rows = issue["rows"]
        where = f"第 {rows[0]} 列" if len(rows) == 1 else f"{len(rows)} 列 (例第 {rows[0]} 列)"
        amounts = "、".join(f"{c} 欄 {v:,.2f}" for c, v in issue["missing"].items())
        return (f"原帳單問題 (Excel 公式有誤)：[{issue['sheet'].strip()}] {issue['col']} 欄每列合計 "
                f"(例 {issue['formula']}) 漏加 {'/'.join(issue['missing'])} 欄，{where}的合計少算；"
                f"漏算 {amounts}")
    if issue.get("kind") == "uncached":
        cells = issue["cells"]
        return (f"原帳單問題 (Excel 公式沒有存計算結果)：[{issue['sheet'].strip()}] {len(cells)} 個公式"
                f"儲存格讀不到金額 (例 {'、'.join(cells[:3])})；請用 Excel 開啟後另存，再重新轉檔")
    if issue.get("kind") == "ref_error":
        cells = issue["cells"]
        return (f"原帳單問題 (Excel 公式有誤)：[{issue['sheet'].strip()}] {len(cells)} 個公式"
                f"儲存格參照已刪除的欄位/列，算出 #REF! 錯誤 (例 {'、'.join(cells[:3])})；"
                f"受影響的合計欄位少算")
    if issue.get("kind") == "rate":
        blank = "、".join(issue["blank"][:5]) + (" 等" if len(issue["blank"]) > 5 else "")
        col, start, end = issue["col"], issue.get("start"), issue.get("end")
        fix = f"，應為 =SUM({col}{start}:{col}{end})" if start and end else ""
        return (f"原帳單問題 (Excel 公式有誤)：[{issue['sheet'].strip()}] {col}{issue['row']} "
                f"用 {issue['formula']} 計算，不是加總明細稅額{fix}；合計 {issue['total']:,.2f}，"
                f"明細加總 {issue['detail_sum']:,.2f}，差額 {issue['total'] - issue['detail_sum']:,.2f}"
                + (f"；明細 {blank} 空白 (有淨額，沒有稅額)" if blank else ""))
    if issue.get("kind") == "embedded_subtotal":
        return (f"原帳單問題 (Excel 公式有誤)：[{issue['sheet'].strip()}] {issue['col']}{issue['row']} "
                f"用 {issue['formula']} 計算，範圍裡第 {issue['subtotal_row']} 列本身是上面明細列的"
                f"小計 ({issue['subtotal_value']:,.2f})，被這個公式重複加總進最終合計，"
                f"導致總額不正確")
    if issue.get("kind") == "row_double_count":
        return (f"原帳單問題 (Excel 公式有誤)：[{issue['sheet'].strip()}] {issue['outer_cell']} 用 "
                f"{issue['outer_formula']} 計算，範圍裡的 {issue['inner_cell']} 本身是 "
                f"{issue['inner_formula']}，裡面的明細被重複加總一次，多算 {issue['extra']:,.2f}")
    if issue.get("kind") == "hardcoded_total":
        diff = issue["value"] - issue["detail_sum"]
        return (f"原帳單問題 (Excel 公式有誤)：[{issue['sheet'].strip()}] {issue['col']}{issue['row']} "
                f"是寫死的數字 {issue['value']:,.2f}，不是公式，跟第 {issue['start']}~{issue['end']} "
                f"列明細加總 {issue['detail_sum']:,.2f} 不一致 (差額 {diff:,.2f})")
    if issue.get("kind") == "hardcoded_row_total":
        diff = issue["value"] - issue["detail_sum"]
        return (f"原帳單問題 (Excel 公式有誤)：[{issue['sheet'].strip()}] {issue['col']}{issue['row']} "
                f"是寫死的數字 {issue['value']:,.2f}，不是公式，跟同一列 {issue['start_col']}~"
                f"{issue['end_col']} 欄加總 {issue['detail_sum']:,.2f} 不一致 (差額 {diff:,.2f})")
    cols = list(issue["missing"])
    amounts = "、".join(f"{c} 欄 {v:,.2f}" for c, v in issue["missing"].items() if v)
    return (f"原帳單問題 (Excel 公式有誤)：[{issue['sheet'].strip()}] 第 {issue['row']} 列 "
            f"{'/'.join(cols)} 欄 (例 {issue['formula']}) 只加到第 {issue['end']} 列，"
            f"明細到第 {issue['last']} 列，第 {issue['end'] + 1}~{issue['last']} 列沒算進合計"
            + (f"；漏算 {amounts}" if amounts else "；漏算的儲存格都是空白，合計金額沒有少算"))


def formula_issue_harmless(issue: Dict) -> bool:
    """SUM 範圍比明細短，但漏算的儲存格在那幾欄都是空白或 0：合計金額是對的。
    使用者 2026-10-28 規定 (所有供應商)：這種只列 INFO，不扣分；有少算金額仍是 ERROR。"""
    return "missing" in issue and not any(issue["missing"].values())


# ---------------------------------------------------------------------------
# 2c. 非英文文字加英文備註 (使用者最高原則：擷取出來不是英文就要加英文翻譯)
# ---------------------------------------------------------------------------
# 只在「寫入轉檔結果 Excel」時套用 (跟日期格式一樣)，不改 parse 結果，比對
# 正確答案與回歸測試不受影響。比對用「去掉聲調、轉大寫」的文字；先套整句
# 對照，再套詞組對照；越南文沒有對照的部分至少附上去聲調拼音。新詞直接加進
# 下面兩個表即可。

# CONSIGNEE (集團公司名稱) 不加英文備註 (使用者 2026-10-27 規定)
TEXT_NOTE_FIELDS = ("supplier", "description", "port_of_loading",
                    "port_of_discharge", "shipper", "vessel")

# 整句對照 (公司名稱等)
_EN_FULL = {
    "CONG TY TNHH GIAO NHAN THUONG MAI RONG A CHAU":
        "Asia Dragon Forwarding Trading Company Limited",
    "CONG TY TNHH DICH VU GIAO NHAN VAN TAI VA THUONG MAI CONG THANH":
        "CONG THANH COMPANY LTD.",
    "CONG TY TRACH NHIEM HUU HAN POU SUNG VIET NAM": "POU SUNG VIETNAM COMPANY LIMITED",
    # CONG THANH 對帳單的額外費用說明 (DEC 欄)
    "10 KIEN HANG BI UOT HU HET GIAY, POUSUNG KHAC PHUC HAU QUA TOI DA CON PHAT SINH THEM "
    "63.5USD (TY GIA: 26.241 NGAY 15/1/2026). CONG THANH TRA PHI PHAT SINH NAY (SU DUNG "
    "INVOICE PSV0810666665 DE CAN TRU)":
        "10 packages got wet and the shoes were damaged; after Pousung's mitigation an extra "
        "63.5 USD remained (rate 26.241 on 15/1/2026). Cong Thanh pays this cost (offset "
        "against invoice PSV0810666665)",
    "XIN KIEM TAI KHO RIENG MAY CAT, MAY CANG LIEU : PS251205NO; VP26111Y11":
        "Request for inspection at a private warehouse for cutting and fabric-stretching "
        "machines: PS251205NO; VP26111Y11",
    "DE XUAT HAI QUAN KIEM MAY XUAT BAN TAI NHA MAY INV VP26110N3S ; PS251205NO":
        "Request for customs inspection at the factory of machines exported for sale, "
        "inv VP26110N3S; PS251205NO",
    "DIEU CHINH TO KHAI GIAM SO LUONG, SO KIEN, TRONG LUONG, TRI GIA...PSV0810686870":
        "Customs declaration amendment to reduce quantity, packages, weight and value... "
        "PSV0810686870",
    # VN02 VĨNH HƯNG LONG (拖車行) 費用名稱 (使用者 2026-11-09 答案)。這裡都是整句
    # (費用欄名稱本身就是完整的 description，不是夾在長句子裡的詞組)，用 _EN_FULL
    # 整句比對，避免用 _EN_PHRASES 片語比對時誤觸其他供應商裡恰好包含同一段文字的描述
    "CUOC VC TRONG TPHCM": "Trucking Freight - within HCMC",
    "CUOC VC NGOAI TPHCM": "Trucking Freight - outside HCMC",
    "CUOC VAN CHUYEN": "Trucking Freight",
    "CUOC VC": "Trucking Freight",
    "CUOC": "Trucking Freight",
    "BD NANG, HA": "Dispatch Fee",
    "BD NANG HA": "Dispatch Fee",
    "BDNH": "Dispatch Fee",
    "PHI NANG": "Lift-On Fee",
    "PHI HA": "Lift-Off Fee",
    # "PHÍ CHI HỘ" 表頭合併 NÂNG/HẠ 子表頭 (VN02 "CHI HỘ POU YUEN" 版面)：代墊吊櫃費，
    # 使用者 2026-11-20 指定英文備註 (不分 NÂNG/HẠ，跟 CUOC VC 系列一樣統一一個譯名)
    "PHI CHI HO NANG": "Disbursement Fee",
    "PHI CHI HO HA": "Disbursement Fee",
    "PHI HA SOM": "Early Lift-Off Fee",
    "PHI HA CONT SOM": "Early Lift-Off Fee",
    "PHI HA BAI SOM": "Early Lift-Off Fee",
    "HA BAI SOM": "Early Lift-Off Fee",
    "VSC": "Container Cleaning Fee",
    "PHI D/O VSC": "D/O & Container Cleaning Fee",
    "HO TRO PHI CO SO HA TANG": "Port Infrastructure Fee Support",
    "PTCC": "Container Weighing Surcharge",
    "CAN": "Container Weighing Fee",
    "PHU THU": "Container Weighing Surcharge",
    "PHU THU CAN CONTAINER": "Container Weighing Surcharge",
    "CHI HO CAN": "Container Weighing Fee - Paid on Behalf",
    "PHI NEO XE": "Detention Fee-Truck",
    # VN03 RỒNG Á CHÂU：CSHT 英文備註暫定寫法 (使用者 2026-11-09 答案；統一費用對照表
    # 沒有這個縮寫的項目，暫時維持原樣)
    "CSHT": "Port Infrastructure Fee",
    # VN06 BÌNH TÂN 費用名稱 (統一費用對照表，2026-11-11)
    "2%": "Invoice fee",
    "SO TIEN PHU THU": "Fuel Surcharge",
    # VN11 APL：整句剛好只是「Phí dịch vụ」時用這個 (覆蓋通用詞組 "Service fee"；
    # 其他供應商句子裡帶「dịch vụ」仍照通用詞組比對，不受影響)
    "PHI DICH VU": "Handling fee",
    # VN07 MAERSK (大檔 PDF，使用者 2026-11-09 答案；整句比對避免跟其他供應商片語誤觸)
    "PHI PHAT HANH FCR": "FCR Issuance Fee",
    "PHI CAU CANG": "Wharfage Fee",
    "PHI KHAI BAO TONG TRONG LUONG (VGM)": "VGM Declaration Fee",
    "PHI QUAN LY CHUNG TU": "Documentation Management Fee",
    # VN07 MAERSK VIỆT NAM (船公司代收頁)
    "PHI XEP DO HANG - CANG DI": "Origin Terminal Handling Charge",
    "PHI DICH VU HANG XUAT KHAU": "Export Service Fee",
    "PHI LUU CONG TEN NO - HANG XUAT": "Export Container Storage Fee",
    # VN10 KUEHNE + NAGEL 費用名稱 (統一費用對照表，2026-11-11；帳單上費用名稱後面的
    # 數字是供應商自己的費用代碼，固定接在名稱後面，整句比對)
    "PHI CO SO HA TANG CANG XUAT": "Port Infrastructure Fee-Export",
    "PHI DEM/DET - 415": "DEM/DET Fee",
    "PHI BIEN NHAN HANG DUONG BIEN - 215": "Cargo Receipt Fee",
    "PHI E-VGM - 347": "VGM Fee",
    "PHI KHAI MANIFEST TAI NOI DI": "Manifest Filing Fee-Origin",
    "PHI LAO VU TAI NOI DI": "Sercurity surcharge",
    "PHI LAM HANG LE - 428": "Handling Fee-LCL",
    "PHI LAM HANG NGOAI GIO - 411": "Overtime Handling Fee",
    "PHI LAM HANG TAI NOI DI": "Origin Handling Fee",
    "PHI LUU KHO HANG XUAT - 410": "Storage Fee-Export",
    "PHI SOI MAY": "X-ray Screening Fee",
    "PHI SAP XEP HANG XUAT - 417": "Cargo Arrangement Fee-Export",
    "PHI XEP DO TAI CANG DI - 400": "Terminal Handling Fee-Origin",
    # VN16 SONG TRIỀU 費用名稱 (統一費用對照表，2026-11-11；描述照抄表上欄名)
    "CUOC VC CHUA TANG": "Trucking Freight",
    "CUOC VAN CHUYEN CHUA TANG": "Trucking Freight",
    "NEO XE": "Detention Fee-Truck",
    "NEO": "Detention Fee-Truck",
    "PHI BOC XEP": "Loading/Unloading Fee",
    "PHI CAN": "Weighing Fee",
    "PHI KHAC": "Other Fee",
    "TROUBLE": "Trouble Fee",
    # 印尼供應商整句費用名稱 (2026-11-26，掃描印尼大表後新增)
    "DARI PENITIPAN KE PELABUHAN": "From storage to port",
}
# 詞組對照 (由長到短套用；越南文、印尼文常見帳單用語)
_EN_PHRASES = (
    # VN02 VĨNH HƯNG LONG 的 "PHÍ NEO XE (Truck Detention Fee) x N ngày" 是直接在
    # parse_xxx() 寫死備註 (位置在中間，不是句尾，english_note() 自動加不出來)，這裡
    # 用片語比對讓 english_note() 認得已經加過備註，不要再重複加一次
    ("PHI NEO XE", "Detention Fee-Truck"),
    # 越南 APL (VN11) 延滯費 "DET - Neo kho/nhà máy N ngày" (備註欄文字接在後面，
    # 統一費用對照表，2026-11-11)
    ("DET - NEO KHO", "Detention at Warehouse"),
    ("DET - NEO NHA MAY", "Detention at Factory"),
    # 越南文
    ("PHU PHI XANG DAU", "Fuel Surcharge"), ("PHI VAN CHUYEN", "Transportation fee"),
    # 越南 SAIGON_TRANSPORT (VN18) OBC 費用名稱 "Cước vận chuyển (OBC)" (2026-11-11)
    ("CUOC VAN CHUYEN", "Transportation fee"),
    ("PHI DICH VU", "Service fee"), ("PHAT SINH", "Additional Charge"),
    ("PT HA BAI SOM", "Early drop-off fee"), ("NANG HA", "Lift-On/Off Fee"),
    ("LUU BAI", "Storage"), ("LUU CONT", "Container detention"),
    ("VE SINH CONT", "Container cleaning"),
    # CONG THANH 額外費用項目
    ("XIN KIEM MAY TAI NHA MAY", "Machine inspection at factory request"),
    ("XIN KIEM NHA MAY", "Factory inspection request"),
    ("KHAI BAO MAY MOC", "Machinery declaration"), ("KIEM MAY MOC", "Machinery inspection"),
    ("KHAI BO SUNG", "Supplementary declaration"), ("DAN TEM", "Label sticking"),
    ("XIN GIU GAC VA DAN TEM", "Guard keeping and label sticking"),
    ("GIU GAC", "Guard keeping"),
    # 越南 DSV 費用名稱 (統一費用對照表，2026-11-11 更新；原為使用者 2026-10 答案
    # "Export Service Fee"/"Export Cargo Management Fee"，依對照表改成下列寫法)
    ("PHI LAO VU - HANG XUAT", "Terminal handling fee"),
    ("PHI QUAN LY HANG XUAT", "Cargo Management Fee-Export"),
    ("PHI KHAI BAO AMS", "AMS Filing Fee"), ("PHI VAN DON", "Bill of Lading Fee"),
    # 越南 ORIENTAL (VN14) PDF 電子發票費用名稱 (使用者 2026-11-10 答案)：原文已經帶英文
    # 備註的三項 (D/O Fee、CFS、THC) 讓 english_note() 認得已經加過，不要重複加；"PHI XEP
    # DO TAI CANG" 要放在比較籠統的 "PHI XEP DO" (MOL 費用) 前面，才不會被那條先比對掉
    ("PHI CHUNG TU", "D/O Fee"), ("PHI KHO BAI", "CFS"), ("PHI XEP DO TAI CANG", "THC"),
    ("PHI PHU TROI HANG NHAP", "Import Surcharge"),
    # 越南 MOL 費用名稱
    ("PHI NIEM CHI", "Seal Fee"), ("PHI KHAI AFR", "AFR Filing Fee"),
    ("PHI XEP DO", "Terminal Handling / Loading-Unloading Fee"), ("PHI LAM HANG", "Handling Fee"),
    ("PHI SOI HANG", "X-ray Screening Fee"), ("PHI PHAT HANH VAN DON", "B/L Issuance Fee"),
    ("PHI VGM", "VGM Fee"), ("PHI CFS", "CFS Fee"), ("PHI THC", "Terminal Handling Charge"),
    # 越南 MOL LOGISTICS 空運 Debit Note 費用名稱 (VN09，使用者 2026-11-10 答案)
    ("PHI VAN DON HANG KHONG", "Air Waybill Fee"), ("PHI AMS", "AMS Filing Fee"),
    ("PHI SOI CHIEU", "X-ray Screening Fee"),
    # 越南 APL (VN11) 費用名稱 (統一費用對照表，2026-11-11 更新；櫃型/天數等後綴照原文
    # 接在英文後面)
    ("PHI SAP XEP HANG LE", "Handling Fee-LCL"),
    ("PHI SAP XEP HANG NGUYEN CONG-TO-NO", "Handling Fee-FCL"),
    ("PHI QUAN LY VAN TAI HANG HOA", "Freight Management Fee"),
    ("PHI GIAY CHUNG NHAN NHAN HANG", "Forwarder Cargo Receipt (FCR) Fee"),
    ("PHI NIEM PHONG CHI", "Seal Fee"),
    ("PHI DIEU HANH BEN BAI CHO HANG LE", "Terminal Handling Fee-LCL"),
    ("PHI DIEU HANH BEN BAI CONG-TO-NO", "Terminal Handling Fee-FCL"),
    ("PHI KHAI BAO TRONG LUONG HANG HOA", "VGM Declaration Fee"),
    ("PHI VAN DON HANG MAY BAY", "Air Waybill Fee"),
    ("PHI KHAI BAO HANG HOA THEO HE THONG AMS", "AMS Filing Fee"),
    ("PHI SOI HANG MAY BAY", "X-ray Screening Fee"),
    ("PHI DIEU HANH BEN BAI HANG MAY BAY", "Terminal Handling Fee-Air"),
    ("PHI KHAC (THU HO/ CHI HO KH)", "Forwarder Handling Charge"),
    ("PHI LUU BAI", "Storage Fee"), ("PHI NGOAI GIO", "Overtime Fee"),
    ("PHI DIEU HANH BEN BAI CHO NGUYEN CONG-TO-NO", "Terminal Handling Fee-FCL"),
    ("PHU PHI HA TANG CANG BIEN", "Seaport Infrastructure Surcharge"),
    ("PHI DIEN GIAO HANG", "Telex Release Fee"),
    # 越南 MAERSK (VN07) 費用名稱 (使用者 2026-11-06 答案)
    ("PHI XEP DO HANG HOA", "Cargo Handling Fee-CFS"), ("PHI NIEM CHI HANG TAU", "Seal Fee-Carrier"),
    ("PHI CHUNG TU - CANG DI", "Documentation Fee-Origin"),
    ("PHI DICH VU QUAN LY KHACH HANG", "Customer Service Management Fee"),
    ("PHI XEP DO CONTAINER TAI CANG DI", "Container Handling Fee-Origin"),
    ("THUE 8% VAT", "VAT 8%"), ("THUE 10% VAT", "VAT 10%"),
    # 越南 VN16 SONG TRIỀU Cont 表「PHÍ NÂNG/PHÍ HẠ/PHÍ CÂN (SHĐ ...)」後面接憑證號碼，
    # 用詞組比對 (統一費用對照表，2026-11-11)
    ("SO TIEN % TANG", "Freight Charges Increase (%)"),
    ("PHI NANG", "Lift-On Fee"), ("PHI HA", "Lift-Off Fee"), ("PHI CAN", "Weighing Fee"),
    # 印尼文
    ("TOTAL BIAYA EKSTERNAL", "Total external cost"), ("TOTAL BIAYA REIMBURSEMENT",
                                                       "Total reimbursement cost"),
    ("BIAYA LOKASI BELUM OPEN", "Location-not-yet-open fee"),
    ("BIAYA SEGEL CONTAINER", "Container seal fee"), ("BIAYA SEWA MOBIL", "Car rental fee"),
    ("BIAYA PENUMPUKAN", "Storage (stacking) fee"), ("BIAYA LOLO", "LOLO fee"),
    ("BIAYA EXTERNAL", "External cost"), ("BIAYA EKSTERNAL", "External cost"),
    ("JASA TRANSPORTASI", "Transportation service"), ("JASA PPJK", "Customs broker (PPJK) service"),
    ("JASA HANDLING", "Handling service"), ("GUDANG FEE", "Warehouse fee"),
    ("FIAT DOKUMEN", "Document approval"), ("ADMINISTRASI", "Administration"),
    ("MATERAI", "Stamp duty"), ("NON PPH", "excl. income tax (PPh)"),
    ("BIAYA", "Fee"), ("JASA", "Service"), ("GUDANG", "Warehouse"),
    # 印尼文詞組 (2026-11-26，掃描印尼大表 TATA HARMONI/DWIHARTA 等供應商後新增)
    ("PERUSAHAAN BONGKAR MUAT", "Stevedoring Company"),
    ("TERMINAL PETIKEMAS", "Container Terminal"),
    ("BEDA KEMASAN", "Packaging Discrepancy"),
    ("MUAT 2 TEMPAT", "Loading at 2 Locations"),
    ("MUAT 3 TEMPAT", "Loading at 3 Locations"),
    ("PENGIRIMAN BARANG", "Shipment of Goods"),
    ("PANGIRIMAN BARANG", "Shipment of Goods"),
    ("BONGKARAN", "Unloading"), ("BONGKAR", "Unload"),
    ("KEMASAN", "Packaging"), ("TERLAMBAT", "Late"), ("BANDARA", "Airport"),
    ("PEMBATALAN", "Cancellation"), ("SEGEL", "Seal"), ("LOKAL", "Local"),
    ("FISIK", "Physical"), ("SPPB", "Goods Release Approval (SPPB)"),
)
_EN_PHRASE_RES = tuple((re.compile(rf"(?<![A-Z]){re.escape(k)}(?![A-Z])"), v)
                       for k, v in sorted(_EN_PHRASES, key=lambda kv: -len(kv[0])))


def _strip_tones(text: str) -> str:
    import unicodedata
    text = text.replace("Đ", "D").replace("đ", "d")
    return "".join(ch for ch in unicodedata.normalize("NFKD", text)
                   if not unicodedata.combining(ch))


def english_note(value):
    """不是英文的文字後面加上英文翻譯括號備註，例如
    'PHỤ PHÍ XĂNG DẦU UP 15%' -> 'PHỤ PHÍ XĂNG DẦU UP 15% (Fuel surcharge UP 15%)'。
    已經是英文 (或對照表沒有、也沒有越南文聲調) 就原樣回傳；已經有同樣備註
    的不重複加。"""
    if not isinstance(value, str) or not value.strip() or value == NA:
        return value
    plain = _strip_tones(value)
    key = re.sub(r"\s+", " ", plain).strip().upper()
    english = _EN_FULL.get(key)
    if english is None:
        translated, used = key, []
        for pattern, repl in _EN_PHRASE_RES:
            if pattern.search(translated):
                translated = pattern.sub(repl, translated)
                used.append(repl)
        # 已經帶英文備註 (例如 'Nang ha (Lift on/off)') 就不重複加
        if used and all(u.upper() in value.upper() for u in used):
            return value
        if used:
            english = translated
        elif plain != value:
            # 越南文地名等沒有對照的：附上去聲調的拼音
            english = re.sub(r"\s+", " ", plain).strip().title()
    if not english or english.upper() in value.upper():
        return value
    return f"{value} ({english})"


def _generate_extraction_configs(max_attempts: int = 100) -> List[Dict]:
    """產生一組(最多 max_attempts 個)不同的 pdfplumber 擷取參數組合，
    給「重新嘗試擷取」的迴圈依序測試。第一組永遠是預設值 (最常見、最快)，
    之後依序嘗試不同的 x_tolerance / y_tolerance 組合 (影響同一列文字判斷
    的容忍度，容忍度不同時，左右並排的欄位有機會被切開或黏在一起)，
    最後補上 layout=True (盡量保留原始版面座標間距) 這個較特殊的模式。
    """
    configs: List[Dict] = [{}]  # 第1次一定先試預設值
    x_tolerances = [1, 1.5, 2, 2.5, 3, 3.5, 4, 4.5, 5]
    y_tolerances = [1, 1.5, 2, 2.5, 3, 3.5, 4, 4.5, 5, 5.5, 6, 7, 8, 9, 10, 12, 15]
    for y_tol in y_tolerances:
        for x_tol in x_tolerances:
            if len(configs) >= max_attempts - 1:  # 留最後一格給 layout=True
                break
            cfg = {"x_tolerance": x_tol, "y_tolerance": y_tol}
            if cfg not in configs:
                configs.append(cfg)
        if len(configs) >= max_attempts - 1:
            break
    configs.append({"layout": True})
    return configs[:max_attempts]


# 預設的「最多嘗試次數」：正確率沒有達到 100% 時，最多重新嘗試這麼多組
# 不同的擷取參數，每組都算一次正確率，一達到 100% 就提早停止。
MAX_EXTRACTION_ATTEMPTS = 5
EXTRACTION_CONFIGS: List[Dict] = _generate_extraction_configs(MAX_EXTRACTION_ATTEMPTS)


# ---------------------------------------------------------------------------
# 2.5 「學習記憶」：記住每家供應商目前已知能得到最高分的擷取設定
# ---------------------------------------------------------------------------
#
# 迴圈每次找到「比目前記錄更高分」的設定時，就寫回這個 JSON 檔，下次同一家
# 供應商的帳單進來時，會優先套用這組已知最佳設定當作第 1 次嘗試 (而不是
# 每次都要從頭試 100 組)，等於系統會隨著使用次數愈多、愈快找到高分設定。
#
# 注意（重要限制）：這只是「同一次部署期間」的記憶。Streamlit Cloud 每次
# reboot / 重新部署都會用 GitHub 上的原始碼重新建立環境，這個檔案若沒有
# 一併提交回 GitHub，記憶就會被重置。若要讓記憶永久保留，需要把
# learned_configs.json 這個檔案也上傳/提交到 repo 裡。
LEARNED_CONFIGS_PATH = os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "learned_configs.json"
)


def _load_learned_configs() -> Dict[str, Dict]:
    try:
        with open(LEARNED_CONFIGS_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def _save_learned_config(supplier_key: Optional[str], config: Optional[Dict], score: float) -> None:
    """只有『這次分數比之前記錄的更高』時才更新，避免學到比較差的設定。"""
    if not supplier_key:
        return
    data = _load_learned_configs()
    prev = data.get(supplier_key)
    if prev is not None and score <= prev.get("score", -1):
        return
    data[supplier_key] = {"config": config or {}, "score": score}
    try:
        with open(LEARNED_CONFIGS_PATH, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass  # 寫入失敗 (例如唯讀環境) 不影響主流程，只是這次沒學到


# ---------------------------------------------------------------------------
# 3. 供應商辨識與註冊表
# ---------------------------------------------------------------------------
#
# 每個供應商模組 (suppliers.py) 呼叫 register_supplier() 註冊：
#   - key        內部代碼，例如 "DWIHARTA"
#   - label      顯示名稱
#   - detect_fn  detect(text) -> bool，判斷這份PDF文字是不是這家供應商
#   - parse_fn   parse(text) -> {"header": {...}, "items": [{...}, ...]}
#                header 裡的 key 對應 HEADER_FIELD_CODES，
#                items 是一個 list，每筆是 {"description":.., "amount":..}，
#                至少要回傳一筆 (抓不到費用明細就回傳一筆全空的)。
#   - multi_page 選填，預設 False。極少數供應商會把「好幾張不同發票號碼的
#                獨立帳單」放在同一份 PDF 裡、一頁一張 (例如 HYPER MEGA)，
#                跟其他供應商「不管幾頁都是同一張發票」完全不同。這種情況
#                設 multi_page=True，detect_fn/parse_fn 改成逐頁呼叫 (每次
#                傳入『這一頁』的文字，而不是整份 PDF 合併後的文字)，
#                找出每一頁各自的發票，分別展開成列。

SUPPLIER_REGISTRY: Dict[str, Dict] = {}


def register_supplier(key: str, label: str,
                       detect_fn: Callable[[str], bool],
                       parse_fn: Optional[Callable[[str], Dict]],
                       multi_page: bool = False,
                       extract_total: Optional[Callable[[str], Optional[float]]] = None,
                       extract_grand_total: Optional[Callable[[str], Optional[float]]] = None,
                       extract_final_total: Optional[Callable[[str], Optional[float]]] = None,
                       deduction_prefixes: Tuple[str, ...] = (),
                       audit_exclude: Tuple[str, ...] = (),
                       force_ocr: bool = False,
                       sheet_parse: Optional[Callable[["SheetBook"], List[Dict]]] = None,
                       sheet_totals: Optional[Callable[["SheetBook"], List[Dict]]] = None,
                       extract_vat_total: Optional[Callable[[str], Optional[float]]] = None,
                       invoice_page: Optional[Callable[[str], bool]] = None,
                       ocr_psm: Optional[Union[int, List[Tuple[int, Optional[Callable[[str], bool]]]]]] = None,
                       ocr_psm_if: Optional[Callable[[str], bool]] = None,
                       page_text: Optional[Callable[[str], List[str]]] = None,
                       ocr_attachments: bool = True,
                       audit_tolerance_fn: Optional[Callable[[str], float]] = None,
                       invoice_page_map: Optional[Callable[[str], Dict[str, List[int]]]] = None,
                       backfill_fields: Tuple[str, ...] = (),
                       majority_vote_fields: Tuple[str, ...] = ()) -> None:
    """註冊一家供應商。

    ocr_attachments (可選，要搭配 invoice_page)：False 時，文字層已經有這家的
    帳單頁，就不 OCR 掃描頁 (掃描頁一定是附件，本來就不擷取)。例如 KN「FA
    Single Invoice」第 1 頁是文字帳單、後面約 20 頁是掃描附件，OCR 一份要
    1~7 分鐘，不 OCR 只要 1~2 秒，擷取結果相同 (2026-10-29 實測 5 份)。

    page_text (可選)：這家供應商自己的逐頁文字擷取 (傳入 PDF 路徑，回傳每頁
    文字)，取代預設的 extract_pages_from_pdf()。用在需要看字元大小/位置才分得
    開的版面 (例如越南 CargoWise 帳單的 DRAFT 浮水印、疊在費用名稱上的代碼)。
    回傳空字串的頁 (掃描頁) 會退回預設擷取 (含 OCR)。

    ocr_psm (可選，非 multi_page 供應商用)：這家的掃描帳單頁改用指定的
    tesseract 版面分析模式重新 OCR (例如 GALUH 用 6，預設模式會漏掉金額欄)。
    也可以傳 [(psm, gate), ...] 清單，同一家供應商不同掃描子格式各用各的
    psm (例如 DHL：INBOUND 用 6、多票 AWB 用 12)，依序比對 gate，第一個
    符合的就用那組 psm (後面的不會再試)。
    ocr_psm_if (可選，要搭配單一 int 的 ocr_psm)：只有預設 OCR 的頁面文字
    通過這個判斷式時才改用 ocr_psm，同一家供應商的其他版型不受影響 (DHL
    掃描版 D000794106)。用清單寫法時，gate 直接放進清單裡，不用這個參數。

    invoice_page (可選，非 multi_page 供應商用)：判斷某一頁是不是這家的帳單
    頁。有給時只擷取/勾稽帳單頁，其他頁 (提單、條款、其他公司的發票等雜訊)
    當附件，見 invoice_text()；查驗結果會列出附件頁。

    extract_vat_total (可選，目前只用於單張發票的 PDF)：從原始文字抓帳單本身
    寫的 VAT 合計 (例如 DWIHARTA 的 "V A T 201,348")，跟擷取到的 VAT 加總
    勾稽 (vat_match)。

    sheet_parse (Excel 帳單供應商用)：有給就代表這家供應商的帳單是 Excel
    (見 read_spreadsheet())。detect_fn 一樣吃文字 (sheet_text() 的結果)，
    但擷取改呼叫 sheet_parse(book)，回傳「每張對帳單/發票各一個」
    {"header":.., "items":[..]} 的 list；parse_fn 可傳 None。

    sheet_totals (Excel 帳單供應商用，可選)：從帳單本身的合計列抓總額，回傳
    [{"invoice_no":.., "total":.., "grand_total":.., "final_total":..}, ..]
    (不適用的項目給 None)，audit_invoice_totals() 拿來跟擷取到的明細加總勾稽；
    可另帶 "grand_tolerance" / "final_tolerance" 放寬含稅總額 / 實付金額的容許
    誤差 (預設 ±1)。invoice_no 給
    None 代表「整份檔案的合計」，用全部明細勾稽並套用到檔案裡的每張發票；
    同時也有該發票自己的合計時，含稅總額 (grand) 以發票自己的為準。

    extract_total (可選)：從『一張發票』的原始文字裡抓出帳單本身寫的
    『未稅總額』(Total (Excl. VAT) / Sub Total / SUBTOTAL / Net value… /
    DPP，依供應商命名不同)，用來跟系統擷取到的費用明細加總互相稽核 (見
    audit_invoice_totals())。沒有實作 (預設 None) 的供應商就不做這項稽核，
    不會被當成「不一致」。

    extract_grand_total (可選)：從『一張發票』的原始文字裡抓出帳單本身寫的
    『含稅總額』(Total Amount Due / Amount Due / Total / GRAND TOTAL…，依
    供應商命名不同)。有實作的話，audit_invoice_totals() 會多做第二項稽核：
    系統擷取到的費用明細加總 (未稅) + 每筆費用的 VAT 加總 (排除
    deduction_prefixes 指定的扣除項，見下)，應該要等於這個含稅總額；不
    一致就標示出來。這一項跟 extract_total 互相獨立，各自沒有實作的供應商
    就不做那一項稽核 (不算「不一致」，只是『還沒支援』)。

    extract_final_total (可選)：從『一張發票』的原始文字裡抓出帳單本身寫的
    『實際支付金額』(例如印尼供應商常見的 "TOTAL YANG DIBAYAR"，代表含稅
    總額再扣掉代扣稅之後真正要付的錢)。有實作的話，audit_invoice_totals()
    會多做第三項稽核：含稅總額 (未稅加總 + 非扣除類 VAT 加總) 再減掉
    deduction_prefixes 指定的扣除類 VAT 加總，應該要等於這個實付金額；
    不一致就標示出來。這一項也跟前兩項互相獨立。

    deduction_prefixes (可選)：這家供應商『每筆費用自帶 VAT 欄』或『獨立
    一列稅金』裡，哪些 description 開頭字樣代表的不是要『加』進含稅總額
    的稅金 (例如一般的 VAT/PPN)，而是要從含稅總額『扣』掉的代扣稅/預扣稅
    (例如印尼的 PPH 2% 這種由付款方預扣、不是加在帳單金額上的稅)。比對時
    用 description 正規化後 (大寫) 是否以這裡列出的字樣開頭來判斷，不要求
    完全相等 (因為稅率常常隨發票不同，例如 "PPH 2%"/"PPH 1%")。預設空
    tuple 代表這家供應商沒有這種『扣除類』VAT，所有逐筆 VAT 都算加總
    (維持舊行為不變)。

    audit_tolerance_fn (可選，multi_page 供應商用)：依『一頁』的文字回傳這一頁
    的金額稽核容許誤差。沒有設定時用 audit_tolerance() 的預設 (印尼 100 IDR，其他 ±1)。
    例如 TATA A/F 空運帳單「100 IDR 以內都不算錯誤」(使用者規定)。
    只影響 audit_invoice_totals() 的金額勾稽。

    audit_exclude (可選)：這家供應商的 items 裡，有哪些 description 是
    『不是真正費用、不該算進未稅總額加總』的合成列 (例如 YJE_TATA 的
    "DPP" 是額外附加的未稅金額備註列，不是一筆實際費用)，稽核加總時要
    跳過這些列，避免誤判成不一致。

    force_ocr (可選，預設 False)：這家供應商的 PDF 文字層『有內容但是
    亂碼』(不是空白，一般的『沒有文字層才用 OCR』判斷不會觸發)，設成
    True 後，不管文字層有沒有內容，一律強制用 OCR 重新辨識每一頁 (見
    extract_pages_from_pdf_force_ocr())，取代文字層，避免把亂碼數字
    悄悄寫進 Excel。目前只對 multi_page=True 的供應商生效 (透過
    _parse_multi_page_pdf())。

    invoice_page_map (可選)：傳入 PDF 路徑，回傳 {發票號碼: [原始頁碼 (1
    起算), ...]}。本機轉檔工具 (pdf_to_excel.exe) 用它判斷一份 PDF 裡信心
    等級低的發票對應哪些原始頁，決定能不能拆成另一份 PDF，不影響擷取結果。
    multi_page=True 時不用另外實作：預設套用
    generic_multi_page_invoice_pages() (一頁一張發票，跟 multi_page 的定義
    一致)。DSV_VN/MOL/DHL_VN/YUSEN 這 4 家『一張發票可能跨好幾頁』，改傳
    cargowise_invoice_pages() 覆蓋掉預設值 (2026-11-16)。非 multi_page 供應商
    (一份 PDF 只有一張發票) 不需要這個參數。

    backfill_fields (可選，multi_page 供應商用)：這家供應商『同一個發票號碼』
    跨好幾個實體頁時 (例如 YJE_TATA TH20250865：第 1 頁是費用明細，第 2 頁
    只印出貨資訊/PPN 小結，沒有收件人名稱)，列出哪些欄位要在同一張發票裡
    互相補值——某一頁抓不到 (N/A)、但同一個發票號碼的別頁已經抓到值時，用
    那個值補上。預設空 tuple (不補)：MOL 的草稿發票 (Số/日期空白、共用 Ký
    hiệu) 正確答案就是同一個發票號碼、不同列的 CONSIGNEE 刻意留空，不能套用
    這個補值 (2026-11-24 實測會害 MOL sample12 變錯)，所以預設關閉，只有
    明確列出的供應商才套用。

    majority_vote_fields (可選，multi_page 供應商用)：OCR 掃描檔遇到英數字
    混合的識別碼 (例如提單號碼) 常常把形近字看錯 (O/Q/0、I/J、1/I 之類)，
    但看錯的機率不是每頁都一樣——同一個真實值如果在這份帳單裡出現超過
    1 次 (例如同一個提單涵蓋好幾個貨櫃、每個貨櫃各一頁)，大多數頁應該
    讀對、只有少數頁讀錯。列出這個欄位後，同一批帳單解析完所有頁面、
    組好 rows 之後，會把「長度相同、只差 1 個字元」的值視為同一組，用
    該組裡出現次數最多的那個版本覆蓋掉少數讀錯的版本 (多數決)。只在
    同一組裡有明顯多數時才覆蓋，完全平手 (例如兩頁都讀成一樣的錯字)
    救不回來；只出現 1 次的值沒有別的值可以比對，也救不回來——這是
    OCR 讀錯單一英數字碼的已知限制，不是程式漏洞。預設空 tuple (不套用)。
    """
    if multi_page and invoice_page_map is None:
        invoice_page_map = lambda p, _k=key: generic_multi_page_invoice_pages(p, _k)
    SUPPLIER_REGISTRY[key] = {
        "label": label, "detect": detect_fn, "parse": parse_fn, "multi_page": multi_page,
        "extract_total": extract_total, "extract_grand_total": extract_grand_total,
        "extract_final_total": extract_final_total, "deduction_prefixes": deduction_prefixes,
        "audit_exclude": audit_exclude, "force_ocr": force_ocr,
        "sheet_parse": sheet_parse, "sheet_totals": sheet_totals,
        "extract_vat_total": extract_vat_total, "invoice_page": invoice_page,
        "ocr_psm": ocr_psm, "ocr_psm_if": ocr_psm_if, "page_text": page_text, "multi_page_pdf": multi_page,
        "ocr_attachments": ocr_attachments, "audit_tolerance_fn": audit_tolerance_fn,
        "invoice_page_map": invoice_page_map, "backfill_fields": backfill_fields,
        "majority_vote_fields": majority_vote_fields,
        # Excel 供應商一份檔案可能有好幾張對帳單，比對時跟 multi_page 一樣用
        # invoice_no 分組
        "multi_page": multi_page or sheet_parse is not None,
    }


def detect_supplier(text: str) -> Optional[str]:
    """依序問過每個已註冊的供應商『這是你的帳單嗎』，回傳第一個承認的 key。
    都沒有承認就回傳 None，呼叫端應提示『無法辨識供應商』。
    Excel 帳單的文字 (以 SHEET_TEXT_MARK 開頭) 只比對 Excel 供應商，PDF 的
    文字只比對 PDF 供應商。
    """
    from_sheet = (text or "").startswith(SHEET_TEXT_MARK)
    for key, entry in SUPPLIER_REGISTRY.items():
        # 同一家可能 PDF 與 Excel 帳單都有 (例如越南 MAERSK)：有對應的擷取規則才比對
        if from_sheet and entry.get("sheet_parse") is None:
            continue
        if not from_sheet and entry.get("parse") is None:
            continue
        try:
            if entry["detect"](text):
                return key
        except Exception:
            continue
    return None


def supplier_label(key: Optional[str]) -> str:
    # 有英文名稱 (越南 TOP20，見 suppliers_streamlit.VN_ENGLISH_NAMES) 就用英文，輸出 Excel 的「供應商」欄也用它
    if key and key in SUPPLIER_REGISTRY:
        return SUPPLIER_REGISTRY[key].get("english_name") or SUPPLIER_REGISTRY[key]["label"]
    return "未知供應商 (無法辨識)"


def set_supplier_number(key: str, number: str, vendor_code: str = "",
                        official_name: str = "") -> None:
    """登記供應商編號 (例如 'ID02') 與廠商代號 (例如 '100019226')，編號依
    進度管控的 Top 供應商清單 (見 suppliers_streamlit.py 的 SUPPLIER_NUMBERS)。
    只是對照資料，不影響辨識順序與擷取規則。"""
    SUPPLIER_REGISTRY[key].update(
        number=number, vendor_code=vendor_code, official_name=official_name)


def supplier_number(key: Optional[str]) -> str:
    """供應商編號，沒有登記時回傳空字串。"""
    return (SUPPLIER_REGISTRY.get(key) or {}).get("number", "") if key else ""


def supplier_display(key: Optional[str]) -> str:
    """畫面/報表顯示用：'ID02 MAERSK'，沒有編號時就是 key 本身。"""
    number = supplier_number(key)
    return f"{number} {key}" if number else (key or "")


def list_registered_suppliers() -> List[Dict[str, str]]:
    """回傳目前已註冊的供應商清單 (給網頁上顯示用)，依編號排序，沒有編號
    的排在最後 (維持註冊順序)。辨識時仍依註冊順序比對 (detect_supplier())。"""
    suppliers = [
        {"key": k, "label": v["label"], "number": v.get("number", ""),
         "vendor_code": v.get("vendor_code", "")}
        for k, v in SUPPLIER_REGISTRY.items()
    ]
    return sorted(suppliers, key=lambda s: (not s["number"], s["number"]))


def is_multi_page_supplier(key: Optional[str]) -> bool:
    """這家供應商是不是『一份 PDF 裡有好幾張各自獨立的發票，一頁一張』
    (參見 register_supplier() 的 multi_page 說明)。找不到這家供應商時視為
    False (走一般的單張發票流程)。
    呼叫端都是 PDF 流程，所以看 PDF 自己的設定 (multi_page_pdf)：同一家另有 Excel
    規則時 "multi_page" 會被設成 True，但 PDF 仍可能是一份一張 (例如 DWIHARTA，
    2026-10-28)。Excel 帳單在 find_best_extraction() 另外用 invoice_no 分組。
    """
    return bool(key and key in SUPPLIER_REGISTRY and SUPPLIER_REGISTRY[key].get("multi_page_pdf"))


# ---------------------------------------------------------------------------
# 3b. 單獨一份的印尼稅務發票 (Faktur Pajak / e-Faktur)
# ---------------------------------------------------------------------------
# 印尼供應商常把電子稅務發票 (檔名常見 'OutputTaxInvoice-...' 或賣方稅籍
# 編號開頭) 跟帳單分開寄。這種 PDF 不是帳單，版面也跟任何供應商的帳單
# 不同，硬套供應商規則只會抓出錯誤資料，所以不轉 Excel，另外歸到
# 「<供應商> 稅務發票」資料夾。
#
# 「單獨一份」= 第 1 頁開頭就是 Faktur Pajak，而且『每一頁』都是稅務發票
# 的內容 (續頁是一筆筆費用 + Potongan Harga/PPnBM，最後一頁是 DPP/PPN 合計
# 與電子簽章)。KUEHNE NAGEL 那種「第 1 頁 Faktur Pajak + 後面接 KN Sales
# Invoice」的混合檔，後面的帳單頁沒有這些字樣，不算單獨稅務發票，照常轉檔。

TAX_INVOICE_FOLDER_SUFFIX = "稅務發票"
_FAKTUR_PAGE_MARKERS = (
    "FAKTUR PAJAK", "PENGUSAHA KENA PAJAK", "POTONGAN HARGA", "PPNBM",
    "DASAR PENGENAAN PAJAK", "HARGA JUAL", "JUMLAH PPN",
    "DITANDATANGANI SECARA ELEKTRONIK",
)
# 賣方 = 「Pengusaha Kena Pajak:」下一行的「Nama : ...」
_FAKTUR_SELLER_RE = re.compile(
    r"PENGUSAHA\s+KENA\s+PAJAK\s*:?\s*NAMA\s*:\s*([^\n]+)", re.IGNORECASE)
_FOLDER_UNSAFE_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def _is_faktur_first_page(text: str) -> bool:
    """第一頁的抬頭就是 Faktur Pajak。只看抬頭：掃描檔 OCR 常把其他字樣讀錯
    (例如 'Kode dan Nomor Seri' 讀成 'Kode dan Nomet Se')，不能靠它們判斷。"""
    return (text or "").upper().lstrip().startswith("FAKTUR PAJAK")


def _faktur_seller_by_line(text: str) -> Optional[str]:
    """OCR 讀不出「Pengusaha Kena Pajak」標籤時的備援：抬頭附近 (前 10 行)
    第一個能被已註冊供應商認出的行就是賣方 (例如 'Narna: MAERSK LOGISTICS
    INDONESIA')。逐行判斷，避開 detect 對整份稅務發票的排除規則。"""
    for line in (text or "").splitlines()[1:11]:
        key = detect_supplier(line)
        if key:
            return key
    return None


# 提單 (B/L) 不是帳單 (使用者 2026-10-28：VN01 "BL - PPVH0810118338.pdf" 要列 ERROR)
_BL_FILE_RE = re.compile(r"^\s*(?:H|M)?B\s*/?\s*L\b", re.IGNORECASE)
_BL_TEXT_RE = re.compile(r"BILL\s+OF\s+LADING", re.IGNORECASE)


def is_bill_of_lading(pdf_path: str, text: str, rows: List[Dict]) -> bool:
    """這份是提單 (B/L)，不是帳單：檔名以 BL / B/L / HBL / MBL 開頭，或內文有
    BILL OF LADING，而且沒有擷取到任何金額 (有金額的是帳單夾帶提單，照常處理)。"""
    if any(str(r.get("amount") or "").strip() not in ("", "N/A") for r in rows or []):
        return False
    return bool(_BL_FILE_RE.match(os.path.basename(pdf_path)) or _BL_TEXT_RE.search(text or ""))


def is_fcr_or_awb(text: str) -> bool:
    """這份是 Forwarder's Certificate Receipt (FCR) 或 Air Waybill (HAWB)
    附件，不是帳單：內文有這兩種單據的固定標題/欄位，而且完全沒有 SALES
    INVOICE 字樣 (真正的帳單即使夾帶 AWB 附件頁，合併後的全文一定還有
    SALES INVOICE)。供 detect_supplier() 的 KUEHNE_NAGEL 排除、以及本機
    批次轉檔 (local_quality.py) 的獨立分類共用 (使用者 2026-12-25：緬甸 KN
    資料夾抽查，上千份這類單據被誤判成 KUEHNE_NAGEL 的「低」等級帳單)。"""
    upper = (text or "").upper()
    if "SALES INVOICE" in upper:
        return False
    return bool(("FORWARDER" in upper and "CERTIFICATE RECEIPT" in upper)
                or ("AIRPORT OF DEPARTURE" in upper and "AIRPORT OF DESTINATION" in upper))


_BOOKING_INDEX_ATTACHED_FOR_RE = re.compile(r"ATTACH\w*\s*[:\s]\s*(?:S|D)\S?\s*/", re.I)
_BOOKING_INDEX_FOR_ATTACH_RE = re.compile(r"FOR\s*:?\s*\n?\s*ATTACH", re.I)


def is_booking_index_attachment(text: str, rows: Optional[List[Dict]] = None) -> bool:
    """這份是「Attached For SI/DN/xxxxx」訂艙索引清單，不是帳單：開頭印
    "Attached For <單號>"，底下是 Sr.No/Booking Number/Customer Ref. No/
    EDNo 的表格，完全沒有金額、沒有 Grand Total (2026-12-30 緬甸 MM10
    「未知供應商」低信心抽查發現，約 116 份)。OCR 常把 "Attached" 讀成
    殘缺字、"SI" 讀成 "5l"/"Sl"，不靠單號比對，只認表頭組合當可靠備援；
    "Booking Number" 有時候印成 "BookingNo" 沒有空格，"Attached For" 的
    詞序有時候也會反過來變成 "For: / Attach" (雙欄 OCR 常見，2026-12-30
    SI-0-13793/SI-0-14376 CO FORM 兩份才發現)，所以兩種詞序都接受、
    "Booking" 不要求後面一定有 "Number"。已經擷取到真正金額的帳單
    (rows 有值) 一律排除：這種多頁 PDF 夾帶的附件頁 (例如 MM10 帳單本身
    夾帶的海關表格) 文字裡可能剛好出現這些關鍵字，但帳單頁本身已經擷取
    成功，不可誤判整份都不是帳單 (2026-12-30 修正：20250116.pdf 等正常
    MM10 帳單曾被此規則誤判)。"""
    if any(str(r.get("amount") or "").strip() not in ("", "N/A") for r in rows or []):
        return False
    upper = (text or "").upper()
    if "GRAND TOTAL" in upper:
        return False
    has_header = ("BOOKING" in upper and "CUSTOMER REF" in upper and "EDNO" in upper)
    return bool(_BOOKING_INDEX_ATTACHED_FOR_RE.search(upper)
                or _BOOKING_INDEX_FOR_ATTACH_RE.search(upper)
                or has_header)


def is_customs_release_order(text: str, rows: Optional[List[Dict]] = None) -> bool:
    """這份是緬甸海關「Release order notification (Inward processing) and
    bonded transportation」放行通知單，不是 Hutchison 帳單 (2026-12-30
    緬甸 MM10「未知供應商」低信心抽查發現，約 27 份)。標題有三段固定字眼
    ("RELEASE ORDER NOTIFICATION"、"INWARD PROCESSING"、"BONDED
    TRANSPORTATION")，每次 OCR 壞的是其中「不同一段」(例如這次
    "processing" 壞、下次換 "Release" 壞)：改成三段只要比對到一段就算
    (2026-12-30 抽查 20250769/20250776/20250789/20260342 四份才發現，
    20250776 連前兩段都壞、只有第三段乾淨)。已經擷取到真正金額的帳單
    (rows 有值) 一律排除 (理由同 is_booking_index_attachment)。"""
    if any(str(r.get("amount") or "").strip() not in ("", "N/A") for r in rows or []):
        return False
    upper = (text or "").upper()
    return ("RELEASE ORDER NOTIFICATION" in upper
            or "INWARD PROCESSING" in upper
            or "BONDED TRANSPORTATION" in upper)


def is_internal_payment_voucher(text: str, rows: Optional[List[Dict]] = None) -> bool:
    """這份是買方自己 SAP 系統印出的「一般付款憑單」(Expense 費用付款憑證)，
    不是供應商帳單：內容是買方對某張供應商發票的內部付款紀錄，憑證號碼就是
    那張發票的發票號碼 (2027-01-01 CH18 福州迅辉储运 付款凭证1/2/重签.pdf：
    金額、稅額跟同批次已擷取的 dzfp 發票完全相同，是發票的付款憑證，不是
    另一張帳單，照常擷取會把同一筆費用重複計入)。已經擷取到真正金額的帳單
    (rows 有值) 一律排除 (理由同 is_booking_index_attachment)。"""
    if any(str(r.get("amount") or "").strip() not in ("", "N/A") for r in rows or []):
        return False
    text = text or ""
    return "一般付款憑單" in text and "Expense" in text


def standalone_tax_invoice_owner(pdf_path: str, text: str) -> Optional[str]:
    """判斷這份 PDF 是不是「單獨一份的稅務發票」。

    不是：回傳 None (照常轉檔)。
    是：回傳要歸到哪家供應商 —— 賣方名稱能被已註冊的供應商認出來就回傳
    供應商 key (例如 'MAERSK')，認不出來就回傳賣方名稱本身，連賣方名稱都
    抓不到時回傳空字串 (呼叫端自行補「未知供應商」)。

    text 是 extract_text_from_pdf() 合併後的全文；開頭不是 Faktur Pajak 時
    直接回傳 None，不會重讀 PDF，一般帳單不多花時間。
    """
    if not _is_faktur_first_page(text):
        return None
    # 頁面已經在快取裡 (擷取時讀過/OCR 過)，不會重讀。每一頁都要是稅務發票的
    # 內容，或至少不是供應商帳單 (掃描檔背面的條款頁 OCR 常是亂碼，沒有任何
    # 稅務發票關鍵字)；有一頁認得出是供應商帳單就不是「單獨一份」
    pages = extract_pages_from_pdf(pdf_path)
    for page in pages:
        has_marker = any(m in page.upper() for m in _FAKTUR_PAGE_MARKERS)
        if not has_marker and detect_supplier(page):
            return None

    m = _FAKTUR_SELLER_RE.search(text)
    seller = m.group(1).strip() if m else ""
    if seller:
        key = detect_supplier(seller)
        if key:
            return key
    else:
        key = _faktur_seller_by_line(text)
        if key:
            return key
    return _FOLDER_UNSAFE_RE.sub(" ", seller).strip(" .")


# ---------------------------------------------------------------------------
# 4. 擷取結果組裝：header + items -> 完整列 (一筆費用一列)，缺漏補 N/A
# ---------------------------------------------------------------------------

def _fill_na(value):
    if value is None or (isinstance(value, str) and not value.strip()):
        return NA
    return value


def expand_to_rows(parsed: Dict) -> List[Dict[str, object]]:
    """把供應商 parse() 回傳的 {"header":.., "items":[..]} 展開成
    每筆費用一列的完整 row (欄位對應 FIELD_CODES，缺漏一律補 N/A)。

    大部分供應商的抬頭欄位 (例如 Order No.) 整張帳單只有一個值，每筆費用
    明細都套用同一個值即可。但少數供應商 (例如 PT. TRANS DAYA PRIMA 有多
    筆費用明細時) 是「每一筆費用明細各自有自己的 Order No.」，不是整張
    帳單共用一個。為了不用改動每個供應商的資料結構，這裡允許 items 裡的
    每一筆 item dict『順便』帶上任何一個 HEADER_FIELD_CODES 欄位 (例如
    {"description":.., "amount":.., "order_no": "這筆專屬的單號"})，
    有帶的話就覆蓋掉整張帳單共用的抬頭值，只套用在這一列；沒有帶的欄位
    仍然沿用抬頭值，其他供應商 (item 裡只有 description/amount) 完全不受
    影響。
    """
    header = parsed.get("header", {}) or {}
    items = parsed.get("items") or [{}]

    header_row = {code: _fill_na(header.get(code)) for code in HEADER_FIELD_CODES}

    rows = []
    for item in items:
        row = dict(header_row)
        for code in HEADER_FIELD_CODES:
            if code in item:
                row[code] = _fill_na(item.get(code))
        for code in ITEM_FIELD_CODES:
            row[code] = _fill_na(item.get(code))
        # 底線開頭的內部欄位 (例如 VN02 的 "_vt_sheet"，標記這筆費用來自哪張
        # 工作表，給 audit_invoice_totals() 的每張工作表個別稽核用) 照抄過去，
        # 不受標準欄位清單限制；FIELD_CODES 以外的欄位不會被輸出層讀到
        # (build_excel() 只依 FIELD_CODES 寫欄位)，不影響轉檔結果。
        for code, value in item.items():
            if code.startswith("_"):
                row[code] = value
        rows.append(row)
    return rows


def _parse_multi_page_pdf(pdf_path: str, key: str, **pdfplumber_kwargs) -> List[Dict]:
    """multi_page 供應商專用：逐頁辨識+擷取，每一頁『承認』的就各自展開成
    一組列，回傳所有頁面的列攤平在一起 (一個 list，裡面可能混著好幾張
    不同發票的列，用 invoice_no 欄位分辨屬於哪一張)。一頁都沒認出來時，
    回傳一筆全 N/A 的列，跟其他供應商『抓不到就整張 N/A』的行為一致。
    """
    entry = SUPPLIER_REGISTRY[key]
    if entry.get("force_ocr"):
        pages = extract_pages_from_pdf_force_ocr(pdf_path)
    else:
        pages = supplier_pages(pdf_path, key, **pdfplumber_kwargs)
    page_rows: List[List[Dict]] = []
    for page_text in pages:
        try:
            if not entry["detect"](page_text):
                continue
        except Exception:
            continue
        parsed = entry["parse"](page_text)
        rows_for_page = expand_to_rows(parsed)
        # 缺 invoice_date 的第 3 項備援 (文字裡任何日期) 要用這一頁自己的文字，
        # 不能等攤平成 rows 之後才補，否則會混進別張發票 (別頁) 的日期
        _fill_missing_invoice_date(rows_for_page, pdf_path, page_text)
        page_rows.append(rows_for_page)
    rows = _drop_duplicate_invoice_pages(page_rows, detect_reopened=bool(entry.get("force_ocr")))
    # ⚠️ 2026-11-24 YJE_TATA TH20250865 樣本發現：同一張發票跨兩個實體頁，
    # 第 1 頁是費用明細表 (印著收件人 PELANGGAN)，第 2 頁只印出貨資訊/PPN
    # 小結，沒有收件人名稱，這頁產生的列 CONSIGNEE 變成 N/A，跟第 1 頁同一
    # 張發票的其他列不一致。只對明確列在 backfill_fields 的供應商補值——
    # 這不是所有 multi_page 供應商都適用 (MOL 的草稿發票同一發票號碼、
    # 不同列的 CONSIGNEE 正確答案就是刻意留空，見 register_supplier() 說明)。
    for field in entry.get("backfill_fields") or ():
        _backfill_missing_field_within_invoice(rows, field)
    for field in entry.get("majority_vote_fields") or ():
        _majority_vote_within_batch(rows, field)
    if not rows:
        rows = expand_to_rows({"header": {}, "items": [{}]})
        _fill_missing_invoice_date(rows, pdf_path, None)
    return rows


def _backfill_missing_field_within_invoice(rows: List[Dict], field: str) -> None:
    """同一個 invoice_no 裡，有列缺某個欄位 (值是 N/A) 但同一張發票的別的
    列已經抓到值時，用那個值補上。只在 invoice_no 完全相同時才補——同一張
    發票不可能有兩個不同的值，不會錯接到別張發票。"""
    known: Dict[str, str] = {}
    for row in rows:
        inv, val = row.get("invoice_no"), row.get(field)
        if inv and inv != NA and val and val != NA:
            known.setdefault(inv, val)
    for row in rows:
        inv = row.get("invoice_no")
        if inv in known and (not row.get(field) or row.get(field) == NA):
            row[field] = known[inv]


def _hamming_distance_one(a: str, b: str) -> bool:
    """長度相同、恰好只差 1 個字元 (OCR 形近字誤讀的典型特徵，例如
    O/Q/0、I/J、8/S)。長度不同 (多讀/漏讀字元) 或差 2 個字元以上
    就不是這種誤讀，不合併，避免把兩個本來就不同的值誤判成同一組。"""
    if len(a) != len(b) or a == b:
        return False
    diff = sum(1 for x, y in zip(a, b) if x != y)
    return diff == 1


def _majority_vote_within_batch(rows: List[Dict], field: str) -> None:
    """同一批帳單 (multi_page 逐頁各自擷取) 裡，同一個英數字識別碼如果出現
    超過 1 次 (例如同一個提單涵蓋好幾個貨櫃、每頁各一個)，OCR 通常大多數
    頁讀對、只有少數頁把某個形近字看錯。把『長度相同、只差 1 個字元』的
    值歸成同一組，組內用出現次數最多的版本覆蓋掉少數讀錯的版本。
    只出現 1 次的值找不到別的值比對，或同一組裡完全平手 (例如兩頁都讀成
    一樣的錯字) 時都不會覆蓋——這是 OCR 誤讀單一字元的已知限制，不是這個
    函式的問題，見 register_supplier() 的 majority_vote_fields 說明。"""
    counts = Counter(row.get(field) for row in rows if row.get(field) and row.get(field) != NA)
    if len(counts) < 2:
        return
    groups: List[Dict] = []
    for value, n in counts.items():
        target = None
        for group in groups:
            if any(_hamming_distance_one(value, v) for v in group["values"]):
                target = group
                break
        if target is None:
            groups.append({"values": {value}, "total": 0})
            target = groups[-1]
        target["values"].add(value)
        target["total"] += n
    canonical: Dict[str, str] = {}
    for group in groups:
        if len(group["values"]) < 2:
            continue
        best = max(group["values"], key=lambda v: (counts[v], v))
        if counts[best] == max(counts[v] for v in group["values"] if v != best):
            continue  # 平手，無法判斷哪個才對，不覆蓋
        for value in group["values"]:
            if value != best:
                canonical[value] = best
    if not canonical:
        return
    for row in rows:
        val = row.get(field)
        if val in canonical:
            row[field] = canonical[val]


def _drop_duplicate_invoice_pages(page_rows: List[List[Dict]], detect_reopened: bool = False) -> List[Dict]:
    """稽核原則 (使用者 2026-11)：發票號碼相同、總金額相同視為重複的發票，只保留第一張。
    發票號碼是 N/A 的頁面不比對。

    detect_reopened (預設 False，只有 force_ocr 供應商開啟，見呼叫端
    _parse_multi_page_pdf())：偵測「同一個發票號碼、內容卻不同」的重開/
    更正情況並拆開 (見下方說明)。MOL/YJE_TATA/EXPEDITORS 等其他 multi_page
    供應商本來就有大量『同一個發票號碼合法出現在好幾頁』的正常情況 (各自有
    自己專屬的分組邏輯，例如 MOL 的 Order No. 草稿發票)，不能套用這個通用
    判斷，所以預設關閉，只有目前唯一的 force_ocr 供應商 HANDAL 會用到。

    發票號碼相同、總金額也相同時，再看 Order No. 是否也相同才當作真的重複 (使用者
    2026-11-10 VN09 MOL 答案：Số/日期空白的草稿發票，INVOICE NO 統一只填 Ký hiệu，
    同一個月常有好幾張草稿恰好是同一筆標準費用、總金額一樣，但其實是不同訂艙號碼的
    不同發票，不能被誤判成重複刪掉)。Order No. 是 N/A 或缺資料時維持舊版只看
    (invoice_no, total) 的判斷方式，不影響其他供應商既有行為。

    Order No. 也相同時 (同一筆訂單底下，MOL 常見好幾筆子訂單各開一張草稿，各自
    用固定費率、總金額剛好相同)，只看 (invoice_no, total, order_no) 還是會把這些
    不同的子訂單草稿誤判成重複刪掉 (2026-11-22 VN09 MOL 抽查 OCT.2026
    SSEM11Z05709：4 筆子訂單總金額都是 9,832,320，只留下 1 筆，其他 3 筆費用明細
    整個漏算)。改成連費用明細 (Description+AMOUNT) 都要完全一樣才算真的重複；
    真的重印的草稿 (同一頁重複出現) 費用明細本來就會一字不差。"""
    seen: Dict[tuple, bool] = {}
    kept_pages: List[List[Dict]] = []
    for rows in page_rows:
        if not rows:
            continue
        sig = _page_duplicate_signature(rows)
        if sig is not None:
            if sig in seen:
                continue
            seen[sig] = True
        kept_pages.append(rows)

    # 同一個發票號碼出現在好幾組「不重複」的頁面裡 (不是重印頁，已經被上面
    # _page_duplicate_signature 篩掉，代表內容真的不同)：疑似供應商重開/
    # 更正過，不能把內容併成一張發票 (使用者 2026-11-23 樣本 NIKO-JAN 2025
    # HG00140125：兩頁發票日期、總額都不同)。每一組都改成帶 "-2"/"-3"...
    # 字尾的獨立發票號碼 (第一組維持原樣，跟既有 VN09 MOL 重開號慣例一致)，
    # 下游分組/勾稽才不會把兩份內容加在一起；並標記原因，驗證層看到
    # _reopened_reason 會強制列為「低」等人工核對 (使用者 2026-11-23 規定)。
    # 只有 detect_reopened=True (目前只有 HANDAL) 才做這個判斷，見上方說明。
    invoice_page_idx: Dict[str, List[int]] = {}
    if detect_reopened:
        for idx, rows in enumerate(kept_pages):
            inv = rows[0].get("invoice_no")
            if inv not in (None, "N/A", ""):
                invoice_page_idx.setdefault(inv, []).append(idx)
    for inv, idxs in invoice_page_idx.items():
        if len(idxs) <= 1:
            continue
        reason = (f"發票號碼 {inv} 在同一份帳單裡出現 {len(idxs)} 次 (內容不同，"
                  f"非重印頁)，疑似供應商重開/更正過，請人工核對哪一份正確")
        for n, idx in enumerate(idxs, start=1):
            suffix = f"-{n}" if n > 1 else ""
            for r in kept_pages[idx]:
                r["invoice_no"] = f"{inv}{suffix}"
                r["_reopened_reason"] = reason

    kept: List[Dict] = []
    for rows in kept_pages:
        kept.extend(rows)
    return kept


def _page_duplicate_signature(rows: List[Dict]) -> Optional[tuple]:
    """算一頁『是不是重印頁』的比對簽章 (發票號碼+Order No.+費用明細，缺
    Order No. 時退回發票號碼+總額)，給 _drop_duplicate_invoice_pages() 跟
    audit_invoice_totals() 的強制 OCR 分支 (_force_ocr_duplicate_pages())
    共用同一套判斷，不要各自重複一份邏輯。發票號碼抓不到 (N/A) 時回傳
    None，代表這一頁不比對。"""
    if not rows:
        return None
    inv = rows[0].get("invoice_no")
    if inv in (None, "N/A", ""):
        return None
    total = sum(r.get("amount") for r in rows if isinstance(r.get("amount"), (int, float)))
    order_no = rows[0].get("order_no")
    # Order No. 抓不到時 (MOL 空運草稿發票常見，版面沒有 Order No. 欄位) 退回
    # 看 bl_no (這幾張草稿版面的 HAWB)：同一個 Ký hiệu 底下好幾個子託運單各開
    # 一張草稿，費用剛好是同一筆固定費率、總金額一樣、連 Description/AMOUNT
    # 都一樣，只有 HAWB 不同，原本退回 (invoice_no, total) 判斷，6 張不同的
    # 子託運草稿被當成同一張重複頁，只留 1 張 (2026-11-23 VN09 MOL 抽查
    # APR.2026 SAEM11Z00585：6 個 HAWB 各 888,300，只剩 1 筆，金額勾稽少算
    # 5 倍)。
    extra = order_no if order_no not in (None, "N/A", "") else rows[0].get("bl_no")
    items_sig = tuple((r.get("description"), r.get("amount")) for r in rows)
    return (inv, total, extra, items_sig) if extra not in (None, "N/A", "") else (inv, total)


def _force_ocr_duplicate_pages(pages: List[str], entry: Dict) -> set:
    """強制 OCR 的 multi_page 供應商專用：帳單本身可能把同一張發票印成兩頁
    連續的「正本/副本」(HANDAL 2026-11-23 樣本 NIKO-AGUS 2025 HG13410825：
    同一張發票連續印兩頁)。audit_invoice_totals() 原本用『整頁文字是否完全
    相同』判斷是不是重印頁 (_merge() 的 page_sig)，但掃描頁兩次各自 OCR，
    雜訊 (誤讀的數字、斷行位置) 不會完全一樣，導致重印頁被誤判成兩份不同
    文件，總額被算兩次 (多出的差額剛好等於這張發票的總額)。改成跟項目擷取
    用同一套「發票號碼+Order No.+費用明細」判斷 (_page_duplicate_signature())，
    抓到的重印頁，呼叫端 (audit_invoice_totals()) 跳過它的總額，只算一次。"""
    seen: Dict[tuple, bool] = {}
    duplicates: set = set()
    for i, page_text in enumerate(pages):
        try:
            if not entry["detect"](page_text):
                continue
        except Exception:
            continue
        rows = expand_to_rows(entry["parse"](page_text))
        sig = _page_duplicate_signature(rows)
        if sig is None:
            continue
        if sig in seen:
            duplicates.add(i)
        else:
            seen[sig] = True
    return duplicates


def generic_multi_page_invoice_pages(pdf_path: str, key: str) -> Dict[str, List[int]]:
    """multi_page=True 供應商的預設 invoice_page_map (2026-11-16)：『一頁一張
    發票』(multi_page 的定義本身就是這樣，見 register_supplier() 上方說明)，
    跟 cargowise 系列『一張發票可能跨好幾頁』完全不同 (那 4 家改用專屬的
    cargowise_invoice_pages())。

    逐頁呼叫跟 _parse_multi_page_pdf() 完全一樣的 detect/parse/expand_to_rows，
    只是多記下頁碼，這樣算出來的發票號碼字串才會跟 worst_level()/
    validate_extraction() 用的完全一致 (都經過 _fill_na())。回傳
    {發票號碼 (抓不到值時是 "N/A"): [原始頁碼 (1 起算), ...]}，交給本機
    轉檔工具判斷能不能把信心等級低的發票拆成另一份 PDF，不影響擷取結果。
    """
    entry = SUPPLIER_REGISTRY.get(key)
    if not entry:
        return {}
    if entry.get("force_ocr"):
        pages = extract_pages_from_pdf_force_ocr(pdf_path)
    else:
        pages = supplier_pages(pdf_path, key)
    result: Dict[str, List[int]] = {}
    for i, page_text in enumerate(pages, start=1):
        try:
            if not entry["detect"](page_text):
                continue
            rows = expand_to_rows(entry["parse"](page_text))
        except Exception:
            continue
        inv = rows[0].get("invoice_no", NA) if rows else NA
        result.setdefault(inv, []).append(i)
    return result


_CUSTOM_PAGES_CACHE: "OrderedDict[tuple, List[str]]" = OrderedDict()


def supplier_pages(pdf_path: str, key: Optional[str], **pdfplumber_kwargs) -> List[str]:
    """逐頁文字：供應商有登記 page_text 時用它 (空白頁退回預設擷取)，否則用
    extract_pages_from_pdf()。page_text 的結果有快取：同一份 PDF 擷取、稽核、
    列附件頁會各呼叫一次，不快取每次都要重新解析版面 (YUSEN 29 頁一次約 30 秒)。"""
    entry = SUPPLIER_REGISTRY.get(key) if key else None
    if not (entry and entry.get("page_text")) or is_spreadsheet(pdf_path):
        return extract_pages_from_pdf(pdf_path, **pdfplumber_kwargs)
    cache_key = (key,) + _pages_cache_key(pdf_path, pdfplumber_kwargs)
    if cache_key in _CUSTOM_PAGES_CACHE:
        _CUSTOM_PAGES_CACHE.move_to_end(cache_key)
        return list(_CUSTOM_PAGES_CACHE[cache_key])
    try:
        pages = entry["page_text"](pdf_path)
    except Exception:
        # 冷啟動偶爾失敗一次 (2026-11-17 OPL_USD 觀察到同一份檔案、同一套程式，
        # 新程序偶爾第一次失敗，重跑就正常)，重試一次；兩次都失敗才退回預設擷取
        try:
            pages = entry["page_text"](pdf_path)
        except Exception:
            return extract_pages_from_pdf(pdf_path, **pdfplumber_kwargs)
    if any(not p.strip() for p in pages):
        default = extract_pages_from_pdf(pdf_path, **pdfplumber_kwargs)
        if len(default) == len(pages):
            pages = [c if c.strip() else d for c, d in zip(pages, default)]
    _CUSTOM_PAGES_CACHE[cache_key] = pages
    while len(_CUSTOM_PAGES_CACHE) > _PAGES_CACHE_SIZE:
        _CUSTOM_PAGES_CACHE.popitem(last=False)
    return list(pages)


def _page_balances(entry: Dict, text: str) -> Optional[bool]:
    """一頁文字自己算得平嗎：明細加總 (含稅額) = 含稅總額，或明細金額 = 未稅總額。
    沒有總額規則或抓不到總額時回傳 None (不判斷)。"""
    try:
        items = entry["parse"](text).get("items") or []
        amount = sum(i.get("amount") or 0 for i in items)
        vat = sum(i.get("vat") or 0 for i in items)
        if entry.get("extract_grand_total"):
            total = entry["extract_grand_total"](text)
            if isinstance(total, (int, float)):
                return abs(amount + vat - total) <= 1
        if entry.get("extract_total"):
            total = entry["extract_total"](text)
            if isinstance(total, (int, float)):
                return abs(amount - total) <= 1
    except Exception:
        return None
    return None


def _page_header_complete(entry: Dict, text: str) -> bool:
    """這一頁的 INVOICE NO/CONSIGNEE 都抓到值。這兩欄通常來自同一段表頭文字，
    OCR 漏讀表頭時會一起缺值，用來在金額稽核都兜不起來時當另一個訊號
    (2026-11-27 CH100 答案：掃描頁的表頭常跟 INVOICE NO 疊在一起漏讀，跟金額
    讀錯是兩種各自獨立的 OCR 誤差，不能只看金額決定)。"""
    try:
        header = entry["parse"](text).get("header") or {}
    except Exception:
        return False
    return bool(header.get("invoice_no")) and bool(header.get("consignee"))


def _choose_page_variant(entry: Dict, original: str, psm_text: str, alt_text: str) -> str:
    """psm 版跟對比版都兜不起來時，三個版本裡選一個 (呼叫時已知 psm_text
    不平；原圖可能平、可能不平、也可能沒有稽核規則可比對)：
      1. 金額稽核有過、且 INVOICE NO/CONSIGNEE 都抓到的版本最優先 (原圖本身
         才正確時維持原本選原圖的行為，2026-11-18 低等級 D000604364：psm 6
         誤讀數字，原圖才對；這種情況原圖通常表頭也是完整的，這一層就會
         選到原圖，跟舊行為一致)。
      2. 都沒有「兩項都過」，但有版本的 INVOICE NO/CONSIGNEE 完整，優先選它
         (表頭缺值代表連這是哪一張發票都認不出來，比金額對不上更嚴重；金額
         不平至少還能看出是哪一張發票，人工只要核對一個數字。2026-11-27
         CH100 17092026105151：psm 6 抓到表頭但負號偶爾讀漏、金額就不平，
         原圖金額剛好對但整段表頭漏讀，兩者都是 ERROR，優先保留表頭完整的
         版本)。
      3. 都沒有完整表頭，選「金額稽核有過」的 (舊行為)。
      4. 都不過，選「有擷取到費用明細」的 (原圖常常整個金額欄都讀不到，
         退回原圖只會把這頁清空，比留著 OCR 結果更差；2026-11-23 GALUH
         Adidas 0500151/Pouchen 05000152：原圖沒有金額，退回後整張都是空的)。
      5. 都抓不到任何明細，退回原圖 (跟舊行為一致)。
    """
    candidates = (psm_text, alt_text, original)
    for text in candidates:
        if _page_balances(entry, text) and _page_header_complete(entry, text):
            return text
    for text in candidates:
        if _page_header_complete(entry, text):
            return text
    for text in candidates:
        if _page_balances(entry, text):
            return text
    for text in (psm_text, alt_text):
        if entry["parse"](text).get("items"):
            return text
    return original


def invoice_text(pdf_path: str, key: Optional[str],
                 **pdfplumber_kwargs) -> Tuple[str, List[int]]:
    """帳單常夾帶雜訊頁 (提單、條款、其他公司的發票…)。供應商有登記
    invoice_page (register_supplier()) 時，只把「帳單頁」合併成擷取用的文字，
    回傳 (文字, 附件頁的頁碼 (1 起算))；沒有登記或一頁都不符合時用全部頁面。"""
    pages = supplier_pages(pdf_path, key, **pdfplumber_kwargs)
    entry = SUPPLIER_REGISTRY.get(key) if key else None
    psm_rules = entry.get("ocr_psm") if entry else None
    if psm_rules and not is_spreadsheet(pdf_path):
        # 單一 int (舊寫法，搭配 ocr_psm_if) 轉成跟清單寫法一致的 [(psm, gate)]；
        # 清單寫法給同一家供應商、不同掃描子格式各用各的 psm (例如 DHL：掃描版
        # INBOUND 用 psm 6，掃描版多票 AWB 用 psm 12)，見 _dhl_is_scan_awb_scrambled()
        # (psm, gate)、或 (psm, gate, verify)、或 (psm, gate, verify, require_detect)；
        # verify 預設 True (下面的自我檢查)，require_detect 預設 True (要求
        # detect_supplier(頁) == key 才套用，跟舊行為一致)
        def _pad(r):
            r = tuple(r) + (True, True)
            return r[:4]
        rules = ([(psm_rules, entry.get("ocr_psm_if"), True, True)]
                 if isinstance(psm_rules, int) else [_pad(r) for r in psm_rules])
        pages = list(pages)
        for i in _scanned_page_indexes(pdf_path):
            page_is_key = detect_supplier(pages[i]) == key
            for psm, gate, verify, require_detect in rules:
                if require_detect and not page_is_key:
                    # require_detect=False 只給明確知道「這一頁單獨拿出來可能抓
                    # 不到供應商關鍵字」的格式用 (例如多票 AWB 帳單的明細頁單獨
                    # 一頁常沒有 "PT BIROTIKA SEMESTA/DHL EXPRESS"，只有第 1 頁
                    # 彙總表才有，2026-11-18 低等級 INV JKTIR002732507)；其餘格式
                    # 一律要先通過 detect_supplier==key 這層，不能只信 gate 自己
                    # 的判斷 (2026-11-18 迴歸測試 sample1/sample19 曾被誤蓋過)
                    continue
                if gate is not None and not gate(pages[i]):
                    continue
                original = pages[i]
                pages[i] = _ocr_page_with_psm(pdf_path, i, psm)
                if not verify:
                    # 這一頁單獨拿出來算金額稽核沒有意義 (例如多票 AWB 帳單的含稅
                    # 總額要跟第 1 頁彙總表合看)：改用該格式自己的 parse 嚴格驗證，
                    # 這裡不用再比對單頁總額 (2026-11-18 低等級 INV JKTIR002732507：
                    # 用單頁總額比對會誤判不平，退回原圖反而抓不到)
                    break
                # 自我檢查：這一頁的明細加總對不上帳單總額時，改用灰階 + 自動對比
                # 再 OCR 一次，對得上才採用 (GALUH 抽樣 0500047、0500071、0500086：
                # 原圖漏掉 TRUCKING 金額、把 9 讀成 1；有些帳單反而原圖才讀得對)。
                # psm 版跟對比版都不平時，退回原圖 (不然會卡住 psm 誤讀的版本，
                # 2026-11-18 低等級 D000604364：原圖本身正確，psm 6 把 477,800
                # 讀成 177,600 反而更差)
                if _page_balances(entry, pages[i]) is False:
                    alt = _ocr_page_with_psm(pdf_path, i, psm, contrast=True)
                    pages[i] = _choose_page_variant(entry, original, pages[i], alt)
                break
    check = entry.get("invoice_page") if entry else None
    keep = [i for i, p in enumerate(pages) if check(p)] if check else []
    if not keep:
        return "\n".join(pages), []
    noise = [i + 1 for i in range(len(pages)) if i not in keep]
    return "\n".join(pages[i] for i in keep), noise


# 前後不能接英文字母 (不用 \b：抽樣檔名 "f007_POU HUNG…" 的底線算字元)
_POU_FACTORY_RE = re.compile(r"(?<![A-Z])POU\s*-?\s*(YUEN|HUNG|CHEN|SUNG|LI|SHENG|YI)(?![A-Z])")


def _consignee_from_filename(path: str) -> Optional[str]:
    """檔名裡的寶成廠別 ("POUYUEN"、"POU HUNG"、"POULI") -> "POU YUEN" 這種寫法。
    檔名沒有時，看上兩層資料夾名稱 (越南資料夾 "…\\POU LI\\2025\\THANG 09\\…")。"""
    parts = os.path.normpath(path or "").split(os.sep)
    for part in reversed(parts[-3:]):
        m = _POU_FACTORY_RE.search(part.upper())
        if m:
            return f"POU {m.group(1)}"
    return None


# 最高指導原則第 7 點 (2026-11-18，2026-11-19 擴充成完整優先順序)：帳單內完全
# 找不到發票日期時，缺發票日期本身不算重大錯誤 (見最高指導原則第 5 點，只會
# 停在「中」)；但依序試下面三種來源頂替，補到了就能往上修正到「高」。
# 所有供應商都適用：
#   1. 檔名嵌入的月份 (月結單命名慣例，例如 "MOL LOGICTICS_APR.2025_....pdf"
#      的 "APR.2025"、"POU HUNG-DO-APR-2025.xls" 的 "-APR-2025"，或純數字的
#      "2025-04"/"202504"/"04-2025")，用該月最後一天。
#   2. 同一列的開船日 (onboard_date)，沒有才用到達日 (arrive_date) (使用者
#      2026-11-19：開船日優先)。
#   3. 帳單/對帳表文字裡出現的任何日期：有「到期日」類關鍵字的優先，否則取
#      文字裡最早的一個 (使用者 2026-11-19)。
# 三種都找不到時原樣保留 (缺日期仍只標 WARN，見第 5 點)，不亂猜。
_FILENAME_MONTH_NAME_RE = re.compile(r"([A-Za-z]{3})[.\-_](\d{4})")  # "APR.2025"
# 分隔字元可能是 "."、"-"、"_"，"-"/"_" 跟字母/數字一樣算 regex 的 \w，前後
# 不會有 \b 邊界，不能用 \b 錨點 (2026-11-18 發現：\b 版本完全抓不到)
_FILENAME_YEAR_MONTH_NUM_RE = re.compile(r"(?<!\d)(20\d{2})[.\-_](0[1-9]|1[0-2])(?!\d)")  # "2025-04"
_FILENAME_MONTH_YEAR_NUM_RE = re.compile(r"(?<!\d)(0[1-9]|1[0-2])[.\-_](20\d{2})(?!\d)")  # "04-2025"
_FILENAME_YYYYMM_RE = re.compile(r"(?<!\d)(20\d{2})(0[1-9]|1[0-2])(?!\d)")  # "202504" (無分隔)
# 前後用 (?<!\d)/(?!\d) 擋住更長數字的一部分 (例如發票號碼裡恰好有 6 位數字)，
# 數字格式風險比英文縮寫月份高，所以放在英文縮寫規則之後、依序比對 (2026-11-19)


def _last_day_of_month_str(year: int, month: int) -> Optional[str]:
    from suppliers_common_streamlit import _format_date_en
    last_day = calendar.monthrange(year, month)[1]
    return _format_date_en(last_day, month, year)


def _last_day_of_month_from_filename(path: str) -> Optional[str]:
    """檔名裡的月份 (英文縮寫或純數字年月) -> 該月最後一天的 'DD Mon YYYY'
    (例如 '30 Apr 2025')。四種寫法都抓不到時回傳 None。"""
    from suppliers_common_streamlit import _MONTH_NAME_TO_NUM
    base = os.path.basename(path or "")
    m = _FILENAME_MONTH_NAME_RE.search(base)
    if m:
        month = _MONTH_NAME_TO_NUM.get(m.group(1).upper())
        if month is not None:
            return _last_day_of_month_str(int(m.group(2)), month)
    m = _FILENAME_YEAR_MONTH_NUM_RE.search(base)
    if m:
        return _last_day_of_month_str(int(m.group(1)), int(m.group(2)))
    m = _FILENAME_MONTH_YEAR_NUM_RE.search(base)
    if m:
        return _last_day_of_month_str(int(m.group(2)), int(m.group(1)))
    m = _FILENAME_YYYYMM_RE.search(base)
    if m:
        return _last_day_of_month_str(int(m.group(1)), int(m.group(2)))
    return None


# 第 3 項「帳單文字裡任何日期」用的掃描規則：只認系統已知的日期寫法 (見
# _coerce_to_date() 上方的格式清單)，不亂猜新格式，降低誤判成其他數字的風險。
# 月份縮寫清單跟下面 _DATE_MONTH_ABBR_TO_NUM 是同一份，這裡先寫一次字面值，
# 避免模組載入順序問題 (_DATE_MONTH_ABBR_TO_NUM 定義在這份檔案後面)
_TEXT_SCAN_MONTH_ABBR = "JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC"
_TEXT_DATE_DD_MON_YYYY_RE = re.compile(
    rf"(?<!\w)(\d{{1,2}})[ .\-](?:{_TEXT_SCAN_MONTH_ABBR})[ .\-](\d{{4}})(?!\w)", re.IGNORECASE
)
_TEXT_DATE_NUMERIC_RE = re.compile(r"(?<!\d)(\d{1,2})[./\-](\d{1,2})[./\-](\d{4})(?!\d)")
_TEXT_DATE_ISO_RE = re.compile(r"(?<!\d)(\d{4})-(\d{1,2})-(\d{1,2})(?!\d)")
# 「到期日」類關鍵字 (英/越/印尼)，date 前面 40 字內出現就視為到期日，優先採用
_DUE_DATE_KEYWORDS = (
    "DUE DATE", "PAYMENT DUE", "DUE ON",
    "HAN THANH TOAN", "HẠN THANH TOÁN", "HAN TT", "HẠN TT", "NGAY HAN", "NGÀY HẠN",
    "JATUH TEMPO", "TANGGAL JATUH TEMPO",
)


def _scan_dates_in_text(text: str) -> List[Tuple[datetime.date, int]]:
    """掃出文字裡所有系統已知格式的日期，回傳 [(日期, 在文字裡的起始位置), ...]。
    組不出合法日期 (例如日期範圍超出 1~31/1~12) 的就跳過，不拋例外。"""
    from suppliers_common_streamlit import _MONTH_NAME_TO_NUM
    found: List[Tuple[datetime.date, int]] = []
    for m in _TEXT_DATE_DD_MON_YYYY_RE.finditer(text):
        month_part = text[m.start():m.end()].upper()
        month = next((v for k, v in _DATE_MONTH_ABBR_TO_NUM.items() if k in month_part), None)
        if month is None:
            continue
        try:
            found.append((datetime.date(int(m.group(2)), month, int(m.group(1))), m.start()))
        except ValueError:
            continue
    for m in _TEXT_DATE_NUMERIC_RE.finditer(text):
        try:
            found.append((datetime.date(int(m.group(3)), int(m.group(2)), int(m.group(1))), m.start()))
        except ValueError:
            continue
    for m in _TEXT_DATE_ISO_RE.finditer(text):
        try:
            found.append((datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3))), m.start()))
        except ValueError:
            continue
    return found


# 「文字裡任何日期」備援只排除這個年份以前的值：Excel 序號毀損算出來的
# 日期通常落在 1900 年代初 (Excel 日期序號起點)，這個年份以前視為毀損值。
_FALLBACK_DATE_YEAR_MIN = 2000


def _any_date_in_text(text: Optional[str]) -> Optional[str]:
    """帳單/對帳表文字裡找「任何日期」當發票日期的最後手段：有「到期日」類
    關鍵字在旁邊的優先，否則取文字裡最早的一個 (使用者 2026-11-19)。
    「旁邊」定義成關鍵字後面 40 字內最近的那個日期 (不是隨便哪個日期的前面
    40 字內有關鍵字就算)，避免抓到隔壁句子、跟關鍵字無關的另一個日期。"""
    if not text:
        return None
    # 只排除 Excel 序號毀損產生的離譜古代年份 (例如 1902)，不用
    # _invoice_year_plausible()：那個門檻只抓近 3 年內，會把真正久遠但正確
    # 的舊帳單日期 (例如 2020 年) 也當成不合理濾掉 (CH19 sample6 實測發現)。
    candidates = [c for c in _scan_dates_in_text(text) if c[0].year >= _FALLBACK_DATE_YEAR_MIN]
    if not candidates:
        return None
    upper_text = text.upper()
    due = []
    for kw in _DUE_DATE_KEYWORDS:
        start = 0
        while True:
            idx = upper_text.find(kw, start)
            if idx == -1:
                break
            kw_end = idx + len(kw)
            nearest = min(
                (c for c in candidates if kw_end <= c[1] <= kw_end + 40),
                key=lambda c: c[1], default=None,
            )
            if nearest:
                due.append(nearest)
            start = kw_end
    pool = due or candidates
    best_date = min(pool, key=lambda t: t[0])[0]
    from suppliers_common_streamlit import _format_date_en
    return _format_date_en(best_date.day, best_date.month, best_date.year)


# 發票日期年份的合理範圍：超出這個範圍視為最高指導原則第 7 點說的「日期明顯
# 有誤、不合理」(2026-11-26 新增)。之前只檢查格式合不合法 (_coerce_to_date()
# 轉得出來就採用)，但原帳單常見「年份打錯」或 Excel 格式誤判 (例如某欄本來是
# 數字卻被當成日期序號)，格式仍然合法、年份卻離譜 (1900、2017、2206、2626
# 等實際樣本)，舊版不會觸發備援鏈。只套用在 invoice_date，不影響 onboard_date/
# arrive_date (到達日排到比發票日期晚半年以上，確認是供應商系統本身的排程，
# 不是擷取錯誤，不屬於這條規則管的範圍)。
# 往前的門檻原本是 3 年，2027-01-02 發現 BD16_FLORA 一張真實帳單 (2023-12-11
# 開的 IMPORT 結算單，business 延遲到 2026 年才結算付款) 被這個門檻誤判成
# 「不合理」，結果被備援鏈換成同一頁裡最早出現的 LC Date (2023-07-26)，
# 蓋掉了帳單本身正確的 Bill Date。問題本質：門檻是「今天」往前推算的移動
# 視窗，只要時間經過，原本合理的舊帳單就會被擠出視窗外 (ticking time bomb)。
# 放寬到 5 年：已知的錯誤樣本 (1900、2017、2206、2626，見上方註解，來自
# VN03 Excel 欄位比對錯誤) 差距都遠大於 5 年，一樣會被擋下；同時給延遲結算
# 的舊帳單多一點緩衝。
_INVOICE_YEAR_MIN_OFFSET = 5   # 往前最多抓到 5 年前的帳單
_INVOICE_YEAR_MAX_OFFSET = 1   # 往後最多容許跨到明年初


def _invoice_year_plausible(year: int) -> bool:
    today = datetime.date.today()
    return today.year - _INVOICE_YEAR_MIN_OFFSET <= year <= today.year + _INVOICE_YEAR_MAX_OFFSET


def _fill_missing_invoice_date(rows: List[Dict], pdf_path: str, text: Optional[str] = None) -> None:
    """rows 裡缺 invoice_date 的列，依序試這些來源頂替 (見上方最高指導原則
    第 7 點)：1) 檔名月份 2) 同列的開船日/到達日 3) 文字裡任何日期。
    每一列各自判斷；三種都找不到、或這一列本來就有日期時，原樣保留。
    供應商規則標成 NA_CONFIRMED 的列 (這一列自己沒有日期，例如 VAT 彙總列、
    壓車表) 一樣套用這三種備援，只有三種都找不到時才顯示 NA (使用者
    2026-11-21 規定：所有供應商都適用，缺日期優先找得到就填，不要直接
    留 N/A)。
    帳單本身寫了發票日期、但日期值無效 (例如「32 Dec 2024」12 月沒有 32 號)，
    或格式合法但年份明顯不合理 (_invoice_year_plausible() 判斷，例如年份打錯
    或 Excel 格式誤判)，一樣視為缺日期套用這三種備援；三種都補不到時保留
    原始的無效值 (使用者 2026-11-22 規定：所有供應商都適用，跟「完全沒寫
    日期」一視同仁)。"""
    filename_fallback = _last_day_of_month_from_filename(pdf_path)
    text_fallback: Optional[str] = None
    text_fallback_tried = False
    for row in rows:
        if row.get("invoice_date") == NA_CONFIRMED:
            row["invoice_date"] = NA
        raw = row.get("invoice_date")
        coerced = _coerce_to_date(raw) if raw not in (None, "", NA) else None
        if coerced is not None and _invoice_year_plausible(coerced.year):
            continue
        if filename_fallback:
            row["invoice_date"] = filename_fallback
            continue
        onboard = row.get("onboard_date")
        arrive = row.get("arrive_date")
        if onboard not in (None, "", NA):
            row["invoice_date"] = onboard
            continue
        if arrive not in (None, "", NA):
            row["invoice_date"] = arrive
            continue
        if not text_fallback_tried:
            text_fallback = _any_date_in_text(text)
            text_fallback_tried = True
        if text_fallback:
            row["invoice_date"] = text_fallback


def parse_invoice_pdf(pdf_path: str, supplier_key: Optional[str] = None,
                       **pdfplumber_kwargs) -> Tuple[Optional[str], List[Dict], str]:
    """讀取PDF、自動判斷供應商 (若未指定)、用對應規則擷取欄位。
    回傳 (辨識到的供應商key或None, 展開後的rows列表, 原始文字)。

    對 multi_page 供應商 (參見 register_supplier())，rows 可能包含好幾張
    不同發票各自的列 (一頁一張發票)，呼叫端要用 invoice_no 分組。
    """
    text = extract_text_from_pdf(pdf_path, **pdfplumber_kwargs)
    key = supplier_key or detect_supplier(text)

    if is_spreadsheet(pdf_path):
        entry = SUPPLIER_REGISTRY.get(key) if key else None
        book = read_spreadsheet(pdf_path)
        if entry and entry.get("sheet_parse"):
            # 這家供應商辨識得出來：sheet_parse() 真的回傳 0 筆時 (例如
            # KH02-HMH_USD 的 OFFICIAL RECEIPT，付款收據不是供應商帳單、
            # 使用者規定不轉任何費用列) 就是正確答案，不要補一筆假的空白列；
            # 「整份檔案辨識不出供應商」才需要下面 else 分支的空白列提示。
            rows = [row for parsed in entry["sheet_parse"](book)
                    for row in expand_to_rows(parsed)]
        else:
            rows = expand_to_rows({"header": {}, "items": [{}]})
        # 帳單內沒有客戶名稱時，用檔名裡的寶成廠別補 (使用者 2026-10-27：
        # "POU HUNG 09-26 … .xlsx" -> POU HUNG)
        customer = _consignee_from_filename(pdf_path)
        if customer:
            for row in rows:
                if row.get("consignee") in (None, "", NA):
                    row["consignee"] = customer
        book_text = "\n".join(sheet_text(name, sheet_rows) for name, sheet_rows in book.sheets)
        _fill_missing_invoice_date(rows, pdf_path, book_text)
        _normalize_descriptions(key, rows)
        return key, rows, text

    # PDF 只看註冊時的 multi_page (同時有 Excel 規則的供應商，multi_page 只是比對分組用)；
    # 第 3 項「文字裡任何日期」要用各自那一頁的文字 (不能用整份 PDF，否則會混進
    # 別張發票的日期)，所以補值動作在 _parse_multi_page_pdf() 裡面逐頁做
    if key in SUPPLIER_REGISTRY and SUPPLIER_REGISTRY[key].get("multi_page_pdf"):
        rows = _parse_multi_page_pdf(pdf_path, key, **pdfplumber_kwargs)
        _normalize_descriptions(key, rows)
        return key, rows, text

    if key and key in SUPPLIER_REGISTRY:
        page_text = invoice_text(pdf_path, key, **pdfplumber_kwargs)[0]
        parsed = SUPPLIER_REGISTRY[key]["parse"](page_text)
    else:
        parsed = {"header": {}, "items": [{}]}
        page_text = text
    rows = expand_to_rows(parsed)
    _fill_missing_invoice_date(rows, pdf_path, page_text)
    _normalize_descriptions(key, rows)
    return key, rows, text


# ---------------------------------------------------------------------------
# 5. 比對評分：擷取結果 vs 正確答案
# ---------------------------------------------------------------------------

# 全系統目前只有這三種日期字串格式會被 parse_xxx() 吐出來（見
# suppliers_streamlit.py 裡各家 _xxx_format_date()/_xxx_parse_date() 最終
# 的回傳格式）：
#   1. "DD Mon YYYY"（例如 "08 Apr 2025"）：絕大多數供應商共用的
#      _format_date_en()/_format_date_en_from_month_name()。
#   2. "YYYY-MON-DD"（例如 "2026-JUN-11"）：INDOPROSTIME 系列專用的
#      _indo_format_date()。
#   3. "DD/MM/YYYY"（例如 "08/04/2025"）：PUTRA_SEJAHTERA_SENTOSA 專用的
#      _pss_format_date()。
#   4. "DD.Mon.YYYY"（例如 "31.Aug.2026"）：MAERSK INVOICE DATE 專用的
#      _maersk_extract_invoice_date() (為了跟正確答案的文字儲存格比對，刻意
#      保留點分隔)；跟格式 1 只差在分隔符號，共用同一個 regex。
# _coerce_to_date() 把這幾種格式統一解析成真正的 datetime.date，供輸出
# Excel 時寫成日期型別儲存格用；往後若有供應商新增其他格式，在這裡
# 多加一個 regex 分支即可，不用改任何供應商自己的 parse_xxx()。
_DATE_FMT_DD_MON_YYYY = re.compile(
    r"^(\d{1,2})(?:\s+|\.)([A-Za-z]{3})(?:\s+|\.)(\d{4})$"
)
_DATE_FMT_YYYY_MON_DD = re.compile(
    r"^(\d{4})-([A-Za-z]{3})-(\d{1,2})$"
)
_DATE_FMT_DD_SLASH_MM_SLASH_YYYY = re.compile(
    r"^(\d{1,2})/(\d{1,2})/(\d{4})$"
)
_DATE_MONTH_ABBR_TO_NUM = {
    "JAN": 1, "FEB": 2, "MAR": 3, "APR": 4, "MAY": 5, "JUN": 6,
    "JUL": 7, "AUG": 8, "SEP": 9, "OCT": 10, "NOV": 11, "DEC": 12,
}


def _coerce_to_date(value) -> Optional[datetime.date]:
    """把擷取結果裡「語意是日期」的值轉成真正的 datetime.date，轉不出來
    (None、"N/A"、空字串、格式不認得) 就回傳 None，呼叫端視為「這欄不是
    日期，照原樣輸出」，不要讓這個函式拋例外中斷整個輸出流程。
    """
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value
    if not isinstance(value, str):
        return None
    text = value.strip()
    if not text or _is_na(text):
        return None

    m = _DATE_FMT_DD_MON_YYYY.match(text)
    if m:
        day_s, month_abbr, year_s = m.groups()
        month = _DATE_MONTH_ABBR_TO_NUM.get(month_abbr.upper())
        if month:
            try:
                return datetime.date(int(year_s), month, int(day_s))
            except ValueError:
                return None
        return None

    m = _DATE_FMT_YYYY_MON_DD.match(text)
    if m:
        year_s, month_abbr, day_s = m.groups()
        month = _DATE_MONTH_ABBR_TO_NUM.get(month_abbr.upper())
        if month:
            try:
                return datetime.date(int(year_s), month, int(day_s))
            except ValueError:
                return None
        return None

    m = _DATE_FMT_DD_SLASH_MM_SLASH_YYYY.match(text)
    if m:
        day_s, month_s, year_s = m.groups()
        try:
            return datetime.date(int(year_s), int(month_s), int(day_s))
        except ValueError:
            return None

    return None


# OCR 常把形狀相近的字元讀錯；只收錄「單一字元 -> 單一字元」且兩個字元
# 不會同時出現在同一個合法值裡的組合，才不會誤改到本來就對的字。
_OCR_CONFUSABLES: Dict[str, str] = {
    "$": "S", "O": "0", "0": "O", "I": "1", "1": "I", "B": "8", "8": "B",
}


def fix_ocr_confusion(value: str, expected_re: "re.Pattern") -> str:
    """欄位格式已知時 (例如 SHIPMENT 號碼固定是「S+數字」，不可能是其他字元)，
    擷取到的字串不符合 expected_re 就試著用常見 OCR 誤讀對照表
    (_OCR_CONFUSABLES) 逐一換字，換成第一個符合格式的結果就回傳；每個字元
    只試換一次，都不符合就照原樣傳回，呼叫端自行判斷要不要當作抓不到。
    只能用在格式已知、唯一合法的欄位，不要用在地址/品名等自由文字欄位
    (OCR 誤讀對照表一改就可能把本來對的字改錯，自由文字沒有格式可以驗證
    對不對)。"""
    if expected_re.fullmatch(value):
        return value
    for i, ch in enumerate(value):
        repl = _OCR_CONFUSABLES.get(ch)
        if not repl:
            continue
        candidate = value[:i] + repl + value[i + 1:]
        if expected_re.fullmatch(candidate):
            return candidate
    return value


def normalize_value(value) -> str:
    """統一轉成好比對的字串：去除空白/大小寫差異，日期物件轉成固定格式，
    數字不管原本是 int/float/字串、有沒有多餘的小數位 (例如 '11.810' 對
    11.81、'1076510528' 對 1076510528)，都統一轉成同一種數字字串比較，
    這樣不會因為型態或多餘的零而誤判成不相符。
    """
    if value is None:
        return ""
    if isinstance(value, (datetime.date, datetime.datetime)):
        # 日期一律用「DD Mon YYYY」(月份英文縮寫) 表示，和 suppliers.py 的
        # _format_date_en() 統一；大小寫交給下面文字分支一致處理 (轉大寫)，
        # 這裡先轉成和文字分支相同的大寫，確保兩邊比對時格式完全一致。
        return value.strftime("%d %b %Y").upper()

    # 先嘗試當數字比對 (int/float本身，或看起來像數字的字串)
    if isinstance(value, (int, float)):
        num = float(value)
        return f"{num:.6f}".rstrip("0").rstrip(".")

    text = str(value).strip()
    if re.fullmatch(r"-?\d+(\.\d+)?", text):
        num = float(text)
        return f"{num:.6f}".rstrip("0").rstrip(".")

    # 使用者的正確答案 Excel 有時會把金額打成「英式千分位逗號」文字
    # (例如 '100,000') 而不是真正的 Excel 數字儲存格，去掉逗號後如果變成
    # 純數字，一樣當數字比對，不要因為多了逗號就跟擷取結果 (int 100000)
    # 判定成不相符。
    no_comma = text.replace(",", "")
    if re.fullmatch(r"-?\d+(\.\d+)?", no_comma):
        num = float(no_comma)
        return f"{num:.6f}".rstrip("0").rstrip(".")

    # 有些供應商的正確答案 Excel 日期欄位是純文字 "DD/MM/YYYY"（不是 Excel
    # 日期型別儲存格），但同一家供應商不同月份的帳單，使用者準備正確答案
    # 時有時候又存成真正的 Excel 日期型別（上面的 datetime 分支會轉成
    # "DD Mon YYYY"）。兩種情況都要能跟系統擷取出來的日期值比對成功，所以
    # 純文字的 "DD/MM/YYYY" 也統一轉成跟 datetime 分支一樣的 "DD Mon YYYY"
    # 格式，不要只是單純大寫比較文字。句點分隔的 "DD.MM.YYYY" (例如 KN 空運
    # 答案 "10.06.2025") 也一樣。
    slash_date_m = re.fullmatch(r"(\d{1,2})[/.](\d{1,2})[/.](\d{4})", text)
    if slash_date_m:
        try:
            day_i, month_i, year_i = (int(g) for g in slash_date_m.groups())
            parsed = datetime.date(year_i, month_i, day_i)
        except ValueError:
            parsed = None
        if parsed is not None:
            return parsed.strftime("%d %b %Y").upper()

    # 其他供應商專用的日期文字格式 ("2026-SEP-02"、"31.Aug.2026"，見
    # _coerce_to_date() 上方說明) 也統一轉成 "DD MON YYYY"：正確答案 Excel
    # 改成真正的日期型別儲存格後 (上面 datetime 分支)，擷取出來的日期文字
    # 才比對得起來。
    date_value = _coerce_to_date(text)
    if date_value is not None:
        return date_value.strftime("%d %b %Y").upper()

    text = text.upper()
    text = re.sub(r"\s+", " ", text)
    return text.rstrip(",")


def _is_na(value) -> bool:
    """判斷『正確答案』這一格是不是 N/A (代表這欄位對這張帳單不適用)。
    涵蓋 None、空字串、不分大小寫/前後空白的 'N/A' 字樣，以及 pandas 幫
    「某幾列有值、某幾列整欄都空白」的欄位 (例如 vat 這種逐筆明細欄位，
    不是每一筆費用都有稅額) 自動補的 NaN (浮點數)——一整欄混著數字跟空白
    時，pandas 會把空白轉成 float('nan')，不是 None，字面轉成字串是
    'nan'，不先特判會被誤判成「有值、只是文字是 nan」而算不相符。
    """
    if value is None:
        return True
    if isinstance(value, float) and math.isnan(value):
        return True
    text = str(value).strip()
    return text == "" or text.upper() == "N/A"


def compare_rows(rows: List[Dict], reference_rows: pd.DataFrame) -> List[Dict]:
    """比對「一張帳單」擷取出來的 rows (可能有多筆費用) 與正確答案
    (reference_rows：同一張發票在正確答案 Excel 裡的所有列)。

    抬頭欄位只比對一次 (取第一列)；費用明細 (description+amount) 用集合
    比對，不要求擷取順序跟正確答案一致。
    """
    if not rows or reference_rows is None or reference_rows.empty:
        return []

    results = []
    first_row = rows[0]
    ref_first = reference_rows.iloc[0].to_dict()

    for code in HEADER_FIELD_CODES:
        ext_val = first_row.get(code, NA)
        ref_val = ref_first.get(code, NA)
        if _is_na(ref_val):
            # 正確答案本來就是 N/A：代表這個欄位對這張帳單不適用 (例如沒有
            # 提單的帳單，MBL NO./Container no. 本來就沒有值)，不管擷取結果
            # 抓到什麼都不該算錯，也不計入正確率的分母 (使用者需求)。
            status = "⚪ 略過（正確答案為 N/A）"
        else:
            match = normalize_value(ext_val) == normalize_value(ref_val)
            status = "✅ 相符" if match else "❌ 不相符"
        results.append({
            "欄位": DISPLAY_HEADERS[code].split("\n")[0],
            "擷取結果": ext_val,
            "正確答案": ref_val,
            "結果": status,
        })

    # 大部分供應商每張帳單的抬頭欄位 (發票號碼、Order No.、船名…等) 整張
    # 帳單只有一個值，已經在上面「只用第一列」比對過一次。但少數供應商
    # (例如 PT. TRANS DAYA PRIMA / YJE_TATA 的 Order No.，或 DHL 一張發票
    # 裡有好幾個提單/航次時的 B/L NO.、開船日、啟運港、目的港) 是「每一筆
    # 費用明細各自有自己的抬頭值」，光比對第一列沒辦法驗證到第二、第三筆
    # 費用明細的單號/日期/港口對不對。這裡動態偵測：只要擷取結果或正確
    # 答案裡，同一張帳單的某個抬頭欄位出現超過一種不同的值，就自動把該
    # 欄位也一起納入「逐筆費用明細」的比對 key (不限於 order_no，未來任何
    # 供應商只要有「每筆費用各自不同」的抬頭欄位都會自動被抓進來)；否則
    # 沿用原本「只比 Description/Amount」的做法，對其餘欄位整張帳單只有
    # 一個值的供應商完全不影響既有的比對結果跟顯示格式。
    varying_codes = []
    for code in HEADER_FIELD_CODES:
        ext_vals = {normalize_value(r.get(code)) for r in rows}
        ref_vals = (
            {normalize_value(v) for v in reference_rows[code]}
            if code in reference_rows.columns else set()
        )
        if len(ext_vals) > 1 or len(ref_vals) > 1:
            varying_codes.append(code)

    # 逐筆費用明細比對的欄位：description/amount 一定都要比對，但像 vat
    # 這種「比較晚才加進來」的明細欄位，舊版供應商範本 (還沒加這欄) 整份
    # 正確答案根本沒有這個資料，不是「這筆費用剛好沒有稅額」。如果不分青
    # 紅皂白把 vat 一律納入比對 key，擷取結果真的抓到稅額時反而會被這種
    # 舊範本誤判成不相符 (正確答案那邊因為整欄都沒資料被當成空白，兩邊就
    # 對不起來)。這裡只有當「這份正確答案裡這個欄位確實有填過至少一筆非
    # 空白值」才納入比對，沒有填過就當作這個欄位對這張帳單不適用，不納入
    # 比對 key (跟 HEADER_FIELD_CODES 的 varying_codes 是同一種「選擇性
    # 啟用」精神，只是判斷條件不同：varying_codes 看「是否不只一種值」，
    # 這裡看「正確答案是否真的用過這個欄位」)。
    def _norm_item_field(value):
        return "" if _is_na(value) else normalize_value(value)

    item_codes = ["description", "amount"]
    for code in ITEM_FIELD_CODES:
        if code in item_codes:
            continue
        ref_has_data = code in reference_rows.columns and reference_rows[code].apply(
            lambda v: not _is_na(v)
        ).any()
        if ref_has_data:
            item_codes.append(code)
    item_labels = [DISPLAY_HEADERS[c].split("\n")[0] for c in item_codes]

    if varying_codes:
        extra_labels = [DISPLAY_HEADERS[c].split("\n")[0] for c in varying_codes]
        item_label = "/".join(item_labels) + "/" + "/".join(extra_labels)

        # varying_codes 裡的欄位也要用 _norm_item_field (不是 normalize_value)
        # 把 N/A 統一轉成同一個空字串再比較：像 KUEHNE NAGEL 的 Volume 這種
        # 「只有某幾筆費用才有值 (例如逐櫃費用)、其他筆留空」的欄位，擷取結果
        # 留空時填的是 NA 常數 "N/A"，但正確答案 Excel 整欄裡只要「有些列有
        # 值、有些列空白」就會被 pandas 自動補 float('nan')——這兩種「空白」
        # 字面轉成字串不一樣 ("N/A" vs "nan")，如果直接用 normalize_value()
        # 逐字比較會被誤判成不相符，所以這裡跟 item_codes 用同一套、對 N/A
        # 有特判的 _norm_item_field()。
        def _item_key(r):
            return tuple(_norm_item_field(r.get(c)) for c in item_codes) + \
                tuple(_norm_item_field(r.get(c)) for c in varying_codes)
    else:
        item_label = "/".join(item_labels)

        def _item_key(r):
            return tuple(_norm_item_field(r.get(c)) for c in item_codes)

    def _item_fmt(t):
        return " / ".join(str(x) for x in t)

    ext_items = {_item_key(r) for r in rows}
    ref_items = {_item_key(r) for _, r in reference_rows.iterrows()}

    for key in sorted(ext_items & ref_items):
        results.append({"欄位": item_label, "擷取結果": _item_fmt(key),
                         "正確答案": _item_fmt(key), "結果": "✅ 相符"})
    for key in sorted(ext_items - ref_items):
        results.append({"欄位": item_label, "擷取結果": _item_fmt(key),
                         "正確答案": "(正確答案沒有)", "結果": "❌ 不相符"})
    for key in sorted(ref_items - ext_items):
        results.append({"欄位": item_label, "擷取結果": "(未擷取到)",
                         "正確答案": _item_fmt(key), "結果": "❌ 不相符"})

    return results


def _mol_is_draft_series(invoice_no: str) -> bool:
    """VN09 MOL CONSOLIDATION SERVICE 的草稿發票 (使用者 2026-11-10 答案：
    Số (No) 空白時，INVOICE NO 只填 Ký hiệu，例如 "1C25TMC")：格式是「數字
    開頭、不含 '-'」。已核發的正式發票補了 Số 之後是 "1C25TMC-00003114"
    (含 '-')，CargoWise Debit Note 的 SHIPMENT 號碼一定是英文字母開頭
    (例如 "SAEM11Y00151")，兩種都不符合這個判斷，不受影響。"""
    return bool(invoice_no) and invoice_no[0].isdigit() and "-" not in invoice_no


def _group_rows_by_invoice(rows: List[Dict], supplier_key: Optional[str] = None) -> Dict[str, List[Dict]]:
    """依發票號碼分組。VN09 MOL 的草稿發票 (Số 空白) 全部共用同一個 Ký hiệu
    當發票號碼 (例如 "1C25TMC")，同一個月常有上百張不同訂艙 (Order No.)
    各自獨立的發票：只靠發票號碼分組會把它們全部併成一張，金額勾稽會把
    不同發票的明細加在一起 (使用者 2026-11-16 回報「辨識等級(低)」)。這裡
    只有 MOL 的草稿發票才額外用 Order No. 細分 (VAT 列本身的 Order No.
    是 N/A，沿用同一張發票前一筆品項列的 Order No.，見 _molcs_parse_page()
    說明)；其他供應商、MOL 自己的正式發票/Debit Note 完全不受影響。

    同一個 Order No. 有時真的對應「兩張」各自獨立的草稿發票 (2026-11-18
    抽查發現：運費另開一張 0% 稅率發票、在地雜費又開一張 8% 稅率發票，
    船務單據上是同一個訂艙號碼，但帳務上是兩張各自合計、各自勾稽的發票)。
    只看 Order No. 分組會把兩張合併成一張，金額勾稽一定對不起來。這裡用
    「VAT 列 (這張發票的結尾) 出現過後，同一個 Order No. 又冒出新的品項列」
    當作『其實是下一張發票』的訊號，重新開一組 (groups 的 key 加上 -2、
    -3...)；沒有這種情況時 (絕大多數) 行為跟以前完全一樣。"""
    groups: Dict[str, List[Dict]] = {}
    last_order: Dict[str, str] = {}
    closed_orders: set = set()
    reopen_count: Dict[tuple, int] = {}
    for row in rows:
        inv_no = normalize_value(row.get("invoice_no"))
        if supplier_key == "CH03":
            # CH03 (荣庆) 一份 PDF 是一份整月請款明細，只有一個合計金額可以
            # 勾稽；少數品項已經開立發票時 invoice_no 會跟其他列不同，不能
            # 因此被拆成另一組「沒有總額可比對」(NO_TOTAL_AUDIT)，整份都用
            # 同一組 (跟 validate_extraction() 比對稽核結果時的強制 key 一致)。
            inv_no = "__CH03_ALL__"
        elif supplier_key == "MOL" and _mol_is_draft_series(inv_no):
            raw_order = normalize_value(row.get("order_no"))
            is_summary_row = raw_order in ("N/A", "", None)
            if is_summary_row:
                order = last_order.get(inv_no)
            else:
                order = raw_order
                base = (inv_no, order)
                if base in closed_orders:
                    reopen_count[base] = reopen_count.get(base, 1) + 1
                    closed_orders.discard(base)
                last_order[inv_no] = order
            if order:
                base = (inv_no, order)
                n = reopen_count.get(base, 1)
                inv_no = f"{inv_no}#{order}" + (f"-{n}" if n > 1 else "")
                if is_summary_row:
                    closed_orders.add(base)
        groups.setdefault(inv_no, []).append(row)
    return groups


def compare_multi_invoice_rows(rows: List[Dict], reference_df: Optional[pd.DataFrame]) -> List[Dict]:
    """multi_page 供應商專用比對：rows 裡可能混著好幾張不同發票各自的列
    (一份 PDF 有好幾頁、每頁是一張獨立發票)，所以不能像一般供應商一樣只
    取第一列當抬頭比對——這裡先用 invoice_no 把 rows 分組，每組各自去
    reference_df (完整的正確答案表格，不是預先篩過某一張發票的子集) 找出
    同一個 invoice_no 的正確答案列，分別呼叫 compare_rows() 後把所有結果
    串起來，這樣每張發票的抬頭欄位都會各自比對一次。

    ⚠️ 重要防呆 (2026-09 修正，適用「所有」multi_page 供應商，包含未來新增
    的供應商，不用每加一家就重寫一次)：
    如果某張發票的 invoice_no 在 reference_df 裡完全找不到對應的列 (最常見
    情境：使用者一次上傳好幾家供應商的 PDF，但『正確答案 Excel』只包含其中
    一部分供應商的資料，或是漏放了某張發票)，舊版做法是這張發票直接被
    compare_rows() 回傳空 list、整個跳過不計入比對結果。這樣會造成一個很
    隱密的假象：compute_accuracy() 看到「這份 PDF 完全沒有可比對的欄位」時
    會依照『正確答案全是 N/A』的防禦邏輯回傳 1.0 (100%)，介面上看起來像是
    滿分過關，但「逐欄比對明細」卻完全沒有這張發票的任何一列——使用者只會
    看到正確率 100% 卻找不到比對明細，很容易誤以為是程式漏寫了這家供應商
    的比對邏輯 (但其實只是正確答案 Excel 裡沒有這張發票的資料)。
    這裡改成：找不到對應正確答案時，明確產生一筆「❌ 不相符」的提示列，
    這樣 (1) compute_accuracy() 會正確反映『沒有比對到』不是『滿分』，
    (2) 「逐欄比對明細」一定會顯示這張發票、並清楚寫出原因，不會整張消失。
    """
    if not rows or reference_df is None or reference_df.empty or "invoice_no" not in reference_df.columns:
        return []
    results: List[Dict] = []
    groups = _group_rows_by_invoice(rows)
    ref_inv_norm = reference_df["invoice_no"].map(normalize_value)
    for inv_no, group_rows in groups.items():
        ref_subset = reference_df[ref_inv_norm == inv_no]
        if ref_subset.empty:
            results.append({
                "欄位": "⚠️ Invoice No",
                "擷取結果": group_rows[0].get("invoice_no", NA) if group_rows else NA,
                "正確答案": "(正確答案 Excel 裡找不到這個發票號碼，請確認有沒有漏放這張發票的資料)",
                "結果": "❌ 不相符",
            })
            continue
        results.extend(compare_rows(group_rows, ref_subset))
    return results


def compute_accuracy(results: List[Dict]) -> float:
    """正確率 = 相符欄位數 / 有意義的比對欄位數。

    正確答案是 N/A 的欄位 (結果以 "⚪" 開頭) 完全不計入分母，符合「正確答案
    是 N/A 時，不管擷取結果如何都不影響正確率」的需求；如果一張帳單所有
    欄位的正確答案都是 N/A (理論上不會發生，但防禦性處理)，視為 100%。
    """
    counted = [r for r in results if not r["結果"].startswith("⚪")]
    if not counted:
        return 1.0
    matched = sum(1 for r in counted if r["結果"].startswith("✅"))
    return matched / len(counted)


def quality_score(rows: List[Dict]) -> float:
    """沒有正確答案 Excel 時的自我檢查分數：欄位有抓到值(不是N/A)的比例。
    僅供迴圈挑選較好的擷取設定用，不是跟人工核對過的正確率。
    """
    if not rows:
        return 0.0
    total = ok = 0
    for row in rows:
        for v in row.values():
            total += 1
            if v and v != NA:
                ok += 1
    return ok / total if total else 0.0


# 印尼供應商金額稽核的容許誤差 (IDR)：100 以內都不算錯誤 (使用者 2026-11-03 規定，
# 所有印尼供應商適用)。美元帳單不適用 (100 USD 不是小數點誤差)，列在這裡排除。
INDO_AUDIT_TOLERANCE = 100
VN_AUDIT_TOLERANCE = 100  # 越南 VND 帳單的容許誤差 (使用者 2026-11-04 原則，只適用 VND)
NON_IDR_SUPPLIERS = {"OPL_USD"}


def audit_tolerance(supplier_key: Optional[str]) -> float:
    """金額稽核的容許誤差：印尼供應商 (供應商編號 ID 開頭、非美元帳單) 為 100，
    其他為 ±1 (四捨五入誤差)。越南 VND 帳單的 100 見 vnd_tolerance()。"""
    if supplier_key and supplier_number(supplier_key).startswith("ID") \
            and supplier_key not in NON_IDR_SUPPLIERS:
        return INDO_AUDIT_TOLERANCE
    return 1


def vnd_tolerance(page_text: str) -> float:
    """越南供應商一頁帳單的容許誤差。幣別依供應商國家 (越南 = VND)：
    文字沒有 USD 就視為 VND，給 VN_AUDIT_TOLERANCE (100)；有 USD (含混合幣別) 維持 ±1。
    (Excel 帳單文字常沒有 VND 字樣，所以用國家預設，見 CLAUDE.md 幣別規則)

    CargoWise PRO FORMA INVOICE (DHL_VN/DSV_VN/YUSEN) 的運費項目常印
    "Freight USD 5.744,10 @ 26465,000000" 這種匯率說明文字，但該頁的
    "CHARGES IN VND"/"TOTAL VND" 才是實際計價、稽核用的金額，不是真的
    USD 計價帳單；"TOTAL VND" 這個明確標記優先於單純的 "USD" 字樣出現與否
    (2026-11-21 抽查 DHL_VN JUL.2026：OCR 單一位數誤差被這個誤判成 ±1
    容許誤差，變成 ERROR)。"TOTAL USD" 才是真的以美元計價的帳單。"""
    upper = (page_text or "").upper()
    if re.search(r"TOTAL[ \t]+VND\b", upper):
        return VN_AUDIT_TOLERANCE
    if re.search(r"TOTAL[ \t]+USD\b", upper):
        return 1
    if "USD" not in upper:
        return VN_AUDIT_TOLERANCE
    return 1


def audit_invoice_totals(
    supplier_key: Optional[str],
    pdf_path: str,
    rows: List[Dict],
    **pdfplumber_kwargs,
) -> List[Dict]:
    """稽核『系統擷取出來的費用總額』是否跟帳單本身寫的總額一致，有三項
    各自獨立的稽核 (哪一項有做，取決於這家供應商有沒有實作對應的擷取
    規則，見 register_supplier())：

    1. 未稅總額稽核 (需要 extract_total)：系統擷取到的費用明細加總 (不含
       VAT) 要跟帳單本身寫的『未稅總額』(Total (Excl. VAT) / Sub Total /
       DPP…，依供應商命名不同) 一致。
    2. 含稅總額稽核 (需要 extract_grand_total)：未稅費用加總 + 每筆費用
       的『加總類』VAT 加總 (排除 deduction_prefixes 指定的扣除類稅金，
       見下)，要等於帳單本身寫的『含稅總額』(Total Amount Due / Amount
       Due / Total / GRAND TOTAL…，依供應商命名不同)。這一項不要求供應商
       一定要有逐筆 VAT (沒有 VAT 欄位的供應商，VAT 加總自然是 0)。
    3. 實付金額稽核 (需要 extract_final_total)：含稅總額 (第 2 項的計算
       結果) 再減掉 deduction_prefixes 指定的『扣除類』VAT 加總 (例如
       印尼供應商常見的 PPH 代扣稅)，要等於帳單本身寫的『實付金額』
       (例如 "TOTAL YANG DIBAYAR")。沒有扣除類稅金的供應商，扣除加總
       自然是 0 (等同『含稅總額 = 實付金額』)。

    三項稽核互相獨立：只實作其中幾項的供應商，只會做對應的那幾項；一項都
    沒實作的供應商回傳空列表，代表『這家供應商還沒辦法自動稽核』，不是
    「一致」也不是「不一致」，呼叫端不應顯示警示。

    回傳一份清單，每張發票 (multi_page 供應商一份 PDF 可能有好幾張) 各一筆
    (視有實作哪些規則，以下欄位可能是 None，代表『這項稽核不適用』)：
      invoice_no      發票號碼 (抓不到時是 N/A)
      extracted_sum   系統擷取到的費用明細加總 (不含 VAT，跳過
                       audit_exclude 指定的合成列，例如 YJE_TATA 的 "DPP")
      invoice_total   帳單原文抓到的未稅總額 (第 1 項稽核用)
      diff            extracted_sum - invoice_total
      match           第 1 項稽核是否一致 (容許 ±1 的四捨五入誤差)
      vat_sum         系統擷取到的『加總類』VAT 加總 (第 2 項稽核用，不含
                       deduction_prefixes 指定的扣除類稅金)
      grand_total     帳單原文抓到的含稅總額 (第 2 項稽核用)
      grand_diff      (extracted_sum + vat_sum) - grand_total
      grand_match     第 2 項稽核是否一致 (容許 ±1 的四捨五入誤差)
      deduction_sum   系統擷取到的『扣除類』VAT 加總 (第 3 項稽核用，例如
                       PPH 代扣稅，deduction_prefixes 沒設定的供應商固定是
                       0，None 表示沒有足夠資訊可以計算)
      final_total     帳單原文抓到的實付金額 (第 3 項稽核用)
      extracted_final (extracted_sum + vat_sum) - deduction_sum
      final_diff      extracted_final - final_total
      final_match     第 3 項稽核是否一致 (容許 ±1 的四捨五入誤差)

    呼叫端 (app.py / verify_app.py) 只需要對 match=False / grand_match=False
    / final_match=False 的項目顯示警示；對應欄位是 None 時代表這項稽核
    不適用，不要顯示警示。
    """
    entry = SUPPLIER_REGISTRY.get(supplier_key) if supplier_key else None
    if not entry:
        return []
    extract_total_fn = entry.get("extract_total")
    extract_grand_total_fn = entry.get("extract_grand_total")
    extract_final_total_fn = entry.get("extract_final_total")
    sheet_totals_fn = entry.get("sheet_totals") if is_spreadsheet(pdf_path) else None
    if not (extract_total_fn or extract_grand_total_fn or extract_final_total_fn
            or sheet_totals_fn):
        return []

    exclude_descs = {normalize_value(d) for d in entry.get("audit_exclude", ())}
    deduction_prefixes = tuple(p.upper() for p in entry.get("deduction_prefixes", ()))
    need_vat_split = bool(extract_grand_total_fn or extract_final_total_fn or sheet_totals_fn)
    base_tolerance = audit_tolerance(supplier_key)
    is_vn = supplier_number(supplier_key).startswith("VN")
    tolerance_fn = entry.get("audit_tolerance_fn")

    def _tolerance_of(page_text: str) -> float:
        """這一頁的容許誤差：有 audit_tolerance_fn 就用它；越南供應商看這一頁是不是 VND (見 vnd_tolerance())；
        其他用預設 (見 audit_tolerance())。"""
        if not tolerance_fn:
            return vnd_tolerance(page_text) if is_vn else base_tolerance
        try:
            return tolerance_fn(page_text)
        except Exception:
            return base_tolerance

    def _sum_rows(group_rows: List[Dict]) -> float:
        total = 0.0
        for r in group_rows:
            if normalize_value(r.get("description")) in exclude_descs:
                continue
            amt = r.get("amount")
            if isinstance(amt, (int, float)) and not isinstance(amt, bool):
                total += amt
        return total

    def _sum_vat_add_and_deduct(group_rows: List[Dict]):
        """把每筆費用的 VAT 分成『加總類』(一般 VAT/PPN，計入含稅總額) 跟
        『扣除類』(deduction_prefixes 指定的代扣稅，例如 PPH，從含稅總額
        扣掉才等於實付金額) 兩份加總。沒有設定 deduction_prefixes 的
        供應商，所有 VAT 都算加總類，等同舊版行為 (vat_sum = 全部 VAT
        加總、deduction_sum = 0)，不影響既有供應商的稽核結果。
        """
        add_total = 0.0
        deduct_total = 0.0
        for r in group_rows:
            vat = r.get("vat")
            if not isinstance(vat, (int, float)) or isinstance(vat, bool):
                continue
            desc_norm = normalize_value(r.get("description") or "").upper()
            if deduction_prefixes and any(desc_norm.startswith(p) for p in deduction_prefixes):
                # 代扣稅不論正負 (Excel 版存成負數) 都是扣掉的金額，取絕對值
                deduct_total += abs(vat)
            else:
                add_total += vat
        return add_total, deduct_total

    def _build_result(group_rows: List[Dict], invoice_total, grand_total, final_total,
                      grand_tolerance: float = base_tolerance, final_tolerance: float = base_tolerance,
                      vat_total=None, net_tolerance: float = base_tolerance,
                      group_key: Optional[str] = None) -> Dict:
        """grand_tolerance / final_tolerance：含稅總額 / 實付金額允許的誤差
        (預設 ±1)。帳單合計的稅額若是「未稅合計 × 稅率」、明細稅額卻是逐列四捨
        五入 (例如 CONG THANH 代墊款)，Excel 供應商可透過 sheet_totals 放寬到
        「每列 0.5」。vat_total：帳單本身的 VAT 合計 (Excel 帳單的合計列)，
        跟擷取到的 VAT 加總勾稽 (容許誤差同 final_tolerance)。group_key：這筆
        稽核結果對應 _group_rows_by_invoice() 的哪一組 (帶重開號 "-2" 字尾)，
        只有 multi_page_pdf 分支會傳。validate_extraction() 用它精確比對，
        不用再靠 invoice_no+order_no 重算 (兩張重開號發票重算出來的 key 會
        一樣，見該處說明)。"""
        extracted_sum = _sum_rows(group_rows)
        vat_sum = deduction_sum = None
        if need_vat_split:
            vat_sum, deduction_sum = _sum_vat_add_and_deduct(group_rows)
        extracted_grand = (
            extracted_sum + vat_sum if vat_sum is not None else None
        )
        extracted_final = (
            extracted_grand - deduction_sum
            if extracted_grand is not None and deduction_sum is not None
            and (extract_final_total_fn or sheet_totals_fn) else None
        )
        result = {
            "invoice_no": group_rows[0].get("invoice_no", NA),
            "order_no": group_rows[0].get("order_no"),  # VN09 MOL 草稿發票分組用，見 _group_rows_by_invoice()
            "_group_key": group_key,
            "extracted_sum": extracted_sum,
            "invoice_total": invoice_total,
            "diff": extracted_sum - invoice_total if invoice_total is not None else None,
            "match": abs(extracted_sum - invoice_total) <= net_tolerance if invoice_total is not None else None,
            "vat_sum": vat_sum,
            "vat_total": vat_total,
            "vat_diff": (vat_sum - vat_total
                         if vat_sum is not None and vat_total is not None else None),
            "vat_match": (abs(vat_sum - vat_total) <= final_tolerance
                          if vat_sum is not None and vat_total is not None else None),
            "grand_total": grand_total,
            "grand_diff": (
                extracted_grand - grand_total
                if extracted_grand is not None and grand_total is not None else None
            ),
            "grand_match": (
                abs(extracted_grand - grand_total) <= grand_tolerance
                if extracted_grand is not None and grand_total is not None else None
            ),
            "deduction_sum": deduction_sum,
            "final_total": final_total,
            "extracted_final": extracted_final,
            "final_diff": (
                extracted_final - final_total
                if extracted_final is not None and final_total is not None else None
            ),
            "final_match": (
                abs(extracted_final - final_total) <= final_tolerance
                if extracted_final is not None and final_total is not None else None
            ),
        }
        return result

    results: List[Dict] = []

    if sheet_totals_fn:
        # Excel 帳單：總額直接取自帳單本身的合計列 (sheet_totals)，依
        # invoice_no 對回擷取到的明細。每張工作表自己有合計欄 (總額的
        # "sheet" 鍵) 時各自獨立稽核 (2026-11-16 使用者規定)：不跟同一個
        # 發票號碼底下其他工作表的金額混在一起，避免一張表漏抓合計欄拖累
        # 其他張表的稽核結果。沒有自己合計欄的工作表維持原來的做法：併到
        # 同一個發票號碼的共用池一起比。
        groups = _group_rows_by_invoice(rows)
        whole = None
        # 有些供應商的表尾合計是「每張工作表各一個」，但同一張工作表裡混著
        # 好幾個不同的發票號碼 (例如 CH09 DSV Statement - Open Items，一張
        # 工作表 = 一個客戶代碼，裡面幾十張不同發票)：這種情況不能把全部
        # 工作表的列加在一起跟單一張表的合計比，要先看這家供應商的 parse
        # 函式有沒有幫每一列標上 "_vt_sheet" (來自哪張工作表)，有標的話
        # 才按工作表各自算一份合計，没標的供應商完全維持原本「整份檔案
        # 合計用全部明細勾稽」的行為 (2027-01-01 使用者回報 CH09 多工作表
        # 誤判「低」)。
        rows_tag_sheet = any(r.get("_vt_sheet") for r in rows)
        whole_by_sheet: Dict[str, Dict] = {}
        per_invoice: Dict[str, Dict] = {}
        sheet_checks: Dict[str, List[Dict]] = {}
        totals_list = sheet_totals_fn(read_spreadsheet(pdf_path))
        audited_sheets: Dict[str, set] = {}
        for t in totals_list:
            if t.get("invoice_no") is not None and t.get("sheet"):
                audited_sheets.setdefault(normalize_value(t["invoice_no"]), set()).add(t["sheet"])
        for t in totals_list:
            args = (t.get("total"), t.get("grand_total"), t.get("final_total"),
                    t.get("grand_tolerance", base_tolerance), t.get("final_tolerance", base_tolerance),
                    t.get("vat_total"), t.get("net_tolerance", base_tolerance))
            if t.get("invoice_no") is None:
                sheet_name = t.get("sheet")
                if rows_tag_sheet and sheet_name:
                    sheet_rows = [r for r in rows if r.get("_vt_sheet") == sheet_name]
                    if sheet_rows:
                        whole_by_sheet[sheet_name] = _build_result(sheet_rows, *args)
                        continue
                # 整份檔案的合計 (例如表格最後的合計列)：用全部明細勾稽
                whole = _build_result(rows, *args)
                continue
            key = normalize_value(t.get("invoice_no"))
            sheet_name = t.get("sheet")
            if sheet_name:
                sheet_rows = [r for r in groups.get(key, []) if r.get("_vt_sheet") == sheet_name]
                if sheet_rows:
                    sheet_result = _build_result(sheet_rows, *args)
                    sheet_result["blame_sheet"] = sheet_name
                    sheet_checks.setdefault(key, []).append(sheet_result)
                continue
            pool_rows = [r for r in groups.get(key, []) if r.get("_vt_sheet") not in audited_sheets.get(key, ())]
            if pool_rows:
                per_invoice[key] = _build_result(pool_rows, *args)
                if t.get("note"):   # 原帳單問題備註 (例如發票區塊重複)，給稽核訊息附上原因
                    per_invoice[key]["source_note"] = t["note"]
                # 共用池裡實際是哪幾張工作表 (自己沒有合計欄)，查不到總額時訊息
                # 可以直接點名，不用再逐張手動排查
                pool_sheet_names = sorted({r.get("_vt_sheet") for r in pool_rows if r.get("_vt_sheet")})
                if pool_sheet_names:
                    per_invoice[key]["pool_sheets"] = pool_sheet_names
        # 每張發票的結果：有整份檔案的勾稽就套用到每張發票；這張發票自己的
        # 含稅總額勾稽 (grand_*) 優先 (例如 RỒNG Á CHÂU：每張發票的費用 +
        # VAT PASS THROUGH = 該發票的 TOTAL)
        for key, group_rows in groups.items():
            if not group_rows:
                continue
            own = per_invoice.get(key)
            sheets = sheet_checks.get(key, [])
            cur_whole = (whole_by_sheet.get(group_rows[0].get("_vt_sheet"))
                         if rows_tag_sheet else None)
            if cur_whole is None:
                cur_whole = whole
            if cur_whole is None and own is None and not sheets:
                continue
            result = dict(cur_whole or own or sheets[0])
            if len(sheets) > 1:
                # 原帳單自己把同一個發票號碼重複印在好幾張不同工作表 (例如
                # KH02-HMH_USD 2026-12-29 樣本：兩張內容、合計都不同的
                # REIMBURSEMENT 工作表，都印著同一個「No.HMHPC…」編號)。
                # 每張工作表各自的合計已經各自驗證過 (上面的 sheet_checks)，
                # 不是擷取錯誤，只是給 validate_extraction() 標 INFO 提醒用，
                # 不影響稽核結果。
                dup_sheets = sorted({s.get("blame_sheet") for s in sheets if s.get("blame_sheet")})
                if dup_sheets:
                    result["dup_invoice_sheets"] = dup_sheets
            if cur_whole is not None and own is not None:
                result.update({k: own[k] for k in ("vat_sum", "grand_total", "grand_diff",
                                                     "grand_match")})
            # 共用池的結果 (own) AND 每張自己能稽核的工作表 (sheets) 全部要通過，
            # 任何一項不一致就整張發票不一致，訊息附上是哪張工作表 (blame_sheet)。
            # own 存在代表共用池裡有實際金額 (pool_rows 非空，見上面 "if pool_rows:"
            # 才會設 per_invoice[key])：own 查不到總額時 (own.get(match_key) is
            # None)，不能只看 sheets 通不通過就說「一致」——這筆金額根本沒被查過，
            # 除非某張工作表已經抓到確定的不一致，否則這一項維持 whole 已經算好的
            # 值 (不要蓋成 None；2026-11-18 發現：own/sheets 都沒有這張發票自己的
            # 總額可查時 [供應商只設定表尾整份合計，沒有每張工作表/每張發票自己的
            # 合計欄，例如 VN18 SAIGON_TRANSPORT]，原本這裡會直接蓋成 None，把
            # whole 早就算出來的一致/不一致結果洗掉，變成整張發票「沒有可勾稽的
            # 總額」)。只有 own/sheets 明確判定「不一致」或「一致」時才覆蓋。
            for match_key, bill_key, diff_key in (
                    ("match", "invoice_total", "diff"), ("vat_match", "vat_total", "vat_diff"),
                    ("grand_match", "grand_total", "grand_diff"), ("final_match", "final_total", "final_diff")):
                failing = next((c for c in ([own] if own else []) + sheets
                               if c.get(match_key) is False), None)
                if failing:
                    result[match_key] = False
                    result[bill_key] = failing[bill_key]
                    result[diff_key] = failing[diff_key]
                    if failing.get("blame_sheet"):
                        result["blame_sheet"] = failing["blame_sheet"]
                    continue
                if own is not None and own.get(match_key) is None and own.get("pool_sheets"):
                    result["unaudited_sheets"] = own["pool_sheets"]
                sources = ([own] if own else []) + sheets
                vals = [v for v in (s.get(match_key) for s in sources) if v is not None]
                if vals:
                    result[match_key] = all(vals)
                    # result 原本的帳單金額/差額 (來自 whole) 可能是 None (whole 沒有算
                    # 這一項，例如整份合計只設定未稅總額、沒有逐票 VAT 合計)：全部一致時
                    # 改用 own/sheets 自己算出來的值，不要留 None 給查驗報表拿去 round()
                    # 或加總時爆掉 (2026-11-19 使用者回報 local_quality.py write_check_sheet
                    # 當掉才發現)
                    for key2 in (bill_key, diff_key):
                        vals2 = [s.get(key2) for s in sources if s.get(key2) is not None]
                        if vals2:
                            result[key2] = vals2[0]
            result["invoice_no"] = group_rows[0].get("invoice_no", NA)
            results.append(result)
        return results

    if entry.get("multi_page_pdf"):
        # force_ocr 供應商 (文字層亂碼，見 extract_pages_from_pdf_force_ocr())
        # 金額稽核也要用 OCR 文字，跟 _parse_multi_page_pdf() 擷取明細用同一份
        # 文字，否則亂碼文字層會讓 extract_total_fn 抓不到總額，誤判成
        # NO_TOTAL_AUDIT (HANDAL 2026-11-16)。
        if entry.get("force_ocr"):
            pages = extract_pages_from_pdf_force_ocr(pdf_path)
            # 同一張發票印成兩頁重印頁時，兩次 OCR 的雜訊不一樣，下面 _merge()
            # 的「整頁文字完全相同才算重印」判斷會失效，見 _force_ocr_duplicate_pages()
            dup_page_idx = _force_ocr_duplicate_pages(pages, entry)
        else:
            pages = supplier_pages(pdf_path, supplier_key, **pdfplumber_kwargs)
            dup_page_idx = set()
        groups = _group_rows_by_invoice(rows, supplier_key)
        # 分組 key -> 原始發票號碼字串，用來在「不是發票抬頭頁」的頁面裡，
        # 用文字比對的方式判斷這一頁屬於哪一張發票 (見下方)。VN09 MOL 的
        # 草稿發票分組 key 會多帶 Order No. (見 _group_rows_by_invoice())，
        # 但帳單原文印的仍是純 Ký hiệu，所以用分組 key 對應，不要用
        # normalize_value(invoice_no) 重算 (同一個 Ký hiệu 的草稿會互相覆蓋)。
        raw_invoice_no = {
            key: gr[0].get("invoice_no") for key, gr in groups.items() if gr
        }

        totals_found: Dict[str, float] = {}
        grand_totals_found: Dict[str, float] = {}
        final_totals_found: Dict[str, float] = {}
        # 每張發票用它的總額所在頁的容許誤差 (見 register_supplier() 的 audit_tolerance_fn)
        tolerance_found: Dict[str, float] = {}
        _merge_seen_pages: Dict[str, set] = {}

        def _merge(found: Dict[str, float], nk: str, v: float, page_sig: str) -> None:
            """同一張發票的總額在不同頁各出現一次：同號碼重印的續頁不重複計入；
            是另一份獨立文件就要加總才等於全部明細加總 (例如 DHL_VN 同一個
            SHIPMENT 開兩張 PRO FORMA INVOICE，一份裝卸費、一份只有 Freight)——
            跟 _cw_totals() 「同一個 SHIPMENT 開兩張時，總額相加」同一套邏輯，
            只是那邊是同一次呼叫內的好幾個 doc，這裡是分開呼叫的好幾個頁面
            (2026-11-18 使用者回報 VN13 DHL_VN 多筆 TOTAL_NET_MISMATCH，查出
            第二張 PRO FORMA INVOICE 的 SUBTOTAL 被這裡的 setdefault 直接丟掉)。

            『是不是重印』不能只看總額數字是否跟目前累計值不同：MOL 同一個
            Ký hiệu 底下常有好幾張子訂單草稿用固定費率，總額數字剛好相同，但
            整頁內容 (子訂單參考號碼) 不同，是各自獨立的文件，也要加總；原本
            只比對「這個數字跟累計值是否不同」，累計值一直在變，重印頁反而因為
            跟『當下的累計值』不同被誤判成新文件又加了一次 (2026-11-22 VN09
            MOL 抽查 OCT.2026 SSEM11Z05707：兩組真的重印頁被各加了兩次，總額
            變成帳單本身的 1.68 倍)。改成記錄『這一頁的整頁文字有沒有算過』，
            同一張發票底下，整頁文字一字不差才算重印，不管總額數字是否剛好
            跟別的子訂單相同。

            ⚠️ seen 的 key 要帶 id(found)，不能只用 nk：未稅總額/含稅總額/實付
            金額三項稽核各自獨立呼叫 _merge() (totals_found/grand_totals_found/
            final_totals_found 是三個不同的 dict)，同一頁會連續呼叫三次，傳入
            同一個 page_sig。只用 nk 當 key 時，第一項稽核 (例如未稅總額) 先把
            這一頁標記成『這個 nk 已經處理過』，第二項稽核 (含稅總額) 對同一頁
            同一個 nk 呼叫 _merge() 時會被誤判成『重印頁』直接跳過，這一頁的
            含稅總額就整個沒有被計入 (2026-12-30 VN09 MOL 抽查 JUN.2025
            SSEM11Z…草稿重開號 VN2087655：未稅總額稽核先佔用了 seen，含稅總額
            被跳過，兩張草稿的含稅總額互相配錯組，TOTAL_GRAND_MISMATCH)。"""
            seen = _merge_seen_pages.setdefault((id(found), nk), set())
            if page_sig in seen:
                return
            seen.add(page_sig)
            found[nk] = found.get(nk, 0) + v

        def _assign(found: Dict[str, float], value, page_upper: str) -> None:
            """這一頁抓到的總額歸給頁面上印的那張發票 (整個字比對，避免 "4521"
            誤配 "45217")；擷取函式回傳 {發票號碼: 總額} 時逐票歸屬 (越南 KN 附件清單)。"""
            if isinstance(value, dict):
                for k, v in value.items():
                    nk = normalize_value(k)
                    if v is None or nk not in raw_invoice_no:
                        continue
                    target = nk
                    if target in found:
                        # VN09 MOL 的重開號分組 (同一個 Order No. 其實是兩張各自
                        # 獨立的草稿發票，見 _group_rows_by_invoice())：擷取函式
                        # 本身不知道重開號的 "-2"、"-3" 字尾，兩頁各自算出來的
                        # key 會一樣；這裡改成找 raw_invoice_no 裡「同一個 key 加
                        # 上 -2/-3...」還沒填過總額的那一組，不要把兩張金額合併
                        # 進同一組 (使用者 2026-11-18 回報 VN09 多筆
                        # TOTAL_NET_MISMATCH/TOTAL_GRAND_MISMATCH)。
                        n = 2
                        while f"{nk}-{n}" in raw_invoice_no:
                            alt = f"{nk}-{n}"
                            if alt not in found:
                                target = alt
                                break
                            n += 1
                    _merge(found, target, v, page_upper)
                return
            # 冒號亂跑的帳單 (例如 ECOMET) 可能把發票號碼本身切開
            # (例如 "No C:25-01-0009")，比對前先把冒號拿掉，不影響其他
            # 供應商 (發票號碼本身不會含冒號)。
            page_clean = page_upper.replace(":", "")
            # 候選發票號碼有一個是另一個的字首時 (例如 ECOMET 分割發票
            # "D26-01-0030" / "D26-01-0030.A"：後面的點不算字母數字，前面
            # 那組的邊界規則會誤配到字首短的那組)，要先試字串較長的，
            # 不然永遠只會配到短的那組、長的那組金額就漏算 (使用者 2026-11-20
            # ECOMET 回報「辨識等級(低)」)。
            for inv_key, inv_raw in sorted(raw_invoice_no.items(),
                                            key=lambda kv: -len(str(kv[1] or ""))):
                if not inv_raw:
                    continue
                if re.search(rf"(?<![A-Z0-9]){re.escape(str(inv_raw).upper())}(?![A-Z0-9])", page_clean):
                    _merge(found, inv_key, value, page_upper)
                    break

        for page_idx, page_text in enumerate(pages):
            if page_idx in dup_page_idx:
                continue
            page_tolerance = _tolerance_of(page_text)
            found_before = set(totals_found) | set(grand_totals_found) | set(final_totals_found)
            # 大部分供應商的『未稅總額』就印在發票抬頭頁本身 (detect_fn 認得
            # 的那一頁)；但少數供應商 (例如 DSV) 是「一張發票的資料跨好幾頁」
            # ，未稅總額印在後面的附屬頁 (例如 Page 2 of 2 的條款/簽收頁)，
            # 那一頁不會被 detect_fn 認出來，所以這裡不限定只看 detect_fn
            # 認得的頁面，而是每一頁都試著抓抓看未稅總額；抓到之後，再用
            # 『這一頁的文字裡有沒有出現某張發票的發票號碼』來判斷這個未稅
            # 總額屬於哪一張發票 (發票抬頭頁跟附屬頁通常都會重複印一次發票
            # 號碼，例如 DSV 附屬頁開頭就是 "INVOICE ID610413182")。
            if extract_total_fn:
                try:
                    invoice_total = extract_total_fn(page_text)
                except Exception:
                    invoice_total = None
                if invoice_total is not None:
                    _assign(totals_found, invoice_total, page_text.upper())
            if extract_grand_total_fn:
                try:
                    grand_total = extract_grand_total_fn(page_text)
                except Exception:
                    grand_total = None
                if grand_total is not None:
                    _assign(grand_totals_found, grand_total, page_text.upper())
            if extract_final_total_fn:
                try:
                    final_total = extract_final_total_fn(page_text)
                except Exception:
                    final_total = None
                if final_total is not None:
                    _assign(final_totals_found, final_total, page_text.upper())
            # 這一頁新歸屬到的發票，記下這一頁的容許誤差
            for inv_key in (set(totals_found) | set(grand_totals_found) | set(final_totals_found)) - found_before:
                tolerance_found[inv_key] = page_tolerance

        for inv_key in set(totals_found) | set(grand_totals_found) | set(final_totals_found):
            group_rows = groups.get(inv_key) or []
            if not group_rows:
                continue
            tol = tolerance_found.get(inv_key, base_tolerance)
            results.append(_build_result(
                group_rows, totals_found.get(inv_key), grand_totals_found.get(inv_key),
                final_totals_found.get(inv_key),
                grand_tolerance=tol, final_tolerance=tol, net_tolerance=tol,
                group_key=inv_key,
            ))
    else:
        # 只用帳單頁勾稽 (附件頁的金額不算，見 invoice_text())
        text = invoice_text(pdf_path, supplier_key, **pdfplumber_kwargs)[0]

        invoice_total = None
        grand_total = None
        final_total = None
        if extract_total_fn:
            try:
                invoice_total = extract_total_fn(text)
            except Exception:
                invoice_total = None
        if extract_grand_total_fn:
            try:
                grand_total = extract_grand_total_fn(text)
            except Exception:
                grand_total = None
        if extract_final_total_fn:
            try:
                final_total = extract_final_total_fn(text)
            except Exception:
                final_total = None
        vat_total = None
        if entry.get("extract_vat_total"):
            try:
                vat_total = entry["extract_vat_total"](text)
            except Exception:
                vat_total = None
        totals = (invoice_total, grand_total, final_total)
        if any(isinstance(t, dict) for t in totals):
            # 一份帳單多票、每票各自有總額 (例如越南 DSV 對帳表)：擷取函式回傳
            # {發票號碼: 總額}，逐票勾稽
            norm = [{normalize_value(k): v for k, v in t.items()} if isinstance(t, dict)
                    else {} for t in totals]
            # 每票各自勾稽也要套用這一頁的容許誤差 (越南 VND 帳單是 ±100，不是
            # 預設 ±1)，之前漏掉，DSV_VN 每週帳每票常見 ±1~2 VND 的四捨五入
            # 誤差被誤判成 ERROR (使用者 2026-11-09 抽查 DSV_VN「BY WEEKLY」批次)
            tol = _tolerance_of(text)
            for key, group_rows in _group_rows_by_invoice(rows).items():
                picked = [n.get(key) for n in norm]
                if group_rows and any(v is not None for v in picked):
                    results.append(_build_result(group_rows, *picked, grand_tolerance=tol,
                                                   final_tolerance=tol, net_tolerance=tol))
            return results
        if (invoice_total is not None or grand_total is not None or final_total is not None) and rows:
            # 整份 PDF 只印一個表尾總額，但 rows 裡其實有好幾張不同發票號碼
            # (例如 CH05_USD「請款明細匯總表」一頁列多張發票)：這個總額是
            # 「整份文件」的總額，不是任何單一張發票自己的總額，所以每一張
            # 發票都套用同一份「整份文件勾不勾得起來」的結果 (跟 Excel
            # sheet_totals 的 whole 同一套邏輯)，而不是只配給剛好排在 rows
            # 第一筆的那張發票、其餘永遠查不到總額 (2027-01-02 使用者回報
            # CH05_USD 多票 PDF 除了第一張，其餘都是 NO_TOTAL_AUDIT)。
            tol = _tolerance_of(text)
            whole = _build_result(rows, invoice_total, grand_total, final_total,
                                   vat_total=vat_total, grand_tolerance=tol,
                                   final_tolerance=tol, net_tolerance=tol)
            for group_rows in _group_rows_by_invoice(rows, supplier_key).values():
                if not group_rows:
                    continue
                r = dict(whole)
                r["invoice_no"] = group_rows[0].get("invoice_no", NA)
                r["order_no"] = group_rows[0].get("order_no")
                results.append(r)
    return results


def mismatched_invoice_numbers(audit_results: List[Dict]) -> set:
    """從 audit_invoice_totals() 的結果裡，挑出『任何一項稽核不一致』的
    發票號碼 (正規化後的字串)，給輸出 Excel 時標紅字用 (見 build_excel()
    的 red_invoice_nos 參數、verify_app.py 的 _build_result_excel())。
    三項稽核 (未稅/含稅/實付) 只要有一項明確判定為不一致 (False，不是
    None／不適用) 就算這張發票有問題。
    """
    bad: set = set()
    for ar in audit_results:
        if ar.get("match") is False or ar.get("grand_match") is False or ar.get("final_match") is False:
            inv_no = ar.get("invoice_no")
            if inv_no not in (None, NA):
                bad.add(normalize_value(inv_no))
    return bad


# ---------------------------------------------------------------------------
# 6. 迴圈：反覆嘗試不同擷取設定，直到 100% 正確率 (或找出目前能達到的最高值)
# ---------------------------------------------------------------------------

def find_best_extraction(
    pdf_path: str,
    supplier_key: Optional[str] = None,
    reference_rows: Optional[pd.DataFrame] = None,
    configs: Optional[List[Dict]] = None,
    max_attempts: int = MAX_EXTRACTION_ATTEMPTS,
):
    """對同一份 PDF 重複嘗試擷取，直到正確率達到 100% 或用完 max_attempts
    次嘗試為止 (預設最多 100 次，每次用不同的 pdfplumber 擷取參數)。
    每嘗試一次都重新評分，一旦達到 100% 就立刻停止 (不用浪費剩餘次數)；
    如果 100 次都試完仍未達到 100%，回傳「這 100 次裡分數最高」的那次結果，
    呼叫端可以據此產出核對報告 (書面記錄哪些欄位仍然對不上)。

    「學習記憶」：如果這家供應商之前已經學到某組設定分數最高，這裡會把
    那組設定排到第 1 次嘗試 (參見 _load_learned_configs())，通常能讓正確
    答案在第 1 次就命中，不用每次都從頭試。跑完之後，只要這次找到的最佳
    分數比之前記錄的更高，就會呼叫 _save_learned_config() 更新記憶，讓
    系統隨著使用次數增加、愈來愈快抓到高分設定。

    回傳一個 dict，包含：
      supplier_key    辨識到的供應商 key (或 None)
      rows            最佳一次的展開列 (List[Dict])
      score           最佳分數 0~1
      config          最佳一次採用的擷取參數
      results         該次的逐欄比對明細 (沒有正確答案時為 None)
      attempts        全部嘗試紀錄 (每筆含第幾次、用的設定、當次分數)
      attempts_used   實際用了幾次嘗試 (達到100%會提早停止，< max_attempts)
      reached_100     是否有達到 100% 正確率 (沒有正確答案可比對時恆為 False)
      learned_applied 這次是否有套用「之前學到的最佳設定」當第 1 次嘗試

    注意：對 multi_page 供應商 (一份 PDF 裡有好幾張各自獨立的發票)，
    reference_rows 這裡預期是「完整」的正確答案表格 (不要預先篩成某一張
    發票)，內部會用 invoice_no 自己分組比對；其他一般供應商則維持原本的
    用法：reference_rows 是呼叫端已經篩好、只屬於這張發票的那幾列。
    """
    configs = list(configs or EXTRACTION_CONFIGS)[:max_attempts]
    if is_spreadsheet(pdf_path):
        configs = [{}]  # Excel 帳單沒有 pdfplumber 參數可調，讀一次就好

    learned_entry = _load_learned_configs().get(supplier_key) if supplier_key else None
    learned_config = learned_entry["config"] if learned_entry else None
    if learned_config is not None:
        # 把「學習到的最佳設定」排到第一個嘗試，其餘設定照原順序排在後面
        # (去除重複，避免同一組設定被試兩次)。
        configs = [learned_config] + [c for c in configs if c != learned_config]
    configs = configs[:max_attempts]
    is_multi = is_multi_page_supplier(supplier_key)

    attempts: List[Dict] = []
    best = None
    detected_key = supplier_key
    reached_100 = False

    for i, cfg in enumerate(configs, start=1):
        if is_spreadsheet(pdf_path):
            key, rows, _ = parse_invoice_pdf(pdf_path, supplier_key)
            is_multi = True  # Excel 帳單一份檔案可能有好幾張對帳單
        elif is_multi:
            # multi_page 供應商：這份 PDF 可能是好幾張各自獨立的發票 (一頁
            # 一張)，rows 會混著所有頁面/發票的列，reference_rows 這裡預期
            # 是「完整」的正確答案表格 (呼叫端不要預先篩成某一張發票)，
            # 靠 compare_multi_invoice_rows() 自己用 invoice_no 分組比對。
            key = supplier_key
            rows = _parse_multi_page_pdf(pdf_path, key, **cfg)
            _normalize_descriptions(key, rows)
        else:
            text = extract_text_from_pdf(pdf_path, **cfg)
            key = supplier_key or detect_supplier(text)
            if key and key in SUPPLIER_REGISTRY:
                parsed = SUPPLIER_REGISTRY[key]["parse"](invoice_text(pdf_path, key, **cfg)[0])
            else:
                parsed = {"header": {}, "items": [{}]}
            rows = expand_to_rows(parsed)
            _normalize_descriptions(key, rows)
        detected_key = detected_key or key

        # 正確答案 Excel 存在但 0 列 (例如 KH02-HMH_USD 的 OFFICIAL RECEIPT：
        # 付款收據不是供應商帳單，正確答案就是不轉出任何費用列) 也算「有
        # 正確答案」，走下面的逐欄比對 (compare_rows()/compare_multi_invoice_rows()
        # 兩者都會在 0 列時回傳 []，compute_accuracy([]) = 1.0)，不要退回
        # quality_score() 的資料完整度分數 (那樣永遠到不了 100%)。
        has_ref = reference_rows is not None
        if has_ref:
            results = compare_multi_invoice_rows(rows, reference_rows) if is_multi \
                else compare_rows(rows, reference_rows)
            score = compute_accuracy(results)
        else:
            results = None
            score = quality_score(rows)

        is_learned = (i == 1 and learned_config is not None and cfg == learned_config)
        attempts.append({
            "第幾次嘗試": i,
            "設定": (str(cfg) if cfg else "預設") + ("（沿用學習記憶）" if is_learned else ""),
            "分數(%)": round(score * 100, 1),
        })

        if best is None or score > best["score"]:
            best = {"rows": rows, "score": score, "config": cfg, "results": results}

        if best["score"] >= 1.0:
            reached_100 = True
            break  # 已經 100% 正確率，不用再嘗試剩餘次數

    _save_learned_config(detected_key, best["config"], best["score"])

    return {
        "supplier_key": detected_key,
        "rows": best["rows"],
        "score": best["score"],
        "config": best["config"],
        "results": best["results"],
        "attempts": attempts,
        "attempts_used": len(attempts),
        "reached_100": reached_100,
        "learned_applied": learned_config is not None,
    }


# ---------------------------------------------------------------------------
# 7. Excel 讀寫
# ---------------------------------------------------------------------------

_HEADER_ANCHOR = "INVOICE DATE"


def _field_code_for_header_text(text) -> Optional[str]:
    """把範本表頭儲存格的文字 (可能是 "INVOICE DATE\n發票日期" 這種雙行，
    也可能使用者範本只打了單行 "VAT") 對應回標準欄位代碼，只比對「第一行」
    (跟 DISPLAY_HEADERS 的英文標籤一致)，不分大小寫、去除頭尾空白。
    """
    if text is None:
        return None
    first_line = str(text).split("\n")[0].strip().upper()
    if not first_line:
        return None
    for code in FIELD_CODES:
        if DISPLAY_HEADERS[code].split("\n")[0].strip().upper() == first_line:
            return code
    return None


# 退款單 (CREDIT NOTE) 正負號原則 (使用者 2026-11-01)：CREDIT NOTE 金額為負數、INVOICE 金額為正數。
# 擷取規則一律寫正數 (負數由本機 local_quality 對整份退款單處理)。正確答案存負數，
# 比對前用 flip_credit_note_reference() 翻成正數，才能跟擷取結果比對。
_CREDIT_NOTE_TITLE_RE = re.compile(r"(?mi)\bCREDIT\s+NOTE\s*$")


def credit_note_scope(pdf_path: str, key: Optional[str]) -> Tuple[bool, set]:
    """回傳 (整份都是退款單, 退款單頁的發票號碼)。沒有退款單頁時回傳 (False, 空 set)。
    退款單頁的金額要當成負項的發票 (所有供應商適用，與 local_quality._mark_credit_note 相同規則)。
    Excel 帳單不是 PDF，直接回傳 (False, 空 set)。"""
    if not str(pdf_path).lower().endswith(".pdf"):
        return False, set()
    pages = extract_pages_from_pdf(pdf_path)
    credit_pages = [pg for pg in pages if _CREDIT_NOTE_TITLE_RE.search(pg or "")]
    if not credit_pages:
        return False, set()
    if len(credit_pages) == len(pages):
        return True, set()
    nos = set()
    entry = SUPPLIER_REGISTRY.get(key) if key else None
    if entry and entry.get("parse"):
        for pg in credit_pages:
            try:
                no = (entry["parse"](pg) or {}).get("header", {}).get("invoice_no")
            except Exception:  # noqa: BLE001  解析失敗就不標記這一頁
                no = None
            if no:
                nos.add(str(no))
    return False, nos


def flip_credit_note_reference(ref_df: pd.DataFrame, all_credit: bool, credit_nos: set) -> pd.DataFrame:
    """把正確答案中屬於退款單的負數翻成正數 (正數不動)，對應擷取規則的正數輸出。
    all_credit=True：整份都是退款單，全部列翻；否則只翻 invoice_no 在 credit_nos 的列。"""
    out = ref_df.copy()
    if not all_credit and not credit_nos:
        return out
    target = pd.Series(True, index=out.index) if all_credit else out.get(
        "invoice_no", pd.Series(None, index=out.index)).astype(str).isin(credit_nos)
    for col in ("amount", "vat"):
        if col in out.columns:
            out.loc[target, col] = out.loc[target, col].apply(
                lambda v: -v if isinstance(v, (int, float)) and v < 0 else v)
    return out


def read_reference_excel(source) -> pd.DataFrame:
    """讀取『正確答案』Excel。不同供應商範本的表頭可能在第1列或第2列、
    欄位可能從A欄或B欄開始，這裡自動搜尋含有 'INVOICE DATE' 字樣的儲存格
    當作錨點定位，不用替每個供應商範本各寫一次死板的座標。

    欄位對應不是用「第幾欄」這種死板位置算的，而是逐欄讀表頭文字、拿去跟
    DISPLAY_HEADERS 比對找出代表哪個標準欄位 (_field_code_for_header_text())
    ——這樣不管使用者的範本把欄位加在中間 (例如 VAT 插在 AMOUNT 跟
    Order No. 之間) 還是最後面 (例如 Shipper)，都能正確對應，不用每次使用
    者調整範本欄位順序/新增欄位時，連同所有舊範本的欄位位置都要跟著改。
    舊範本沒有的欄位 (例如還沒加 VAT/Shipper 的範本) 單純比對不到、值是
    None，後續 _is_na() 會視為「這欄不適用」略過不計入正確率。
    """
    if isinstance(source, (bytes, bytearray)):
        source = io.BytesIO(source)
    wb = load_workbook(source, data_only=True)
    visible = [wb[name] for name in wb.sheetnames if wb[name].sheet_state == "visible"] or [wb.active]

    def _find_anchor(ws):
        # 2026-10 起使用者範本在正式表頭上面多加了一列「抓取欄位」(給自己看的
        # 內部欄位命名備忘，例如 "Invoice Date"/"Payment can be Transfer to")，
        # 這一列的文字恰好也可能包含 "INVOICE DATE" 這個錨點字樣，如果不排除
        # 會被誤認成表頭列，比正式的「顯示欄位」列多抓了一列、害後面全部資料
        # 錯位一行。真正的表頭列一定是我們自己 DISPLAY_HEADERS 的雙行格式
        # ("INVOICE DATE\n發票日期" 這種英文+中文兩行)，所以這裡額外要求儲存
        # 格文字裡要有換行符號，排除掉那種只有英文單行的「備忘列」。
        for r in range(1, 5):
            for c in range(1, 5):
                val = ws.cell(row=r, column=c).value
                if val and "\n" in str(val) and _HEADER_ANCHOR in str(val).upper():
                    return r, c
        return None, None

    def _sheet_records(ws, header_row, start_col):
        col_to_code: Dict[int, str] = {}
        for c in range(start_col, ws.max_column + 1):
            code = _field_code_for_header_text(ws.cell(row=header_row, column=c).value)
            if code and code not in col_to_code.values():
                col_to_code[c] = code
        out = []
        for row in ws.iter_rows(min_row=header_row + 1, values_only=False):
            rec = {code: None for code in FIELD_CODES}
            empty = True
            for col_idx, code in col_to_code.items():
                idx0 = col_idx - 1
                value = row[idx0].value if idx0 < len(row) else None
                rec[code] = value
                if value not in (None, ""):
                    empty = False
            if not empty:
                out.append(rec)
        return out

    # 一個供應商一張工作表的舊範本：只有 wb.active 一張表，沒有錨點時照舊
    # 預設 header_row=1、start_col=1。多工作表範本 (例如 VN02 一個來源工作表
    # 對一張答案工作表，另加一張「核對」)：逐張可見工作表找錨點，找到的全部
    # 合併；「核對」/「查驗結果」這類輔助表沒有錨點，自動跳過。
    records = []
    found_any = False
    for ws in visible:
        header_row, start_col = _find_anchor(ws)
        if header_row is None:
            continue
        found_any = True
        records.extend(_sheet_records(ws, header_row, start_col))
    if not found_any:
        records = _sheet_records(visible[0], 1, 1)
    return pd.DataFrame(records, columns=FIELD_CODES)


def build_excel(
    all_rows: List[Dict[str, object]],
    red_invoice_nos: Optional[set] = None,
) -> bytes:
    """輸出成統一格式的 Excel：A欄是辨識到的供應商名稱，B欄起是標準欄位，
    表頭在第1列，資料從第2列開始。不管來源是哪個供應商都放在同一張表，
    方便一次彙整多家供應商、多份帳單的轉檔結果。

    red_invoice_nos (可選)：金額查核機制 (見 audit_invoice_totals()/
    mismatched_invoice_numbers()) 判定『不一致』的發票號碼集合 (正規化後
    的字串)。這是使用者明確要求的通用規則 (不限特定供應商)：只要這張
    發票的查核結果不符，輸出 Excel 裡屬於這張發票的所有列，整列文字都
    改成紅字，方便人工一眼看出哪些發票需要複查。沒有查核結果 (None 或
    沒做查核) 的供應商不受影響，維持原本黑字。
    """
    wb = Workbook()
    ws = wb.active
    # 分頁名稱統一固定寫死 "工作表"（使用者明確要求的全系統通用原則，不限
    # 特定供應商）：不要用供應商名稱或其他描述性字樣，避免像本機執行工具
    # 曾經發生的錯誤 (沿用內嵌範本殘留的 "DWIHARTA" 分頁名稱，導致任何
    # 供應商轉出來的 Excel 分頁名稱都錯誤顯示成 "DWIHARTA")。
    ws.title = "工作表"

    bold = Font(bold=True)
    header_fill = PatternFill("solid", fgColor="DDEBF7")
    wrap_center = Alignment(wrap_text=True, vertical="center", horizontal="center")
    red_font = Font(color="FFFF0000")
    red_bold_font = Font(color="FFFF0000", bold=True)

    ws.cell(row=1, column=1, value="供應商").font = bold
    ws.cell(row=1, column=1).fill = header_fill
    ws.column_dimensions["A"].width = 22

    for idx, code in enumerate(FIELD_CODES, start=2):
        cell = ws.cell(row=1, column=idx, value=DISPLAY_HEADERS[code])
        cell.font = bold
        cell.fill = header_fill
        cell.alignment = wrap_center
        ws.column_dimensions[get_column_letter(idx)].width = 20

    red_invoice_nos = red_invoice_nos or set()
    for r, row in enumerate(all_rows, start=2):
        is_mismatch = normalize_value(row.get("invoice_no")) in red_invoice_nos
        cell_a = ws.cell(row=r, column=1, value=row.get("__supplier_label", NA))
        if is_mismatch:
            cell_a.font = red_bold_font
        for idx, code in enumerate(FIELD_CODES, start=2):
            raw_value = row.get(code, NA)
            if code in TEXT_NOTE_FIELDS:
                raw_value = english_note(raw_value)  # 非英文加英文備註
            cell = ws.cell(row=r, column=idx, value=raw_value)
            if code in DATE_FIELD_CODES:
                date_value = _coerce_to_date(raw_value)
                if date_value is not None:
                    cell.value = date_value
                    cell.number_format = DATE_DISPLAY_NUMBER_FORMAT
            if is_mismatch:
                cell.font = red_font

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_verification_report_excel(score_rows: List[Dict], compare_rows_all: List[Dict]) -> bytes:
    """產出「核對報告」Excel，給下載核對報告按鈕用。

    分頁1「正確率總覽」：每份 PDF 一列，顯示辨識到的供應商、最終正確率、
    用了幾次嘗試 (最多 20 次)、是否達到 100%。
    分頁2「逐欄比對明細」：每個欄位一列，相符/不相符用綠/紅底色標示，
    正確答案是 N/A (不計入正確率) 的欄位用灰底標示，方便直接找出哪些欄位
    還對不上，人工只需要複查標紅的部分。
    """
    wb = Workbook()
    bold = Font(bold=True)
    header_fill = PatternFill("solid", fgColor="DDEBF7")
    green = PatternFill("solid", fgColor="C6EFCE")
    red = PatternFill("solid", fgColor="FFC7CE")
    grey = PatternFill("solid", fgColor="E7E6E6")  # 正確答案為 N/A、不計入正確率的欄位

    ws1 = wb.active
    ws1.title = "正確率總覽"
    cols1 = ["來源檔案", "辨識供應商", "Invoice No", "正確率", "嘗試次數", "是否達到100%"]
    ws1.append(cols1)
    for cell in ws1[1]:
        cell.font = bold
        cell.fill = header_fill
    for row in score_rows:
        ws1.append([row.get(c, NA) for c in cols1])
    for col_letter, width in zip("ABCDEF", (24, 22, 16, 10, 10, 12)):
        ws1.column_dimensions[col_letter].width = width

    ws2 = wb.create_sheet("逐欄比對明細")
    cols2 = ["來源檔案", "供應商", "欄位", "擷取結果", "正確答案", "結果"]
    ws2.append(cols2)
    for cell in ws2[1]:
        cell.font = bold
        cell.fill = header_fill
    for r in compare_rows_all:
        ws2.append([r.get(c, NA) for c in cols2])
        status = str(r.get("結果", ""))
        if status.startswith("✅"):
            fill = green
        elif status.startswith("⚪"):
            fill = grey
        else:
            fill = red
        ws2.cell(row=ws2.max_row, column=6).fill = fill
    for col_letter, width in zip("ABCDEF", (24, 22, 18, 30, 30, 10)):
        ws2.column_dimensions[col_letter].width = width

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
