# -*- coding: utf-8 -*-
"""
suppliers_china_streamlit.py
=============================
中國供應商 (CH01~) 的 detect_xxx()/parse_xxx()，用 register_supplier()
註冊到 extract_utils_streamlit.SUPPLIER_REGISTRY。寫法仿照
suppliers_cambodia_streamlit.py。

跟其他國家供應商共用 suppliers_common_streamlit.py 的工具函式。
"""

import calendar
import os
import re
from datetime import datetime, timedelta
from typing import Dict, List, Optional, Tuple

import pdfplumber
import pytesseract

from extract_utils_streamlit import (
    register_supplier, extract_pages_from_pdf,
    _scanned_page_indexes, _ocr_page_with_psm, _CN_OCR_LANG,
    _page_balances, _page_header_complete, _choose_page_variant, SUPPLIER_REGISTRY, limited_pages,
)
from suppliers_common_streamlit import (
    _search, _format_date_en_from_month_name, _format_date_en, _dsv_parse_date,
    has_hutchison_logistics_header,
)


# ===========================================================================
# 供應商 CH100：SALEM LOGISTICS COMPANY LTD. (UNIT C) 跟它的關係企業
# ORIENTAL LOGISTICS GROUP LTD. (UNIT A)，兩家版面相同、都歸 CH100 (香港，
# SALESMAN 都是 ORIENTAL POWER LOGISTICS CO LTD)，美金 INVOICE
# ===========================================================================
#
# 版面跟越南 OPL 的美金 DEBIT NOTE (ORIENTAL_USD) 很像 (NAME & ADDRESS/HBL
# INFO/CONTAINER 等欄位命名相同)，但頁首是「SALEM LOGISTICS COMPANY LTD.」
# 或「ORIENTAL LOGISTICS GROUP LTD.」＋「INVOICE」(不是 DEBIT NOTE)，用公司
# 名稱辨認即可，不會跟 ORIENTAL_USD 混到 (ORIENTAL_USD 的 detect 要求文字裡
# 有 "DEBIT NOTE" 或越南 ORIENTAL LOGISTICS MULTIMODAL 專用字樣)。
#
# 帳單幣別固定 USD (TOTAL: USD)，沒有 VAT 欄。費用列原幣可能是 HKD 或 USD，
# 每列各自有匯率換算成 USD，只需要抓最右邊換算後的 USD 金額 (原幣/匯率不填，
# 使用者規則文件 CH100_Claude_Code_修改說明.md 確認)。
#
# NAME & ADDRESS 是雙欄版面：「公司名稱」跟右欄的 INVOICE NO/ISSUE DATE
# 同一行印出，公司名稱常跨 2 行，第 2 行 (TAIWAN BRANCH) 才整行乾淨，見
# parse_ch100() 的 consignee 處理。
#
# 有些 SAMPLE 是掃描檔 (沒有文字層)，用 register_supplier(ocr_psm=6) 指定：
# 預設 OCR 會整段漏讀「NAME & ADDRESS: INVOICE NO : XXXXX」這一行 (INVOICE
# NO 整個抓不到)，psm=6 (整頁當一個文字區塊) 才讀得到，跟 GALUH 用同一個
# 機制。detect_ch100() 只看公司名稱 (不強制要求 "INVOICE" 字樣)，因為部分
# 掃描頁的預設 OCR 會把這一行整行漏掉，連 "INVOICE" 字樣都不見——只有公司
# 名稱還在，用公司名稱才能穩定判斷「這一頁是不是 CH100」、觸發 psm=6 重新
# OCR (2026-11-26 黃江裕祥抽樣答案)。
#
# 即使用 psm=6，掃描頁的數字仍常見雜訊：千分位逗點/小數點後面多一個空格
# ("21. 050"、"4, 300. 00")，小數點偶爾被認成逗點 ("44, 65" 應為 "44.65")，
# 扣款金額前面的負號偶爾被認成波浪號 ("~300. 00" 應為 "-300.00")。
# _ch100_num() 統一處理這些雜訊，不要另外在各欄位各寫一套清理。
#
# 一份 PDF 常是好幾張發票合併成一份月結單 (同一個客戶/HBL 常拆成好幾張
# 各收不同費用的發票，一頁一張；少數發票費用列太多，印到下一頁才印完，
# 下一頁頁首會寫「Page: 2/2」而不是「Page: 1/1」，但 NAME & ADDRESS/INVOICE
# NO/HBL INFO 等表頭仍整段重印，各頁各自呼叫 detect_ch100()/parse_ch100() 就
# 能各自判斷、各自抓到完整表頭，不需要額外的跨頁補值 (2026-11-30 黃江裕祥
# 月結單樣本確認)。用 register_supplier(multi_page=True) 逐頁處理。
#
# multi_page 供應商不會走 invoice_text() 裡的 ocr_psm 覆寫邏輯 (那是給單頁
# 發票用的，見 extract_utils_streamlit.supplier_pages())，掃描頁要自己用
# page_text=_ch100_scan_pages 逐頁重新 OCR，沿用跟單頁版一樣的「金額稽核 +
# 表頭完整」雙重驗證 (_choose_page_variant())。


def detect_ch100(text: str) -> bool:
    # 孟加拉線 ORIENTAL POWER LOGISTICS (suppliers_bangladesh_streamlit.py
    # BD05_OPL_USD) 的帳單常附上「ORIENTAL LOGISTICS GROUP LTD.」／「SALEM
    # LOGISTICS CO., LTD」當承運人的 B/L 附件，會被下面關鍵字誤認成 CH100；
    # 用 BANGLADESH/TBAPOH 排除，不要改 CH100 本身的判斷規則 (2026-12-26)。
    if "BANGLADESH" in text.upper() or "TBAPOH" in text.upper():
        return False
    if "SALEM LOGISTICS COMPANY LTD" in text or "ORIENTAL LOGISTICS GROUP LTD" in text:
        return True
    # 2026-12-04 答案：一張發票印成兩個實體頁 ("Page: 1/2"/"Page: 2/2") 時，
    # 公司全名只印在第 2 頁的合計/頁尾，第 1 頁 (費用明細所在頁) 整頁完全
    # 沒有公司名稱字樣，之前只認公司全名會讓第 1 頁被判定「不是 CH100」，
    # 明細整頁漏抓 (黃江裕祥 2025.04/2025.05 等多份樣本的 TOTAL 稽核對不上，
    # 查出來是漏了第 1 頁全部費用)。用這張發票唯一的辦公室地址+傳真號碼
    # 當備援訊號，兩頁都會印這段固定頁首。
    return "KAI CENTRE" in text and "HUNG TO ROAD" in text and "22599226" in text


# 掃描頁數字常見的雜訊：千分位逗點/小數點後面多一個空格 ("4, 300. 00")，
# 小數點被誤讀成逗點 ("44, 65" 應為 "44.65")。逗點後面剛好 2 位數字時，當成
# 小數點 (兩位數金額不會真的需要千分位)；3 位數字時才是千分位逗點。
_CH100_NUM_RE = r"\d+(?:[.,] ?\d+)*"


def _ch100_num(value: Optional[str]):
    """'219.84'/'2,000.000'/'4, 300. 00'/'44, 65'/'~300. 00' -> 數字
    (整數時回傳 int)。"""
    if not value:
        return None
    s = re.sub(r"\s+", "", value.strip())
    neg = s[:1] in ("-", "~")
    if neg:
        s = s[1:]
    if "," in s:
        left, _, right = s.partition(",")
        if len(right) == 2 and "." not in right:
            s = f"{left}.{right}"  # 小數點被誤讀成逗點
        else:
            s = left + right  # 千分位逗點
    try:
        num = float(s)
    except ValueError:
        return None
    if neg:
        num = -num
    return int(num) if num == int(num) else round(num, 2)


def _ch100_trim(value: Optional[str]) -> Optional[str]:
    """CBM 數字去掉多餘的小數尾數 0 ('21.670' -> '21.67')。"""
    num = _ch100_num(value)
    if num is None:
        return None
    return f"{num:g}" if isinstance(num, float) else str(num)


# 費用列："名稱 原幣 單價 / 單位 x 數量 匯率 USD 金額"，例如
# "CFS CHARGES HKD 165.000 / R/T x 3.120 0.128205 USD 66.00"、
# "SOLAS FEE USD 15.000 / SHPT x 1.000 1.000000 USD 15.00"。
# 只取最後的 USD 金額，原幣/匯率不填 (使用者規則文件確認)。單位 (R/T、SET、
# CTNR、40'HQ…) 掃描頁偶爾在引號跟後面的櫃型字母間多一個空格 ("40’ HQ")，
# 用可選的 "空格+2~4個大寫字母" 接住，不影響原本沒有空格的單位
# (2026-12-04 答案)。單價跟單位之間的「/」掃描頁字跡太淡時偶爾整個被
# OCR 漏讀 (例如 "USD 12.820 ae x 1,000 ..."，原本應該是
# "USD 12.820 / ae x 1,000 ...")，改成可選，不要求一定要有 (2026-12-04 答案)。
_CH100_ITEM_RE = re.compile(
    rf"^(?P<desc>.+?)\s+[A-Z]{{3}}\s+{_CH100_NUM_RE}\s*/?\s*\S+(?:\s+[A-Z]{{2,4}})?\s+x\s+"
    rf"{_CH100_NUM_RE}\s+{_CH100_NUM_RE}\s+USD\s+(?P<amt>[-~]?{_CH100_NUM_RE})\s*$", re.MULTILINE)

# 掃描頁有一筆扣款費用「第6條取消艙位/甩櫃」的中文名稱，OCR (只認英文)
# 整段讀成亂碼 (例如 "FB OTR AGA Re (it / FA")，照使用者 ANSWER 還原。只套
# 用在這組已知的亂碼，不要用在其他看起來像亂碼但沒有確認過的費用名稱
# (2026-11-26 黃江裕祥 17092026105151.pdf 答案)。
_CH100_KNOWN_OCR_DESC = {
    "FB OTR AGA Re (it / FA": "第6條取消艙位/甩櫃",
}

# "HBL INFO: HKGJKT25120890 1X20'GP 37 PACKAGE(S) 5917.800 KGS 21.670 CBM"
# (有櫃型) 或 "HBL INFO: HKGJKT25120888 18 PACKAGE(S) 770.700 KGS 3.120 CBM"
# (散貨，沒有櫃型)。掃描頁 OCR 偶爾把 HBL 號碼中間多切一個空格、尾巴幾位數
# 字漏在櫃型數字前面 (例如 "OSHKMAA260901 44 3X40' HQ" 應該是
# "OSHKMAA26090144 3X40' HQ")，用 blext 這個可選群組接住 (只有後面緊接著
# 「數字+X」的櫃型寫法時才當成號碼的延續，避免跟「5 PACKAGE(S)」這種真的
# 只有件數、沒有被切斷的版面搞混)。
_CH100_HBL_RE = re.compile(
    r"(?i:HBL INFO):\s*(?P<bl>\S+)(?:\s+(?P<blext>\d+)(?=\s+\d+\s*X))?\s+"
    r"(?P<boxinfo>.+?)\s+KGS\s+(?P<cbm>[\d]+(?:[.,] ?\d+)?)\s*CBM")
# 櫃型後面的符號 OCR 常認錯：直引號 ' / 彎引號 ' / 度symbol ° 都可能出現，
# 中間也可能多一個空格 ("40°HQ"、"40' HQ")，一律還原成標準寫法 "40'HQ"。
_CH100_BOX_RE = re.compile(r"^(\d+)\s*X\s*(\d+)\s*[\'’°]?\s*([A-Z]+)")

# 到達日 (ETA) 可能空白 (沒有印日期，照原文填 N/A)，日期前後的連字號掃描頁
# 偶爾被 OCR 認成全角/em dash，一律用 _DASH 類別接住。日期的「日」(1~2 位數)
# 掃描頁偶爾被 OCR 認成形似的字母 ("01" 讀成 "Q1"／"Ol")，用 _DAY 類別接住，
# 比對到之後用 _ch100_fix_day() 換回數字再剖析 (2026-11-30 答案)。
_DASH = r"[-‐‑‒–—―]"
_DAY = r"[\dOoQIl]{1,2}"
# 標籤跟值之間的「:」掃描頁偶爾被 OCR 認成「-」「>」或「*」("ISSUE DATE - Q1-Apr-2026"、
# "JOB NO > SP26090005"、"ISSUE DATE * 24-Mar-2026")，所有「LABEL<SEP>值」的
# 搜尋都用這個類別接住 (2026-11-30、2026-12-04 答案)。
_SEP = r"\s*[:>\-*]\s*"
# ISSUE DATE 這個標籤掃描頁常見更多種雜訊：標籤本身被 OCR 認錯
# ("ISSLE DATE"、"TSSUE DATE")，分隔符號除了 _SEP 那幾種，還會被認成單個
# 雜訊字母或符號 ("ISSUE DATE s 17-Mar-2025"、"ISSUE DATE » 98-Apr-2025"、
# "ISSUE DATE + 28-May-2025")，沒被接住時這段文字會殘留在 CONSIGNEE 欄位
# 後面 (2026-12-04 答案)。用專屬的寬鬆標籤/分隔符號，只給 ISSUE DATE 用，
# 不動其他標籤既有的 _SEP (避免影響已經測過的其他欄位)。
_CH100_ISSUE_DATE_LABEL = r"(?i:[IT]SS[UL]E DATE)"
_CH100_ISSUE_SEP = r"\s*\S{0,2}\s*"
_CH100_DAY_FIX = str.maketrans({"O": "0", "o": "0", "Q": "0", "I": "1", "l": "1"})


def _ch100_fix_day(s: str) -> str:
    return s.translate(_CH100_DAY_FIX)


def _ch100_date(m: Optional[re.Match]) -> Optional[str]:
    """_CH100_DATE_RE 的 match (day, mon, year) -> 'DD Mon YYYY'，day 先用
    _ch100_fix_day() 換掉形似數字的字母。"""
    if not m:
        return None
    day, mon, year = m.groups()
    return _format_date_en_from_month_name(_ch100_fix_day(day), mon, year)


_CH100_PORT_RE = re.compile(
    rf"(?i:PORT OF LOADING/ETD){_SEP}(?P<pol>.+?)\s*/\s*{_DAY}{_DASH}[A-Za-z]{{3}}{_DASH}\d{{4}}\s+"
    rf"(?i:PORT OF DISCHARGE/ETA){_SEP}(?P<pod>.+?)"
    rf"(?:\s*/\s*(?P<arrive>{_DAY}{_DASH}[A-Za-z]{{3}}{_DASH}\d{{4}}))?(?=\n|$)")
_CH100_DATE_RE = re.compile(rf"({_DAY}){_DASH}([A-Za-z]{{3}}){_DASH}(\d{{4}})")

# 貨櫃號碼：第 1 個在 "CONTAINER:" 這一行，其餘各自一行、每行開頭就是
# 「4 個字母 + 7 個數字」的標準櫃號 (ISO 6346)，直到不符合格式的下一行
# (例如 "DESCRIPTION AMOUNT") 才停止。多個櫃用「, 」連接。
_CH100_CONTAINER_LINE_RE = re.compile(r"^([A-Z]{4}\d{7})\s*/")


def _ch100_containers(text: str) -> Optional[str]:
    m = re.search(r"(?i:CONTAINER):\s*([A-Z]{4}\d{7})", text)
    if not m:
        return None
    codes = [m.group(1)]
    nl = text.find("\n", m.end())
    rest = text[nl + 1:] if nl != -1 else ""
    for line in rest.splitlines():
        line_m = _CH100_CONTAINER_LINE_RE.match(line.strip())
        if not line_m:
            break
        codes.append(line_m.group(1))
    return ", ".join(codes)


def _ch100_volume(text: str) -> Optional[str]:
    """有櫃型 (例 1X20'GP) 時寫「1 x 20'GP / 21.67 CBM」，散貨只寫 CBM
    (例「3.12 CBM」)，跟柬埔寨 KH01 的寫法一樣 (使用者規則文件指定格式，
    這家供應商不適用一般『FCL 數量X櫃型 / LCL CBM』二選一的材積慣例)。"""
    m = _CH100_HBL_RE.search(text)
    if not m:
        return None
    cbm = _ch100_trim(m.group("cbm"))
    box_m = _CH100_BOX_RE.match(m.group("boxinfo").strip())
    if box_m and cbm:
        count, size, ctype = box_m.groups()
        return f"{int(count)} x {size}'{ctype} / {cbm} CBM"
    return f"{cbm} CBM" if cbm else None


def parse_ch100(text: str) -> Dict:
    header: Dict[str, Optional[str]] = {
        "supplier": ("ORIENTAL LOGISTICS GROUP LTD." if "ORIENTAL LOGISTICS GROUP LTD" in text
                     else "SALEM LOGISTICS COMPANY LTD."),
    }
    header["invoice_no"] = _search(rf"(?i:INVOICE NO){_SEP}(\S+)", text)

    date_m = re.search(rf"{_CH100_ISSUE_DATE_LABEL}{_CH100_ISSUE_SEP}{_CH100_DATE_RE.pattern}", text)
    header["invoice_date"] = _ch100_date(date_m)

    # NAME & ADDRESS 公司名稱跨 2 行、跟右欄的 INVOICE NO/ISSUE DATE 疊在
    # 同一行 (雙欄合併)，先取整段再把右欄的字樣拿掉、剩下的字合併成一行。
    # 空運版型 (AIR FREIGHT，HAWB INFO/MAWB NO) 的 "CST REF NO" 印在比較後面
    # (跟 ATTN 疊在同一行)，SALESMAN 欄位 (固定都是 ORIENTAL POWER LOGISTICS
    # CO LTD，但掃描頁常被 OCR 讀成不同的亂碼) 反而先出現、疊到 CONSIGNEE
    # 第 2 行後面；用「SALESMAN」標籤本身 (或固定值 ORIENTAL POWER LOGISTI)
    # 當另一個終止點，取跟 CST REF NO 兩者先出現的那個，海運版型兩者順序
    # 相反，不受影響 (2026-11-30 答案)。
    name_m = re.search(r"(?i:NAME & ADDRESS):(.*?)(?i:CST REF NO|O?RIENTAL POWER LOGISTI|SALESMAN)",
                       text, re.DOTALL)
    if name_m:
        block = re.sub(rf"(?i:INVOICE NO){_SEP}\S+", "", name_m.group(1))
        # 清掉的是整個「ISSUE DATE + 日期」字樣，不用嚴格套 _CH100_DATE_RE
        # (日期內部的連字號掃描頁偶爾被 OCR 認成其他符號，例如 "21=Jan-2025"
        # 的 "="；這裡只是要移除殘留文字，\S+ 照樣能整個吃掉，不影響清除
        # 效果，2026-12-04 答案)。
        block = re.sub(rf"{_CH100_ISSUE_DATE_LABEL}{_CH100_ISSUE_SEP}\S+", "", block)
        header["consignee"] = " ".join(block.split()) or None
    else:
        header["consignee"] = None

    order_no = _search(rf"(?i:JOB NO){_SEP}(\S+)", text)
    # 掃描頁 OCR 偶爾把開頭的 "S" 認成節符號 "§" (2026-11-26 答案)
    header["order_no"] = order_no.replace("§", "S") if order_no else None
    header["vessel"] = _search(rf"(?i:VESSEL/VOYAGE){_SEP}(.+?)\s+(?i:ON BOARD DATE)", text)

    onboard_m = re.search(rf"(?i:ON BOARD DATE){_SEP}{_CH100_DATE_RE.pattern}", text)
    header["onboard_date"] = _ch100_date(onboard_m)

    header["arrive_date"] = "N/A"
    port_m = _CH100_PORT_RE.search(text)
    if port_m:
        header["port_of_loading"] = port_m.group("pol").strip()
        header["port_of_discharge"] = port_m.group("pod").strip()
        if port_m.group("arrive"):
            arrive_m = _CH100_DATE_RE.match(port_m.group("arrive"))
            header["arrive_date"] = _ch100_date(arrive_m) or "N/A"

    # MBL NO 空白時後面緊接著 DESTINATION 標籤 (不是真的號碼)，排除掉。標籤
    # 本身掃描頁偶爾被 OCR 認錯 ("MBL" 讀成 "VBL"／"VBI.")，用字母類別接住
    # (2026-11-30 答案)。
    header["mbl_no"] = _search(rf"(?i:[MV]B[LI]\.?\s*NO){_SEP}(?i:(?!DESTINATION))(\S+)", text) or "N/A"
    bl_m = _CH100_HBL_RE.search(text)
    # 單字中間的連字號掃描頁偶爾被 OCR 認成全角/em dash 甚至無法顯示的符號
    # ("CES—2602000056")，一律還原成標準 "-" (2026-11-30 答案)。
    header["bl_no"] = (re.sub(_DASH, "-", bl_m.group("bl") + (bl_m.group("blext") or ""))) if bl_m else None
    header["container_no"] = _ch100_containers(text)
    header["volume"] = _ch100_volume(text)
    header["shipper"] = "N/A"  # 帳單沒有 Shipper (使用者規則文件確認)

    items: List[Dict] = []
    for m in _CH100_ITEM_RE.finditer(text):
        desc = m.group("desc").strip()
        desc = _CH100_KNOWN_OCR_DESC.get(desc, desc)
        items.append({"description": desc, "amount": _ch100_num(m.group("amt")), "vat": None})
    return {"header": header, "items": items or [{"description": None, "amount": None, "vat": None}]}


def _ch100_total(text: str) -> Optional[float]:
    return _ch100_num(_search(rf"(?i:^TOTAL:\s*USD\s*)({_CH100_NUM_RE})", text))


def _ch100_scan_pages(pdf_path: str) -> List[str]:
    """逐頁版：掃描頁 (沒有文字層) 用 psm=6、400 dpi 重新 OCR，才能讀到跟
    INVOICE NO 疊在一起的 NAME & ADDRESS 那一行。只對偵測為 CH100 的頁套用，
    並沿用跟單頁發票版一樣的「金額稽核 + 表頭完整」雙重驗證
    (_choose_page_variant())，避免 psm 6 把某個數字讀錯反而比原圖更差
    (2026-11-27 答案)。multi_page 供應商不會走 invoice_text() 的 ocr_psm
    覆寫邏輯，所以用 page_text= 指定這支函式取代。"""
    pages = extract_pages_from_pdf(pdf_path)
    entry = SUPPLIER_REGISTRY["CH100"]
    for i in _scanned_page_indexes(pdf_path):
        if i >= len(pages) or not detect_ch100(pages[i]):
            continue
        original = pages[i]
        psm_text = _ocr_page_with_psm(pdf_path, i, 6)
        if _page_balances(entry, psm_text) and _page_header_complete(entry, psm_text):
            pages[i] = psm_text
            continue
        if _page_balances(entry, original) and _page_header_complete(entry, original):
            continue
        alt_text = _ocr_page_with_psm(pdf_path, i, 6, contrast=True)
        pages[i] = _choose_page_variant(entry, original, psm_text, alt_text)
    return pages


register_supplier(
    "CH100", "SALEM LOGISTICS COMPANY LTD.", detect_ch100, parse_ch100,
    extract_total=_ch100_total,
    multi_page=True,
    page_text=_ch100_scan_pages,
)


# ===========================================================================
# 供應商 CH101：宁波市扬帆物流有限公司深圳分公司
# (Ningbo Sailing Logistics Co., Ltd. Shenzhen Branch)，人民幣 (CNY) 費用確認單
# ===========================================================================
#
# PDF 有文字層，單頁單張發票 (同一個业务编号可能分開幾份费用确认单各自轉檔，
# 例如 INV-1/INV-2 金額不同，仍各自當一張獨立發票處理)。使用者規則文件
# CH101_Claude_Code_修改說明.md 指定：中國區所有欄位照帳單原文填，中文不翻譯
# (english_note() 只處理越南文聲調/對照表，中文沒有聲調也沒有對照表，本來就
# 會原樣回傳，不用另外改 parse_ch101() 或 english_note())。
#
# Total 區同時印 USD、CNY、HKD 三種幣別，帳單目前只用 CNY (USD/HKD 都是 0)。
# 使用者規則：USD 或 HKD 不是 0 時要標「辨識等級（低）：人工確認」，但目前
# 兩份 SAMPLE 都是 0，沒有樣本可以驗證這個分支，所以先不實作 (validation_streamlit.py
# 目前沒有『依原始文字內容』覆蓋信心等級的機制，貿然加會影響其他供應商)。
# 遇到 USD/HKD 不是 0 的新樣本時，再回來替 CH101 補這項查核。
def detect_ch101(text: str) -> bool:
    return "宁波市扬帆物流有限公司深圳分公司" in text or "Ningbo Sailing Logistics" in text


# 费用列："序號 费用名称 CNY 单价 数量 金额 备注"，例如
# "1 代理海运费 CNY 6.65 1.00 6.65 0.98*6.7884"。备注 (USD × 匯率) 不填
# (使用者規則文件確認)，原幣只認 CNY (USD/HKD 另有獨立列，不是費用明細)。
_CH101_ITEM_RE = re.compile(
    r"^\d+\s+(?P<desc>.+?)\s+CNY\s+[\d.]+\s+[\d.]+\s+(?P<amt>[\d.]+)\s+\S+\s*$",
    re.MULTILINE)

_CH101_BOX_RE = re.compile(r"^(\d+)\s*[Xx]\s*(\d+)\s*[\'’°]?\s*([A-Za-z]+)")


def _ch101_volume(text: str) -> Optional[str]:
    """「箱型箱量: 1X20'GP」-> 「1 x 20'GP」，立方数 0.00CBM 不填、有數字才
    加「/ {cbm} CBM」(使用者規則文件指定格式，跟 CH100/KH01 的寫法一樣，不適用
    一般『FCL 數量X櫃型 / LCL CBM』二選一的材積慣例)。"""
    box_raw = _search(r"箱型箱量:\s*(.+?)\s+目的地:", text)
    if not box_raw:
        return None
    cbm_raw = _search(r"立方数:\s*([\d.]+)\s*CBM", text)
    cbm = None
    if cbm_raw:
        try:
            num = float(cbm_raw)
        except ValueError:
            num = 0
        if num:
            cbm = f"{num:g}"
    box_m = _CH101_BOX_RE.match(box_raw)
    if box_m:
        count, size, ctype = box_m.groups()
        base = f"{int(count)} x {size}'{ctype.upper()}"
        return f"{base} / {cbm} CBM" if cbm else base
    return f"{cbm} CBM" if cbm else box_raw


def _ch101_containers(text: str) -> str:
    """「箱封号: //20'GP」沒有櫃號時填 N/A；多個櫃 (用逗號分開，每個櫃格式
    「櫃號/封號/箱型」) 全部填，只取櫃號部分，用「, 」連接 (使用者規則文件
    確認)。"""
    raw = _search(r"箱封号:\s*(.+)", text)
    if not raw:
        return "N/A"
    codes = [entry.strip().split("/")[0].strip() for entry in raw.split(",")]
    codes = [c for c in codes if c]
    return ", ".join(codes) if codes else "N/A"


def parse_ch101(text: str) -> Dict:
    header: Dict[str, Optional[str]] = {
        "supplier": "Ningbo Sailing Logistics Co., Ltd. Shenzhen Branch",
    }
    header["invoice_no"] = _search(r"业务编号:\s*(\S+)", text)
    header["consignee"] = _search(r"TO:\s*(.+)", text)
    # 客户编号常是空白 (行尾沒有值)："\s*" 會跨行吃到下一行的「船名航次:」
    # 當成誤判的 ORDER NO，改成只認同一行的水平空白，空白時維持 None ->
    # "N/A" (2026-12-17 答案：中國_OPL_1208 批次 CH101-辨識等級(高) 全部 18
    # 份都有這個誤判)。
    header["order_no"] = _search(r"客户编号:[ \t]*(\S+)", text) or "N/A"

    date_m = re.search(r"发送日期:\s*(\d{4})-(\d{2})-(\d{2})", text)
    header["invoice_date"] = _format_date_en(date_m.group(3), date_m.group(2), date_m.group(1)) if date_m else None

    onboard_m = re.search(r"ATD:\s*(\d{4})-(\d{2})-(\d{2})", text)
    header["onboard_date"] = _format_date_en(onboard_m.group(3), onboard_m.group(2), onboard_m.group(1)) if onboard_m else None
    header["arrive_date"] = "N/A"

    header["vessel"] = _search(r"船名航次:\s*(.+?)\s+提单号:", text)
    header["bl_no"] = _search(r"提单号:\s*(\S+)", text)
    header["mbl_no"] = "N/A"
    header["port_of_loading"] = _search(r"起运港:\s*(.+)", text)
    header["port_of_discharge"] = _search(r"卸货港:\s*(.+)", text)
    header["volume"] = _ch101_volume(text)
    header["container_no"] = _ch101_containers(text)
    header["shipper"] = "N/A"  # 帳單沒有 Shipper (使用者規則文件確認)

    items: List[Dict] = []
    for m in _CH101_ITEM_RE.finditer(text):
        items.append({
            "description": m.group("desc").strip(),
            "amount": float(m.group("amt")),
            "vat": None,  # 帳單沒有 VAT (使用者規則文件確認)
        })
    return {"header": header, "items": items or [{"description": None, "amount": None, "vat": None}]}


def _ch101_total(text: str) -> Optional[float]:
    total = _search(r"国际货物代理运输服务费\s*CNY\s*([\d.]+)", text)
    return float(total) if total else None


register_supplier(
    "CH101", "Ningbo Sailing Logistics Co., Ltd. Shenzhen Branch", detect_ch101, parse_ch101,
    extract_total=_ch101_total,
)


# ===========================================================================
# 供應商 CH28：东方超捷国际货运代理（深圳）有限公司上海分公司 (超捷)
# 人民幣 (CNY) 空運请款明细／费用确认书，一個 PDF 多頁、每頁是一個獨立的表
# ===========================================================================
#
# 有 2 種版面，都歸 CH28 (使用者規則文件 CH28_Claude_Code_修改說明.md 確認)：
# - 舊版 (2025)：只有明細表，沒有 TO:、公司名稱、發貨人欄；表頭有「货代」欄
#   (值固定「超捷」) 跟「一般贸易注记」欄 (Y/N)。
# - 新版 (2026)：頁首有「TO:<公司>」、第 2 行公司全名、「费用确认书」；表頭
#   多了「发货人」「交货日期」欄；2026/10 起還多「总单号」欄，但不再有
#   「一般贸易注记」欄。
# 帳單沒有發票號碼、也沒有合計 (稽核只能跟明細加總比對，不實作 extract_total)。
# 一頁的表裡每一列 (「票」，一個提单号) 都要出 3 筆費用明細 (单证费/地面费/
# 空运费)，描述照抄中文欄名 (使用者規則文件：中國區照帳單填，中文不翻譯)，
# 金額 0 或空白的費用不列。
#
# 件数 (件) 欄位的排版陷阱：舊版部分樣本因字型間距，被 pdfplumber 讀成中間
# 帶空格的數字 (例如 "13" 讀成 "1 3.00"、"7" 讀成 "7 .00")，直接去掉空格再
# 轉數字才是正確的件數 (使用者 ANSWER.xlsx 確認："11.00 1 3.00 Y" 這一列
# Volume 答案是 "11 KG / 13 件")，用 _ch100_num() 的空白清除邏輯接住，不用
# 另外寫一套 (CH100 既有的清理規則剛好通用)。
#
# INVOICE DATE (檔名月份的最後一天) 跟 on board date (航班日期「mm月dd日」
# 沒有年份，年份取檔名、月份大於檔名月份時算前一年) 都需要知道檔名的年月，
# 但 detect_xxx()/parse_xxx() 只吃頁面文字、不吃檔案路徑。用
# register_supplier(page_text=_ch28_pages) 把檔名年月編碼成一行隱藏標記
# "[[CH28_YM:yyyy-mm]]" 塞進每頁文字最前面 (跟 Excel 帳單用 SHEET_TEXT_MARK
# 標記文字段落是同一種做法)，parse_ch28() 再從文字裡把標記讀出來，不用動
# extract_utils_streamlit.py 共用的檔名月份規則 (那組規則只認英文縮寫跟純數字
# 年月，不認中文「年」「月」，CH28 自己處理就好，不影響其他供應商)。

_CH28_SUPPLIER = "东方超捷国际货运代理（深圳）有限公司上海分公司"
_CH28_DEFAULT_CONSIGNEE = "上高裕盛工业有限公司"
_CH28_FEE_LABELS = ("单证费", "地面费", "空运费")

# 正式檔名是中文「2025年4月」，回歸測試樣本為了符合 run_regression.py 的
# "sample*.*" 命名慣例、又要保留年月資訊，改用 "sample1_2025-04.pdf" 這種
# ASCII 寫法 (年月中間的分隔字元跟結尾的「月」都是可選)，兩種都接住。
_CH28_FILENAME_YM_RE = re.compile(r"(\d{4})(?:年|[-_.])(\d{1,2})月?")
_CH28_YM_MARKER_RE = re.compile(r"\[\[CH28_YM:(\d{4})-(\d{2})\]\]")
_CH28_FLIGHT_DATE_RE = re.compile(r"(\d{1,2})月(\d{1,2})日")

# 舊版一列："序号 提单号 厂别 成交方式 毛重 件数 一般贸易注记(Y/N) 货代(超捷)
# 航班日期 单证费 地面费 空运费"。厂别/成交方式不輸出 (成交方式可能是 FOB、
# EXW、FOB/FCA，用 \S+ 接住就好，不限定字面值，使用者規則文件確認)。件数
# 可能被排版拆成帶空格的數字 (見上方說明)，用非貪婪的 [\d.\s]+? 接住，靠後面
# 必須緊接的 [YN]\s+超捷 擋住不要吃過頭。
_CH28_OLD_ROW_RE = re.compile(
    r"^\d+\s+(?P<bl>OPL-\d+)\s+\S+\s+\S+\s+"
    r"(?P<weight>[\d.]+)\s+(?P<pieces>[\d.\s]+?)\s+[YN]\s+超捷\s+"
    r"(?P<flight>\d{1,2}月\d{1,2}日)\s+"
    r"(?P<doc_fee>[\d.]+)\s+(?P<ground_fee>[\d.]+)\s+(?P<air_fee>[\d.]+)\s*$",
    re.MULTILINE)

# 新版一列："序号 发货人 [总单号] 提单号 厂别 成交方式 毛重 件数 [一般贸易注记]
# 航班日期 交货日期 单证费 地面费 空运费"。总单号 (2026/10 起才有) 跟一般贸易
# 注记 (2026/10 起沒有) 都用可選群組接住，一份規則同時吃 2026/01、2026/10
# 兩種版面。交货日期填 Arrive Date (年份規則同航班日期；使用者 ANSWER.xlsx
# 提示列指定，跟最上面 markdown 規則文件寫的 "Arrive Date: N/A" 不同，以
# ANSWER.xlsx 的提示列為準——那是比對用的正確答案，比文件新)。
_CH28_NEW_ROW_RE = re.compile(
    r"^\d+\s+(?P<shipper>.+?)\s+"
    r"(?:(?P<mbl>\d{3}-\d+)\s+)?"
    r"(?P<bl>OPL-\d+)\s+\S+\s+\S+\s+"
    r"(?P<weight>[\d.]+)\s+(?P<pieces>[\d.\s]+?)\s+"
    r"(?:[YN]\s+)?"
    r"(?P<flight>\d{1,2}月\d{1,2}日)\s+(?P<delivery>\d{1,2}月\d{1,2}日)\s+"
    r"(?P<doc_fee>[\d.]+)\s+(?P<ground_fee>[\d.]+)\s+(?P<air_fee>[\d.]+)\s*$",
    re.MULTILINE)


def detect_ch28(text: str) -> bool:
    return "超捷" in text or "东方超捷国际货运代理" in text


def _ch28_pages(pdf_path: str) -> List[str]:
    """逐頁版：把檔名的年月 (例如 'OPL2025年4月請款明细.pdf' 的 2025/4) 編碼
    成隱藏標記塞進每頁文字最前面，parse_ch28() 靠它算 INVOICE DATE 跟
    on board date 的年份 (見上方說明)。檔名抓不到年月時原樣回傳 (parse_ch28()
    那兩個欄位就留空)。"""
    pages = extract_pages_from_pdf(pdf_path)
    m = _CH28_FILENAME_YM_RE.search(os.path.basename(pdf_path))
    if not m:
        return pages
    marker = f"[[CH28_YM:{int(m.group(1)):04d}-{int(m.group(2)):02d}]]\n"
    return [marker + p for p in pages]


def _ch28_last_day_of_month(year: int, month: int) -> Optional[str]:
    return _format_date_en(calendar.monthrange(year, month)[1], month, year)


def _ch28_cn_date(raw: Optional[str], base_year: Optional[int], base_month: Optional[int]) -> Optional[str]:
    """「mm月dd日」沒有年份，年份取檔名年月；月份大於檔名月份時算前一年
    (例如 OPL2026年1月 的「12月18日」-> 2025/12/18，使用者規則文件確認，
    on board date 跟 Arrive Date 都適用同一套年份規則，見上方 Arrive Date
    說明)。"""
    if base_year is None or not raw:
        return None
    m = _CH28_FLIGHT_DATE_RE.match(raw)
    if not m:
        return None
    month, day = int(m.group(1)), int(m.group(2))
    year = base_year - 1 if month > base_month else base_year
    return _format_date_en(day, month, year)


def parse_ch28(text: str) -> Dict:
    header: Dict[str, Optional[str]] = {
        "supplier": _CH28_SUPPLIER,
        "invoice_no": None,  # 帳單沒有發票號碼 (使用者規則文件確認)
        "order_no": None,
        "arrive_date": None,
        "port_of_loading": None,
        "port_of_discharge": None,
        "vessel": None,
        "container_no": None,
    }

    to_m = re.search(r"TO:\s*(\S+)", text)
    header["consignee"] = to_m.group(1) if to_m else _CH28_DEFAULT_CONSIGNEE

    base_year = base_month = None
    ym_m = _CH28_YM_MARKER_RE.search(text)
    if ym_m:
        base_year, base_month = int(ym_m.group(1)), int(ym_m.group(2))
        header["invoice_date"] = _ch28_last_day_of_month(base_year, base_month)

    is_new = "发货人" in text
    row_re = _CH28_NEW_ROW_RE if is_new else _CH28_OLD_ROW_RE

    items: List[Dict] = []
    for m in row_re.finditer(text):
        overrides = {
            "bl_no": m.group("bl"),
            "mbl_no": m.group("mbl") if is_new else None,
            "onboard_date": _ch28_cn_date(m.group("flight"), base_year, base_month),
            "arrive_date": _ch28_cn_date(m.group("delivery"), base_year, base_month) if is_new else None,
            "volume": f'{_ch100_num(m.group("weight"))} KG / {_ch100_num(m.group("pieces"))} 件',
            "shipper": m.group("shipper").strip() if is_new else None,
        }
        for label, raw in zip(_CH28_FEE_LABELS, (m.group("doc_fee"), m.group("ground_fee"), m.group("air_fee"))):
            amount = _ch100_num(raw)
            if not amount:
                continue  # 金額 0 或空白不列 (使用者規則文件確認)
            item = {"description": label, "amount": amount, "vat": None}
            item.update(overrides)
            items.append(item)

    return {"header": header, "items": items or [{"description": None, "amount": None, "vat": None}]}


register_supplier(
    "CH28", "东方超捷国际货运代理（深圳）有限公司上海分公司", detect_ch28, parse_ch28,
    multi_page=True,
    page_text=_ch28_pages,
)


# ===========================================================================
# 共用：中國电子发票（增值税专用发票）PDF 解析器
# 給 CH10 的 PDF 发票版型、CH11 格式 B 共用 (之後 CH16/CH18/CH22/CH25 的
# 电子发票版型也共用，使用者規則文件 CH10-廣東運通_Claude_Code_修改說明.md
# 確認：中國电子发票 PDF 格式統一)。
# ===========================================================================
#
# 版面固定：发票号码／开票日期在最上方；「购 名称：X 销 名称：Y」雙欄疊成一行
# (pdfplumber 雙欄換行，X 是買方/CONSIGNEE，Y 是賣方/SUPPLIER)；項目表「项目
# 名称 单位 数量 单价 金额 税率/征收率 税额」，中文項目名稱常超寬換到下一行
# (下一行是純文字、沒有任何數字，直接接在上一行描述後面，不加空格，例如
# 「*经纪代理服务*代理报关」+「服务-出口报关费」->
# 「*经纪代理服务*代理报关服务-出口报关费」)；每個項目的金額／稅額同一列
# (不像格式 A 那樣稅額另外獨立成一列)。運輸類發票多一段「运输工具种类 运输
# 工具牌号 起运地 到达地 运输货物名称」表頭+1 列數值 (非運輸類发票整段没有，
# 這 3 個欄位維持 None -> "N/A")。查核用价税合计（小写）。
_CHINA_VAT_INVOICE_PARTY_RE = re.compile(
    r"购\s*名称[:：]\s*(?P<buyer>.+?)\s+销\s*名称[:：]\s*(?P<seller>.+?)\s*$", re.MULTILINE)
_CHINA_VAT_INVOICE_ITEM_RE = re.compile(
    r"^(?P<desc>\*.+?)\s+\S{1,6}\s+-?[\d.]+\s+-?[\d.]+\s+(?P<amt>-?[\d.]+)\s+\S+\s+(?P<vat>-?[\d.]+)\s*$")
# 續行的判斷門檻：純文字 (沒有任何數字)，且不是下一個已知區塊的開頭
_CHINA_VAT_INVOICE_STOP_PREFIXES = ("合", "运输工具", "购", "销", "备", "注", "开票人", "价税合计")
_CHINA_VAT_INVOICE_TRANSPORT_RE = re.compile(
    r"运输工具种类\s*运输工具牌号\s*起运地\s*到达地\s*运输货物名称\s*\n"
    r"\S+\s+(?P<plate>\S+)\s+(?P<pol>\S+)\s+(?P<pod>\S+)\s+\S+")


def china_vat_invoice_header(text: str) -> Dict:
    """发票号码/开票日期/购方(CONSIGNEE)/销方(SUPPLIER)/運輸 3 欄，缺的欄位
    維持 None (呼叫端再視供應商需要補 "N/A" 或其他固定值)。"""
    header: Dict[str, Optional[str]] = {}
    # [ \t]* 不跨行：「发票号码：」後面真的空白 (下一行才是「开票日期：」) 時，
    # 不可誤吃下一行文字當發票號碼 (CH25 格式 C 曾經如此)。
    header["invoice_no"] = _search(r"发票号码[:：][ \t]*(\S+)", text)
    date_m = re.search(r"开票日期[:：]\s*(\d{4})年(\d{1,2})月(\d{1,2})日", text)
    header["invoice_date"] = _format_date_en(date_m.group(3), date_m.group(2), date_m.group(1)) if date_m else None
    party_m = _CHINA_VAT_INVOICE_PARTY_RE.search(text)
    header["consignee"] = party_m.group("buyer").strip() if party_m else None
    header["supplier"] = party_m.group("seller").strip() if party_m else None
    transport_m = _CHINA_VAT_INVOICE_TRANSPORT_RE.search(text)
    header["vessel"] = transport_m.group("plate") if transport_m else None
    header["port_of_loading"] = transport_m.group("pol") if transport_m else None
    header["port_of_discharge"] = transport_m.group("pod") if transport_m else None
    return header


def china_vat_invoice_items(text: str) -> List[Dict]:
    """每個項目 1 列，金額／稅額同一列；項目名稱超寬換行時接在同一個描述
    後面 (見上方說明)。"""
    lines = text.split("\n")
    items: List[Dict] = []
    i = 0
    while i < len(lines):
        m = _CHINA_VAT_INVOICE_ITEM_RE.match(lines[i].strip())
        if m:
            desc = m.group("desc").strip()
            if i + 1 < len(lines):
                nxt = lines[i + 1].strip()
                if (nxt and not re.search(r"\d", nxt)
                        and not nxt.startswith(_CHINA_VAT_INVOICE_STOP_PREFIXES)):
                    desc += nxt
                    i += 1
            items.append({
                "description": desc,
                "amount": float(m.group("amt")),
                "vat": float(m.group("vat")),
            })
        i += 1
    return items


def china_vat_invoice_grand_total(text: str) -> Optional[float]:
    total = (_search(r"价税合计（小写）\s*[¥￥]\s*([\d.]+)", text)
             or _search(r"价税合计\(小写\)\s*[¥￥]\s*([\d.]+)", text)
             # 「价税合计」後面先接大寫金額文字 (例如「价税合计（大写）贰佰壹拾贰圆整
             # （小写）¥212.00」)，中間不是緊接著「（小写）」(2026-12-27 報關費樣本：
             # 上面兩條 regex 都抓不到，整張被判成 NO_TOTAL_AUDIT 降成「低」，卻沒有
             # 列出任何異常原因)，放寬成只認「（小写）¥…」本身。「（小写）」跟金額符號
             # 之間也可能隔一個空格 (CH25 樣本常見「（小写） ¥ 22000.00」)。
             or _search(r"（小写）\s*[¥￥]\s*([\d.]+)", text)
             or _search(r"\(小写\)\s*[¥￥]\s*([\d.]+)", text))
    return float(total) if total else None


# ===========================================================================
# 供應商 CH11：馬士基物流（上海）有限公司 (上海／福州／深圳分公司，含丹馬士)，CNY
# ===========================================================================
#
# 格式 A：Maersk Logistics & Services「INVOICE」。常見字型缺字 (供應商自己中
# 文名稱的字型沒嵌入全部字元)，頁尾公司名稱常印成殘字 (例如「马」單字、地址
# 也缺字)。SUPPLIER 判斷邏輯 (使用者規則文件 + ANSWER 確認)：
#   - 公司名稱本身沒有殘字「马」(供應商自己名稱「马士基」的第 1 個字) 時，
#     代表公司名稱欄位是乾淨的英文 (付款條款等制式條款本來就有中文，不能
#     只看「有沒有任何中文字」)，SUPPLIER 用「开户」(Account Name) 後面的
#     英文全名 (通常本身就帶分公司，例如
#     "Maersk Logistics & Services China Limited Fuzhou Branch")。
#   - 有殘字「马」時，改用固定對照表：上海/福州/深圳分公司，依地址裡還看得
#     出來的城市名 (Shanghai/Fuzhou/Shenzhen) 判斷是哪一家，抓不到城市名時
#     維持總公司 (上海) 名稱 (目前樣本都抓得到城市名)。
# 一張發票可能有多個 FCR/HBL 區塊 (各自的费用列只跟著該區塊)，但 Total
# Packages/Weight/Volume 跟 Container ID 整份文件只印一次，所有列共用同一個
# 值 (2026-12-27 樣本確認)。
#
# 費用名稱常是殘字縮寫 (字型缺字，跟公司名稱同一個問題)，只有這組已知的
# 殘字才還原成完整名稱，其餘 (含全部英文費用名) 照抄原文 (使用者 ANSWER
# 確認)，不要套用到其他沒確認過的殘字上。
_CH11_KNOWN_DESC = {
    "设费": "港口设施保安费",
    "场费": "堆场拆箱费",
    "货电报费": "货物电子申报费",
    "报关费": "出口报关费",
    "运码头费": "起运港码头操作费",
    "货仓库货费": "散货仓库收货费",
    "运费": "起运港文件费",
}

_CH11_BASE_SUPPLIER = "马士基物流（上海）有限公司"
_CH11_CITY_SUFFIX = {"Fuzhou": "福州分公司", "Shenzhen": "深圳分公司"}


def detect_ch11(text: str) -> bool:
    if "马士基物流" in text:
        return True
    return "Logistics & Services" in text and "+86" in text


def _ch11_supplier(text: str) -> str:
    # 不是看「有沒有任何中文字」(付款條款等制式條款本來就一定有中文)，是看
    # 公司名稱本身有沒有嘗試印出中文 (字型缺字時殘留的單字「马」，供應商自己
    # 名稱「马士基」的第 1 個字，見上方說明)。沒有這個殘字，代表這份帳單的
    # 公司名稱欄位本身是乾淨的英文，不是缺字 (2026-12-27 福州 5311218349 樣本：
    # 條款段落一樣有一堆中文，但公司名稱欄位本身是純英文「开户: Maersk
    # Logistics & Services China Limited Fuzhou Branch」，不能套用對照表)。
    if "马" in text:
        for city, suffix in _CH11_CITY_SUFFIX.items():
            if city in text:
                return _CH11_BASE_SUPPLIER + suffix
        return _CH11_BASE_SUPPLIER
    name = _search(r"开户[:：]\s*(.+)", text)
    return name or _CH11_BASE_SUPPLIER


_CH11_FCR_RE = re.compile(r"(?:FCR|HBL)\s+(\S+)")
_CH11_BLOCK_STOP_RE = re.compile(r"Total Packages|No Container ID|\* All transactions|\* To the extent")
_CH11_ROUTE_RE = re.compile(
    r"POL:\s*(?P<pol>.+?)\s+Place of Receipt.*?Vessel/Voyage:\s*(?P<vessel>\S.*?)\s*\n"
    r"POD:\s*(?P<pod>.+?)\s+Place of Delivery.*?SHPR:\s*(?P<shpr>.+?)\s*\n"
    r"ETD:\s*(?P<etd>\S+)\s+ETA:\s*(?P<eta>\S+)")
# 金額 >= 1,000 時帳單印成千分位逗號 (例如 "1,428.00")，數字 regex 要能吃掉
# 逗號、取出後再 .replace(",", "") 才能 float()，否則整列抓不到 (漏算這個
# 品項)，連帶 Amount Due 查核也被截斷成只剩逗號前第一碼 (2026-12-27 樣本
# 確認：這是這家供應商「低」最大宗的原因)。
_CH11_NUM = r"[\d,]+(?:\.\d+)?"
# 計費低於最低消費時，Unit Price/ROE/Total 整列被「Min. Quantity Price」另起
# 一行取代 (原本那一行只剩 Qty/UoM/ROE，沒有 CNY 跟金額)，要把這兩行合併
# 當一個品項抓 (2026-12-27 樣本：5589/5618 系列常見小票，漏抓會讓金額勾稽
# 對不上)。兩種格式合併成一個 regex，用 finditer 照原文順序一次抓完。
_CH11_ITEM_RE = re.compile(
    # 幣別欄通常是 CNY，但同一張發票裡「提單費」這類品項可能分兩列分別用
    # USD、CNY 計價 (兩列 Description 相同，USD 列會標示匯率換算出的 CNY
    # 金額)，幣別欄原本寫死 CNY 漏抓 USD 列 (2026-12-27 樣本確認)，改成任何
    # 幣別代碼都接受，最後一欄一律已經是換算後的 CNY 金額。
    r"^(?:SUM|\d+)\s+(?P<desc>.+?)\s+" + _CH11_NUM + r"\s+\S+\s+\S+\s+" + _CH11_NUM +
    r"\s+" + _CH11_NUM + r"\s+(?P<amt>" + _CH11_NUM + r")\s*$"
    # 多品項發票常在每一筆品項下一行各自印一行「6% VAT 金額」(該品項自己的
    # 稅額，符合 VAT 規則分類 1)，不是只有最後一行合計稅額 (2026-12-27 樣本
    # 5548504769/5548621033/5548664659 確認：漏抓其餘品項的稅額列，只抓到
    # 第一筆，金額勾稽對不上)。比對得到就把稅額直接掛在這個品項上。描述太長
    # 換行時 (例如 "Origin Terminal Handling" + 下一行 "Charge") 這一行也可能
    # 夾在中間，用跟最低消費格式同樣的續行容錯略過它。
    r"(?:\n(?:(?!6%)\S.*\n)?6%\s*(?:值|VAT)\s*(?P<itemvat>" + _CH11_NUM + r")\s*$)?"
    r"|^(?:SUM|\d+)\s+(?P<desc2>.+?)\s+" + _CH11_NUM + r"\s+\S+\s+" + _CH11_NUM + r"\s*\n"
    # 描述太長會換到下一行 (例如 "Terminal Handling Charge -\nOrigin")，這一行
    # 不是 "Min." 開頭時當續行跳過，再接去找 "Min. Quantity Price" 那行。
    r"(?:(?!Min\.)\S.*\n)?"
    r"Min\.\s*Quantity\s*Price\s+" + _CH11_NUM + r"\s+CNY\s+(?P<amt2>" + _CH11_NUM + r")\s*$",
    re.MULTILINE)
# VAT 小計有兩種標籤：中文「6%值」，或英文「6% VAT」(2026-12-27 樣本確認，
# 同一家供應商兩種版面混用，沒有規律可分辨哪種樣式對應哪種發票版型)。
_CH11_VAT_RE = re.compile(r"^6%\s*(?:值|VAT)\s*(" + _CH11_NUM + r")\s*$", re.MULTILINE)
_CH11_PKG_RE = re.compile(
    r"Total Packages:\s*(\S+)\s+Weight\s*:\s*(\S+)\s+Volume\s*:\s*(\S+)")
_CH11_CONTAINER_RE = re.compile(r"\b([A-Z]{4}\d{7})\b")
# 使用者把好幾張獨立發票合併掃描/匯出成一份 PDF (檔名常見「丹马士」，沒有
# 照單張發票命名，2026-12-27 樣本確認)。用「Logistics & Services」+「INVOICE
# 數字號碼」這組標頭判斷號碼有沒有變化，同號碼的頁面 (同一張發票的續頁，
# 格式 A 的 Page 2 頁首會重印一次同樣的標頭) 併在一起，號碼變了才是下一張。
_CH11_INVOICE_HEAD_RE = re.compile(r"Logistics & Services\s*\nINVOICE\s+(\d+)\b")


def parse_ch11(text: str) -> Dict:
    if "马士基物流" in text and "开票日期" in text:
        return _parse_ch11_vat_invoice(text)
    if "Total Payable Amount" in text:
        return _parse_ch11_format_c(text)

    header: Dict[str, Optional[str]] = {
        "supplier": _ch11_supplier(text),
        "consignee": _search(r"Credit Party\s*:\s*(.+)", text),
        "order_no": (_search(r"Commercial Invoice No[:：]\s*(\S+(?:,\S+)*)", text)
                     or _search(r"Your reference[:：]\s*(\S+)", text) or "N/A"),
        "mbl_no": "N/A",
        "shipper": "N/A",
    }
    date_m = re.search(r"Invoice Date[:：]\s*(\d{1,2})\.([A-Za-z]{3})\.(\d{4})", text)
    header["invoice_date"] = _format_date_en_from_month_name(*date_m.groups()) if date_m else None
    header["invoice_no"] = _search(r"INVOICE\s+(\S+)", text)

    pkg_m = _CH11_PKG_RE.search(text)
    header["volume"] = f"{pkg_m.group(1)} / {pkg_m.group(2)} / {pkg_m.group(3)}" if pkg_m else "N/A"
    containers = _CH11_CONTAINER_RE.findall(text[text.find("Container ID"):]) if "Container ID" in text else []
    header["container_no"] = ", ".join(containers) if containers else "N/A"

    fcr_matches = list(_CH11_FCR_RE.finditer(text))
    items: List[Dict] = []
    for idx, fcr_m in enumerate(fcr_matches):
        start = fcr_m.end()
        end = len(text)
        if idx + 1 < len(fcr_matches):
            end = fcr_matches[idx + 1].start()
        stop_m = _CH11_BLOCK_STOP_RE.search(text, start, end)
        if stop_m:
            end = stop_m.start()
        block = text[start:end]

        overrides = {"bl_no": fcr_m.group(1)}
        route_m = _CH11_ROUTE_RE.search(block)
        if route_m:
            overrides["port_of_loading"] = route_m.group("pol").strip()
            overrides["port_of_discharge"] = route_m.group("pod").strip()
            overrides["vessel"] = route_m.group("vessel").strip()
            overrides["shipper"] = route_m.group("shpr").strip()
            overrides["onboard_date"] = _search(r"(\d{1,2})-([A-Za-z]{3})-(\d{4})", route_m.group("etd")) and \
                _format_date_en_from_month_name(*re.match(r"(\d{1,2})-([A-Za-z]{3})-(\d{4})", route_m.group("etd")).groups())
            overrides["arrive_date"] = _format_date_en_from_month_name(
                *re.match(r"(\d{1,2})-([A-Za-z]{3})-(\d{4})", route_m.group("eta")).groups())

        # 單一品項的發票，既有正確答案習慣把稅額另外獨立一列「6% 增值税」
        # (VAT 規則分類 2)，不要因為那一行剛好緊接在品項下面就併進品項欄。
        # 真的有「每個品項各自一行稅額」(分類 1) 的只有多品項發票，這時才把
        # itemvat 掛到對應品項上 (2026-12-27 樣本 5548504769 等確認)。
        item_matches = list(_CH11_ITEM_RE.finditer(block))
        multi_item = len(item_matches) > 1
        has_item_vat = False
        for item_m in item_matches:
            desc = (item_m.group("desc") or item_m.group("desc2")).strip()
            desc = _CH11_KNOWN_DESC.get(desc, desc)
            amt = (item_m.group("amt") or item_m.group("amt2")).replace(",", "")
            item_vat = item_m.group("itemvat") if multi_item else None
            if item_vat is not None:
                has_item_vat = True
            item = {"description": desc, "amount": float(amt),
                    "vat": float(item_vat.replace(",", "")) if item_vat is not None else None}
            item.update(overrides)
            items.append(item)
        # 每個品項已經各自帶到自己的稅額時 (has_item_vat)，不要再另外加一筆
        # 「6% 增值税」彙總列，否則第一筆品項的稅額會算兩次 (見上面 itemvat
        # 說明)。只有完全沒有品項稅額、只印一行合計稅額時才用這個備援。
        if not has_item_vat:
            vat_m = _CH11_VAT_RE.search(block)
            if vat_m:
                item = {"description": "6% 增值税", "amount": None, "vat": float(vat_m.group(1).replace(",", ""))}
                item.update(overrides)
                items.append(item)

    return {"header": header, "items": items or [{"description": None, "amount": None, "vat": None}]}


def _parse_ch11_vat_invoice(text: str) -> Dict:
    header = china_vat_invoice_header(text)
    header["supplier"] = header["supplier"] or _CH11_BASE_SUPPLIER
    for key in ("order_no", "arrive_date", "onboard_date", "bl_no", "mbl_no",
                "port_of_loading", "port_of_discharge", "volume", "vessel",
                "container_no", "shipper"):
        header.setdefault(key, None)
        if header[key] is None:
            header[key] = "N/A"
    items = china_vat_invoice_items(text)
    return {"header": header, "items": items or [{"description": None, "amount": None, "vat": None}]}


# 格式 C：「Invoice Number」/「Sold To Party」/「Total Payable Amount」版型
# (2026-12-27 樣本 7004694636 等)，表頭標籤跟格式 A 完全不同，原本的 parse_ch11
# 一個欄位都抓不到。CONSIGNEE 跟格式 A 的意思一樣：帳單抬頭的客戶 (bill-to)，
# 不是貨物本身的 Consignee (格式 A 也沒有採用 CNEE 那欄)。每個品項自帶 VAT
# 欄 (見供應商規則文件「VAT 與總額稽核」分類 1)，"Total net amount"/"Total
# Taxes"/"Total Payable Amount" 分別對應未稅小計/VAT 小計/含稅總額。
_CH11_FMTC_CONSIGNEE_RE = re.compile(r"Page \d+ of \d+\s*\n(.+?)\s*\nInvoice Number", re.MULTILINE)
_CH11_FMTC_DATE_RE = re.compile(r"Invoice Date\s+([A-Za-z]+)\s+(\d{1,2}),\s*(\d{4})")
_CH11_FMTC_ITEM_RE = re.compile(
    r"^(?P<desc>[A-Za-z][A-Za-z0-9 \-/]*?)\s+" + _CH11_NUM + r"\s+\S+\s+" + _CH11_NUM +
    r"\s+CNY\s+(?P<amt>" + _CH11_NUM + r")\s+CN VAT\s+\d+%\s+\d+\s+(?P<vat>" + _CH11_NUM + r")\s+" +
    _CH11_NUM + r"\s*$"
    # 格式 C 也有最低消費兩行格式：這一行沒有單價/CNY/金額，直接接「CN VAT」
    # 稅額，實際金額改在下一行「Min. Quantity Price」印出 (2026-12-27 樣本
    # 7006546758 確認：漏抓這兩個品項，金額勾稽對不上)。
    r"|^(?P<desc2>[A-Za-z][A-Za-z0-9 \-/]*?)\s+" + _CH11_NUM + r"\s+\S+\s+CN VAT\s+\d+%\s+\d+\s+" +
    r"(?P<vat2>" + _CH11_NUM + r")\s*\n"
    r"Min\.\s*Quantity\s*Price\s+" + _CH11_NUM + r"\s+CNY\s+(?P<amt2>" + _CH11_NUM + r")\s*$",
    re.MULTILINE)
_CH11_FMTC_HEADER_NA_FIELDS = (
    "order_no", "mbl_no", "shipper", "bl_no", "port_of_loading", "port_of_discharge",
    "volume", "vessel", "container_no", "onboard_date", "arrive_date")


def _parse_ch11_format_c(text: str) -> Dict:
    header: Dict[str, Optional[str]] = {
        "supplier": _CH11_BASE_SUPPLIER,
        "invoice_no": _search(r"Invoice Number\s+(\S+)", text),
        "bl_no": _search(r"Document reference\s+(\S+)", text),
    }
    consignee_m = _CH11_FMTC_CONSIGNEE_RE.search(text)
    header["consignee"] = consignee_m.group(1).strip() if consignee_m else None
    date_m = _CH11_FMTC_DATE_RE.search(text)
    header["invoice_date"] = _format_date_en_from_month_name(
        date_m.group(2), date_m.group(1), date_m.group(3)) if date_m else None
    for key in _CH11_FMTC_HEADER_NA_FIELDS:
        if header.get(key) is None:
            header[key] = "N/A"

    items: List[Dict] = []
    for item_m in _CH11_FMTC_ITEM_RE.finditer(text):
        desc = (item_m.group("desc") or item_m.group("desc2")).strip()
        amt = (item_m.group("amt") or item_m.group("amt2")).replace(",", "")
        vat = (item_m.group("vat") or item_m.group("vat2")).replace(",", "")
        items.append({"description": desc, "amount": float(amt), "vat": float(vat)})
    return {"header": header, "items": items or [{"description": None, "amount": None, "vat": None}]}


def _ch11_grand_total(text: str) -> Optional[float]:
    if "马士基物流" in text and "开票日期" in text:
        return china_vat_invoice_grand_total(text)
    if "Total Payable Amount" in text:
        m = _search(r"Total Payable Amount\s+CNY\s+(" + _CH11_NUM + r")", text)
        return float(m.replace(",", "")) if m else None
    m = _search(r"Amount Due\s+(" + _CH11_NUM + r")", text)
    return float(m.replace(",", "")) if m else None


def _ch11_pages(pdf_path: str) -> List[str]:
    """使用者把好幾張獨立的格式 A 發票合併掃描/匯出成一份 PDF 時 (檔名常見
    「丹马士」，沒有照單張發票命名，2026-12-27 樣本確認)，同一張發票可能
    跨 2 實體頁 (Page 1/Page 2，Page 2 頁首會重印一次同樣的「INVOICE 號碼」
    標頭)；multi_page=True 預設逐頁各自呼叫 detect/parse (見 register_supplier()
    page_text 說明)，要先把同一張發票的頁面接成一段，parse_ch11() 才不會把
    下一張發票的費用明細誤併進這一張，也不會漏算。絕大多數檔案只有一張
    發票 (標頭只出現 1 次，或出現 2 次但號碼相同)，這種情況維持原本行為，
    整份文字當一頁回傳。

    使用者掃描檔還會把同一張發票的同一實體頁重複掃兩次 (逐字一模一樣，
    2026-12-27 樣本 5547645511 確認：3 頁裡前 2 頁內容完全相同)。這種重複頁
    的「INVOICE 號碼」不會變，會被當成同一張發票的續頁併在一起，導致整段
    文字 (含費用明細) 重複一次、品項被算兩次。先丟掉逐字重複的實體頁，
    再做上面的標頭切分。"""
    pages = extract_pages_from_pdf(pdf_path)
    deduped_pages: List[str] = []
    seen_pages: set = set()
    for p in pages:
        norm = p.strip()
        if norm in seen_pages:
            continue
        seen_pages.add(norm)
        deduped_pages.append(p)
    full = "\n".join(deduped_pages)
    starts = list(_CH11_INVOICE_HEAD_RE.finditer(full))
    if len(starts) <= 1:
        return [full]
    docs: List[str] = []
    doc_start = starts[0].start()
    current_inv = starts[0].group(1)
    for m in starts[1:]:
        inv = m.group(1)
        if inv != current_inv:
            docs.append(full[doc_start:m.start()])
            doc_start = m.start()
            current_inv = inv
    docs.append(full[doc_start:])
    return docs


register_supplier(
    "CH11", "马士基物流（上海）有限公司", detect_ch11, parse_ch11,
    extract_grand_total=_ch11_grand_total,
    multi_page=True, page_text=_ch11_pages,
)


# ===========================================================================
# 供應商 CH20：MOL CONSOLIDATION SERVICE LTD. (深圳分公司 CNY DEBIT NOTE /
# 香港 INVOICE HKD)，幣別不同分成 2 個供應商代號 (使用者規則文件確認)
# ===========================================================================
#
# 深圳版 (CH20) DEBIT NOTE 跟香港版 (CH20_HKD) INVOICE 版面不同、欄位標籤
# 不同、品項欄位數也不同，各寫各的 parse，detect 用公司名稱後面有沒有
# 「SHENZHEN BRANCH」分流。兩邊都是雙欄合併版面 (pdfplumber 把左右兩欄疊成
# 一行)，欄位值常跟下一個欄位的標籤黏在同一行，各欄位分別用該欄位後面
# 緊接的下一個已知標籤當終止點。
# Price Per Unit 偶爾印成 ".500" (小數點前沒有 0)，原本 [\d,]+ 強制要求小數點
# 前至少一位數字，這種列整列比對失敗 (OTHER HKD .500 KG ...)，漏抓該品項。
_CH20_NUM_RE = r"(?:[\d,]+(?:\.\d+)?|\.\d+)"


def _ch20_ymd(raw: Optional[str]) -> Optional[str]:
    """'2026-10-30' (yyyy-mm-dd) -> 'DD Mon YYYY'，統一跟其他供應商的日期
    格式一致，normalize_value() 才比對得起來 (純文字的 ISO 日期格式沒有
    另外的比對分支)。"""
    if not raw:
        return None
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})", raw)
    return _format_date_en(m.group(3), m.group(2), m.group(1)) if m else None


def _ch20_mdy(raw: Optional[str]) -> Optional[str]:
    """'09-28-2026' (mm-dd-yyyy) -> 'DD Mon YYYY'，同上。"""
    if not raw:
        return None
    m = re.match(r"(\d{2})-(\d{2})-(\d{4})", raw)
    return _format_date_en(m.group(2), m.group(1), m.group(3)) if m else None


def detect_ch20_sz(text: str) -> bool:
    return "MOL CONSOLIDATION SERVICE LTD" in text and "SHENZHEN BRANCH" in text and "DEBIT NOTE" in text


def detect_ch20_hk(text: str) -> bool:
    return ("MOL CONSOLIDATION SERVICE LTD" in text and "SHENZHEN BRANCH" not in text
            and "Invoice Number" in text)


_CH20_SZ_VOLUME_RE = re.compile(
    r"\((?P<pkg>\d+)\s*Packages?/\s*(?P<kg>[\d.]+)\s*\(KGS\)/\s*(?P<m3>[\d.]+)\s*\(M3\)\)")
# 品項列有兩種版面：
#   一般列 (同幣別)：DOC Fee 500.00 B/L 1.00 CNY 500.00
#   外幣換算列 (Original Currency 不是空白，或 Payable Currency 不是 CNY)：
#     ENS USD 35.00 B/L 1.00 35.00 CNY 724.93 % 253.73
#     Port Security Fee CNY 4.27 CBM 3.99 17.05 HKD 114.90 % 19.59
#   兩種幣別代碼都用 [A-Z]{3} 泛指 (曾經寫死 CNY，漏抓 USD/HKD 列，
#   金額稽核因此對不上，誤判信心「低」)。實際金額一律是行尾最後一個數字：
#   有 "% 數字" 時取 "%" 後面那個，沒有就取 Payable Currency 後面那個。
#   欄位間一律用 [ \t]+ (不用 \s+)：\s 含換行，曾經讓表頭列跨行吃掉下一列的
#   品項 (表頭列沒有數字，靠 \s+ 跨行接上 THC 這種剛好 3 碼大寫字母的品項
#   名當成假幣別，整列被誤判成表頭的金額)。
_CH20_SZ_ITEM_RE = re.compile(
    rf"^(?P<desc>.+?)[ \t]+(?:[A-Z]{{3}}[ \t]+)?{_CH20_NUM_RE}[ \t]+\S+[ \t]+{_CH20_NUM_RE}[ \t]+"
    rf"(?:{_CH20_NUM_RE}[ \t]+)?[A-Z]{{3}}[ \t]+(?P<amt>{_CH20_NUM_RE})"
    rf"(?:[ \t]*%[ \t]*(?P<amt2>{_CH20_NUM_RE}))?[ \t]*$",
    re.MULTILINE)


def parse_ch20_sz(text: str) -> Dict:
    header: Dict[str, Optional[str]] = {
        "supplier": "MOL CONSOLIDATION SERVICE LTD.SHENZHEN BRANCH",
        "consignee": _search(r"TO[：:]\s*(.+?)\s+Issue Date", text),
        "mbl_no": _search(r"MBL#\s*(\S+)", text) or "N/A",
        "vessel": _search(r"VSL/VOY[：:]\s*(.+)", text) or "N/A",
        "port_of_loading": _search(r"Loading Port[：:]\s*(.+)", text) or "N/A",
        "port_of_discharge": _search(r"Destination[：:]\s*(.+)", text) or "N/A",
        "arrive_date": "N/A",
        "shipper": "N/A",
    }
    header["invoice_no"] = _search(r"Invoice#\s*/\s*Job#[：:]\s*(\S+)", text)
    header["invoice_date"] = _ch20_ymd(_search(r"Issue Date[：:]\s*(\d{4}-\d{2}-\d{2})", text))
    job_m = re.search(r"Invoice#\s*/\s*Job#[：:]\s*\S+\s*\n(?:.*\s)?(\S+)\s*$", text, re.MULTILINE)
    header["order_no"] = job_m.group(1) if job_m else "N/A"
    header["onboard_date"] = _ch20_ymd(_search(r"\bETD\s+(\d{4}-\d{2}-\d{2})", text)) or "N/A"
    header["bl_no"] = _search(r"FCR#[：:]\s*(\S+)", text) or "N/A"

    vol_m = _CH20_SZ_VOLUME_RE.search(text)
    header["volume"] = (f"{vol_m.group('pkg')} PKGS / {vol_m.group('kg')} KGS / {vol_m.group('m3')} CBM"
                         if vol_m else "N/A")
    containers = re.findall(r"CNTR#\s*([A-Z]{4}\d{7})", text)
    header["container_no"] = ", ".join(containers) if containers else "N/A"

    items: List[Dict] = []
    for m in _CH20_SZ_ITEM_RE.finditer(text):
        desc = m.group("desc").strip()
        if desc in ("Charge Details", "Total CNY") or desc.startswith("Note"):
            continue
        amt = m.group("amt2") or m.group("amt")
        items.append({"description": desc, "amount": float(amt.replace(",", "")), "vat": None})
    return {"header": header, "items": items or [{"description": None, "amount": None, "vat": None}]}


def _ch20_sz_grand_total(text: str) -> Optional[float]:
    # Total 後面的幣別通常是 CNY，但部分帳單整張换算成 HKD 結算 (Total HKD)，
    # 幣別代碼不寫死，才抓得到總額。
    total = _search(r"Total\s+[A-Z]{3}\s+([\d,]+\.?\d*)", text)
    return float(total.replace(",", "")) if total else None


register_supplier(
    "CH20", "MOL CONSOLIDATION SERVICE LTD.SHENZHEN BRANCH", detect_ch20_sz, parse_ch20_sz,
    extract_grand_total=_ch20_sz_grand_total,
)


_CH20_HK_RIGHT_LABELS = (
    "Invoice Number", "Job Number", "Vessel Name", "Voyage Number",
    "POL/POD", "ETD/ETA", "FCR Number", "Contact", "OBL Number",
)
_CH20_HK_RIGHT_CUT_RE = re.compile(r"\s+(?:" + "|".join(_CH20_HK_RIGHT_LABELS) + r")\s*:.*$")
_CH20_HK_ADDRESS_RE = re.compile(r"^(?:\d|UNIT\b|NOS\.|NO\.)", re.IGNORECASE)
_CH20_HK_VOLUME_RE = re.compile(
    r"\((?P<pkg>\d+)\s*Packages?/\s*(?P<kg>[\d.]+)\s*\(KGS\)/\s*(?P<m3>[\d.]+)\s*\(M3\)\)")
# 品項列有兩種版面：
#   一般列 (HKD 計價)：CFS CHARGE HKD 220.000 M3 17.486 M3 3846.92 3846.92
#   外幣換算列 (Curr 不是 HKD，多一段 "匯率代號 匯率" 再接 Invoice Amount)：
#     AMS USD 30.000 BL 1.000 BL 30.00 M 7.850 235.50
#   曾經寫死 Curr 欄一定是 "HKD"，USD 列整列沒比對到，Invoice Amount 漏抓，
#   金額稽核因此對不上，誤判信心「低」。Curr 欄改用 [A-Z]{3} 泛指任何幣別；
#   最後一個數字固定是 Invoice Amount (沒有換算時，M/D 欄跟 Invoice Amount
#   欄數字相同，照抓最後一個即可)。
#   欄位間一律用 [ \t]+ (不用 \s+)：理由同 _CH20_SZ_ITEM_RE 上面的註解，
#   避免表頭列跨行吃掉下一個品項列。
_CH20_HK_ITEM_RE = re.compile(
    rf"^(?P<desc>.+?)[ \t]+[A-Z]{{3}}[ \t]+{_CH20_NUM_RE}[ \t]+\S+[ \t]+{_CH20_NUM_RE}[ \t]+\S+[ \t]+{_CH20_NUM_RE}[ \t]+"
    rf"(?:[A-Z][ \t]+{_CH20_NUM_RE}[ \t]+)?(?P<amt>{_CH20_NUM_RE})[ \t]*$",
    re.MULTILINE)


def _ch20_hk_consignee(text: str) -> Optional[str]:
    to_idx = text.find("TO:")
    job_idx = text.find("Job Number")
    if to_idx == -1 or job_idx == -1:
        return None
    block = text[to_idx + 3:job_idx]
    names = []
    for line in block.split("\n")[1:]:
        cleaned = _CH20_HK_RIGHT_CUT_RE.sub("", line).strip()
        if not cleaned:
            continue
        if _CH20_HK_ADDRESS_RE.match(cleaned):
            break
        names.append(cleaned)
    return " ".join(names) or None


def parse_ch20_hk(text: str) -> Dict:
    header: Dict[str, Optional[str]] = {
        "supplier": "MOL CONSOLIDATION SERVICE LTD.",
        "consignee": _ch20_hk_consignee(text),
        "order_no": _search(r"Job Number\s*:\s*(\S+)", text) or "N/A",
        "bl_no": _search(r"FCR Number\s*:\s*(\S+)", text) or "N/A",
        "mbl_no": _search(r"OBL Number\s*:\s*(\S+)", text) or "N/A",
        "shipper": "N/A",
    }
    header["invoice_no"] = _search(r"Invoice Number\s*:\s*(\S+)", text)
    header["invoice_date"] = _ch20_mdy(_search(r"(?<!/)\bDate\s*:\s*(\d{2}-\d{2}-\d{4})", text))

    vessel = _search(r"Vessel Name\s*:\s*(.+)", text)
    voyage = _search(r"Voyage Number\s*:\s*(\S+)", text)
    header["vessel"] = f"{vessel} / {voyage}" if vessel and voyage else (vessel or "N/A")

    pol_pod_m = re.search(r"POL/POD\s*:\s*(.+?)/(.+?)\s*$", text, re.MULTILINE)
    header["port_of_loading"] = pol_pod_m.group(1) if pol_pod_m else "N/A"
    header["port_of_discharge"] = pol_pod_m.group(2) if pol_pod_m else "N/A"

    etd_eta_m = re.search(r"ETD/ETA\s*:\s*(\d{2}-\d{2}-\d{4})/(\d{2}-\d{2}-\d{4})", text)
    header["onboard_date"] = _ch20_mdy(etd_eta_m.group(1)) if etd_eta_m else "N/A"
    header["arrive_date"] = _ch20_mdy(etd_eta_m.group(2)) if etd_eta_m else "N/A"

    vol_m = _CH20_HK_VOLUME_RE.search(text)
    header["volume"] = (f"{vol_m.group('pkg')} PKGS / {vol_m.group('kg')} KGS / {vol_m.group('m3')} CBM"
                         if vol_m else "N/A")
    containers = re.findall(r"CNTR#\s*([A-Z]{4}\d{7})", text)
    header["container_no"] = ", ".join(containers) if containers else "N/A"

    items: List[Dict] = []
    for m in _CH20_HK_ITEM_RE.finditer(text):
        desc = m.group("desc").strip()
        if desc.startswith("Charge/Detail"):
            continue
        items.append({"description": desc, "amount": float(m.group("amt").replace(",", "")), "vat": None})
    return {"header": header, "items": items or [{"description": None, "amount": None, "vat": None}]}


def _ch20_hk_grand_total(text: str) -> Optional[float]:
    # 幣別代碼不寫死 HKD：理由同 _ch20_sz_grand_total() 的註解，帳單可能換算
    # 成其他幣別結算。
    total = _search(r"[A-Z]{3}\s+([\d,]+\.\d+)\s*\n\s*Say:", text)
    return float(total.replace(",", "")) if total else None


register_supplier(
    "CH20_HKD", "MOL CONSOLIDATION SERVICE LTD.", detect_ch20_hk, parse_ch20_hk,
    extract_grand_total=_ch20_hk_grand_total,
)


# ===========================================================================
# 供應商 CH21：DSV AIR & SEA LTD. (香港，CargoWise 版 INVOICE，HKD)
# ===========================================================================
#
# 版面：可編輯 PDF，1 檔 1 張發票，可能印成 2 頁 ("Page 1 of 2"/"Page 2 of
# 2")：第 1 頁最後有「Continued Over…」，第 2 頁重印表頭後直接接「TOTAL
# CHARGES」(費用列全部在第 1 頁，第 2 頁不用額外處理)。空運出口、海運進口
# 共用同一套版面 (空運是 FLIGHT/MAWB/HAWB，海運是 VESSEL/OCEAN BL/HOUSE
# BL；海運版這一行常常整行字元交錯亂碼，Vessel 固定留 N/A，不勉強拆)。
#
# CHARGES 表格金額換行時，金額欄有時貼在說明第 1 行行尾，有時貼到續行開頭
# (兩種都遇到過，例如 "THC...Greater of (Min Rate HKD 220.00" 下一行
# "220.00, 50.5 Kilogram(s)…"，220.00 是金額還是說明裡的數字，兩個樣本剛好
# 相反)，純文字擷取分不出來。改用 pdfplumber 的字座標：同一視覺列裡，x0
# 落在頁面右側 1/4 的字算金額欄，其餘接回說明欄；沒有金額欄的列是續行，接
# 在前一筆後面 (見 _ch21_rebuild_charges()，2026-12-27 CH21 樣本)。
#
# B/L NO./MBL：ORIGIN 那一行表頭的「上一行」最後 1 個號碼是 B/L NO.、倒數
# 第 2 個是 MBL，不管上一行本身乾不乾淨 (海運版即使欄名那一行亂碼，資料列
# 通常還是乾淨的)。
#
# Container No. 只在 CONTAINERS 區塊抓 (不整份文字搜尋，SHIPMENT 號格式跟
# 貨櫃號不同但容易混淆，使用者修改說明特別交代)。
#
# Shipper 來源是「SHIPPER CONSIGNEE」表頭下一行 (左欄 Shipper、右欄另一個
# Consignee 兩欄沒有分隔符號合併成一行)，多半跟左上角 Bill to (CONSIGNEE
# 欄) 同一家公司，用這個已知值當字首比對；不是同一家時退回已知託運人清單
# (隨新樣本擴充，見 _CH21_KNOWN_SHIPPER_PREFIXES)，都比對不到才照抄整行
# (不完美但不會爆掉)。

_CH21_SUPPLIER = "DSV AIR & SEA LTD."
_CH21_AMOUNT_COL_RATIO = 0.75  # CargoWise 固定版面，金額欄落在頁面右側約 1/4


def detect_ch21(text: str) -> bool:
    upper = text.upper()
    return "DSV AIR & SEA" in upper and "CHARGES IN HKD" in upper


def _ch21_num(value: Optional[str]) -> Optional[float]:
    if not value:
        return None
    try:
        return float(value.replace(",", ""))
    except ValueError:
        return None


def _ch21_rebuild_charges(page) -> Optional[str]:
    """把這一頁的 CHARGES 表格重組成『一項一行、金額在行尾』(見上方說明)，
    回傳 None 表示這頁沒有 CHARGES 表格。"""
    threshold = page.width * _CH21_AMOUNT_COL_RATIO
    words = sorted(page.extract_words(), key=lambda w: (w["top"], w["x0"]))
    row_groups: List[list] = []
    for w in words:
        if row_groups and w["top"] - row_groups[-1][0]["top"] <= 2.0:
            row_groups[-1].append(w)
        else:
            row_groups.append([w])
    rows = []
    for group in row_groups:
        group.sort(key=lambda w: w["x0"])
        desc = " ".join(w["text"] for w in group if w["x0"] < threshold).strip()
        amt = " ".join(w["text"] for w in group if w["x0"] >= threshold).strip()
        rows.append((desc, amt))
    started = False
    items: List[list] = []
    for desc, amt in rows:
        if not started:
            if desc.startswith("DESCRIPTION"):
                started = True
            continue
        if not desc and not amt:
            continue
        if desc.startswith("TOTAL CHARGES") or desc.startswith("Continued Over"):
            break
        if amt:
            items.append([desc, amt])
        elif items:
            items[-1][0] = f"{items[-1][0]} {desc}"
    return "\n".join(f"{d} {a}" for d, a in items) if items else None


def _ch21_pages(pdf_path: str) -> List[str]:
    """逐頁文字：CHARGES 表格那一段換成座標重組的版本 (見
    _ch21_rebuild_charges())，其餘欄位仍用預設文字擷取，不受影響。"""
    import pdfplumber

    pages = extract_pages_from_pdf(pdf_path)
    with pdfplumber.open(pdf_path) as pdf:
        for i, page in enumerate(limited_pages(pdf)):
            if i >= len(pages):
                break
            text = pages[i]
            header_m = re.search(r"DESCRIPTION IN HKD\s+CHARGES IN HKD\s*\n", text)
            if not header_m:
                continue
            stop_m = re.search(r"\n\s*(?:TOTAL CHARGES|Continued Over)", text[header_m.end():])
            if not stop_m:
                continue
            rebuilt = _ch21_rebuild_charges(page)
            if rebuilt is None:
                continue
            stop_abs = header_m.end() + stop_m.start()
            pages[i] = text[:header_m.end()] + rebuilt + text[stop_abs:]
    return pages


_CH21_INVOICE_NO_RE = re.compile(r"(?m)^INVOICE\s+(HK\S+)\s*$")
_CH21_DATE_LINE_RE = re.compile(
    r"(?m)^(?P<consignee>.+?)\s+INVOICE DATE\s+(?P<date>\d{1,2}-[A-Za-z]{3}-\d{2,4})")
_CH21_SHIPMENT_RE = re.compile(r"SHIPMENT\s+(\S+)")
_CH21_AIR_HEADER_RE = re.compile(r"FLIGHT\s*/\s*DATE\s*&\s*REFERENCE")
_CH21_ORIGIN_PREV_RE = re.compile(r"(?m)^(?P<prev>.+)\nORIGIN\s+ETD\s+DESTINATION\s+ETA")
_CH21_ORIGIN_DATA_RE = re.compile(
    r"ORIGIN\s+ETD\s+DESTINATION\s+ETA\s*\n"
    r"(?P<pol>[A-Z]{3,5}\s*=\s*.+?)\s+(?P<etd>\d{1,2}-[A-Za-z]{3}-\d{2,4})\s+"
    r"(?P<pod>[A-Z]{3,5}\s*=\s*.+?)\s+(?P<eta>\d{1,2}-[A-Za-z]{3}-\d{2,4})\s*$",
    re.MULTILINE)
_CH21_VOLUME_RE = re.compile(
    r"(?P<weight>[\d.]+\s*KG)\s+(?P<volume>[\d.]+\s*M3)\s+(?P<cw>[\d.]+\s*KG)\s+(?P<pkg>\d+\s*\S+)")
_CH21_CONTAINERS_RE = re.compile(r"(?m)^CONTAINERS\s*\n(?P<line>[^\n]*)")
_CH21_SHIPPER_RE = re.compile(r"SHIPPER\s+CONSIGNEE\s*\n(?P<line>[^\n]*)")
# 已知託運人 (Shipper 跟左上 Bill to 不同一家時用)，隨新樣本擴充：
_CH21_KNOWN_SHIPPER_PREFIXES = (
    "UNITS BRASIL COMERCIO INDUSTRIA REPRESENTACOES",
)
_CH21_CHARGES_BLOCK_RE = re.compile(
    r"DESCRIPTION IN HKD\s+CHARGES IN HKD\s*\n(?P<block>.*?)\n\s*(?:TOTAL CHARGES|Continued Over)",
    re.DOTALL)
_CH21_ITEM_RE = re.compile(r"^(?P<desc>.+?)\s+(?P<amt>[\d,]+\.\d{2})$")


def _ch21_vessel(prev_line: Optional[str], is_air: bool) -> Optional[str]:
    """空運版 Vessel＝FLIGHT / DATE (ORIGIN 上一行的前 2 段)；海運版固定
    N/A (VESSEL/OCEAN BL/HOUSE BL 那一行常整行字元交錯亂碼，見上方說明)。"""
    if not is_air or not prev_line:
        return None
    parts = prev_line.split("/")
    if len(parts) < 2:
        return None
    return f"{parts[0].strip()} / {parts[1].strip()}"


def _ch21_items(text: str) -> List[Dict]:
    block_m = _CH21_CHARGES_BLOCK_RE.search(text)
    if not block_m:
        return []
    items: List[Dict] = []
    for line in block_m.group("block").splitlines():
        line = line.strip()
        if not line:
            continue
        m = _CH21_ITEM_RE.match(line)
        if m:
            items.append({"description": m.group("desc").strip(), "amount": _ch21_num(m.group("amt"))})
    return items


def _ch21_total(text: str) -> Optional[float]:
    return _ch21_num(_search(r"SUBTOTAL\s+([\d,]+\.\d{2})", text))


def parse_ch21(text: str) -> Dict:
    inv_no_m = _CH21_INVOICE_NO_RE.search(text)
    date_m = _CH21_DATE_LINE_RE.search(text)
    shipment_m = _CH21_SHIPMENT_RE.search(text)
    route_m = _CH21_ORIGIN_DATA_RE.search(text)
    prev_m = _CH21_ORIGIN_PREV_RE.search(text)
    is_air = bool(_CH21_AIR_HEADER_RE.search(text))

    bl_no = mbl_no = None
    if prev_m:
        tokens = prev_m.group("prev").split()
        if tokens:
            bl_no = tokens[-1]
        if len(tokens) >= 2:
            mbl_no = tokens[-2]

    vol_m = _CH21_VOLUME_RE.search(text)
    containers_m = _CH21_CONTAINERS_RE.search(text)
    containers = (", ".join(re.findall(r"[A-Z]{4}\d{7}", containers_m.group("line")))
                  if containers_m else None)

    consignee = date_m.group("consignee").strip() if date_m else None
    shipper_m = _CH21_SHIPPER_RE.search(text)
    shipper = None
    if shipper_m:
        line = shipper_m.group("line").strip()
        if consignee and line.startswith(consignee):
            shipper = consignee
        else:
            shipper = next((p for p in _CH21_KNOWN_SHIPPER_PREFIXES if line.startswith(p)), line)

    header = {
        "invoice_no": inv_no_m.group(1) if inv_no_m else None,
        "invoice_date": _dsv_parse_date(date_m.group("date")) if date_m else None,
        "supplier": _CH21_SUPPLIER,
        "consignee": consignee,
        "order_no": shipment_m.group(1) if shipment_m else "N/A",
        "arrive_date": _dsv_parse_date(route_m.group("eta")) if route_m else None,
        "onboard_date": _dsv_parse_date(route_m.group("etd")) if route_m else None,
        "bl_no": bl_no,
        "mbl_no": mbl_no or "N/A",
        "port_of_loading": route_m.group("pol").strip() if route_m else None,
        "port_of_discharge": route_m.group("pod").strip() if route_m else "N/A",
        "volume": (f"{vol_m.group('pkg')} / {vol_m.group('weight')} / {vol_m.group('volume')} / "
                   f"CW {vol_m.group('cw')}") if vol_m else "N/A",
        "vessel": _ch21_vessel(prev_m.group("prev") if prev_m else None, is_air) or "N/A",
        "container_no": containers or "N/A",
        "shipper": shipper,
    }
    items = _ch21_items(text) or [{}]
    return {"header": {}, "items": [{**header, **it} for it in items]}


register_supplier(
    "CH21", _CH21_SUPPLIER,
    detect_ch21, parse_ch21,
    extract_total=_ch21_total,
    page_text=_ch21_pages,
)


# ===========================================================================
# 供應商 CH23：裕元物流有限公司 Yue Yuen Logistics Limited (香港，Excel 月
# 對帳單，HKD)
# ===========================================================================
#
# 版面：每月 1 份 Excel，每個工作表是 1 張對帳單 (例「2150-報關費」「快遞費」
# 「服務費」)，沒有「發票號」表頭的工作表 (例「工作表1」) 不轉。表頭欄位
# 「發票號｜內容｜(備註)｜廠別｜金額 (HKD)｜(金額 (HKD))」新舊版位置不同，
# 一律依表頭文字找欄 (見 _ch23_header_cols())。
#
# 發票號空白時沿用上一個 (同一張發票好幾筆費用)。Description＝內容，後面
# 接「(進口報關)／(出口報關)」備註：舊版備註在同一列、內容右邊獨立一欄；
# 新版改成單獨一整列 (其他欄全空白)，套用到這張工作表前面已經收集到的全部
# 品項 (兩種都遇到過，見 _ch23_sheet_items())。
#
# 表尾只有金額、沒有發票號與內容的列＝合計 (查核用，不轉)；金額為 0 的列
# 不轉；「Please make cheque…」之後不讀 (匯款資訊)。
#
# 總額稽核 (sheet_totals)：只在同一張工作表全部品項都是「同一個發票號碼」
# 時才做 (例如各「報關費」工作表、快遞費)；同一張工作表混了好幾個不同發票
# 號碼時 (例如「服務費」常見同月好幾張小額發票各開一列)，框架的 sheet_totals
# 以 invoice_no 分組比對，沒有單一發票號碼可以對應這張工作表的合計欄，不勉強
# 稽核 (留白，信心等級照 CLAUDE.md 規則降為「低」，如實反映沒有查核)。

_CH23_SUPPLIER = "裕元物流有限公司 Yue Yuen Logistics Limited"


def detect_ch23(text: str) -> bool:
    # CH05-TRANS WAGON_USD 格式 3 (STATEMENT+INVOICE 工作表) 的 "C/O YUE YUEN
    # LOGISTICS LIMITED" 只是裕元集團當 CONSIGNEE 的地址行，帳單本身是
    # TRANS WAGON 這家貨代開的，不是 CH23 自己的帳單 (2026-12-28)。
    if "TRANS WAGON" in text.upper():
        return False
    return "裕元物流有限公司" in text or "YUE YUEN LOGISTICS LIMITED" in text.upper()


def _ch23_num(value) -> Optional[float]:
    if not value:
        return None
    try:
        return float(str(value).replace(",", ""))
    except ValueError:
        return None


def _ch23_cell(row: list, idx: Optional[int]) -> str:
    if idx is None or idx >= len(row):
        return ""
    val = row[idx]
    return str(val).strip() if val not in (None, "") else ""


def _ch23_header_cols(row: list) -> Optional[Dict[str, int]]:
    """在表頭列裡依文字找「發票號／內容／廠別／金額」各欄位置 (新舊版欄位
    順序不同)。找不到「發票號」就不是表頭列 (回傳 None)。"""
    cols: Dict[str, int] = {}
    for i, cell in enumerate(row):
        text = _ch23_cell(row, i)
        if text == "發票號":
            cols["invoice"] = i
        elif text == "內容":
            cols["content"] = i
        elif text == "廠別":
            cols["order"] = i
        elif "金額" in text and "amount" not in cols:
            cols["amount"] = i
    if "invoice" not in cols or "content" not in cols:
        return None
    return cols


def _ch23_parse_sheet(rows: list):
    """單一工作表：回傳 (items, total)。items 每筆帶 invoice_no／
    description／amount／order_no；total 是表尾合計欄的值 (抓不到回傳
    None)。沒有「發票號」表頭的工作表回傳 ([], None)。"""
    header_idx = cols = None
    for i, row in enumerate(rows):
        found = _ch23_header_cols(row)
        if found:
            header_idx, cols = i, found
            break
    if cols is None:
        return [], None

    has_note_col = cols.get("order") is not None and cols["order"] - cols["content"] == 2
    current_invoice = None
    items: List[Dict] = []
    total = None
    for row in rows[header_idx + 1:]:
        if _ch23_cell(row, 0).startswith("Please"):
            break
        invoice_cell = _ch23_cell(row, cols["invoice"])
        content_cell = _ch23_cell(row, cols["content"])
        order_cell = _ch23_cell(row, cols.get("order"))
        amount_cell = _ch23_cell(row, cols.get("amount"))

        # 單獨一整列的「(進口報關)／(出口報關)」備註 (其他欄全空白)：套用到
        # 這張工作表前面已經收集到的全部品項 (新版版面)
        if (content_cell.startswith("(") and content_cell.endswith(")")
                and not invoice_cell and not order_cell and not amount_cell):
            for it in items:
                it["description"] = f"{it['description']} {content_cell}"
            continue

        if not content_cell:
            if not invoice_cell and amount_cell:
                total = _ch23_num(amount_cell)  # 合計列 (查核用，不轉)
            continue

        if invoice_cell:
            current_invoice = invoice_cell

        amount = _ch23_num(amount_cell)
        if not amount:
            continue  # 金額為 0／空白不轉

        description = content_cell
        if has_note_col:
            note_cell = _ch23_cell(row, cols["content"] + 1)
            if note_cell:
                description = f"{description} {note_cell}"  # 舊版版面：同一列的備註欄

        items.append({
            "invoice_no": current_invoice or "N/A",
            "description": description,
            "amount": amount,
            "order_no": order_cell or "N/A",
        })
    return items, total


def parse_ch23_sheets(book) -> List[Dict]:
    groups = []
    for name, rows in book.sheets:
        items, _total = _ch23_parse_sheet(rows)
        if not items:
            continue
        # 每筆品項標記來自哪張工作表 (_vt_sheet)：_ch23_totals() 的合計帶
        # "sheet" 鍵，audit_invoice_totals() 要靠這個標記才能把合計對回這
        # 張工作表自己的品項，不然永遠對不到列、稽核被當成「沒有總額可勾
        # 稽」(同 CH09 DSV 的問題，見 extract_utils_streamlit.audit_invoice_
        # totals() 該處說明，2027-01-02 修正)。
        for it in items:
            it["_vt_sheet"] = name
        # consignee 固定 N/A：原帳單只印供應商自己的名字，沒有「集團公司名稱」
        # 欄位可抓，只有「廠別」代碼 (已存進每筆品項的 order_no)。使用者
        # 2027-01-02 確認，已登記進 validation_streamlit.KNOWN_SOURCE_ISSUES
        # ("CH23")，不要為了補這個欄位改擷取規則。
        header = {"invoice_date": "N/A", "supplier": _CH23_SUPPLIER, "consignee": "N/A"}
        groups.append({"header": header, "items": items})
    return groups


def _ch23_totals(book) -> List[Dict]:
    entries = []
    for name, rows in book.sheets:
        items, total = _ch23_parse_sheet(rows)
        if not items or total is None:
            continue
        invoice_nos = {it["invoice_no"] for it in items}
        if len(invoice_nos) == 1:
            entries.append({"invoice_no": next(iter(invoice_nos)), "sheet": name, "total": total})
        else:
            # 同一張工作表混了好幾個發票號碼 (例如「服務費」「快遞費」各廠別
            # 各一筆)，原帳單只印這張表的合計，沒有單一發票的小計。不傳
            # invoice_no，改用 audit_invoice_totals() 的整張工作表勾稽
            # (whole_by_sheet)：涵蓋這張表全部發票一起比對合計，一樣能驗證
            # 到金額，不用強制判定「沒有總額可勾稽」(2027-01-02)。
            entries.append({"sheet": name, "total": total})
    return entries


register_supplier(
    "CH23", _CH23_SUPPLIER,
    detect_ch23, None,
    sheet_parse=parse_ch23_sheets, sheet_totals=_ch23_totals,
)


# ===========================================================================
# CH25-拓領：拓领环球货运代理（北京）有限公司上海分公司 (RMB)
# 東莞寶成內貿陸運對帳單，3 種格式 (同一家供應商，同時註冊 PDF 與 Excel
# 兩種擷取管道，detect_fn 對兩種文字都要認得)：
#   A. Excel「内贸出货账单」：1 個转运单号(B/L)下有多列，只有「車牌＋運輸
#      費用(或卸货费)」的列才轉成 1 筆 (其餘只有 P.O／數量的列不轉，見
#      CH25-拓領_Claude_Code_修改說明.md)。
#   B. PDF「内贸出货对账单」：版面同 A，但 pdftotext 把儲存格拆散、跨行
#      錯位，只能用「車牌 車型 [卸货费] 运输费用」同一行的 regex 撈資料，
#      其餘欄位 (转运单号/P.O/日期) 都是 N/A。
#   C. PDF 电子发票 (普通发票)：規則同 CH10/CH22 共用的 china_vat_invoice_*
#      helper，但這家常見「发票号码/开票日期」留白 (要改用「统一发票监制」
#      章戳號碼/日期)、買賣雙方名稱跟「购/销 名称：」標籤隔了一段印章圖
#      (改用已知供應商名稱切字串取買方)、服務免稅 (税率=免税、税额=***，
#      共用 regex 吃不到數字) —— 這 3 點都是 CH25 專屬狀況，寫本地函式，
#      不改共用 helper (避免影響 CH10/CH11)。
# ===========================================================================
_CH25_SUPPLIER = "拓领环球货运代理（北京）有限公司上海分公司"
# 格式 A/B (內貿對帳單) 本身沒有 CONSIGNEE 欄位，但每一列的「生产商」欄都
# 固定寫「东莞宝成」，跟同一供應商電子發票 (格式 C) 買方欄「东莞宝成鞋业
# 有限公司」一致 (使用者 2027-01-02 確認：CH25 帳單目前全部都是寄給宝成)。
_CH25_CONSIGNEE = "东莞宝成鞋业有限公司"


def detect_ch25(text: str) -> bool:
    return "拓领环球货运代理" in text


def _ch25_num(value) -> Optional[float]:
    if value in (None, ""):
        return None
    try:
        return float(str(value).replace(",", ""))
    except ValueError:
        return None


def _ch25_default_header() -> Dict:
    return {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": _CH25_SUPPLIER,
        "consignee": _CH25_CONSIGNEE, "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "port_of_discharge": "N/A",
        "volume": "N/A", "vessel": "N/A", "container_no": "N/A", "shipper": "N/A",
    }


# ---- 格式 B：PDF「内贸出货对账单」-------------------------------------
# 只認「車牌 車型 [金額1] 金額2」同一行：車牌＝1 個中文字＋英文字母＋
# 4~6 位英數 (例：辽BN6560／鲁H94R44／皖KX6078)，車型＝「N吨车」或「零担」
# (零擔計費，沒有噸數，例：DGF20250425 樣本)。同一台車有牽引車+掛車 2 個
# 車牌時寫成「車牌1/車牌2」(掛車車牌常多一個「挂」字尾，例：
# 「冀A65185/冀A50BA挂」「皖KY2652/皖KSB97挂」)，中間的「/」前後都要認得
# (第 2 個車牌的省份中文字偶爾跟前面隔一個空格，例：「吉JK0798/黑 EM663」)，
# 否則這一整列的金額會完全抓不到 (2027-01-02 樣本確認：CH25「低」最大宗原因)。
_CH25_PLATE_PART = r"[\u4e00-\u9fff]\s?[A-Z][A-Z0-9]{4,6}挂?"
# 零擔 (零擔計費) 簡體「零担」、繁體「零擔」兩種寫法同一份帳單都看過。
_CH25_PLATE_ITEM_RE = re.compile(
    rf"(?P<plate>{_CH25_PLATE_PART}(?:/{_CH25_PLATE_PART})?)\s+(?P<vtype>\d+吨车|零担|零擔)\s+"
    r"(?P<amt1>[\d,]+\.\d{2})(?:\s+(?P<amt2>[\d,]+\.\d{2}))?")
# 扣款/退費列本身沒有車牌，只有「XXX返修 金額」(例：「DGF20251029TC返修
# -1903.00」)；上面的車牌 regex 吃不到，金額會整筆漏掉 (2027-01-02 樣本確認)。
_CH25_DEDUCTION_RE = re.compile(r"^(?P<label>\S*返修\S*)\s+(?P<amt>-?[\d,]+\.\d{2})\s*$", re.MULTILINE)


def _ch25_pdf_statement_items(text: str) -> List[Dict]:
    items: List[Dict] = []
    for m in _CH25_PLATE_ITEM_RE.finditer(text):
        plate, vtype = m.group("plate"), m.group("vtype")
        if m.group("amt2"):
            # 同一行 2 個金額：第 1 個是卸货费，第 2 個才是运输费用
            items.append({"description": f"卸货费（{vtype}）",
                           "amount": _ch25_num(m.group("amt1")), "vessel": plate})
            items.append({"description": f"运输费用（{vtype}）",
                           "amount": _ch25_num(m.group("amt2")), "vessel": plate})
        else:
            items.append({"description": f"运输费用（{vtype}）",
                           "amount": _ch25_num(m.group("amt1")), "vessel": plate})
    for m in _CH25_DEDUCTION_RE.finditer(text):
        items.append({"description": m.group("label"),
                       "amount": _ch25_num(m.group("amt")), "vessel": "N/A"})
    return items


def _ch25_pdf_statement_total(text: str) -> Optional[float]:
    return _ch25_num(_search(r"合\s*计\s*([\d,]+\.\d{2})", text))


def _parse_ch25_pdf_statement(text: str) -> Dict:
    items = _ch25_pdf_statement_items(text) or [{"description": None, "amount": None, "vessel": None}]
    header = _ch25_default_header()
    return {"header": {}, "items": [{**header, **it} for it in items]}


# ---- 格式 C：电子发票 -----------------------------------------------------
# 3 種稅額寫法都看過，從嚴格到寬鬆依序嘗試 (2027-01-02 樣本確認，「低」第二
# 大宗原因：原本只認免税這種，完全沒有「增值税专用发票」(實際稅率) 的規則，
# 整張抓不到任何品項)：
#   1. 跟 CH10/CH22 共用的 china_vat_invoice_items()：「单位 数量 单价 金额
#      税率 税额」欄位齊全，可能不只 1 個品項 (例如拆成多趟運費各一列)。
#   2. 本家「单位 金额 税率% 税额」4 欄簡化版 (數量/單價欄整欄空白，pdftotext
#      吃不到，只剩金額本身)。
#   3. 免税：稅率「免税」、稅額「***」都是文字不是數字，以上兩種 regex 都
#      吃不到數字，這裡額外接住，VAT 固定 None。
_CH25_VAT_EXEMPT_ITEM_RE = re.compile(
    r"^(?P<desc>\*.+?)\s+\S{1,6}\s+-?[\d.]+\s+-?[\d.]+\s+(?P<amt>-?[\d.]+)\s+免税\s+\*+\s*$")
_CH25_VAT_SHORT_ITEM_RE = re.compile(
    r"^(?P<desc>\*.+?)\s+\S{1,6}\s+(?P<amt>-?[\d.]+)\s+\d+%\s+(?P<vat>-?[\d.]+)\s*$")


def _ch25_vat_single_item(text: str, pattern, vat_is_numeric: bool) -> Optional[Dict]:
    """逐行比對 pattern，符合時接上純文字續行 (品項名稱超寬換行)。"""
    lines = [l.strip() for l in text.split("\n")]
    for i, line in enumerate(lines):
        if not line.startswith("*"):
            continue
        m = pattern.match(line)
        if m:
            desc = m.group("desc").strip()
            if i + 1 < len(lines):
                nxt = lines[i + 1]
                if nxt and not re.search(r"\d", nxt) and not nxt.startswith(_CHINA_VAT_INVOICE_STOP_PREFIXES):
                    desc += nxt
            vat = float(m.group("vat")) if vat_is_numeric else None
            return {"description": desc, "amount": float(m.group("amt")), "vat": vat}
    return None


def _ch25_vat_invoice_items(text: str) -> List[Dict]:
    items = china_vat_invoice_items(text)
    if items:
        return items
    short = _ch25_vat_single_item(text, _CH25_VAT_SHORT_ITEM_RE, vat_is_numeric=True)
    if short:
        return [short]
    exempt = _ch25_vat_single_item(text, _CH25_VAT_EXEMPT_ITEM_RE, vat_is_numeric=False)
    if exempt:
        return [exempt]
    return []


# 发票号码／开票日期留白時，改用「统一发票监制」章戳撈號碼跟日期。
_CH25_STAMP_NO_RE = re.compile(r"统一发票监\s*制\s*(\d{15,22})")
_CH25_STAMP_DATE_RE = re.compile(r"国家税务总局\s*(\d{4})年(\d{1,2})月(\d{1,2})日")


def _ch25_vat_invoice_consignee(text: str) -> Optional[str]:
    """「购/销 名称：」標籤跟買賣雙方名稱中間隔了印章圖，直接找含已知
    供應商名稱那一行，取供應商名稱前面的文字當買方 (CONSIGNEE)。"""
    for line in text.splitlines():
        if _CH25_SUPPLIER in line:
            before = line.split(_CH25_SUPPLIER, 1)[0].strip()
            if before:
                return before
    return None


def _parse_ch25_vat_invoice(text: str) -> Dict:
    header = china_vat_invoice_header(text)
    if not header.get("invoice_no"):
        stamp_m = _CH25_STAMP_NO_RE.search(text)
        header["invoice_no"] = stamp_m.group(1) if stamp_m else None
    if not header.get("invoice_date"):
        date_m = _CH25_STAMP_DATE_RE.search(text)
        header["invoice_date"] = (_format_date_en(date_m.group(3), date_m.group(2), date_m.group(1))
                                   if date_m else None)
    if not header.get("consignee"):
        header["consignee"] = _ch25_vat_invoice_consignee(text)
    header["supplier"] = _CH25_SUPPLIER
    merged = {**_ch25_default_header(), **{k: v for k, v in header.items() if v}}
    items = _ch25_vat_invoice_items(text) or [{"description": None, "amount": None, "vat": None}]
    return {"header": {}, "items": [{**merged, **it} for it in items]}


def parse_ch25(text: str) -> Dict:
    if "电子发票" in text or "电⼦发票" in text:
        return _parse_ch25_vat_invoice(text)
    return _parse_ch25_pdf_statement(text)


# 格式 C 電子發票「合 计」列 (不含「价税」2 字，沒有大小寫分行，是未稅小計)：
# 有稅率的版本印成「¥未稅小計 ¥稅額小計」(2 個金額緊鄰，例：「¥165725.62
# ¥14915.30」)，免稅版本印成「¥金額 ***」(第 2 個不是金額)。抓到前者才用
# 第 1 個金額當未稅小計；抓不到 (免稅，或版面被拆成「¥A ¥B」單獨一行、
# 「合 计」另一行) 時，未稅=含稅 (免稅沒有稅額可扣)。以前 extract_total
# 直接回傳「价税合计」(含稅)，免稅單品項剛好未稅=含稅所以沒被抓到錯，
# 但實際稅率 9% 的多品項發票 (格式 C 新版型) 未稅小於含稅，未稅稽核整張
# 被判成 TOTAL_NET_MISMATCH (2027-01-02 樣本確認)。
_CH25_VAT_NET_PAIR_RE = re.compile(r"[¥￥]\s*([\d,]+\.\d{2})\s+[¥￥]\s*([\d,]+\.\d{2})")


def _ch25_vat_net_total(text: str) -> Optional[float]:
    m = _CH25_VAT_NET_PAIR_RE.search(text)
    if m:
        return _ch25_num(m.group(1))
    return china_vat_invoice_grand_total(text)


def _ch25_extract_total(text: str) -> Optional[float]:
    if "电子发票" in text or "电⼦发票" in text:
        return _ch25_vat_net_total(text)
    return _ch25_pdf_statement_total(text)


def _ch25_extract_grand_total(text: str) -> Optional[float]:
    if "电子发票" in text or "电⼦发票" in text:
        return china_vat_invoice_grand_total(text)
    return None


# ---- 格式 A：Excel「内贸出货账单」----------------------------------------
_CH25_XLS_COL_KEYS = {
    "bl": "转运单号", "po": "P.O", "city": "目的", "double": "双数",
    "qty": "实收数量", "cbm": "总体积", "ship_date": "发货日",
    "plate": "车牌", "vtype": "车型", "unload_fee": "卸货费", "freight_fee": "运输费用",
}


def _ch25_xls_header_cols(row: list) -> Optional[Dict[str, int]]:
    cols: Dict[str, int] = {}
    for i, cell in enumerate(row):
        text = str(cell).strip() if cell not in (None, "") else ""
        if not text:
            continue
        for key, kw in _CH25_XLS_COL_KEYS.items():
            if key not in cols and kw in text:
                cols[key] = i
    if "bl" not in cols or "plate" not in cols or "freight_fee" not in cols:
        return None
    return cols


def _ch25_xls_cell(row: list, idx: Optional[int]):
    if idx is None or idx >= len(row):
        return None
    val = row[idx]
    return None if val in (None, "") else val


def _ch25_xls_onboard_date(value) -> Optional[str]:
    """Excel 序列日期 (例如 46342.0，1900 日期系統) -> 'DD Mon YYYY'。"""
    num = _ch25_num(value)
    if num is None:
        return None
    d = datetime(1899, 12, 30) + timedelta(days=num)
    return _format_date_en(d.day, d.month, d.year)


def _ch25_order_no(value) -> Optional[str]:
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip() or None


def _ch25_xls_total(rows: list, cols: Dict[str, int]) -> Optional[float]:
    for row in rows:
        first = _ch25_xls_cell(row, 0)
        if first and re.sub(r"\s+", "", str(first)) in ("合计", "合計"):
            return _ch25_num(_ch25_xls_cell(row, cols.get("freight_fee")))
    return None


def _ch25_xls_parse_sheet(rows: list) -> List[Dict]:
    header_idx = cols = None
    for i, row in enumerate(rows):
        found = _ch25_xls_header_cols(row)
        if found:
            header_idx, cols = i, found
            break
    if cols is None:
        return []
    current_bl = current_date = None
    items: List[Dict] = []
    for row in rows[header_idx + 1:]:
        first = _ch25_xls_cell(row, 0)
        if first and re.sub(r"\s+", "", str(first)) in ("合计", "合計", "小計", "小计"):
            # 「合 计」列本身在運輸費用欄也會印總額數字，跟 _ch25_xls_total()
            # 找的是同一格；沒有這個判斷，放寬後的跳過條件 (見下) 會把這個
            # 總額數字誤轉成一筆假的費用明細 (2027-01-02 樣本確認：sample1
            # 回歸測試多出 1 筆「运输费用」= 總額本身)。後面只剩簽名列，直接結束。
            break
        bl = _ch25_xls_cell(row, cols["bl"])
        if bl:
            current_bl = str(bl).strip()
        ship_date = _ch25_xls_cell(row, cols.get("ship_date"))
        if ship_date:
            current_date = _ch25_xls_onboard_date(ship_date) or current_date
        plate = _ch25_xls_cell(row, cols["plate"])
        unload_amt = _ch25_num(_ch25_xls_cell(row, cols.get("unload_fee")))
        freight_amt = _ch25_num(_ch25_xls_cell(row, cols.get("freight_fee")))
        # 只有 P.O／數量、沒有車牌也沒有金額的列不轉 (見檔案開頭說明)；但有車牌
        # 當列卻沒有金額、金額印在下一個沒有車牌的列 (跨列對不齊)，或扣款/退費列
        # (例如「DGF20251029TC返修」) 本身就沒有車牌，這兩種只要當列有金額就要
        # 轉成 1 筆 (車牌留 N/A)，否則這筆金額會整個漏掉 (2027-01-02 樣本確認)。
        if not plate and not unload_amt and not freight_amt:
            continue
        city = str(_ch25_xls_cell(row, cols.get("city")) or "").strip()
        vtype = str(_ch25_xls_cell(row, cols.get("vtype")) or "").strip()
        qty = _ch25_num(_ch25_xls_cell(row, cols.get("qty")))
        double = _ch25_num(_ch25_xls_cell(row, cols.get("double")))
        cbm = _ch25_xls_cell(row, cols.get("cbm"))
        volume = (f"{int(qty)} 件 / {int(double)} 雙 / {cbm} CBM"
                  if qty is not None and double is not None and cbm not in (None, "") else None)
        order_no = _ch25_order_no(_ch25_xls_cell(row, cols.get("po")))
        for key, label in (("unload_fee", "卸货费"), ("freight_fee", "运输费用")):
            amount = _ch25_num(_ch25_xls_cell(row, cols.get(key)))
            if not amount:
                continue
            items.append({
                "description": f"{label}（{city} {vtype}）".strip(),
                "amount": amount,
                "order_no": order_no or "N/A",
                "onboard_date": current_date or "N/A",
                "bl_no": current_bl or "N/A",
                "volume": volume or "N/A",
                "vessel": str(plate).strip() if plate else "N/A",
            })
    return items


def parse_ch25_sheets(book) -> List[Dict]:
    groups = []
    for _name, rows in book.sheets:
        items = _ch25_xls_parse_sheet(rows)
        if not items:
            continue
        header = _ch25_default_header()
        groups.append({"header": header, "items": items})
    return groups


def ch25_sheet_totals(book) -> List[Dict]:
    entries = []
    for name, rows in book.sheets:
        header_idx = cols = None
        for i, row in enumerate(rows):
            found = _ch25_xls_header_cols(row)
            if found:
                header_idx, cols = i, found
                break
        if cols is None:
            continue
        total = _ch25_xls_total(rows, cols)
        if total is None:
            continue
        entries.append({"invoice_no": None, "sheet": name, "total": total})
    return entries


register_supplier(
    "CH25", _CH25_SUPPLIER,
    detect_ch25, parse_ch25,
    extract_total=_ch25_extract_total, extract_grand_total=_ch25_extract_grand_total,
    sheet_parse=parse_ch25_sheets, sheet_totals=ch25_sheet_totals,
)


# ===========================================================================
# CH26-星珩：广州市星珩物流有限公司 (RMB)
# 東莞寶成內貿陸運對帳單 (版面與 CH25-拓領相近)，2 種格式，都是 Excel：
#   A. 宝成(adidas)对账单：表頭 阿迪达斯转运单号(B/L)｜P.O号(Order No.)｜…｜
#      车牌号码｜车型｜卸货费｜运输费用｜备注。有時後面還接「返修鞋子表」
#      (表頭 日期｜P.O号｜发货地｜目的地｜…｜接货费+送货费｜装/卸费｜运费｜
#      小计运费) 跟表尾文字費用列 (例「12月29日粤R88502压车四天，补压车费
#      2000」)。
#   B. 凯乐石对账单：同格式 A，但 A/B 欄換成 订单号(Order No.)／商品编号
#      (不轉)，沒有转运单号 (B/L 固定 N/A)。
# 「卸货费」「运输费用」(或返修鞋表的「接货费+送货费」「装/卸费」「运费」)
# 各非 0 的費用欄轉 1 列；判斷「一台車的開頭」只看費用欄有沒有值，不是看
# 轉運單號/訂單號有沒有填 (同一個轉運單號下，沒有費用的列只補數量，不是
# 新的一台車，但自己有轉運單號標籤也一樣不算開頭——CH26-星珩_Claude_Code_
# 修改說明.md 確認過的真實樣本行為)。Volume 把「開頭列」加上後面沒有費用
# 的列的 件/雙/CBM 加總。「手续费2.5%」轉 1 列、AMOUNT 是負數。
# ===========================================================================
_CH26_SUPPLIER = "广州市星珩物流有限公司"
# CONSIGNEE：帳單本身沒有「甲方/買方」欄，但「生产商」欄 99% 以上都是
# 「东莞宝成」(少數樣本寫「苏州/天津/宝成」，是同一個寶成集團其他廠區)，
# 整份帳單固定是寶成的內貿陸運對帳單 (見上方類別註解)，統一寫死 CONSIGNEE
# 為「东莞宝成鞋业有限公司」(沿用 CH07 既有標準寫法)，不逐列判斷生产商欄
# (使用者 2027-01-02 確認)。
_CH26_CONSIGNEE = "东莞宝成鞋业有限公司"


def detect_ch26(text: str) -> bool:
    return _CH26_SUPPLIER in text


def _ch26_default_header() -> Dict:
    return {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": _CH26_SUPPLIER,
        "consignee": _CH26_CONSIGNEE, "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "port_of_discharge": "N/A",
        "volume": "N/A", "vessel": "N/A", "container_no": "N/A", "shipper": "N/A",
    }


def _ch26_cell(row: list, idx: Optional[int]):
    if idx is None or idx >= len(row):
        return None
    val = row[idx]
    return None if val in (None, "") else val


def _ch26_date_to_str(value) -> Optional[str]:
    """同一份 Excel 裡，有的日期欄是真正的日期物件 (返修鞋子表的「日期」)，
    有的是 Excel 序列數字 (主表的「发货日」)，兩種都要接住。"""
    if value in (None, ""):
        return None
    if hasattr(value, "year") and hasattr(value, "month") and hasattr(value, "day"):
        return _format_date_en(value.day, value.month, value.year)
    num = _ch25_num(value)
    if num is None:
        return None
    d = datetime(1899, 12, 30) + timedelta(days=num)
    return _format_date_en(d.day, d.month, d.year)


def _ch26_fmt_cbm(value: float) -> str:
    value = round(float(value), 3)
    if value == int(value):
        return str(int(value))
    return str(value)


# 結尾可能多一個單位字「元」(例「...5.97方*20=119.4元」)，不能只認純數字結尾，
# 否則整筆漏抓 (2025年03月樣本確認過，漏抓 119.4 造成金額稽核不符)。
_CH26_TEXT_FEE_RE = re.compile(r"([\d,]+\.?\d*)\s*元?\s*$")
_CH26_TEXT_PLATE_RE = re.compile(r"[\u4e00-\u9fff][A-Z][A-Z0-9]{4,6}")
# 開頭是「扣除/扣减/扣減」代表這筆是扣款，金額要轉負數 (例「扣除8月份纸箱费用
# 383.78」)。2025年08月樣本確認過，沒轉負數會讓金額稽核多算 2 倍差額。
_CH26_DEDUCT_PREFIXES = ("扣除", "扣减", "扣減")


def _ch26_text_fee_item(text: str) -> Optional[Dict]:
    """表尾文字費用列 (例「12月29日赣CC1543压车一天，补压车费500」)：A 欄
    文字含「费」或「补」(補差額，例「补空方短装5.97方*20=119.4元」本身沒有
    「费」字，2025年03月樣本確認過，漏抓會造成金額稽核不符) 且以數字 (可能
    多一個「元」字) 結尾才轉 1 列，Description 照抄原文，AMOUNT 取結尾數字
    (「扣除/扣减/扣減」開頭轉負數)，Vessel 取文字內的車牌 (抓不到就 N/A)。"""
    if "费" not in text and "补" not in text:
        return None
    m = _CH26_TEXT_FEE_RE.search(text)
    if not m:
        return None
    amount = _ch25_num(m.group(1))
    if amount is None:
        return None
    if text.startswith(_CH26_DEDUCT_PREFIXES):
        amount = -amount
    plate_m = _CH26_TEXT_PLATE_RE.search(text)
    return {"description": text, "amount": amount, "vessel": plate_m.group(0) if plate_m else "N/A"}


_CH26_MAIN_HDR_KEYS = {
    "bl": "转运单号", "order_a": "P.O号", "order_b": "订单号",
    "city": "目的", "double": "双数", "qty": "实收数量", "cbm": "总体积",
    "ship_date": "发货日", "plate": "车牌号码", "vtype": "车型",
    "unload_fee": "卸货费", "freight_fee": "运输费用", "note": "备注",
}
_CH26_REPAIR_HDR_KEYS = {
    "date": "日期", "po": "P.O号", "origin": "发货地", "dest": "目的地",
    "double": "双数", "qty": "件数", "cbm": "方数", "plate": "车牌号码",
    "pickup_fee": "接货费", "handle_fee": "装/卸费", "freight_fee2": "运费", "note": "备注",
}
_CH26_STOP_LABELS = ("小計", "小计")
_CH26_TOTAL_LABELS = ("合计", "合計")
_CH26_SIGN_PREFIXES = ("核准", "核對", "核对", "審核")


def _ch26_scan_header_cols(row: list, keys: Dict[str, str]) -> Dict[str, int]:
    cols: Dict[str, int] = {}
    for i, cell in enumerate(row):
        text = str(cell).strip() if cell not in (None, "") else ""
        if not text:
            continue
        for key, kw in keys.items():
            if key not in cols and kw in text:
                cols[key] = i
    return cols


def _ch26_main_header_cols(row: list) -> Optional[Dict[str, int]]:
    cols = _ch26_scan_header_cols(row, _CH26_MAIN_HDR_KEYS)
    if "plate" not in cols or "freight_fee" not in cols:
        return None
    if "bl" not in cols and "order_b" not in cols:
        return None
    return cols


def _ch26_repair_header_cols(row: list) -> Optional[Dict[str, int]]:
    cols = _ch26_scan_header_cols(row, _CH26_REPAIR_HDR_KEYS)
    if "origin" not in cols or "dest" not in cols:
        return None
    return cols


def _ch26_is_repair_header(row: list) -> bool:
    return _ch26_repair_header_cols(row) is not None


def _ch26_main_table_items(rows: list, start_idx: int, cols: Dict[str, int], is_format_b: bool):
    """主表：回傳 (items, 下一個還沒處理的列索引)。也接住表尾的「手续费」列
    (扣減、負數)；遇到返修鞋子表表頭或「合 计」列就停下來交回外層。"""
    order_key = "order_b" if is_format_b else "order_a"
    bl_key = None if is_format_b else "bl"
    items: List[Dict] = []
    group_items: List[Dict] = []
    group_qty = group_double = group_cbm = 0.0
    group_has = False

    def flush():
        nonlocal group_items, group_qty, group_double, group_cbm, group_has
        if group_has and group_items:
            volume = f"{int(round(group_qty))} 件 / {int(round(group_double))} 雙 / {_ch26_fmt_cbm(group_cbm)} CBM"
            for it in group_items:
                it["volume"] = volume
        items.extend(group_items)
        group_items, group_qty, group_double, group_cbm, group_has = [], 0.0, 0.0, 0.0, False

    i = start_idx
    while i < len(rows):
        row = rows[i]
        text0 = str(_ch26_cell(row, 0) or "").strip()
        norm0 = re.sub(r"\s+", "", text0)
        if norm0 in _CH26_STOP_LABELS:
            i += 1
            continue
        if norm0 in _CH26_TOTAL_LABELS:
            break
        if text0.startswith(_CH26_SIGN_PREFIXES):
            i += 1
            continue
        if text0.startswith("手续费"):
            flush()
            amount = _ch25_num(_ch26_cell(row, cols.get("freight_fee")))
            if amount:
                items.append({**_ch26_default_header_item(), "description": f"{text0}（扣減）",
                              "amount": round(-amount, 2)})
            i += 1
            continue
        if _ch26_is_repair_header(row):
            break  # 返修鞋子表表頭：主表到此結束，交回外層處理
        order_val = _ch26_cell(row, cols.get(order_key))
        if not order_val:
            # 沒有訂單號：不是真正的資料列 (不管費用欄位有沒有數字)。
            # 「欄位合計列」(A、B 欄都空白) 的費用欄剛好是整欄加總，有數字也
            # 不能當成一台車——真正的資料列 (開頭或續行) 一定有自己的訂單號。
            if text0:
                text_item = _ch26_text_fee_item(text0)
                if text_item:
                    flush()
                    items.append({**_ch26_default_header_item(), **text_item})
            i += 1
            continue
        fee1 = _ch25_num(_ch26_cell(row, cols.get("unload_fee")))
        fee2 = _ch25_num(_ch26_cell(row, cols.get("freight_fee")))
        qty = _ch25_num(_ch26_cell(row, cols.get("qty"))) or 0.0
        double = _ch25_num(_ch26_cell(row, cols.get("double"))) or 0.0
        cbm = _ch25_num(_ch26_cell(row, cols.get("cbm"))) or 0.0
        if fee1 or fee2:
            flush()
            plate = _ch26_cell(row, cols.get("plate"))
            vtype = str(_ch26_cell(row, cols.get("vtype")) or "").strip()
            city = str(_ch26_cell(row, cols.get("city")) or "").strip()
            note = str(_ch26_cell(row, cols.get("note")) or "").strip()
            ship_date = _ch26_date_to_str(_ch26_cell(row, cols.get("ship_date")))
            bl_no = _ch26_cell(row, cols.get(bl_key)) if bl_key else None
            desc_suffix = " ".join(p for p in (city, vtype, note) if p)
            for fee_val, label in ((fee1, "卸货费"), (fee2, "运输费用")):
                if not fee_val:
                    continue
                group_items.append({
                    "description": f"{label}（{desc_suffix}）" if desc_suffix else label,
                    "amount": round(fee_val, 2),
                    "order_no": str(order_val).strip() if order_val else "N/A",
                    "onboard_date": ship_date or "N/A",
                    "bl_no": str(bl_no).strip() if bl_no else "N/A",
                    "vessel": str(plate).strip() if plate else "N/A",
                    "port_of_loading": "东莞",
                    "port_of_discharge": city or "N/A",
                })
            group_qty, group_double, group_cbm, group_has = qty, double, cbm, True
            i += 1
            continue
        # 有 order_val 但沒有費用：續行，併入目前這台車的材積加總
        group_qty += qty
        group_double += double
        group_cbm += cbm
        i += 1

    flush()
    return items, i


def _ch26_default_header_item() -> Dict:
    return {"order_no": "N/A", "onboard_date": "N/A", "bl_no": "N/A",
            "port_of_loading": "N/A", "port_of_discharge": "N/A", "volume": "N/A", "vessel": "N/A"}


def _ch26_repair_table_items(rows: list, start_idx: int, cols: Dict[str, int]):
    items: List[Dict] = []
    i = start_idx
    while i < len(rows):
        row = rows[i]
        text0 = str(_ch26_cell(row, 0) or "").strip()
        norm0 = re.sub(r"\s+", "", text0)
        if norm0 in _CH26_STOP_LABELS or norm0 in _CH26_TOTAL_LABELS:
            break
        if text0.startswith(_CH26_SIGN_PREFIXES):
            i += 1
            continue
        origin = _ch26_cell(row, cols.get("origin"))
        dest = _ch26_cell(row, cols.get("dest"))
        if not origin and not dest:
            i += 1
            continue
        qty = _ch25_num(_ch26_cell(row, cols.get("qty"))) or 0.0
        double = _ch25_num(_ch26_cell(row, cols.get("double"))) or 0.0
        cbm_val = _ch26_cell(row, cols.get("cbm"))
        plate = _ch26_cell(row, cols.get("plate"))
        note = str(_ch26_cell(row, cols.get("note")) or "").strip()
        date_val = _ch26_date_to_str(_ch26_cell(row, cols.get("date")))
        order_val = _ch26_cell(row, cols.get("po"))
        volume = (f"{int(round(qty))} 件 / {int(round(double))} 雙 / {_ch26_fmt_cbm(_ch25_num(cbm_val) or 0.0)} CBM"
                  if cbm_val not in (None, "") else "N/A")
        origin_s, dest_s = str(origin or "").strip(), str(dest or "").strip()
        route = f"{origin_s}→{dest_s}" if origin_s and dest_s else (origin_s or dest_s)
        desc_suffix = " ".join(p for p in (route, note) if p)
        for key, label in (("pickup_fee", "接货费+送货费"), ("handle_fee", "装/卸费"), ("freight_fee2", "运费")):
            amount = _ch25_num(_ch26_cell(row, cols.get(key)))
            if not amount:
                continue
            items.append({
                "description": f"{label}（{desc_suffix}）" if desc_suffix else label,
                "amount": round(amount, 2),
                "order_no": str(order_val).strip() if order_val else "N/A",
                "onboard_date": date_val or "N/A",
                "bl_no": "N/A",
                "vessel": str(plate).strip() if plate else "N/A",
                "port_of_loading": origin_s or "N/A",
                "port_of_discharge": dest_s or "N/A",
                "volume": volume,
            })
        i += 1
    return items, i


def _ch26_xls_parse_sheet(rows: list) -> List[Dict]:
    header_idx = cols = None
    for i, row in enumerate(rows):
        found = _ch26_main_header_cols(row)
        if found:
            header_idx, cols = i, found
            break
    if cols is None:
        return []
    is_format_b = "order_b" in cols and "bl" not in cols
    items, next_idx = _ch26_main_table_items(rows, header_idx + 1, cols, is_format_b)
    if next_idx < len(rows) and _ch26_is_repair_header(rows[next_idx]):
        repair_cols = _ch26_repair_header_cols(rows[next_idx])
        repair_items, next_idx2 = _ch26_repair_table_items(rows, next_idx + 1, repair_cols)
        items.extend(repair_items)
        # 返修鞋子表後面可能還有「手续费2.5%」列 (12月樣本)，用主表迴圈再掃一次
        trailing_items, _ = _ch26_main_table_items(rows, next_idx2, cols, is_format_b)
        items.extend(trailing_items)
    return items


def parse_ch26_sheets(book) -> List[Dict]:
    groups = []
    for _name, rows in book.sheets:
        items = _ch26_xls_parse_sheet(rows)
        if not items:
            continue
        header = _ch26_default_header()
        groups.append({"header": header, "items": items})
    return groups


def _ch26_xls_total(rows: list, cols: Dict[str, int]) -> Optional[float]:
    for row in rows:
        first = _ch26_cell(row, 0)
        if first and re.sub(r"\s+", "", str(first)) in _CH26_TOTAL_LABELS:
            return _ch25_num(_ch26_cell(row, cols.get("freight_fee")))
    return None


def ch26_sheet_totals(book) -> List[Dict]:
    entries = []
    for name, rows in book.sheets:
        header_idx = cols = None
        for i, row in enumerate(rows):
            found = _ch26_main_header_cols(row)
            if found:
                header_idx, cols = i, found
                break
        if cols is None:
            continue
        total = _ch26_xls_total(rows, cols)
        if total is None:
            continue
        entries.append({"invoice_no": None, "sheet": name, "total": total})
    return entries


register_supplier(
    "CH26", _CH26_SUPPLIER,
    detect_ch26, None,
    sheet_parse=parse_ch26_sheets, sheet_totals=ch26_sheet_totals,
)


# ============================================================
# CH01-均輝 / CH02-萬碩：共用「寶成上高請款明細」寬表範本
# 表頭欄名有錯位 (使用者已確認)，不可依位置信任表頭文字。
# 定位邏輯：逐列掃描找「貨代名稱」欄 (均輝/均辉、万硕/萬碩二字)，
# 以該欄索引 j 往左定位 CHARGE_AMOUNT/稅費/幣別/匯率/人民幣金額；
# 其餘欄位 (MAWB/HOUSE B/L/FLIGHT/FROM/TO/CBM/KG/date/CHARGE ITEM/
# CHARGE CODE) 用固定絕對欄位 (E/F/G/I/J/K/L/O/P/Q)，三份樣本驗證過
# 不受「有無稅費欄」影響。找不到貨代名稱的列 (表頭、小計列、空白列)
# 直接跳過，不需要另外判斷。
# ============================================================

_CH01_SUPPLIER = "均輝國際貨運代理(上海)有限公司"
_CH02_SUPPLIER = "上海萬碩國際貨運代理有限公司"
_CH01_NAMES = ("均輝", "均辉")
_CH02_NAMES = ("万硕", "萬碩")


def _ch0102_default_header(supplier: str) -> Dict:
    return {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": supplier,
        "consignee": "N/A", "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "port_of_discharge": "N/A",
        "volume": "N/A", "vessel": "N/A", "container_no": "N/A", "shipper": "N/A",
    }


def _ch0102_find_forwarder_col(row: list, names) -> Optional[int]:
    for idx, val in enumerate(row):
        if isinstance(val, str):
            v = val.strip()
            if v and any(n in v for n in names):
                return idx
    return None


def _ch0102_has_vat_column(rows: list) -> bool:
    """表頭提示列明確出現「税费」欄名才算有稅費欄 (CH02 10月樣本)；
    沒有這欄的樣本 (CH01、CH02 7月樣本) 一律當沒有稅費。"""
    for row in rows[:3]:
        for val in row:
            if isinstance(val, str) and val.strip() == "税费":
                return True
    return False


def _ch0102_fmt_num(value) -> str:
    """RATE 等保留原始精度的數字 (不四捨五入，只去掉浮點雜訊與多餘的 0)。"""
    try:
        v = float(value)
    except (TypeError, ValueError):
        return str(value)
    s = f"{v:.6f}".rstrip("0").rstrip(".")
    return s if s else "0"


def _ch0102_fmt_money(value) -> str:
    """CHARGE AMOUNT／材積等金額類數字：先四捨五入到 2 位，再去掉多餘的 0。"""
    try:
        v = round(float(value), 2)
    except (TypeError, ValueError):
        return str(value)
    if v == int(v):
        return str(int(v))
    return f"{v:.2f}".rstrip("0").rstrip(".")


def _ch0102_date(value) -> Optional[str]:
    """date 欄三種來源都要接住：CH01 是 Excel 序列數字，
    CH02 是 yyyymmdd 整數，calamine 偶爾也會直接給日期物件。"""
    if value in (None, ""):
        return None
    if hasattr(value, "year") and hasattr(value, "month") and hasattr(value, "day"):
        return _format_date_en(value.day, value.month, value.year)
    num = _ch25_num(value)
    if num is None:
        return None
    if num >= 19000101:
        s = str(int(num))
        if len(s) == 8:
            try:
                return _format_date_en(int(s[6:8]), int(s[4:6]), int(s[:4]))
            except ValueError:
                return None
    d = datetime(1899, 12, 30) + timedelta(days=num)
    return _format_date_en(d.day, d.month, d.year)


def _ch0102_fmt_vol(value) -> str:
    """材積數字 (CBM/KG) 要留到小數 3 位，不能跟金額一樣只留 2 位
    (曾經把 5.564 CBM 四捨五入成 5.56，對不到正確答案)。"""
    v = round(float(value), 3)
    if v == int(v):
        return str(int(v))
    return f"{v:.3f}".rstrip("0").rstrip(".")


def _ch0102_volume(cbm, kg) -> str:
    kg_num = _ch25_num(kg)
    cbm_num = _ch25_num(cbm)
    if cbm_num:
        return f"{_ch0102_fmt_vol(cbm_num)} CBM / {_ch0102_fmt_vol(kg_num or 0)} KG"
    if kg_num is not None:
        return f"{_ch0102_fmt_vol(kg_num)} KG"
    return "N/A"


def _ch0102_parse_rows(rows: list, names, has_vat: bool, use_cbm: bool, use_vessel: bool):
    items = []
    for row in rows:
        j = _ch0102_find_forwarder_col(row, names)
        if j is None or j < (5 if has_vat else 4):
            continue
        rate = _ch25_num(_ch26_cell(row, j - 2)) or 1.0
        rmb_amount = _ch25_num(_ch26_cell(row, j - 1))
        if rmb_amount is None:
            continue
        if has_vat:
            charge_amount = _ch25_num(_ch26_cell(row, j - 5))
            tax = _ch25_num(_ch26_cell(row, j - 4))
        else:
            charge_amount = _ch25_num(_ch26_cell(row, j - 4))
            tax = None
        currency = str(_ch26_cell(row, j - 3) or "RMB").strip()
        charge_item = str(_ch26_cell(row, 15) or "").strip()
        charge_code = str(_ch26_cell(row, 16) or "").strip()
        desc = f"{charge_item} {charge_code}".strip() if charge_code else charge_item
        if currency.upper() != "RMB" and charge_amount is not None:
            desc = f"{desc}（{currency.upper()} {_ch0102_fmt_money(charge_amount)} × {_ch0102_fmt_num(rate)}）"
        if tax:
            vat = round(tax * rate, 2)
            amount = round(rmb_amount - vat, 2)
        else:
            vat = None
            amount = round(rmb_amount, 2)
        mbl = _ch26_cell(row, 4)
        bl = _ch26_cell(row, 5)
        vessel = _ch26_cell(row, 6) if use_vessel else None
        pol = _ch26_cell(row, 8)
        pod = _ch26_cell(row, 9)
        arrive_date = _ch0102_date(_ch26_cell(row, 14))
        volume = _ch0102_volume(_ch26_cell(row, 10) if use_cbm else None, _ch26_cell(row, 11))
        items.append({
            "description": desc,
            "amount": amount,
            "vat": vat,
            "arrive_date": arrive_date or "N/A",
            "bl_no": str(bl).strip() if bl else "N/A",
            "mbl_no": str(mbl).strip() if mbl else "N/A",
            "vessel": str(vessel).strip() if vessel else "N/A",
            "port_of_loading": str(pol).strip() if pol else "N/A",
            "port_of_discharge": str(pod).strip() if pod else "N/A",
            "volume": volume,
        })
    return items


def detect_ch01(text: str) -> bool:
    # "均輝"只有兩個字，可能剛好是別家供應商帳單品項描述裡的倉庫名稱一部分
    # (例如 CH06 港橋美聯某筆品項寫「交均輝倉」，整份 GQ MEI LING 帳單被
    # 誤判成 CH01，2027-01-01 裕祥9月樣本回報「高」但完全沒擷取到任何費用
    # 才查出)。均輝/萬碩共用的航空貨代費用表一定有「MAWB」欄，加這個當
    # 第二道門檻，不要只看兩個字的公司名稱。
    return any(n in text for n in _CH01_NAMES) and "MAWB" in text.upper()


_CJK_SPACE_RE = re.compile(r"(?<=[\u4e00-\u9fff])\s+(?=[\u4e00-\u9fff])")


def _cn_despace(text: str) -> str:
    """中文 OCR (psm 6) 常在每個中文字之間插入空白，比對關鍵字前先去掉
    (不影響數字/英文跟中文字之間的空白)。"""
    return _CJK_SPACE_RE.sub("", text or "")


_CH02_FORMAT_B_SIGNAL = "常温仓储"  # 格式 B 表格蓋了發票章，公司名稱讀不到；
# 用「備註」欄這句固定文字 (這份對帳單樣板每月都有、不隨金額改變) 當簽章。


def detect_ch02(text: str) -> bool:
    if _CH02_B_ITEM_MARK in text:
        # multi_page 逐頁會再呼叫一次 detect()，這時頁面文字已經換成
        # _ch02_scan_pages() 的 psm6 OCR + 標記行，psm6 對格式 B 這頁的「常温
        # 仓储」讀得比 psm3 差 (讀成「常滕忑值」)，改認標記本身就好。
        return True
    t = _cn_despace(text)
    return any(n in t for n in _CH02_NAMES) or _CH02_FORMAT_B_SIGNAL in t


def parse_ch01_sheets(book) -> List[Dict]:
    groups = []
    for _name, rows in book.sheets:
        items = _ch0102_parse_rows(rows, _CH01_NAMES, has_vat=False, use_cbm=False, use_vessel=True)
        if items:
            groups.append({"header": _ch0102_default_header(_CH01_SUPPLIER), "items": items})
    return groups


def ch01_sheet_totals(book) -> List[Dict]:
    """每票最後一列只有人民幣金額的小計列；加總所有小計列當整份檔案的
    金額稽核基準 (沒有發票層級的 invoice_no，只能用整份檔案稽核)。"""
    entries = []
    for name, rows in book.sheets:
        total = 0.0
        found = False
        for row in rows:
            j = _ch0102_find_forwarder_col(row, _CH01_NAMES)
            if j is not None:
                continue
            for val in row:
                num = _ch25_num(val)
                if num:
                    total += num
                    found = True
                    break
        if found:
            entries.append({"invoice_no": None, "sheet": name, "total": round(total, 2)})
    return entries


def parse_ch02_sheets(book) -> List[Dict]:
    groups = []
    for _name, rows in book.sheets:
        has_vat = _ch0102_has_vat_column(rows)
        items = _ch0102_parse_rows(rows, _CH02_NAMES, has_vat=has_vat, use_cbm=True, use_vessel=False)
        if items:
            groups.append({"header": _ch0102_default_header(_CH02_SUPPLIER), "items": items})
    return groups


register_supplier(
    "CH01", _CH01_SUPPLIER,
    detect_ch01, None,
    sheet_parse=parse_ch01_sheets, sheet_totals=ch01_sheet_totals,
)

# ------------------------------------------------------------------------
# CH02 格式 B (進口物流園對帳單) / C (客戶運費確認書)：掃描 PDF，需中文 OCR。
# 預設 eng+vie OCR 對中文表格整頁幾乎是亂碼，交給 extract_pages_from_pdf()
# 內建的中文 OCR 備援先辨識出供應商 (eng+vie 完全認不出任何供應商時才會
# 觸發，見 extract_utils_streamlit.py 的 _ocr_page_text_cn())，這裡 (見
# _ch02_scan_pages()) 再對確認是 CH02 的頁換成 psm=6 中文 OCR 重新辨識一次
# (表格逐列對齊比較準，2026-12-28 實測)。
#
# 格式 B 是一張小表格 (固定 5 個項目：仓储费/进出库操作费+上下车费/核注清单
# +核放单/报关费/文件费)，表格中間常蓋著紅色發票專用章，蓋到「項目」「票數」
# 「天數」三欄，OCR 幾乎讀不出來；「單價」「計價數量M3」「小計」三欄章蓋不到
# (位置分別在最左、章上方、最右)，改成只裁切這三欄各自單獨 OCR (跟解析度
# 無關，用頁面寬度比例定位)。項目名稱改用固定已知順序對應；票數/天數改用
# 小計 ÷ 單價反推 (這張對帳單格式固定，每月同樣 5 項，位置/公式不變，只有
# 單價/數量/金額每月不同)。
# 格式 C 是 multi_page=True (一頁一份「客戶運費確認書」)，表格「幣種/
# 費用明細/單價/總價」逐列讀，AMOUNT=總價。
# ------------------------------------------------------------------------

_CH02_FORMAT_B_LABELS = ["仓储费", "进出库操作费+上下车费", "核注清单+核放单", "报关费", "文件费"]
_CH02_B_ITEM_MARK = "\x01CH02BITEM\x01"
_CH02_B_TOTAL_MARK = "\x01CH02BTOTAL\x01"
_CH02_B_SEP = "\x03"
_CH02_B_COL_FRACTIONS = {
    "unit_price": (0.318, 0.4206),
    "m3": (0.425, 0.49),
    "subtotal": (0.58, 0.665),
}


def _ch02_is_format_c(text: str) -> bool:
    t = _cn_despace(text)
    return "运费确认书" in t or ("费用明细" in t and "总价" in t)


def _ch02_b_col_numbers(page, f0: float, f1: float) -> List[float]:
    """裁切指定欄位的寬度比例區間、高度前 40% (表格所在範圍)，單獨 OCR
    只留這一欄的數字，不受紅色發票章蓋住其他欄的影響。"""
    w, h = page.width, page.height
    img = page.crop((w * f0, 0, w * f1, h * 0.4)).to_image(resolution=400).original
    text = pytesseract.image_to_string(img, lang=_CN_OCR_LANG, config="--psm 6")
    nums = []
    for line in text.splitlines():
        m = re.search(r"(\d+)[.﹒]\s*(\d{2})\b", line)
        if m:
            nums.append(round(float(f"{m.group(1)}.{m.group(2)}"), 2))
    return nums


def _ch02_b_fmt(v: float) -> str:
    """整數不顯示小數 (100.00→100)，有小數的照印 (2.50→2.50，不是 2.5)。"""
    return f"{v:.2f}" if v != int(v) else f"{int(v)}"


def _ch02_b_description(idx: int, label: str, unit_price: float, subtotal: float,
                         m3: Optional[float]) -> Tuple[str, str]:
    """回傳 (Description, Volume)。5 個項目公式固定、位置固定 (idx 0~4)：
    0 仓储费＝單價/立方/天 × M3 × 天數；1 进出库操作费+上下车费＝單價/立方
    (最低收費 400，固定寫法)；2/3 核注清单+核放单／报关费＝單價/票 × 票數；
    4 文件费＝單價/联 (不顯示數量)。天數/票數用小計÷單價反推 (這兩欄被發票
    專用章蓋住，OCR 讀不到)。"""
    up = _ch02_b_fmt(unit_price)
    volume = f"{_ch02_b_fmt(m3)} CBM" if m3 else "N/A"
    if idx == 0 and m3:
        days = round(subtotal / (unit_price * m3)) if unit_price else 0
        return f"{label}（{up}/立方/天 × {_ch02_b_fmt(m3)} M3 × {days} 天）", volume
    if idx == 1:
        return f"{label}（{up}/立方，最低 400）", volume
    if idx in (2, 3):
        tickets = round(subtotal / unit_price) if unit_price else 0
        return f"{label}（{up}/票 × {tickets} 票）", "N/A"
    return f"{label}（{up}/联）", "N/A"


def _ch02_scan_pages(pdf_path: str) -> List[str]:
    pages = extract_pages_from_pdf(pdf_path)
    with pdfplumber.open(pdf_path) as pdf:
        plumber_pages = limited_pages(pdf)
        for i in _scanned_page_indexes(pdf_path):
            if i >= len(pages) or not detect_ch02(pages[i]):
                continue
            psm6_text = _ocr_page_with_psm(pdf_path, i, 6, lang=_CN_OCR_LANG)
            if _ch02_is_format_c(psm6_text):
                # 400dpi 的費用明細表格列讀得準 (中文費用名稱不會錯)，但表頭的
                # 英數字長碼 (提單號碼等) 偶爾把數字看成字母 (例如 6→G)；800dpi
                # 重新 OCR 一次表頭字碼準確率高很多，兩次結果都保留，表頭欄位
                # 優先用 800dpi、抓不到才退回 400dpi (見 _ch02_c_header())，
                # 費用明細/合計仍固定只看 400dpi (見 _ch02_c_items()/_ch02_total())。
                hi_img = plumber_pages[i].to_image(resolution=800).original
                hi_text = pytesseract.image_to_string(hi_img, lang=_CN_OCR_LANG, config="--psm 6")
                pages[i] = psm6_text + "\n" + _CH02_C_HIRES_MARK + "\n" + hi_text
                continue
            page = plumber_pages[i]
            unit_prices = _ch02_b_col_numbers(page, *_CH02_B_COL_FRACTIONS["unit_price"])
            m3s = _ch02_b_col_numbers(page, *_CH02_B_COL_FRACTIONS["m3"])
            subtotals = _ch02_b_col_numbers(page, *_CH02_B_COL_FRACTIONS["subtotal"])
            m3 = m3s[0] if m3s else None
            marker_lines = []
            if len(subtotals) >= 2 and len(unit_prices) >= len(subtotals) - 1:
                grand_total = subtotals[-1]
                for idx, (label, unit_price, subtotal) in enumerate(
                        zip(_CH02_FORMAT_B_LABELS, unit_prices, subtotals[:-1])):
                    desc, volume = _ch02_b_description(idx, label, unit_price, subtotal, m3)
                    marker_lines.append(f"{_CH02_B_ITEM_MARK}{desc}{_CH02_B_SEP}{subtotal}{_CH02_B_SEP}{volume}")
                marker_lines.append(f"{_CH02_B_TOTAL_MARK}{grand_total}")
            pages[i] = psm6_text + "\n" + "\n".join(marker_lines)
    return pages


_CH02_C_HIRES_MARK = "\x01CH02CHI\x01"
_CH02_C_SECTION_RE = re.compile(r"费用明细(.*?)合计", re.DOTALL)
_CH02_C_ITEM_RE = re.compile(r"人民币(.+?)([\d,]+)\.\s*(\d+)")
_CH02_C_BOX_DESC_RE = re.compile(r"^\d*\*?\d+[A-Z]{2,4}$")


def _ch02_c_clean_token(s: str) -> str:
    """去掉 OCR 偶爾插在冒號後面的雜訊字元 (例如「﹕ˇCHENNAI」)，只留第一個
    英數字開始的部分。"""
    return re.sub(r"^[^A-Za-z0-9]+", "", s)


def _ch02_c_amount(int_part: str, dec_part: str) -> float:
    return round(float(f"{int_part.replace(',', '')}.{dec_part}"), 2)


def _ch02_c_num(label: str, text: str) -> Optional[str]:
    """抓 label 後的數字 (OCR 在小數點跟小數之間常多插一個空白，例如
    「8547. 000」)，用 {:g} 去掉多餘的小數尾數 0 (8547.000→8547，5.900→5.9)。
    不能用 _ch02_c_amount() 先四捨五入到小數 2 位再轉字串——那是給金額用的，
    材積 (46.375 CBM) 這樣轉會失真變成 46.38。"""
    m = re.search(re.escape(label) + r"\s*[﹕:]\s*([\d,]+)\.\s*(\d+)", text)
    if not m:
        return None
    int_part = m.group(1).replace(",", "")
    return f"{float(f'{int_part}.{m.group(2)}'):g}"


def _ch02_c_items(text: str) -> List[Dict]:
    m = _CH02_C_SECTION_RE.search(text)
    body = m.group(1) if m else text
    items = []
    for im in _CH02_C_ITEM_RE.finditer(body):
        desc = im.group(1).strip(" :﹕")
        if not desc:
            continue
        items.append({"description": desc, "amount": _ch02_c_amount(im.group(2), im.group(3)), "vat": None})
    return items


def _ch02_c_token(label: str, text: str) -> Optional[str]:
    m = re.search(re.escape(label) + r"\s*[﹕:]\s*(\S+)", text)
    return _ch02_c_clean_token(m.group(1)) if m else None


def _ch02_c_header(text: str, hi_text: str = "") -> Dict:
    """表頭欄位優先用 hi_text (800dpi，英數字長碼比較準)，抓不到才退回 text
    (400dpi)。兩段文字都已經 despace 過。"""
    header = _ch0102_default_header(_CH02_SUPPLIER)
    header["invoice_no"] = (_ch02_c_token("我司编号", hi_text) or _ch02_c_token("我司编号", text) or "N/A")
    m = re.search(r"T[O0]\s*[﹕:]\s*(.+?有限公司)", hi_text) or re.search(r"T[O0]\s*[﹕:]\s*(.+?有限公司)", text)
    header["consignee"] = m.group(1).strip() if m else "N/A"
    m = re.search(r"船名航次\s*[﹕:]\s*(.+?)(?=我司编号)", hi_text) or \
        re.search(r"船名航次\s*[﹕:]\s*(.+?)(?=我司编号)", text)
    vessel = re.sub(r"\.\s+(?=\d)", ".", m.group(1).strip()) if m and m.group(1).strip() else None
    header["vessel"] = vessel or "N/A"
    header["port_of_loading"] = (_ch02_c_token("起运港", hi_text) or _ch02_c_token("起运港", text) or "N/A")
    header["port_of_discharge"] = (_ch02_c_token("目的港", hi_text) or _ch02_c_token("目的港", text) or "N/A")
    m = re.search(r"开船日期\s*[﹕:]\s*(\d{4})-(\d{1,2})-(\d{1,2})", text)
    header["onboard_date"] = datetime(int(m.group(1)), int(m.group(2)), int(m.group(3))) if m else "N/A"
    header["bl_no"] = (_ch02_c_token("提单号码", hi_text) or _ch02_c_token("提单号码", text) or "N/A")
    header["order_no"] = (_ch02_c_token("客户编号", hi_text) or _ch02_c_token("客户编号", text) or "N/A")
    m = re.search(r"发件日期\s*[﹕:]\s*(\d{4})-(\d{1,2})-(\d{1,2})", text)
    header["invoice_date"] = datetime(int(m.group(1)), int(m.group(2)), int(m.group(3))) if m else "N/A"
    pkgs = _search(r"件数包装\s*(\d+\s*PACKAGES)", text)
    weight = _ch02_c_num("毛重", text)
    cbm = _ch02_c_num("体积", text)
    box_m = re.search(r"箱量描述\s*[﹕:]\s*(\S+)", text)
    parts = [p for p in (pkgs, f"{weight} KG" if weight else None, f"{cbm} CBM" if cbm else None) if p]
    if box_m and _CH02_C_BOX_DESC_RE.match(box_m.group(1).strip()):
        parts.append(box_m.group(1).strip())
    header["volume"] = " / ".join(parts) if parts else "N/A"
    return header


def parse_ch02(text: str) -> Dict:
    if _CH02_B_ITEM_MARK in text:
        items = []
        header = _ch0102_default_header(_CH02_SUPPLIER)
        for line in text.splitlines():
            if not line.startswith(_CH02_B_ITEM_MARK):
                continue
            desc, amt, volume = line[len(_CH02_B_ITEM_MARK):].split(_CH02_B_SEP)
            item = {"description": desc, "amount": float(amt), "vat": None}
            if volume != "N/A":
                item["volume"] = volume
            items.append(item)
        return {"header": header,
                "items": items or [{"description": None, "amount": None, "vat": None}]}
    main_text, _, hi_text = text.partition(_CH02_C_HIRES_MARK)
    despaced = _cn_despace(main_text)
    despaced_hi = _cn_despace(hi_text)
    items = _ch02_c_items(despaced)
    return {"header": _ch02_c_header(despaced, despaced_hi),
            "items": items or [{"description": None, "amount": None, "vat": None}]}


def _ch02_total(text: str) -> Optional[float]:
    text = text.partition(_CH02_C_HIRES_MARK)[0]
    m = re.search(re.escape(_CH02_B_TOTAL_MARK) + r"([\d.]+)", text)
    if m:
        return float(m.group(1))
    m = re.search(r"合计.*?([\d,]+)\.\s*(\d+)", _cn_despace(text), re.DOTALL)
    if m:
        return _ch02_c_amount(m.group(1), m.group(2))
    return None


register_supplier(
    "CH02", _CH02_SUPPLIER,
    detect_ch02, parse_ch02,
    multi_page=True,
    page_text=_ch02_scan_pages,
    extract_total=_ch02_total,
    sheet_parse=parse_ch02_sheets,
)


# ============================================================
# CH03-榮慶：荣庆物流供应链有限公司 陸運請款明細 (文字型 PDF，合併儲存格)
# 左邊「序号/装货日期/车牌号码/起运地/目的地/排柜单号」各自獨立垂直合併
# (同一車次裡某一欄仍可能再被短橫線切開，例如目的地中途換)；右邊每一小列
# 是 1 筆費用 (CBM/双数/未税金额/请款金额)。
# 用 page.rects 的向量格線解析 (不能用文字 y 置中猜車次範圍)：
#   - 寬度近 0、長度夠長的是直線，x0 決定欄位範圍。
#   - 高度近 0 的是橫線；「橫跨某一欄」(x0<=欄左界、x1>=欄右界) 的橫線才是
#     那一欄自己的儲存格分界，只畫在費用欄的橫線不能拿來切左邊的資訊欄。
# page_text= 把座標解析結果轉成本函式自訂的標記行 (CH03ROW)，附加在每頁原
# 文字後面，parse_ch03() 只需要用一般 regex 讀標記行，不用重複碰座標。
# ============================================================

_CH03_SUPPLIER = "荣庆物流供应链有限公司"
_CH03_CONSIGNEE = "上高裕盛工业有限公司"
_CH03_ROW_MARK = "\x01CH03ROW\x01"

# 直線 x0 由左到右對應的欄名 (量測自兩個版本的 SAMPLE，欄數不同可判斷版本)。
_CH03_COL_NAMES_OLD = [
    "seq", "date", "plate", "weight", "origin", "dest", "bl_no",
    "cbm", "pairs", "unit_price", "pretax", "total", "invoice_no",
]
_CH03_COL_NAMES_NEW = [
    "seq", "date", "plate", "weight", "origin", "dest", "bl_no",
    "cbm", "pairs", "unit_price", "pretax", "total", "invoice_no",
    "sd_doc", "delivery", "po_no",
]
# 左邊「1 個車次」的資訊欄：各自獨立判斷合併範圍 (車次裡仍可能再被切開)。
_CH03_INFO_COLS = ("date", "plate", "origin", "dest", "bl_no")

_CH03_DATE_RE = re.compile(r"(\d{4})/(\d{1,2})/(\d{1,2})")
_CH03_PERIOD_RE = re.compile(
    r"\((\d{4})年(\d{1,2})月(\d{1,2})日-(\d{4})年(\d{1,2})月(\d{1,2})日\)")
_CH03_GRAND_TOTAL_RE = re.compile(r"合\s*计\s*\n?\s*金额\s*([\d\s,]+\.\d{2})")
_CH03_ROW_RE = re.compile(
    r"^" + _CH03_ROW_MARK +
    r"(?P<y>\d+)\t(?P<m>\d+)\t(?P<d>\d+)\t(?P<plate>[^\t\n]*)\t(?P<origin>[^\t\n]*)\t"
    r"(?P<dest>[^\t\n]*)\t(?P<bl_no>[^\t\n]*)\t(?P<cbm>[^\t\n]*)\t(?P<pairs>[^\t\n]*)\t"
    r"(?P<pretax>[^\t\n]*)\t(?P<total>[^\t\n]*)\t(?P<invoice_no>[^\t\n]*)\t(?P<po_no>[^\t\n]*)$",
    re.MULTILINE)


def detect_ch03(text: str) -> bool:
    return _CH03_SUPPLIER in text


def _ch03_lines(words: list) -> List[list]:
    lines: List[list] = []
    for w in sorted(words, key=lambda w: (w["top"], w["x0"])):
        if lines and w["top"] - lines[-1][0]["top"] <= 2.0:
            lines[-1].append(w)
        else:
            lines.append([w])
    return lines


def _ch03_fix_plate(date_text: str, plate_text: str) -> str:
    """車牌文字可能跟裝貨日期黏成同一個 pdfplumber word (兩欄之間沒有空白)：
    車牌字元可能落在日期前面，也可能整段落在日期後面。日期以外的文字都要
    接回車牌。"""
    m = _CH03_DATE_RE.search(date_text or "")
    if not m:
        return plate_text
    prefix = date_text[:m.start()]
    suffix = date_text[m.end():]
    return prefix + plate_text + suffix


def _ch03_col_bounds(page) -> Dict[str, Tuple[float, float]]:
    """用直線 (寬度近 0、長度夠長) 的 x0 決定每一欄的左右界。"""
    xs = sorted(set(round(r["x0"], 1) for r in page.rects
                     if r["width"] < 1 and r["height"] > 20))
    names = _CH03_COL_NAMES_NEW if len(xs) >= len(_CH03_COL_NAMES_NEW) + 1 else _CH03_COL_NAMES_OLD
    return {name: (xs[i], xs[i + 1]) for i, name in enumerate(names) if i + 1 < len(xs)}


def _ch03_hlines(rects, lo: float, hi: float, tol: float = 2.0) -> List[float]:
    """橫跨這一欄 (x0<=lo+tol 且 x1>=hi-tol) 的橫線 y 座標；只畫在別的欄
    (例如費用欄) 的橫線不會被選到。"""
    ys = set()
    for r in rects:
        if r["height"] >= 1:
            continue
        if r["x0"] <= lo + tol and r["x1"] >= hi - tol:
            ys.add(round(r["top"], 1))
    return sorted(ys)


def _ch03_text_in(words: list, lo: float, hi: float) -> str:
    """words 範圍內、x0 落在 [lo,hi) 的文字依序接起來，濾掉夾在數字中間
    的空白字元。"""
    vals = [w["text"] for w in sorted(words, key=lambda w: w["x0"]) if lo - 1 <= w["x0"] < hi]
    return "".join(vals).replace(" ", "")


def _ch03_cell_text(words: list, lo: float, hi: float, y0: float, y1: float) -> str:
    sel = [w for w in words if y0 - 0.6 <= w["top"] < y1 + 0.6]
    return _ch03_text_in(sel, lo, hi)


def _ch03_extract_rows(pdf_path: str) -> Dict[int, List[str]]:
    """逐頁用向量格線解析：每一條「请款金额」跟「未税金额」同時是數字的
    文字行 = 1 筆費用小列；左邊資訊欄各自依橫跨該欄的橫線切出儲存格範圍，
    小列的 y 落在哪一段儲存格就用那一段的文字。跨頁合併儲存格：本頁某欄
    第一段若讀不到文字，沿用上一頁該欄最後的值 (carry)。"""
    import pdfplumber

    rows_by_page: Dict[int, List[str]] = {}
    carry: Dict[str, str] = {c: "" for c in _CH03_INFO_COLS}
    with pdfplumber.open(pdf_path) as pdf:
        pages = list(limited_pages(pdf))
        for page_idx, page in enumerate(pages):
            cols = _ch03_col_bounds(page)
            if "total" not in cols or "pretax" not in cols:
                continue
            rects = page.rects
            words = page.extract_words()

            data_lines = []  # (top, line_words, pretax_txt, total_txt)
            for line in _ch03_lines(words):
                top = sum(w["top"] for w in line) / len(line)
                total_txt = _ch03_text_in(line, *cols["total"])
                pretax_txt = _ch03_text_in(line, *cols["pretax"])
                if _ch25_num(total_txt) is None or _ch25_num(pretax_txt) is None:
                    continue
                data_lines.append((top, line, pretax_txt, total_txt))
            if not data_lines:
                continue
            row_tops = [d[0] for d in data_lines]
            top_b, bot_b = min(row_tops) - 0.5, max(row_tops) + 0.5

            # 每個資訊欄各自的儲存格分段 (橫跨該欄的橫線切開)
            info_segs: Dict[str, List[Tuple[float, float]]] = {}
            for col in _CH03_INFO_COLS:
                lo, hi = cols[col]
                ys = [y for y in _ch03_hlines(rects, lo, hi) if top_b < y < bot_b]
                pts = sorted(set([top_b] + ys + [bot_b]))
                info_segs[col] = [(pts[i], pts[i + 1]) for i in range(len(pts) - 1)]

            # 跨頁延續：本頁每一段文字讀得到就更新 carry，讀不到就沿用上一段
            eff_by_seg: Dict[str, List[Tuple[Tuple[float, float], str]]] = {}
            for col in _CH03_INFO_COLS:
                lo, hi = cols[col]
                cur = carry[col]
                mapped = []
                for seg in info_segs[col]:
                    txt = _ch03_cell_text(words, lo, hi, seg[0], seg[1])
                    if txt:
                        cur = txt
                    mapped.append((seg, cur))
                eff_by_seg[col] = mapped
                carry[col] = cur

            def value_at(col: str, y: float) -> str:
                for seg, txt in eff_by_seg[col]:
                    if seg[0] - 0.6 <= y < seg[1] + 0.6:
                        return txt
                return carry[col]

            page_lines: List[str] = []
            for top, line, pretax_txt, total_txt in data_lines:
                date_txt = value_at("date", top)
                date_m = _CH03_DATE_RE.search(date_txt)
                if not date_m:
                    continue
                # 車牌文字有時會跟裝貨日期黏成同一個 pdfplumber word (兩欄間
                # 沒有空白)，只在某幾個車次發生，不是整頁都這樣：用 date 欄
                # 位還原出來的文字 (非空) 優先，車牌自己欄位讀到的值 (carry)
                # 當備援，不能兩個來源同時信任 (會重複接到同一段文字兩次)。
                recovered_plate = _ch03_fix_plate(date_txt, "")
                plate_txt = recovered_plate or value_at("plate", top)
                page_lines.append(_CH03_ROW_MARK + "\t".join([
                    date_m.group(1), date_m.group(2), date_m.group(3),
                    plate_txt or "N/A",
                    value_at("origin", top) or "N/A",
                    value_at("dest", top) or "N/A",
                    value_at("bl_no", top) or "N/A",
                    _ch03_text_in(line, *cols["cbm"]),
                    _ch03_text_in(line, *cols["pairs"]),
                    pretax_txt, total_txt,
                    _ch03_text_in(line, *cols["invoice_no"]) if "invoice_no" in cols else "",
                    _ch03_text_in(line, *cols["po_no"]) if "po_no" in cols else "",
                ]))
            if page_lines:
                rows_by_page[page_idx] = page_lines
    return rows_by_page


def _ch03_pages(pdf_path: str) -> List[str]:
    pages = extract_pages_from_pdf(pdf_path)
    for page_idx, lines in _ch03_extract_rows(pdf_path).items():
        if page_idx < len(pages):
            pages[page_idx] = pages[page_idx] + "\n" + "\n".join(lines)
    return pages


def _ch03_total(text: str) -> Optional[float]:
    """頁尾「合 计 金额」是含稅請款總額 (等於每筆「未稅+VAT」加總，不是未稅
    總額)，要用 extract_grand_total 勾稽，不能當 extract_total。"""
    m = _CH03_GRAND_TOTAL_RE.search(text)
    return _ch25_num(m.group(1).replace(" ", "")) if m else None


def _ch03_fmt2(value) -> str:
    try:
        v = round(float(value), 2)
    except (TypeError, ValueError):
        return str(value)
    return f"{v:.2f}"


def _ch03_default_item() -> Dict:
    return {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": _CH03_SUPPLIER,
        "consignee": _CH03_CONSIGNEE, "order_no": "N/A", "arrive_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A",
        "port_of_discharge": "N/A", "volume": "N/A", "vessel": "N/A",
        "container_no": "N/A", "shipper": "N/A",
    }


def parse_ch03(text: str) -> Dict:
    period_m = _CH03_PERIOD_RE.search(text)
    invoice_date = (_format_date_en(period_m.group(6), period_m.group(5), period_m.group(4))
                    if period_m else "N/A")
    items = []
    for m in _CH03_ROW_RE.finditer(text):
        pretax = _ch25_num(m.group("pretax"))
        total = _ch25_num(m.group("total"))
        if pretax is None or total is None:
            continue
        cbm = _ch25_num(m.group("cbm"))
        pairs = _ch25_num(m.group("pairs"))
        volume = f"{_ch03_fmt2(cbm)} CBM / {int(round(pairs)):,} 双" if cbm is not None and pairs is not None else "N/A"
        invoice_no = m.group("invoice_no")
        po_no = m.group("po_no")
        items.append({
            **_ch03_default_item(),
            "invoice_no": invoice_no if invoice_no else "N/A",
            "invoice_date": invoice_date,
            "description": f"陆运费 {m.group('origin')}-{m.group('dest')}",
            "amount": round(pretax, 2),
            "vat": round(total - pretax, 2),
            "order_no": po_no if po_no else "N/A",
            "onboard_date": _format_date_en(m.group("d"), m.group("m"), m.group("y")),
            "bl_no": m.group("bl_no"),
            "port_of_loading": m.group("origin"),
            "port_of_discharge": m.group("dest"),
            "volume": volume,
            "vessel": m.group("plate"),
        })
    return {"header": {}, "items": items}


register_supplier(
    "CH03", _CH03_SUPPLIER,
    detect_ch03, parse_ch03,
    extract_grand_total=_ch03_total,
    page_text=_ch03_pages,
)


# ============================================================
# CH04-中资富华：中资富华实业有限公司 (Excel only，RMB，3 種格式)
# 格式 A：成品鞋運輸費對帳單 (裕元安福 出口/內銷)，單一寬表工作表。
# 格式 B：進口運輸&代墊賬單 (裕元安福 進口)，多工作表：總表 (有「工作号」
#   表頭，不轉，只用來對應報關單號→工作號/進口日期) + 明細區塊 (每個
#   「报关单号」開始 1 個區塊，轉)。
# 格式 C：上高出口請款明細 (上高裕盛 出口)，只轉「上高」工作表 (「明細」
#   是彙總查核用，不轉)。
# 用工作表名稱/內容判斷格式：有「上高」工作表 → C；有「工作号」表頭的
# 工作表 → B；否則 → A。
# ============================================================

_CH04_CONSIGNEE_A = "裕元（安福）制鞋有限公司"
_CH04_CONSIGNEE_C = "上高裕盛工业有限公司"
_CH04_SUPPLIER_DEFAULT = "中资富华实业有限公司"

_CH04_MONTH_RE = re.compile(r"(\d{4})年(\d{1,2})月")
_CH04_SUPPLIER_LABEL_RE = re.compile(r"供[应應]商名[称稱][:：]\s*(.+)")


def detect_ch04(text: str) -> bool:
    return "中资富华" in text or "中資富華" in text


def _ch04_default_header(supplier: str, consignee: str) -> Dict:
    return {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": supplier,
        "consignee": consignee, "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "port_of_discharge": "N/A",
        "volume": "N/A", "vessel": "N/A", "container_no": "N/A", "shipper": "N/A",
    }


def _ch04_fmt_num(value) -> str:
    """整數欄 (箱數/雙數) 去掉多餘小數點。"""
    try:
        v = float(value)
    except (TypeError, ValueError):
        return str(value)
    return str(int(v)) if v == int(v) else f"{v:g}"


def _ch04_fmt_cbm(value) -> str:
    v = round(float(value), 2)
    if v == int(v):
        return str(int(v))
    return f"{v:.2f}".rstrip("0").rstrip(".")


# ---- 格式 A：成品鞋運輸費對帳單 -------------------------------------
# 表頭欄名可能錯位 (新版多一欄「燃油附加費」、舊版多一個空白欄，有的月份
# 多「派送費」「加班費」「壓夜費」)，一律用欄名掃描定位，不依賴固定欄位
# 索引。車牌欄 (新版才有) 沒有表頭文字，固定在兩個「備注」欄之後 1 欄。
_CH04_A_COLS = ("日期", "始發地", "目的地", "名稱", "箱數", "雙數", "運費", "卸貨费", "接駁費",
                "燃油附加費", "派送費", "加班費", "壓夜費", "扣款", "總金額")

# 欄名除了會夾換行字元 (例如「卸貨\n费」)，有的月份還簡繁混用 (「接驳费」
# 不是「接駁費」)，一律去空白再把簡體字轉繁體才比對，避免漏抓整欄費用。
_CH04_A_SIMP_TRAD = str.maketrans({"驳": "駁", "费": "費", "压": "壓"})


def _ch04_a_norm_name(name: str) -> str:
    return re.sub(r"\s+", "", name).translate(_CH04_A_SIMP_TRAD)


_CH04_A_COLS_BY_NORM = {_ch04_a_norm_name(n): n for n in _CH04_A_COLS}


def _ch04_a_header_cols(header_row: list):
    cols: Dict[str, int] = {}
    note_idxs: List[int] = []
    for idx, val in enumerate(header_row):
        raw = str(val).strip() if val not in (None, "") else ""
        if not raw:
            continue
        norm = _ch04_a_norm_name(raw)
        if norm == "備注":
            note_idxs.append(idx)
        elif norm in _CH04_A_COLS_BY_NORM:
            canon = _CH04_A_COLS_BY_NORM[norm]
            if canon not in cols:
                cols[canon] = idx
    if "日期" not in cols or "運費" not in cols:
        return None
    return cols, note_idxs


def _ch04_a_is_footer(first_cell) -> bool:
    text = str(first_cell or "").strip()
    # 「合計」系列 (合計/合計（不含稅）/稅金合計) 或任何帶「請款」字樣的列
    # (請款金額/請款金額合計/請款總金額合計，標籤不固定) 都是彙總列，不是
    # 真的一筆運費資料 (日期欄不會出現「請款」字樣)。
    return text.startswith("合計") or text == "稅金合計" or "請款" in text


def _ch04_month_last_day(title) -> Optional[str]:
    m = _CH04_MONTH_RE.search(str(title or ""))
    if not m:
        return None
    year, month = int(m.group(1)), int(m.group(2))
    last_day = calendar.monthrange(year, month)[1]
    return _format_date_en(last_day, month, year)


def _ch04_a_parse_sheet(rows: list) -> Optional[Dict]:
    header_idx = None
    cols = None
    note_idxs: List[int] = []
    for i, row in enumerate(rows):
        found = _ch04_a_header_cols(row) if row else None
        if found:
            cols, note_idxs = found
            header_idx = i
            break
    if cols is None:
        return None
    supplier = _CH04_SUPPLIER_DEFAULT
    title = rows[0][0] if rows and rows[0] else None
    for row in rows[:header_idx]:
        if row and row[0]:
            m = _CH04_SUPPLIER_LABEL_RE.match(str(row[0]).strip())
            if m:
                supplier = m.group(1).strip()
    invoice_date = _ch04_month_last_day(title) or "N/A"
    fee_cols = [n for n in ("運費", "卸貨费", "接駁費", "燃油附加費", "派送費", "加班費", "壓夜費") if n in cols]
    note_col = note_idxs[0] if note_idxs else None
    plate_col = (note_idxs[-1] + 1) if note_idxs else None

    items: List[Dict] = []
    tax_total: Optional[float] = None
    for row in rows[header_idx + 1:]:
        if not row or all(v in (None, "") for v in row):
            continue
        first = row[0]
        if isinstance(first, str) and _ch04_a_is_footer(first):
            if first.strip() == "稅金合計":
                tax_total = _ch25_num(_ch26_cell(row, cols.get("箱數")))
                if tax_total is None:
                    for val in row[1:]:
                        num = _ch25_num(val)
                        if num:
                            tax_total = num
                            break
            continue
        date_val = _ch26_cell(row, cols["日期"])
        if date_val is None:
            continue
        onboard = _ch0102_date(date_val) or "N/A"
        origin = str(_ch26_cell(row, cols.get("始發地")) or "").strip()
        dest = str(_ch26_cell(row, cols.get("目的地")) or "").strip()
        name_val = str(_ch26_cell(row, cols.get("名稱")) or "").strip()
        boxes = _ch25_num(_ch26_cell(row, cols.get("箱數")))
        pairs = _ch25_num(_ch26_cell(row, cols.get("雙數")))
        note = str(_ch26_cell(row, note_col) or "").strip() if note_col is not None else ""
        parts = []
        if boxes is not None:
            parts.append(f"{_ch04_fmt_num(boxes)} 箱")
        if pairs is not None:
            parts.append(f"{_ch04_fmt_num(pairs)} 雙")
        if note:
            parts.append(note)
        volume = " / ".join(parts) if parts else "N/A"
        plate = _ch26_cell(row, plate_col) if plate_col is not None else None
        vessel = str(plate).strip() if plate else "N/A"
        for fee_name in fee_cols:
            amount = _ch25_num(_ch26_cell(row, cols[fee_name]))
            if not amount:
                continue
            items.append({
                "description": f"{fee_name}（{origin}-{dest} {name_val}）",
                "amount": round(amount, 2), "vat": None,
                "invoice_date": invoice_date, "onboard_date": onboard,
                "port_of_loading": origin, "port_of_discharge": dest,
                "volume": volume, "vessel": vessel,
            })
        # 「扣款」是從總金額裡扣掉的項目 (總金額 = 運費+卸貨费+... - 扣款)，
        # 不是加上去的費用，金額要記成負數才能跟「總金額」勾稽對上。
        deduction = _ch25_num(_ch26_cell(row, cols.get("扣款")))
        if deduction:
            items.append({
                "description": f"扣款（{origin}-{dest} {name_val}）",
                "amount": round(-deduction, 2), "vat": None,
                "invoice_date": invoice_date, "onboard_date": onboard,
                "port_of_loading": origin, "port_of_discharge": dest,
                "volume": volume, "vessel": vessel,
            })
    if tax_total:
        items.append({
            "description": "稅金合計", "amount": None, "vat": round(tax_total, 2),
            "invoice_date": invoice_date,
        })
    if not items:
        return None
    return {"header": _ch04_default_header(supplier, _CH04_CONSIGNEE_A), "items": items}


def parse_ch04_a_sheets(book) -> List[Dict]:
    groups = []
    for _name, rows in book.sheets:
        parsed = _ch04_a_parse_sheet(rows)
        if parsed:
            groups.append(parsed)
    return groups


def _ch04_a_sheet_total(rows: list) -> Optional[Dict]:
    """格式 A 金額稽核：「合計（不含稅）」列的「總金額」欄 = 未稅總額，
    「請款總金額合計」列 = 含稅總額 (未稅總額 + 稅金合計)。兩列都是帳單
    自己算好的小計，用來跟程式擷取的費用明細加總互相勾稽。"""
    cols = None
    for row in rows:
        found = _ch04_a_header_cols(row) if row else None
        if found:
            cols, _notes = found
            break
    if cols is None:
        return None
    total_col = cols.get("總金額")
    total = grand_total = None
    for row in rows:
        if not row:
            continue
        first = str(row[0] or "").strip()
        if "請款" in first and "合計" in first:
            for val in row[1:]:
                num = _ch25_num(val)
                if num:
                    grand_total = num
                    break
        elif first.startswith("合計") and total_col is not None:
            total = _ch25_num(_ch26_cell(row, total_col))
    if total is None and grand_total is None:
        return None
    return {"invoice_no": None, "total": total, "grand_total": grand_total}


def ch04_sheet_totals(book) -> List[Dict]:
    fmt = detect_ch04_format(book)
    if fmt == "B":
        return _ch04_b_sheet_totals(book)
    if fmt == "C":
        return ch04_c_sheet_totals(book)
    if fmt != "A":
        return []
    totals = []
    for _name, rows in book.sheets:
        t = _ch04_a_sheet_total(rows)
        if t:
            totals.append(t)
    return totals


# ---- 格式 B：進口運輸&代墊賬單 ----------------------------------------
# 總表 (有「工作号」表頭) 不轉，只用來對應「报关单号→工作号/进口日期」；
# 明細工作表每個「报关单号」開始 1 個區塊，區塊內固定 5 行 (报关单号/AWB/
# MAWB-MBL/船名航次/品名)，之後是費用表 (費用名稱｜未稅金額｜[燃油附加費
# 4%]｜[x%稅額]｜含稅金額｜[備注])，到某欄是「RMB」的小計列結束。
# 船名航次那一行的標籤有時錯寫成「INTRA BHUM」，固定用「位置」(第 2 欄)
# 讀值，不比對標籤文字。費用欄位 (未稅/稅額/燃油附加費/備注) 一律用欄名
# 掃描定位 (不同明細工作表欄數不同)。
# ============================================================

_CH04_B_BLOCK_START = "报关单号"
_CH04_B_FEE_HEADER = "费用名称"
_CH04_B_WS_RE = re.compile(r"\s+")
_CH04_B_FEE_LABEL_RE = re.compile(r"\s+R+MB", re.IGNORECASE)


def _ch04_b_is_total_sheet(rows: list) -> bool:
    for row in rows[:10]:
        if row and str(row[0] or "").strip() == "工作号":
            return True
    return False


def _ch04_b_total_map(book) -> Dict[str, Dict]:
    mapping: Dict[str, Dict] = {}
    for _name, rows in book.sheets:
        if not _ch04_b_is_total_sheet(rows):
            continue
        header_idx = next((i for i, r in enumerate(rows) if r and str(r[0] or "").strip() == "工作号"), None)
        if header_idx is None:
            continue
        header = rows[header_idx]
        cols = {str(v).strip(): idx for idx, v in enumerate(header) if v not in (None, "")}
        job_idx, dec_idx, date_idx = cols.get("工作号"), cols.get("报关单号"), cols.get("进口日期")
        if job_idx is None or dec_idx is None:
            continue
        for row in rows[header_idx + 1:]:
            dec = _ch26_cell(row, dec_idx)
            job = _ch26_cell(row, job_idx)
            if not dec or not job:
                continue
            key = re.sub(r"\s+", "", str(dec))
            mapping.setdefault(key, {
                "job_no": str(job).strip(),
                "arrive_date": _ch0102_date(_ch26_cell(row, date_idx)) if date_idx is not None else None,
            })
    return mapping


def _ch04_b_file_meta(book) -> Dict:
    invoice_date = None
    consignee = None
    supplier = None
    for _name, rows in book.sheets:
        for row in rows[:8]:
            if not row or row[0] in (None, ""):
                continue
            text = str(row[0]).strip()
            m_date = re.match(r"Date[:：](\d{4})-(\d{1,2})-(\d{1,2})", text)
            if m_date:
                invoice_date = _format_date_en(int(m_date.group(3)), int(m_date.group(2)), int(m_date.group(1)))
                continue
            m_to = re.match(r"To[:：](.+)", text)
            if m_to:
                consignee = m_to.group(1).strip()
                continue
            if supplier is None and "有限公司" in text and ":" not in text and "：" not in text:
                supplier = text
        if invoice_date and consignee and supplier:
            break
    return {
        "invoice_date": invoice_date or "N/A",
        "consignee": consignee or "N/A",
        "supplier": supplier or _CH04_SUPPLIER_DEFAULT,
    }


def _ch04_b_clean_desc(text) -> str:
    return _CH04_B_WS_RE.sub(" ", str(text or "").strip())


def _ch04_b_fee_label(desc_cleaned: str) -> str:
    return _CH04_B_FEE_LABEL_RE.split(desc_cleaned, maxsplit=1)[0].strip()


def _ch04_b_fee_cols(header_row: list) -> Dict[str, Optional[int]]:
    amount_idx = vat_idx = fuel_idx = note_idx = None
    for idx, val in enumerate(header_row):
        if idx < 3 or val in (None, ""):
            continue
        name = str(val).strip()
        if amount_idx is None and ("未税" in name or "未稅" in name):
            amount_idx = idx
        elif vat_idx is None and ("税额" in name or "稅額" in name):
            vat_idx = idx
        elif fuel_idx is None and "燃油附加" in name:
            fuel_idx = idx
        elif note_idx is None and name in ("备注", "備注"):
            note_idx = idx
    return {"amount": amount_idx, "vat": vat_idx, "fuel": fuel_idx, "note": note_idx}


def _ch04_b_row_shift(row) -> int:
    """有些明細區塊 (例如「代垫及仓储及港区明细」) 的「报关单号/AWB/
    MAWB-MBL/船名航次」標籤被重複寫了一次到欄 1 (欄 1 不是值，是標籤
    自己重複一次)，導致這一行後面所有欄位都往右多移 1 欄。用欄 0/欄 1
    是否同一個字樣偵測，偵測到就這一行通通往右多抓 1 欄。"""
    if not row or len(row) < 2:
        return 0
    label = str(row[0] or "").strip()
    if not label:
        return 0
    return 1 if str(row[1] or "").strip() == label else 0


def _ch04_b_parse_detail_sheet(rows: list, job_map: Dict, invoice_date: str) -> List[Dict]:
    items: List[Dict] = []
    i, n = 0, len(rows)
    while i < n:
        row = rows[i]
        if not row or str(row[0] or "").strip() != _CH04_B_BLOCK_START:
            i += 1
            continue
        # 整個區塊 (报关单号/AWB/MAWB-MBL/船名航次 這 4 行) 是否欄位錯位，
        # 用區塊開頭這一行偵測就好 (同一個區塊裡每一行錯位情況一致；後面
        # 品名/体积那一行欄 0、欄 1 常常都是空白，沒辦法自己偵測)。
        shift = _ch04_b_row_shift(row)
        dec_no_raw = _ch26_cell(row, 1 + shift)
        dec_key = re.sub(r"\s+", "", str(dec_no_raw or ""))
        l2 = rows[i + 1] if i + 1 < n else []
        l3 = rows[i + 2] if i + 2 < n else []
        l4 = rows[i + 3] if i + 3 < n else []
        l5 = rows[i + 4] if i + 4 < n else []
        awb = _ch26_cell(l2, 1 + shift)
        dest = _ch26_cell(l2, 3 + shift)
        mbl = _ch26_cell(l3, 1 + shift)
        origin = _ch26_cell(l3, 3 + shift)
        # 舊版「箱数/重量/体积」標籤後面多 1 個空白欄，值落在欄位 6 不是 5；
        # 新版沒有多的空白欄，值在欄位 5。兩種都接住。
        boxes = _ch26_cell(l3, 5 + shift) or _ch26_cell(l3, 6 + shift)
        vessel = _ch26_cell(l4, 1 + shift)
        weight = _ch26_cell(l4, 5 + shift) or _ch26_cell(l4, 6 + shift)
        cargo_vol = _ch26_cell(l5, 5 + shift) or _ch26_cell(l5, 6 + shift)
        job = job_map.get(dec_key, {})
        header_idx = i + 5
        if header_idx >= n or str(_ch26_cell(rows[header_idx], 0) or "").strip() != _CH04_B_FEE_HEADER:
            i += 1
            continue
        fee_cols = _ch04_b_fee_cols(rows[header_idx])
        vol_parts = []
        if cargo_vol not in (None, ""):
            vol_parts.append(str(cargo_vol).strip())
        boxes_num = _ch25_num(boxes)
        if boxes_num is not None:
            vol_parts.append(f"{_ch04_fmt_num(boxes_num)} 件")
        if weight not in (None, ""):
            vol_parts.append(weight.strip() if isinstance(weight, str) else f"{weight} KG")
        volume = " / ".join(vol_parts) if vol_parts else "N/A"
        common = {
            "invoice_no": job.get("job_no") or "N/A",
            "invoice_date": invoice_date,
            "order_no": dec_key or "N/A",
            "arrive_date": job.get("arrive_date") or "N/A",
            "bl_no": str(awb).strip() if awb else "N/A",
            "mbl_no": str(mbl).strip() if mbl else "N/A",
            "port_of_loading": str(origin).strip() if origin else "N/A",
            "port_of_discharge": str(dest).strip() if dest else "N/A",
            "volume": volume,
            "vessel": str(vessel).strip() if vessel else "N/A",
        }
        j = header_idx + 1
        while j < n:
            frow = rows[j]
            if not frow:
                j += 1
                continue
            if any(str(v or "").strip() == "RMB" for v in frow):
                j += 1
                break
            desc_raw = frow[0] if frow else None
            if desc_raw in (None, ""):
                j += 1
                continue
            amount = _ch25_num(_ch26_cell(frow, fee_cols["amount"]))
            if not amount:
                j += 1
                continue
            vat = _ch25_num(_ch26_cell(frow, fee_cols["vat"])) if fee_cols["vat"] is not None else None
            if fee_cols["vat"] is not None and vat is None:
                vat = 0.0
            note = _ch26_cell(frow, fee_cols["note"]) if fee_cols["note"] is not None else None
            desc = _ch04_b_clean_desc(desc_raw)
            full_desc = f"{desc}（{str(note).strip()}）" if note else desc
            items.append({
                **common,
                "description": full_desc,
                "amount": round(amount, 2),
                "vat": round(vat, 2) if vat is not None else None,
            })
            fuel_idx = fee_cols["fuel"]
            if fuel_idx is not None:
                fuel_amount = _ch25_num(_ch26_cell(frow, fuel_idx))
                if fuel_amount:
                    items.append({
                        **common,
                        "description": f"燃油附加费4%（{_ch04_b_fee_label(desc)}）",
                        "amount": round(fuel_amount, 2), "vat": None,
                    })
            j += 1
        i = j
    return items


def parse_ch04_b_sheets(book) -> List[Dict]:
    job_map = _ch04_b_total_map(book)
    meta = _ch04_b_file_meta(book)
    by_job: Dict[str, List[Dict]] = {}
    for _name, rows in book.sheets:
        if _ch04_b_is_total_sheet(rows):
            continue
        if not any(r and str(r[0] or "").strip() == _CH04_B_BLOCK_START for r in rows):
            continue
        for item in _ch04_b_parse_detail_sheet(rows, job_map, meta["invoice_date"]):
            by_job.setdefault(item["invoice_no"], []).append(item)
    groups = []
    for _job_no, items in by_job.items():
        groups.append({"header": _ch04_default_header(meta["supplier"], meta["consignee"]), "items": items})
    return groups


def _ch04_b_sheet_totals(book) -> List[Dict]:
    """格式 B 金額稽核：同一個工作號可能分散在好幾張「總表」(運輸費換單費
    總表/代墊費（換單費港區費）/代墊費（港雜費 6%）…，各自一個獨立費用
    類別)，每張總表自己有一欄「小計」(含稅)。同一工作號把所有總表的
    「小計」加總，才是這個工作號的含稅總額，拿來跟明細加總互相勾稽。"""
    totals: Dict[str, float] = {}
    for _name, rows in book.sheets:
        if not _ch04_b_is_total_sheet(rows):
            continue
        header_idx = next((i for i, r in enumerate(rows) if r and str(r[0] or "").strip() == "工作号"), None)
        if header_idx is None:
            continue
        header = rows[header_idx]
        job_idx = next((idx for idx, v in enumerate(header) if str(v or "").strip() == "工作号"), None)
        # 「每個工作號的合計」欄名不固定：「小計（CNY）」「小計」或「合計（未稅）」
        # (有的版本這個費用類別本身沒有稅額欄，未稅金額就是合計)，一律用欄名
        # 掃描定位 (不要用固定欄數)。
        sub_idx = next((idx for idx, v in enumerate(header)
                         if any(kw in str(v or "") for kw in ("小計", "小计", "合計", "合计"))), None)
        if job_idx is None or sub_idx is None:
            continue
        for row in rows[header_idx + 1:]:
            job = _ch26_cell(row, job_idx)
            sub = _ch25_num(_ch26_cell(row, sub_idx))
            if not job or sub is None:
                continue
            key = str(job).strip()
            totals[key] = totals.get(key, 0.0) + sub
    return [{"invoice_no": job, "grand_total": round(value, 2)} for job, value in totals.items()]


# ---- 格式 C：上高出口請款明細 ------------------------------------------
# 只轉「上高」工作表。序號/裝貨日期/車牌號碼/起運地/目的地/報價/超兩地
# 卸貨/稅額/排櫃單號是整個車次的合併儲存格 (只在車次第 1 列有值)；
# SD文件/CBM/總雙數每一小列各自獨立，要加總成這個車次的 Volume。運費請款
# 發票號碼只在檔案第 1 個車次的第 1 列可能有值，其餘車次固定 N/A (不是
# 整份檔案共用值，也不跨車次 carry)。
# ============================================================

_CH04_C_PERIOD_RE = re.compile(r"\((\d{4})年(\d{1,2})月(\d{1,2})日-(\d{4})年(\d{1,2})月(\d{1,2})日\)")

# 有的線路版型整欄拿掉「超兩地卸貨」(這條線路本來就沒有這筆費用)，後面
# 「稅額」「請款運費」都往左遞補 1 欄：固定欄數會把「請款運費」(含稅)
# 誤讀成「稅額」，稅額變得比金額還大。一律用欄名掃描定位。
_CH04_C_COL_NAMES = {
    "報價": "報價", "超兩地": "超兩地", "稅額": "稅額", "請款運費": "請款運費",
    "排櫃單號": "排櫃單號", "起運地": "起運地", "目的地": "目的地",
    "CBM": "CBM", "總雙數": "總雙數", "發票號碼": "發票號碼",
}


def _ch04_c_header_cols(header_row: list) -> Dict[str, int]:
    cols: Dict[str, int] = {}
    for idx, val in enumerate(header_row):
        name = re.sub(r"\s+", "", str(val or ""))
        if not name:
            continue
        for key in _CH04_C_COL_NAMES:
            if key in cols:
                continue
            if key == name or (key in ("超兩地", "發票號碼") and key in name):
                cols[key] = idx
                break
    return cols


def _ch04_c_finish_block(block: Dict, invoice_date: str) -> List[Dict]:
    dest = str(block["dest"] or "").strip().replace("\n", " ")
    origin = str(block["origin"] or "").strip()
    plate = str(block["plate"] or "").strip() or "N/A"
    bl_no = str(block["bl_no"] or "").strip() or "N/A"
    onboard = _ch0102_date(block["date"]) or "N/A"
    volume = f"{_ch04_fmt_cbm(block['cbm'])} CBM / {_ch04_fmt_num(block['pairs'])} 雙"
    inv_raw = block.get("invoice_no")
    invoice_no = re.sub(r"\s+", "", str(inv_raw)) if inv_raw not in (None, "") else None
    common = {
        "invoice_date": invoice_date, "onboard_date": onboard, "bl_no": bl_no,
        "port_of_loading": origin, "port_of_discharge": dest,
        "volume": volume, "vessel": plate,
    }
    if invoice_no:
        common["invoice_no"] = invoice_no
    items = []
    quote = block.get("quote")
    if quote is not None:
        items.append({
            **common, "description": "運費（報價）", "amount": round(quote, 2),
            "vat": round(block["tax"], 2) if block.get("tax") is not None else None,
        })
    extra = block.get("extra")
    if extra:
        items.append({**common, "description": "超兩地卸貨", "amount": round(extra, 2), "vat": None})
    return items


def _ch04_c_parse_rows(rows: list) -> List[Dict]:
    header_idx = next((i for i, r in enumerate(rows) if r and str(r[0] or "").strip() == "序號"), None)
    if header_idx is None:
        return []
    cols = _ch04_c_header_cols(rows[header_idx])
    period_m = None
    for row in rows[:header_idx]:
        if row and row[0]:
            m = _CH04_C_PERIOD_RE.search(str(row[0]))
            if m:
                period_m = m
    invoice_date = (_format_date_en(period_m.group(6), period_m.group(5), period_m.group(4))
                    if period_m else "N/A")

    items: List[Dict] = []
    block = None
    for row in rows[header_idx + 1:]:
        if not row or all(v in (None, "") for v in row):
            continue
        seq = row[0]
        # 序號只在車次第 1 列是數字；表尾的「合計/總計/請款項目」等彙總列
        # col0 也非空但是文字，不能當成新車次開始 (有一列例外：某些車次最後
        # 一頁會多一列不帶序號的 CBM/總雙數小計，仍要併入「目前這個車次」，
        # 所以這裡只排除文字列，繼續累加 CBM/總雙數，不建立新車次)。
        if isinstance(seq, (int, float)):
            if block:
                items.extend(_ch04_c_finish_block(block, invoice_date))
            block = {
                "date": _ch26_cell(row, 1), "plate": _ch26_cell(row, 2),
                "quote": _ch25_num(_ch26_cell(row, cols.get("報價"))),
                "extra": _ch25_num(_ch26_cell(row, cols.get("超兩地"))),
                "tax": _ch25_num(_ch26_cell(row, cols.get("稅額"))),
                "bl_no": _ch26_cell(row, cols.get("排櫃單號")),
                "origin": _ch26_cell(row, cols.get("起運地")), "dest": _ch26_cell(row, cols.get("目的地")),
                "invoice_no": _ch26_cell(row, cols.get("發票號碼")) if "發票號碼" in cols else None,
                "cbm": 0.0, "pairs": 0.0,
            }
        if block is None:
            continue
        cbm = _ch25_num(_ch26_cell(row, cols.get("CBM")))
        pairs = _ch25_num(_ch26_cell(row, cols.get("總雙數")))
        if cbm:
            block["cbm"] += cbm
        if pairs:
            block["pairs"] += pairs
    if block:
        items.extend(_ch04_c_finish_block(block, invoice_date))
    return items


def _ch04_c_sheet_total_rows(rows: list) -> List[Tuple[Optional[str], float]]:
    """格式 C 每個車次的「請款運費」欄 = 報價 + 超兩地卸貨 + 稅額 (含稅
    總額)，帳單自己算好的，用來跟程式擷取的費用明細加總互相勾稽。"""
    header_idx = next((i for i, r in enumerate(rows) if r and str(r[0] or "").strip() == "序號"), None)
    if header_idx is None:
        return []
    cols = _ch04_c_header_cols(rows[header_idx])
    if "請款運費" not in cols:
        return []
    entries: List[Tuple[Optional[str], float]] = []
    block_inv = None
    block_total = None
    for row in rows[header_idx + 1:]:
        if not row or all(v in (None, "") for v in row):
            continue
        seq = row[0]
        if isinstance(seq, (int, float)):
            if block_total is not None:
                entries.append((block_inv, block_total))
            inv_raw = _ch26_cell(row, cols.get("發票號碼")) if "發票號碼" in cols else None
            block_inv = re.sub(r"\s+", "", str(inv_raw)) if inv_raw not in (None, "") else None
            block_total = _ch25_num(_ch26_cell(row, cols.get("請款運費")))
    if block_total is not None:
        entries.append((block_inv, block_total))
    return entries


def ch04_c_sheet_totals(book) -> List[Dict]:
    totals: Dict[str, float] = {}
    for name, rows in book.sheets:
        if "上高" not in name:
            continue
        for inv, total in _ch04_c_sheet_total_rows(rows):
            if total is None:
                continue
            key = inv or "N/A"
            totals[key] = totals.get(key, 0.0) + total
    return [{"invoice_no": key, "grand_total": round(value, 2)} for key, value in totals.items()]


def parse_ch04_c_sheets(book) -> List[Dict]:
    for name, rows in book.sheets:
        if "上高" not in name:
            continue
        items = _ch04_c_parse_rows(rows)
        if items:
            supplier = rows[0][0] if rows and rows[0] and rows[0][0] else _CH04_SUPPLIER_DEFAULT
            return [{"header": _ch04_default_header(str(supplier).strip(), _CH04_CONSIGNEE_C), "items": items}]
    return []


def detect_ch04_format(book) -> str:
    names = [name for name, _rows in book.sheets]
    if any("上高" in n for n in names):
        return "C"
    if any(_ch04_b_is_total_sheet(rows) for _name, rows in book.sheets):
        return "B"
    return "A"


def parse_ch04_sheets(book) -> List[Dict]:
    fmt = detect_ch04_format(book)
    if fmt == "C":
        return parse_ch04_c_sheets(book)
    if fmt == "B":
        return parse_ch04_b_sheets(book)
    return parse_ch04_a_sheets(book)


register_supplier(
    "CH04", _CH04_SUPPLIER_DEFAULT,
    detect_ch04, None,
    sheet_parse=parse_ch04_sheets, sheet_totals=ch04_sheet_totals,
)


# ============================================================
# CH05-TRANS WAGON_HKD：TRANS WAGON INT'L (HK) CO.,LTD 進口雜費 INVOICE
# (文字型 PDF，1 頁 1 張 INVOICE，HKD)。USD 帳單是另一個代號 CH05-TRANS
# WAGON_USD (見 suppliers 共用註冊，欄位格式完全不同，分開寫)。
# ============================================================

_CH05H_SUPPLIER = "TRANS WAGON INT'L (HK) CO.,LTD"

_CH05H_HEADER_RE = re.compile(
    r"INVOICE NO:\s*(?P<no>\S+)\s+INV DATE:\s*(?P<y>\d{4})\.(?P<m>\d{1,2})\.(?P<d>\d{1,2})")
_CH05H_TO_RE = re.compile(r"TO:\s*(?P<to>.+)")
_CH05H_VESSEL_RE = re.compile(r"Vessel&&Voyage:\s*(?P<vessel>.+?)\s+B/L:\s*(?P<bl>\S+)")
_CH05H_POL_RE = re.compile(r"Port of Loading:\s*(?P<pol>.*?)\s+Q'TY:\s*(?P<qty>\S+)")
_CH05H_POD_RE = re.compile(r"Port of Discharge:\s*(?P<pod>.*?)\s+G\.W:\s*(?P<gw>\S+)")
_CH05H_CBM_RE = re.compile(r"CBM:\s*(?P<cbm>\S+)")
_CH05H_ETA_RE = re.compile(r"ETA:\s*(?P<y>\d{4})\.(?P<m>\d{1,2})\.(?P<d>\d{1,2})")
_CH05H_ITEM_RE = re.compile(
    r"^(?P<item>[A-Z][A-Z0-9 .'\-]*?)\s+[\d.]+\s+[\d.]+\s+HKD\s+(?P<amount>[\d.]+)\s",
    re.MULTILINE)
# "Electronic Release Order"／"Equipment Maintenance Charge" 這兩個項目名稱
# 是大小寫混合字，跟它們自己那欄固定 Q'TY「1.000」在 PDF 裡會疊字，
# pdfplumber 讀出來變成「Ord1e.r000」「1C.h0a0r0ge」這種英數混雜的亂碼，
# 不符合上面全大寫的 _CH05H_ITEM_RE，整筆漏抓 (2026-12-31 依
# 2025.02~2025.09 多份樣本驗證過，亂碼內容每次都一樣，金額固定 50.00)
_CH05H_GARBLED_ITEMS = [
    (re.compile(r"Electronic Release Ord1e\.r000\s+(?P<amount>[\d.]+)\s+HKD"), "Electronic Release Order"),
    (re.compile(r"Equipment Maintenance 1C\.h0a0r0ge\s+(?P<amount>[\d.]+)\s+HKD"), "Equipment Maintenance Charge"),
]


def detect_ch05_hkd(text: str) -> bool:
    return "TRANS WAGON INT'L (HK)" in text and "INVOICE NO:" in text


def parse_ch05_hkd(text: str) -> Dict:
    header_m = _CH05H_HEADER_RE.search(text)
    invoice_no = header_m.group("no") if header_m else "N/A"
    invoice_date = (_format_date_en(header_m.group("d"), header_m.group("m"), header_m.group("y"))
                    if header_m else "N/A")
    to_m = _CH05H_TO_RE.search(text)
    consignee = to_m.group("to").strip() if to_m else "N/A"
    vessel_m = _CH05H_VESSEL_RE.search(text)
    vessel = vessel_m.group("vessel").strip() if vessel_m else "N/A"
    bl_no = vessel_m.group("bl").strip() if vessel_m else "N/A"
    pol_m = _CH05H_POL_RE.search(text)
    pol = pol_m.group("pol").strip() or "N/A" if pol_m else "N/A"
    qty = pol_m.group("qty").strip() if pol_m else None
    pod_m = _CH05H_POD_RE.search(text)
    pod = pod_m.group("pod").strip() or "N/A" if pod_m else "N/A"
    gw = pod_m.group("gw").strip() if pod_m else None
    cbm_m = _CH05H_CBM_RE.search(text)
    cbm = cbm_m.group("cbm").strip() if cbm_m else None
    eta_m = _CH05H_ETA_RE.search(text)
    arrive_date = (_format_date_en(eta_m.group("d"), eta_m.group("m"), eta_m.group("y"))
                   if eta_m else "N/A")
    vol_parts = [p for p in (qty, gw, cbm) if p]
    volume = " / ".join(vol_parts) if vol_parts else "N/A"

    header = {
        "invoice_no": invoice_no, "invoice_date": invoice_date, "supplier": _CH05H_SUPPLIER,
        "consignee": consignee, "order_no": "N/A", "arrive_date": arrive_date, "onboard_date": "N/A",
        "bl_no": bl_no, "mbl_no": "N/A", "port_of_loading": pol, "port_of_discharge": pod,
        "volume": volume, "vessel": vessel, "container_no": "N/A", "shipper": "N/A",
    }
    items = []
    for m in _CH05H_ITEM_RE.finditer(text):
        amount = _ch25_num(m.group("amount"))
        if amount is None:
            continue
        items.append({"description": m.group("item").strip(), "amount": round(amount, 2), "vat": None})
    for pattern, label in _CH05H_GARBLED_ITEMS:
        gm = pattern.search(text)
        if gm:
            amount = _ch25_num(gm.group("amount"))
            if amount is not None:
                items.append({"description": label, "amount": round(amount, 2), "vat": None})
    return {"header": header, "items": items}


def _ch05h_total(text: str) -> Optional[float]:
    m = re.search(r"★TOTAL\s+[\d.]+\s+HKD\s+([\d.]+)", text)
    return _ch25_num(m.group(1)) if m else None


register_supplier(
    "CH05_HKD", _CH05H_SUPPLIER,
    detect_ch05_hkd, parse_ch05_hkd,
    extract_total=_ch05h_total,
)


# ---------------------------------------------------------------------------
# CH05-TRANS WAGON_USD：同一家貨代 (TRANS WAGON INT'L (HK) CO.,LTD) 的 3 種
# 版型，金額都是 USD。跟上面的 CH05_HKD (INVOICE NO:/INV DATE: 格式) 是不同
# 帳單版型，各自獨立判斷，互不影響。
#   格式 1「請款明細匯總表」：PDF 或 Excel，一列 = 一張發票，沒有費用明細。
#   格式 2「FREIGHT INVOICE」：PDF，一般費用明細帳單。
#   格式 3「STATEMENT + INVOICE」工作表成對出現：Excel，STATEMENT 才轉費用
#         明細，INVOICE 只取 INVOICE NO./Date 給整組用。
# ---------------------------------------------------------------------------

_CH05U_SUPPLIER = "TRANS WAGON INT'L (HK) CO.,LTD"


def _ch05u_default_header(**overrides) -> Dict:
    header = {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": _CH05U_SUPPLIER,
        "consignee": "N/A", "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "port_of_discharge": "N/A",
        "volume": "N/A", "vessel": "N/A", "container_no": "N/A", "shipper": "N/A",
    }
    header.update(overrides)
    return header


def detect_ch05_usd(text: str) -> bool:
    # CH05_HKD 是另一種帳單版型 (INVOICE NO:/INV DATE: 標籤)，用這個標籤排除
    if "INV DATE:" in text:
        return False
    # 緬甸 MM11-WAGON (suppliers_myanmar_streamlit.py) 也是同一家貨代
    # (TRANS WAGON INT'L (HK) CO.,LTD) 開的帳單，匯款帳戶欄剛好也印著
    # "TRANS WAGON INT'L (HK)CO.,LTD" 這個縮寫，會被下面的 nospace 比對誤判；
    # 用緬甸帳單獨有的收貨方字樣排除，讓 MM11 接手 (2026-12-29)
    if "MYANMAR POU CHEN" in text.upper():
        return False
    # CH10-廣東運通供應鏈管理有限公司的 Excel 帳單 (「進口運輸&代墊賬單」)
    # 付款資訊欄會印對方收款行「TRANS WAGON INT'L (HK) CO.,LTD.」的中轉
    # 代理資料，不是這份帳單自己的供應商；用 CH10 自己的公司全名排除，
    # 讓 CH10 接手 (2027-01-01)。
    if "广东运通供应链管理有限公司" in text:
        return False
    nospace = re.sub(r"\s+", "", text.upper()).replace("\u2019", "'")
    return "TRANSWAGONINT'L(HK)" in nospace


# --- 格式 1「請款明細匯總表」：PDF (一頁多列) ----------------------------

_CH05U_F1_MAIN_RE = re.compile(
    r"^(?P<date>\d{4}/\d{1,2}/\d{1,2})\s+(?P<bl>\S+)\s+(?P<invno>\S+)\s+"
    # 有些月份在「發票號碼」跟「發票金額」中間多一欄參考碼 (CPS發票號/工廠
    # 單號，內容五花八門："7004250911004"、"ID/BPH-25105A"、"0880000236"，
    # 不一定每一列都有)；用「有沒有小數點」分辨哪個才是金額，不是靠欄位
    # 位置 (2027-01-02 樣本「WAGON 9月7004 請款明細匯總表 IM/EX」)
    r"(?:(?P<mid>\S+)\s+)?(?P<amount>\d+\.\d+)\s*"
    # 表尾「負責人」欄不是我們要擷取的標準欄位，只用來確認這一列是真的資料
    # 列；內容五花八門 (純英文名字、"EVA/AIR"、"ID/BPH-25104AEVA" 這種代號跟
    # 名字黏在一起)，不限制字元種類，只要求欄位後面至少還有東西 (2027-01-02)
    r"(?:(?P<inline>\d{6,})\s*)?\S.*$"
)


def _ch05u_f1_pdf_parse(text: str) -> Dict:
    """匯總表 PDF：INV NO 欄位格很高，pdfplumber 逐行讀出來時，這一欄的值
    會拆成「主要那一列之前」「之後」兩段殘字，混進上一筆/下一筆記錄中間。
    沒有自帶 INV NO (inline) 的主要列，就近抓「正上方」跟「正下方」各一段
    殘字當作它自己的 Order No. (兩段都抓不到就 N/A)；有 inline 值的主要列
    不去動旁邊的殘字 (那些屬於鄰居)。(2026-12-28 依 ANSWER 逐筆驗證過)"""
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    kinds: List[object] = []
    for line in lines:
        if ("請款明細匯總表" in line or "貨代名稱" in line
                or ("發票日期" in line and "BL#" in line) or line.upper().startswith("TOTAL")):
            kinds.append("skip")
            continue
        m = _CH05U_F1_MAIN_RE.match(line)
        kinds.append(("main", m) if m else "frag")

    consumed = [False] * len(lines)
    items = []
    for i, k in enumerate(kinds):
        if not (isinstance(k, tuple) and k[0] == "main"):
            continue
        m = k[1]
        amount = _ch25_num(m.group("amount"))
        if amount is None:
            continue
        if m.group("mid"):
            order_parts = [m.group("mid")]
        elif m.group("inline"):
            order_parts = [m.group("inline")]
        else:
            order_parts = []
            if i > 0 and kinds[i - 1] == "frag" and not consumed[i - 1]:
                order_parts.append(lines[i - 1])
                consumed[i - 1] = True
            if i + 1 < len(kinds) and kinds[i + 1] == "frag" and not consumed[i + 1]:
                order_parts.append(lines[i + 1])
                consumed[i + 1] = True
        y, mo, d = m.group("date").split("/")
        items.append({
            "invoice_date": _format_date_en(d, mo, y),
            "invoice_no": m.group("invno"),
            "bl_no": m.group("bl"),
            "order_no": ", ".join(order_parts) if order_parts else "N/A",
            "description": "發票金額",
            "amount": round(amount, 2),
            "vat": None,
        })
    return {"header": _ch05u_default_header(), "items": items}


def _ch05u_f1_total(text: str) -> Optional[float]:
    m = re.search(r"TOTAL:\s*([\d.]+)", text)
    return _ch25_num(m.group(1)) if m else None


# --- 格式 2「FREIGHT INVOICE」：PDF ----------------------------------------

_CH05U_F2_LABELS = {
    "OCEANFREIGHTCHARGECFS": "OCEAN FREIGHT CHARGE CFS",
    "THC&LOCALCHARGESATPODCFS": "THC& LOCAL CHARGES AT POD CFS",
    "THC&LOCALCHARGESATPOLCFS": "THC& LOCAL CHARGES AT POL CFS",
    # 沒有另外收 THC 時，這兩個費用就不帶 "THC&" 前綴 (2026-12-31 樣本「普愛-
    # INVOICE PRIME 2038」)
    "LOCALCHARGESATPOLCFS": "LOCAL CHARGES AT POL CFS",
    "LOCALCHARGESATPODCFS": "LOCAL CHARGES AT POD CFS",
    "DOCFEE": "DOC FEE",
    "CUSTOMS": "CUSTOMS",
    "INSPECTION": "INSPECTION",
    "TRUCKING": "TRUCKING",
    # 併櫃 (CFS) 版面以外的另一種精簡費用名稱 (2026-12-31 樣本「PRIME ASIA
    # INVOICE 202608SEA2607029」)
    "POLCFSFEE": "POL CFS FEE",
    "POLDOCFEE": "POL DOC FEE",
}
# 這份 PDF 字型把英文詞組間距壓成 0，pdfplumber 讀出來黏在一起；已知的船名/
# 出貨方/港口照常見寫法補回空白 (只有這些值時用，不是通用規則)
_CH05U_F2_KNOWN_FIX = {
    "POUCHENVIETNAMENTERPRISELTD.": "POU CHEN VIETNAM ENTERPRISE LTD.",
    "STARSHIPDRACOV.2501N": "STARSHIP DRACO V.2501N",
    "HOCHIMINH(VIETNAM)": "HOCHIMINH (VIETNAM)",
    "HONGKONG(CHINA)": "HONG KONG(CHINA)",
    # SHIP TO 欄跨兩行 (公司名 + C/O 代收單位)，字型間距壓成 0 那份連公司名
    # 本身也黏在一起 (2026-12-31 樣本「2025年2月裕祥退運」)
    "PRIMEASIALEATHERCORPORATIONTAIWANBRANCH C/OYUEYUENLOGISTICSLIMITED":
        "PRIME ASIA LEATHER CORPORATION TAIWAN BRANCH C/O YUE YUEN LOGISTICS LIMITED",
}

_CH05U_F2_INVNO_RE = re.compile(r"INVOICE\s*NO\.?\s+(\S+)")
_CH05U_F2_DATE_RE = re.compile(r"INVOICE\s*DATE\s+(\d{2})-(\d{2})-(\d{4})")
_CH05U_F2_POL_RE = re.compile(r"POL\s*/\s*ETD:\s*(?P<pol>.+?)/(?P<mo>\d{2})-(?P<d>\d{2})-(?P<y>\d{4})")
_CH05U_F2_POD_RE = re.compile(r"POD\s*/\s*ETA:\s*(?P<pod>.+?)/(?P<mo>\d{2})-(?P<d>\d{2})-(?P<y>\d{4})")
_CH05U_F2_SHIPPER_RE = re.compile(r"SHIPPER:\s*(\S+)")
_CH05U_F2_BL_RE = re.compile(r"HOUSEB/LNO\.?:\s*(\S+)")
_CH05U_F2_VESSEL_RE = re.compile(r"VESSEL/VOY\s+(\S+)")
_CH05U_F2_PKGS_RE = re.compile(r"NO\.?\s*OFPKGS:\s*(\S+)")
_CH05U_F2_KGS_RE = re.compile(r"KGS/LBS\(G\):\s*(\S+)")
_CH05U_F2_CNTR_RE = re.compile(r"CNTR\.?\s*COUNT:\s*(\S+)")
_CH05U_F2_CUSTREF_RE = re.compile(r"CUST\.?\s*REF\.?\s*NO\.?[ \t]*(\S*)")
_CH05U_F2_TOTAL_RE = re.compile(r"TOTAL\s*AMOUNT\s*US\$?\s*([\d.]+)")
# SHIP TO 欄 (收貨/對帳客戶)：標籤跟公司名各自一行，公司名可能跨 1~2 行
# (第 2 行通常是 C/O 代收單位)，下一欄固定是 "POL/ETD:" (2026-12-31)
_CH05U_F2_SHIPTO_RE = re.compile(r"SHIP\s*TO\s*\n(?P<consignee>.+?)\nPOL\s*/\s*ETD", re.S)


def _ch05u_f2_fix(value: str) -> str:
    return _CH05U_F2_KNOWN_FIX.get(value.upper(), value)


def _ch05u_f2_consignee(text: str) -> str:
    m = _CH05U_F2_SHIPTO_RE.search(text)
    if not m:
        return "N/A"
    lines = [l.strip() for l in m.group("consignee").splitlines() if l.strip()]
    if not lines:
        return "N/A"
    return _ch05u_f2_fix(" ".join(lines))


def _ch05u_f2_num_unit(value: Optional[str]) -> Optional[str]:
    return re.sub(r"(\d)([A-Za-z])", r"\1 \2", value) if value else None


def detect_ch05_f2(text: str) -> bool:
    nospace = re.sub(r"\s+", "", text.upper())
    return "FREIGHTINVOICE" in nospace


def _ch05u_f2_item(line: str) -> Optional[Dict]:
    m = re.match(r"^(?P<label>.+?)\s+(?P<rate>[\d.]+)\s+(?P<qty>[\d.]+)\s+(?P<amount>[\d.]+)$", line)
    if not m:
        return None
    label = re.sub(r"\s+", "", m.group("label"))
    cjk_m = re.search(r"[\u4e00-\u9fff]", label)
    eng, cjk = (label[:cjk_m.start()], label[cjk_m.start():]) if cjk_m else (label, "")
    eng_fixed = _CH05U_F2_LABELS.get(eng.upper())
    if eng_fixed is None:
        return None
    amount = _ch25_num(m.group("amount"))
    if amount is None:
        return None
    desc = f"{eng_fixed} {cjk}".strip() if cjk else eng_fixed
    return {"description": desc, "amount": round(amount, 2), "vat": None}


def _ch05u_f2_parse(text: str) -> Dict:
    invno_m = _CH05U_F2_INVNO_RE.search(text)
    date_m = _CH05U_F2_DATE_RE.search(text)
    pol_m = _CH05U_F2_POL_RE.search(text)
    pod_m = _CH05U_F2_POD_RE.search(text)
    shipper_m = _CH05U_F2_SHIPPER_RE.search(text)
    bl_m = _CH05U_F2_BL_RE.search(text)
    vessel_m = _CH05U_F2_VESSEL_RE.search(text)
    pkgs_m = _CH05U_F2_PKGS_RE.search(text)
    kgs_m = _CH05U_F2_KGS_RE.search(text)
    cntr_m = _CH05U_F2_CNTR_RE.search(text)
    custref_m = _CH05U_F2_CUSTREF_RE.search(text)

    vol_parts = [p for p in (
        _ch05u_f2_num_unit(pkgs_m.group(1)) if pkgs_m else None,
        _ch05u_f2_num_unit(kgs_m.group(1)) if kgs_m else None,
        _ch05u_f2_num_unit(cntr_m.group(1)) if cntr_m else None,
    ) if p]

    header = _ch05u_default_header(
        invoice_no=invno_m.group(1).strip() if invno_m else "N/A",
        invoice_date=(_format_date_en(date_m.group(2), date_m.group(1), date_m.group(3))
                      if date_m else "N/A"),
        order_no=(custref_m.group(1).strip() if custref_m and custref_m.group(1).strip() else "N/A"),
        onboard_date=(_format_date_en(pol_m.group("d"), pol_m.group("mo"), pol_m.group("y"))
                      if pol_m else "N/A"),
        arrive_date=(_format_date_en(pod_m.group("d"), pod_m.group("mo"), pod_m.group("y"))
                     if pod_m else "N/A"),
        bl_no=bl_m.group(1).strip() if bl_m else "N/A",
        consignee=_ch05u_f2_consignee(text),
        port_of_loading=_ch05u_f2_fix(pol_m.group("pol").strip()) if pol_m else "N/A",
        port_of_discharge=_ch05u_f2_fix(pod_m.group("pod").strip()) if pod_m else "N/A",
        volume=" / ".join(vol_parts) if vol_parts else "N/A",
        vessel=_ch05u_f2_fix(vessel_m.group(1).strip()) if vessel_m else "N/A",
        shipper=_ch05u_f2_fix(shipper_m.group(1).strip()) if shipper_m else "N/A",
    )
    items = [item for line in text.splitlines()
             for item in [_ch05u_f2_item(line.strip())] if item]
    return {"header": header, "items": items}


def _ch05u_f2_total(text: str) -> Optional[float]:
    m = _CH05U_F2_TOTAL_RE.search(text)
    return _ch25_num(m.group(1)) if m else None


def parse_ch05_usd(text: str) -> Dict:
    if detect_ch05_f2(text):
        return _ch05u_f2_parse(text)
    return _ch05u_f1_pdf_parse(text)


def _ch05u_total(text: str) -> Optional[float]:
    if detect_ch05_f2(text):
        return _ch05u_f2_total(text)
    return _ch05u_f1_total(text)


# --- 格式 1「請款明細匯總表」：Excel (表頭依欄名定位，各工作表欄位不盡相同) --

def _ch05u_f1_header_cols(row: list) -> Optional[Dict[str, int]]:
    cols: Dict[str, int] = {}
    for idx, val in enumerate(row):
        name = str(val).strip() if val not in (None, "") else ""
        if not name:
            continue
        if name.startswith("發票日期"):
            cols["date"] = idx
        elif name.startswith("BL#") or name.startswith("BL＃"):
            cols["bl"] = idx
        elif name.startswith("發票號碼"):
            cols["invno"] = idx
        elif name.startswith("發票金額"):
            cols["amount"] = idx
        elif name.startswith("INV NO"):
            cols["ordno"] = idx
        elif name.startswith("FTY INV"):
            cols["fty"] = idx
    return cols if ("date" in cols and "amount" in cols) else None


def _ch05u_f1_order_part(value) -> Optional[str]:
    if value in (None, ""):
        return None
    if isinstance(value, str):
        parts = [p.strip() for p in value.split("\n") if p.strip()]
        return ", ".join(parts) if parts else None
    num = _ch25_num(value)
    return str(int(num)).zfill(10) if num is not None else None


def _ch05u_f1_excel_sheet(name: str, rows: List[list]) -> List[Dict]:
    header_idx = None
    cols = None
    for i, row in enumerate(rows):
        found = _ch05u_f1_header_cols(row)
        if found:
            header_idx, cols = i, found
            break
    if cols is None:
        return []
    groups = []
    for row in rows[header_idx + 1:]:
        if not row:
            continue
        date_val = _ch26_cell(row, cols.get("date"))
        invoice_date = _ch0102_date(date_val)
        amount = _ch25_num(_ch26_cell(row, cols.get("amount")))
        # 表尾「合計」列的日期欄是 '\xa0' (不換行空白)，不是真正的日期；
        # 只有真的能轉成日期的列才是資料列 (2026-12-28 依 IDEA7004/THE LOOK
        # 7006/IDEA 等工作表的 TOTAL: 列驗證過)
        if invoice_date is None or amount is None:
            continue
        order_parts = []
        if "fty" in cols:
            p = _ch05u_f1_order_part(_ch26_cell(row, cols["fty"]))
            if p:
                order_parts.append(p)
        if "ordno" in cols:
            p = _ch05u_f1_order_part(_ch26_cell(row, cols["ordno"]))
            if p:
                order_parts.append(p)
        bl = _ch26_cell(row, cols.get("bl"))
        invno = _ch26_cell(row, cols.get("invno"))
        header = _ch05u_default_header(
            consignee=name,
            invoice_no=str(invno).strip() if invno not in (None, "") else "N/A",
            invoice_date=invoice_date,
            order_no=", ".join(order_parts) if order_parts else "N/A",
            bl_no=str(bl).strip() if bl not in (None, "") else "N/A",
        )
        groups.append({"header": header, "items": [
            {"description": "發票金額", "amount": round(amount, 2), "vat": None,
             "_vt_sheet": name}
        ]})
    return groups


def _ch05u_f1_sheet_total(rows: List[list]) -> Optional[float]:
    """表尾「TOTAL:」是這張工作表好幾張發票的發票金額加總 (跟
    _ch05u_f1_excel_sheet() 用同一個表頭抓「發票金額」那一欄)。"""
    header_idx = None
    cols = None
    for i, row in enumerate(rows):
        found = _ch05u_f1_header_cols(row)
        if found:
            header_idx, cols = i, found
            break
    if cols is None or "amount" not in cols:
        return None
    for row in rows[header_idx + 1:]:
        if not row:
            continue
        if any(isinstance(c, str) and "TOTAL" in c.upper() for c in row):
            return _ch25_num(_ch26_cell(row, cols["amount"]))
    return None


def _ch05u_f1_sheet_totals(book) -> List[Dict]:
    """格式 1 (請款明細匯總表 Excel) 沒有單張發票各自的合計列，只有整張
    工作表 (好幾張發票) 的 TOTAL:，所以用 _vt_sheet 標記比對「整張工作表」
    的加總 (見 audit_invoice_totals() 的 whole_by_sheet)，不是逐張發票勾稽
    (2027-01-02 修正「格式1完全沒有總額可勾稽」，一律判「低」)。"""
    entries = []
    for name, rows in book.sheets:
        total = _ch05u_f1_sheet_total(rows)
        if total is not None:
            entries.append({"invoice_no": None, "sheet": name, "total": total})
    return entries


# --- 格式 3「STATEMENT + INVOICE」工作表成對出現：Excel --------------------

_CH05U_F3_CONSIGNEE = "YUE YUEN (ANFU) FOOTWEAR CO.,LTD"


def _ch05u_f3_sheet_kind(rows: List[list]) -> Optional[str]:
    for row in rows[:5]:
        for cell in row:
            if not isinstance(cell, str):
                continue
            upper = cell.upper()
            if "STATEMENT" in upper:
                return "statement"
            if "INVOICE" in upper:
                return "invoice"
    return None


def _ch05u_f3_header_row(rows: List[list]):
    for i, row in enumerate(rows):
        cells = [str(c).strip() if c not in (None, "") else "" for c in row]
        has_id_col = "FILE NO." in cells or "Invoice NO." in cells
        # 某些月份把「海運費」「當地費用」拆成兩張獨立的 STATEMENT+INVOICE
        # (工作表名稱結尾帶 "(OF)"／"(LC)")，各自的表頭只剩一欄籠統的
        # "Amount"／"D/R Amount"，不是 OCEAN FREIGHT/LOCAL CHARGES 兩欄並存
        # (2026-12-31 樣本「2026.03華泓進口運輸賬單」)。下面
        # _ch05u_f3_statement_items() 依工作表名稱判斷這筆籠統金額要標成
        # 哪一種費用。
        if has_id_col and any(c in cells for c in
                               ("OCEAN FREIGHT", "LOCAL CHARGES", "Amount", "D/R Amount")):
            return i, cells
    return None, None


# 工作表名稱結尾的括號標籤 -> 費用名稱。"OF"＝OCEAN FREIGHT、"LC" 開頭
# (含 "LC-差額" 這種帶備註的寫法) ＝LOCAL CHARGES；其餘 (例如「機器設備」)
# 直接照工作表名稱原文，不用猜 (2026-12-31 使用者規定：這種籠統欄位其實是
# 好幾項費用加總，標成單一精確費用名稱反而失真，照工作表名稱標最接近
# 原帳單本身的分類)
_CH05U_F3_SHEET_TAG_RE = re.compile(r"[(（]([^()（）]+)[)）]")


def _ch05u_f3_sheet_label(name: str) -> str:
    m = _CH05U_F3_SHEET_TAG_RE.search(name or "")
    if not m:
        return "OCEAN FREIGHT"
    tag = m.group(1).strip()
    tag_upper = tag.upper()
    if tag_upper == "OF" or tag_upper.startswith("OF-") or tag_upper.startswith("OF "):
        return "OCEAN FREIGHT"
    if tag_upper == "LC" or tag_upper.startswith("LC-") or tag_upper.startswith("LC "):
        return "LOCAL CHARGES"
    return tag


def _ch05u_f3_invoice_meta(rows: List[list]):
    invoice_no, invoice_date = "N/A", "N/A"
    for row in rows[:10]:
        for i, cell in enumerate(row):
            if not isinstance(cell, str):
                continue
            m = re.search(r"INVOICE NO\.?:\s*(\S+)", cell, re.I)
            if m:
                invoice_no = m.group(1).strip()
            elif re.fullmatch(r"INVOICE NO\.?:\s*", cell, re.I):
                # 標籤跟值分開兩個儲存格 (有些月份的合併儲存格拆法不同，
                # 2026-12-31 樣本「2026.03華泓進口運輸賬單」INV1 工作表)
                nxt = row[i + 1] if i + 1 < len(row) else None
                if isinstance(nxt, str) and nxt.strip():
                    invoice_no = nxt.strip()
            elif invoice_no == "N/A" and cell.strip().upper() == "A/C:":
                # 有些月份用「A/C:」標籤放發票號碼，不是銀行帳戶 (STATEMENT
                # 工作表的 A/C: 本身是空的，只有 INVOICE 工作表才有值)
                # (2027-01-02 樣本「2026.07 華泓進口運輸賬單」INV1~INV5)
                nxt = row[i + 1] if i + 1 < len(row) else None
                if isinstance(nxt, str) and nxt.strip():
                    invoice_no = nxt.strip()
            m2 = re.search(r"Date:\s*(\d{4})\.(\d{1,2})\.(\d{1,2})", cell)
            if m2:
                invoice_date = _format_date_en(m2.group(3), m2.group(2), m2.group(1))
            elif re.fullmatch(r"Date:\s*", cell, re.I):
                # 標籤跟值分開兩個儲存格，值可能是文字 "2026.07.20" 也可能
                # calamine 直接給日期物件 (2027-01-02 樣本同上 INV4/INV5)
                nxt = row[i + 1] if i + 1 < len(row) else None
                if isinstance(nxt, str):
                    m3 = re.match(r"(\d{4})\.(\d{1,2})\.(\d{1,2})", nxt.strip())
                    if m3:
                        invoice_date = _format_date_en(m3.group(3), m3.group(2), m3.group(1))
                else:
                    parsed = _ch0102_date(nxt)
                    if parsed:
                        invoice_date = parsed
    return invoice_no, invoice_date


def _ch05u_f3_statement_items(rows: List[list], sheet_name: str = "") -> List[Dict]:
    header_idx, cols = _ch05u_f3_header_row(rows)
    if header_idx is None:
        return []
    idx = {name: i for i, name in enumerate(cols) if name}
    file_col = idx.get("FILE NO.", idx.get("Invoice NO."))
    etd_col = idx.get("ETD", idx.get("Date"))
    items = []
    for row in rows[header_idx + 1:]:
        if not row:
            continue
        file_no = _ch26_cell(row, file_col)
        if not isinstance(file_no, str) or not file_no.strip():
            continue
        etd = _ch26_cell(row, etd_col)
        eta = _ch26_cell(row, idx.get("ETA"))
        bl = _ch26_cell(row, idx.get("HOUSE BILL NO."))
        common = {
            "order_no": file_no.strip(),
            "onboard_date": _ch0102_date(etd) or "N/A",
            "arrive_date": _ch0102_date(eta) or "N/A",
            "bl_no": str(bl).strip() if bl not in (None, "") else "N/A",
        }
        has_ocean_col = "OCEAN FREIGHT" in idx
        has_local_col = "LOCAL CHARGES" in idx
        if has_ocean_col or has_local_col:
            # 兩種費用各自有獨立欄位 (同一張 STATEMENT 裡並存)；DOC/HANDLING
            # CHARGES 兩欄不是每個月都有值，但有值時也要各自轉一筆，否則跟
            # 這一列自己的 D/R Amount (OCEAN+LOCAL+DOC+HANDLING 加總) 對不起來
            # (2026-12-31 樣本「2026.04華泓進口運輸賬單」2150 工作表，DOC 欄
            # 70.0 之前整筆漏算，金額稽核 TOTAL_NET_MISMATCH)
            ocean = _ch25_num(_ch26_cell(row, idx.get("OCEAN FREIGHT")))
            local = _ch25_num(_ch26_cell(row, idx.get("LOCAL CHARGES")))
            doc = _ch25_num(_ch26_cell(row, idx.get("DOC")))
            handling = _ch25_num(_ch26_cell(row, idx.get("HANDLING CHARGES")))
            if ocean:
                items.append({"description": "OCEAN FREIGHT", "amount": round(ocean, 2), "vat": None, **common})
            if local:
                items.append({"description": "LOCAL CHARGES", "amount": round(local, 2), "vat": None, **common})
            if doc:
                items.append({"description": "DOC FEE", "amount": round(doc, 2), "vat": None, **common})
            if handling:
                items.append({"description": "HANDLING CHARGES", "amount": round(handling, 2), "vat": None, **common})
        else:
            # 只有一欄籠統金額 ("Amount"／"D/R Amount")：這張 STATEMENT/INVOICE
            # 本身只對應一種費用，依工作表名稱判斷 (見 _ch05u_f3_sheet_label())
            amount = _ch25_num(_ch26_cell(row, idx.get("Amount", idx.get("D/R Amount"))))
            if amount:
                items.append({"description": _ch05u_f3_sheet_label(sheet_name),
                             "amount": round(amount, 2), "vat": None, **common})
    return items


def _ch05u_f3_excel(book) -> List[Dict]:
    groups = []
    pending_statement = None
    pending_name = ""
    for name, rows in book.sheets:
        kind = _ch05u_f3_sheet_kind(rows)
        if kind == "statement":
            pending_statement = rows
            pending_name = name
        elif kind == "invoice" and pending_statement is not None:
            invoice_no, invoice_date = _ch05u_f3_invoice_meta(rows)
            items = _ch05u_f3_statement_items(pending_statement, pending_name)
            if items:
                header = _ch05u_default_header(
                    consignee=_CH05U_F3_CONSIGNEE, invoice_no=invoice_no, invoice_date=invoice_date,
                )
                groups.append({"header": header, "items": items})
            pending_statement = None
    return groups


# STATEMENT 表尾的合計列，各月寫法不一 (有沒有幣別字樣、冒號前後空格都不
# 固定，2026-12-31 比對過 2024.12~2026.03 全部樣本)："**  TOTAL BALANCE
# DUE TO HKD  : | 4276.37"／"**  TOTAL BALANCE DUE TO | 11193.13"／
# "**  TOTAL BALANCE DUE TO: | 2961.38"
_CH05U_F3_TOTAL_RE = re.compile(r"TOTAL BALANCE DUE TO\s*(?:[A-Z]{3})?\s*:?\s*\|\s*([\d.]+)", re.I)


def _ch05u_f3_statement_total(rows: List[list]) -> Optional[float]:
    # OCEAN FREIGHT/LOCAL CHARGES 兩欄並存時，合計列同時有三個數字 (OCEAN
    # 小計、LOCAL 小計、D/R Amount 總計)；一定要照表頭欄位對應取 D/R Amount
    # 那一欄，不能抓列裡「第一個數字」(那是 OCEAN 小計，不是總額) (2027-01-02
    # 樣本「2026.05/06/07 華泓進口運輸賬單」2150/2151/2260 工作表，總額被
    # 誤讀成 OCEAN FREIGHT 小計，金額稽核整批 TOTAL_NET_MISMATCH)。
    _header_idx, cols = _ch05u_f3_header_row(rows)
    idx = {name: i for i, name in enumerate(cols) if name} if cols else {}
    total_col = idx.get("D/R Amount", idx.get("Amount"))
    for row in rows:
        cells = [str(c).strip() for c in row if c not in (None, "")]
        if not cells:
            continue
        joined = " | ".join(cells)
        if "TOTAL BALANCE DUE" in joined.upper():
            if total_col is not None:
                num = _ch25_num(_ch26_cell(row, total_col))
                if num is not None:
                    return num
            m = _CH05U_F3_TOTAL_RE.search(joined)
            if m:
                return _ch25_num(m.group(1))
    return None


def _ch05u_f3_sheet_totals(book) -> List[Dict]:
    """每張 STATEMENT 自己的合計列，對應配對的 INVOICE 發票號碼各自勾稽
    (一張 STATEMENT 只配一張 INVOICE，見 _ch05u_f3_excel())。"""
    totals = []
    pending_total = None
    for _, rows in book.sheets:
        kind = _ch05u_f3_sheet_kind(rows)
        if kind == "statement":
            pending_total = _ch05u_f3_statement_total(rows)
        elif kind == "invoice" and pending_total is not None:
            invoice_no, _ = _ch05u_f3_invoice_meta(rows)
            if invoice_no != "N/A":
                totals.append({"invoice_no": invoice_no, "total": pending_total})
            pending_total = None
    return totals


def parse_ch05_usd_sheets(book) -> List[Dict]:
    if any(_ch05u_f3_sheet_kind(rows) == "statement" for _, rows in book.sheets):
        return _ch05u_f3_excel(book)
    groups = []
    for name, rows in book.sheets:
        groups.extend(_ch05u_f1_excel_sheet(name, rows))
    return groups


def _ch05u_sheet_totals(book) -> List[Dict]:
    if any(_ch05u_f3_sheet_kind(rows) == "statement" for _, rows in book.sheets):
        return _ch05u_f3_sheet_totals(book)
    return _ch05u_f1_sheet_totals(book)


register_supplier(
    "CH05_USD", _CH05U_SUPPLIER,
    detect_ch05_usd, parse_ch05_usd,
    extract_total=_ch05u_total,
    sheet_parse=parse_ch05_usd_sheets,
    sheet_totals=_ch05u_sheet_totals,
)


# ---------------------------------------------------------------------------
# CH06-港橋美聯_HKD：港橋美聯物流有限公司 GQ MEI LING LOGISTICS LIMITED
# Excel 帳單，每個可見工作表是 1 張 INVOICE (「總單」「月結單」沒有費用表的
# 工作表會被表頭偵測自然跳過)。
# ---------------------------------------------------------------------------

_CH06_SUPPLIER = "港橋美聯物流有限公司 GQ MEI LING LOGISTICS LIMITED"
_CH06_PLATE_RE = re.compile(r"車牌[:：]\s*(\S+)")


def detect_ch06(text: str) -> bool:
    return "港橋美聯" in text or "GQ MEI LING" in text.upper()


def _ch06_default_header(**overrides) -> Dict:
    header = {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": _CH06_SUPPLIER,
        "consignee": "N/A", "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "port_of_discharge": "N/A",
        "volume": "N/A", "vessel": "N/A", "container_no": "N/A", "shipper": "N/A",
    }
    header.update(overrides)
    return header


def _ch06_norm(s) -> str:
    return re.sub(r"\s+", "", str(s)) if s not in (None, "") else ""


def _ch06_find_header(rows: List[list]) -> Optional[int]:
    for i, row in enumerate(rows[:15]):
        c0 = _ch06_norm(row[0]) if row else ""
        if c0 in ("交收日期", "提貨日期", "提货日期"):
            return i
    return None


def _ch06_cols(header_row: list) -> Dict[str, object]:
    cols: Dict[str, object] = {"fees": []}
    for idx, val in enumerate(header_row):
        name = str(val).strip() if val not in (None, "") else ""
        if not name:
            continue
        if name in ("LOT", "Prime Asia Ref#"):
            cols["ordno"] = idx
        elif name == "項目":
            cols["desc"] = idx
        elif name in ("件数", "總件数", "总件数"):
            cols["qty"] = idx
        elif name == "重量":
            cols["weight"] = idx
        elif _ch06_norm(name) in ("體積", "体积"):
            cols["cbm"] = idx
        elif _ch06_norm(name) in ("费用合计", "費用合計", "费用合計", "費用合计"):
            cols["total"] = idx
        elif name.endswith("費") or name.endswith("费") or name == "改文件":
            # "改文件" (改文件費，省略「費」字) 是收費項目，欄名沒有「費/费」
            # 字尾，加 KEY WORD 補進去 (2026-12-31 裕祥10月樣本：漏算這欄導致
            # 費用加總比帳單未稅總額少、誤判金額稽核不一致)
            cols["fees"].append((idx, name))
    return cols


def _ch06_header_meta(rows: List[list], header_idx: int):
    invoice_no, invoice_date, consignee = "N/A", "N/A", "N/A"
    for row in rows[:header_idx]:
        for i, cell in enumerate(row):
            if not isinstance(cell, str):
                continue
            upper = cell.upper()
            if "客戶" in cell and "CUSTOMER" in upper:
                m = re.search(r"[:：]\s*(.+)", cell)
                if m and m.group(1).strip():
                    consignee = m.group(1).strip()
            if "發票" in cell and "INVOICE" in upper and "NO" in upper:
                rest = [c for c in row[i + 1:] if c not in (None, "")]
                if rest:
                    invoice_no = str(rest[-1]).strip()
            if ("發票日期" in cell or "離廠日期" in cell) and "DATE" in upper:
                rest = [c for c in row[i + 1:] if c not in (None, "")]
                for c in rest:
                    if hasattr(c, "year"):
                        invoice_date = _ch0102_date(c) or "N/A"
                        break
    return invoice_no, invoice_date, consignee


def _ch06_fmt_num(value) -> str:
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    return str(value)


def _ch06_vol_piece(row: list, cols: Dict[str, object]) -> Optional[str]:
    qty = _ch26_cell(row, cols.get("qty"))
    weight = _ch26_cell(row, cols.get("weight"))
    cbm = _ch26_cell(row, cols.get("cbm"))
    parts = [p for p in (
        str(qty).strip() if qty not in (None, "") else None,
        f"{_ch06_fmt_num(weight)} KGS" if weight not in (None, "") else None,
        f"{_ch06_fmt_num(cbm)} CBM" if cbm not in (None, "") else None,
    ) if p]
    return " / ".join(parts) if parts else None


def _ch06_parse_sheet(rows: List[list], sheet_name: str) -> Optional[Dict]:
    header_idx = _ch06_find_header(rows)
    if header_idx is None:
        return None
    cols = _ch06_cols(rows[header_idx])
    if "total" not in cols or not cols["fees"]:
        return None
    invoice_no, invoice_date, consignee = _ch06_header_meta(rows, header_idx)

    data_start = header_idx + 1
    if data_start < len(rows):
        unit_row = rows[data_start]
        if any(isinstance(c, str) and c.strip().startswith("(") for c in unit_row if c not in (None, "")):
            data_start += 1

    items: List[Dict] = []
    cur: Optional[Dict] = None
    for row in rows[data_start:]:
        if not row or all(c in (None, "") for c in row):
            continue
        if any(isinstance(c, str) and "TOTAL" in c.upper() and ":" in c for c in row):
            break
        if any(isinstance(c, str) and _ch06_norm(c) in ("小計", "小计") for c in row):
            continue

        first_cell = row[0] if row else None
        desc_val = _ch26_cell(row, cols.get("desc"))
        ordno_val = _ch26_cell(row, cols.get("ordno"))
        is_main = hasattr(first_cell, "year") or (
            isinstance(desc_val, str) and "車牌" in desc_val)

        if is_main:
            vol_str = _ch06_vol_piece(row, cols)
            plate_m = _CH06_PLATE_RE.search(desc_val) if isinstance(desc_val, str) else None
            cur = {
                "order_parts": [str(ordno_val).strip()] if ordno_val not in (None, "") else [],
                "vol_parts": [vol_str] if vol_str else [],
                "desc": str(desc_val).strip() if desc_val not in (None, "") else "",
                "vessel": plate_m.group(1) if plate_m else "N/A",
                "date": first_cell,
                "refs": [],
            }
            for fidx, fname in cols["fees"]:
                amount = _ch25_num(_ch26_cell(row, fidx))
                if not amount:
                    continue
                item = {
                    "invoice_date": invoice_date, "invoice_no": invoice_no,
                    "description": f"{fname}（{cur['desc']}）" if cur["desc"] else fname,
                    "amount": round(amount, 2), "vat": None,
                    "order_no": ", ".join(cur["order_parts"]) if cur["order_parts"] else "N/A",
                    "onboard_date": _ch0102_date(cur["date"]) or "N/A",
                    "volume": "; ".join(cur["vol_parts"]) if cur["vol_parts"] else "N/A",
                    "vessel": cur["vessel"], "_vt_sheet": sheet_name,
                }
                items.append(item)
                cur["refs"].append(item)
            continue

        # 續列：A 欄空白、有 Order No (Prime Asia Ref#/LOT)，併入上一個主列
        if ordno_val not in (None, "") and cur is not None:
            cur["order_parts"].append(str(ordno_val).strip())
            vol_str = _ch06_vol_piece(row, cols)
            if vol_str:
                cur["vol_parts"].append(vol_str)
            new_order = ", ".join(cur["order_parts"])
            new_vol = "; ".join(cur["vol_parts"]) if cur["vol_parts"] else "N/A"
            for item in cur["refs"]:
                item["order_no"] = new_order
                item["volume"] = new_vol
            # 續列本身也有費用欄位值時 (金額已算進這張發票的费用合计，只是
            # 拆開印在續列，例如同一個 Ref# 分兩批入倉各自計費、或另外加一筆
            # 報關費)：另外生出一筆費用列，不能只併入 Order No/材積就漏掉
            # 金額 (2026-12-31 裕祥11月/2月樣本回報「低」才查出：費用加總
            # 比帳單未稅總額少)
            row_desc = (str(desc_val).strip() if isinstance(desc_val, str) and desc_val.strip()
                        else cur["desc"])
            for fidx, fname in cols["fees"]:
                amount = _ch25_num(_ch26_cell(row, fidx))
                if not amount:
                    continue
                item = {
                    "invoice_date": invoice_date, "invoice_no": invoice_no,
                    "description": f"{fname}（{row_desc}）" if row_desc else fname,
                    "amount": round(amount, 2), "vat": None,
                    "order_no": new_order, "onboard_date": _ch0102_date(cur["date"]) or "N/A",
                    "volume": new_vol, "vessel": cur["vessel"], "_vt_sheet": sheet_name,
                }
                items.append(item)
                cur["refs"].append(item)
            continue

        # 附加列：A 欄空白、B 欄文字、费用合计有數字 (例「DHL14票…」月結附加費)
        b_val = row[1] if len(row) > 1 else None
        total_val = _ch26_cell(row, cols.get("total"))
        if isinstance(b_val, str) and b_val.strip() and total_val not in (None, ""):
            amount = _ch25_num(total_val)
            if amount:
                items.append({
                    "invoice_date": invoice_date, "invoice_no": invoice_no,
                    "description": b_val.strip(), "amount": round(amount, 2), "vat": None,
                    "order_no": "N/A", "onboard_date": "N/A", "volume": "N/A", "vessel": "N/A",
                    "_vt_sheet": sheet_name,
                })

    if not items:
        return None
    return {"header": _ch06_default_header(consignee=consignee), "items": items}


def parse_ch06_sheets(book) -> List[Dict]:
    groups = []
    for name, rows in book.sheets:
        parsed = _ch06_parse_sheet(rows, name)
        if parsed:
            groups.append(parsed)
    return groups


def _ch06_sheet_total(rows: List[list]) -> Optional[float]:
    """「TOTAL:」後面接「HKD」再接金額 (同一列)，取 TOTAL: 右邊第一個數字。"""
    for row in rows:
        for i, cell in enumerate(row):
            if isinstance(cell, str) and "TOTAL" in cell.upper() and ":" in cell:
                for cell2 in row[i + 1:]:
                    v = _ch25_num(cell2)
                    if v:
                        return round(v, 2)
    return None


def ch06_sheet_totals(book) -> List[Dict]:
    """每張工作表 = 1 張獨立發票 (各自的發票號碼、各自的 TOTAL)，一定要帶
    "invoice_no" + "sheet" 兩個鍵，稽核才會各自比對「這張工作表自己的
    items vs 自己的 TOTAL」。全部填 invoice_no=None 會被
    audit_invoice_totals() 當成「整份檔案合計」，拿全部工作表的 items 加總
    去比對最後一次迴圈留下的那張總額，巨額誤判不一致 (2026-12-31 CH06
    裕祥10月等樣本回報「低」才查出)。"""
    entries = []
    for name, rows in book.sheets:
        header_idx = _ch06_find_header(rows)
        if header_idx is None:
            continue  # 「總單」「月結單」等沒有費用表的工作表不查核
        total = _ch06_sheet_total(rows)
        if total:
            invoice_no, _, _ = _ch06_header_meta(rows, header_idx)
            entries.append({"invoice_no": invoice_no, "sheet": name, "total": total})
    return entries


register_supplier(
    "CH06_HKD", _CH06_SUPPLIER,
    detect_ch06, None, sheet_totals=ch06_sheet_totals,
    sheet_parse=parse_ch06_sheets,
)


# ---------------------------------------------------------------------------
# CH09-DSV SZ_USD：DSV Air & Sea Co., Ltd. ShenZhen Branch 的 Statement -
# Open Items 發票清單 Excel，每一列 = 一張發票 (同 CH05 格式 1 的做法)。
# 欄位依表頭名稱定位，新舊版欄位不同 (新版多 Factory code 右邊的訂單號欄，
# 舊版多一個序號欄、有 Dispute 欄、沒有訂單號欄)。
# ---------------------------------------------------------------------------

_CH09_SUPPLIER = "DSV Air & Sea Co., Ltd. ShenZhen Branch"


def detect_ch09_usd(text: str) -> bool:
    upper = text.upper()
    return "DSV AIR & SEA" in upper and "SHENZHEN" in upper and "STATEMENT" in upper


def _ch09_default_header(**overrides) -> Dict:
    header = {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": _CH09_SUPPLIER,
        "consignee": "N/A", "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "port_of_discharge": "N/A",
        "volume": "N/A", "vessel": "N/A", "container_no": "N/A", "shipper": "N/A",
    }
    header.update(overrides)
    return header


def _ch09_date(value) -> Optional[str]:
    if hasattr(value, "year") and hasattr(value, "month") and hasattr(value, "day"):
        return _format_date_en(value.day, value.month, value.year)
    if isinstance(value, str):
        m = re.match(r"^(\d{4})/(\d{1,2})/(\d{1,2})$", value.strip())
        if m:
            return _format_date_en(m.group(3), m.group(2), m.group(1))
    return None


def _ch09_consignee(rows: List[list]) -> str:
    for row in rows[:20]:
        if any(isinstance(c, str) and "Statement - Open Items" in c for c in row):
            for c in row:
                if isinstance(c, str) and c.strip() and "Statement - Open Items" not in c:
                    return c.strip()
    return "N/A"


def _ch09_order_no(value) -> str:
    text = str(value).strip() if value not in (None, "") else ""
    if not text:
        return "N/A"
    if "/" in text:
        # 「~」範圍 (例 YYAH...60~YYAH...62) 照原文保留，只把「/」分隔符換成「, 」
        text = ", ".join(p.strip() for p in text.split("/") if p.strip())
    return text


def _ch09_header_cols(header_row: list) -> Dict[str, int]:
    cols: Dict[str, int] = {}
    for idx, val in enumerate(header_row):
        name = str(val).strip().rstrip(".") if val not in (None, "") else ""
        if not name:
            continue
        low = name.lower()
        if low == "invoice date":
            cols["date"] = idx
        elif low == "invoice no":
            cols["invno"] = idx
        elif low == "details":
            cols["details"] = idx
        elif low == "invoice amount":
            cols["amount"] = idx
        elif low == "factory code":
            cols["factory"] = idx
    return cols


def _ch09_parse_sheet(rows: List[list], sheet_name: str = "") -> Optional[Dict]:
    header_idx = None
    for i, row in enumerate(rows[:40]):
        if any(isinstance(v, str) and v.strip().rstrip(".") == "Invoice no" for v in row):
            header_idx = i
            break
    if header_idx is None:
        return None
    cols = _ch09_header_cols(rows[header_idx])
    if "date" not in cols or "amount" not in cols:
        return None
    consignee = _ch09_consignee(rows)
    items = []
    for row in rows[header_idx + 1:]:
        if not row:
            continue
        if any(isinstance(c, str) and "Final balance" in c for c in row):
            break
        invoice_date = _ch09_date(_ch26_cell(row, cols.get("date")))
        amount = _ch25_num(_ch26_cell(row, cols.get("amount")))
        if invoice_date is None or amount is None:
            continue
        invno = _ch26_cell(row, cols.get("invno"))
        details = _ch26_cell(row, cols.get("details"))
        order_no = _ch09_order_no(_ch26_cell(row, cols["factory"] + 1)) if "factory" in cols else "N/A"
        details_s = str(details).strip() if details not in (None, "") else ""
        items.append({
            "invoice_date": invoice_date,
            "invoice_no": str(invno).strip() if invno not in (None, "") else "N/A",
            "description": f"Invoice amount（{details_s}）" if details_s else "Invoice amount",
            "amount": round(amount, 2), "vat": None,
            "order_no": order_no,
            # 一張工作表 = 一個客戶代碼，裡面有幾十張不同發票號碼，但只有一個
            # Final balance 合計：標記來自哪張工作表，讓金額稽核各自跟自己
            # 工作表的合計比，不要跟其他工作表的列加在一起 (見
            # extract_utils_streamlit.py audit_invoice_totals() 的
            # rows_tag_sheet 說明，2027-01-01 使用者回報多工作表誤判「低」)
            "_vt_sheet": sheet_name,
        })
    if not items:
        return None
    return {"header": _ch09_default_header(consignee=consignee), "items": items}


def parse_ch09_sheets(book) -> List[Dict]:
    groups = []
    for name, rows in book.sheets:
        parsed = _ch09_parse_sheet(rows, name)
        if parsed:
            groups.append(parsed)
    return groups


def _ch09_sheet_total(rows: List[list], cols: Dict[str, int]) -> Optional[float]:
    for row in rows:
        if any(isinstance(c, str) and "Final balance" in c for c in row):
            return _ch25_num(_ch26_cell(row, cols.get("amount")))
    return None


def ch09_sheet_totals(book) -> List[Dict]:
    """查核：Invoice amount 加總 = Final balance（USD）。「Final balance」列
    的金額跟品項列的 Invoice amount 同一欄 (新舊版欄位都一樣)。"""
    entries = []
    for name, rows in book.sheets:
        header_idx = None
        for i, row in enumerate(rows[:40]):
            if any(isinstance(v, str) and v.strip().rstrip(".") == "Invoice no" for v in row):
                header_idx = i
                break
        if header_idx is None:
            continue
        cols = _ch09_header_cols(rows[header_idx])
        if "amount" not in cols:
            continue
        total = _ch09_sheet_total(rows[header_idx + 1:], cols)
        if total is None:
            continue
        entries.append({"invoice_no": None, "sheet": name, "total": round(total, 2)})
    return entries


register_supplier(
    "CH09_USD", _CH09_SUPPLIER,
    detect_ch09_usd, None,
    sheet_parse=parse_ch09_sheets, sheet_totals=ch09_sheet_totals,
)


# ---------------------------------------------------------------------------
# CH15-德迅：德迅（中國）貨運代理有限公司 (RMB)。2 種 Excel 格式：
#   格式 A：上高增值税月结清单 (只轉 Sheet1，Sheet2/3 是分拆副本不轉)。
#   格式 B：YS 运输／拖车费 月结清单 (「运输费用」「拖车费用」兩個工作表)。
# ---------------------------------------------------------------------------

_CH15_SUPPLIER = "德迅（中國）貨運代理有限公司"
# 格式 B 的 ACCOUNT FULL NAME 欄印英文拼音，已知值照對帳單抬頭補回中文全名
_CH15_CONSIGNEE_FIX = {
    "SHANGGAOYISENINDUSTRYCO.,LTD.": "上高裕盛工业有限公司",
}


def detect_ch15(text: str) -> bool:
    return "德迅" in text or "info.shanghai@kuehne-nagel.com" in text


def _ch15_default_header(**overrides) -> Dict:
    header = {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": _CH15_SUPPLIER,
        "consignee": "N/A", "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "port_of_discharge": "N/A",
        "volume": "N/A", "vessel": "N/A", "container_no": "N/A", "shipper": "N/A",
    }
    header.update(overrides)
    return header


def _ch15_consignee(value) -> str:
    if value in (None, ""):
        return "N/A"
    text = re.sub(r"\s+", "", str(value)).strip()
    fixed = _CH15_CONSIGNEE_FIX.get(text.upper())
    if fixed:
        return fixed
    m = re.search(r"(.+?有限公司)", str(value))
    return m.group(1) if m else str(value).strip()


def _ch15_bl(value) -> str:
    if value in (None, ""):
        return "N/A"
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    return str(value).strip()


# --- 格式 A：上高增值税月结清单 (Sheet1) -------------------------------------

_CH15A_FEE_COLS = ("CCAM", "卸货费", "报关费", "查验费")
_CH15A_CCAM_LABEL = "代理中国海关舱单申报费（CCAM）"


def _ch15a_cols(header_row: list) -> Optional[Dict[str, int]]:
    cols: Dict[str, int] = {}
    for idx, val in enumerate(header_row):
        name = str(val).strip() if val not in (None, "") else ""
        if name in ("ACCOUNT FULL NAME", "ITEM DATE", "ITEM NUMBER", "KN NO", "SO", "关单号",
                    "CBM", "CCAM", "卸货费", "报关费", "查验费", "税率", "charge code"):
            cols[name] = idx
    return cols if "ITEM NUMBER" in cols and "ITEM DATE" in cols else None


def _ch15a_date(value) -> Optional[str]:
    if isinstance(value, str):
        m = re.match(r"^(\d{4})\.(\d{1,2})\.(\d{1,2})$", value.strip())
        if m:
            return _format_date_en(m.group(3), m.group(2), m.group(1))
    return _ch09_date(value)


def _ch15a_parse(rows: List[list]) -> Optional[Dict]:
    header_idx = None
    cols = None
    for i, row in enumerate(rows[:15]):
        found = _ch15a_cols(row)
        if found:
            header_idx, cols = i, found
            break
    if cols is None:
        return None
    consignee = "N/A"
    items: List[Dict] = []
    for row in rows[header_idx + 1:]:
        if not row:
            continue
        invoice_no = _ch26_cell(row, cols.get("ITEM NUMBER"))
        invoice_date = _ch15a_date(_ch26_cell(row, cols.get("ITEM DATE")))
        if not invoice_no or invoice_date is None:
            continue
        if consignee == "N/A":
            consignee = _ch15_consignee(_ch26_cell(row, cols.get("ACCOUNT FULL NAME")))
        charge_code = _ch26_cell(row, cols.get("charge code"))
        suffix = f"（charge code {charge_code}）" if charge_code not in (None, "") else ""
        common = {
            "invoice_no": str(invoice_no).strip(), "invoice_date": invoice_date,
            "order_no": str(_ch26_cell(row, cols.get("SO")) or "N/A"),
            "bl_no": _ch15_bl(_ch26_cell(row, cols.get("KN NO"))),
            "mbl_no": str(_ch26_cell(row, cols.get("关单号")) or "N/A").strip(),
            "volume": (f"{_ch06_fmt_num(round(_ch25_num(_ch26_cell(row, cols['CBM'])) or 0, 2))} CBM"
                       if "CBM" in cols and _ch26_cell(row, cols["CBM"]) not in (None, "") else "N/A"),
        }
        fees = []
        for fname in _CH15A_FEE_COLS:
            if fname not in cols:
                continue
            amount = _ch25_num(_ch26_cell(row, cols[fname]))
            if amount:
                label = _CH15A_CCAM_LABEL if fname == "CCAM" else fname
                fees.append((f"{label}{suffix}", amount))
        if not fees:
            continue
        if len(fees) == 1:
            vat = _ch25_num(_ch26_cell(row, cols.get("税率")))
            desc, amount = fees[0]
            items.append({**common, "description": desc, "amount": round(amount, 2),
                          "vat": round(vat, 2) if vat else None})
        else:
            for desc, amount in fees:
                items.append({**common, "description": desc, "amount": round(amount, 2), "vat": None})
            vat = _ch25_num(_ch26_cell(row, cols.get("税率")))
            if vat:
                items.append({**common,
                              "description": f"VAT {_ch06_fmt_num(round(vat, 2))}（本列 {len(fees)} 項費用合計稅額）",
                              "amount": 0, "vat": round(vat, 2)})
    if not items:
        return None
    return {"header": _ch15_default_header(consignee=consignee), "items": items}


# --- 格式 B：YS 运输／拖车费 月结清单 ----------------------------------------

_CH15B_FEE_NAMES = {
    "CNY": "运费（欄名 CNY）",
    "装卸费": "装卸费",
    "重箱费": "重箱费",
    "公路运输费用": "公路运输费用",
    "报关费300": "报关费300",
}


def _ch15b_cols(header_row: list) -> Optional[Dict[str, int]]:
    cols: Dict[str, int] = {}
    for idx, val in enumerate(header_row):
        name = str(val).strip() if val not in (None, "") else ""
        if name in ("ACCOUNT FULL NAME", "KN NO", "关单号", "SO", "备注", "CBM") or name in _CH15B_FEE_NAMES:
            cols[name] = idx
    return cols if "ACCOUNT FULL NAME" in cols and "SO" in cols else None


def _ch15b_parse_sheet(sheet_name: str, rows: List[list]) -> Optional[Dict]:
    header_idx = None
    cols = None
    for i, row in enumerate(rows[:15]):
        found = _ch15b_cols(row)
        if found:
            header_idx, cols = i, found
            break
    if cols is None:
        return None
    consignee = "N/A"
    items: List[Dict] = []
    fee_total = 0.0
    for row in rows[header_idx + 1:]:
        if not row:
            continue
        so_val = _ch26_cell(row, cols.get("SO"))
        account = _ch26_cell(row, cols.get("ACCOUNT FULL NAME"))
        if not so_val or not account:
            continue
        if consignee == "N/A":
            consignee = _ch15_consignee(account)
        common = {
            "order_no": str(so_val).strip(),
            "bl_no": _ch15_bl(_ch26_cell(row, cols.get("KN NO"))),
            "mbl_no": str(_ch26_cell(row, cols.get("关单号")) or "N/A").strip(),
            "container_no": str(_ch26_cell(row, cols.get("备注")) or "N/A").strip(),
            "volume": (f"{_ch06_fmt_num(round(_ch25_num(_ch26_cell(row, cols['CBM'])) or 0, 2))} CBM"
                       if "CBM" in cols and _ch26_cell(row, cols["CBM"]) not in (None, "") else "N/A"),
        }
        for col_name, label in _CH15B_FEE_NAMES.items():
            if col_name not in cols:
                continue
            amount = _ch25_num(_ch26_cell(row, cols[col_name]))
            if amount:
                items.append({**common, "description": f"{label}（{sheet_name}）",
                              "amount": round(amount, 2), "vat": None})
                fee_total += amount
    # 表尾只有合計稅額 (沒有逐列稅額欄) 時，另加 1 列 VAT
    for row in rows:
        for i, cell in enumerate(row):
            if isinstance(cell, str) and _ch06_norm(cell) == "VAT":
                vat = _ch25_num(_ch26_cell(row, i + 1))
                if vat:
                    items.append({"description": f"VAT（表尾稅額）（{sheet_name}）",
                                  "amount": 0, "vat": round(vat, 2)})
    if not items:
        return None
    return {"header": _ch15_default_header(consignee=consignee), "items": items}


def parse_ch15_sheets(book) -> List[Dict]:
    sheet_names = {n for n, _ in book.sheets}
    if "运输费用" in sheet_names or "拖车费用" in sheet_names:
        groups = []
        for name, rows in book.sheets:
            parsed = _ch15b_parse_sheet(name, rows)
            if parsed:
                groups.append(parsed)
        return groups
    for name, rows in book.sheets:
        if name == "Sheet1":
            parsed = _ch15a_parse(rows)
            return [parsed] if parsed else []
    return []


def _ch15a_total(rows: List[list]) -> Optional[float]:
    """格式 A 表尾：D 欄 (index 3) 有數字、A 欄空白的那一列就是總額。"""
    for row in rows:
        if row and (row[0] in (None, "")) and len(row) > 3:
            v = _ch25_num(row[3])
            if v:
                return round(v, 2)
    return None


def _ch15b_total_transport(rows: List[list], cols: Dict[str, int]) -> Optional[float]:
    """「运输费用」表尾：A 欄寫「上高」那一列、CNY 欄位的值，是
    CNY+重箱费+公路运输费用 的合計；另外要加表尾「裝卸費合計」(A 欄空白、
    裝卸費欄有數字的那一列)。"""
    shangao = handling = None
    for row in rows:
        c0 = str(_ch26_cell(row, 0) or "").strip()
        if c0 == "上高" and "CNY" in cols:
            v = _ch25_num(_ch26_cell(row, cols["CNY"]))
            if v:
                shangao = v
        elif not c0 and "装卸费" in cols and handling is None:
            v = _ch26_cell(row, cols["装卸费"])
            if v not in (None, ""):
                handling = _ch25_num(v)
    if shangao is None or handling is None:
        return None
    return round(shangao + handling, 2)


def _ch15b_total_towed(rows: List[list]) -> Optional[float]:
    """「拖车费用」表尾：先數值列、後標籤列 (反過來)，標籤「总金额」那一
    欄的上一列同欄數值，就是 报关费+VAT 已經算好的總金額。"""
    for i, row in enumerate(rows):
        for ci, cell in enumerate(row):
            if isinstance(cell, str) and _ch06_norm(cell) == "总金额" and i > 0:
                v = _ch26_cell(rows[i - 1], ci)
                if v not in (None, ""):
                    return round(_ch25_num(v), 2)
    return None


def ch15_sheet_totals(book) -> List[Dict]:
    """兩種格式的表尾總額都是「含稅」(見 _ch15b_total_towed()：报关费+VAT
    已經算好)，要放進 grand_total 才會跟 extracted_sum+vat_sum 比對，放進
    total (未稅) 一定對不起來 (2027-01-01 回報 CH15 所有發票都 TOTAL_NET_
    MISMATCH 才查出)。格式 B 「运输费用」「拖车费用」是同一份檔案的兩個
    部分合計 (沒有各自的發票號碼可以分開查)，要加總成一筆再查，不能各自
    回傳一筆 invoice_no=None——audit_invoice_totals() 對 invoice_no=None
    的處理是『取代上一筆』不是『加總』，兩筆都回傳只會留下最後一筆，
    拿去跟全部明細比對 (同一種誤判見 CH06 的 ch06_sheet_totals() 說明)。"""
    sheet_names = {n for n, _ in book.sheets}
    if "运输费用" in sheet_names or "拖车费用" in sheet_names:
        transport = towed = None
        for name, rows in book.sheets:
            if name == "运输费用":
                cols = _ch15b_cols(next((r for r in rows[:15] if _ch15b_cols(r)), []))
                transport = _ch15b_total_transport(rows, cols) if cols else None
            elif name == "拖车费用":
                towed = _ch15b_total_towed(rows)
        total = (transport or 0) + (towed or 0)
        return [{"invoice_no": None, "sheet": None, "grand_total": round(total, 2)}] if total else []
    for name, rows in book.sheets:
        if name == "Sheet1":
            total = _ch15a_total(rows)
            if total:
                return [{"invoice_no": None, "sheet": None, "grand_total": total}]
    return []


register_supplier(
    "CH15", _CH15_SUPPLIER,
    detect_ch15, None,
    sheet_parse=parse_ch15_sheets, sheet_totals=ch15_sheet_totals,
)


# ===================== CH10-廣東運通 =====================
# 广东运通供应链管理有限公司（RMB）。共用「寬表」解析引擎 (日後 CH08/12/13/
# 14/17/19 若版型相同可以直接重用這些函式，見同資料夾修改說明.md)。
# 格式 1 (上高「中港車」4 區塊 + 物流園，3 層表頭+跨列合計) 結構特殊、不與
# 其他格式共用，本次先略過，只做格式 2~9。

_CH10_SUPPLIER = "广东运通供应链管理有限公司"

_CH10_INFO_DATE = {"日期", "港车日期", "报关进口时间", "约柜日期", "派送日期"}
_CH10_INFO_WORK = {"工作编号", "工作号", "发票号码"}
_CH10_INFO_CUSTOMS = {"进口报关单号", "报关单号"}
_CH10_INFO_DESC = {
    "项目", "柜型", "装卸地", "还柜堆场", "HK提货仓", "始發地", "始发地", "目的地",
    "名稱", "名称", "起运地-目的地", "起运地-目的地/车型", "车型",
    "报关厂区与监管方式", "中港车型",
}
_CH10_INFO_VESSEL = {"车牌号/柜号", "车牌", "车牌号", "车牌/柜号"}
_CH10_INFO_COUNT = {"件数", "箱数", "箱數"}
_CH10_INFO_PAIR = {"双数", "雙數"}
_CH10_INFO_WEIGHT = {"重量", "重量KG", "毛重KG"}
_CH10_INFO_CBM = {"CBM", "体积", "体积CBM", "体积/CBM"}
# 非貨運項目標記：這類列不是某一車次/貨櫃的運費，不沿用上一列的起運地/
# 目的地/車牌 (CH10 格式4 寶成對帳單-運通「代付款」列)。
_CH10_NONCARGO_DESC = {"代付款"}
# 這個資訊欄只在自己這一列有值才算，不沿用上一列 (CH10 格式2 安福進口，
# HK提货仓每批不一定都寫，跟起運地/目的地/項目這種整批共用的欄位不同)。
_CH10_NOCARRY_DESC = {"HK提货仓"}

_CH10_CONTAINER_RE = re.compile(r"^[A-Za-z]{4}\d{7}$")
_CH10_CONSIGNEE_RE = re.compile(r"(?:TO[:：]|客户名称[:：])\s*(.+?有限公司)")
# 「成品鞋運輸費對帳單」版面 (安福-香港 成品鞋) 整份帳單完全沒有「TO:」或
# 「客户名称:」字樣。CH10 其他版面 (例如「进口运费总表」) 已確認安福路線
# 客戶是「裕元（安福）制鞋有限公司」，CH04 中資富華的同路線格式 A 也是固定
# 這家客戶，所以這個版面找不到客戶名稱時改用這個固定值 (使用者 2027-01-01
# 確認；回歸樣本 sample3 同步更新)。
_CH10_CHENGPINXIE_TITLE_RE = re.compile(r"成品鞋運輸費對帳單|成品鞋运输费对账单")
_CH10_CONSIGNEE_FALLBACK = "裕元（安福）制鞋有限公司"
_CH10_HEADER_KEYWORDS = (
    {"序号"} | _CH10_INFO_DATE | _CH10_INFO_WORK | _CH10_INFO_CUSTOMS
    | _CH10_INFO_DESC | _CH10_INFO_VESSEL | _CH10_INFO_COUNT | _CH10_INFO_PAIR
    | _CH10_INFO_WEIGHT | _CH10_INFO_CBM
)
_CH10_FOOTER_TAX_RE = re.compile(r"税额|税率|税费|税金|稅額|稅率|稅費|稅金")
# 合計/小計欄關鍵字：用「負向後顧」排除「不含税/不含稅」，避免「運費(不含稅)」
# 這種費用欄被誤判成合計欄 (CH10 格式3 安福出口，繁體字樣)。
_CH10_SUMMARY_RE = re.compile(r"小计|合计|价税|小計|合計|價稅|(?<!不)含税|(?<!不)含稅")


def _ch10_norm(value) -> str:
    if value in (None, ""):
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def detect_ch10(text: str) -> bool:
    return _CH10_SUPPLIER in text


def _ch10_default_header(consignee: str = "N/A") -> Dict:
    return {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": _CH10_SUPPLIER,
        "consignee": consignee, "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "port_of_discharge": "N/A",
        "volume": "N/A", "vessel": "N/A", "container_no": "N/A", "shipper": "N/A",
    }


def _ch10_consignee(rows: List[list]) -> str:
    # 2027-01-02：「中港賬」表部分月份 (2025.02、2025.04) 原帳單沒印
    # 「客户名称：」標籤，抓不到值時固定回傳 "N/A"，不要用其他工作表的
    # consignee 回填——同系列「運通XX月請款明細」有些檔案一張表會混兩個
    # 客戶，跨表 fallback 不安全。抓不到的情況已加進 validation_streamlit.py
    # 的 SUPPLIER_WARN_ONLY_HEADER_FIELDS["CH10"]，只降到「中」，不是 ERROR。
    for row in rows[:6]:
        for cell in row:
            if isinstance(cell, str):
                m = _CH10_CONSIGNEE_RE.search(cell)
                if m:
                    return m.group(1).strip()
    for row in rows[:3]:
        for cell in row:
            if isinstance(cell, str) and _CH10_CHENGPINXIE_TITLE_RE.search(cell):
                return _CH10_CONSIGNEE_FALLBACK
    return "N/A"


def _ch10_fee_label(value) -> str:
    return _ch06_fmt_num(value) if isinstance(value, float) else str(value).strip()


def _ch10_split_vessel(value):
    """「车牌号/柜号」欄：有「/」時前段＝車牌 (Vessel)，後段符合「4字母+7數字」
    才是貨櫃號；沒有「/」時整段符合貨櫃格式就當貨櫃號，否則當車牌。"""
    if value in (None, ""):
        return "N/A", "N/A"
    text = str(value).strip()
    if "/" in text:
        left, right = text.split("/", 1)
        left, right = left.strip(), right.strip()
        vessel = left if left else "N/A"
        container = right if right and _CH10_CONTAINER_RE.match(right) else "N/A"
        return vessel, container
    if _CH10_CONTAINER_RE.match(text):
        return "N/A", text
    # 不是貨櫃格式、也沒有中文字 (車牌一定有省份簡稱)，不是真車牌，兩欄都不填
    # (CH10 格式2 安福進口「HSU2087515」這類西文代號，答案兩欄都留 N/A)。
    if not re.search(r"[\u4e00-\u9fff]", text):
        return "N/A", "N/A"
    return text, "N/A"


def _ch10_build_volume(vol: Dict, has_cbm_col: bool = False) -> str:
    parts = []
    if vol.get("count") not in (None, ""):
        parts.append(f"{_ch06_fmt_num(vol['count'])} 件")
    if vol.get("pair") not in (None, ""):
        parts.append(f"{_ch06_fmt_num(vol['pair'])} 雙")
    if vol.get("weight") not in (None, ""):
        # 有 CBM 欄的格式，重量維持原始小數位 (整數也印出 ".0"，例如
        # 「4490.0 KGS」，CH10 格式6 實測)；沒有 CBM 欄的格式則去掉 ".0"
        # (CH10 格式2 實測)。兩種格式的 ANSWER 慣例不同，用有沒有 CBM 欄分流。
        w = vol["weight"]
        parts.append(f"{w if has_cbm_col else _ch06_fmt_num(w)} KGS")
    if vol.get("cbm") not in (None, ""):
        parts.append(f"{_ch06_fmt_num(vol['cbm'])} CBM")
    return " / ".join(parts) if parts else "N/A"


def _ch10_build_order_no(customs_val, work_val) -> str:
    parts = []
    if customs_val not in (None, ""):
        parts.append(_ch10_fee_label(customs_val))
    if work_val not in (None, ""):
        parts.append(_ch10_fee_label(work_val))
    return " / ".join(parts) if parts else "N/A"


def _ch10_find_header(rows: List[list]) -> Optional[int]:
    """表頭列：前 15 列中，含 3 個以上資訊欄關鍵字的那一列。"""
    for i in range(min(15, len(rows))):
        row = rows[i]
        texts = [_ch10_norm(c) for c in row if isinstance(c, str) and c.strip()]
        hits = sum(1 for kw in _CH10_HEADER_KEYWORDS if any(kw in t for t in texts))
        if hits >= 3:
            return i
    return None


def _ch10_header_names(rows: List[list], h_idx: int):
    """表頭最多再延伸 2 列 (兩層/三層表頭)：下一列全是文字 (非資料列) 才當
    表頭延伸列；某欄位在延伸列的名稱是「金额」時，往上一層找真正的名稱。"""
    header_rows = [rows[h_idx]]
    for extra in range(1, 3):
        idx = h_idx + extra
        if idx >= len(rows):
            break
        row = rows[idx]
        if row and row[0] not in (None, ""):
            break
        header_rows.append(row)
    ncols = max(len(r) for r in header_rows)
    names: List[Optional[str]] = []
    for c in range(ncols):
        name = None
        for r in reversed(header_rows):
            val = r[c] if c < len(r) else None
            if isinstance(val, str):
                v = _ch10_norm(val)
                if v and v != "金额":
                    name = v
                    break
        names.append(name)
    data_start = h_idx + len(header_rows)
    return names, data_start


def _ch10_classify_cols(names: List[Optional[str]]):
    """欄位分類：資訊欄/稅額欄/合計欄(跳過)/費用欄 (其他欄)。"""
    info: Dict[int, str] = {}
    tax_idx: List[int] = []
    fee_idx: List[int] = []
    special_idx: List[int] = []  # 只有「不含税金额」欄時 (寶成八厂汇总)
    for i, name in enumerate(names):
        if not name:
            continue
        if name in _CH10_INFO_DATE:
            info[i] = "date"
        elif name in _CH10_INFO_WORK:
            info[i] = "work"
        elif name in _CH10_INFO_CUSTOMS:
            info[i] = "customs"
        elif name in _CH10_INFO_DESC:
            info[i] = "desc"
        elif name in _CH10_INFO_VESSEL:
            info[i] = "vessel"
        elif name in _CH10_INFO_COUNT:
            info[i] = "count"
        elif name in _CH10_INFO_PAIR:
            info[i] = "pair"
        elif name in _CH10_INFO_WEIGHT:
            info[i] = "weight"
        elif name in _CH10_INFO_CBM:
            info[i] = "cbm"
        elif name in ("不含税金额", "不含稅金額"):
            special_idx.append(i)
        elif (_CH10_SUMMARY_RE.search(name)
              or name.endswith("不含税") or name.endswith("不含稅")
              or name in ("金额", "金額")):
            continue
        elif name.startswith(("税额", "税金", "稅額", "稅金")):
            tax_idx.append(i)
        else:
            fee_idx.append(i)
    return info, tax_idx, fee_idx, special_idx


def _ch10_find_total_row(rows: List[list], data_start: int, info_cols: List[int],
                          fee_candidates: List[int]) -> Optional[int]:
    """合計/小計列：掃整列找「合计」「小计」文字 (可能在第 0 欄，也可能在
    某個資訊欄的位置，例如 HK提货仓 欄位置寫「小计：」)；都沒有文字標籤時
    (某些表尾合計列直接留空)，改用結構判斷：所有資訊欄都是空的、費用欄
    至少一半有數字。"""
    for i in range(data_start, len(rows)):
        row = rows[i]
        if not row:
            continue
        if any(isinstance(c, str) and ("合计" in c or "小计" in c or "合計" in c or "小計" in c)
               for c in row):
            return i
        info_all_blank = all(_ch26_cell(row, c) in (None, "") for c in info_cols)
        fee_has_nums = sum(1 for c in fee_candidates if _ch25_num(_ch26_cell(row, c)) is not None)
        if info_all_blank and fee_candidates and fee_has_nums >= max(1, len(fee_candidates) // 2):
            return i
    return None


def _ch10_validate_fees(rows: List[list], data_start: int, total_idx: Optional[int],
                         candidate_idx: List[int]) -> List[int]:
    """有合計列時，只留下合計列有數字、且等於自己資料列加總的費用欄 (排除
    「平均每雙運費」「提货费55/CBM」這類計算用輔助欄，見修改說明規則4)。"""
    if total_idx is None:
        return candidate_idx
    total_row = rows[total_idx]
    keep = []
    for i in candidate_idx:
        total_val = _ch25_num(_ch26_cell(total_row, i))
        if total_val is None:
            continue
        data_sum = 0.0
        for r in range(data_start, total_idx):
            v = _ch25_num(_ch26_cell(rows[r], i))
            if v:
                data_sum += v
        if abs(total_val - data_sum) <= 0.05:
            keep.append(i)
    return keep


def _ch10_footer_tax(rows: List[list], start_idx: int) -> Optional[float]:
    """整張工作表都沒有逐列稅額欄時，從表尾「税额/税率/税费/税金」那一列
    找稅額總計 (該列文字右邊第一個數字)。"""
    for r in range(start_idx, len(rows)):
        row = rows[r]
        if not row:
            continue
        for ci, cell in enumerate(row):
            if isinstance(cell, str) and _CH10_FOOTER_TAX_RE.search(_ch10_norm(cell)):
                for cell2 in row[ci + 1:]:
                    v = _ch25_num(cell2)
                    if v:
                        return v
                break
    return None


def _ch10_date_plausible(value) -> bool:
    """部分帳單的日期欄位可能印錯成很早的年份 (CH10 樣本4 整列印成
    1902 年，前後列都是 2026 年，應是原帳單人工輸入或轉檔毀損)。這種值
    不可信，當成缺值處理，沿用上一列的日期 (前一列剛好就是正確答案)。"""
    year = getattr(value, "year", None)
    return True if year is None else year >= 2000


def _ch10_wide_table_items(sheet_name: str, rows: List[list]) -> Tuple[List[Dict], Optional[float]]:
    """回傳 (items, grand_total)。grand_total 取自合計列本身印的數字 (費用欄
    +稅額欄加總)，不是明細加總算出來的 (_ch10_validate_fees 已確認費用欄
    合計列=明細加總，這裡另外回傳合計列原始值給 ch10_sheet_totals() 做勾稽，
    2027-01-02 修正「CH10 完全沒有總額可勾稽」，見 KH10 修改說明)。"""
    h_idx = _ch10_find_header(rows)
    if h_idx is None:
        return [], None
    names, data_start = _ch10_header_names(rows, h_idx)
    info, tax_idx, fee_idx, special_idx = _ch10_classify_cols(names)
    total_idx = _ch10_find_total_row(rows, data_start, list(info.keys()), fee_idx + special_idx)
    valid_fee_idx = _ch10_validate_fees(rows, data_start, total_idx, fee_idx + special_idx)
    if not valid_fee_idx:
        return [], None
    special_set = set(special_idx)
    tax_pairs: Dict[int, int] = {}
    for t in tax_idx:
        if (t - 1) in valid_fee_idx:
            tax_pairs[t - 1] = t
    has_any_tax = bool(tax_pairs)
    data_end = total_idx if total_idx is not None else len(rows)

    grand_total = None
    if total_idx is not None:
        total_row = rows[total_idx]
        pretax_total = sum(_ch25_num(_ch26_cell(total_row, i)) or 0 for i in valid_fee_idx)
        vat_total_row = sum(_ch25_num(_ch26_cell(total_row, t)) or 0 for t in tax_pairs.values())
        if pretax_total or vat_total_row:
            grand_total = round(pretax_total + vat_total_row, 2)

    date_col = next((i for i, c in info.items() if c == "date"), None)
    work_col = next((i for i, c in info.items() if c == "work"), None)
    customs_col = next((i for i, c in info.items() if c == "customs"), None)
    desc_cols = sorted(i for i, c in info.items() if c == "desc")
    vessel_col = next((i for i, c in info.items() if c == "vessel"), None)
    count_col = next((i for i, c in info.items() if c == "count"), None)
    pair_col = next((i for i, c in info.items() if c == "pair"), None)
    weight_col = next((i for i, c in info.items() if c == "weight"), None)
    cbm_col = next((i for i, c in info.items() if c == "cbm"), None)

    last_date = None
    last_desc: Dict[int, str] = {}
    last_vessel = None
    last_vol = {"count": None, "pair": None, "weight": None, "cbm": None}
    items: List[Dict] = []

    for r in range(data_start, data_end):
        row = rows[r]
        if not row:
            continue
        date_val = _ch26_cell(row, date_col) if date_col is not None else None
        if date_val is not None and not isinstance(date_val, str) and _ch10_date_plausible(date_val):
            last_date = date_val
        for dc in desc_cols:
            v = _ch26_cell(row, dc)
            if v not in (None, ""):
                last_desc[dc] = _ch10_norm(v)
            elif names[dc] in _CH10_NOCARRY_DESC:
                last_desc[dc] = ""  # 這一列自己空白就不沿用上一列 (例如HK提货仓)
        if vessel_col is not None:
            v = _ch26_cell(row, vessel_col)
            if v not in (None, "", "/"):
                last_vessel = v
        for key, col in (("count", count_col), ("pair", pair_col),
                          ("weight", weight_col), ("cbm", cbm_col)):
            if col is not None:
                v = _ch26_cell(row, col)
                # 「/」是帳單自己標示「不適用」的空值 (例如「代付款」列)，
                # 不當成材積資料 (CH10 格式6 實測)。
                if v not in (None, "", "/"):
                    last_vol[key] = v

        fee_vals: Dict[int, float] = {}
        for i in valid_fee_idx:
            v = _ch25_num(_ch26_cell(row, i))
            if v:
                fee_vals[i] = v
        if not fee_vals:
            continue  # 續列只補資訊 (日期/項目等沿用)，沒有費用可轉

        marker = next((_ch10_norm(_ch26_cell(row, dc)) for dc in desc_cols
                       if _ch10_norm(_ch26_cell(row, dc)) in _CH10_NONCARGO_DESC), None)
        if marker is not None:
            # 「代付款」這類非貨運項目的列：不沿用上一列的起運地/目的地/車牌
            # (CH10 格式4，寶成對帳單-運通)。只改這一列輸出，carry 狀態不動。
            desc_text = marker
            vessel, container = "N/A", "N/A"
            volume = "N/A"
        else:
            desc_text = " ".join(last_desc.get(dc, "") for dc in desc_cols if last_desc.get(dc))
            vessel, container = _ch10_split_vessel(last_vessel)
            volume = _ch10_build_volume(last_vol, cbm_col is not None)
        customs_val = _ch26_cell(row, customs_col) if customs_col is not None else None
        work_val = _ch26_cell(row, work_col) if work_col is not None else None
        order_no = _ch10_build_order_no(customs_val, work_val)

        row_items = []
        row_vat_sum = 0.0
        for i, amount in fee_vals.items():
            label = names[i] if i not in special_set else (
                "代垫费" if "代垫" in sheet_name else "运费")
            desc = f"{label}（{desc_text}）" if desc_text else label
            row_items.append({
                "description": desc, "amount": round(amount, 2), "vat": None,
                "order_no": order_no, "onboard_date": last_date if last_date else "N/A",
                "volume": volume, "vessel": vessel, "container_no": container,
            })
            tax_i = tax_pairs.get(i)
            if tax_i is not None:
                tax_v = _ch25_num(_ch26_cell(row, tax_i))
                if tax_v:
                    row_vat_sum += tax_v
        if len(row_items) == 1 and row_vat_sum:
            row_items[0]["vat"] = round(row_vat_sum, 2)
        elif len(row_items) > 1 and row_vat_sum:
            row_items.append({
                "description": f"税额（{desc_text}）" if desc_text else "税额",
                "amount": "N/A", "vat": round(row_vat_sum, 2),
                "order_no": order_no, "onboard_date": last_date if last_date else "N/A",
                "volume": volume, "vessel": vessel, "container_no": container,
            })
        items.extend(row_items)

    if not has_any_tax and items:
        footer_vat = _ch10_footer_tax(rows, data_end)
        if footer_vat:
            items.append({"description": "税额（合计）", "amount": "N/A",
                          "vat": round(footer_vat, 2)})
            grand_total = round((grand_total or 0) + footer_vat, 2)
    return items, grand_total


def _ch10_is_adc_vertical(rows: List[list]) -> bool:
    for row in rows[:8]:
        texts = {_ch10_norm(c) for c in row if isinstance(c, str)}
        if "费用明细" in texts and "金额" in texts:
            return True
    return False


def _ch10_adc_vertical_items(sheet_name: str, rows: List[list]) -> Tuple[List[Dict], Optional[float]]:
    """回傳 (items, grand_total)。直式派送單 (寶成 ADC 账单派送)：每列 1 個
    費用 (费用明细／金额)；工作编号/日期/件数/重量/体积只在第一列，後面各列
    沿用。

    合計/小計列：標籤文字可能在第 0 欄，也可能跟「费用明细」同一欄，或是
    偏到隔壁欄 (「计价单位」欄位置，0436 宝成ADC账单派送10T.xls 的「国内
    运费」「香港派送」兩張表都是這樣)，所以整列掃描找含「合计」「小计」的
    文字，值固定讀「金额」欄同一列 (2027-01-02 修正：原本只認第 0 欄或
    「费用明细」欄的標籤，漏讀這種偏欄帳單，也漏把「小计」列誤當成真費用
    項目列，見 KH10 修改說明)。一張表可能有好幾段工作批號各自的「小计」
    (有些批號全部金額是 0)，要逐段加總；段落加總完後如果還有一個單獨的
    「合计」列 (沒有對應「小计」段落)，才退回用它的值 (沒有「小计」可加總
    時)，避免「合计」只是重複小計加總的總和又被多算一次。
    有「汇率」換算列 (香港/异地派送費常見 HKD→人民幣) 時，換算列之後的合計/
    稅額已經是換算後的數字，跟品項金額 (原幣別，沒有逐筆換算) 對不起來，
    不能再採信；換算列之前已經加總的小計/合計 (仍是品項原幣別) 維持有效，
    照樣可以勾稽。"""
    header_idx = None
    cols: Dict[str, int] = {}
    for i, row in enumerate(rows[:10]):
        texts = [(_ch10_norm(c), j) for j, c in enumerate(row) if isinstance(c, str)]
        names = {t for t, _ in texts}
        if "费用明细" in names and "金额" in names:
            header_idx = i
            for t, j in texts:
                if t == "工作编号":
                    cols["work"] = j
                elif t in ("日期", "派送日期"):
                    cols["date"] = j
                elif t == "项目":
                    cols["desc"] = j
                elif t == "件数":
                    cols["count"] = j
                elif t in ("重量KG", "重量"):
                    cols["weight"] = j
                elif t in ("体积CBM", "体积"):
                    cols["cbm"] = j
                elif t == "费用明细":
                    cols["fee_name"] = j
                elif t == "金额":
                    cols["amount"] = j
            break
    if header_idx is None or "fee_name" not in cols or "amount" not in cols:
        return [], None

    work_no = date_val = desc_text = volume = last_fee_name = None
    items: List[Dict] = []
    amt_col = cols["amount"]
    after_fx = False
    pretax_sum = grand_sum = 0.0
    has_pretax = has_grand = False
    for r in range(header_idx + 1, len(rows)):
        row = rows[r]
        if not row:
            continue
        if any(isinstance(c, str) and "汇率" in c for c in row):
            # 「汇率」換算列之後的合計/稅額列 (常見於香港/异地派送費 HKD→
            # 人民幣換算) 已經是換算後的數字，跟品項金額 (原幣別，沒有逐筆
            # 換算) 對不起來，不能再採信；換算列之前已經加總的小計/合計
            # 維持有效 (仍是品項原幣別，可以勾稽)，2027-01-02 修正：原本整
            # 張表直接放棄稽核，改成只放棄換算列之後的部分。
            after_fx = True
            continue
        # 同一列可能「第 0 欄」跟「標籤欄」都含合計/小計文字 (例如 sample7.xls
        # 第 0 欄固定印「合计」當列印格線，標籤欄才是真正的「小计（不含税
        # 金额）：」)：優先採用含「小计」字樣的候選，才不會被不夠具體的
        # 「合计」蓋過去、漏判 is_sub。
        _markers = [_ch10_norm(c) for c in row if isinstance(c, str) and ("合计" in c or "小计" in c)]
        marker = next((m for m in _markers if "小计" in m), None) or (_markers[0] if _markers else None)
        if marker is not None:
            val = _ch25_num(_ch26_cell(row, amt_col)) if not after_fx else None
            if val is not None:
                is_sub = "小计" in marker
                is_grand_label = "含税" in marker and "不含税" not in marker
                is_pretax_label = "不含税" in marker or marker.rstrip("：:") in ("小计", "合计")
                # 「小计」一定是某一段工作批號自己的小計，一律加總；「合计」
                # 沒有對應「小计」字樣時，只在這個類別 (未稅/含稅) 還沒抓到
                # 值時才採用 (單一段落帳單的唯一合計列)；已經用「小计」加總
                # 過的類別再看到「合计」列，視為同一段落的重複總計 (多段落
                # 帳單常見，例如 0436 宝成ADC账单派送10T.xls 的「国内运费」
                # 表)，不可再加一次，否則會被多算 (2027-01-02 修正)。
                # 有時段落小計加總完後，還會印一列「合计」但標籤欄卻誤植
                # 「小计」字樣 (跟真正的段落小計同名)，內容其實是前面
                # 幾段小計的加總重述，不是新的一段 (見 20254714宝成六厂
                # 账单派送3T ADC拼YS6.xls「香港派送 ADC/YS6」表，2027-01-02
                # 修正)：值剛好等於目前已加總的金額時，視為重述，不要再
                # 加一次，否則會被多算。
                if is_grand_label and (is_sub or not has_grand):
                    if is_sub and has_grand and abs(val - grand_sum) < 0.05:
                        pass
                    else:
                        grand_sum += val
                        has_grand = True
                elif is_pretax_label and (is_sub or not has_pretax):
                    if is_sub and has_pretax and abs(val - pretax_sum) < 0.05:
                        pass
                    else:
                        pretax_sum += val
                        has_pretax = True
            continue
        if any(isinstance(c, str) and _ch10_norm(c).rstrip("：:").startswith("税额") for c in row):
            # 獨立一列的「税额(6%):」(跟「小计」「合计（含税…）」分開列印，
            # 不是同一欄的換算備註)：稅額已經從 grand-pretax 算出來，這一列
            # 不能再當成費用項目轉 (不然金額被多算一次，稽核會誤判不一致，
            # 見 20260307宝成六厂账单派送3T YS6 拼单ADC.xls「香港派送 ADC」
            # 表 2027-01-02 修正)。
            continue
        if isinstance(row[0], str) and row[0].lstrip().startswith(("公司帐号", "开户行", "开户公司名", "盖")):
            continue
        if "work" in cols:
            v = _ch26_cell(row, cols["work"])
            if v not in (None, ""):
                work_no = v
        if "date" in cols:
            v = _ch26_cell(row, cols["date"])
            if v not in (None, ""):
                date_val = v
        if "desc" in cols:
            v = _ch26_cell(row, cols["desc"])
            if v not in (None, ""):
                desc_text = _ch10_norm(v)
        if volume is None:
            vol = {"count": _ch26_cell(row, cols.get("count")),
                   "weight": _ch26_cell(row, cols.get("weight")),
                   "cbm": _ch26_cell(row, cols.get("cbm"))}
            if any(v not in (None, "") for v in vol.values()):
                volume = _ch10_build_volume(vol, "cbm" in cols)
        fee_name = _ch26_cell(row, cols["fee_name"])
        amount = _ch25_num(_ch26_cell(row, amt_col))
        if not amount:
            continue
        if not fee_name or not isinstance(fee_name, str):
            # 同一筆費用拆成好幾張單號/收據 (備註欄 ①②③)，除了第一筆，
            # 後面幾列「费用明细」欄沒有再印名稱，沿用上一筆有名稱的費用
            # 列 (2027-01-02 修正，見 20260937宝成-ADC账单派送40HQ.xls
            # 「香港派送ADC」表「登记费」「停车费」各拆 3 張單號)。
            fee_name = last_fee_name
        if not fee_name or not isinstance(fee_name, str):
            continue
        last_fee_name = fee_name
        desc = f"{fee_name.strip()}（{desc_text}）" if desc_text else fee_name.strip()
        items.append({
            "description": desc, "amount": round(amount, 2), "vat": None,
            "order_no": _ch10_build_order_no(None, work_no),
            "onboard_date": date_val if date_val else "N/A",
            "volume": volume or "N/A",
        })

    if not items:
        return [], None

    pretax = pretax_sum if has_pretax else None
    grand = grand_sum if has_grand else None
    if pretax is not None and grand is not None and grand > pretax:
        items.append({"description": "税额（合计）", "amount": "N/A",
                      "vat": round(grand - pretax, 2)})
    grand_total = grand if grand is not None else pretax
    return items, (round(grand_total, 2) if grand_total is not None else None)


def _ch10_skip_sheet(name: str) -> bool:
    norm = _ch10_norm(name)
    if norm in ("汇总表", "开票信息"):
        return True
    if "中港賬" in norm and "汇总" in norm:
        return True
    if "运杂费请款明细表" in norm or "请款批号明细表" in norm:
        return True
    return False


def _ch10_sheet_items_and_total(name: str, rows: List[list]) -> Tuple[List[Dict], Optional[float]]:
    if _ch10_is_adc_vertical(rows):
        return _ch10_adc_vertical_items(name, rows)
    return _ch10_wide_table_items(name, rows)


def parse_ch10_sheets(book) -> List[Dict]:
    groups = []
    for name, rows in book.sheets:
        if not rows or _ch10_skip_sheet(name):
            continue
        consignee = _ch10_consignee(rows)
        items, _grand_total = _ch10_sheet_items_and_total(name, rows)
        if items:
            groups.append({"header": _ch10_default_header(consignee), "items": items})
    return groups


def ch10_sheet_totals(book) -> List[Dict]:
    """沒有發票號碼可以分組，全部工作表都歸在同一組 (invoice_no=N/A)，
    所以合計改成整份檔案加總成一筆 (仿照 CH12 的做法，見 ch12_sheet_totals
    說明)：帶 "sheet" 鍵的逐表稽核機制假設每個分組只對到一張工作表，CH10
    全部工作表擠在同一個 N/A 分組，逐表稽核只會抓到分組裡「第一筆品項」
    剛好來自哪張工作表，其餘有合計的工作表會被忽略 (2027-01-02 修正「CH10
    完全沒有總額可勾稽」)。

    只有「每一張有品項的工作表都抓得到自己的合計」才加總回傳；只要有
    任何一張工作表有品項卻抓不到合計 (例如新版面還沒涵蓋)，整份檔案
    就不給合計 (保持 NO_TOTAL_AUDIT/低，不要硬湊一個只算到部分工作表的
    合計，會跟全部品項的加總對不起來，變成假的 TOTAL_GRAND_MISMATCH，
    比「未勾稽」更糟)。"""
    total = 0.0
    for name, rows in book.sheets:
        if not rows or _ch10_skip_sheet(name):
            continue
        items, grand_total = _ch10_sheet_items_and_total(name, rows)
        if not items:
            continue
        if not grand_total:
            return []
        total += grand_total
    return [{"invoice_no": None, "grand_total": round(total, 2)}] if total else []


# ---- 格式 9：中国电子发票 (增值税专用发票) PDF -------------------------
# 共用解析器：CH10/CH16/CH18/CH22/CH25 的中国电子发票版型都走這支函式。
_CH10_PDF_BUYER_SELLER_RE = re.compile(
    r"购\s*名称[：:]\s*(?P<buyer>.+?)\s*销\s*名称[：:]\s*(?P<seller>.+)")
_CH10_PDF_INVNO_RE = re.compile(r"发票号码[：:]\s*(\d+)")
_CH10_PDF_DATE_RE = re.compile(r"开票日期[：:]\s*(\d{4})年(\d{1,2})月(\d{1,2})日")
_CH10_PDF_ITEM_RE = re.compile(
    r"^(?P<desc>.+?)\s+(?:(?P<unit>月|次|票|批|件|年|台|吨|艘|箱)\s+)?(?P<qty>[\d.]+)\s+"
    r"(?P<price>[\d.]+)\s+(?P<amount>[\d.]+)\s+(?P<rate>免税|\d+(?:\.\d+)?%)\s+(?P<vat>\*+|[\d.]+)$")
# 「（小写）」跟金額中間可能有空白在符號前面 (CH22 dzfp_ 全電發票樣本：
# 「（小写） ¥1088.00」)，符號前後都容許空白。
_CH10_PDF_GRAND_RE = re.compile(r"（小写）\s*[¥￥]?\s*([\d,]+\.?\d*)")


def _parse_cn_vat_invoice_pdf(text: str) -> Dict:
    """中国电子发票 (增值税专用发票)：购方=CONSIGNEE、销方=SUPPLIER；每個
    項目名稱／金額／稅額同列 (換行時續接到上一個項目名稱)；運輸工具牌號/
    起运地/到达地另外在「运输工具种类」那段抓。"""
    invoice_no = invoice_date = consignee = supplier = None
    m = _CH10_PDF_INVNO_RE.search(text)
    if m:
        invoice_no = m.group(1)
    m = _CH10_PDF_DATE_RE.search(text)
    if m:
        invoice_date = datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    m = _CH10_PDF_BUYER_SELLER_RE.search(text)
    if m:
        consignee = _ch10_norm(m.group("buyer"))
        supplier = _ch10_norm(m.group("seller"))

    lines = [l.strip() for l in text.splitlines() if l.strip()]
    items: List[Dict] = []
    in_items = False
    for line in lines:
        if "项目名称" in line and "金" in line and "额" in line:
            in_items = True
            continue
        if in_items and line.startswith("合"):
            in_items = False
            continue
        if not in_items:
            continue
        m = _CH10_PDF_ITEM_RE.match(line)
        if m:
            vat_raw = m.group("vat")
            vat_val = None if vat_raw.startswith("*") else round(float(vat_raw), 2)
            items.append({
                "description": _ch10_norm(m.group("desc")),
                "amount": round(float(m.group("amount")), 2),
                "vat": vat_val,
            })
        elif items:
            items[-1]["description"] += line

    vessel = pol = pod = None
    idx = text.find("运输工具种类")
    if idx != -1:
        rest = text[idx:].splitlines()
        for line in rest[1:3]:
            parts = line.split()
            if len(parts) >= 5:
                vessel, pol, pod = parts[1], parts[2], parts[3]
                break

    return {
        "invoice_no": invoice_no, "invoice_date": invoice_date,
        "consignee": consignee, "supplier": supplier,
        "vessel": vessel, "pol": pol, "pod": pod, "items": items,
    }


def parse_ch10(text: str) -> Dict:
    parsed = _parse_cn_vat_invoice_pdf(text)
    header = _ch10_default_header(parsed.get("consignee") or "N/A")
    header["invoice_no"] = parsed.get("invoice_no") or "N/A"
    header["invoice_date"] = parsed.get("invoice_date") or "N/A"
    if parsed.get("vessel"):
        header["vessel"] = parsed["vessel"]
    if parsed.get("pol"):
        header["port_of_loading"] = parsed["pol"]
    if parsed.get("pod"):
        header["port_of_discharge"] = parsed["pod"]
    return {"header": header, "items": parsed["items"]}


def _ch10_pdf_grand_total(text: str) -> Optional[float]:
    m = _CH10_PDF_GRAND_RE.search(text)
    if m:
        return _ch25_num(m.group(1))
    return None


register_supplier(
    "CH10", _CH10_SUPPLIER,
    detect_ch10, parse_ch10,
    extract_grand_total=_ch10_pdf_grand_total,
    sheet_parse=parse_ch10_sheets, sheet_totals=ch10_sheet_totals,
)


# ===========================================================================
# CH08 東莞市港橋供應鏈有限公司 (RMB)。
# 格式 A (裕盛 中港車進口)：「中港車」「代墊費」2 個工作表，各自 1 張發票。
# 格式 B (寶成出口 ML 月結)：1 個工作表混多個車次/貨櫃，費用欄名稱逐月不同
# (需動態抓欄，不能寫死欄位清單)。
# 發票日期固定取表頭「到廠日期(DATE)」；不是日期 (例如「7月」「11月」) 時
# 改用同一份活頁簿「結單」工作表 (MONTHLY STATEMENT) 自己的 DATE 值——
# 「結單」工作表本身不轉成輸出列，只借這個 DATE。
# ---------------------------------------------------------------------------

_CH08_SUPPLIER = "東莞市港橋供應鏈有限公司"
# 格式 B (寶成出口 ML 月結) 的帳單本身沒有印供應商全名，只有「結單」工作
# 表銀行帳戶那一行用簡體字印「东莞市港桥供应链有限公司」，detect 兩種字體
# 都要認得。
_CH08_SUPPLIER_SIMPLIFIED = "东莞市港桥供应链有限公司"
# 項目文字裡的車牌：省份簡稱 (粤/粵) + 英數混合 + 可能帶「港」字尾。
_CH08_VESSEL_RE = re.compile(r"[粤粵][A-Z0-9]+港?")
# 項目文字裡的貨櫃號：「柜車」後面緊接的括號內容——跟板數「（33板）」、
# 噸位「（5T）」等其他括號內容 (出現在車牌後面，不是緊接在「柜車」後面)
# 區分開。貨櫃字軌不一定是標準 4 字母+7 數字 (例如「EMCUB038885」是
# 5字母+6數字)，所以不用 ISO 格式比對，直接取這個位置的文字。
_CH08_CONTAINER_RE = re.compile(r"柜車\s*[（(]\s*([A-Za-z0-9]+)\s*[）)]")
_CH08_CUSTOMER_RE = re.compile(r"客戶\s*\(CUSTOMER\)[:：]\s*(.+)")
# 表尾彙總列關鍵字 (不是費用列)：「運 費:」「代墊費：」(欄間可能夾雜全形
# 空白，比對前先去掉空白)。
_CH08_SKIP_LABELS = {"運費", "代墊費"}


def _ch08_strip(value) -> str:
    """去掉字串所有空白 (含全形空白)，方便比對同一個標籤的不同排版
    (「發票(INVOICE NO.)」「發票(INVOICE  NO.)」等)。非字串回傳空字串。"""
    if not isinstance(value, str):
        return ""
    return re.sub(r"\s+", "", value)


def detect_ch08(text: str) -> bool:
    return _CH08_SUPPLIER in text or _CH08_SUPPLIER_SIMPLIFIED in text


def _ch08_default_header(consignee: str = "N/A") -> Dict:
    return {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": _CH08_SUPPLIER,
        "consignee": consignee, "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "port_of_discharge": "N/A",
        "volume": "N/A", "vessel": "N/A", "container_no": "N/A", "shipper": "N/A",
    }


def _ch08_skip_sheet(name: str) -> bool:
    return "結單" in _ch08_strip(name)


def _ch08_statement_date(book):
    """「結單」工作表自己的 DATE (MONTHLY STATEMENT 抬頭那個，不是下面
    「DATE｜廠別｜運費…」那張小表的欄名)：掃前 15 列，找第一個儲存格恰好
    是「DATE:」、右邊那一格轉得出真正日期的。"""
    for name, rows in book.sheets:
        if "結單" not in _ch08_strip(name):
            continue
        for row in rows[:15]:
            for i, cell in enumerate(row):
                if isinstance(cell, str) and cell.strip() == "DATE:":
                    nxt = _ch26_date_to_str(_ch26_cell(row, i + 1))
                    if nxt:
                        return nxt
    return None


def _ch08_header_fields(rows: List[list], statement_date) -> Dict:
    """掃前 15 列找「客戶 (CUSTOMER):」「發票(INVOICE NO.)」「到廠日期
    (DATE)」3 個標籤 (位置每份帳單不固定，用文字搜尋而不是固定座標)。
    到廠日期不是真正日期時 (例如「7月」)，改用結單的 DATE 頂替。"""
    consignee = invoice_no = invoice_date = None
    for row in rows[:15]:
        for i, cell in enumerate(row):
            if not isinstance(cell, str):
                continue
            m = _CH08_CUSTOMER_RE.search(cell)
            if m:
                consignee = m.group(1).strip()
            if _ch08_strip(cell) == "發票(INVOICENO.)":
                nxt = _ch26_cell(row, i + 1)
                if nxt not in (None, ""):
                    invoice_no = str(nxt).strip()
            if _ch08_strip(cell) == "到廠日期(DATE)":
                invoice_date = _ch26_date_to_str(_ch26_cell(row, i + 1)) or statement_date
    return {
        "consignee": consignee or "N/A",
        "invoice_no": invoice_no or "N/A",
        "invoice_date": invoice_date or "N/A",
    }


def _ch08_find_header_row(rows: List[list]) -> Optional[int]:
    """表頭列：第 0 欄是「日期」或「出口日期」(格式B表頭是「出口　　　日期」
    這種夾雜空白的排版，去空白後比對)。"""
    for i in range(min(15, len(rows))):
        row = rows[i]
        if row and _ch08_strip(row[0]) in ("日期", "出口日期"):
            return i
    return None


def _ch08_classify_cols(header_row: list):
    """欄位分類：日期/LOT/項目/件数/重量/體積 是資訊欄；「體積」跟「稅額
    (或稅率6%)」中間的欄位是費用欄 (名稱逐月不同，不能寫死清單)；「金額」
    (格式A的小計欄)、「價稅合計」「含稅金額」「序號」都是表尾性質欄位，
    跳過不當費用欄。"""
    cols: Dict[str, int] = {}
    fee_idx: List[int] = []
    tax_col = vol_idx = None
    for i, cell in enumerate(header_row):
        name = _ch08_strip(cell)
        if not name:
            continue
        if name in ("日期", "出口日期") and "date" not in cols:
            cols["date"] = i
        elif name == "LOT":
            cols["lot"] = i
        elif name == "項目":
            cols["desc"] = i
        elif name.startswith(("件数", "件數")):
            cols["count"] = i
        elif name.startswith("重量"):
            cols["weight"] = i
        elif name.startswith("體積"):
            cols["cbm"] = i
            vol_idx = i
        elif name in ("金額", "價稅合計", "含稅金額", "序號", "序号"):
            continue
        elif name == "稅額" or name.startswith("稅率"):
            tax_col = i
        else:
            fee_idx.append(i)
    if vol_idx is not None and tax_col is not None:
        fee_idx = [i for i in fee_idx if vol_idx < i < tax_col]
    return cols, fee_idx, tax_col


def _ch08_is_stop_row(row: list) -> bool:
    """表尾彙總列 (TOTAL:／運 費:／代墊費：／匯率…)：到這裡就停止，不當
    費用列處理。"""
    for cell in row:
        if not isinstance(cell, str):
            continue
        s = _ch08_strip(cell)
        if "匯率" in s or "TOTAL" in s.upper():
            return True
        if s.rstrip("：:") in _CH08_SKIP_LABELS:
            return True
    return False


def _ch08_build_volume(count_val, weight_val, cbm_val) -> str:
    """件数/重量/體積是每一列自己的值，不沿用上一列 (跟 CH10 不同)。件数
    欄文字本來就帶「件」字尾 (例如「45件」)，照抄即可。"""
    parts = []
    if count_val not in (None, "", "/"):
        parts.append(str(count_val).strip())
    if weight_val not in (None, "", "/"):
        parts.append(f"{_ch06_fmt_num(weight_val)} KGS")
    if cbm_val not in (None, "", "/"):
        parts.append(f"{_ch06_fmt_num(cbm_val)} CBM")
    return " / ".join(parts) if parts else "N/A"


def _ch08_sheet_items(name: str, rows: List[list]) -> List[Dict]:
    h_idx = _ch08_find_header_row(rows)
    if h_idx is None:
        return []
    header_row = rows[h_idx]
    cols, fee_idx, tax_col = _ch08_classify_cols(header_row)
    if "desc" not in cols or not fee_idx:
        return []
    date_col = cols.get("date")
    lot_col = cols.get("lot")
    desc_col = cols["desc"]
    count_col, weight_col, cbm_col = cols.get("count"), cols.get("weight"), cols.get("cbm")

    last_date = None
    last_vessel = last_container = "N/A"
    items: List[Dict] = []
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if not row:
            continue
        if _ch08_is_stop_row(row):
            break
        desc_val = _ch26_cell(row, desc_col)
        if not isinstance(desc_val, str) or not desc_val.strip():
            continue  # 續列只補資訊沒有項目文字時不是費用列
        desc_text = desc_val.strip()

        # 「主列」(開始一個新車次/貨櫃)：自己這一列的日期欄有值；車牌/貨櫃號
        # 都從主列自己的項目文字抓，沿用到後面的子列，直到下一個主列為止。
        date_val = _ch26_date_to_str(_ch26_cell(row, date_col)) if date_col is not None else None
        if date_val:
            last_date = date_val
            m = _CH08_VESSEL_RE.search(desc_text)
            last_vessel = m.group(0) if m else "N/A"
            m = _CH08_CONTAINER_RE.search(desc_text)
            last_container = m.group(1) if m else "N/A"

        order_no = _ch26_cell(row, lot_col) if lot_col is not None else None
        order_no = str(order_no).strip() if order_no not in (None, "") else "N/A"
        volume = _ch08_build_volume(
            _ch26_cell(row, count_col), _ch26_cell(row, weight_col), _ch26_cell(row, cbm_col))

        for i in fee_idx:
            amount = _ch25_num(_ch26_cell(row, i))
            if not amount:
                continue
            label = _ch08_strip(header_row[i])
            items.append({
                "description": f"{label}（{desc_text}）", "amount": round(amount, 2), "vat": None,
                "order_no": order_no, "onboard_date": last_date or "N/A",
                "volume": volume, "vessel": last_vessel, "container_no": last_container,
                "_vt_sheet": name,
            })
        if tax_col is not None:
            tax_val = _ch25_num(_ch26_cell(row, tax_col))
            if tax_val:
                items.append({
                    "description": f"稅額 6%（{desc_text}）", "amount": "N/A", "vat": round(tax_val, 2),
                    "order_no": order_no, "onboard_date": last_date or "N/A",
                    "volume": volume, "vessel": last_vessel, "container_no": last_container,
                    "_vt_sheet": name,
                })
    return items


def parse_ch08_sheets(book) -> List[Dict]:
    statement_date = _ch08_statement_date(book)
    groups = []
    for name, rows in book.sheets:
        if not rows or _ch08_skip_sheet(name):
            continue
        items = _ch08_sheet_items(name, rows)
        if not items:
            continue
        fields = _ch08_header_fields(rows, statement_date)
        header = _ch08_default_header(fields["consignee"])
        header["invoice_no"] = fields["invoice_no"]
        header["invoice_date"] = fields["invoice_date"]
        groups.append({"header": header, "items": items})
    return groups


def _ch08_sheet_total(rows: List[list]) -> Optional[float]:
    """合計列用「RMB」那個字樣定位，取同一列裡「RMB」右邊最後一個數字
    (格式A右邊只有1個數字；格式B「RMB」右邊先有匯率換算的HKD小計，再接著
    才是真正的含稅RMB總額，所以要取最後一個，不是緊接著的下一個)。"""
    for row in rows:
        for i, cell in enumerate(row):
            if isinstance(cell, str) and cell.strip() == "RMB":
                nums = [_ch25_num(v) for v in row[i + 1:]]
                nums = [v for v in nums if v is not None]
                if nums:
                    return nums[-1]
    return None


def ch08_sheet_totals(book) -> List[Dict]:
    entries = []
    for name, rows in book.sheets:
        if _ch08_skip_sheet(name):
            continue
        grand_total = _ch08_sheet_total(rows)
        if grand_total is None:
            continue
        invoice_no = _ch08_header_fields(rows, None)["invoice_no"]
        if invoice_no == "N/A":
            continue
        # _ch08_sheet_total() 抓到的是含稅金額 (見該函式註解)，要填進
        # grand_total (含稅總額勾稽：未稅明細加總 + VAT 加總)，不是 total
        # (未稅總額勾稽)。帳單本身沒有另外印未稅小計，所以不提供 total
        # (2027-01-01 修正：原本誤填進 total，導致每張帳單都被含稅與未稅的
        # 差額——也就是稅額——判定成「未稅總額不一致」，全部變成信心「低」)。
        entries.append({"invoice_no": invoice_no, "sheet": name, "grand_total": round(grand_total, 2)})
    return entries


register_supplier(
    "CH08", _CH08_SUPPLIER,
    detect_ch08, None,
    sheet_parse=parse_ch08_sheets, sheet_totals=ch08_sheet_totals,
)


# ===========================================================================
# CH12 深圳市中世通物流有限公司 (RMB)。
# 2 個工作表都要轉：「运费」(每櫃 1 列，欄位固定) + 「文件费THC费」(每櫃
# 多個費用欄，欄位固定)。沒有發票號碼/發票日期。表頭欄名固定、不像 CH10
# 逐月變動，不需要 CH10 那套動態寬表引擎，直接用固定欄名分類即可。
# ---------------------------------------------------------------------------

_CH12_SUPPLIER = "深圳市中世通物流有限公司"
_CH12_CONSIGNEE_RE = re.compile(r"客户名称[:：]\s*(.+?有限公司)")
_CH12_INFO_NAMES = {
    "JOB SHEET": "job", "柜号": "container", "柜型": "type", "提单号": "bl",
    "车牌": "vessel", "放行日": "date", "进口报关单号": "customs",
}
# 「序号」只是列號、「備注」帳單上一律空白，兩者都不是費用欄也不是資訊欄。
_CH12_SKIP_NAMES = {"序号", "序號", "備注", "备注"}
_CH12_TOTAL_NUM_RE = re.compile(r"总计[：:]?\s*([\d,]+\.?\d*)")


def detect_ch12(text: str) -> bool:
    return _CH12_SUPPLIER in text


def _ch12_default_header(consignee: str = "N/A") -> Dict:
    return {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": _CH12_SUPPLIER,
        "consignee": consignee, "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "port_of_discharge": "N/A",
        "volume": "N/A", "vessel": "N/A", "container_no": "N/A", "shipper": "N/A",
    }


def _ch12_consignee(rows: List[list]) -> str:
    """文件费THC费工作表沒有「客户名称:」這一行，照帳單維持 N/A (修改說明
    規則)。"""
    for row in rows[:6]:
        for cell in row:
            if isinstance(cell, str):
                m = _CH12_CONSIGNEE_RE.search(cell)
                if m:
                    return m.group(1).strip()
    return "N/A"


def _ch12_find_header(rows: List[list]) -> Optional[int]:
    """表頭列：第 0 欄「序号」、第 1 欄「JOB SHEET」 (兩個工作表都是這個
    開頭，不用逐一列出全部欄名)。"""
    for i, row in enumerate(rows[:10]):
        if (row and len(row) > 1 and _ch10_norm(row[0]) in ("序号", "序號")
                and _ch10_norm(row[1]) == "JOB SHEET"):
            return i
    return None


def _ch12_classify_cols(header_row: list):
    cols: Dict[str, int] = {}
    fee_idx: List[int] = []
    for i, cell in enumerate(header_row):
        name = _ch10_norm(cell)
        if not name or name in _CH12_SKIP_NAMES:
            continue
        if name in _CH12_INFO_NAMES:
            cols[_CH12_INFO_NAMES[name]] = i
        else:
            fee_idx.append(i)
    return cols, fee_idx


def _ch12_sheet_items(rows: List[list]) -> List[Dict]:
    h_idx = _ch12_find_header(rows)
    if h_idx is None:
        return []
    header_row = rows[h_idx]
    cols, fee_idx = _ch12_classify_cols(header_row)
    if not fee_idx:
        return []

    data_end = len(rows)
    for r in range(h_idx + 1, len(rows)):
        if any(isinstance(c, str) and "合计" in c for c in rows[r]):
            data_end = r
            break

    items: List[Dict] = []
    for r in range(h_idx + 1, data_end):
        row = rows[r]
        if not row:
            continue
        type_text = _ch10_norm(_ch26_cell(row, cols.get("type")))
        customs_val = _ch26_cell(row, cols.get("customs"))
        job_val = _ch26_cell(row, cols.get("job"))
        parts = [str(v).strip() for v in (customs_val, job_val) if v not in (None, "")]
        order_no = " / ".join(parts) if parts else "N/A"
        bl_val = _ch26_cell(row, cols.get("bl"))
        bl_no = bl_val.replace("\n", " / ").strip() if isinstance(bl_val, str) else "N/A"
        onboard_date = _ch26_date_to_str(_ch26_cell(row, cols.get("date"))) or "N/A"
        vessel = _ch26_cell(row, cols.get("vessel")) or "N/A"
        container_no = _ch26_cell(row, cols.get("container")) or "N/A"

        for i in fee_idx:
            amount = _ch25_num(_ch26_cell(row, i))
            if not amount:
                continue
            label = _ch10_norm(header_row[i])
            desc = f"{label}（{type_text}）" if type_text else label
            items.append({
                "description": desc, "amount": round(amount, 2), "vat": None,
                "order_no": order_no, "onboard_date": onboard_date,
                "bl_no": bl_no, "vessel": vessel, "container_no": container_no,
            })

    # 頁尾稅額列 (「税額（9%）」或「代开发票税费：（6%）」)：不管是 1 個費用欄
    # 還是好幾個費用欄的加總，一律加總費用欄位置的值，另列 1 筆合計。
    vat_total = 0.0
    for r in range(data_end, len(rows)):
        row = rows[r]
        if not row:
            continue
        if any(isinstance(c, str) and ("税额" in c or "税額" in c or "代开发票税费" in c)
               for c in row):
            for i in fee_idx:
                v = _ch25_num(_ch26_cell(row, i))
                if v:
                    vat_total += v
            break
    if vat_total:
        items.append({"description": "税额（合计）", "amount": "N/A", "vat": round(vat_total, 2)})
    return items


def parse_ch12_sheets(book) -> List[Dict]:
    groups = []
    for name, rows in book.sheets:
        if not rows:
            continue
        items = _ch12_sheet_items(rows)
        if not items:
            continue
        groups.append({"header": _ch12_default_header(_ch12_consignee(rows)), "items": items})
    return groups


def _ch12_sheet_grand_total(rows: List[list]) -> Optional[float]:
    """「总计」列有兩種排版：數字跟「总计」文字在同一欄 (运费表)，或數字
    直接寫在文字裡「总计：43013.46元」(文件费THC费表)，兩種都要接住。"""
    for row in rows:
        for cell in row:
            if not isinstance(cell, str) or "总计" not in cell:
                continue
            m = _CH12_TOTAL_NUM_RE.search(cell)
            if m:
                return _ch25_num(m.group(1))
            for other in row:
                if other is not cell:
                    v = _ch25_num(other)
                    if v:
                        return v
    return None


def ch12_sheet_totals(book) -> List[Dict]:
    """沒有發票號碼可以分組 (兩個工作表的 INVOICE NO 都固定是 N/A)，兩張
    表的合計加總成一筆，對整份檔案的明細做稽核 (沒辦法逐表各自獨立稽核，
    但數學上一樣能驗證總額正確)。帳單「总计」是未稅費用 + 稅額的含稅總額，
    要放進 grand_total (跟明細未稅加總 + VAT 加總比對)，不能放進 total
    (那是跟明細未稅加總單獨比對，會被稅額部分拖出假的不一致)。"""
    total = 0.0
    found = False
    for _name, rows in book.sheets:
        t = _ch12_sheet_grand_total(rows)
        if t:
            total += t
            found = True
    if not found:
        return []
    return [{"invoice_no": None, "sheet": None, "grand_total": round(total, 2)}]


register_supplier(
    "CH12", _CH12_SUPPLIER,
    detect_ch12, None,
    sheet_parse=parse_ch12_sheets, sheet_totals=ch12_sheet_totals,
)


# ===========================================================================
# CH13 江西上高縣恒定物流有限公司 (RMB)。3 種版面 (格式 A 進口／格式 B 出口
# 「明細」／格式 C 出口「上高xxxx」)，欄名雖然不同，但同一套「找表頭→分類
# 欄位→逐主列轉費用列」邏輯可以通吃，不用各自分流。沒有發票號碼/發票日期
# (格式 C 的「運費請款發票號碼」欄例外)，CONSIGNEE 帳單沒寫固定 N/A；兩個
# 欄位帳單本來就沒有，缺值降為 WARN (見 validation_streamlit.py 的
# SUPPLIER_WARN_ONLY_HEADER_FIELDS["CH13"]，2027-01-01 使用者確認)。
# 格式 A (進口) 跟部分格式 B (出口週結) 完全沒有稅額/稅率欄 (只有「请款运费」
# 一個費用 + 有時「打單費」)，格式 C 才有「報價＋稅額＋請款運費(含稅合計)」
# 的稅額拆分，見 _ch13_classify_cols 的 has_tax_col 判斷。
# ---------------------------------------------------------------------------

_CH13_SUPPLIER = "江西上高縣恒定物流有限公司"
# 帳單本文有時印簡體「县」(格式 B/C)，有時印繁體「縣」(格式 A)，輸出欄位
# 固定用繁體，detect 兩種都要認得。
_CH13_SUPPLIER_SIMPLIFIED = "江西上高县恒定物流有限公司"
# 車牌：1 個中文省份簡稱 + 1 個英文字母 + 5 個英數字 (固定 7 碼)。「车牌
# 号码」欄有時是「主車車牌+掛車車牌」黏在一起 (例「赣CAM963赣C6603挂」)，
# 只取第 1 個。
_CH13_PLATE_RE = re.compile(r"[\u4e00-\u9fff][A-Z][A-Z0-9]{5}")


def _ch13_key(cell) -> str:
    """欄名比對用：去掉所有空白 (含換行變成的空白)，这样同一個欄位不管
    換行符號切在哪個位置都能比對到同一個 key (例如「请款运费\\n（未稅）」
    跟「请款\\n运费（未税）」)。顯示用的 Description 仍然用 _ch10_norm
    (只把換行變空白，不整個拿掉)，兩者不是同一份。"""
    return re.sub(r"\s+", "", str(cell)) if isinstance(cell, str) else ""


def detect_ch13(text: str) -> bool:
    return _CH13_SUPPLIER in text or _CH13_SUPPLIER_SIMPLIFIED in text


def _ch13_default_header() -> Dict:
    return {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": _CH13_SUPPLIER,
        "consignee": "N/A", "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "port_of_discharge": "N/A",
        "volume": "N/A", "vessel": "N/A", "container_no": "N/A", "shipper": "N/A",
    }


def _ch13_find_header(rows: List[list]) -> Optional[int]:
    for i, row in enumerate(rows[:10]):
        if row and _ch13_key(row[0]) in ("序号", "序號"):
            return i
    return None


def _ch13_is_total_label(cell) -> bool:
    return isinstance(cell, str) and _ch13_key(cell).startswith(("合计", "合計", "总计", "總計"))


def _ch13_data_end(rows: List[list], h_idx: int) -> int:
    for r in range(h_idx + 1, len(rows)):
        if any(_ch13_is_total_label(c) for c in rows[r]):
            return r
    return len(rows)


def _ch13_classify_cols(header_row: list):
    """欄位分類：3 種版面的欄名用「去空白後」比對，固定找得到同一組角色
    (日期/車牌/地名/重量/雙數/CBM/單號/發票號碼)；其餘沒列進已知清單的欄
    位一律當費用欄 (不同版面費用欄名稱本來就不一樣，不用窮舉)。

    「请款运费/請款運費」沒寫「(未稅)」時，依這張表有沒有另外的稅額/稅率
    欄判斷它是什麼：格式 C 的「上高xxxx」分頁有「報價」(未稅費用) + 「稅額」
    兩欄，「請款運費」是兩者加總的含稅合計欄，要跳過 (不是費用，避免跟
    「報價」重複算)；格式 A (進口) / 部分格式 B (出口週結) 完全沒有稅額/
    稅率欄，「请款运费」本身就是唯一的費用，要當費用欄 (2027-01-01 使用者
    確認：這兩種格式之前被規則誤判成「含稅合計欄」整欄跳過，金額漏抓)。"""
    cols: Dict[str, int] = {}
    fee_idx: List[int] = []
    tax_col: Optional[int] = None
    has_tax_col = any(
        isinstance(c, str) and ("税率" in _ch13_key(c) or "稅額" in _ch13_key(c) or "税额" in _ch13_key(c))
        for c in header_row)
    for i, cell in enumerate(header_row):
        key = _ch13_key(cell)
        if not key:
            continue
        if key in ("序号", "序號", "司机"):
            continue
        elif key.startswith(("发货日期", "發貨日期", "装货日期", "裝貨日期")):
            cols["date"] = i
        elif key.startswith(("车牌", "車牌")):
            cols["vessel"] = i
        elif key.startswith(("运输起迄地", "運輸起迄地", "運輸起訖地")):
            cols["route"] = i
        elif key in ("起運地", "起运地"):
            cols["origin"] = i
        elif key == "目的地":
            cols["dest"] = i
        elif key.startswith(("承运重量", "承運重量")):
            cols["weight"] = i
        elif key.startswith(("备注", "備注", "備註")):
            continue
        elif key.startswith(("总双数", "總雙數", "总雙數")):
            cols["pairs"] = i
        elif key == "CBM":
            cols["cbm"] = i
        elif key.startswith("SD文件"):
            cols["order_src"] = i
        elif key.startswith(("进仓编号", "進倉編號", "托运单号", "托運單號", "卸货仓库", "卸貨倉庫")):
            continue
        elif key.startswith(("排柜单号", "排櫃單號")):
            cols["bl_src"] = i
        elif (key.startswith(("运费请款", "運費請款"))
              and ("发票" in key or "發票" in key)):
            cols["invoice_src"] = i
        elif (key.startswith(("请款运费", "請款運費"))
              and "未税" not in key and "未稅" not in key):
            if has_tax_col:
                continue  # 含稅合計欄 (格式 C 的「請款運費」)，不是費用欄
            fee_idx.append(i)  # 這張表沒有稅額/稅率欄，本身就是唯一的費用
        elif "税率" in key or "稅額" in key or "税额" in key:
            tax_col = i
        elif key in ("小计", "小計"):
            continue
        else:
            fee_idx.append(i)
    return cols, fee_idx, tax_col


def _ch13_build_volume(pairs, weight, cbm) -> str:
    parts = []
    if pairs not in (None, ""):
        parts.append(f"{_ch06_fmt_num(pairs)} 雙")
    if weight not in (None, ""):
        parts.append(f"{_ch06_fmt_num(weight)} KGS")
    if cbm not in (None, ""):
        parts.append(f"{_ch06_fmt_num(cbm)} CBM")
    return " / ".join(parts) if parts else "N/A"


def _ch13_sheet_items(rows: List[list]) -> List[Dict]:
    h_idx = _ch13_find_header(rows)
    if h_idx is None:
        return []
    header_row = rows[h_idx]
    cols, fee_idx, tax_col = _ch13_classify_cols(header_row)
    if not fee_idx:
        return []
    data_end = _ch13_data_end(rows, h_idx)

    items: List[Dict] = []
    for r in range(h_idx + 1, data_end):
        row = rows[r]
        if not row:
            continue
        date_val = _ch26_cell(row, cols.get("date"))
        if date_val in (None, ""):
            continue  # 續列 (格式C的SD文件/CBM明細)：沒有自己的日期，不是
                      # 主列，不轉 (修改說明規則)
        onboard_date = _ch26_date_to_str(date_val) or "N/A"

        if "route" in cols:
            route_text = _ch10_norm(_ch26_cell(row, cols["route"]))
        else:
            o = _ch10_norm(_ch26_cell(row, cols.get("origin")))
            d = _ch10_norm(_ch26_cell(row, cols.get("dest")))
            route_text = " ".join(p for p in (o, d) if p)

        vessel = "N/A"
        plate_val = _ch26_cell(row, cols.get("vessel"))
        if isinstance(plate_val, str):
            m = _CH13_PLATE_RE.search(plate_val)
            if m:
                vessel = m.group(0)

        volume = _ch13_build_volume(
            _ch26_cell(row, cols.get("pairs")), _ch26_cell(row, cols.get("weight")),
            _ch26_cell(row, cols.get("cbm")))

        order_no = "N/A"
        v = _ch26_cell(row, cols.get("order_src"))
        if v not in (None, ""):
            order_no = _ch10_fee_label(v)
        bl_no = "N/A"
        v = _ch26_cell(row, cols.get("bl_src"))
        if v not in (None, ""):
            bl_no = _ch10_fee_label(v)
        invoice_no = None
        v = _ch26_cell(row, cols.get("invoice_src"))
        if v not in (None, ""):
            invoice_no = str(v).strip()

        common = {"order_no": order_no, "onboard_date": onboard_date,
                  "bl_no": bl_no, "vessel": vessel, "volume": volume}
        row_items: List[Dict] = []
        for i in fee_idx:
            amount = _ch25_num(_ch26_cell(row, i))
            if not amount:
                continue
            label = _ch10_norm(header_row[i])
            desc = f"{label}（{route_text}）" if route_text else label
            item = {"description": desc, "amount": round(amount, 2), "vat": None, **common}
            if invoice_no:
                item["invoice_no"] = invoice_no
            row_items.append(item)

        tax_val = _ch25_num(_ch26_cell(row, tax_col)) if tax_col is not None else None
        if tax_val:
            if len(row_items) == 1:
                row_items[0]["vat"] = round(tax_val, 2)
            elif len(row_items) > 1:
                extra = {"description": f"税额（{route_text}）" if route_text else "税额",
                         "amount": "N/A", "vat": round(tax_val, 2), **common}
                if invoice_no:
                    extra["invoice_no"] = invoice_no
                row_items.append(extra)
        items.extend(row_items)
    return items


def _ch13_duplicate_sheets(book) -> set:
    """格式 C：有「上高xxxx」表時，「明細」/「明细」表金額跟「上高xxxx」表
    重複，不轉 (修改說明規則)。只排除這個重複摘要表本身；其他分頁 (例如
    「延後」這種另一批真的發票，不是明細的重複) 照常轉 (2027-01-01 使用者
    確認：之前誤排除「所有非上高xxxx分頁」，連「延後」這批真實金額都漏轉)。
    沒有「上高xxxx」表時 (格式 A/B) 回傳空集合，全部分頁都轉。"""
    names = {name for name, _rows in book.sheets}
    if not any(_ch10_norm(n).startswith("上高") for n in names):
        return set()
    return {n for n in names if _ch13_key(n) in ("明細", "明细")}


def parse_ch13_sheets(book) -> List[Dict]:
    skip = _ch13_duplicate_sheets(book)
    groups = []
    for name, rows in book.sheets:
        if not rows or name in skip:
            continue
        items = _ch13_sheet_items(rows)
        if items:
            groups.append({"header": _ch13_default_header(), "items": items})
    return groups


def _ch13_sheet_grand_total(rows: List[list], data_end: int) -> Optional[float]:
    """頁尾可能有「合計」(小計) 跟「總計」(最終含稅總額) 兩列，取比較後面
    那一列的最後一個數字 (「總計」通常在「合計」下面，兩者都有時以「總計」
    為準；只有「合計」時兩者是同一回事)。"""
    best = None
    for r in range(data_end, len(rows)):
        row = rows[r]
        if not row:
            continue
        if any(_ch13_is_total_label(c) for c in row):
            nums = [v for v in (_ch25_num(c) for c in row) if v is not None]
            if nums:
                best = nums[-1]
    return best


def ch13_sheet_totals(book) -> List[Dict]:
    """沒有發票號碼可以分組 (逐筆明細都固定 N/A)，各分頁的合計加總成一筆，
    對整份檔案的明細做稽核 (比照 CH12 的做法，見 ch12_sheet_totals)。帳單
    的「合計/總計」是未稅費用 + 稅額的含稅總額，要放進 grand_total (跟明細
    未稅加總 + VAT 加總比對)，不能放進 total (那是跟明細未稅加總單獨比對，
    帳單只要有稅額就會被拖出假的不一致，2027-01-01 使用者確認此前誤判)。"""
    skip = _ch13_duplicate_sheets(book)
    total = 0.0
    found = False
    for name, rows in book.sheets:
        if not rows or name in skip:
            continue
        h_idx = _ch13_find_header(rows)
        if h_idx is None:
            continue
        data_end = _ch13_data_end(rows, h_idx)
        t = _ch13_sheet_grand_total(rows, data_end)
        if t:
            total += t
            found = True
    if not found:
        return []
    return [{"invoice_no": None, "sheet": None, "grand_total": round(total, 2)}]


register_supplier(
    "CH13", _CH13_SUPPLIER,
    detect_ch13, None,
    sheet_parse=parse_ch13_sheets, sheet_totals=ch13_sheet_totals,
)


# ============================================================
# CH14-華泓：华泓国际货运代理(中国)有限公司 (RMB)
# 2 種版型 (同一個供應商鍵，Excel／PDF 都有，見 register_supplier 的
# parse_fn + sheet_parse 可以共用一個 key，MAERSK 的先例)：
# 格式 A「费用确认书」：每個 TO: 客戶各一張工作表 (上高/宜春)，表頭
#   发货人｜提单号｜HB/L#｜船名航次｜开航期｜箱数｜汇率｜<動態費用欄>｜
#   RMB小計｜本位幣小計；沒有發票號碼/日期，VAT 欄一律 N/A。
# 格式 B「运费结算通知单 INVOICE」：深圳分公司，1 檔 = 1 張發票，
#   Excel 與 PDF 版面相同，欄位靠標籤文字定位，不是固定座標。
# ============================================================

_CH14_SUPPLIER_A = "华泓国际货运代理(中国)有限公司"
_CH14_SUPPLIER_B = "华泓国际货运代理(中国)有限公司深圳分公司"


def detect_ch14(text: str) -> bool:
    # 格式 C (深圳分公司英文版「STATEMENT」工作表) 沒有中文公司名稱，用
    # 英文全名判斷 (2027-01-01)。
    return "华泓国际货运代理" in text or "TRANS WAGON INT'L (CHINA)" in text


# ---------- 格式 A：费用确认书 ----------

def _ch14a_find_header(rows: List[list]) -> Optional[int]:
    """表頭列：第0欄「发货人」、第1欄「提单号」。"""
    for i, row in enumerate(rows[:15]):
        if not row:
            continue
        c0 = row[0].strip() if isinstance(row[0], str) else ""
        c1 = row[1].strip() if len(row) > 1 and isinstance(row[1], str) else ""
        if c0 == "发货人" and c1 == "提单号":
            return i
    return None


def _ch14_fee_label(name: str) -> str:
    """費用欄名稱取「(RMB)」或「（RMB）」前面的文字，捨棄後面的計價說明。"""
    for marker in ("(RMB)", "（RMB）"):
        if marker in name:
            return name.split(marker, 1)[0].strip()
    return name.replace("\n", " ").strip()


_CH14A_SKIP_NAMES = {"RMB小计", "本位币小计"}


def _ch14a_classify_cols(header_row: list):
    """欄位分類：发货人/汇率 跳過；提单号＝MBL NO.、HB/L#＝B/L NO.、
    船名航次＝Vessel、开航期＝on board date、箱数＝箱型 (會往下續列
    carry-forward)；其餘 (RMB小计/本位币小计 除外) 都是費用欄。"""
    cols: Dict[str, int] = {}
    fees: List[Tuple[int, str]] = []
    for i, cell in enumerate(header_row):
        if not isinstance(cell, str) or not cell.strip():
            continue
        key = cell.replace("\n", "").strip()
        if key in ("发货人", "汇率"):
            continue
        elif key.startswith("提单号"):
            cols["mbl"] = i
        elif key.startswith("HB/L"):
            cols["bl"] = i
        elif key.startswith("船名航次"):
            cols["vessel"] = i
        elif key.startswith("开航期"):
            cols["onboard"] = i
        elif key.startswith("箱数"):
            cols["box"] = i
        elif key in _CH14A_SKIP_NAMES:
            continue
        else:
            fees.append((i, _ch14_fee_label(cell)))
    return cols, fees


def _ch14a_consignee(rows: List[list]) -> str:
    """CONSIGNEE 取「TO:」那一列去掉前綴 (例如「TO:上高裕盛工业有限公司」)。"""
    for row in rows[:6]:
        if not row or not isinstance(row[0], str):
            continue
        m = re.match(r"^TO[:：]\s*(.+)$", row[0].strip())
        if m:
            return m.group(1).strip()
    return "N/A"


def _ch14a_default_header(consignee: str) -> Dict:
    return {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": _CH14_SUPPLIER_A,
        "consignee": consignee, "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "port_of_discharge": "N/A",
        "volume": "N/A", "vessel": "N/A", "container_no": "N/A", "shipper": "N/A",
    }


def _ch14a_sheet_items(rows: List[list]) -> List[Dict]:
    """每一列「发货人」非空＝一筆資料；箱数空白時沿用上一列的箱型
    (確認過：答案的箱型是沿用上一筆，不是推論)。"""
    h_idx = _ch14a_find_header(rows)
    if h_idx is None:
        return []
    header_row = rows[h_idx]
    cols, fees = _ch14a_classify_cols(header_row)
    if not fees:
        return []
    mbl_col, bl_col = cols.get("mbl"), cols.get("bl")
    vessel_col, onboard_col, box_col = cols.get("vessel"), cols.get("onboard"), cols.get("box")

    items: List[Dict] = []
    last_box = "N/A"
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        shipper_val = _ch26_cell(row, 0) if row else None
        if not isinstance(shipper_val, str) or not shipper_val.strip():
            break  # 发货人 空白＝表尾合計列，資料列到此為止
        box_val = _ch26_cell(row, box_col) if box_col is not None else None
        if isinstance(box_val, str) and box_val.strip():
            last_box = box_val.strip()
        mbl_val = _ch26_cell(row, mbl_col) if mbl_col is not None else None
        bl_val = _ch26_cell(row, bl_col) if bl_col is not None else None
        vessel_val = _ch26_cell(row, vessel_col) if vessel_col is not None else None
        onboard_val = _ch26_date_to_str(_ch26_cell(row, onboard_col)) if onboard_col is not None else None
        for idx, label in fees:
            amount = _ch25_num(_ch26_cell(row, idx))
            if not amount:
                continue
            items.append({
                "description": f"{label}（{last_box}）",
                "amount": round(amount, 2), "vat": None,
                "onboard_date": onboard_val or "N/A",
                "bl_no": str(bl_val).strip() if bl_val not in (None, "") else "N/A",
                "mbl_no": str(mbl_val).strip() if mbl_val not in (None, "") else "N/A",
                "vessel": str(vessel_val).strip() if vessel_val not in (None, "") else "N/A",
            })
    return items


def _ch14a_grand_total(rows: List[list]) -> Optional[float]:
    """表尾彙總列 (发货人 空白的第一列)：優先取「RMB小计」欄，抓不到
    就退回該列最後一個非空數字。"""
    h_idx = _ch14a_find_header(rows)
    if h_idx is None:
        return None
    total_col = None
    for i, cell in enumerate(rows[h_idx]):
        if isinstance(cell, str) and cell.replace("\n", "").strip() == "RMB小计":
            total_col = i
            break
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if not row:
            break
        shipper_val = _ch26_cell(row, 0)
        if isinstance(shipper_val, str) and shipper_val.strip():
            continue
        if total_col is not None:
            val = _ch25_num(_ch26_cell(row, total_col))
            if val:
                return val
        nums = [v for v in (_ch25_num(c) for c in row) if v is not None]
        return nums[-1] if nums else None
    return None


# ---------- 格式 B：运费结算通知单 INVOICE ----------

def _ch14b_volume(fields: Dict) -> str:
    parts = []
    if fields.get("qty_type"):
        parts.append(str(fields["qty_type"]).strip())
    if fields.get("qty") is not None:
        parts.append(f"Q'TY {_ch06_fmt_num(fields['qty'])}")
    if fields.get("gw") is not None:
        parts.append(f"G.W {_ch06_fmt_num(fields['gw'])}")
    if fields.get("cbm") is not None:
        parts.append(f"CBM {_ch06_fmt_num(fields['cbm'])}")
    return " / ".join(parts) if parts else "N/A"


def _ch14b_build(fields: Dict) -> Dict:
    header = {
        "invoice_no": fields.get("invoice_no") or "N/A",
        "invoice_date": fields.get("inv_date") or "N/A",
        "supplier": _CH14_SUPPLIER_B,
        "consignee": fields.get("messrs") or "N/A",
        "order_no": "N/A", "arrive_date": "N/A",
        "onboard_date": fields.get("etd") or "N/A",
        "bl_no": "N/A", "mbl_no": "N/A",
        "port_of_loading": fields.get("pol") or "N/A",
        "port_of_discharge": fields.get("pod") or "N/A",
        "volume": _ch14b_volume(fields),
        "vessel": fields.get("vessel") or "N/A",
        "container_no": fields.get("container_no") or "N/A",
        "shipper": "N/A",
    }
    items = [{"description": desc, "amount": round(amount, 2), "vat": None}
             for desc, amount in fields.get("items", [])]
    return {"header": header, "items": items}


# 格式 B - Excel：標籤跟值不固定座標 (同一列裡標籤後面可能隔好幾個空白
# 欄才接到值)，掃整列找「字串儲存格後面第一個非空儲存格」當一組標籤:值。
def _ch14b_scan_pairs(rows: List[list]) -> Dict[str, object]:
    pairs: Dict[str, object] = {}
    for row in rows:
        if not row:
            continue
        n = len(row)
        i = 0
        while i < n:
            cell = row[i]
            if isinstance(cell, str) and cell.strip():
                key = cell.strip().rstrip("：:").upper()
                j = i + 1
                while j < n and (row[j] is None or (isinstance(row[j], str) and not row[j].strip())):
                    j += 1
                if j < n:
                    pairs.setdefault(key, row[j])
                i = j + 1
            else:
                i += 1
    return pairs


def _ch14b_items(rows: List[list], item_idx: int, desc_col: int, amount_col: int) -> List[Tuple[str, float]]:
    items = []
    for r in range(item_idx + 1, len(rows)):
        row = rows[r]
        cell0 = _ch26_cell(row, desc_col) if row else None
        if not isinstance(cell0, str) or not cell0.strip():
            break
        text0 = cell0.strip()
        if text0.startswith("_") or "TOTAL" in text0.upper():
            break
        amount_val = _ch25_num(_ch26_cell(row, amount_col))
        if amount_val:
            items.append((text0, amount_val))
    return items


def _ch14b_total(rows: List[list], item_idx: int, amount_col: int) -> Optional[float]:
    for r in range(item_idx + 1, min(item_idx + 10, len(rows))):
        row = rows[r]
        cell0 = _ch26_cell(row, 0) if row else None
        if isinstance(cell0, str) and "TOTAL" in cell0.strip().upper():
            return _ch25_num(_ch26_cell(row, amount_col))
    return None


def _ch14b_container(rows: List[list], item_idx: int) -> Optional[str]:
    for r in range(item_idx + 1, min(item_idx + 15, len(rows))):
        row = rows[r]
        cell0 = _ch26_cell(row, 0) if row else None
        if isinstance(cell0, str) and "CONTAINER NO" in cell0.strip().upper():
            for nr in range(r + 1, min(r + 3, len(rows))):
                nval = _ch26_cell(rows[nr], 0) if rows[nr] else None
                if isinstance(nval, str) and nval.strip():
                    return nval.strip().split("/")[0].strip()
            break
    return None


def _ch14b_excel_fields(rows: List[list]) -> Dict:
    invoice_idx = item_idx = None
    for i, row in enumerate(rows[:40]):
        if not row:
            continue
        c0 = row[0].strip() if isinstance(row[0], str) else ""
        if invoice_idx is None and c0 == "INVOICE":
            invoice_idx = i
        if c0 == "Item":
            item_idx = i
            break
    if invoice_idx is None or item_idx is None:
        return {}
    pairs = _ch14b_scan_pairs(rows[invoice_idx + 1:item_idx])
    header_row = rows[item_idx]
    desc_col = amount_col = None
    for i, cell in enumerate(header_row):
        if isinstance(cell, str) and cell.strip() == "Item":
            desc_col = i
        if isinstance(cell, str) and cell.strip() == "Amount":
            amount_col = i
    if desc_col is None or amount_col is None:
        return {}
    gw_val = pairs.get("G.W")
    if gw_val is None:
        gw_val = pairs.get("C.W")
    return {
        "messrs": str(pairs["MESSRS"]).strip() if pairs.get("MESSRS") else None,
        "invoice_no": str(pairs["INVOICE NO"]).strip() if pairs.get("INVOICE NO") else None,
        "vessel": str(pairs["VESSEL&&VOYAGE"]).strip() if pairs.get("VESSEL&&VOYAGE") else None,
        "inv_date": _ch26_date_to_str(pairs.get("INV DATE")),
        "pol": str(pairs["PORT OF LOADING"]).strip() if pairs.get("PORT OF LOADING") else None,
        "pod": str(pairs["PORT OF DISCHARGE"]).strip() if pairs.get("PORT OF DISCHARGE") else None,
        "qty": _ch25_num(pairs.get("Q'TY")),
        "gw": _ch25_num(gw_val),
        "qty_type": str(pairs["QUANTITY/TYPE"]).strip() if pairs.get("QUANTITY/TYPE") else None,
        "cbm": _ch25_num(pairs.get("CBM")),
        "etd": _ch26_date_to_str(pairs.get("ETD")),
        "items": _ch14b_items(rows, item_idx, desc_col, amount_col),
        "total": _ch14b_total(rows, item_idx, amount_col),
        "container_no": _ch14b_container(rows, item_idx),
    }


# 格式 B - PDF：同一版面印成純文字 (標籤跟值同一行，用 regex 抓)。
_CH14B_PDF_MESSRS_RE = re.compile(r"MESSRS\s+(.+?)\s+INVOICE NO[:：]\s*(\S+)")
_CH14B_PDF_VESSEL_RE = re.compile(r"Vessel&&Voyage:\s*(.+?)\s+INV DATE[:：]\s*([\d/]+)")
_CH14B_PDF_POL_RE = re.compile(r"Port of Loading:\s*(.+?)\s+REF[:：]")
_CH14B_PDF_POD_RE = re.compile(r"Port of Discharge:\s*(.+?)\s+Q'TY[:：]\s*([\d.]+)")
_CH14B_PDF_GW_RE = re.compile(r"G\.W[:：]\s*([\d.]+)")
_CH14B_PDF_QTYPE_RE = re.compile(r"QUANTITY/TYPE:\s*(\S+)\s+CBM[:：]\s*([\d.]+)")
_CH14B_PDF_ETD_RE = re.compile(r"ETD[:：]\s*([\d/]+)")
_CH14B_PDF_ITEM_RE = re.compile(r"^(?P<desc>.+?)\s+[\d.]+\s+[\d.]+\s+RMB\s+(?P<amount>[\d.]+)$")
_CH14B_PDF_TOTAL_RE = re.compile(r"★TOTAL\s+RMB\s+([\d.]+)")


def _ch14b_pdf_date(value: str) -> Optional[datetime]:
    """PDF 版面日期固定印成「yyyy/mm/dd」純文字。"""
    try:
        y, mo, d = (int(p) for p in value.split("/"))
        return datetime(y, mo, d)
    except (ValueError, AttributeError):
        return None


def _ch14b_pdf_fields(text: str) -> Dict:
    fields: Dict = {}
    m = _CH14B_PDF_MESSRS_RE.search(text)
    if m:
        fields["messrs"], fields["invoice_no"] = m.group(1).strip(), m.group(2).strip()
    m = _CH14B_PDF_VESSEL_RE.search(text)
    if m:
        fields["vessel"] = m.group(1).strip()
        fields["inv_date"] = _ch14b_pdf_date(m.group(2))
    m = _CH14B_PDF_POL_RE.search(text)
    if m:
        fields["pol"] = m.group(1).strip()
    m = _CH14B_PDF_POD_RE.search(text)
    if m:
        fields["pod"], fields["qty"] = m.group(1).strip(), float(m.group(2))
    m = _CH14B_PDF_GW_RE.search(text)
    if m:
        fields["gw"] = float(m.group(1))
    m = _CH14B_PDF_QTYPE_RE.search(text)
    if m:
        fields["qty_type"], fields["cbm"] = m.group(1).strip(), float(m.group(2))
    m = _CH14B_PDF_ETD_RE.search(text)
    if m:
        fields["etd"] = _ch14b_pdf_date(m.group(1))

    items = []
    in_items = False
    for line in (l.strip() for l in text.splitlines() if l.strip()):
        if line.startswith("Item") and "Amount" in line:
            in_items = True
            continue
        if not in_items:
            continue
        if line.startswith("_") or "TOTAL" in line.upper():
            in_items = False
            continue
        im = _CH14B_PDF_ITEM_RE.match(line)
        if im:
            items.append((im.group("desc").strip(), float(im.group("amount"))))
    fields["items"] = items

    m = _CH14B_PDF_TOTAL_RE.search(text)
    if m:
        fields["total"] = float(m.group(1))
    idx = text.find("CONTAINER NO")
    if idx != -1:
        for line in text[idx:].splitlines()[1:3]:
            line = line.strip()
            if line:
                fields["container_no"] = line.split("/")[0].strip()
                break
    return fields


def parse_ch14(text: str) -> Dict:
    if "FREIGHT INVOICE" in text.upper():
        return _ch14d_build(text)
    return _ch14b_build(_ch14b_pdf_fields(text))


def _ch14_pdf_grand_total(text: str) -> Optional[float]:
    if "FREIGHT INVOICE" in text.upper():
        m = _CH14D_TOTAL_RE.search(text)
        return _ch25_num(m.group(1)) if m else None
    m = _CH14B_PDF_TOTAL_RE.search(text)
    return _ch25_num(m.group(1)) if m else None


# ---------- 格式 D - PDF：英文「FREIGHT INVOICE」(香港抬頭 TRANS WAGON(SHENZHEN)，
# 款項仍付入華泓深圳分公司帳戶，同一個集團、另一種版面，2027-01-01 新增；
# 原本被越南 VN01 TRANS WAGON 的寬鬆關鍵字搶走，已在 suppliers_vietnam_
# streamlit.py 的 detect_trans_wagon() 排除)。
# 費用明細列常因版面擠壓被空白拆斷數字 (例如 "1 ,030.00" 應讀成
# "1,030.00")：只印單一幣別 (表頭只有 RATE(RMB)) 的版面，金額欄本身沒被拆開，
# 逐筆金額可靠；同時列 RATE(RMB)/RATE(USD) 雙幣別的版面，連 AMOUNT 欄本身都
# 會被拆開 (例如 "3 4.94" 應讀成 "34.94")，拆法沒有固定規律，逐筆金額不可靠，
# 改用帳單自己印的「TOTAL AMOUNT RMB」當唯一一筆費用，金額稽核用同一個數字，
# 不會誤判，但看不出逐筆費用明細 (如需要逐筆明細，要再跟使用者確認每欄怎麼
# 重組)。
_CH14D_INVNO_RE = re.compile(r"INVOICE\s+NO\s+(\S+)")
_CH14D_DATE_RE = re.compile(r"INVOICE\s+DATE\s+(\d{2})-(\d{2})-(\d{4})")
_CH14D_CONSIGNEE_RE = re.compile(r"^(.+?)\s+INVOICE\s+DATE", re.MULTILINE)
_CH14D_SHIPPER_RE = re.compile(r"SHIPPER\s*:\s*(.+)")
_CH14D_POL_RE = re.compile(r"POL\s*/\s*ETD\s*:\s*(.+?)\s*/\s*(\d{2})-(\d{2})-(\d{4})")
_CH14D_POD_RE = re.compile(r"POD\s*/\s*ETA\s*:\s*(.+?)\s*/\s*(\d{2})-(\d{2})-(\d{4})")
_CH14D_HBL_RE = re.compile(r"HOUSE\s+B/L\s+NO\.?\s*:\s*(\S+)")
_CH14D_VESSEL_RE = re.compile(r"VESSEL/VOY\s+(.+)")
_CH14D_PKGS_RE = re.compile(r"NO\.\s*OF\s*PKGS\s*:\s*(.+)")
_CH14D_WEIGHT_RE = re.compile(r"KGS\s*/\s*LBS\s*\(G\)\s*:\s*(.+)")
_CH14D_CBM_RE = re.compile(r"CNTR\.\s*COUNT\s*:\s*(.+)")
_CH14D_TOTAL_RE = re.compile(r"TOTAL\s+AMOUNT\s+RMB\s+([\d,]+\.\d{2})", re.IGNORECASE)
_CH14D_MIXED_RE = re.compile(r"RATE\s*\(\s*USD\s*\)", re.IGNORECASE)
# 只認這幾種固定費用名稱開頭，避免誤吃其他列 (例如抬頭、扣款明細列)
_CH14D_FEE_PREFIXES = ("CFS", "DOC FEE", "報關費", "拖車費", "入閘費")
# 描述與金額欄的分界：lazy 比對讓 desc 盡量短，金額欄 (數字/逗號/小數點/
# 空白/負號) 從最早能完整比對到行尾的地方開始算，括號「)」不在容許字元裡，
# 遇到「(RMB 320)」這種描述裡帶數字的備註，也會先跳過整個括號才切到金額欄
_CH14D_TAIL_SPLIT_RE = re.compile(r"^(?P<desc>.*?\S)\s+(?P<tail>[\d,.\s-]+)$")


def _ch14d_mmddyyyy(mm, dd, yyyy) -> Optional[datetime]:
    try:
        return datetime(int(yyyy), int(mm), int(dd))
    except ValueError:
        return None


def _ch14d_items_rmb(text: str) -> List[Dict]:
    """單一幣別版面：每筆費用列取最後一個數字 token 當金額 (AMOUNT 欄本身
    沒被版面拆開，前面的單價/數量欄有沒有被拆開都不影響)。"""
    items = []
    for line in text.splitlines():
        line = line.strip()
        if not any(line.startswith(p) for p in _CH14D_FEE_PREFIXES):
            continue
        m = _CH14D_TAIL_SPLIT_RE.match(line)
        if not m:
            continue
        tail_tokens = m.group("tail").split()
        if not tail_tokens:
            continue
        amount = _ch25_num(tail_tokens[-1])
        if amount is None:
            continue
        items.append({"description": m.group("desc").strip(), "amount": round(amount, 2), "vat": None})
    return items


def _ch14d_build(text: str) -> Dict:
    invno_m = _CH14D_INVNO_RE.search(text)
    date_m = _CH14D_DATE_RE.search(text)
    cnee_m = _CH14D_CONSIGNEE_RE.search(text)
    shipper_m = _CH14D_SHIPPER_RE.search(text)
    pol_m = _CH14D_POL_RE.search(text)
    pod_m = _CH14D_POD_RE.search(text)
    hbl_m = _CH14D_HBL_RE.search(text)
    vessel_m = _CH14D_VESSEL_RE.search(text)
    pkgs_m = _CH14D_PKGS_RE.search(text)
    weight_m = _CH14D_WEIGHT_RE.search(text)
    cbm_m = _CH14D_CBM_RE.search(text)

    volume_parts = []
    if pkgs_m:
        volume_parts.append(pkgs_m.group(1).strip())
    if weight_m:
        volume_parts.append(f"G.W {weight_m.group(1).strip()}")
    if cbm_m:
        volume_parts.append(f"CBM {cbm_m.group(1).strip()}")

    header = {
        "invoice_no": invno_m.group(1) if invno_m else "N/A",
        "invoice_date": _ch14d_mmddyyyy(*date_m.groups()) if date_m else "N/A",
        "supplier": _CH14_SUPPLIER_B,
        "consignee": cnee_m.group(1).strip() if cnee_m else "N/A",
        "order_no": "N/A",
        "arrive_date": _ch14d_mmddyyyy(pod_m.group(2), pod_m.group(3), pod_m.group(4)) if pod_m else "N/A",
        "onboard_date": _ch14d_mmddyyyy(pol_m.group(2), pol_m.group(3), pol_m.group(4)) if pol_m else "N/A",
        "bl_no": hbl_m.group(1) if hbl_m else "N/A",
        "mbl_no": "N/A",
        "port_of_loading": pol_m.group(1).strip() if pol_m else "N/A",
        "port_of_discharge": pod_m.group(1).strip() if pod_m else "N/A",
        "volume": " / ".join(volume_parts) if volume_parts else "N/A",
        "vessel": vessel_m.group(1).strip() if vessel_m else "N/A",
        "container_no": "N/A",
        "shipper": shipper_m.group(1).strip() if shipper_m else "N/A",
    }

    total_m = _CH14D_TOTAL_RE.search(text)
    total = _ch25_num(total_m.group(1)) if total_m else None
    if _CH14D_MIXED_RE.search(text):
        items = ([{"description": "FREIGHT INVOICE - TOTAL CHARGES", "amount": round(total, 2), "vat": None}]
                  if total else [])
    else:
        items = _ch14d_items_rmb(text)
        if not items and total:
            items = [{"description": "FREIGHT INVOICE - TOTAL CHARGES", "amount": round(total, 2), "vat": None}]
    return {"header": header, "items": items}


# ---------- 格式 C - Excel：深圳分公司英文版「STATEMENT」逐月分帳號工作表 ----------
# 跟格式 B 同一家公司 (英文全名 TRANS WAGON INT'L (CHINA) CO.,LTD. Shenzhen
# Branch)，但帳本是逐月累積的分帳號工作表 (核心 read_spreadsheet() 只交出
# 「顯示中」的工作表；歷史月份的工作表都被供應商自己隱藏起來當工作副本，
# 不會混進來，所以每次轉檔實際上只會看到當月那幾個分頁)。每個工作表 =
# 一個帳號、一個月份的對帳單；裡面每一列是一筆費用，同一個 Invoice NO.
# 可能對到好幾個 HOUSE BILL NO. (各自一列)，要合併成同一張發票的品項。
# 欄位隨月份增減 (有時只有單一 D/R Amount、有時拆成 OCEAN FREIGHT/LOCAL
# CHARGES/DOC/HANDLING CHARGES/VN LOCAL CHARGES 等)，不能用固定欄位座標，
# 要用表頭文字逐欄比對 (2027-01-01)。
_CH14C_FEE_ALIASES = {
    "OCEAN FREIGHT": "OCEAN FREIGHT",
    "LOCAL CHARGES": "LOCAL CHARGES",
    "DOC": "DOC FEE",
    "HANDLING CHARGES": "HANDLING CHARGES",
    "HANDLING FEE": "HANDLING CHARGES",
    "VN LOCAL CHARGES": "VN LOCAL CHARGES",
    "VN DOC": "VN DOC FEE",
    "VN CUSTOMS": "VN CUSTOMS",
    "VN TRUCKING FEE": "VN TRUCKING FEE",
}


def _ch14c_find_header(rows: List[list]) -> Optional[int]:
    """表頭列：同一列裡同時有「Date」跟「Invoice NO.」兩個儲存格 (欄位
    每月可能往右移，不是固定座標，不能只看前兩欄)。"""
    for i, row in enumerate(rows[:15]):
        if not row:
            continue
        texts = {c.replace("\n", " ").strip() for c in row if isinstance(c, str)}
        if "Date" in texts and any(t.upper().startswith("INVOICE NO") for t in texts):
            return i
    return None


def _ch14c_classify_cols(header_row: list):
    """欄位分類：Date→船期、ETA→到港日、Invoice NO.→發票號碼、HOUSE BILL
    NO./HOUSE NO.→提單號、CONTAINER NO→櫃號、D/R Amount→這一列自己的合計
    (稽核用，不是品項)；其餘費用欄用別名表轉成標準名稱。"""
    cols: Dict[str, int] = {}
    fees: List[Tuple[int, str]] = []
    total_col = None
    for i, cell in enumerate(header_row):
        if not isinstance(cell, str) or not cell.strip():
            continue
        key = cell.replace("\n", " ").strip()
        key_upper = key.upper()
        if key == "Date":
            cols["date"] = i
        elif key == "ETA":
            cols["eta"] = i
        elif key_upper.startswith("INVOICE NO"):
            cols["invoice_no"] = i
        elif key_upper.startswith("HOUSE BILL NO") or key_upper.startswith("HOUSE NO"):
            cols["house"] = i
        elif key_upper.startswith("CONTAINER NO"):
            cols["container"] = i
        elif key_upper.startswith("D/R AMOUNT"):
            total_col = i
        else:
            # 費用欄名稱後面常接著 "\n(USD)" 這種幣別備註，用 startswith 比對
            for alias, label in _CH14C_FEE_ALIASES.items():
                if key_upper.startswith(alias):
                    fees.append((i, label))
                    break
    return cols, fees, total_col


def _ch14c_sheet_info(rows: List[list]) -> Dict:
    """「TO:」那一列的下一列第一欄＝客戶名稱；「Date:」那一格右邊的值＝
    對帳單開立日期 (原帳單沒有逐筆發票日期，整張對帳單共用這個日期)。"""
    consignee, stmt_date = "N/A", "N/A"
    for i, row in enumerate(rows[:12]):
        if not row:
            continue
        if isinstance(row[0], str) and row[0].strip().upper() == "TO:":
            if i + 1 < len(rows) and rows[i + 1] and isinstance(rows[i + 1][0], str):
                consignee = rows[i + 1][0].strip()
        for j, cell in enumerate(row):
            if isinstance(cell, str) and cell.strip().rstrip(":").upper() == "DATE" and j + 1 < len(row):
                stmt_date = _ch26_date_to_str(row[j + 1]) or "N/A"
    return {"consignee": consignee, "stmt_date": stmt_date}


def _ch14c_sheet_groups(rows: List[list]) -> List[Dict]:
    """同一個 Invoice NO. 的所有列合併成一張發票；表尾「** TOTAL BALANCE
    DUE ... **」列到此為止，不當資料列。"""
    h_idx = _ch14c_find_header(rows)
    if h_idx is None:
        return []
    cols, fees, _total_col = _ch14c_classify_cols(rows[h_idx])
    inv_col = cols.get("invoice_no")
    if inv_col is None or not fees:
        return []
    date_col, eta_col = cols.get("date"), cols.get("eta")
    house_col, container_col = cols.get("house"), cols.get("container")
    info = _ch14c_sheet_info(rows)

    groups: Dict[str, Dict] = {}
    order: List[str] = []
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if not row:
            break
        c0 = row[0]
        if isinstance(c0, str) and "TOTAL BALANCE DUE" in c0.upper():
            break
        inv_val = _ch26_cell(row, inv_col)
        if inv_val in (None, ""):
            continue
        inv_no = str(inv_val).strip()
        if not inv_no:
            continue
        if inv_no not in groups:
            groups[inv_no] = {
                "header": {
                    "invoice_no": inv_no, "invoice_date": info["stmt_date"],
                    "supplier": _CH14_SUPPLIER_B, "consignee": info["consignee"],
                    "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
                    "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A",
                    "port_of_discharge": "N/A", "volume": "N/A", "vessel": "N/A",
                    "container_no": "N/A", "shipper": "N/A",
                },
                "items": [],
            }
            order.append(inv_no)
        onboard = _ch26_date_to_str(_ch26_cell(row, date_col)) if date_col is not None else None
        arrive = _ch26_date_to_str(_ch26_cell(row, eta_col)) if eta_col is not None else None
        bl_val = _ch26_cell(row, house_col) if house_col is not None else None
        container_val = _ch26_cell(row, container_col) if container_col is not None else None
        bl_str = str(bl_val).strip() if bl_val not in (None, "") else "N/A"
        container_str = str(container_val).strip() if container_val not in (None, "") else "N/A"
        for idx, label in fees:
            amount = _ch25_num(_ch26_cell(row, idx))
            if not amount:
                continue
            groups[inv_no]["items"].append({
                "description": label, "amount": round(amount, 2), "vat": None,
                "onboard_date": onboard or "N/A", "arrive_date": arrive or "N/A",
                "bl_no": bl_str, "container_no": container_str,
            })
    return [groups[k] for k in order if groups[k]["items"]]


def _ch14c_sheet_totals(rows: List[list]) -> List[Dict]:
    """每一列自己的「D/R Amount」是該列費用欄的加總 (不是整張工作表的
    合計)；同一個 Invoice NO. 底下好幾列的 D/R Amount 加起來，就是這張
    發票的稽核總額，跟 _ch14c_sheet_groups() 算出來的品項加總互相勾稽。"""
    h_idx = _ch14c_find_header(rows)
    if h_idx is None:
        return []
    cols, _fees, total_col = _ch14c_classify_cols(rows[h_idx])
    inv_col = cols.get("invoice_no")
    if inv_col is None or total_col is None:
        return []
    totals: Dict[str, float] = {}
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if not row:
            break
        c0 = row[0]
        if isinstance(c0, str) and "TOTAL BALANCE DUE" in c0.upper():
            break
        inv_val = _ch26_cell(row, inv_col)
        if inv_val in (None, ""):
            continue
        inv_no = str(inv_val).strip()
        if not inv_no:
            continue
        amount = _ch25_num(_ch26_cell(row, total_col))
        if amount is not None:
            totals[inv_no] = round(totals.get(inv_no, 0.0) + amount, 2)
    return [{"invoice_no": k, "total": v} for k, v in totals.items()]


# ---------- 整合：Excel 三種版型共用一個 sheet_parse ----------

def _ch14_sheet_format(rows: List[list]) -> Optional[str]:
    for row in rows[:15]:
        if not row:
            continue
        c0 = row[0].strip() if isinstance(row[0], str) else ""
        c1 = row[1].strip() if len(row) > 1 and isinstance(row[1], str) else ""
        if c0 == "发货人" and c1 == "提单号":
            return "A"
        if c0 == "MESSRS":
            return "B"
    if _ch14c_find_header(rows) is not None:
        return "C"
    return None


def parse_ch14_sheets(book) -> List[Dict]:
    groups = []
    for name, rows in book.sheets:
        if not rows:
            continue
        fmt = _ch14_sheet_format(rows)
        if fmt == "A":
            items = _ch14a_sheet_items(rows)
            if items:
                groups.append({"header": _ch14a_default_header(_ch14a_consignee(rows)), "items": items})
        elif fmt == "B":
            fields = _ch14b_excel_fields(rows)
            if fields.get("items"):
                groups.append(_ch14b_build(fields))
        elif fmt == "C":
            groups.extend(_ch14c_sheet_groups(rows))
    return groups


def ch14_sheet_totals(book) -> List[Dict]:
    """格式 A 沒有發票號碼 (每筆都是 N/A)，跟 CH12/CH13 一樣彙總成同一個
    整檔合計；格式 B 本身就是 1 檔 1 張發票，用自己的發票號碼獨立稽核；
    格式 C 逐列累計成每張發票 (Invoice NO.) 各自的合計，見
    _ch14c_sheet_totals()。"""
    entries = []
    a_total, a_found = 0.0, False
    for name, rows in book.sheets:
        if not rows:
            continue
        fmt = _ch14_sheet_format(rows)
        if fmt == "A":
            total = _ch14a_grand_total(rows)
            if total:
                a_total += total
                a_found = True
        elif fmt == "C":
            entries.extend(_ch14c_sheet_totals(rows))
        elif fmt == "B":
            # 不帶 "sheet" 鍵：格式 B 的品項沒有標記 "_vt_sheet" (1 檔只有 1 張
            # 發票，不需要按工作表拆開各自稽核)，帶了反而會讓
            # audit_invoice_totals() 找不到對應的 "_vt_sheet" 列，totals 整筆
            # 被丟掉，誤判成「沒有可勾稽的總額」(2027-01-01 使用者回報深圳分公司
            # 運費結算通知單 Excel 版全部誤判「低」，PDF 版卻是「高」才查出)。
            fields = _ch14b_excel_fields(rows)
            if fields.get("invoice_no") and fields.get("total"):
                entries.append({"invoice_no": fields["invoice_no"],
                                 "total": round(fields["total"], 2)})
    if a_found:
        entries.append({"invoice_no": None, "sheet": None, "total": round(a_total, 2)})
    return entries


register_supplier(
    "CH14", _CH14_SUPPLIER_A,
    detect_ch14, parse_ch14,
    extract_grand_total=_ch14_pdf_grand_total,
    sheet_parse=parse_ch14_sheets, sheet_totals=ch14_sheet_totals,
)


# ============================================================
# CH16-上海箭特：上海箭特国际货运代理有限公司东莞分公司
# (Giant Asia Co., Ltd. Dong Guan Branch)
# 幣別分開：RMB 用 CH16 (格式 A「GIANT INVOICE」Excel／格式 C 电子发票 PDF，
# 跟 CH10 共用 _parse_cn_vat_invoice_pdf())；HKD (KOR-HK 進口) 用 CH16_HKD
# (格式 B「GIANT INVOICE」PDF，跟 RMB 版面相同但多了目的地費用欄)。
# ============================================================

_CH16_SUPPLIER = "上海箭特国际货运代理有限公司东莞分公司"


def detect_ch16(text: str) -> bool:
    if "上海箭特国际货运代理有限公司东莞分公司" not in text:
        return False
    # KOR-HK 進口 (HKD) 是 CH16_HKD 自己的版型，避免跟這家 RMB 的混到
    return "KOR-HK" not in text


def _ch16_default_header(consignee: str = "N/A") -> Dict:
    return {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": _CH16_SUPPLIER,
        "consignee": consignee, "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "port_of_discharge": "N/A",
        "volume": "N/A", "vessel": "N/A", "container_no": "N/A", "shipper": "N/A",
    }


# ---------- 格式 A：GIANT INVOICE (Excel) ----------

def _ch16a_find_header(rows: List[list]) -> Optional[int]:
    for i, row in enumerate(rows[:20]):
        if not row:
            continue
        c0 = row[0].strip() if isinstance(row[0], str) else ""
        c1 = row[1].strip() if len(row) > 1 and isinstance(row[1], str) else ""
        if c0 == "B/L DATE" and c1 == "HAWB NO":
            return i
    return None


def _ch16a_header_fields(rows: List[list], h_idx: int):
    """CUSTOMER／INVOICE DATE／INVOICE NO. 都在表頭列上方，標籤跟值可能
    同一格 (CUSTOMER)，也可能隔一欄 (INVOICE DATE／INVOICE NO.)。INVOICE
    NO. 是「文字 + 序號」兩欄組合 (序號是數字時不要小數點)。"""
    consignee = invoice_no = invoice_date = None
    for row in rows[:h_idx]:
        if not row or not isinstance(row[0], str):
            continue
        cell = row[0]
        m = re.match(r"^CUSTOMER[:：]\s*(.+)$", cell.strip())
        if m:
            consignee = m.group(1).strip()
            continue
        nospace = re.sub(r"\s+", "", cell).rstrip(":：").upper()
        if nospace == "INVOICEDATE":
            invoice_date = _ch26_date_to_str(_ch26_cell(row, 1))
        elif nospace.startswith("INVOICENO"):
            text_part, serial = _ch26_cell(row, 1), _ch26_cell(row, 2)
            if text_part not in (None, "") and serial not in (None, ""):
                invoice_no = f"{str(text_part).strip()} {_ch06_fmt_num(serial)}"
    return consignee or "N/A", invoice_no or "N/A", invoice_date or "N/A"


def _ch16a_date(value) -> Optional[str]:
    """B/L DATE 印成「yyyy.mm.dd」純文字儲存格，不是真正的日期值。"""
    if isinstance(value, str):
        m = re.match(r"^(\d{4})\.(\d{2})\.(\d{2})$", value.strip())
        if m:
            return _format_date_en(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    return _ch26_date_to_str(value)


def _ch16a_sheet_items(rows: List[list], h_idx: int) -> List[Dict]:
    items: List[Dict] = []
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if not row:
            continue
        c0 = row[0] if isinstance(row[0], str) else None
        if isinstance(c0, str) and "TOTAL" in c0.upper():
            break
        hawb = _ch26_cell(row, 1)
        if not isinstance(hawb, str) or not hawb.strip():
            continue
        amount_val = _ch25_num(_ch26_cell(row, 8))
        if amount_val is None:
            continue
        rate_val = _ch26_cell(row, 6)
        tax_val = _ch25_num(_ch26_cell(row, 7))
        ct_val, wt_val = _ch26_cell(row, 4), _ch26_cell(row, 5)
        vol_parts = []
        if ct_val not in (None, ""):
            vol_parts.append(f"{_ch06_fmt_num(ct_val)} CTN")
        if wt_val not in (None, ""):
            vol_parts.append(f"{_ch06_fmt_num(wt_val)} KG")
        dest_val = _ch26_cell(row, 3)
        items.append({
            "description": f"运费（{rate_val}）" if rate_val not in (None, "") else "运费",
            "amount": round(amount_val, 2),
            "vat": round(tax_val, 2) if tax_val else None,
            "onboard_date": _ch16a_date(_ch26_cell(row, 0)) or "N/A",
            "bl_no": str(hawb).strip(),
            "port_of_discharge": str(dest_val).strip() if dest_val not in (None, "") else "N/A",
            "volume": " / ".join(vol_parts) if vol_parts else "N/A",
        })
    return items


def _ch16a_grand_total(rows: List[list], h_idx: int) -> Optional[float]:
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if not row:
            continue
        c0 = row[0] if isinstance(row[0], str) else None
        if isinstance(c0, str) and "TOTAL" in c0.upper():
            return _ch25_num(_ch26_cell(row, 8))
    return None


def parse_ch16_sheets(book) -> List[Dict]:
    groups = []
    for name, rows in book.sheets:
        if not rows:
            continue
        h_idx = _ch16a_find_header(rows)
        if h_idx is None:
            continue
        items = _ch16a_sheet_items(rows, h_idx)
        if not items:
            continue
        consignee, invoice_no, invoice_date = _ch16a_header_fields(rows, h_idx)
        header = _ch16_default_header(consignee)
        header["invoice_no"], header["invoice_date"] = invoice_no, invoice_date
        groups.append({"header": header, "items": items})
    return groups


def ch16_sheet_totals(book) -> List[Dict]:
    """格式 A 每個檔案就是 1 張發票，有自己的 INVOICE NO.，直接用它獨立稽核
    (跟 CH12/CH13 的「整檔合計」不同，這家不需要)。
    不帶 "sheet" 鍵：品項沒有標記 "_vt_sheet" (1 檔只有 1 張發票，不需要按
    工作表拆開各自稽核)，帶了反而會讓 audit_invoice_totals() 找不到對應的
    "_vt_sheet" 列，totals 整筆被丟掉，誤判成「沒有可勾稽的總額」(同 CH14
    格式 B 的教訓，見 ch14_sheet_totals() 說明；2027-01-01 使用者回報 CH16
    「YY」系列帳單全部誤判「低」才查出)。"""
    entries = []
    for name, rows in book.sheets:
        if not rows:
            continue
        h_idx = _ch16a_find_header(rows)
        if h_idx is None:
            continue
        _, invoice_no, _ = _ch16a_header_fields(rows, h_idx)
        total = _ch16a_grand_total(rows, h_idx)
        if invoice_no != "N/A" and total:
            entries.append({"invoice_no": invoice_no, "total": round(total, 2)})
    return entries


# ---------- 格式 B：GIANT INVOICE (PDF)，RMB 空運結算單，跟格式 A (Excel)
# 同一份模板印出來的 PDF 版 (抬頭同樣是 "[ INVOICE ]")，只是品項列多了幾欄
# 拆開列示的費用 (运费/燃油费/报关费/操作费…)，最後都加總到 TOTAL AMOUNT。
# 不抓個別費用名稱 (每月欄位可能增減)，跟格式 A 一樣只取品項列最後一個數字
# 當作這筆費用的總額 (2027-01-01 使用者樣本 "GNT-2026賬單明細 船务.pdf")。
# ---------- 格式 C：电子发票 (PDF)，跟 CH10 共用 _parse_cn_vat_invoice_pdf() ----------

def _ch16b_pdf_header(text: str) -> Dict:
    consignee = invoice_no = invoice_date = None
    m = re.search(r"CUSTOMER[:：]\s*([\u4e00-\u9fff]+)", text)
    if m:
        consignee = m.group(1)
    m = re.search(r"INVOICE DATE[:：]\s*(\d{4}-\d{1,2}-\d{1,2})", text)
    if m:
        y, mo, d = (int(p) for p in m.group(1).split("-"))
        invoice_date = datetime(y, mo, d)
    m = re.search(r"INVOICE NO\.\s*(.+)", text)
    if m:
        invoice_no = m.group(1).strip()
    header = _ch16_default_header(consignee or "N/A")
    header["invoice_no"] = invoice_no or "N/A"
    header["invoice_date"] = invoice_date or "N/A"
    return header


def _ch16b_item_line(line: str) -> Optional[Dict]:
    """B/L DATE HAWB NO LOT# SHIPPER Dest C/T W'T(kg) RATE <數個費用> TOTAL。
    SHIPPER 是自由文字，用「RATE 欄一定含 "/"」往前定位 Dest/C/T/W'T 三欄。"""
    tokens = line.split()
    if len(tokens) < 9 or not re.match(r"^\d{4}\.\d{2}\.\d{2}$", tokens[0]):
        return None
    rate_idx = None
    for i in range(6, len(tokens) - 1):
        if "/" in tokens[i] and not re.match(r"^[\d,]+\.\d+$", tokens[i]):
            rate_idx = i
            break
    if rate_idx is None or rate_idx + 1 >= len(tokens):
        return None
    dest, ct, wt = tokens[rate_idx - 3], tokens[rate_idx - 2], tokens[rate_idx - 1]
    if _ch25_num(ct) is None or _ch25_num(wt) is None:
        return None
    amount_val = _ch25_num(tokens[-1])
    if amount_val is None:
        return None
    return {
        "date": tokens[0], "hawb": tokens[1], "lot": tokens[2],
        "shipper": " ".join(tokens[3:rate_idx - 3]), "dest": dest, "ct": ct, "wt": wt,
        "rate": tokens[rate_idx], "amount": amount_val,
    }


def _ch16b_items(text: str) -> List[Dict]:
    items: List[Dict] = []
    for raw_line in text.splitlines():
        parsed = _ch16b_item_line(raw_line.strip())
        if not parsed:
            continue
        vol_parts = []
        ct_val, wt_val = _ch25_num(parsed["ct"]), _ch25_num(parsed["wt"])
        if ct_val:
            vol_parts.append(f"{_ch06_fmt_num(ct_val)} CTN")
        if wt_val:
            vol_parts.append(f"{_ch06_fmt_num(wt_val)} KG")
        items.append({
            "description": f"运费（{parsed['rate']}）",
            "amount": round(parsed["amount"], 2),
            "vat": None,
            "onboard_date": _ch16a_date(parsed["date"]) or "N/A",
            "bl_no": parsed["hawb"],
            "order_no": parsed["lot"],
            "port_of_discharge": parsed["dest"] or "N/A",
            "shipper": parsed["shipper"] or "N/A",
            "volume": " / ".join(vol_parts) if vol_parts else "N/A",
        })
    return items


def _ch16b_grand_total(text: str) -> Optional[float]:
    for line in text.splitlines():
        if line.strip().startswith("TOTAL"):
            nums = re.findall(r"[\d,]+\.\d{2}", line)
            if nums:
                return _ch25_num(nums[-1])
    return None


def parse_ch16(text: str) -> Dict:
    if "[ INVOICE ]" in text:
        return {"header": _ch16b_pdf_header(text), "items": _ch16b_items(text)}
    parsed = _parse_cn_vat_invoice_pdf(text)
    header = _ch16_default_header(parsed.get("consignee") or "N/A")
    header["invoice_no"] = parsed.get("invoice_no") or "N/A"
    header["invoice_date"] = parsed.get("invoice_date") or "N/A"
    if parsed.get("vessel"):
        header["vessel"] = parsed["vessel"]
    if parsed.get("pol"):
        header["port_of_loading"] = parsed["pol"]
    if parsed.get("pod"):
        header["port_of_discharge"] = parsed["pod"]
    return {"header": header, "items": parsed["items"]}


def _ch16_pdf_grand_total(text: str) -> Optional[float]:
    if "[ INVOICE ]" in text:
        return _ch16b_grand_total(text)
    m = _CH10_PDF_GRAND_RE.search(text)
    return _ch25_num(m.group(1)) if m else None


register_supplier(
    "CH16", _CH16_SUPPLIER,
    detect_ch16, parse_ch16,
    extract_grand_total=_ch16_pdf_grand_total,
    sheet_parse=parse_ch16_sheets, sheet_totals=ch16_sheet_totals,
)


# ============================================================
# CH16_HKD：同一家 (上海箭特)，格式 B「GIANT INVOICE」PDF，KOR-HK 進口，HKD。
# 明細欄每列有 3 或 4 個數字：3 個＝FSC／运费／TOTAL，4 個＝FSC／HK
# DELIVERY CHARGE／运费／TOTAL (用數字個數分辨，不是固定欄位)。
# ============================================================

def detect_ch16_hkd(text: str) -> bool:
    return "上海箭特国际货运代理有限公司东莞分公司" in text and "KOR-HK" in text


def _ch16hkd_item_line(line: str) -> Optional[Dict]:
    """明細列：日期(yyyy.mm.dd) HAWB LOT# SHIPPER... HK C/T W'T(kg) <3或4個金額>。
    SHIPPER 是自由文字，用「HK」這個 Dest 標記 (一定是獨立一個字詞) 當分界。"""
    tokens = line.split()
    if len(tokens) < 7 or not re.match(r"^\d{4}\.\d{2}\.\d{2}$", tokens[0]):
        return None
    try:
        hk_idx = tokens.index("HK", 3)
    except ValueError:
        return None
    rest = tokens[hk_idx + 1:]
    if len(rest) < 5:
        return None
    ct, wt = rest[0], rest[1]
    nums = rest[2:]
    if len(nums) == 3:
        fsc, delivery, freight = nums[0], None, nums[1]
    elif len(nums) == 4:
        fsc, delivery, freight = nums[0], nums[1], nums[2]
    else:
        return None
    return {
        "date": tokens[0], "hawb": tokens[1], "lot": tokens[2],
        "shipper": " ".join(tokens[3:hk_idx]),
        "ct": ct, "wt": wt, "fsc": fsc, "delivery": delivery, "freight": freight,
    }


def _ch16hkd_date(value: str) -> Optional[datetime]:
    try:
        y, mo, d = (int(p) for p in value.split("."))
        return datetime(y, mo, d)
    except (ValueError, AttributeError):
        return None


def parse_ch16_hkd(text: str) -> Dict:
    consignee = invoice_no = invoice_date = None
    m = re.search(r"CUSTOMER[:：]\s*(\S+)", text)
    if m:
        consignee = m.group(1).strip()
    m = re.search(r"INVOICE NO\.\s*:\s*(.+)", text)
    if m:
        invoice_no = m.group(1).strip()
    m = re.search(r"INVOICE DATE[:：]\s*(\d{4}-\d{2}-\d{2})", text)
    if m:
        invoice_date = datetime(*(int(p) for p in m.group(1).split("-")))

    header = _ch16_default_header(consignee or "N/A")
    header["invoice_no"] = invoice_no or "N/A"
    header["invoice_date"] = invoice_date or "N/A"

    items: List[Dict] = []
    for raw_line in text.splitlines():
        parsed = _ch16hkd_item_line(raw_line.strip())
        if not parsed:
            continue
        common = {
            "order_no": parsed["lot"],
            "onboard_date": _ch16hkd_date(parsed["date"]) or "N/A",
            "bl_no": parsed["hawb"],
            "port_of_discharge": "HK",
            "volume": f"{parsed['ct']} CTN / {parsed['wt']} KG",
            "shipper": parsed["shipper"] or "N/A",
        }
        fsc = _ch25_num(parsed["fsc"])
        if fsc:
            items.append({"description": "FSC燃油费", "amount": round(fsc, 2), "vat": None, **common})
        if parsed["delivery"] is not None:
            delivery = _ch25_num(parsed["delivery"])
            if delivery:
                items.append({"description": "HK DELIVERY CHARGE 目的地费用", "amount": round(delivery, 2),
                               "vat": None, **common})
        freight = _ch25_num(parsed["freight"])
        if freight:
            items.append({"description": "运费", "amount": round(freight, 2), "vat": None, **common})
    return {"header": header, "items": items}


def _ch16hkd_grand_total(text: str) -> Optional[float]:
    m = re.search(r"HK\$\s*([\d,]+\.?\d*)", text)
    return _ch25_num(m.group(1)) if m else None


register_supplier(
    "CH16_HKD", _CH16_SUPPLIER,
    detect_ch16_hkd, parse_ch16_hkd,
    extract_grand_total=_ch16hkd_grand_total,
)


# ============================================================
# CH17-宜春天祥：宜春市天祥报关有限公司 (RMB，無稅)
# 2 張工作表：「報關費明細」(名稱不固定，用表頭文字判斷)、「產地證」。
# 「產地證」每列自己的發票號碼都不同，沒有單一發票號碼可以對應整張工作表
# 的合計欄，不勉強稽核 (跟 CH23 服務費工作表同一個道理，見該處註解)；
# 「報關費明細」全部共用 INVOICE NO = N/A，可以整張工作表一起稽核。
# ============================================================

_CH17_SUPPLIER = "宜春市天祥报关有限公司"


def detect_ch17(text: str) -> bool:
    return _CH17_SUPPLIER in text


def _ch17_default_header() -> Dict:
    return {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": _CH17_SUPPLIER,
        "consignee": "N/A", "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "port_of_discharge": "N/A",
        "volume": "N/A", "vessel": "N/A", "container_no": "N/A", "shipper": "N/A",
    }


def _ch17_find_header1(rows: List[list]) -> Optional[int]:
    """報關費明細表頭：序号｜统一编号 (工作表名稱不固定，不能用名稱判斷)。"""
    for i, row in enumerate(rows[:5]):
        if not row or not isinstance(row[0], str) or not isinstance(_ch26_cell(row, 1), str):
            continue
        if row[0].strip() == "序号" and row[1].strip() == "统一编号":
            return i
    return None


def _ch17_sheet1_items(rows: List[list], h_idx: int, sheet_name: str) -> List[Dict]:
    items: List[Dict] = []
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if not row:
            continue
        consignee = _ch26_cell(row, 3)
        if not isinstance(consignee, str) or not consignee.strip():
            continue  # 沒有標籤的小計列：境内收发货人是空的，跳過
        if consignee.strip() in ("总计", "合计"):
            # 总计列剛好把文字寫進「境内收发货人」欄 (跟上面的小計列不同，不是
            # 空白)，不是一筆品項；漏過濾會把總額重複加進品項，金額稽核永遠
            # 多出一倍總額 (2027-01-01 天祥10月/11月/12月等樣本發現)。
            continue
        customs_no, bl_no = _ch26_cell(row, 2), _ch26_cell(row, 5)
        duty_mode, vessel = _ch26_cell(row, 7), _ch26_cell(row, 9)
        common = {
            "consignee": consignee.strip(),
            "order_no": str(customs_no).strip() if customs_no not in (None, "") else "N/A",
            "onboard_date": _ch26_date_to_str(_ch26_cell(row, 6)) or "N/A",
            "bl_no": str(bl_no).strip() if bl_no not in (None, "") else "N/A",
            "vessel": str(vessel).strip() if vessel not in (None, "") else "N/A",
            "_vt_sheet": sheet_name,
        }
        mode_text = str(duty_mode).strip() if duty_mode not in (None, "") else ""
        fee = _ch25_num(_ch26_cell(row, 10))
        if fee:
            items.append({"description": f"费用（{mode_text}）", "amount": round(fee, 2), "vat": None, **common})
        join_fee = _ch25_num(_ch26_cell(row, 11))
        if join_fee:
            items.append({"description": f"联单（{mode_text}）", "amount": round(join_fee, 2), "vat": None, **common})
    return items


def _ch17_sheet1_total(rows: List[list], h_idx: int) -> Optional[float]:
    """找小計／總計列：序号｜境内收发货人等標籤欄都是空的那一列 (不管有沒有
    印「总计」文字——有些月份乾脆不印，直接留一列只填數字)。「费用」「联单」
    兩欄要相加才是總額 (天祥12月樣本：费用 35250 + 联单 2020 = 37270，才等於
    品項加總；大多數月份「联单」已經併進「费用」欄，该欄本身是空的，加 0
    不影響結果)。"""
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if not row:
            continue
        label_cols = row[:10] if len(row) >= 10 else row
        is_blank_row = all(cell in (None, "") for cell in label_cols)
        has_total_mark = any(isinstance(cell, str) and cell.strip() in ("总计", "合计")
                              for cell in label_cols)
        if not is_blank_row and not has_total_mark:
            continue  # 還是品項列 (境内收发货人等標籤欄有值，也沒有总计/合计字樣)
        fee = _ch25_num(_ch26_cell(row, 10))
        join = _ch25_num(_ch26_cell(row, 11))
        if fee is None and join is None:
            continue
        return (fee or 0.0) + (join or 0.0)
    return None


def _ch17_find_header2(rows: List[list]) -> Optional[int]:
    """產地證表頭：日期｜企业名称 (工作表名稱不固定)。"""
    for i, row in enumerate(rows[:5]):
        if not row or not isinstance(row[0], str) or not isinstance(_ch26_cell(row, 1), str):
            continue
        if row[0].strip() == "日期" and row[1].strip() == "企业名称":
            return i
    return None


def _ch17_sheet2_items(rows: List[list], h_idx: int) -> List[Dict]:
    items: List[Dict] = []
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if not row:
            continue
        c0 = row[0]
        if isinstance(c0, str) and c0.strip() in ("合计", "合計"):
            break
        amount = _ch25_num(_ch26_cell(row, 2))
        if amount is None:
            continue
        enterprise, invoice_no, cert_no = _ch26_cell(row, 1), _ch26_cell(row, 3), _ch26_cell(row, 4)
        items.append({
            "description": "產地證", "amount": round(amount, 2), "vat": None,
            "consignee": str(enterprise).strip() if enterprise not in (None, "") else "N/A",
            "invoice_no": str(invoice_no).strip() if invoice_no not in (None, "") else "N/A",
            "order_no": str(cert_no).strip() if cert_no not in (None, "") else "N/A",
            "onboard_date": _ch26_date_to_str(_ch26_cell(row, 0)) or "N/A",
        })
    return items


def parse_ch17_sheets(book) -> List[Dict]:
    groups = []
    for name, rows in book.sheets:
        if not rows:
            continue
        h1 = _ch17_find_header1(rows)
        if h1 is not None:
            items = _ch17_sheet1_items(rows, h1, name)
            if items:
                groups.append({"header": _ch17_default_header(), "items": items})
            continue
        h2 = _ch17_find_header2(rows)
        if h2 is not None:
            items = _ch17_sheet2_items(rows, h2)
            if items:
                groups.append({"header": _ch17_default_header(), "items": items})
    return groups


def ch17_sheet_totals(book) -> List[Dict]:
    """只稽核「報關費明細」(全部品項共用 INVOICE NO = N/A，可以整張工作表
    一起查)；「產地證」每列發票號碼都不同，不勉強稽核。"""
    entries = []
    for name, rows in book.sheets:
        if not rows:
            continue
        h1 = _ch17_find_header1(rows)
        if h1 is None:
            continue
        total = _ch17_sheet1_total(rows, h1)
        if total:
            entries.append({"invoice_no": "N/A", "sheet": name, "total": round(total, 2)})
    return entries


register_supplier(
    "CH17", _CH17_SUPPLIER,
    detect_ch17, None,
    sheet_parse=parse_ch17_sheets, sheet_totals=ch17_sheet_totals,
)


# ============================================================
# CH18-福州迅輝：福州迅辉储运有限公司 (RMB)
# 只有 PDF 电子发票 (增值税专用发票)，欄位對應同 CH10，但：
# 1. 單位可能是「柜」(CH10 原本的單位清單沒有)。
# 2. 裝卸費發票「规格型号」欄多一個櫃號，要抓進 Container no.。
# 3. 運輸費發票「运输工具牌号」可能印出不只一個車牌 (用空白分開)，
#    不能直接假設只有 1 個車牌 (運輸工具種類／起運地／到達地／貨物名稱
#    這 4 欄位置固定在最前跟最後，車牌欄夾在中間，有幾個算幾個)。
# 跟 CH10 共用買方/賣方/發票號碼/開票日期/價稅合計 regex，只有品項列的
# regex 跟運輸段落另外寫 (CH10 原本的品項 regex 沒有規格型號欄，车牌段落
# 原本假設固定 5 欄，硬改會影響 CH10 自己的樣本，所以不共用)。
# ============================================================

_CH18_SUPPLIER = "福州迅辉储运有限公司"

_CH18_ITEM_RE = re.compile(
    r"^(?P<desc>.+?)(?:\s+(?P<container>[A-Z]{4}\d{7}))?\s+(?P<unit>月|次|票|批|件|年|台|吨|艘|箱|柜)\s+"
    r"[\d.]+(?:\s+[\d.]+)?\s+(?P<amount>[\d.]+)\s+(?P<rate>免税|\d+(?:\.\d+)?%)\s+(?P<vat>\*+|[\d.]+)$")


def detect_ch18(text: str) -> bool:
    return _CH18_SUPPLIER in text


def _ch18_default_header(consignee: str = "N/A") -> Dict:
    return {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": _CH18_SUPPLIER,
        "consignee": consignee, "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "port_of_discharge": "N/A",
        "volume": "N/A", "vessel": "N/A", "container_no": "N/A", "shipper": "N/A",
    }


def _ch18_items(text: str) -> List[Dict]:
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    items: List[Dict] = []
    in_items = False
    for line in lines:
        if "项目名称" in line and "金" in line and "额" in line:
            in_items = True
            continue
        if in_items and line.startswith("合"):
            in_items = False
            continue
        if not in_items:
            continue
        m = _CH18_ITEM_RE.match(line)
        if m:
            vat_raw = m.group("vat")
            vat_val = None if vat_raw.startswith("*") else round(float(vat_raw), 2)
            item = {
                "description": _ch10_norm(m.group("desc")),
                "amount": round(float(m.group("amount")), 2),
                "vat": vat_val,
            }
            if m.group("container"):
                item["container_no"] = m.group("container")
            items.append(item)
        elif items:
            items[-1]["description"] += line
    return items


def _ch18_transport_fields(text: str):
    """「运输工具种类｜运输工具牌号｜起运地｜到达地｜运输货物名称」這一段：
    車牌可能不只 1 個 (空白分開)，前後 4 個欄位固定在頭尾，中間都算車牌。"""
    idx = text.find("运输工具种类")
    if idx == -1:
        return None, None, None
    for line in text[idx:].splitlines()[1:3]:
        tokens = line.split()
        if len(tokens) >= 5:
            vessel = " ".join(tokens[1:-3])
            pol, pod = tokens[-3], tokens[-2]
            return vessel, pol, pod
    return None, None, None


def parse_ch18(text: str) -> Dict:
    consignee = None
    m = _CH10_PDF_BUYER_SELLER_RE.search(text)
    if m:
        consignee = _ch10_norm(m.group("buyer"))
    header = _ch18_default_header(consignee or "N/A")
    m = _CH10_PDF_INVNO_RE.search(text)
    header["invoice_no"] = m.group(1) if m else "N/A"
    m = _CH10_PDF_DATE_RE.search(text)
    header["invoice_date"] = datetime(int(m.group(1)), int(m.group(2)), int(m.group(3))) if m else "N/A"
    vessel, pol, pod = _ch18_transport_fields(text)
    if vessel:
        header["vessel"] = vessel
    if pol:
        header["port_of_loading"] = pol
    if pod:
        header["port_of_discharge"] = pod
    return {"header": header, "items": _ch18_items(text)}


def _ch18_pdf_grand_total(text: str) -> Optional[float]:
    m = _CH10_PDF_GRAND_RE.search(text)
    return _ch25_num(m.group(1)) if m else None


register_supplier(
    "CH18", _CH18_SUPPLIER,
    detect_ch18, parse_ch18,
    extract_grand_total=_ch18_pdf_grand_total,
)


# ============================================================
# CH19-東莞聯康：东莞市联康物流有限公司 (RMB)
# 4 種版型，各自獨立工作表結構 (只讀可見工作表)：
#   格式 A (上高裕盛 請款明細／對賬單，新/舊版共用同一組函式)：
#     - 收貨明細表：每車只有第 1 列有費用欄 (新版「费用RMB」；舊版「稅前」
#       ＋「含稅價」算 VAT)，用「車辆安排／車輛安排」欄判斷觸發列。
#     - 物流園明細／报关费（原表）：序号＋出口方表頭，每個費用欄 1 列。
#     - 快遞費：每列 1 筆，稅金同列。
#   格式 B (安福 成品鞋出口運輸費對賬單 內銷／外銷)：日期＋始發地表頭，
#     每個費用欄 1 列，頁尾「稅金合計」另列 1 列 VAT。
#   格式 C (安福 代垫出口账单)：报关日期表頭，CONSIGNEE 取「客户名称：」。
#   格式 D (安福 材料進口運輸費對賬單)：日期＋單據編號表頭，頁尾「稅金合計」
#     另列 1 列 VAT；每組費用都用 _vt_sheet 標記，稽核按工作表各自獨立算
#     (同一張工作表共用 INVOICE NO = N/A，不會跟别的工作表互相覆蓋，見
#     CH17 報關費明細同樣的做法)。
# ============================================================

_CH19_SUPPLIER = "东莞市联康物流有限公司"


def detect_ch19(text: str) -> bool:
    # 公司全名在不同格式裡簡繁、「市」字都不一致 (「東莞聯康物流」「东莞市联
    # 康物流」…)，用「联康物流／聯康物流」這段共同字串判斷即可。
    return "联康物流" in text or "聯康物流" in text


def _ch19_default_header(consignee: str = "N/A") -> Dict:
    return {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": _CH19_SUPPLIER,
        "consignee": consignee, "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "port_of_discharge": "N/A",
        "volume": "N/A", "vessel": "N/A", "container_no": "N/A", "shipper": "N/A",
    }


def _ch19_fmt_num(value) -> str:
    value = round(float(value), 2)
    return str(int(value)) if value == int(value) else str(value)


def _ch19_is_date_cell(value) -> bool:
    """判斷儲存格是不是日期：真正的日期物件、日期序列號 (number format 沒
    套用到日期時，calamine 讀出來是 float，不是 datetime)，或手動輸入的
    「M月D日」文字 (少數列漏用日期格式，例如「12月23日」「2月12」，整列會
    被誤判成表尾/說明列整筆漏抓，2027-01-02 使用者回報 CH19 低信心)。用來
    跳過表尾／說明列 (例如「合计」「总计：」這些才是真的不是日期)。"""
    if value in (None, ""):
        return False
    if isinstance(value, str):
        return bool(_CH19_TEXT_DATE_RE.match(value.strip()))
    return True


_CH19_TEXT_DATE_RE = re.compile(r"^(\d{1,2})月(\d{1,2})日?$")


def _ch19_text_date_to_str(text: str, rows: List[list], r: int, col_idx: Optional[int]) -> Optional[str]:
    """「M月D日」文字日期沒有年份：用同一欄上下最近一列的真正日期物件
    借用年份 (原始資料逐列遞增填寫，緊鄰列的年份可靠)。"""
    m = _CH19_TEXT_DATE_RE.match(text.strip())
    if not m or col_idx is None:
        return None
    month, day = int(m.group(1)), int(m.group(2))
    year = None
    for rr in list(range(r - 1, -1, -1)) + list(range(r + 1, len(rows))):
        v = _ch26_cell(rows[rr], col_idx)
        if hasattr(v, "year") and hasattr(v, "month") and hasattr(v, "day"):
            year = v.year
            break
    if year is None:
        return None
    return _format_date_en(day, month, year)


# ---- 格式 A 子表 1：收貨明細表 (每車 1 列運費；新版/舊版共用) ----------

_CH19A1_VEHICLE_LABELS = ("车辆安排", "車輛安排")
_CH19A1_PICKUP_LABELS = ("收货日期", "收貨日期")
_CH19A1_ETA_LABELS = ("预计发车日期", "預計發車日期")
_CH19A1_WEIGHT_LABELS = ("当日下厂总重量", "當日下廠總重量")
_CH19A1_AMOUNT_LABELS = ("费用RMB", "稅前")
_CH19A1_GROSS_LABELS = ("含稅價",)
_CH19A1_PLATE_LABELS = ("车牌号", "車牌號", "车牌號")


def _ch19a1_find_header(rows: List[list]) -> Optional[int]:
    """用「車辆安排／車輛安排」欄判斷 (新版/舊版欄位數量不同，不能用固定
    欄位索引；這個欄名兩版都有且唯一)。"""
    for i, row in enumerate(rows[:5]):
        for cell in row or []:
            if isinstance(cell, str) and cell.replace("\n", "").strip() in _CH19A1_VEHICLE_LABELS:
                return i
    return None


def _ch19a1_header_map(header_row: list) -> Dict[str, int]:
    col: Dict[str, int] = {}
    for j, cell in enumerate(header_row):
        if not isinstance(cell, str):
            continue
        label = cell.replace("\n", "").strip()
        if label in _CH19A1_VEHICLE_LABELS and "vehicle" not in col:
            col["vehicle"] = j
        elif label in _CH19A1_PICKUP_LABELS and "pickup" not in col:
            col["pickup"] = j
        elif label in _CH19A1_ETA_LABELS and "eta" not in col:
            col["eta"] = j
        elif label in _CH19A1_WEIGHT_LABELS and "weight" not in col:
            col["weight"] = j
        elif label in _CH19A1_AMOUNT_LABELS and "amount" not in col:
            col["amount"] = j
        elif label in _CH19A1_GROSS_LABELS and "gross" not in col:
            col["gross"] = j
        elif label in _CH19A1_PLATE_LABELS and "plate" not in col:
            col["plate"] = j
    return col


def _ch19a1_items(rows: List[list], h_idx: int, sheet_name: str) -> List[Dict]:
    col = _ch19a1_header_map(rows[h_idx])
    items: List[Dict] = []
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if not row:
            continue
        vehicle = _ch26_cell(row, col.get("vehicle"))
        if vehicle in (None, ""):
            continue  # 同一車的續列／表尾合計列：車輛安排是空的
        amount = _ch25_num(_ch26_cell(row, col.get("amount")))
        if not amount:
            continue
        eta = _ch26_cell(row, col.get("eta"))
        pickup = _ch26_cell(row, col.get("pickup"))
        onboard = _ch26_date_to_str(eta) or _ch26_date_to_str(pickup) or "N/A"
        weight = _ch26_cell(row, col.get("weight"))
        # 少數合併車次的列，「當日下廠總重量」欄本身就是文字備註 (例如
        # 「重量計費：8535.45KG 方：5.61」)，不是乾淨的數字：照抄原文，不要
        # 硬轉數字 (會整份 ValueError 崩潰)，也不要加 "KGS" 單位 (2027-01-01)
        if isinstance(weight, (int, float)):
            volume = f"{_ch19_fmt_num(weight)} KGS"
        elif weight not in (None, ""):
            volume = str(weight).strip()
        else:
            volume = "N/A"
        plate = _ch26_cell(row, col.get("plate"))
        vat = None
        if "gross" in col:
            gross = _ch25_num(_ch26_cell(row, col["gross"]))
            if gross is not None:
                vat = round(gross - amount, 2)
        items.append({
            "description": f"运费（{str(vehicle).strip()}）", "amount": round(amount, 2), "vat": vat,
            "onboard_date": onboard, "volume": volume,
            "vessel": str(plate).strip() if plate not in (None, "") else "N/A",
            "_vt_sheet": sheet_name,
        })
    return items


def _ch19a1_total(rows: List[list], h_idx: int, col: Dict[str, int]) -> Optional[float]:
    if "gross" in col:
        return None  # 舊版表尾沒有運費合計 (NO TOTAL)，不勉強稽核
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if not row:
            continue
        vehicle = _ch26_cell(row, col.get("vehicle"))
        if vehicle not in (None, ""):
            continue
        total = _ch25_num(_ch26_cell(row, col.get("amount")))
        if total:
            return total
    return None


# ---- 格式 A 子表 2：物流園明細／报关费（原表） ------------------------

_CH19A2_NONFEE = {
    "序号", "需求单号", "日期", "单号", "出口方", "车牌",
    "进口报关单", "廠別", "到廠日期", "到廠", "件数", "重量", "备注", "備注",
    "申报单位", "税点",
}


def _ch19a2_find_header(rows: List[list]) -> Optional[int]:
    for i, row in enumerate(rows[:5]):
        c0 = _ch26_cell(row, 0)
        if isinstance(c0, str) and c0.strip() == "序号" and any(
                isinstance(c, str) and c.strip() == "出口方" for c in row):
            return i
    return None


def _ch19a2_header_map(header_row: list) -> Tuple[Dict[str, int], List[Tuple[int, str]]]:
    col: Dict[str, int] = {}
    fees: List[Tuple[int, str]] = []
    for j, cell in enumerate(header_row):
        if not isinstance(cell, str):
            continue
        label = cell.replace("\n", "").strip()
        if not label:
            continue
        if label == "需求单号":
            col["order_no"] = j
        elif label == "日期":
            col["date"] = j
        elif label == "车牌":
            col["vehicle"] = j
        elif label == "合计":
            col["total"] = j
        elif label == "件数":
            col["qty"] = j
        elif label == "重量":
            col["weight"] = j
        elif label == "关联进口方":
            # 這才是真正的集團公司名稱 (CONSIGNEE)：每一列各自的進口方
            # 可能不同 (同一張表混着上高裕盛/宜春裕盛/阳新宝加…好幾家)，
            # 要逐列填，不能放在抬頭共用一個值 (2027-01-01 使用者回報
            # CH19 低信心；「出口方」欄才是原物料供應商，不是集團公司)
            col["consignee"] = j
        elif label in _CH19A2_NONFEE:
            continue
        else:
            fees.append((j, label))
    return col, fees


def _ch19a2_items(rows: List[list], h_idx: int, col: Dict[str, int],
                   fees: List[Tuple[int, str]], sheet_name: str) -> List[Dict]:
    """用「序号」(固定在 col0) 判斷是不是資料列：表尾合計列序号是空的。
    「日期」欄偶爾會因為合併儲存格留白 (同一个需求单号底下的續列)：這種
    續列的「车牌」也是跟著日期一起合併留白，所以日期留白時「日期」「车牌」
    兩個一起沿用上一個有日期的列 (carry-forward)；車牌自己單獨留白 (日期
    還在) 是真的沒有車牌資料，不沿用，維持 N/A。"""
    items: List[Dict] = []
    last_date, last_vehicle = None, None
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if not row or _ch26_cell(row, 0) is None:
            continue  # 表尾合計列／空列：序号是空的
        date_val = _ch26_cell(row, col.get("date"))
        vehicle = _ch26_cell(row, col.get("vehicle"))
        if date_val is not None:
            last_date, last_vehicle = date_val, vehicle
        order_no = _ch26_cell(row, col.get("order_no"))
        qty, weight = _ch26_cell(row, col.get("qty")), _ch26_cell(row, col.get("weight"))
        volume = "N/A"
        if qty not in (None, "") and weight not in (None, ""):
            # 新版 (有「需求单号」) 重量去掉多餘的 .0；舊版 (無「需求单号」)
            # 照 ANSWER 原樣保留 .0 (例如「1794.0 KGS」)，不要清乾淨。
            weight_str = _ch19_fmt_num(weight) if "order_no" in col else str(round(float(weight), 2))
            volume = f"{_ch19_fmt_num(qty)} 件 / {weight_str} KGS"
        common = {
            "order_no": _ch19_fmt_num(order_no) if isinstance(order_no, float) else (
                str(order_no).strip() if order_no not in (None, "") else "N/A"),
            "onboard_date": _ch26_date_to_str(last_date) or "N/A",
            "vessel": str(last_vehicle).strip() if last_vehicle not in (None, "") else "N/A",
            "volume": volume, "_vt_sheet": sheet_name,
        }
        consignee = _ch26_cell(row, col.get("consignee"))
        if consignee not in (None, ""):
            common["consignee"] = str(consignee).strip()
        for idx, label in fees:
            amount = _ch25_num(_ch26_cell(row, idx))
            if amount:
                items.append({"description": label, "amount": round(amount, 2), "vat": None, **common})
    return items


def _ch19a2_total(rows: List[list], h_idx: int, col: Dict[str, int],
                   fees: List[Tuple[int, str]]) -> Optional[float]:
    total_idx = col.get("total")
    if total_idx is not None:
        for r in range(h_idx + 1, len(rows)):
            row = rows[r]
            if not row:
                continue
            if _ch26_cell(row, 0) is not None:
                continue  # 還是資料列 (序号不是空的)
            total = _ch25_num(_ch26_cell(row, total_idx))
            if total:
                return total
        return None
    # 部分版型沒有獨立的「合计」欄 (只有各費用欄自己的金額)：表尾仍有一列
    # 逐欄加總 (序号留空，跟判斷資料列同一套規則)，把這列的各費用欄加起來
    # 就是帳單自己的小計，不勉強套用「合计」欄位名稱 (2027-01-01 使用者
    # 回報 CH19 低信心：這種版型本來就沒有總額可以稽核，一律判「低」)
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if not row or _ch26_cell(row, 0) is not None:
            continue
        total, found = 0.0, False
        for idx, _label in fees:
            v = _ch25_num(_ch26_cell(row, idx))
            if v:
                total += v
                found = True
        if found:
            return round(total, 2)
    return None


# ---- 格式 A 子表 3：快遞費 ---------------------------------------------

def _ch19_kuaidi_find_header(rows: List[list]) -> Optional[int]:
    for i, row in enumerate(rows[:5]):
        c0 = _ch26_cell(row, 0)
        if isinstance(c0, str) and c0.strip() == "快递日期":
            return i
    return None


def _ch19_kuaidi_items(rows: List[list], h_idx: int, sheet_name: str) -> List[Dict]:
    items: List[Dict] = []
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if not row:
            continue
        date_val = _ch26_cell(row, 0)
        if not _ch19_is_date_cell(date_val):
            continue  # 表尾「合计」列：快递日期不是日期
        bl_no, box, weight = _ch26_cell(row, 1), _ch26_cell(row, 4), _ch26_cell(row, 5)
        amount, vat = _ch25_num(_ch26_cell(row, 6)), _ch25_num(_ch26_cell(row, 7))
        if not amount:
            continue
        volume = "N/A"
        if box not in (None, "") and weight not in (None, ""):
            volume = f"{_ch19_fmt_num(box)} 件 / {_ch19_fmt_num(weight)} KGS"
        items.append({
            "description": "快递费 (未税)", "amount": round(amount, 2),
            "vat": round(vat, 2) if vat is not None else None,
            "bl_no": str(bl_no).strip() if bl_no not in (None, "") else "N/A",
            "onboard_date": _ch26_date_to_str(date_val) or "N/A",
            "volume": volume, "_vt_sheet": sheet_name,
        })
    return items


def _ch19_kuaidi_total(rows: List[list], h_idx: int) -> Optional[float]:
    # col6 = 「快递费(未税)」合計 (跟費用明細加總比對)；col8 =「请款金额」
    # 是含稅總額，會比費用加總多出 VAT 差額 (2027-01-01 使用者回報
    # CH19 低信心)
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if row and isinstance(_ch26_cell(row, 0), str) and _ch26_cell(row, 0).strip() in ("合计", "合計"):
            return _ch25_num(_ch26_cell(row, 6))
    return None


# ---- 格式 B：安福 成品鞋出口運輸費對賬單 (內銷／外銷) ------------------

_CH19B_NONFEE = {"日期", "始發地", "目的地", "名稱", "箱數", "雙數",
                  "平均每雙運費", "備注", "備注2", "備註"}


def _ch19b_find_header(rows: List[list]) -> Optional[int]:
    for i, row in enumerate(rows[:5]):
        c0, c1 = _ch26_cell(row, 0), _ch26_cell(row, 1)
        if isinstance(c0, str) and c0.strip() == "日期" and isinstance(c1, str) and c1.strip() == "始發地":
            return i
    return None


def _ch19b_header_map(header_row: list) -> Tuple[Dict[str, int], List[Tuple[int, str]]]:
    col: Dict[str, int] = {}
    fees: List[Tuple[int, str]] = []
    for j, cell in enumerate(header_row):
        if not isinstance(cell, str):
            continue
        label = cell.replace("\n", "").strip()
        if not label:
            continue
        if label in ("日期", "始發地", "目的地", "名稱", "箱數", "雙數", "柜型"):
            col[label] = j
        elif label.startswith("總金額"):
            # 「總金額（不含稅）」本身是「這一列所有費用欄加總」算出來的
            # 欄位，不能再當一筆費用重複列 (會跟底下的費用欄雙重計算)；
            # 但要記住欄位索引，表尾「合計」列在這欄的值才是真正的未稅
            # 小計 (2027-01-01 使用者回報 CH19 低信心：舊版用 fees[0] 的
            # 欄位去讀表尾，只抓到第一個費用欄自己的小計，不是總額)
            col["總金額"] = j
            continue
        elif label in _CH19B_NONFEE:
            continue
        else:
            fees.append((j, label))
    return col, fees


def _ch19b_items(rows: List[list], h_idx: int, col: Dict[str, int],
                  fees: List[Tuple[int, str]], sheet_name: str) -> List[Dict]:
    items: List[Dict] = []
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if not row:
            continue
        date_val = _ch26_cell(row, col.get("日期"))
        if not _ch19_is_date_cell(date_val):
            continue  # 表尾合計／稅金合計／空列：日期不是日期物件
        parts = [_ch26_cell(row, col.get(k)) for k in ("始發地", "目的地", "名稱", "柜型")]
        desc_tail = " ".join(str(p).strip() for p in parts if p not in (None, ""))
        onboard = _ch26_date_to_str(date_val)
        if onboard is None and isinstance(date_val, str):
            onboard = _ch19_text_date_to_str(date_val, rows, r, col.get("日期"))
        onboard = onboard or "N/A"
        box, pairs = _ch26_cell(row, col.get("箱數")), _ch26_cell(row, col.get("雙數"))
        volume = "N/A"
        if box not in (None, "") and pairs not in (None, ""):
            volume = f"{_ch19_fmt_num(box)} 件 / {_ch19_fmt_num(pairs)} 雙"
        for idx, label in fees:
            amount = _ch25_num(_ch26_cell(row, idx))
            if amount:
                items.append({
                    "description": f"{label}（{desc_tail}）", "amount": round(amount, 2), "vat": None,
                    "onboard_date": onboard, "volume": volume, "_vt_sheet": sheet_name,
                })
    if fees:
        vat = _ch19b_footer_vat(rows, h_idx, fees[0][0])
        if vat:
            items.append({"description": "税额（合计）", "amount": "N/A", "vat": round(vat, 2),
                           "_vt_sheet": sheet_name})
    return items


def _ch19b_footer_vat(rows: List[list], h_idx: int, value_col: int) -> Optional[float]:
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        c0 = _ch26_cell(row, 0)
        if isinstance(c0, str) and c0.strip().startswith(("稅金合計", "税金合计")):
            return _ch25_num(_ch26_cell(row, value_col))
    return None


def _ch19b_footer_total(rows: List[list], h_idx: int, value_col: int) -> Optional[float]:
    # 用「合計」列 (未稅小計)，不要用「請款總金額」(含稅，會比費用加總
    # 多出 VAT 差額，2027-01-01 使用者回報 CH19 低信心)
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        c0 = _ch26_cell(row, 0)
        if isinstance(c0, str) and c0.strip().startswith(("合計", "合计")):
            return _ch25_num(_ch26_cell(row, value_col))
    return None


# ---- 格式 C：安福 代垫出口账单 -----------------------------------------

_CH19C_CONSIGNEE_RE = re.compile(r"客户名称\s*[：:]\s*(.+)")


def _ch19c_find_header(rows: List[list]) -> Optional[int]:
    for i, row in enumerate(rows[:5]):
        c0 = _ch26_cell(row, 0)
        # 要有「操作费」欄才是這個舊版版型；新版只有一欄金額，見
        # _ch19c2_find_header (2027-01-02 使用者回報 CH19 低信心：新版被這裡
        # 誤判成舊版，欄位對不上)
        if (isinstance(c0, str) and c0.strip() == "报关日期"
                and any(isinstance(c, str) and c.strip() == "操作费" for c in (row or []))):
            return i
    return None


def _ch19c_consignee(rows: List[list]) -> str:
    for row in rows[:6]:
        for cell in row or []:
            if isinstance(cell, str):
                m = _CH19C_CONSIGNEE_RE.search(cell)
                if m:
                    return m.group(1).strip()
    return "N/A"


_CH19C_FEE_COLS = ((6, "操作费"), (7, "入仓费"), (8, "其他费用"))


def _ch19c_items(rows: List[list], h_idx: int, consignee: str, sheet_name: str) -> List[Dict]:
    items: List[Dict] = []
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if not row:
            continue
        date_val = _ch26_cell(row, 0)
        if not _ch19_is_date_cell(date_val):
            continue  # 表尾「总计：」列／銀行資訊列：报关日期不是日期物件
        warehouse, plate = _ch26_cell(row, 1), _ch26_cell(row, 2)
        asn, customs_no = _ch26_cell(row, 3), _ch26_cell(row, 4)
        order_no = "N/A"
        if customs_no not in (None, "") and asn not in (None, ""):
            order_no = f"{str(customs_no).strip()} / {str(asn).strip()}"
        common = {
            "consignee": consignee,
            "order_no": order_no,
            "onboard_date": _ch26_date_to_str(date_val) or "N/A",
            "vessel": str(plate).strip() if plate not in (None, "") else "N/A",
            "_vt_sheet": sheet_name,
        }
        warehouse_text = str(warehouse).strip() if warehouse not in (None, "") else ""
        for idx, label in _CH19C_FEE_COLS:
            amount = _ch25_num(_ch26_cell(row, idx))
            if amount:
                items.append({"description": f"{label}（{warehouse_text}）",
                               "amount": round(amount, 2), "vat": None, **common})
    return items


def _ch19c_total(rows: List[list], h_idx: int) -> Optional[float]:
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        c0 = _ch26_cell(row, 0)
        if isinstance(c0, str) and "总计" in c0:
            return _ch25_num(_ch26_cell(row, 9))
    return None


# ---- 格式 C 新版：安福 代垫出口账单 (只有一欄金額，費用種類寫在「备注」
# 欄，沒有「操作费/入仓费/其他费用」三欄，表尾「合计：」欄位位置不固定，
# 曾在第 1 欄，也曾在「报关单号」欄，要整列掃描才找得到；2027-01-02 使用者
# 回報 CH19 低信心，原本被舊版 _ch19c_find_header 誤判成格式 C 舊版，欄位
# 對不上導致 Description 錯誤、金額稽核抓不到總額) --------------------------

def _ch19c2_find_header(rows: List[list]) -> Optional[int]:
    for i, row in enumerate(rows[:6]):
        c0 = _ch26_cell(row, 0)
        if (isinstance(c0, str) and c0.strip() == "报关日期"
                and not any(isinstance(c, str) and c.strip() == "操作费" for c in (row or []))):
            return i
    return None


def _ch19c2_header_map(header_row: list) -> Dict[str, int]:
    col: Dict[str, int] = {}
    for j, cell in enumerate(header_row):
        if not isinstance(cell, str):
            continue
        label = cell.strip()
        if label == "报关日期":
            col["date"] = j
        elif label == "入仓仓库":
            col["warehouse"] = j
        elif label == "车牌号":
            col["plate"] = j
        elif label == "报关单号":
            col["order_no"] = j
        elif label.startswith("金额"):
            col["amount"] = j
        elif label == "备注":
            col["remark"] = j
    return col


def _ch19c2_items(rows: List[list], h_idx: int, consignee: str, col: Dict[str, int],
                   sheet_name: str) -> List[Dict]:
    items: List[Dict] = []
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if not row:
            continue
        if any(isinstance(c, str) and "合计" in c for c in row):
            break  # 表尾合計列之後是落款/銀行資訊，不用再往下找
        amount = _ch25_num(_ch26_cell(row, col.get("amount")))
        if not amount:
            continue  # 同一票多筆報關單號續列，沒有各自金額的列才是真的沒資料
        # 用「有沒有金額」判斷資料列，不是「有沒有報關單號」：少數整筆費用
        # (例如「空运港杂费」) 沒有對應單一報關單號，報關單號欄是空的，但
        # 金額是真的要算進去 (2027-01-02 使用者回報 CH19 低信心：原本要求
        # 報關單號才算資料列，漏掉這種整筆費用)
        order_no = _ch26_cell(row, col.get("order_no"))
        remark = _ch26_cell(row, col.get("remark"))
        label = str(remark).strip() if remark not in (None, "") else "代垫费用"
        warehouse = _ch26_cell(row, col.get("warehouse"))
        plate = _ch26_cell(row, col.get("plate"))
        date_val = _ch26_cell(row, col.get("date"))
        desc_tail = " ".join(str(p).strip() for p in (warehouse, plate) if p not in (None, ""))
        items.append({
            "description": f"{label}（{desc_tail}）" if desc_tail else label,
            "amount": round(amount, 2), "vat": None,
            "consignee": consignee,
            "order_no": str(order_no).strip() if order_no not in (None, "") else "N/A",
            "onboard_date": _ch26_date_to_str(date_val) or "N/A",
            "_vt_sheet": sheet_name,
        })
    return items


def _ch19c2_total(rows: List[list], h_idx: int, amount_idx: Optional[int]) -> Optional[float]:
    if amount_idx is None:
        return None
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if row and any(isinstance(c, str) and "合计" in c for c in row):
            return _ch25_num(_ch26_cell(row, amount_idx))
    return None


# ---- 格式 D：安福 材料進口運輸費對賬單 ---------------------------------

_CH19D_NONFEE = {"日期", "單據編號", "始發地", "目的地", "名稱", "備註", "20YZ"}
# 「扣款」欄是從運費裡扣減的折讓，不是另一筆費用：欄位值要轉負數相減，
# 不能當成正的費用欄重複加總一次 (運費本身已經是扣款前的全額，2027-01-02
# 使用者回報 CH19 低信心：沒轉負號，總金額被多算 2 倍扣款金額)
_CH19D_DEDUCT_LABELS = ("扣款", "扣除", "扣减", "扣減")


def _ch19d_find_header(rows: List[list]) -> Optional[int]:
    for i, row in enumerate(rows[:5]):
        c0, c1 = _ch26_cell(row, 0), _ch26_cell(row, 1)
        if isinstance(c0, str) and c0.strip() == "日期" and isinstance(c1, str) and c1.strip() == "單據編號":
            return i
    return None


def _ch19d_header_map(header_row: list) -> Tuple[Dict[str, int], List[Tuple[int, str]]]:
    col: Dict[str, int] = {}
    fees: List[Tuple[int, str]] = []
    for j, cell in enumerate(header_row):
        if not isinstance(cell, str):
            continue
        label = cell.strip()
        if not label:
            continue
        if label in ("日期", "單據編號", "始發地", "目的地", "名稱"):
            col[label] = j
        elif label.startswith("總金額"):
            col["總金額"] = j
        elif label in _CH19D_NONFEE:
            continue
        else:
            fees.append((j, label))
    return col, fees


def _ch19d_items(rows: List[list], h_idx: int, col: Dict[str, int],
                  fees: List[Tuple[int, str]], sheet_name: str) -> List[Dict]:
    items: List[Dict] = []
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        if not row:
            continue
        c0 = _ch26_cell(row, 0)
        if isinstance(c0, str) and c0.strip().startswith(("合計", "合计")):
            break  # 合計列之後是下期預覽/草稿列 (單據編號可能還留著)，不算
                   # 進這期帳單 (2027-01-02 使用者回報 CH19 低信心)
        order_no = _ch26_cell(row, col.get("單據編號"))
        if order_no in (None, ""):
            continue  # 表尾合計／頁尾計算區：單據編號是空的
        date_val = _ch26_cell(row, col.get("日期"))
        parts = [_ch26_cell(row, col.get(k)) for k in ("始發地", "目的地", "名稱")]
        desc_tail = " ".join(str(p).strip() for p in parts if p not in (None, ""))
        common = {
            "order_no": str(order_no).strip(),
            "onboard_date": _ch26_date_to_str(date_val) or "N/A",
            "_vt_sheet": sheet_name,
        }
        for idx, label in fees:
            amount = _ch25_num(_ch26_cell(row, idx))
            if amount:
                if label in _CH19D_DEDUCT_LABELS:
                    amount = -amount
                items.append({"description": f"{label}（{desc_tail}）", "amount": round(amount, 2),
                               "vat": None, **common})
    if fees:
        vat = _ch19d_footer_value(rows, h_idx, col.get("總金額"), ("稅金合計", "税金合计"))
        if vat:
            items.append({"description": "税额（合计）", "amount": "N/A", "vat": round(vat, 2),
                           "_vt_sheet": sheet_name})
    return items


def _ch19d_footer_value(rows: List[list], h_idx: int, value_col: Optional[int],
                         prefixes: Tuple[str, ...]) -> Optional[float]:
    if value_col is None:
        return None
    for r in range(h_idx + 1, len(rows)):
        row = rows[r]
        c0 = _ch26_cell(row, 0)
        if isinstance(c0, str) and c0.strip().startswith(prefixes):
            return _ch25_num(_ch26_cell(row, value_col))
    return None


# ---- 統一分流 ------------------------------------------------------------

def parse_ch19_sheets(book) -> List[Dict]:
    groups: List[Dict] = []
    for name, rows in book.sheets:
        if not rows:
            continue
        h = _ch19a1_find_header(rows)
        if h is not None:
            items = _ch19a1_items(rows, h, name)
            if items:
                groups.append({"header": _ch19_default_header("上高裕盛工业有限公司"), "items": items})
            continue
        h = _ch19a2_find_header(rows)
        if h is not None:
            col, fees = _ch19a2_header_map(rows[h])
            items = _ch19a2_items(rows, h, col, fees, name)
            if items:
                groups.append({"header": _ch19_default_header("N/A"), "items": items})
            continue
        h = _ch19_kuaidi_find_header(rows)
        if h is not None:
            items = _ch19_kuaidi_items(rows, h, name)
            if items:
                groups.append({"header": _ch19_default_header("N/A"), "items": items})
            continue
        h = _ch19c_find_header(rows)
        if h is not None:
            consignee = _ch19c_consignee(rows)
            items = _ch19c_items(rows, h, consignee, name)
            if items:
                groups.append({"header": _ch19_default_header(consignee), "items": items})
            continue
        h = _ch19c2_find_header(rows)
        if h is not None:
            consignee = _ch19c_consignee(rows)
            col = _ch19c2_header_map(rows[h])
            items = _ch19c2_items(rows, h, consignee, col, name)
            if items:
                groups.append({"header": _ch19_default_header(consignee), "items": items})
            continue
        h = _ch19d_find_header(rows)
        if h is not None:
            col, fees = _ch19d_header_map(rows[h])
            items = _ch19d_items(rows, h, col, fees, name)
            if items:
                groups.append({"header": _ch19_default_header("N/A"), "items": items})
            continue
        h = _ch19b_find_header(rows)
        if h is not None:
            col, fees = _ch19b_header_map(rows[h])
            items = _ch19b_items(rows, h, col, fees, name)
            if items:
                groups.append({"header": _ch19_default_header("N/A"), "items": items})
            continue
    return groups


def ch19_sheet_totals(book) -> List[Dict]:
    entries: List[Dict] = []
    for name, rows in book.sheets:
        if not rows:
            continue
        h = _ch19a1_find_header(rows)
        if h is not None:
            col = _ch19a1_header_map(rows[h])
            total = _ch19a1_total(rows, h, col)
            if total:
                entries.append({"invoice_no": "N/A", "sheet": name, "total": round(total, 2)})
            continue
        h = _ch19a2_find_header(rows)
        if h is not None:
            col, fees = _ch19a2_header_map(rows[h])
            total = _ch19a2_total(rows, h, col, fees)
            if total:
                entries.append({"invoice_no": "N/A", "sheet": name, "total": round(total, 2)})
            continue
        h = _ch19_kuaidi_find_header(rows)
        if h is not None:
            total = _ch19_kuaidi_total(rows, h)
            if total:
                entries.append({"invoice_no": "N/A", "sheet": name, "total": round(total, 2)})
            continue
        h = _ch19c_find_header(rows)
        if h is not None:
            total = _ch19c_total(rows, h)
            if total:
                entries.append({"invoice_no": "N/A", "sheet": name, "total": round(total, 2)})
            continue
        h = _ch19c2_find_header(rows)
        if h is not None:
            col = _ch19c2_header_map(rows[h])
            total = _ch19c2_total(rows, h, col.get("amount"))
            if total:
                entries.append({"invoice_no": "N/A", "sheet": name, "total": round(total, 2)})
            continue
        h = _ch19d_find_header(rows)
        if h is not None:
            col, _fees = _ch19d_header_map(rows[h])
            # 用「合計」列 (未稅小計)，不要用「請款總金額」(含稅，會比費用
            # 加總多出 VAT 差額，2027-01-01 使用者回報 CH19 低信心)
            total = _ch19d_footer_value(rows, h, col.get("總金額"), ("合計", "合计"))
            if total:
                entries.append({"invoice_no": "N/A", "sheet": name, "total": round(total, 2)})
            continue
        h = _ch19b_find_header(rows)
        if h is not None:
            col, fees = _ch19b_header_map(rows[h])
            if fees and "總金額" in col:
                total = _ch19b_footer_total(rows, h, col["總金額"])
                if total:
                    entries.append({"invoice_no": "N/A", "sheet": name, "total": round(total, 2)})
            continue
    return entries


register_supplier(
    "CH19", _CH19_SUPPLIER,
    detect_ch19, None,
    sheet_parse=parse_ch19_sheets, sheet_totals=ch19_sheet_totals,
)


# ===========================================================================
# CH22 美集物流运输(中国)有限公司 (APL Logistics；上海／福州分公司) (RMB)。
# 格式 A (发票明细/账单，上海 SHAL…／福州 FOOL…)：帳單模板用大量重疊的
# 空白佔位字元當底線，實際文字疊圖在上面，預設 extract_text() 排序時會把
# 這些空白插進數字/英文中間 (例如「SHAL594801」變成「S HAL594801」)。
# 用 _ch22_pages() 先濾掉所有空白字元本身，剩下的字元間距正常，不會被
# 佔位空白干擾。
# 格式 B (dzfp_… 电子发票/普通发票)：共用規則同 CH10/CH16，但「發票號碼／
# 開票日期／購方／銷方」因為印章疊圖，跟標籤不同行 (標籤在上方、值被
# 推到印章附近)，不能用「標籤 : 值」同一行比對，改用全文找值本身。
# ---------------------------------------------------------------------------

_CH22_SUPPLIER = "美集物流运输(中国)有限公司"
# 公司名稱在付款單位/購方欄位同一行緊接著出現，沒有分界符號，用這段文字
# 當分界點切開 (上海/福州分公司字尾不同，不用寫死完整版本)。
_CH22_MARKER = "美集物流运输"


def _ch22_pages(pdf_path: str) -> List[str]:
    """濾掉所有空白字元 (object 本身是空白字元，不是字元間距算出來的
    word-gap)，避免帳單底線的佔位空白插進文字中間。"""
    import pdfplumber
    pages: List[str] = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in limited_pages(pdf):
            if not any(c["text"].strip() for c in page.chars):
                pages.append("")  # 掃描頁：退回預設擷取 (含 OCR)
                continue
            filtered = page.filter(
                lambda obj: not (obj.get("object_type") == "char" and obj.get("text") == " "))
            pages.append(filtered.extract_text() or "")
    return pages


def detect_ch22(text: str) -> bool:
    return _CH22_MARKER in text


def _ch22_default_header(consignee: str = "N/A") -> Dict:
    return {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": _CH22_SUPPLIER,
        "consignee": consignee, "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "port_of_discharge": "N/A",
        "volume": "N/A", "vessel": "N/A", "container_no": "N/A", "shipper": "N/A",
    }


def _ch22_split_consignee_supplier(text: str) -> Tuple[Optional[str], Optional[str]]:
    """付款單位 (格式 A) 或購方/銷方 (格式 B) 都跟供應商全名印在同一行、
    中間沒有分界符號，用公司名稱 (美集物流运输) 當分界點切開。格式 B 的
    標籤 (「买 名称：」「售 名称：」) 因為印章疊圖跟值不同行，直接在全文
    找這段文字，不用錨定標籤。"""
    idx = text.find(_CH22_MARKER)
    if idx == -1:
        return None, None
    line_start = text.rfind("\n", 0, idx) + 1
    line_end = text.find("\n", idx)
    line = text[line_start:line_end if line_end != -1 else len(text)]
    marker_pos = line.find(_CH22_MARKER)
    prefix = line[:marker_pos]
    m = re.search(r"[：:]\s*(.+)$", prefix)
    consignee = (m.group(1) if m else prefix).strip() or None
    supplier = line[marker_pos:].strip() or None
    return consignee, supplier


def _ch22_invoice_no(text: str) -> Optional[str]:
    m = re.search(r"账单号[：:]\s*(\S+)", text)
    if m:
        return m.group(1)
    # 格式 B 全電發票：發票號碼因為印章疊圖跟標籤不同行，取全文第一組
    # 18 碼以上的數字 (在「統一發票監製章」附近，比購/銷方統一社會信用
    # 代碼、銀行帳號都早出現)。
    m = re.search(r"\d{18,}", text)
    return m.group() if m else None


def _ch22_invoice_date(text: str) -> Optional[datetime]:
    m = re.search(r"发票日期[：:]\s*(\d{4})-(\d{1,2})-(\d{1,2})", text)
    if not m:
        m = re.search(r"(\d{4})年(\d{1,2})月(\d{1,2})日", text)
    return datetime(int(m.group(1)), int(m.group(2)), int(m.group(3))) if m else None


# ---------- 格式 A：发票明细 (账单) ----------
# 明細列：「訂艙編號 [關單號] 立方數 收費明細 金額 稅額 稅率 [備注]」；
# 關單號/備注選填；第 2 列起只有「收費明細 金額 稅額 稅率」(訂艙編號/
# 關單號/立方數只在第 1 列印出來，後面各列沿用同一組)。收費明細本身是
# 一個不含空白的詞 (中文複合詞)，用「金額/稅額/稅率 3 個 token 前面那
# 個 token」就是它，不用另外切字。
_CH22A_RATE_RE = re.compile(r"^\d+(?:\.\d+)?%$")
_CH22A_NUM_RE = re.compile(r"^[\d.]+$")


def _ch22a_item_line(line: str) -> Optional[Dict]:
    tokens = line.split()
    rate_idx = None
    for i, tok in enumerate(tokens):
        # 稅率 0% 時帳單只印「%」，沒有數字 (跟其他稅率「11%」格式不同)。
        if _CH22A_RATE_RE.match(tok) or tok == "%":
            rate_idx = i
            break
    if rate_idx is None or rate_idx < 2:
        return None
    amount_tok, vat_tok = tokens[rate_idx - 2], tokens[rate_idx - 1]
    if not _CH22A_NUM_RE.match(amount_tok) or not _CH22A_NUM_RE.match(vat_tok):
        return None
    head = tokens[:rate_idx - 2]
    if not head:
        return None
    desc = head[-1]
    lead = head[:-1]
    order = bl = cbm = None
    if lead:
        cbm = lead[-1]
        rest = lead[:-1]
        if len(rest) == 2:
            order, bl = rest
        elif len(rest) == 1:
            order = rest[0]
    return {
        "description": desc, "amount": round(float(amount_tok), 2), "vat": round(float(vat_tok), 2),
        "order_no": order, "bl_no": bl, "volume": f"{cbm} CBM" if cbm else None,
    }


def _parse_ch22_format_a(text: str) -> Dict:
    consignee, supplier = _ch22_split_consignee_supplier(text)
    header = _ch22_default_header(consignee or "N/A")
    if supplier:
        header["supplier"] = supplier
    header["invoice_no"] = _ch22_invoice_no(text) or "N/A"
    header["invoice_date"] = _ch22_invoice_date(text) or "N/A"
    m = re.search(r"开航日期[：:]\s*(\d{4})-(\d{1,2})-(\d{1,2})", text)
    if m:
        header["onboard_date"] = datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    m = re.search(r"船名/航次/航班/车次[：:]\s*(.+)", text)
    if m:
        header["vessel"] = m.group(1).strip()
    m = re.search(r"起运港[：:]\s*(\S+)\s*目的港[：:]\s*(\S+)", text)
    if m:
        header["port_of_loading"], header["port_of_discharge"] = m.group(1), m.group(2)

    lines = [l.strip() for l in text.splitlines() if l.strip()]
    in_items = False
    order_no = bl_no = volume = None
    items: List[Dict] = []
    for line in lines:
        stripped = line.replace(" ", "")
        if "收费明细" in stripped:
            in_items = True
            continue
        if in_items and stripped.startswith("税价合计"):
            break
        if not in_items:
            continue
        parsed = _ch22a_item_line(line)
        if not parsed:
            continue
        order_no = parsed["order_no"] or order_no
        bl_no = parsed["bl_no"] or bl_no
        volume = parsed["volume"] or volume
        items.append({"description": parsed["description"], "amount": parsed["amount"], "vat": parsed["vat"]})
    for item in items:
        item["order_no"] = order_no or "N/A"
        item["bl_no"] = bl_no or "N/A"
        item["volume"] = volume or "N/A"
    return {"header": header, "items": items}


# ---------- 格式 B：电子发票 (普通发票，免税) PDF ----------
# 項目名稱可能跨 3 行 (中間接續)；規格型號欄 (例 FOOL211890) 緊接在名稱
# 後面、單位前面，不接進名稱裡。稅率「免税」、稅額「***」時 VAT = N/A。
_CH22B_ITEM_RE = re.compile(
    r"^(?P<desc>.+?)\s+(?:[A-Z]+\d+\s+)?(?:(?P<unit>项|月|次|票|批|件|年|台|吨|艘|箱)\s+)?"
    r"(?P<qty>[\d.]+)\s+(?P<price>[\d.]+)\s+(?P<amount>[\d.]+)\s+"
    r"(?P<rate>免税|\d+(?:\.\d+)?%)\s+(?P<vat>\*+|[\d.]+)$")


def _parse_ch22_format_b(text: str) -> Dict:
    consignee, supplier = _ch22_split_consignee_supplier(text)
    header = _ch22_default_header(consignee or "N/A")
    if supplier:
        header["supplier"] = supplier
    header["invoice_no"] = _ch22_invoice_no(text) or "N/A"
    header["invoice_date"] = _ch22_invoice_date(text) or "N/A"

    lines = [l.strip() for l in text.splitlines() if l.strip()]
    items: List[Dict] = []
    in_items = False
    for line in lines:
        if "项目名称" in line and "金" in line and "额" in line:
            in_items = True
            continue
        if in_items and line.startswith("合"):
            in_items = False
            continue
        if not in_items:
            continue
        m = _CH22B_ITEM_RE.match(line)
        if m:
            vat_raw = m.group("vat")
            vat_val = None if vat_raw.startswith("*") else round(float(vat_raw), 2)
            items.append({
                "description": _ch10_norm(m.group("desc")),
                "amount": round(float(m.group("amount")), 2), "vat": vat_val,
            })
        elif items:
            items[-1]["description"] += line
    return {"header": header, "items": items}


def parse_ch22(text: str) -> Dict:
    if "账单号" in text:
        return _parse_ch22_format_a(text)
    return _parse_ch22_format_b(text)


def _ch22_grand_total(text: str) -> Optional[float]:
    m = re.search(r"合计LUMPSUM[：:]\s*([\d,]+\.?\d*)", text)
    if m:
        return _ch25_num(m.group(1))
    m = _CH10_PDF_GRAND_RE.search(text)
    return _ch25_num(m.group(1)) if m else None


register_supplier(
    "CH22", _CH22_SUPPLIER,
    detect_ch22, parse_ch22,
    extract_grand_total=_ch22_grand_total,
    page_text=_ch22_pages,
)


# ===========================================================================
# 供應商 CH07：中外運－敦豪國際航空快件有限公司東莞分公司 (RMB)。整份 PDF
# 是掃描檔 (無文字層)，第 1 頁彙總表、中間頁快件明細表都是附件不轉，只轉
# 最後一頁「电子发票 (增值税专用发票)」。(2026-12-28)
# ===========================================================================

_CH07_SUPPLIER = "中外運－敦豪國際航空快件有限公司東莞分公司"
_CH07_DEFAULT_CONSIGNEE = "东莞宝成鞋业有限公司"  # 抓不到買方名稱時的已知固定值 (見修改說明.md)


def _ch07_sp(s: str) -> str:
    """OCR 的中文字之間常被插入空白 (每個字各自一個 token)，字元之間插入
    \\s* 才能穩定比對關鍵字。"""
    return r"\s*".join(re.escape(c) for c in s)


# OCR 的中文字之間常被插入單一空白 (每個字各自一個 token)，純字串比對
# ("价税合计" in text) 一律抓不到；先把兩個中文字中間的空白去掉再比對
# (數字/英文跟中文字之間的空白不受影響，日期 "2026 年" 這種還是靠 \s*)。
_CH07_CJK_SPACE_RE = re.compile(r"(?<=[\u4e00-\u9fff])\s+(?=[\u4e00-\u9fff])")


def _ch07_despace(text: str) -> str:
    return _CH07_CJK_SPACE_RE.sub("", text or "")


_CH07_INVNO_RE = re.compile(_ch07_sp("发票号码") + r"\s*[:：﹕]?\s*(\d{15,25})")
_CH07_DATE_RE = re.compile(
    _ch07_sp("开票日期") + r"\s*[:：﹕]?\s*(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日"
)
# OCR 常把小數點印成「﹒」(全形句點變體)，小數點後也常被插入一個空白
# (例如 "89978. 52")，正則要兩種都容忍。
_CH07_AMOUNT_RE = re.compile(r"[¥￥﹩]\s*([\d,]+)[.﹒]\s*(\d{1,2})")


def _ch07_amount_val(int_part: str, dec_part: str) -> float:
    return float(f"{int_part.replace(',', '')}.{dec_part}")


def detect_ch07(text: str) -> bool:
    text = _ch07_despace(text)
    return "敦豪" in text and ("中外运" in text or "中外運" in text)


def _ch07_consignee(text: str) -> str:
    """買方名稱 (CONSIGNEE)：預設 OCR (300dpi) 跟 400dpi+psm3 兩種解析度各
    有缺陷 (後者常把開頭幾個字截掉)，取比對到的候選裡最長的那個，比較不會
    被截斷；都抓不到才退回已知固定值。"""
    text = _ch07_despace(text)
    best = ""
    for m in re.finditer(r"名称[:：﹕]?\s*([\u4e00-\u9fff]{2,}?有限公司)", text):
        cand = re.sub(r"\s+", "", m.group(1))
        if any(kw in cand for kw in ("敦豪", "快件", "航空")):
            continue  # 這是賣方 (中外運敦豪) 自己的名稱，不是買方
        if len(cand) > len(best):
            best = cand
    return best or _CH07_DEFAULT_CONSIGNEE


def _ch07_amounts(text: str) -> Tuple[Optional[float], Optional[float], Optional[float]]:
    """回傳 (未稅金額, 稅額, 價稅合計)。「价税合计」前面的金額是未稅金額跟
    稅額 (免稅時只有未稅金額一個)，後面第一個才是價稅合計 (小寫)。"""
    text = _ch07_despace(text)
    marker = text.find("价税合计")
    before = text[:marker] if marker != -1 else text
    after = text[marker:] if marker != -1 else ""
    before_amounts = [_ch07_amount_val(*m) for m in _CH07_AMOUNT_RE.findall(before)]
    after_amounts = [_ch07_amount_val(*m) for m in _CH07_AMOUNT_RE.findall(after)]
    amount = before_amounts[0] if before_amounts else None
    vat = before_amounts[1] if len(before_amounts) > 1 else None
    grand_total = after_amounts[0] if after_amounts else None
    return amount, vat, grand_total


def parse_ch07(text: str) -> Dict:
    header = {
        "invoice_no": None, "invoice_date": None,
        "supplier": _CH07_SUPPLIER, "consignee": _ch07_consignee(text),
    }
    m = _CH07_INVNO_RE.search(text)
    if m:
        header["invoice_no"] = m.group(1)
    m = _CH07_DATE_RE.search(text)
    if m:
        header["invoice_date"] = datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    amount, vat, _ = _ch07_amounts(text)
    desc = "*生产生活服务*国际快件服务费" if "快件" in _ch07_despace(text) else None
    items = [{
        "description": desc,
        "amount": round(amount, 2) if amount is not None else None,
        "vat": round(vat, 2) if vat is not None else None,
    }]
    return {"header": header, "items": items}


def _ch07_grand_total(text: str) -> Optional[float]:
    _, _, grand_total = _ch07_amounts(text)
    return grand_total


def _ch07_invoice_page(text: str) -> bool:
    text = _ch07_despace(text)
    return "价税合计" in text or "发票号码" in text


register_supplier(
    "CH07", _CH07_SUPPLIER, detect_ch07, parse_ch07,
    invoice_page=_ch07_invoice_page,
    extract_grand_total=_ch07_grand_total,
)


# ------------------------------------------------------------------------
# CH24 力生 (LUXAN LOGISTICS)，HKD。掃描 PDF，一頁一張發票 (multi_page=True)。
# 帳單模板固定 9 個印刷費用項目，部分項目的印刷標籤被劃掉、改用手寫/打字
# 標籤取代 (例如「貨櫃費」改成「港口費」)。OCR 讀被劃掉的印刷字幾乎是亂碼，
# 讀乾淨的替代標籤才準，所以逐行比對「已知標籤清單」(印刷 9 項 + 常見替代
# 標籤)，抓到最後一個相符的標籤當作該列名稱；該行後面要有金額才算一列，
# 沒有金額的印刷項目 (本來就沒發生) 直接跳過。
# ------------------------------------------------------------------------

_CH24_SUPPLIER = "力生物流有限公司"
_CH24_DEFAULT_CONSIGNEE = "PRIME ASIA LEATHER CORPORATION TAIWAN BRANCH"
_CH24_DEFAULT_POD = "東莞黃江"

# 固定印刷 9 項裡，只有「打單及碼頭費／橋路費／檢疫費／過夜費／報關費／
# 關場費／洗櫃費」這幾項從沒在樣本出現過金額，照舊逐行比對這份清單；
# 「貨櫃費」「港口費」每頁都有，而且附帶算式/代碼，跟「交吉柜閘費」
# 「取重柜閘費」「代支THC」「查車費」(可能被手寫註記整個取代) 一樣改用
# 專屬 regex 直接在全頁文字找，不进 _CH24_LABELS 這份清單 (見 _ch24_items())。
_CH24_LABELS = ("打單及碼頭費", "橋路費", "檢疫費", "過夜費", "報關費", "關場費", "洗櫃費")


def detect_ch24(text: str) -> bool:
    t = text.upper()
    # 緬甸 MM10 Hutchison 帳單 (suppliers_myanmar_streamlit.py) 常夾帶多頁
    # 附件，其中可能有其他承運人實際印著 LUXAN/LOGISTICS 字樣的文件，把整份
    # Hutchison 帳單誤判成這裡 (使用者 2026-12-29 抽查發現)。用信頭
    # 信頭 logo 字樣 (has_hutchison_logistics_header()，向量版文字，比掃描
    # 本文穩定) 排除；要同時比對到 "LOGISTICS"，Hutchison Ports 集團其他
    # 子公司的單據也印同一個 logo 但不印 LOGISTICS，不應該被這裡排除；logo
    # 本身也可能被 OCR 誤讀單一字元，所以用寬鬆 regex 而非純字串比對，見該
    # 函式說明。
    if has_hutchison_logistics_header(t):
        return False
    return "LUXAN" in t and "LOGISTICS" in t


def _ch24_scan_pages(pdf_path: str) -> List[str]:
    pages = extract_pages_from_pdf(pdf_path)
    for i in _scanned_page_indexes(pdf_path):
        if i >= len(pages) or not detect_ch24(pages[i]):
            continue
        psm6_text = _ocr_page_with_psm(pdf_path, i, 6, lang=_CN_OCR_LANG)
        if psm6_text.strip():
            pages[i] = psm6_text
    return pages


def _ch24_find_label(line: str) -> Optional[str]:
    line = _cn_despace(line)
    best = None
    best_pos = -1
    for label in _CH24_LABELS:
        pos = line.rfind(label)
        if pos > best_pos:
            best_pos = pos
            best = label
    return best


_CH24_AMOUNT_TAIL_RE = re.compile(r"([\d,]+)[﹒.](\d{2})\s*$")
_AMT = r"([\d,]+[.﹒]\d{2})"  # 金額：小數點可能是全形「﹒」，不是只有半形 "."

# 貨櫃費：印刷標籤本身常被 OCR 讀成亂碼 (「贵橘费」之類)，但「底價-折扣%
# 小計」這個算式格式固定，直接找算式比找標籤準 (例：「3800-2.5% 3,705.00」)。
_CH24_CONTAINER_FEE_RE = re.compile(r"(\d{3,5})-([\d.]+)%\s*" + _AMT)
# 港口費：標籤讀得準 (「費」字偶爾讀成別的字，例如「港口瞠」「港口贺」)，
# 後面接一串 16 碼繳費代碼 (4 碼一組) 再接金額。標籤跟冒號之間、冒號跟代碼
# 之間常被 OCR 多插一個空白，都要容忍。
_CH24_PORT_FEE_RE = re.compile(r"港口\S\s*[﹕:：]?\s*(\d{4}(?:\s\d{4}){3})\s+" + _AMT)
# 交吉柜閘費／取重柜閘費：手寫/打字覆蓋印刷標籤，第 1 個字 (交/取) 讀得準，
# 中間字常被 OCR 讀錯 (吉→杜/吐)，統一輸出成正確答案固定的寫法。
_CH24_JIAOJI_RE = re.compile(r"交[吉杜吐].{0,6}\s*[﹕:：﹔]\s*" + _AMT)
_CH24_QUZHONG_RE = re.compile(r"取重.{0,6}\s*[﹕:：﹔]\s*" + _AMT)
_CH24_THC_RE = re.compile(r"代支\s*THC\s*" + _AMT)
# 冒號後偶爾會多一個雜訊字元 (例如「﹗」「J」) 才接到金額，容忍跳過。
# 簡繁體「专/專」OCR 都有可能出現，兩種都要接住。
_CH24_WENJIAN_RE = re.compile(r"[专專]\s*人.{0,6}文\s*件\s*[费費]\S?\s*[﹕:：]?\s*[^\d\n]{0,3}" + _AMT)
# 查車費：有時整個印刷標籤被手寫註記取代 (例：「08:30至12:30查柜免除2小
# 時免收,這柜收」)，這種情況認不到「查車費」字樣，改認時間區間的格式；
# 沒被覆蓋時才看得到「查車費」標籤本身。
_CH24_CHA_TIME_RE = re.compile(r"(\d{1,2}[:：]\d{2}\s*至\s*\d{1,2}[:：]\d{2}[^\n]*?)" + _AMT + r"\s*$", re.MULTILINE)
_CH24_CHACHE_RE = re.compile(r"查\s*車[費费]\s*\s*[﹕:：]\s*" + _AMT)


def _ch24_amount(raw: str) -> float:
    return round(float(raw.replace(",", "").replace("﹒", ".")), 2)


def _ch24_time_override_desc(raw: str) -> str:
    """OCR 中文簡繁混雜 (chi_sim+chi_tra)，這句手寫註記統一轉成正確答案的
    繁體寫法，並去掉 OCR 在數字/中文交界插入的空白。"""
    s = raw.replace("时", "時").replace("这", "這").replace("，", ",")
    return re.sub(r"\s+", "", s)


def _ch24_items(text: str) -> List[Dict]:
    items = []
    m = _CH24_CONTAINER_FEE_RE.search(text)
    if m:
        items.append({"description": f"貨櫃費（{m.group(1)}-{m.group(2)}%）",
                      "amount": _ch24_amount(m.group(3)), "vat": None})
    m = _CH24_PORT_FEE_RE.search(text)
    if m:
        items.append({"description": f"港口費（{m.group(1)}）",
                      "amount": _ch24_amount(m.group(2)), "vat": None})
    m = _CH24_JIAOJI_RE.search(text)
    if m:
        items.append({"description": "交吉柜閘費", "amount": _ch24_amount(m.group(1)), "vat": None})
    m = _CH24_QUZHONG_RE.search(text)
    if m:
        items.append({"description": "取重柜閘費", "amount": _ch24_amount(m.group(1)), "vat": None})
    m = _CH24_THC_RE.search(text)
    if m:
        items.append({"description": "代支THC", "amount": _ch24_amount(m.group(1)), "vat": None})
    m = _CH24_WENJIAN_RE.search(text)
    if m:
        items.append({"description": "專人辦文件費", "amount": _ch24_amount(m.group(1)), "vat": None})
    m = _CH24_CHA_TIME_RE.search(text)
    if m:
        items.append({"description": f"查車費（{_ch24_time_override_desc(m.group(1))}）",
                      "amount": _ch24_amount(m.group(2)), "vat": None})
    else:
        m = _CH24_CHACHE_RE.search(text)
        if m:
            items.append({"description": "查車費", "amount": _ch24_amount(m.group(1)), "vat": None})
    for raw_line in text.splitlines():
        label = _ch24_find_label(raw_line)
        if not label:
            continue
        am = _CH24_AMOUNT_TAIL_RE.search(_cn_despace(raw_line))
        if not am:
            continue
        items.append({"description": label, "amount": _ch24_amount(f"{am.group(1)}.{am.group(2)}"), "vat": None})
    return items


def _ch24_invoice_no(text: str) -> str:
    m = re.search(r"\b(\d{4}[A-Z]\d{3})\b", text)
    return m.group(1) if m else "N/A"


def _ch24_date(text: str) -> object:
    m = re.search(r"\b(\d{2})-(\d{2})-(\d{2})\b", text)
    if not m:
        return "N/A"
    dd, mm, yy = int(m.group(1)), int(m.group(2)), int(m.group(3))
    return datetime(2000 + yy, mm, dd)


# 船名/艙名標籤的第 1 個字常被 OCR 讀成完全不同的字 (「船」「艙」以外還見
# 過「舷」)，改不認標籤文字，直接認內容本身的格式：船名後面固定接
# 「V.航次」，從離它最近的冒號開始擷取到這段為止 (同一行可能有兩個冒號，
# 例如「地區﹕東莞黃江船名﹕XXX V.XXX」，用「不含冒號」的字元類別排除掉
# 前面那個地區欄位)。
_CH24_VESSEL_RE = re.compile(r"[﹕:：]\s*([^﹕:：\n]{2,30}?V[﹒.]\s*[A-Z0-9#]+)")


def _ch24_vessel(text: str) -> str:
    m = _CH24_VESSEL_RE.search(text.upper())
    if not m:
        return "N/A"
    vessel = m.group(1).strip().replace("﹒", ".")
    vessel = re.sub(r"\.\s+(?=[0-9A-Z#])", ".", vessel)
    vessel = re.sub(r"[^A-Z0-9#.\s]", "", vessel)
    return vessel or "N/A"


def _ch24_bl_no(text: str) -> str:
    """提單號碼的標籤常被 OCR 讀成完全不同的字 (「稳单响码」「摩升号码」之
    類)，改不認標籤文字：這一欄固定印在船名那一行的下一行，先定位船名
    (_CH24_VESSEL_RE)，再取下一行冒號後的值；那一行連冒號都讀不到時，改抓
    那一行裡最長的英數字串。"""
    vm = _CH24_VESSEL_RE.search(text)
    if not vm:
        return "N/A"
    rest = text[vm.end():]
    lines = [ln for ln in rest.split("\n") if ln.strip()]
    if not lines:
        return "N/A"
    line = lines[0]
    m = re.search(r"[﹕:：;﹔]\s*(\S+)", line)
    if m:
        return m.group(1)
    tokens = re.findall(r"[A-Z0-9]{6,}", line.upper())
    return tokens[-1] if tokens else "N/A"


# 車牌標籤的第 1 個字常被 OCR 讀成別的字 (「聿」「辅」)，「牌」字本身讀得
# 準，改只認「牌」+冒號。車牌是「2 碼字母+4 碼數字」，字母常被讀成完全不
# 相關的中文字 (例如「JL」讀成「止」「正」)；這份帳單的車牌只來自固定幾輛
# 車，用已知車牌清單依數字部分回推正確寫法 (遇到新車牌時，這份清單要擴充)。
_CH24_PLATE_RE = re.compile(r"牌\s*[﹕:：;﹔]\s*([A-Za-z\u4e00-\u9fff]{1,2})\D{0,4}(\d{4})")
_CH24_KNOWN_PLATES = {
    "9305": "SP 9305", "4516": "SS 4516", "8083": "JY 8083",
    "7743": "RX 7743", "1949": "TM 1949", "8933": "JL 8933",
}


def _ch24_plate(text: str) -> str:
    m = _CH24_PLATE_RE.search(text)
    if not m:
        return "N/A"
    letters, digits = m.group(1), m.group(2)
    return _CH24_KNOWN_PLATES.get(digits, f"{letters} {digits}")


_CH24_ORDER_DIGIT_FIX = {"S": "5", "O": "0", "B": "8", "I": "1", "L": "1", "Z": "2", "G": "6", "T": "7"}


def _ch24_order_no(text: str) -> str:
    """不靠「724-」這 4 個字 (印刷字偶爾整段讀錯，例："7od-")，改認「-數字
    (可能夾雜空白/誤讀成字母的數字) **」這個格式；單號固定 8 碼，湊滿就停，
    常見誤讀字母 (S→5、O→0 等) 用對照表修正。結尾分隔符偶爾讀成「"*」而不是
    「**」，兩種都要接住。"""
    m = re.search(r"-([0-9A-Za-z ]{6,14})[\"'﹒]?\*+", text)
    if not m:
        return "N/A"
    digits = ""
    for ch in m.group(1):
        if ch.isdigit():
            digits += ch
        elif ch in _CH24_ORDER_DIGIT_FIX:
            digits += _CH24_ORDER_DIGIT_FIX[ch]
        if len(digits) == 8:
            break
    return f"724-{digits}" if len(digits) == 8 else "N/A"


def _ch24_pol(text: str) -> str:
    # 結尾不一定有 "*" (OCR 偶爾把它讀成引號或直接漏掉)，起運地名稱固定是
    # 單一個英文單字，抓到冒號後第 1 串字母就好，不用靠結尾符號收尾。
    m = re.search(r"FROM\s*[:：]\s*([A-Z]+)", text.upper())
    return m.group(1) if m else "N/A"


# 貨櫃號碼欄位的印刷標籤常被讀錯 (「货柱号码」之類)，改認內容本身的格式：
# 3~4 碼大寫字母 + 6~7 碼數字 (標準貨櫃編號)，後面接「尺寸 X 高度」。高度
# 這個數字常被 OCR 讀壞 (816/4.6/86/等)，但這份帳單的高度其實是固定值
# (20 呎櫃一律 8.6 呎高、40 呎櫃一律 9.6 呎高，印刷模板本身就是這樣寫)，
# 不靠 OCR 讀數字，直接依櫃型大小查表。
_CH24_CONTAINER_RE = re.compile(r"([A-Z]{3,4})\s*(\d{6,7})\D{0,8}(20|40)")
_CH24_CONTAINER_HEIGHT = {"20": "8.6", "40": "9.6"}


def _ch24_container_and_volume(text: str) -> Tuple[str, str]:
    m = _CH24_CONTAINER_RE.search(text)
    if not m:
        return "N/A", "N/A"
    container_no = f"{m.group(1)}{m.group(2)}"
    size = m.group(3)
    height = _CH24_CONTAINER_HEIGHT.get(size, "N/A")
    seal = _search(r"封\S{0,4}\s*[﹕:：;﹔]\s*(\S+)", text) or "N/A"
    plate = _ch24_plate(text)
    customs = _search(r"海\S{0,4}\s*[﹕:：;﹔]\s*(\d{9,15})", text) or "N/A"
    volume = f"{size}' X {height}'（封條 {seal}；車牌 {plate}；海關編號 {customs}）"
    return container_no, volume


def _ch24_total(text: str) -> Optional[float]:
    m = re.search(r"TOTAL\D{0,6}([\d,]+)[.﹒\-](\d{2})", text.upper())
    if m:
        return _ch24_amount(f"{m.group(1)}.{m.group(2)}")
    return None


def parse_ch24(text: str) -> Dict:
    text = _cn_despace(text)
    container_no, volume = _ch24_container_and_volume(text)
    header = {
        "invoice_no": _ch24_invoice_no(text),
        "invoice_date": _ch24_date(text),
        "supplier": _CH24_SUPPLIER,
        "consignee": _CH24_DEFAULT_CONSIGNEE,
        "port_of_discharge": _CH24_DEFAULT_POD,
        "vessel": _ch24_vessel(text),
        "bl_no": _ch24_bl_no(text),
        "order_no": _ch24_order_no(text),
        "port_of_loading": _ch24_pol(text),
        "container_no": container_no,
        "volume": volume,
    }
    items = _ch24_items(text)
    return {"header": header, "items": items or [{"description": None, "amount": None, "vat": None}]}


register_supplier(
    "CH24", _CH24_SUPPLIER, detect_ch24, parse_ch24,
    multi_page=True,
    page_text=_ch24_scan_pages,
    extract_total=_ch24_total,
    # 同一個提單號碼常常跨好幾頁 (一個提單涵蓋多個貨櫃)；OCR 把提單號碼的
    # 英數字長碼看錯形近字時 (O/Q/0、I/J 之類)，用同一批帳單裡出現次數最
    # 多的版本救回少數讀錯的頁 (見 extract_utils_streamlit.py 的
    # majority_vote_fields 說明)。
    majority_vote_fields=("bl_no",),
)
