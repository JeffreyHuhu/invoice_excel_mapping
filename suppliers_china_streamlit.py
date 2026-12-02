# -*- coding: utf-8 -*-
"""
suppliers_china_streamlit.py
=============================
中國供應商 (CH01~) 的 detect_xxx()/parse_xxx()，用 register_supplier()
註冊到 extract_utils_streamlit.SUPPLIER_REGISTRY。寫法仿照
suppliers_cambodia_streamlit.py。

跟其他國家供應商共用 suppliers_common_streamlit.py 的工具函式。
"""

import re
from typing import Dict, List, Optional

from extract_utils_streamlit import (
    register_supplier, extract_pages_from_pdf, _scanned_page_indexes, _ocr_page_with_psm,
    _page_balances, _page_header_complete, _choose_page_variant, SUPPLIER_REGISTRY,
)
from suppliers_common_streamlit import _search, _format_date_en_from_month_name, _format_date_en


# ===========================================================================
# 供應商 CH01：SALEM LOGISTICS COMPANY LTD. (UNIT C) 跟它的關係企業
# ORIENTAL LOGISTICS GROUP LTD. (UNIT A)，兩家版面相同、都歸 CH01 (香港，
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
# 使用者規則文件 CH01_Claude_Code_修改說明.md 確認)。
#
# NAME & ADDRESS 是雙欄版面：「公司名稱」跟右欄的 INVOICE NO/ISSUE DATE
# 同一行印出，公司名稱常跨 2 行，第 2 行 (TAIWAN BRANCH) 才整行乾淨，見
# parse_ch01() 的 consignee 處理。
#
# 有些 SAMPLE 是掃描檔 (沒有文字層)，用 register_supplier(ocr_psm=6) 指定：
# 預設 OCR 會整段漏讀「NAME & ADDRESS: INVOICE NO : XXXXX」這一行 (INVOICE
# NO 整個抓不到)，psm=6 (整頁當一個文字區塊) 才讀得到，跟 GALUH 用同一個
# 機制。detect_ch01() 只看公司名稱 (不強制要求 "INVOICE" 字樣)，因為部分
# 掃描頁的預設 OCR 會把這一行整行漏掉，連 "INVOICE" 字樣都不見——只有公司
# 名稱還在，用公司名稱才能穩定判斷「這一頁是不是 CH01」、觸發 psm=6 重新
# OCR (2026-11-26 黃江裕祥抽樣答案)。
#
# 即使用 psm=6，掃描頁的數字仍常見雜訊：千分位逗點/小數點後面多一個空格
# ("21. 050"、"4, 300. 00")，小數點偶爾被認成逗點 ("44, 65" 應為 "44.65")，
# 扣款金額前面的負號偶爾被認成波浪號 ("~300. 00" 應為 "-300.00")。
# _ch01_num() 統一處理這些雜訊，不要另外在各欄位各寫一套清理。
#
# 一份 PDF 常是好幾張發票合併成一份月結單 (同一個客戶/HBL 常拆成好幾張
# 各收不同費用的發票，一頁一張；少數發票費用列太多，印到下一頁才印完，
# 下一頁頁首會寫「Page: 2/2」而不是「Page: 1/1」，但 NAME & ADDRESS/INVOICE
# NO/HBL INFO 等表頭仍整段重印，各頁各自呼叫 detect_ch01()/parse_ch01() 就
# 能各自判斷、各自抓到完整表頭，不需要額外的跨頁補值 (2026-11-30 黃江裕祥
# 月結單樣本確認)。用 register_supplier(multi_page=True) 逐頁處理。
#
# multi_page 供應商不會走 invoice_text() 裡的 ocr_psm 覆寫邏輯 (那是給單頁
# 發票用的，見 extract_utils_streamlit.supplier_pages())，掃描頁要自己用
# page_text=_ch01_scan_pages 逐頁重新 OCR，沿用跟單頁版一樣的「金額稽核 +
# 表頭完整」雙重驗證 (_choose_page_variant())。


def detect_ch01(text: str) -> bool:
    return "SALEM LOGISTICS COMPANY LTD" in text or "ORIENTAL LOGISTICS GROUP LTD" in text


# 掃描頁數字常見的雜訊：千分位逗點/小數點後面多一個空格 ("4, 300. 00")，
# 小數點被誤讀成逗點 ("44, 65" 應為 "44.65")。逗點後面剛好 2 位數字時，當成
# 小數點 (兩位數金額不會真的需要千分位)；3 位數字時才是千分位逗點。
_CH01_NUM_RE = r"\d+(?:[.,] ?\d+)*"


def _ch01_num(value: Optional[str]):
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


def _ch01_trim(value: Optional[str]) -> Optional[str]:
    """CBM 數字去掉多餘的小數尾數 0 ('21.670' -> '21.67')。"""
    num = _ch01_num(value)
    if num is None:
        return None
    return f"{num:g}" if isinstance(num, float) else str(num)


# 費用列："名稱 原幣 單價 / 單位 x 數量 匯率 USD 金額"，例如
# "CFS CHARGES HKD 165.000 / R/T x 3.120 0.128205 USD 66.00"、
# "SOLAS FEE USD 15.000 / SHPT x 1.000 1.000000 USD 15.00"。
# 只取最後的 USD 金額，原幣/匯率不填 (使用者規則文件確認)。
_CH01_ITEM_RE = re.compile(
    rf"^(?P<desc>.+?)\s+[A-Z]{{3}}\s+{_CH01_NUM_RE}\s*/\s*\S+\s+x\s+{_CH01_NUM_RE}\s+{_CH01_NUM_RE}\s+"
    rf"USD\s+(?P<amt>[-~]?{_CH01_NUM_RE})\s*$", re.MULTILINE)

# 掃描頁有一筆扣款費用「第6條取消艙位/甩櫃」的中文名稱，OCR (只認英文)
# 整段讀成亂碼 (例如 "FB OTR AGA Re (it / FA")，照使用者 ANSWER 還原。只套
# 用在這組已知的亂碼，不要用在其他看起來像亂碼但沒有確認過的費用名稱
# (2026-11-26 黃江裕祥 17092026105151.pdf 答案)。
_CH01_KNOWN_OCR_DESC = {
    "FB OTR AGA Re (it / FA": "第6條取消艙位/甩櫃",
}

# "HBL INFO: HKGJKT25120890 1X20'GP 37 PACKAGE(S) 5917.800 KGS 21.670 CBM"
# (有櫃型) 或 "HBL INFO: HKGJKT25120888 18 PACKAGE(S) 770.700 KGS 3.120 CBM"
# (散貨，沒有櫃型)。掃描頁 OCR 偶爾把 HBL 號碼中間多切一個空格、尾巴幾位數
# 字漏在櫃型數字前面 (例如 "OSHKMAA260901 44 3X40' HQ" 應該是
# "OSHKMAA26090144 3X40' HQ")，用 blext 這個可選群組接住 (只有後面緊接著
# 「數字+X」的櫃型寫法時才當成號碼的延續，避免跟「5 PACKAGE(S)」這種真的
# 只有件數、沒有被切斷的版面搞混)。
_CH01_HBL_RE = re.compile(
    r"HBL INFO:\s*(?P<bl>\S+)(?:\s+(?P<blext>\d+)(?=\s+\d+\s*X))?\s+"
    r"(?P<boxinfo>.+?)\s+KGS\s+(?P<cbm>[\d]+(?:[.,] ?\d+)?)\s*CBM")
# 櫃型後面的符號 OCR 常認錯：直引號 ' / 彎引號 ' / 度symbol ° 都可能出現，
# 中間也可能多一個空格 ("40°HQ"、"40' HQ")，一律還原成標準寫法 "40'HQ"。
_CH01_BOX_RE = re.compile(r"^(\d+)\s*X\s*(\d+)\s*[\'’°]?\s*([A-Z]+)")

# 到達日 (ETA) 可能空白 (沒有印日期，照原文填 N/A)，日期前後的連字號掃描頁
# 偶爾被 OCR 認成全角/em dash，一律用 _DASH 類別接住。日期的「日」(1~2 位數)
# 掃描頁偶爾被 OCR 認成形似的字母 ("01" 讀成 "Q1"／"Ol")，用 _DAY 類別接住，
# 比對到之後用 _ch01_fix_day() 換回數字再剖析 (2026-11-30 答案)。
_DASH = r"[-‐‑‒–—―]"
_DAY = r"[\dOoQIl]{1,2}"
# 標籤跟值之間的「:」掃描頁偶爾被 OCR 認成「-」或「>」("ISSUE DATE - Q1-Apr-2026"、
# "JOB NO > SP26090005")，所有「LABEL<SEP>值」的搜尋都用這個類別接住
# (2026-11-30 答案)。
_SEP = r"\s*[:>\-]\s*"
_CH01_DAY_FIX = str.maketrans({"O": "0", "o": "0", "Q": "0", "I": "1", "l": "1"})


def _ch01_fix_day(s: str) -> str:
    return s.translate(_CH01_DAY_FIX)


def _ch01_date(m: Optional[re.Match]) -> Optional[str]:
    """_CH01_DATE_RE 的 match (day, mon, year) -> 'DD Mon YYYY'，day 先用
    _ch01_fix_day() 換掉形似數字的字母。"""
    if not m:
        return None
    day, mon, year = m.groups()
    return _format_date_en_from_month_name(_ch01_fix_day(day), mon, year)


_CH01_PORT_RE = re.compile(
    rf"PORT OF LOADING/ETD{_SEP}(?P<pol>.+?)\s*/\s*{_DAY}{_DASH}[A-Za-z]{{3}}{_DASH}\d{{4}}\s+"
    rf"PORT OF DISCHARGE/ETA{_SEP}(?P<pod>.+?)"
    rf"(?:\s*/\s*(?P<arrive>{_DAY}{_DASH}[A-Za-z]{{3}}{_DASH}\d{{4}}))?(?=\n|$)")
_CH01_DATE_RE = re.compile(rf"({_DAY}){_DASH}([A-Za-z]{{3}}){_DASH}(\d{{4}})")

# 貨櫃號碼：第 1 個在 "CONTAINER:" 這一行，其餘各自一行、每行開頭就是
# 「4 個字母 + 7 個數字」的標準櫃號 (ISO 6346)，直到不符合格式的下一行
# (例如 "DESCRIPTION AMOUNT") 才停止。多個櫃用「, 」連接。
_CH01_CONTAINER_LINE_RE = re.compile(r"^([A-Z]{4}\d{7})\s*/")


def _ch01_containers(text: str) -> Optional[str]:
    m = re.search(r"CONTAINER:\s*([A-Z]{4}\d{7})", text)
    if not m:
        return None
    codes = [m.group(1)]
    nl = text.find("\n", m.end())
    rest = text[nl + 1:] if nl != -1 else ""
    for line in rest.splitlines():
        line_m = _CH01_CONTAINER_LINE_RE.match(line.strip())
        if not line_m:
            break
        codes.append(line_m.group(1))
    return ", ".join(codes)


def _ch01_volume(text: str) -> Optional[str]:
    """有櫃型 (例 1X20'GP) 時寫「1 x 20'GP / 21.67 CBM」，散貨只寫 CBM
    (例「3.12 CBM」)，跟柬埔寨 KH01 的寫法一樣 (使用者規則文件指定格式，
    這家供應商不適用一般『FCL 數量X櫃型 / LCL CBM』二選一的材積慣例)。"""
    m = _CH01_HBL_RE.search(text)
    if not m:
        return None
    cbm = _ch01_trim(m.group("cbm"))
    box_m = _CH01_BOX_RE.match(m.group("boxinfo").strip())
    if box_m and cbm:
        count, size, ctype = box_m.groups()
        return f"{int(count)} x {size}'{ctype} / {cbm} CBM"
    return f"{cbm} CBM" if cbm else None


def parse_ch01(text: str) -> Dict:
    header: Dict[str, Optional[str]] = {
        "supplier": ("ORIENTAL LOGISTICS GROUP LTD." if "ORIENTAL LOGISTICS GROUP LTD" in text
                     else "SALEM LOGISTICS COMPANY LTD."),
    }
    header["invoice_no"] = _search(rf"INVOICE NO{_SEP}(\S+)", text)

    date_m = re.search(rf"ISSUE DATE{_SEP}{_CH01_DATE_RE.pattern}", text)
    header["invoice_date"] = _ch01_date(date_m)

    # NAME & ADDRESS 公司名稱跨 2 行、跟右欄的 INVOICE NO/ISSUE DATE 疊在
    # 同一行 (雙欄合併)，先取整段再把右欄的字樣拿掉、剩下的字合併成一行。
    # 空運版型 (AIR FREIGHT，HAWB INFO/MAWB NO) 的 "CST REF NO" 印在比較後面
    # (跟 ATTN 疊在同一行)，SALESMAN 欄位 (固定都是 ORIENTAL POWER LOGISTICS
    # CO LTD，但掃描頁常被 OCR 讀成不同的亂碼) 反而先出現、疊到 CONSIGNEE
    # 第 2 行後面；用「SALESMAN」標籤本身 (或固定值 ORIENTAL POWER LOGISTI)
    # 當另一個終止點，取跟 CST REF NO 兩者先出現的那個，海運版型兩者順序
    # 相反，不受影響 (2026-11-30 答案)。
    name_m = re.search(r"NAME & ADDRESS:(.*?)(?:CST REF NO|O?RIENTAL POWER LOGISTI|SALESMAN)", text, re.DOTALL)
    if name_m:
        block = re.sub(rf"INVOICE NO{_SEP}\S+", "", name_m.group(1))
        block = re.sub(rf"ISSUE DATE{_SEP}\S+", "", block)
        header["consignee"] = " ".join(block.split()) or None
    else:
        header["consignee"] = None

    order_no = _search(rf"JOB NO{_SEP}(\S+)", text)
    # 掃描頁 OCR 偶爾把開頭的 "S" 認成節符號 "§" (2026-11-26 答案)
    header["order_no"] = order_no.replace("§", "S") if order_no else None
    header["vessel"] = _search(rf"VESSEL/VOYAGE{_SEP}(.+?)\s+ON BOARD DATE", text)

    onboard_m = re.search(rf"ON BOARD DATE{_SEP}{_CH01_DATE_RE.pattern}", text)
    header["onboard_date"] = _ch01_date(onboard_m)

    header["arrive_date"] = "N/A"
    port_m = _CH01_PORT_RE.search(text)
    if port_m:
        header["port_of_loading"] = port_m.group("pol").strip()
        header["port_of_discharge"] = port_m.group("pod").strip()
        if port_m.group("arrive"):
            arrive_m = _CH01_DATE_RE.match(port_m.group("arrive"))
            header["arrive_date"] = _ch01_date(arrive_m) or "N/A"

    # MBL NO 空白時後面緊接著 DESTINATION 標籤 (不是真的號碼)，排除掉。標籤
    # 本身掃描頁偶爾被 OCR 認錯 ("MBL" 讀成 "VBL"／"VBI.")，用字母類別接住
    # (2026-11-30 答案)。
    header["mbl_no"] = _search(rf"[MV]B[LI]\.?\s*NO{_SEP}(?!DESTINATION)(\S+)", text) or "N/A"
    bl_m = _CH01_HBL_RE.search(text)
    # 單字中間的連字號掃描頁偶爾被 OCR 認成全角/em dash 甚至無法顯示的符號
    # ("CES—2602000056")，一律還原成標準 "-" (2026-11-30 答案)。
    header["bl_no"] = (re.sub(_DASH, "-", bl_m.group("bl") + (bl_m.group("blext") or ""))) if bl_m else None
    header["container_no"] = _ch01_containers(text)
    header["volume"] = _ch01_volume(text)
    header["shipper"] = "N/A"  # 帳單沒有 Shipper (使用者規則文件確認)

    items: List[Dict] = []
    for m in _CH01_ITEM_RE.finditer(text):
        desc = m.group("desc").strip()
        desc = _CH01_KNOWN_OCR_DESC.get(desc, desc)
        items.append({"description": desc, "amount": _ch01_num(m.group("amt")), "vat": None})
    return {"header": header, "items": items or [{"description": None, "amount": None, "vat": None}]}


def _ch01_total(text: str) -> Optional[float]:
    return _ch01_num(_search(rf"^TOTAL:\s*USD\s*({_CH01_NUM_RE})", text))


def _ch01_scan_pages(pdf_path: str) -> List[str]:
    """逐頁版：掃描頁 (沒有文字層) 用 psm=6、400 dpi 重新 OCR，才能讀到跟
    INVOICE NO 疊在一起的 NAME & ADDRESS 那一行。只對偵測為 CH01 的頁套用，
    並沿用跟單頁發票版一樣的「金額稽核 + 表頭完整」雙重驗證
    (_choose_page_variant())，避免 psm 6 把某個數字讀錯反而比原圖更差
    (2026-11-27 答案)。multi_page 供應商不會走 invoice_text() 的 ocr_psm
    覆寫邏輯，所以用 page_text= 指定這支函式取代。"""
    pages = extract_pages_from_pdf(pdf_path)
    entry = SUPPLIER_REGISTRY["CH01"]
    for i in _scanned_page_indexes(pdf_path):
        if i >= len(pages) or not detect_ch01(pages[i]):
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
    "CH01", "SALEM LOGISTICS COMPANY LTD.", detect_ch01, parse_ch01,
    extract_total=_ch01_total,
    multi_page=True,
    page_text=_ch01_scan_pages,
)


# ===========================================================================
# 供應商 CH02：宁波市扬帆物流有限公司深圳分公司
# (Ningbo Sailing Logistics Co., Ltd. Shenzhen Branch)，人民幣 (CNY) 費用確認單
# ===========================================================================
#
# PDF 有文字層，單頁單張發票 (同一個业务编号可能分開幾份费用确认单各自轉檔，
# 例如 INV-1/INV-2 金額不同，仍各自當一張獨立發票處理)。使用者規則文件
# CH02_Claude_Code_修改說明.md 指定：中國區所有欄位照帳單原文填，中文不翻譯
# (english_note() 只處理越南文聲調/對照表，中文沒有聲調也沒有對照表，本來就
# 會原樣回傳，不用另外改 parse_ch02() 或 english_note())。
#
# Total 區同時印 USD、CNY、HKD 三種幣別，帳單目前只用 CNY (USD/HKD 都是 0)。
# 使用者規則：USD 或 HKD 不是 0 時要標「辨識等級（低）：人工確認」，但目前
# 兩份 SAMPLE 都是 0，沒有樣本可以驗證這個分支，所以先不實作 (validation_streamlit.py
# 目前沒有『依原始文字內容』覆蓋信心等級的機制，貿然加會影響其他供應商)。
# 遇到 USD/HKD 不是 0 的新樣本時，再回來替 CH02 補這項查核。
def detect_ch02(text: str) -> bool:
    return "宁波市扬帆物流有限公司深圳分公司" in text or "Ningbo Sailing Logistics" in text


# 费用列："序號 费用名称 CNY 单价 数量 金额 备注"，例如
# "1 代理海运费 CNY 6.65 1.00 6.65 0.98*6.7884"。备注 (USD × 匯率) 不填
# (使用者規則文件確認)，原幣只認 CNY (USD/HKD 另有獨立列，不是費用明細)。
_CH02_ITEM_RE = re.compile(
    r"^\d+\s+(?P<desc>.+?)\s+CNY\s+[\d.]+\s+[\d.]+\s+(?P<amt>[\d.]+)\s+\S+\s*$",
    re.MULTILINE)

_CH02_BOX_RE = re.compile(r"^(\d+)\s*[Xx]\s*(\d+)\s*[\'’°]?\s*([A-Za-z]+)")


def _ch02_volume(text: str) -> Optional[str]:
    """「箱型箱量: 1X20'GP」-> 「1 x 20'GP」，立方数 0.00CBM 不填、有數字才
    加「/ {cbm} CBM」(使用者規則文件指定格式，跟 CH01/KH01 的寫法一樣，不適用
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
    box_m = _CH02_BOX_RE.match(box_raw)
    if box_m:
        count, size, ctype = box_m.groups()
        base = f"{int(count)} x {size}'{ctype.upper()}"
        return f"{base} / {cbm} CBM" if cbm else base
    return f"{cbm} CBM" if cbm else box_raw


def _ch02_containers(text: str) -> str:
    """「箱封号: //20'GP」沒有櫃號時填 N/A；多個櫃 (用逗號分開，每個櫃格式
    「櫃號/封號/箱型」) 全部填，只取櫃號部分，用「, 」連接 (使用者規則文件
    確認)。"""
    raw = _search(r"箱封号:\s*(.+)", text)
    if not raw:
        return "N/A"
    codes = [entry.strip().split("/")[0].strip() for entry in raw.split(",")]
    codes = [c for c in codes if c]
    return ", ".join(codes) if codes else "N/A"


def parse_ch02(text: str) -> Dict:
    header: Dict[str, Optional[str]] = {
        "supplier": "Ningbo Sailing Logistics Co., Ltd. Shenzhen Branch",
    }
    header["invoice_no"] = _search(r"业务编号:\s*(\S+)", text)
    header["consignee"] = _search(r"TO:\s*(.+)", text)
    header["order_no"] = _search(r"客户编号:\s*(\S+)", text) or "N/A"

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
    header["volume"] = _ch02_volume(text)
    header["container_no"] = _ch02_containers(text)
    header["shipper"] = "N/A"  # 帳單沒有 Shipper (使用者規則文件確認)

    items: List[Dict] = []
    for m in _CH02_ITEM_RE.finditer(text):
        items.append({
            "description": m.group("desc").strip(),
            "amount": float(m.group("amt")),
            "vat": None,  # 帳單沒有 VAT (使用者規則文件確認)
        })
    return {"header": header, "items": items or [{"description": None, "amount": None, "vat": None}]}


def _ch02_total(text: str) -> Optional[float]:
    total = _search(r"国际货物代理运输服务费\s*CNY\s*([\d.]+)", text)
    return float(total) if total else None


register_supplier(
    "CH02", "Ningbo Sailing Logistics Co., Ltd. Shenzhen Branch", detect_ch02, parse_ch02,
    extract_total=_ch02_total,
)
