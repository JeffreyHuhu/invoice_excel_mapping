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

from extract_utils_streamlit import (
    register_supplier, extract_pages_from_pdf, _scanned_page_indexes, _ocr_page_with_psm,
    _page_balances, _page_header_complete, _choose_page_variant, SUPPLIER_REGISTRY, limited_pages,
)
from suppliers_common_streamlit import (
    _search, _format_date_en_from_month_name, _format_date_en, _dsv_parse_date,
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
    total = _search(r"价税合计（小写）[¥￥]\s*([\d.]+)", text) or _search(r"价税合计\(小写\)[¥￥]\s*([\d.]+)", text)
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
_CH11_ITEM_RE = re.compile(
    r"^(?:SUM|\d+)\s+(?P<desc>.+?)\s+[\d.]+\s+\S+\s+CNY\s+[\d.]+\s+[\d.]+\s+(?P<amt>[\d.]+)\s*$",
    re.MULTILINE)
_CH11_VAT_RE = re.compile(r"^6%\s*值\s*([\d.]+)\s*$", re.MULTILINE)
_CH11_PKG_RE = re.compile(
    r"Total Packages:\s*(\S+)\s+Weight\s*:\s*(\S+)\s+Volume\s*:\s*(\S+)")
_CH11_CONTAINER_RE = re.compile(r"\b([A-Z]{4}\d{7})\b")


def parse_ch11(text: str) -> Dict:
    if "马士基物流" in text and "开票日期" in text:
        return _parse_ch11_vat_invoice(text)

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

        for item_m in _CH11_ITEM_RE.finditer(block):
            desc = item_m.group("desc").strip()
            desc = _CH11_KNOWN_DESC.get(desc, desc)
            item = {"description": desc, "amount": float(item_m.group("amt")), "vat": None}
            item.update(overrides)
            items.append(item)
        vat_m = _CH11_VAT_RE.search(block)
        if vat_m:
            item = {"description": "6% 增值税", "amount": None, "vat": float(vat_m.group(1))}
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


def _ch11_grand_total(text: str) -> Optional[float]:
    if "马士基物流" in text and "开票日期" in text:
        return china_vat_invoice_grand_total(text)
    return _search(r"Amount Due\s+([\d.]+)", text) and float(_search(r"Amount Due\s+([\d.]+)", text))


register_supplier(
    "CH11", "马士基物流（上海）有限公司", detect_ch11, parse_ch11,
    extract_grand_total=_ch11_grand_total,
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
_CH20_NUM_RE = r"[\d,]+(?:\.\d+)?"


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
_CH20_SZ_ITEM_RE = re.compile(
    rf"^(?P<desc>.+?)\s+{_CH20_NUM_RE}\s+\S+\s+{_CH20_NUM_RE}\s+CNY\s+(?P<amt>{_CH20_NUM_RE})\s*$",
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
        items.append({"description": desc, "amount": float(m.group("amt").replace(",", "")), "vat": None})
    return {"header": header, "items": items or [{"description": None, "amount": None, "vat": None}]}


def _ch20_sz_grand_total(text: str) -> Optional[float]:
    total = _search(r"Total CNY\s+([\d,]+\.?\d*)", text)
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
_CH20_HK_ITEM_RE = re.compile(
    rf"^(?P<desc>.+?)\s+HKD\s+{_CH20_NUM_RE}\s+\S+\s+{_CH20_NUM_RE}\s+\S+\s+{_CH20_NUM_RE}\s+(?P<amt>{_CH20_NUM_RE})\s*$",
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
    total = _search(r"HKD\s+([\d,]+\.\d+)\s*\n\s*Say:", text)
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
    for _name, rows in book.sheets:
        items, _total = _ch23_parse_sheet(rows)
        if not items:
            continue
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
        if len(invoice_nos) != 1:
            continue  # 同一張工作表混了好幾個發票號碼，沒有單一發票可對應合計欄 (見上方說明)
        entries.append({"invoice_no": next(iter(invoice_nos)), "sheet": name, "total": total})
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
        "consignee": "N/A", "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "port_of_discharge": "N/A",
        "volume": "N/A", "vessel": "N/A", "container_no": "N/A", "shipper": "N/A",
    }


# ---- 格式 B：PDF「内贸出货对账单」-------------------------------------
# 只認「車牌 車型 [金額1] 金額2」同一行：車牌＝1 個中文字＋英文字母＋
# 4~6 位英數 (例：辽BN6560／鲁H94R44／皖KX6078)，車型＝「N吨车」。
_CH25_PLATE_ITEM_RE = re.compile(
    r"(?P<plate>[\u4e00-\u9fff][A-Z][A-Z0-9]{4,6})\s+(?P<vtype>\d+吨车)\s+"
    r"(?P<amt1>[\d,]+\.\d{2})(?:\s+(?P<amt2>[\d,]+\.\d{2}))?")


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
    return items


def _ch25_pdf_statement_total(text: str) -> Optional[float]:
    return _ch25_num(_search(r"合\s*计\s*([\d,]+\.\d{2})", text))


def _parse_ch25_pdf_statement(text: str) -> Dict:
    items = _ch25_pdf_statement_items(text) or [{"description": None, "amount": None, "vessel": None}]
    header = _ch25_default_header()
    return {"header": {}, "items": [{**header, **it} for it in items]}


# ---- 格式 C：电子发票 (普通发票)，免税 -----------------------------------
# 跟 CH10/CH22 共用 china_vat_invoice_item_re 不同：稅率「免税」、稅額
# 「***」都是文字不是數字，共用 regex 吃不到；這裡額外接住這個分支，
# VAT 固定 None。
_CH25_VAT_EXEMPT_ITEM_RE = re.compile(
    r"^(?P<desc>\*.+?)\s+\S{1,6}\s+-?[\d.]+\s+-?[\d.]+\s+(?P<amt>-?[\d.]+)\s+免税\s+\*+\s*$")


def _ch25_vat_invoice_item(text: str) -> Optional[Dict]:
    lines = [l.strip() for l in text.split("\n")]
    for i, line in enumerate(lines):
        if not line.startswith("*"):
            continue
        m = _CH25_VAT_EXEMPT_ITEM_RE.match(line)
        if m:
            desc = m.group("desc").strip()
            if i + 1 < len(lines):
                nxt = lines[i + 1]
                if nxt and not re.search(r"\d", nxt) and not nxt.startswith(_CHINA_VAT_INVOICE_STOP_PREFIXES):
                    desc += nxt
            return {"description": desc, "amount": float(m.group("amt")), "vat": None}
    return None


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
    item = _ch25_vat_invoice_item(text) or {"description": None, "amount": None, "vat": None}
    return {"header": {}, "items": [{**merged, **item}]}


def parse_ch25(text: str) -> Dict:
    if "电子发票" in text or "电⼦发票" in text:
        return _parse_ch25_vat_invoice(text)
    return _parse_ch25_pdf_statement(text)


def _ch25_extract_total(text: str) -> Optional[float]:
    if "电子发票" in text or "电⼦发票" in text:
        return china_vat_invoice_grand_total(text)
    return _ch25_pdf_statement_total(text)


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
        bl = _ch25_xls_cell(row, cols["bl"])
        if bl:
            current_bl = str(bl).strip()
        ship_date = _ch25_xls_cell(row, cols.get("ship_date"))
        if ship_date:
            current_date = _ch25_xls_onboard_date(ship_date) or current_date
        plate = _ch25_xls_cell(row, cols["plate"])
        if not plate:
            continue  # 只有 P.O／數量、沒有車牌的列不轉 (見檔案開頭說明)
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
                "vessel": str(plate).strip(),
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
    extract_total=_ch25_extract_total,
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


def detect_ch26(text: str) -> bool:
    return _CH26_SUPPLIER in text


def _ch26_default_header() -> Dict:
    return {
        "invoice_no": "N/A", "invoice_date": "N/A", "supplier": _CH26_SUPPLIER,
        "consignee": "N/A", "order_no": "N/A", "arrive_date": "N/A", "onboard_date": "N/A",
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


_CH26_TEXT_FEE_RE = re.compile(r"([\d,]+\.?\d*)\s*$")
_CH26_TEXT_PLATE_RE = re.compile(r"[\u4e00-\u9fff][A-Z][A-Z0-9]{4,6}")


def _ch26_text_fee_item(text: str) -> Optional[Dict]:
    """表尾文字費用列 (例「12月29日赣CC1543压车一天，补压车费500」)：A 欄
    文字含「费」且以數字結尾才轉 1 列，Description 照抄原文，AMOUNT 取結尾
    數字，Vessel 取文字內的車牌 (抓不到就 N/A)。"""
    if "费" not in text:
        return None
    m = _CH26_TEXT_FEE_RE.search(text)
    if not m:
        return None
    amount = _ch25_num(m.group(1))
    if amount is None:
        return None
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
    return any(n in text for n in _CH01_NAMES)


def detect_ch02(text: str) -> bool:
    return any(n in text for n in _CH02_NAMES)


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

register_supplier(
    "CH02", _CH02_SUPPLIER,
    detect_ch02, None,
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
    extract_total=_ch03_total,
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
# 表頭欄名可能錯位 (新版多一欄「燃油附加費」、舊版多一個空白欄)，一律用
# 欄名掃描定位，不依賴固定欄位索引。車牌欄 (新版才有) 沒有表頭文字，固定
# 在兩個「備注」欄之後 1 欄。
_CH04_A_COLS = ("日期", "始發地", "目的地", "名稱", "箱數", "雙數", "運費", "卸貨费", "接駁費", "燃油附加費")


def _ch04_a_header_cols(header_row: list):
    cols: Dict[str, int] = {}
    note_idxs: List[int] = []
    for idx, val in enumerate(header_row):
        name = str(val).strip() if val not in (None, "") else ""
        if not name:
            continue
        if name == "備注":
            note_idxs.append(idx)
        elif name in _CH04_A_COLS and name not in cols:
            cols[name] = idx
    if "日期" not in cols or "運費" not in cols:
        return None
    return cols, note_idxs


def _ch04_a_is_footer(first_cell) -> bool:
    text = str(first_cell or "").strip()
    return text.startswith("合計") or text == "稅金合計" or ("請款" in text and "合計" in text)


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
    fee_cols = [n for n in ("運費", "卸貨费", "接駁費", "燃油附加費") if n in cols]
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


def _ch04_b_parse_detail_sheet(rows: list, job_map: Dict, invoice_date: str) -> List[Dict]:
    items: List[Dict] = []
    i, n = 0, len(rows)
    while i < n:
        row = rows[i]
        if not row or str(row[0] or "").strip() != _CH04_B_BLOCK_START:
            i += 1
            continue
        dec_no_raw = _ch26_cell(row, 1)
        dec_key = re.sub(r"\s+", "", str(dec_no_raw or ""))
        l2 = rows[i + 1] if i + 1 < n else []
        l3 = rows[i + 2] if i + 2 < n else []
        l4 = rows[i + 3] if i + 3 < n else []
        l5 = rows[i + 4] if i + 4 < n else []
        awb = _ch26_cell(l2, 1)
        dest = _ch26_cell(l2, 3)
        mbl = _ch26_cell(l3, 1)
        origin = _ch26_cell(l3, 3)
        # 舊版「箱数/重量/体积」標籤後面多 1 個空白欄，值落在欄位 6 不是 5；
        # 新版沒有多的空白欄，值在欄位 5。兩種都接住。
        boxes = _ch26_cell(l3, 5) or _ch26_cell(l3, 6)
        vessel = _ch26_cell(l4, 1)
        weight = _ch26_cell(l4, 5) or _ch26_cell(l4, 6)
        cargo_vol = _ch26_cell(l5, 5) or _ch26_cell(l5, 6)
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


# ---- 格式 C：上高出口請款明細 ------------------------------------------
# 只轉「上高」工作表。序號/裝貨日期/車牌號碼/起運地/目的地/報價/超兩地
# 卸貨/稅額/排櫃單號是整個車次的合併儲存格 (只在車次第 1 列有值)；
# SD文件/CBM/總雙數每一小列各自獨立，要加總成這個車次的 Volume。運費請款
# 發票號碼只在檔案第 1 個車次的第 1 列可能有值，其餘車次固定 N/A (不是
# 整份檔案共用值，也不跨車次 carry)。
# ============================================================

_CH04_C_PERIOD_RE = re.compile(r"\((\d{4})年(\d{1,2})月(\d{1,2})日-(\d{4})年(\d{1,2})月(\d{1,2})日\)")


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
                "quote": _ch25_num(_ch26_cell(row, 6)), "extra": _ch25_num(_ch26_cell(row, 7)),
                "tax": _ch25_num(_ch26_cell(row, 8)), "bl_no": _ch26_cell(row, 11),
                "origin": _ch26_cell(row, 4), "dest": _ch26_cell(row, 5),
                "invoice_no": _ch26_cell(row, 17) if len(row) > 17 else None,
                "cbm": 0.0, "pairs": 0.0,
            }
        if block is None:
            continue
        cbm = _ch25_num(_ch26_cell(row, 14)) if len(row) > 14 else None
        pairs = _ch25_num(_ch26_cell(row, 15)) if len(row) > 15 else None
        if cbm:
            block["cbm"] += cbm
        if pairs:
            block["pairs"] += pairs
    if block:
        items.extend(_ch04_c_finish_block(block, invoice_date))
    return items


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
    sheet_parse=parse_ch04_sheets,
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
    nospace = re.sub(r"\s+", "", text.upper()).replace("\u2019", "'")
    return "TRANSWAGONINT'L(HK)" in nospace


# --- 格式 1「請款明細匯總表」：PDF (一頁多列) ----------------------------

_CH05U_F1_MAIN_RE = re.compile(
    r"^(?P<date>\d{4}/\d{1,2}/\d{1,2})\s+(?P<bl>\S+)\s+(?P<invno>\S+)\s+(?P<amount>[\d.]+)\s+"
    r"(?:(?P<inline>\d{6,})\s+)?[A-Za-z][A-Za-z ]*$"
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
        if m.group("inline"):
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
    "DOCFEE": "DOC FEE",
    "CUSTOMS": "CUSTOMS",
    "INSPECTION": "INSPECTION",
    "TRUCKING": "TRUCKING",
}
# 這份 PDF 字型把英文詞組間距壓成 0，pdfplumber 讀出來黏在一起；已知的船名/
# 出貨方/港口照常見寫法補回空白 (只有這些值時用，不是通用規則)
_CH05U_F2_KNOWN_FIX = {
    "POUCHENVIETNAMENTERPRISELTD.": "POU CHEN VIETNAM ENTERPRISE LTD.",
    "STARSHIPDRACOV.2501N": "STARSHIP DRACO V.2501N",
    "HOCHIMINH(VIETNAM)": "HOCHIMINH (VIETNAM)",
    "HONGKONG(CHINA)": "HONG KONG(CHINA)",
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
_CH05U_F2_TOTAL_RE = re.compile(r"TOTALAMOUNT\s*US\$?\s*([\d.]+)")


def _ch05u_f2_fix(value: str) -> str:
    return _CH05U_F2_KNOWN_FIX.get(value.upper(), value)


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
            {"description": "發票金額", "amount": round(amount, 2), "vat": None}
        ]})
    return groups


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
        if "OCEAN FREIGHT" in cells and ("FILE NO." in cells or "Invoice NO." in cells):
            return i, cells
    return None, None


def _ch05u_f3_invoice_meta(rows: List[list]):
    invoice_no, invoice_date = "N/A", "N/A"
    for row in rows[:10]:
        for cell in row:
            if not isinstance(cell, str):
                continue
            m = re.search(r"INVOICE NO\.?:\s*(\S+)", cell, re.I)
            if m:
                invoice_no = m.group(1).strip()
            m2 = re.search(r"Date:\s*(\d{4})\.(\d{1,2})\.(\d{1,2})", cell)
            if m2:
                invoice_date = _format_date_en(m2.group(3), m2.group(2), m2.group(1))
    return invoice_no, invoice_date


def _ch05u_f3_statement_items(rows: List[list]) -> List[Dict]:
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
        ocean = _ch25_num(_ch26_cell(row, idx.get("OCEAN FREIGHT")))
        local = _ch25_num(_ch26_cell(row, idx.get("LOCAL CHARGES")))
        if ocean:
            items.append({"description": "OCEAN FREIGHT", "amount": round(ocean, 2), "vat": None, **common})
        if local:
            items.append({"description": "LOCAL CHARGES", "amount": round(local, 2), "vat": None, **common})
    return items


def _ch05u_f3_excel(book) -> List[Dict]:
    groups = []
    pending_statement = None
    for _, rows in book.sheets:
        kind = _ch05u_f3_sheet_kind(rows)
        if kind == "statement":
            pending_statement = rows
        elif kind == "invoice" and pending_statement is not None:
            invoice_no, invoice_date = _ch05u_f3_invoice_meta(rows)
            items = _ch05u_f3_statement_items(pending_statement)
            if items:
                header = _ch05u_default_header(
                    consignee=_CH05U_F3_CONSIGNEE, invoice_no=invoice_no, invoice_date=invoice_date,
                )
                groups.append({"header": header, "items": items})
            pending_statement = None
    return groups


def parse_ch05_usd_sheets(book) -> List[Dict]:
    if any(_ch05u_f3_sheet_kind(rows) == "statement" for _, rows in book.sheets):
        return _ch05u_f3_excel(book)
    groups = []
    for name, rows in book.sheets:
        groups.extend(_ch05u_f1_excel_sheet(name, rows))
    return groups


register_supplier(
    "CH05_USD", _CH05U_SUPPLIER,
    detect_ch05_usd, parse_ch05_usd,
    extract_total=_ch05u_total,
    sheet_parse=parse_ch05_usd_sheets,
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
        elif name.endswith("費") or name.endswith("费"):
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


def _ch06_parse_sheet(rows: List[list]) -> Optional[Dict]:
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
                    "vessel": cur["vessel"],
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
                })

    if not items:
        return None
    return {"header": _ch06_default_header(consignee=consignee), "items": items}


def parse_ch06_sheets(book) -> List[Dict]:
    groups = []
    for _, rows in book.sheets:
        parsed = _ch06_parse_sheet(rows)
        if parsed:
            groups.append(parsed)
    return groups


register_supplier(
    "CH06_HKD", _CH06_SUPPLIER,
    detect_ch06, None,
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


def _ch09_parse_sheet(rows: List[list]) -> Optional[Dict]:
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
        })
    if not items:
        return None
    return {"header": _ch09_default_header(consignee=consignee), "items": items}


def parse_ch09_sheets(book) -> List[Dict]:
    groups = []
    for _, rows in book.sheets:
        parsed = _ch09_parse_sheet(rows)
        if parsed:
            groups.append(parsed)
    return groups


register_supplier(
    "CH09_USD", _CH09_SUPPLIER,
    detect_ch09_usd, None,
    sheet_parse=parse_ch09_sheets,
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


register_supplier(
    "CH15", _CH15_SUPPLIER,
    detect_ch15, None,
    sheet_parse=parse_ch15_sheets,
)
