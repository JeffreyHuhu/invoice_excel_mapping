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
from typing import Dict, List, Optional

from extract_utils_streamlit import (
    register_supplier, extract_pages_from_pdf, _scanned_page_indexes, _ocr_page_with_psm,
    _page_balances, _page_header_complete, _choose_page_variant, SUPPLIER_REGISTRY,
)
from suppliers_common_streamlit import _search, _format_date_en_from_month_name, _format_date_en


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
