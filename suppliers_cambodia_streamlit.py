# -*- coding: utf-8 -*-
"""
suppliers_cambodia_streamlit.py
================================
柬埔寨供應商 (KH01~) 的 detect_xxx()/parse_xxx()，用 register_supplier()
註冊到 extract_utils_streamlit.SUPPLIER_REGISTRY。寫法仿照
suppliers_indonesia_streamlit.py / suppliers_vietnam_streamlit.py。

跟印尼/越南供應商共用 suppliers_common_streamlit.py 的工具函式。
"""

import re
from typing import Dict, List, Optional

from extract_utils_streamlit import register_supplier
from suppliers_common_streamlit import _search, _format_date_en_from_month_name


# ===========================================================================
# 供應商 KH01：ORIENTAL LOGISTICS & DISTRIBUTION (CAMBODIA) CO., LTD
# ===========================================================================
#
# 版面：高棉文與英文並列的 TAX INVOICE，高棉文字型缺字會變成亂碼
# (pdfplumber 讀出 (cid:NN))，只取英文標籤/數值。公司名稱本身只在
# logo 圖片裡 (文字層沒有)，固定填使用者確認的英文全名，不要從文字擷取。
# 幣別固定 USD (使用者 2025 規則文件確認)。
#
# 一份 PDF 可能有好幾張各自獨立的 TAX INVOICE (不同 TAX INV NO.)；同一張
# 可能跨兩頁 (Page: 1/2、2/2)，續頁沒有 HBL INFO/Container No，沿用第 1
# 頁 (見 _kh01_invoice_blocks())。Grand Total Charge 只印在最後一頁。

# 識別用的公司稅籙號碼 (Our VAT)，所有樣本一致，比高棉文公司名稱穩定。
_KH01_TAX_ID = "L001-103007369"


def detect_kh01(text: str) -> bool:
    return "TAX INVOICE" in text.upper() and _KH01_TAX_ID in text


def _kh01_num(value: Optional[str]):
    """'271.00'/'1,018' -> 數字 (整數時回傳 int)。"""
    if not value:
        return None
    try:
        num = float(value.replace(",", ""))
    except ValueError:
        return None
    return int(num) if num == int(num) else num


def _kh01_trim(value: Optional[str]) -> Optional[str]:
    """CBM 數字去掉多餘的小數尾數 0 ('26.100' -> '26.1'、'1.018' -> '1.018')。"""
    num = _kh01_num(value)
    if num is None:
        return None
    return f"{num:g}" if isinstance(num, float) else str(num)


# 一張 TAX INVOICE 的開頭一定有 "Page: N/M"，拿這個天然就存在的分頁點切開
# 整份 PDF 的文字 (不用另外註冊 page_text)。
_KH01_PAGE_RE = re.compile(r"(?=Page:\s*\d+\s*/\s*\d+)")
_KH01_TAX_INV_NO_RE = re.compile(r"TAX INV NO\.\s*:\s*(\S+)")
_KH01_GRAND_TOTAL_RE = re.compile(
    r"Grand Total Charge\s*:\s*([\d.,]+)\s+([\d.,]+)\s+([\d.,]+)")
# 費用列："名稱 數量 x 單位 USD 單價 USD 金額 VAT 含稅小計"，例如
# "IMPORT CLEARANCE 1.000 x SET USD 90.000 USD 90.00 9.00 99.00"、
# "THC FEE 3.640 x CBM USD 9.000 USD 32.76 3.28 36.04"。
# 名稱可能帶括號/連字號，例如 "DOCUMENT (B/L) FEE"、"X-RAY"；也可能大小寫
# 混用，例如 "EIB Fee"、"filing Fee" (2026-11-18)；也可能帶底線/單引號/小數點/
# 整段用括號包住，例如 "TK_CFS-CY"、"EXTRA TRUCKING CTNR 45'"、
# "TRUCKING FEE 2.5T"、"(EXWORK)" (2026-12-03)；也可能帶加號/逗號，且續行
# 片段可能以數字開頭 (換行被截斷後只留下櫃型/吨數)，例如 "EXTRA FUEL
# SURCHARGE 20'+40'"、"EXTRA FUEL SURCHARGE 1.5T/5T" (2026-12-09)。
_KH01_ITEM_RE = re.compile(
    r"^(?P<desc>[A-Za-z0-9(+][A-Za-z0-9 ()/\-_'.,+]*?)\s+(?P<qty>[\d.,]+)\s*x\s*(?P<unit>\S+)\s+"
    r"USD\s+(?P<price>[\d.,]+)\s+USD\s+(?P<amount>[\d.,]+)\s+"
    r"(?P<vat>[\d.,]+)\s+(?P<total>[\d.,]+)\s*$")
_KH01_HBL_RE = re.compile(r"HBL INFO:\s*(\S+)\s+(.+)")
_KH01_CONTAINER_RE = re.compile(r"Container No\s*:\s*([A-Z0-9]+)\s*//\s*([^;\n]+)")
_KH01_CBM_RE = re.compile(r"KGS\s+([\d,.]+)\s*CBM")
_KH01_FCL_RE = re.compile(r"^(\d+)X(\d+'?[A-Z]+)$")


def _kh01_match_items(block: str) -> List[Dict]:
    """逐行比對 _KH01_ITEM_RE。品名太長時帳單會印成兩行甚至三行 (最後一兩個
    字跟數字擠在同一行)，例如 "IMPORT CLEARANCE +\nTRUCKING FEE 1.000 x ..."、
    "CUSTOMS VALUATION\nPERMIT 1.000 x ..."，或三行的
    "TRUCKING FEE COMBINE\nWITH 36ROLLS , 7CTNS ,\n5CTNS 1.000 x ..."
    (2026-12-17 20SEA26100096.pdf 等 4 份)：比對到的那一行只抓到品名的最後
    一段，往前逐行接回去，直到遇到表頭、高棉文亂碼、空行、或另一筆已比對到
    的品項為止才停 (2026-12-04 先做了只接一行的版本，2026-12-17 擴充成可以
    接多行)。"""
    items = []
    lines = block.splitlines()
    for i, line in enumerate(lines):
        m = _KH01_ITEM_RE.match(line.strip())
        if not m:
            continue
        desc = m.group("desc").strip()
        prefix: List[str] = []
        j = i - 1
        while j >= 0:
            prev = lines[j].strip()
            if not prev:
                break
            is_header = "DESCRIPTION" in prev and "Total(USD)" in prev
            if is_header or "(cid:" in prev or _KH01_ITEM_RE.match(prev):
                break
            prefix.append(prev)
            j -= 1
        if prefix:
            desc = " ".join(reversed(prefix)) + " " + desc
        items.append({
            "description": desc,
            "amount": _kh01_num(m.group("amount")),
            "vat": _kh01_num(m.group("vat")),
        })
    return items


def _kh01_invoice_blocks(text: str) -> List[str]:
    """依 'TAX INV NO.' 把連續同號的頁面合併成一個區塊，這樣續頁 (沒有
    HBL INFO/Container No) 也能在合併後的區塊文字裡找到第 1 頁的值。
    月結彙總 PDF 偶爾會把同一張 "Page: 1/1" 發票整頁重複收錄兩次 (2026-12-17
    "09. INV ORIENTAL PP+SIH IN SEP-26.pdf" 26-14556)：不用整頁文字逐字比對
    (裁剪成小樣本後 pdfplumber 重新擷取的文字會有極小差異，逐字比對會失效)，
    改用結構訊號判斷——"Grand Total Charge" 只會印在一張發票的最後一頁；
    同發票號碼的區塊裡已經看過一次，又出現第二次，就是來源重複頁，略過整頁
    不疊加金額。
    重複的不一定緊接在後面：同一份 PDF 也會把一整批發票 (例如 11 張) 原封不動
    再收錄一次，中間夾著其他不重複的發票 (同一份檔案裡 26-14154~26-14164 那
    11 張整批重複，兩次出現中間還夾了 26-14552 等其他發票)。所以已經收尾的
    發票號碼也要記住；同一個號碼之後再出現、且那一頁本身就有 "Grand Total
    Charge" (代表是完整的一張)，一樣當重複頁整頁略過。"""
    pages = [p for p in _KH01_PAGE_RE.split(text) if p.strip()]
    if not pages:
        pages = [text]
    blocks: List[str] = []
    seen_nos: set = set()
    cur_no: Optional[str] = None
    buf: List[str] = []
    skipping = False
    for page in pages:
        m = _KH01_TAX_INV_NO_RE.search(page)
        no = m.group(1) if m else None
        if no and no != cur_no:
            if buf:
                blocks.append("\n".join(buf))
                if cur_no:
                    seen_nos.add(cur_no)
                buf = []
            skipping = no in seen_nos
            cur_no = no
        if skipping:
            continue
        if (no and no == cur_no and "Grand Total Charge" in page
                and any("Grand Total Charge" in p for p in buf)):
            continue
        buf.append(page)
    if not skipping and buf:
        blocks.append("\n".join(buf))
    return blocks


def _kh01_volume_bl_container(block: str):
    """回傳 (B/L NO., Volume, Container No.)。整櫃 (HBL INFO 帶 "1X40'HQ")
    寫「1 x 40'HQ / 26.1 CBM」；散貨只有 CBM 數字時寫「1.018 CBM」。"""
    m = _KH01_HBL_RE.search(block)
    bl_no = m.group(1) if m else None
    rest = m.group(2).strip() if m else ""
    cbm_m = _KH01_CBM_RE.search(block)
    cbm = _kh01_trim(cbm_m.group(1)) if cbm_m else None
    fcl_m = _KH01_FCL_RE.match(rest.split()[0]) if rest else None
    if fcl_m and cbm:
        volume = f"{int(fcl_m.group(1))} x {fcl_m.group(2)} / {cbm} CBM"
    elif cbm:
        volume = f"{cbm} CBM"
    else:
        volume = None
    container_m = _KH01_CONTAINER_RE.search(block)
    container = container_m.group(1) if container_m else None
    return bl_no, volume, container


def _parse_kh01_block(block: str) -> List[Dict]:
    no_m = _KH01_TAX_INV_NO_RE.search(block)
    date_m = re.search(r"/DATE\s*:\s*(\d{1,2})-([A-Za-z]{3})-(\d{4})", block)
    eta_m = re.search(r"ETA\s*:\s*(\d{1,2})-([A-Za-z]{3})-(\d{4})", block)
    mbl_m = re.search(r"MBL NO\s*:\s*(\S*)", block)
    consignee_m = re.search(r"^(.+?)\s+JOB NO\s*:\s*(\S+)", block, re.MULTILINE)
    # 用行首 "^:" 錨定，避免 \s* 跨行吃到更前面不相關的 ":" (例如 "Ex. RATE :")
    vessel_m = re.search(r"^:\s*([^\n:]+?)\s*$\n\s*VESSEL/VOYAGE", block, re.MULTILINE)
    port_m = re.search(r"^:\s*([^\n:]+?)\s*:\s*([^\n]+?)\s*$\n\s*FROM\s+DESTINATION", block, re.MULTILINE)
    bl_no, volume, container_no = _kh01_volume_bl_container(block)

    header = {
        "invoice_no": no_m.group(1) if no_m else None,
        "invoice_date": _format_date_en_from_month_name(*date_m.groups()) if date_m else None,
        "supplier": "ORIENTAL LOGISTICS & DISTRIBUTION (CAMBODIA) CO., LTD",
        "consignee": consignee_m.group(1).strip() if consignee_m else None,
        "order_no": consignee_m.group(2) if consignee_m else None,
        "arrive_date": _format_date_en_from_month_name(*eta_m.groups()) if eta_m else None,
        "onboard_date": "N/A",
        "bl_no": bl_no,
        "mbl_no": (mbl_m.group(1) if mbl_m and mbl_m.group(1) else "N/A"),
        "port_of_loading": port_m.group(1).strip() if port_m else None,
        "port_of_discharge": port_m.group(2).strip() if port_m else None,
        "volume": volume,
        "vessel": vessel_m.group(1).strip() if vessel_m else None,
        "container_no": container_no,
    }

    items = _kh01_match_items(block) or [{}]
    return [{**header, **it} for it in items]


def parse_kh01(text: str) -> Dict:
    rows = []
    for block in _kh01_invoice_blocks(text):
        rows.extend(_parse_kh01_block(block))
    return {"header": {}, "items": rows}


def _kh01_totals(text: str, which: str) -> Dict[str, float]:
    """{TAX INV NO.: 總額}；which='net' 取 Grand Total Charge 的 AMOUNT
    小計 (未稅)，which='gross' 取第 3 個數字 (含稅總額)。"""
    out: Dict[str, float] = {}
    for block in _kh01_invoice_blocks(text):
        no_m = _KH01_TAX_INV_NO_RE.search(block)
        total_m = _KH01_GRAND_TOTAL_RE.search(block)
        if no_m and total_m:
            out[no_m.group(1)] = _kh01_num(
                total_m.group(1) if which == "net" else total_m.group(3))
    return out


register_supplier(
    "KH01", "ORIENTAL LOGISTICS & DISTRIBUTION (CAMBODIA) CO., LTD",
    detect_kh01, parse_kh01,
    invoice_page=detect_kh01,  # 排除附件頁 (海關申報單/Packing List/提貨單等，2026-12-03)
    extract_total=lambda t: _kh01_totals(t, "net"),
    extract_grand_total=lambda t: _kh01_totals(t, "gross"),
)


# ===========================================================================
# 供應商 REIMBURSEMENT：同一家 (ORIENTAL LOGISTICS & DISTRIBUTION)，
# 另一種抬頭 "REIMBURSEMENT" 的單據 (2026-12-03)
# ===========================================================================
#
# 版面跟 KH01 的 TAX INVOICE 幾乎一樣 (同一個 Our VAT 稅籙號碼)，只是：
#   - 標題是 "REIMBURSEMENT"，不是 "TAX INVOICE"
#   - 發票號碼標籤是 "INVOICE NO :"，不是 "TAX INV NO. :"
#   - 空運版用 "HAWB INFO:"/"MAWB NO" (海運版本來就是 "HBL INFO:"/"MBL NO")，
#     沒有 CBM，只有計費重量 ("230.0-K CHARGE WEIGHT" -> "230 KG")
#   - 空運版沒有 VESSEL/VOYAGE，用 "FLIGHT NO : CX607" 當 Vessel 欄位
# 使用者 2026-12-03 確認：獨立歸類成 REIMBURSEMENT 資料夾，不要併入 KH01。
# 其他欄位/費用列格式跟 KH01 共用同一套規則 (_KH01_ITEM_RE、
# _KH01_GRAND_TOTAL_RE、_KH01_CBM_RE、_KH01_FCL_RE、_KH01_CONTAINER_RE)。

_REIMB_INVOICE_NO_RE = re.compile(r"INVOICE NO\s*:\s*(\S+)")
_REIMB_HBL_RE = re.compile(r"H(?:BL|AWB) INFO:\s*(\S+)\s+(.+)")
_REIMB_MBL_RE = re.compile(r"M(?:BL|AWB) NO\s*:\s*(\S*)")
_REIMB_FLIGHT_RE = re.compile(r"FLIGHT NO\s*:\s*(\S+)")
_REIMB_CHARGE_WEIGHT_RE = re.compile(r"([\d,.]+)-K\s*CHARGE WEIGHT")


def detect_reimbursement(text: str) -> bool:
    return "REIMBURSEMENT" in text.upper() and _KH01_TAX_ID in text


def _reimb_invoice_blocks(text: str) -> List[str]:
    """跟 _kh01_invoice_blocks() 一樣，只是用 'INVOICE NO :' 當分組依據。"""
    pages = [p for p in _KH01_PAGE_RE.split(text) if p.strip()]
    if not pages:
        pages = [text]
    blocks: List[str] = []
    cur_no: Optional[str] = None
    buf: List[str] = []
    for page in pages:
        m = _REIMB_INVOICE_NO_RE.search(page)
        no = m.group(1) if m else None
        if no and no != cur_no and buf:
            blocks.append("\n".join(buf))
            buf = []
        cur_no = no or cur_no
        buf.append(page)
    if buf:
        blocks.append("\n".join(buf))
    return blocks


def _reimb_volume_bl_container(block: str):
    """跟 _kh01_volume_bl_container() 一樣，多支援空運：沒有 CBM 時改用
    計費重量 ("230.0-K CHARGE WEIGHT" -> "230 KG")。"""
    m = _REIMB_HBL_RE.search(block)
    bl_no = m.group(1) if m else None
    rest = m.group(2).strip() if m else ""
    cbm_m = _KH01_CBM_RE.search(block)
    cbm = _kh01_trim(cbm_m.group(1)) if cbm_m else None
    fcl_m = _KH01_FCL_RE.match(rest.split()[0]) if rest else None
    if fcl_m and cbm:
        volume = f"{int(fcl_m.group(1))} x {fcl_m.group(2)} / {cbm} CBM"
    elif cbm:
        volume = f"{cbm} CBM"
    else:
        weight_m = _REIMB_CHARGE_WEIGHT_RE.search(block)
        volume = f"{_kh01_trim(weight_m.group(1))} KG" if weight_m else None
    container_m = _KH01_CONTAINER_RE.search(block)
    container = container_m.group(1) if container_m else None
    return bl_no, volume, container


def _parse_reimb_block(block: str) -> List[Dict]:
    no_m = _REIMB_INVOICE_NO_RE.search(block)
    date_m = re.search(r"/DATE\s*:\s*(\d{1,2})-([A-Za-z]{3})-(\d{4})", block)
    eta_m = re.search(r"ETA\s*:\s*(\d{1,2})-([A-Za-z]{3})-(\d{4})", block)
    mbl_m = _REIMB_MBL_RE.search(block)
    consignee_m = re.search(r"^(.+?)\s+JOB NO\s*:\s*(\S+)", block, re.MULTILINE)
    vessel_m = re.search(r"^:\s*([^\n:]+?)\s*$\n\s*VESSEL/VOYAGE", block, re.MULTILINE)
    port_m = re.search(r"^:\s*([^\n:]+?)\s*:\s*([^\n]+?)\s*$\n\s*FROM\s+DESTINATION", block, re.MULTILINE)
    bl_no, volume, container_no = _reimb_volume_bl_container(block)
    vessel = vessel_m.group(1).strip() if vessel_m else None
    if not vessel:
        flight_m = _REIMB_FLIGHT_RE.search(block)
        vessel = flight_m.group(1) if flight_m else None

    header = {
        "invoice_no": no_m.group(1) if no_m else None,
        "invoice_date": _format_date_en_from_month_name(*date_m.groups()) if date_m else None,
        "supplier": "ORIENTAL LOGISTICS & DISTRIBUTION (CAMBODIA) CO., LTD",
        "consignee": consignee_m.group(1).strip() if consignee_m else None,
        "order_no": consignee_m.group(2) if consignee_m else None,
        "arrive_date": _format_date_en_from_month_name(*eta_m.groups()) if eta_m else None,
        "onboard_date": "N/A",
        "bl_no": bl_no,
        "mbl_no": (mbl_m.group(1) if mbl_m and mbl_m.group(1) else "N/A"),
        "port_of_loading": port_m.group(1).strip() if port_m else None,
        "port_of_discharge": port_m.group(2).strip() if port_m else None,
        "volume": volume,
        "vessel": vessel,
        "container_no": container_no,
    }

    items = _kh01_match_items(block) or [{}]
    return [{**header, **it} for it in items]


def parse_reimbursement(text: str) -> Dict:
    rows = []
    for block in _reimb_invoice_blocks(text):
        rows.extend(_parse_reimb_block(block))
    return {"header": {}, "items": rows}


def _reimb_totals(text: str, which: str) -> Dict[str, float]:
    out: Dict[str, float] = {}
    for block in _reimb_invoice_blocks(text):
        no_m = _REIMB_INVOICE_NO_RE.search(block)
        total_m = _KH01_GRAND_TOTAL_RE.search(block)
        if no_m and total_m:
            out[no_m.group(1)] = _kh01_num(
                total_m.group(1) if which == "net" else total_m.group(3))
    return out


register_supplier(
    "REIMBURSEMENT", "ORIENTAL LOGISTICS & DISTRIBUTION (CAMBODIA) CO., LTD",
    detect_reimbursement, parse_reimbursement,
    invoice_page=detect_reimbursement,
    extract_total=lambda t: _reimb_totals(t, "net"),
    extract_grand_total=lambda t: _reimb_totals(t, "gross"),
)
