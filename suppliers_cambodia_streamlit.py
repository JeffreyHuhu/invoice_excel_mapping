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
from suppliers_common_streamlit import (
    _search, _format_date_en_from_month_name, _format_date_en,
    _vn_text, _vn_num, _vn_cell)


# ===========================================================================
# 供應商 KH01_OPL_USD：ORIENTAL LOGISTICS & DISTRIBUTION (CAMBODIA) CO., LTD
# ===========================================================================
#
# 版面：高棉文與英文並列，高棉文字型缺字會變成亂碼 (pdfplumber 讀出
# (cid:NN))，只取英文標籤/數值。公司名稱本身只在 logo 圖片裡 (文字層沒有)，
# 固定填使用者確認的英文全名，不要從文字擷取。幣別固定 USD。
#
# 一份 PDF 可能混合好幾張發票：抬頭 "TAX INVOICE" (發票號碼標籤
# "TAX INV NO. :") 和抬頭 "REIMBURSEMENT" (發票號碼標籤 "INVOICE NO :"，
# 格式 R26-xxxx，VAT 固定 0、常跟同一筆貨的 TAX INVOICE 放在同一個 PDF)
# 原本各自獨立註冊，2026-12-25 改成同一個供應商合併處理 (兩種抬頭版面幾乎
# 一樣，只是標籤跟稅率不同)。同一張發票可能跨兩頁 (Page: 1/2、2/2)，續頁
# 沒有 HBL INFO/Container No，沿用第 1 頁。Grand Total Charge 只印在最後
# 一頁。
#
# 運輸方式三種：
#   - 海運進口：有 ETA，到達日=ETA，開船日=N/A；HBL INFO:/MBL NO/CBM
#   - 海運出口：有 ETD，開船日=ETD，到達日=N/A；同上
#   - 空運 (進/出口皆有)：沒有 VESSEL/VOYAGE，改用 "FLIGHT NO :"/
#     "FLIGHT DATE : M/D/YYYY"(開船日)；HAWB INFO:/MAWB NO/計費重量；
#     一份 PDF 可能同時有兩張 TAX INVOICE (當地費用 10%、AIR FREIGHT 0%)

# 識別用的公司稅籙號碼 (Our VAT)，所有樣本一致，比高棉文公司名稱穩定。
_KH01_TAX_ID = "L001-103007369"


def detect_kh01_opl_usd(text: str) -> bool:
    upper = text.upper()
    return ("TAX INVOICE" in upper or "REIMBURSEMENT" in upper) and _KH01_TAX_ID in text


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
    """CBM/重量數字去掉多餘的小數尾數 0 ('26.100' -> '26.1'、'1.018' -> '1.018')。"""
    num = _kh01_num(value)
    if num is None:
        return None
    return f"{num:g}" if isinstance(num, float) else str(num)


# 一張發票的開頭一定有 "Page: N/M"，拿這個天然就存在的分頁點切開整份 PDF
# 的文字 (不用另外註冊 page_text)。
_KH01_PAGE_RE = re.compile(r"(?=Page:\s*\d+\s*/\s*\d+)")
_KH01_TAX_INV_NO_RE = re.compile(r"TAX INV NO\.\s*:\s*(\S+)")
_KH01_REIMB_NO_RE = re.compile(r"INVOICE NO\s*:\s*(\S+)")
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
_CID_TOKEN_RE = re.compile(r"\(cid:\d+\)")
# 海運用 "HBL INFO:"、空運用 "HAWB INFO:"；MBL/MAWB 同理。
_KH01_HBL_RE = re.compile(r"H(?:BL|AWB) INFO:\s*(\S+)\s+(.+)")
_KH01_MBL_RE = re.compile(r"M(?:BL|AWB) NO\s*:\s*(\S*)")
_KH01_FLIGHT_NO_RE = re.compile(r"FLIGHT NO\s*:\s*(\S+)")
_KH01_FLIGHT_DATE_RE = re.compile(r"FLIGHT DATE\s*:\s*(\d{1,2})/(\d{1,2})/(\d{4})")
# "Container No:" 後面可能列好幾個貨櫃號碼，每個各自一行，直到遇到件數/
# 重量/CBM 那一行或 "DESC:" 才算結束 (2026-12-25 新增多貨櫃支援)。
_KH01_CONTAINER_BLOCK_RE = re.compile(
    r"Container No\s*:(.*?)(?:\n[\d,]+\s*(?:CARTON|BOX|PALLET|PACKAGE)|\nDESC:)", re.DOTALL)
_KH01_CONTAINER_ID_RE = re.compile(r"[A-Z]{4}\d{6,7}")
_KH01_CBM_RE = re.compile(r"KGS\s+([\d,.]+)\s*CBM")
_KH01_PACKAGE_RE = re.compile(r"(\d+)\s*PACKAGE\(S\)")
_KH01_CHARGE_WEIGHT_RE = re.compile(r"([\d,.]+)-K\s*CHARGE WEIGHT")
# HBL INFO 第 2 欄的櫃型，可能不只一段 (分號相接)，例如 "1X20'GP;1X40'HQ"。
_KH01_FCL_TOKEN_RE = re.compile(r"(\d+)X(\d+'?[A-Z]+)")


def _kh01_invoice_no(page: str) -> Optional[str]:
    """TAX INVOICE 用 'TAX INV NO.'，REIMBURSEMENT 用 'INVOICE NO'。"""
    m = _KH01_TAX_INV_NO_RE.search(page)
    if m:
        return m.group(1)
    m = _KH01_REIMB_NO_RE.search(page)
    return m.group(1) if m else None


def _kh01_match_items(block: str) -> List[Dict]:
    """逐行比對 _KH01_ITEM_RE。品名太長時帳單會印成兩行甚至三行 (最後一兩個
    字跟數字擠在同一行)，例如 "IMPORT CLEARANCE +\nTRUCKING FEE 1.000 x ..."、
    "CUSTOMS VALUATION\nPERMIT 1.000 x ..."，或三行的
    "TRUCKING FEE COMBINE\nWITH 36ROLLS , 7CTNS ,\n5CTNS 1.000 x ..."
    (2026-12-17 20SEA26100096.pdf 等 4 份)：比對到的那一行只抓到品名的最後
    一段，往前逐行接回去，直到遇到表頭、高棉文亂碼、空行、或另一筆已比對到
    的品項為止才停 (2026-12-04 先做了只接一行的版本，2026-12-17 擴充成可以
    接多行)。高棉文那一行偶爾混了一個殘留的英文/符號字元 (例如 "GATE FEE"
    前一行拿掉 (cid:NN) 後還留一個 "/"，EXPORT 26-15459.pdf R26-8400)：
    這種殘字要接回去，不能整行當亂碼丟掉 (2026-12-25)。"""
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
            if is_header or _KH01_ITEM_RE.match(prev):
                break
            if "(cid:" in prev:
                residual = _CID_TOKEN_RE.sub("", prev)
                residual = re.sub(r"[^\x00-\x7F]+", "", residual).strip()
                if not residual:
                    break
                prefix.append(residual)
                j -= 1
                continue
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
    """依發票號碼 (TAX INV NO. 或 REIMBURSEMENT 的 INVOICE NO) 把連續同號的
    頁面合併成一個區塊，這樣續頁 (沒有 HBL INFO/Container No) 也能在合併後
    的區塊文字裡找到第 1 頁的值。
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
        no = _kh01_invoice_no(page)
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


def _kh01_fcl_label(hbl_rest: str) -> Optional[str]:
    """HBL/HAWB INFO 第 2 欄第 1 個詞轉成櫃型標示，支援分號接多種櫃型
    ('1X20'GP;1X40'HQ' -> "1 x 20'GP + 1 x 40'HQ")。沒有這種格式 (散貨/
    空運) 時回傳 None。"""
    if not hbl_rest:
        return None
    first = hbl_rest.split()[0]
    tokens = _KH01_FCL_TOKEN_RE.findall(first)
    if not tokens:
        return None
    return " + ".join(f"{int(n)} x {t}" for n, t in tokens)


def _kh01_volume(block: str, hbl_rest: str) -> Optional[str]:
    """整櫃 (海運) 寫「1 x 40'HQ / 26.1 CBM」；散貨只有 CBM 數字時寫
    「1.018 CBM」；空運有件數時寫「14 PACKAGE(S) / 661.0 KG (CHARGE
    WEIGHT)」(重量照帳單印的位數，不去尾數0)；空運沒有件數 (只有單一計費
    重量) 時寫「230 KG」(去尾數0，沿用舊版 REIMBURSEMENT 單一重量的寫法)。"""
    cbm_m = _KH01_CBM_RE.search(block)
    cbm = _kh01_trim(cbm_m.group(1)) if cbm_m else None
    fcl_label = _kh01_fcl_label(hbl_rest)
    if fcl_label and cbm:
        return f"{fcl_label} / {cbm} CBM"
    if cbm:
        return f"{cbm} CBM"
    pkg_m = _KH01_PACKAGE_RE.search(block)
    weight_m = _KH01_CHARGE_WEIGHT_RE.search(block)
    if pkg_m and weight_m:
        return f"{pkg_m.group(1)} PACKAGE(S) / {weight_m.group(1)} KG (CHARGE WEIGHT)"
    if weight_m:
        return f"{_kh01_trim(weight_m.group(1))} KG"
    return None


def _kh01_container_no(block: str) -> str:
    """貨櫃號碼可能不只一個 (每行一個)，用 ", " 接起來；沒有貨櫃資訊 (空運、
    或陸運 "Container No:////;" 沒有真實號碼) 時回傳 "N/A"。"""
    m = _KH01_CONTAINER_BLOCK_RE.search(block)
    if not m:
        return "N/A"
    ids = _KH01_CONTAINER_ID_RE.findall(m.group(1))
    return ", ".join(ids) if ids else "N/A"


def _kh01_ports(block: str):
    """回傳 (啟運港, 目的港)。目的港字串太長時會換行印成 2~3 段，例如
    "FOS-SUR-MER,BOUCHER DU" 先印在 VESSEL/VOYAGE 那一行的行尾，
    ": PHNOM PENH :" 那一行目的港留空，最後一段 "RHONE" 接在
    "FROM DESTINATION" 行尾 (2026-12-25 EXPORT 26-15459.pdf)：目的港欄位
    空白時，往前一行抓殘留的英文片段當開頭，再接上 "FROM DESTINATION" 行尾
    的片段。"""
    lines = block.splitlines()
    for i, line in enumerate(lines):
        m = re.match(r"^:\s*([^:\n]+?)\s*:\s*(.*)$", line.strip())
        if not m or i + 1 >= len(lines):
            continue
        lm = re.match(r"^FROM\s+DESTINATION(.*)$", lines[i + 1].strip())
        if not lm:
            continue
        pol = m.group(1).strip()
        dest_head = m.group(2).strip()
        dest_tail = lm.group(1).strip()
        if not dest_head and i > 0:
            pm = re.search(r"([A-Za-z][A-Za-z0-9 ,.\-'&]*)\s*$", lines[i - 1])
            dest_head = pm.group(1).strip() if pm else ""
        dest = " ".join(p for p in (dest_head, dest_tail) if p)
        return pol, (dest or None)
    return None, None


def _kh01_vessel(block: str) -> Optional[str]:
    """海運用 VESSEL/VOYAGE 那一行；空運沒有這個欄位，改用 FLIGHT NO。
    陸運時 VESSEL/VOYAGE 的值是 "BY INLAND TRUCK/"，去掉結尾的 "/"。"""
    m = re.search(r"^:\s*([^\n:]+?)\s*$\n\s*VESSEL/VOYAGE", block, re.MULTILINE)
    if m:
        return m.group(1).strip().rstrip("/")
    m = _KH01_FLIGHT_NO_RE.search(block)
    return m.group(1) if m else None


def _parse_kh01_block(block: str) -> List[Dict]:
    no = _kh01_invoice_no(block)
    date_m = re.search(r"/DATE\s*:\s*(\d{1,2})-([A-Za-z]{3})-(\d{4})", block)
    eta_m = re.search(r"ETA\s*:\s*(\d{1,2})-([A-Za-z]{3})-(\d{4})", block)
    etd_m = re.search(r"ETD\s*:\s*(\d{1,2})-([A-Za-z]{3})-(\d{4})", block)
    flight_date_m = _KH01_FLIGHT_DATE_RE.search(block)
    mbl_m = _KH01_MBL_RE.search(block)
    consignee_m = re.search(r"^(.+?)\s+JOB NO\s*:\s*(\S+)", block, re.MULTILINE)
    hbl_m = _KH01_HBL_RE.search(block)
    bl_no = hbl_m.group(1) if hbl_m else None
    hbl_rest = hbl_m.group(2).strip() if hbl_m else ""
    port_of_loading, port_of_discharge = _kh01_ports(block)

    # 進口用 ETA (到達日)；出口用 ETD (開船日)；空運用 FLIGHT DATE (開船日)。
    if flight_date_m:
        onboard_date = _format_date_en(
            flight_date_m.group(2), flight_date_m.group(1), flight_date_m.group(3))
    elif etd_m:
        onboard_date = _format_date_en_from_month_name(*etd_m.groups())
    else:
        onboard_date = "N/A"
    arrive_date = _format_date_en_from_month_name(*eta_m.groups()) if eta_m else "N/A"

    header = {
        "invoice_no": no,
        "invoice_date": _format_date_en_from_month_name(*date_m.groups()) if date_m else None,
        "supplier": "ORIENTAL LOGISTICS & DISTRIBUTION (CAMBODIA) CO., LTD",
        "consignee": consignee_m.group(1).strip() if consignee_m else None,
        "order_no": consignee_m.group(2) if consignee_m else None,
        "arrive_date": arrive_date,
        "onboard_date": onboard_date,
        "bl_no": bl_no,
        "mbl_no": (mbl_m.group(1) if mbl_m and mbl_m.group(1) else "N/A"),
        "port_of_loading": port_of_loading,
        "port_of_discharge": port_of_discharge,
        "volume": _kh01_volume(block, hbl_rest),
        "vessel": _kh01_vessel(block),
        "container_no": _kh01_container_no(block),
    }

    items = _kh01_match_items(block) or [{}]
    return [{**header, **it} for it in items]


def parse_kh01_opl_usd(text: str) -> Dict:
    rows = []
    for block in _kh01_invoice_blocks(text):
        rows.extend(_parse_kh01_block(block))
    return {"header": {}, "items": rows}


def _kh01_totals(text: str, which: str) -> Dict[str, float]:
    """{發票號碼: 總額}；which='net' 取 Grand Total Charge 的 AMOUNT
    小計 (未稅)，which='gross' 取第 3 個數字 (含稅總額)。"""
    out: Dict[str, float] = {}
    for block in _kh01_invoice_blocks(text):
        no = _kh01_invoice_no(block)
        total_m = _KH01_GRAND_TOTAL_RE.search(block)
        if no and total_m:
            out[no] = _kh01_num(total_m.group(1) if which == "net" else total_m.group(3))
    return out


register_supplier(
    "KH01_OPL_USD", "ORIENTAL LOGISTICS & DISTRIBUTION (CAMBODIA) CO., LTD",
    detect_kh01_opl_usd, parse_kh01_opl_usd,
    invoice_page=detect_kh01_opl_usd,  # 排除附件頁 (海關申報單/Packing List/提貨單等，2026-12-03)
    extract_total=lambda t: _kh01_totals(t, "net"),
    extract_grand_total=lambda t: _kh01_totals(t, "gross"),
)


# ===========================================================================
# 供應商 KH04：DHL Express (Cambodia) Ltd（柬埔寨排名第 4 家，2026-12-25；
# 2026-12-29 改成逐頁多張發票合併擷取，原因見下）
# ===========================================================================
#
# 同一家公司有兩種版面，幣別不同：
#   - 代墊款單 (KH Tax Invoice Number COT 開頭)，幣別 KHR。
#   - TAX INVOICE (INVOICE NO. PNHT 開頭)，幣別 USD。
# 兩種版面都是高棉文＋英文並列，高棉文字型缺字會變成亂碼 (pdfplumber 讀出
# (cid:NN))，只取英文標籤/數值。
#
# 2026-12-29 使用者抽查 Apr/Jun/Oct 樣本查出：每月帳單其實是一整批各自獨立
# 的發票裝訂成一份 PDF，一頁一張，兩種版面混在同一份檔案裡 (COT 跟 PNHT 發票
# 交錯出現)。原本分成 "KH04"/"KH04_USD" 兩個供應商代號、各自整份文字下
# regex，造成：
#   1. detect_supplier() 只能判一種版面給整份檔案 (註冊順序先比對到的版面
#      贏，檔案裡只要有任何一頁是那種版面就整份判定)，另一種版面的發票
#      全部完全沒被擷取 (不是金額算錯，是整張發票憑空消失)。
#   2. 判成同一版面的好幾張發票，全部文字一起下 regex，好幾張發票的費用
#      明細被誤併成一張，金額跟第一張發票自己的小計對不起來 (查核顯示
#      「低」的原因)。
# 改成 multi_page_pdf=True：逐頁各自判斷是哪種版面、各自擷取成一張獨立發票
# (parse_kh04() 按頁面內容分派到 _parse_kh04_cot()/_parse_kh04_usd())，同一張
# 發票內容跨兩個實體頁時 (PNHT 少數發票費用明細較多，第 2 頁只印匯款帳戶/
# 實付金額，沒有新的費用列) 靠 invoice_no 自動合併 (_group_rows_by_invoice()
# /multi_page_pdf 既有機制)，不用另外處理。只用一個供應商代號 "KH04"，不要
# 再分 "KH04_USD"。
#
# ⚠️ 兩種版面的 supplier 文字不同："DHL Express (Cambodia) Ltd" (COT) /
# "DHL Express ( Cambodia) Ltd." (PNHT，括號前多一個空白、結尾多一個句點)。
# expense_dashboard.expense_normalize.SUPPLIER_CURRENCY 就是靠這個文字差異
# 分辨 KHR/USD，兩邊 parse 各自維持自己原本的 supplier 字串，不要改成一樣。

def _kh04_num(value: Optional[str]):
    if not value:
        return None
    try:
        return float(str(value).replace(",", ""))
    except ValueError:
        return None


# ---------------------------------------------------------------------------
# KH04：代墊款單 "Please Reimburse the Total Charges Shown Below To"，KHR
# ---------------------------------------------------------------------------

_KH04_INV_NO_RE = re.compile(r"KH Tax Invoice Number\s*:\s*(\S+)")
_KH04_DATE_RE = re.compile(r"(?<!Due )Date\s*:\s*(\d{1,2})/(\d{1,2})/(\d{4})")
_KH04_SUPPLIER_RE = re.compile(r"(DHL Express \(Cambodia\) Ltd)\b")
_KH04_CONSIGNEE_RE = re.compile(r"CONTACT PERSON\s*\n(.+?)\s+KH Tax Invoice Number")
_KH04_ORDER_NO_RE = re.compile(r"DHL Reference Number\s*:\s*(\S+)")
_KH04_BL_NO_RE = re.compile(r"HWB\s*:\s*(\S+)")
_KH04_ARRIVE_RE = re.compile(r"Arrival Date:\s*(\d{1,2})/(\d{1,2})/(\d{4})")
_KH04_ORIGIN_RE = re.compile(r"Origin:\s*(\S+)")
_KH04_DEST_RE = re.compile(r"Destination:\s*(\S+)")
# 費用列 "名稱 BASE VAT TOTAL"，例如 "BROKER NOTIFICATION 61,500.00 6,150.00
# 67,650.00"；名稱全部大寫 (跟 "Subtotal Amount"/"Grand Total Amount" 這類
# 大小寫混用的小計列區分開，不用額外排除)。
_KH04_ITEM_RE = re.compile(
    r"^([A-Z][A-Z \-&/]*?)\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s*$",
    re.MULTILINE)
_KH04_GRAND_TOTAL_RE = re.compile(
    r"Grand Total Amount\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})")


def _detect_kh04_cot(text: str) -> bool:
    return "KH Tax Invoice Number" in text and "TAX INVOICE" in text.upper()


def _parse_kh04_cot(text: str) -> Dict:
    no_m = _KH04_INV_NO_RE.search(text)
    date_m = _KH04_DATE_RE.search(text)
    supplier_m = _KH04_SUPPLIER_RE.search(text)
    consignee_m = _KH04_CONSIGNEE_RE.search(text)
    order_m = _KH04_ORDER_NO_RE.search(text)
    bl_m = _KH04_BL_NO_RE.search(text)
    arrive_m = _KH04_ARRIVE_RE.search(text)
    origin_m = _KH04_ORIGIN_RE.search(text)
    dest_m = _KH04_DEST_RE.search(text)

    header = {
        "invoice_no": no_m.group(1) if no_m else None,
        "invoice_date": _format_date_en(*date_m.groups()) if date_m else None,
        "supplier": supplier_m.group(1) if supplier_m else "DHL Express (Cambodia) Ltd",
        "consignee": consignee_m.group(1).strip() if consignee_m else None,
        "order_no": order_m.group(1) if order_m else None,
        "arrive_date": _format_date_en(*arrive_m.groups()) if arrive_m else None,
        "onboard_date": "N/A",
        "bl_no": bl_m.group(1) if bl_m else None,
        "mbl_no": "N/A",
        "port_of_loading": origin_m.group(1) if origin_m else None,
        "port_of_discharge": dest_m.group(1) if dest_m else None,
        "volume": "N/A",
        "vessel": "N/A",
        "container_no": "N/A",
        "shipper": "N/A",
    }

    items = [{
        "description": desc.strip(),
        "amount": _kh04_num(base),
        "vat": _kh04_num(vat),
    } for desc, base, vat, _total in _KH04_ITEM_RE.findall(text)] or [{}]
    return {"header": {}, "items": [{**header, **it} for it in items]}


def _kh04_totals(text: str, which: str):
    m = _KH04_GRAND_TOTAL_RE.search(text)
    if not m:
        return None
    return _kh04_num(m.group(1) if which == "net" else m.group(3))


# ---------------------------------------------------------------------------
# PNHT (USD)：TAX INVOICE，INVOICE NO. PNHT 開頭，USD
# ---------------------------------------------------------------------------
#
# 少數發票費用明細較多，跨兩個實體頁：第 1 頁印費用列+小計+VAT+TOTAL，
# 第 2 頁只重印匯款帳戶／實付金額，沒有新的費用列。這裡只擷取「這一頁」看
# 得到的費用列；跨頁合併靠 invoice_no 相同，由 multi_page_pdf 既有機制
# (_group_rows_by_invoice()) 自動做，不在這裡處理。
# 每一票以 "DATE HAWB NO PCS WEIGHT" 那一列 (dd/mm 日期開頭) 起頭，接著是
# 0 到多筆附加費 (DEMAND SURCHARGE/FUEL SURCHARGE/OVERSIZE PIECE…)，直到
# 下一票開始，或是這一頁自己的合計 VAT 列為止。SUB-TOTAL 列 (每票或每個
# 出貨地分組各印一次) 不算費用列，略過。

_KH04USD_INVOICE_NO_RE = re.compile(r"INVOICE NO\.\s*(PNHT\S+)")
_KH04USD_DATE_RE = re.compile(r"\bDATE\s+(\d{1,2})/(\d{1,2})/(\d{4})\b")
_KH04USD_SUPPLIER_RE = re.compile(r"(DHL Express \( Cambodia\) Ltd\.)")
_KH04USD_CONSIGNEE_RE = re.compile(r"CONTACT PERSON\s*\n([A-Z0-9][A-Z0-9 .,()&'\-]+)")
# 每票起頭："19/12 5693353326 1 0.5V 94.30 94.30"：日期(dd/mm) HAWB PCS
# 重量+字尾字母 REG CHARGE NET CHARGE (兩個金額通常相同，沒有折扣/個別 VAT)。
_KH04USD_TICKET_RE = re.compile(
    r"^(\d{1,2}/\d{1,2})\s+(\S+)\s+\d+\s+([\d.]+)([A-Z])\s+([\d.,]+)\s+([\d.,]+)\s*$",
    re.MULTILINE)
# 清關代墊 (DUTIES & TAXES) 票：起頭只有日期+HAWB，沒有件數/重量/本身金額
# (本身沒有 REG CHARGE，費用全部是後面逐筆列出的 IMPORT EXPORT DUTIES/
# IMPORT EXPORT TAXES/MERCHANDISE PROCESS/DUTY TAX PAID，見下面的
# _KH04USD_CHARGE_RE)，例如 "02/02 5537590542" (2026-12-29 查出，9/11 個月
# 都有，不是個案)。一定要整行只有這兩個欄位才算 ($ 結尾)，跟一般票 (後面
# 還有件數/重量/金額) 不會混淆。
_KH04USD_DUTY_TICKET_RE = re.compile(r"^(\d{1,2}/\d{1,2})\s+(\S+)\s*$", re.MULTILINE)
# 全發票合計的 VAT 列 (只印一次，在所有票跟 SUB-TOTAL 之後)："VAT 14.17 14.17"。
_KH04USD_VAT_RE = re.compile(r"VAT\s+([\d.,]+)\s+([\d.,]+)\s*$", re.MULTILINE)
_KH04USD_PROD_RE = re.compile(r"PROD:\s*([^\n]+?)\s*$", re.MULTILINE)
_KH04USD_ORIGIN_RE = re.compile(
    r"ORIGIN:\s*([^\n]+?)\s+\S+\s*DESTINATION:\s*([^\n]+?)\s*$", re.MULTILINE)
_KH04USD_SENDER_RE = re.compile(r"Sender:\s*([^\n]+?)\s+\S*Receiver:", re.MULTILINE)
# 附加費列 (例如 "DEMAND SURCHARGE 0.46 0.46")。名稱前面常接著高棉文殘字
# (不含空白、不會被這個 pattern 吃到)。名稱本身一定以 SURCHARGE/PIECE/FEE/
# RISK/DECLARATION/DUTIES/TAXES/PROCESS/PAID 其中一個字結尾 (2026-12-29
# 查出：Jan/Apr/Jun/Mar 樣本各有一筆 "ELEVATED RISK"/"EXPORT DECLARATION"/
# "NON-CONVEYABLE PIECE" 沒被抓到，補上這些字尾、名稱允許連字號 "-"；
# "NON-CONVEYABLE PIECE - 23.50 23.50" 名稱後面還多一個單獨的 "-"，也要
# 容許。另外 DUTIES & TAXES 清關代墊票 [見 _KH04USD_DUTY_TICKET_RE] 的費用
# 常見 "IMPORT EXPORT DUTIES"/"IMPORT EXPORT TAXES"/"MERCHANDISE PROCESS"/
# "DUTY TAX PAID"/"BONDED STORAGE"/"REGULATORY CHARGES" 這幾種，所以補上
# DUTIES/TAXES/PROCESS/PAID/STORAGE/CHARGES)。不要把字尾限制拿掉改成任意
# 名稱：一般票頭列的重量單位字母 (例如 "0.5V") 後面接的就是這張票本身的
# 金額，沒有字尾限制會被誤判成一筆費用，金額變成算兩次。
_KH04USD_CHARGE_RE = re.compile(
    r"([A-Z][A-Za-z \-]*?(?:SURCHARGE|PIECE|FEE|RISK|DECLARATION|DUTIES|TAXES"
    r"|PROCESS|PAID|STORAGE|CHARGES))"
    r"\s*-?\s*([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s*$",
    re.MULTILINE)
# 全發票合計列 "TOTAL 10 5.0 708.25 14.17 722.42"：件數 重量 未稅 VAT 含稅。
_KH04USD_TOTAL_RE = re.compile(
    r"TOTAL\s+\d+\s+[\d.]+\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s*$",
    re.MULTILINE)
# DUTIES & TAXES 清關代墊票沒有件數/重量，合計列只有 3 個金額："TOTAL
# 247.60 4.00 251.60"：未稅 VAT 含稅 (2026-12-29 查出)。
_KH04USD_TOTAL_SIMPLE_RE = re.compile(
    r"\bTOTAL\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})\s*$",
    re.MULTILINE)


def _detect_kh04_usd(text: str) -> bool:
    """這一頁要是 TAX INVOICE + INVOICE NO. PNHT，而且有票列或這一頁自己的
    VAT 合計列才算 (純匯款帳戶的續頁兩者都沒有，不算，避免 parse 擷取不到
    任何費用列時，expand_to_rows() 的保底機制生出一筆發票號碼是 N/A 的空白
    列；2026-12-29 查出)。這一頁沒有新資訊時被跳過，不影響金額稽核——稽核
    是對『每一頁』都試著抓合計 (不看這裡的判斷)，續頁本身有合計列時一樣
    抓得到，見 extract_utils_streamlit.audit_invoice_totals() 的 multi_page_pdf
    分支說明。"""
    if not ("TAX INVOICE" in text.upper() and _KH04USD_INVOICE_NO_RE.search(text)):
        return False
    return bool(_KH04USD_TICKET_RE.search(text) or _KH04USD_DUTY_TICKET_RE.search(text)
                or _KH04USD_VAT_RE.search(text))


def _kh04_usd_clean_sender(raw: str) -> str:
    """Sender 後面常黏著高棉文「Receiver」字樣 (沒有空白分開)，去掉非 ASCII
    的殘字 token，只留英文公司名稱。"""
    tokens = raw.split()
    while tokens and not tokens[-1].isascii():
        tokens.pop()
    return " ".join(tokens)


def _kh04_usd_onboard_date(day, month, invoice_month, invoice_year):
    if invoice_month is None or invoice_year is None:
        return None
    try:
        month_i = int(month)
    except (TypeError, ValueError):
        return None
    year = invoice_year if month_i <= invoice_month else invoice_year - 1
    return _format_date_en(day, month, year)


def _parse_kh04_usd(text: str) -> Dict:
    no_m = _KH04USD_INVOICE_NO_RE.search(text)
    date_m = _KH04USD_DATE_RE.search(text)
    supplier_m = _KH04USD_SUPPLIER_RE.search(text)
    consignee_m = _KH04USD_CONSIGNEE_RE.search(text)
    invoice_month = int(date_m.group(2)) if date_m else None
    invoice_year = int(date_m.group(3)) if date_m else None

    header = {
        "invoice_no": no_m.group(1) if no_m else None,
        "invoice_date": _format_date_en(*date_m.groups()) if date_m else None,
        "supplier": supplier_m.group(1) if supplier_m else "DHL Express ( Cambodia) Ltd.",
        "consignee": consignee_m.group(1).strip() if consignee_m else None,
        "order_no": "N/A",
        "arrive_date": "N/A",
        "mbl_no": "N/A",
        "vessel": "N/A",
        "container_no": "N/A",
    }

    # 這一頁自己的 VAT 合計列 (有就代表這一頁是這張發票的小結頁)；續頁沒有
    # 這一列，只擷取這一頁看得到的費用列，不補 VAT 項目 (見下方 if vat_m)。
    vat_m = _KH04USD_VAT_RE.search(text)
    tickets_text = text[:vat_m.start()] if vat_m else text

    # 兩種票起頭混在一起比對，依出現位置排序定界，"duty" (清關代墊，見
    # _KH04USD_DUTY_TICKET_RE) 票本身沒有金額，不產生 "(Regular Charge)" 列，
    # 費用全部來自後面逐筆的 _KH04USD_CHARGE_RE。
    ticket_events = (
        [(m.start(), "freight", m) for m in _KH04USD_TICKET_RE.finditer(tickets_text)]
        + [(m.start(), "duty", m) for m in _KH04USD_DUTY_TICKET_RE.finditer(tickets_text)]
    )
    ticket_events.sort(key=lambda e: e[0])
    bounds = [e[0] for e in ticket_events] + [len(tickets_text)]

    rows: List[Dict] = []
    for i, (_start, kind, m) in enumerate(ticket_events):
        body = tickets_text[bounds[i]:bounds[i + 1]]
        if kind == "freight":
            date_part, hawb_no, weight_num, weight_letter, _amt1, net_charge = m.groups()
            volume = f"{weight_num} KG ({weight_letter})"
        else:
            date_part, hawb_no = m.groups()
            net_charge = None
            volume = "N/A"
        day, month = date_part.split("/")
        onboard_date = _kh04_usd_onboard_date(day, month, invoice_month, invoice_year)
        prod_m = _KH04USD_PROD_RE.search(body)
        origin_m = _KH04USD_ORIGIN_RE.search(body)
        sender_m = _KH04USD_SENDER_RE.search(body)

        ticket = {
            **header,
            "bl_no": hawb_no,
            "onboard_date": onboard_date,
            "port_of_loading": origin_m.group(1).strip() if origin_m else None,
            "port_of_discharge": origin_m.group(2).strip() if origin_m else None,
            "volume": volume,
            "shipper": _kh04_usd_clean_sender(sender_m.group(1)) if sender_m else None,
        }
        prod_desc = prod_m.group(1).strip() if prod_m else "PROD"
        if kind == "freight":
            rows.append({**ticket, "description": f"{prod_desc} (Regular Charge)",
                          "amount": _kh04_num(net_charge), "vat": "N/A"})
        for charge_m in _KH04USD_CHARGE_RE.finditer(body):
            if "SUB-TOTAL" in charge_m.group(0):
                continue
            desc, _amt1, amt2 = charge_m.groups()
            rows.append({**ticket, "description": desc.strip(),
                          "amount": _kh04_num(amt2), "vat": "N/A"})

    if vat_m:
        rows.append({**header, "description": "VAT", "amount": "N/A",
                      "vat": _kh04_num(vat_m.group(2))})
    return {"header": {}, "items": rows}


def _kh04_usd_totals(text: str, which: str):
    m = _KH04USD_TOTAL_RE.search(text) or _KH04USD_TOTAL_SIMPLE_RE.search(text)
    if not m:
        return None
    return _kh04_num(m.group(1) if which == "net" else m.group(3))


# ---------------------------------------------------------------------------
# 合併兩種版面：逐頁判斷是哪一種、分派給對應的 parse (multi_page_pdf)
# ---------------------------------------------------------------------------

def detect_kh04(text: str) -> bool:
    return _detect_kh04_cot(text) or _detect_kh04_usd(text)


def parse_kh04(text: str) -> Dict:
    if _detect_kh04_cot(text):
        return _parse_kh04_cot(text)
    if _detect_kh04_usd(text):
        return _parse_kh04_usd(text)
    return {"header": {}, "items": [{}]}


def _kh04_total_any(text: str, which: str):
    """先試代墊款單 (COT) 的合計列，抓不到再試 TAX INVOICE (PNHT) 的合計列；
    逐頁呼叫 (multi_page_pdf)，兩種版面不會同時出現在同一頁，不會互相干擾。"""
    value = _kh04_totals(text, which)
    return value if value is not None else _kh04_usd_totals(text, which)


register_supplier(
    "KH04", "DHL Express (Cambodia) Ltd",
    detect_kh04, parse_kh04,
    multi_page=True,
    extract_total=lambda t: _kh04_total_any(t, "net"),
    extract_grand_total=lambda t: _kh04_total_any(t, "gross"),
)


# ===========================================================================
# 供應商 KH05_USD：DOLPHIN INTERNATIONAL TRANSPORTATION CO.,LTD（柬埔寨排名
# 第 6 家，2026-12-25）
# ===========================================================================
#
# 文字型 PDF (Stimulsoft Reports)，1 頁 = 1 張發票。高棉文字型缺字/雙欄換行
# 常把高棉文標籤的殘字插進英文標籤「中間」(不是前後)，例如 "SHIPPER" 變成
# "SHូនIPPER"、"ETA" 變成 "E់ TA"、"VSL./VOY." 變成 "V៉រSL./VOY."——跟其他
# 供應商「高棉字殘字只出現在英文標籤前後」不一樣，直接用 (cid:\d+) 判斷不夠。
# 這裡改成先整份文字清掉高棉文 Unicode 區段 (U+1780~U+17FF) 跟少數殘留的
# Private Use Area 符號 (U+E000~U+F8FF)，再對清乾淨的文字下 regex，英文標籤
# 就會變回完整單字 ("SHូនIPPER" -> "SHIPPER")，不用每個標籤各自寫一次容錯。
#
# 同一家有三種版面 (使用者確認)：
#   A. 出口 海運：有 BL NO./VSL./VOY./POL/POD/WEIGHT/MEASUREMENT/CNT NO.
#   B. 進口 空運：有 MAWB/HAWB/FLIGHT NO./ORGN/DEST./QUANTITY
#   C. STATEMENT OF ACCOUNT (對帳單彙總表)：每一列都已有對應的 TAX INVOICE/
#      代墊款 PDF 轉檔，會重複計算金額，所以不辨識、不擷取 (辨識等級「低」，
#      跟一般無法辨識的帳單一樣落在「未知供應商」，INVOICE NO/SUPPLIER 等
#      必填欄位缺漏=ERROR，不會被誤判成這家供應商的帳單)。
#
# INVOICE NO 開頭決定費用性質：DLTI26-xxxxx = 稅務發票 (VAT 10%)；
# R2026-xxxxx = 代墊款 (VAT 空白 -> 0)。兩種都在最後加一列「VAT 10%」
# (整張帳單只有一列稅金，amount=N/A、vat=稅額，見 CLAUDE.md VAT 稽核分類 2)。
#
# Shipper 欄位帳單本身的文字框有寬度限制，過長的公司名稱會被印表機截斷
# (使用者確認，例：真實公司名稱 "W.L. GORE & ASSOCIATES TECHNOLOGIES
# (SHENZHEN) CO LTD" 帳單上只印到 "W.L. GORE & ASSOCIATES TECHNOL"，第 31
# 個字以後被截掉)，照帳單印出來的樣子抄，不要自己接回完整公司名稱。

_KH05_CID_RE = re.compile(r"\(cid:\d+\)")
_KH05_JUNK_RE = re.compile(r"[\u1780-\u17FF\uE000-\uF8FF]+")
_KH05_SHIPPER_MAX_LEN = 30  # 帳單文字框寬度上限，見上方區塊說明


def _kh05_clean(text: str) -> str:
    """去掉 (cid:NNN) 殘字標記與高棉文/Private Use Area 字元，讓英文標籤
    還原成完整單字，regex 才抓得到 (見區塊說明)。"""
    return _KH05_JUNK_RE.sub("", _KH05_CID_RE.sub("", text or ""))


def _kh05_num(value: Optional[str]):
    if not value:
        return None
    try:
        return float(str(value).replace(",", ""))
    except ValueError:
        return None


def detect_kh05_usd(text: str) -> bool:
    upper = text.upper()
    if "DOLPHIN INTERNATIONAL TRANSPORTATION" not in upper:
        return False
    # STATEMENT OF ACCOUNT (對帳單彙總表) 不是帳單，不要承認 (見區塊說明 C)。
    if "STATEMENT OF ACCOUNT" in upper:
        return False
    # DEBIT NOTE 是 Format D (見區塊說明 D)，跟 Format A/B 的 TAX INVOICE 抬頭不同。
    return "TAX INVOICE" in upper or "DEBIT NOTE" in upper


_KH05_INV_NO_RE = re.compile(r"INV No\s*:\s*(\S+)")
_KH05_DATE_RE = re.compile(r"\bDate\s*:\s*(\d{1,2})/(\d{1,2})/(\d{4})")
_KH05_CUSTOMER_RE = re.compile(r"CUSTOMER:\s*(.+?)\s*/\s*Date")
_KH05_REF_NO_RE = re.compile(r"Ref No\s*:\s*(\S+)")
# Format A (出口 海運)
_KH05_BL_NO_RE = re.compile(r"\bBL NO\s*:\s*(\S+)")
_KH05_VESSEL_RE = re.compile(r"VSL\./VOY\.\s*:\s*(.+?)\s*$", re.MULTILINE)
_KH05_ETD_RE = re.compile(r"\bETD\s*:\s*(\d{1,2})/(\d{1,2})/(\d{4})")
_KH05_ETA_RE = re.compile(r"\bE\s*TA\s*:\s*(\d{1,2})/(\d{1,2})/(\d{4})")
_KH05_MEASUREMENT_RE = re.compile(r"MEASUREMENT\s*:\s*([\d.]+)\s*CBM")
_KH05_WEIGHT_RE = re.compile(r"\bWEIGHT\s*:\s*([\d.]+KGS)")
_KH05_POL_POD_RE = re.compile(r"POL/POD\s*:\s*([A-Z]+)/([A-Z]+)")
_KH05_CONTAINER_RE = re.compile(r"^([A-Z]{4}\d{7})$", re.MULTILINE)
# Format B (進口 空運)
_KH05_MAWB_RE = re.compile(r"M AWB\s*:\s*(\S+)")
_KH05_HAWB_RE = re.compile(r"H AWB\s*:\s*(\S+)")
_KH05_FLIGHT_RE = re.compile(r"FLIGHT NO\.\s*:\s*(\S+)")
_KH05_QUANTITY_RE = re.compile(r"QUANTITY:\s*(\S+)")
_KH05_ORGN_RE = re.compile(r"ORGN\s*:\s*([A-Z]{2,5})\b")
_KH05_DEST_RE = re.compile(r"DEST\.\s*:\s*([A-Z]{2,5})\b")
# 帳單本身的文字框會把 SHIPPER 標籤跟高棉文殘字黏在一起 (見區塊說明)，清過
# 的文字已經還原成完整單字，剩下的差異只是 Format A 後面接著 WEIGHT 標籤
# (同一行)、Format B 這一行就結束 (換行)，兩種都要接住。
_KH05_SHIPPER_RE = re.compile(r"SHIPPER\s*:\s*(.+?)\s*(?:/WEIGHT\b|$)", re.MULTILINE)
# 費用列："No DESCRIPTION Quantity UNIT UNIT PRICE TOTAL AMOUNT"。品名常見
# 帶括號夾註 (車型/日期/車號，例 "TRUCKING FEE (2.5T 2W/H 3A-4163 25-AUG)")
# 或加號 (例 "LOCAL CHARGE +AMEND FEE AT DHL")，字元集合要含 ()/+ (2026-12-29
# 大量重轉發現：漏了這兩種字元，整行比對失敗，整張發票費用列全部掉光，
# 誤判成「低」)。
_KH05_ITEM_RE = re.compile(
    r"^\d+\s+(?P<desc>[A-Z][A-Za-z0-9/,.\-&'()+ ]*?)\s+(?P<qty>\d+)\s+(?P<unit>\S+)\s+"
    r"(?P<price>[\d,]+(?:\.\d+)?)\s+(?P<amount>[\d,]+\.\d{2})\s*$",
    re.MULTILINE)
_KH05_TOTAL_RE = re.compile(r"TOTAL AMOUNT\s+([\d,]+\.\d{2})")
_KH05_VAT_RE = re.compile(r"VAT\(10%\)\s*([\d,]+\.\d{2})?")
_KH05_GRAND_TOTAL_RE = re.compile(r"GRAND TOTAL IN DOLLAR\s+([\d,]+\.\d{2})")

# Format D (DEBIT NOTE，2026-12-29 大量重轉發現的新版型；進口 空運，客戶
# POU CHEN。抬頭、欄位標籤跟 Format A/B 完全不同，獨立一組 regex)：
# - "NO. :" 是內部單號 (對應 order_no)、"REF NO. :" 才是帳單號碼 (對應
#   invoice_no)，跟 Format A/B 的 "INV No"/"Ref No" 角色相反，不要套錯。
# - 沒有 SHIPPER 欄位，固定 N/A。
# - 日期是 "DD-MMM-YYYY" (例 04-MAY-2026)，跟 Format A/B 的 "DD/MM/YYYY" 不同。
# - VAT 是每個品項自帶 TAX 欄 (CLAUDE.md VAT 稽核分類 1)，不是整張一列稅金。
_KH05D_NAME_DATE_RE = re.compile(
    r"CUSTOMER NAME\s*:\s*(.+?)\s*DATE\s*:\s*(\d{1,2})-([A-Za-z]{3})-(\d{4})")
_KH05D_ORDER_NO_RE = re.compile(r"CUSTOMER CODE\s*:\s*\S+\s+NO\.\s*:\s*(\S+)")
_KH05D_REF_NO_RE = re.compile(r"REF NO\.\s*:\s*(\S+)")
_KH05D_MAWB_RE = re.compile(r"MAWB NO\.\s*:\s*(\S+)")
_KH05D_HAWB_RE = re.compile(r"HAWB NO\.\s*:\s*(\S+)")
_KH05D_ROUTING_RE = re.compile(r"ROUTING\s*:\s*(.+?)\s*$", re.MULTILINE)
_KH05D_PCS_WT_RE = re.compile(r"PCS/WT/CBM\s*:\s*(\S+)/([\d,.]+K)/")
_KH05D_ITEM_RE = re.compile(
    r"^(?P<desc>[A-Z][A-Za-z0-9/,.\-&'()+ ]*?)\s+USD\s+(?P<price>[\d,]+\.\d{2})\s+"
    r"(?P<qty>\d+)/\s*(?P<unit>\S+)\s+(?P<tax>[\d,]+\.\d{2})\s+(?P<amount>[\d,]+\.\d{2})\s*$",
    re.MULTILINE)
_KH05D_SUBTOTAL_RE = re.compile(r"^USD\s+([\d,]+\.\d{2})\s*$", re.MULTILINE)
_KH05D_TOTAL_RE = re.compile(r"TOTAL\s*:\s*([\d,]+\.\d{2})")


def _parse_kh05_debit_note(cleaned: str) -> Dict:
    name_date_m = _KH05D_NAME_DATE_RE.search(cleaned)
    order_m = _KH05D_ORDER_NO_RE.search(cleaned)
    ref_m = _KH05D_REF_NO_RE.search(cleaned)
    mawb_m = _KH05D_MAWB_RE.search(cleaned)
    hawb_m = _KH05D_HAWB_RE.search(cleaned)
    flight_m = _KH05_FLIGHT_RE.search(cleaned)
    routing_m = _KH05D_ROUTING_RE.search(cleaned)
    pcs_m = _KH05D_PCS_WT_RE.search(cleaned)

    header = {
        "invoice_no": ref_m.group(1) if ref_m else None,
        "invoice_date": (_format_date_en_from_month_name(*name_date_m.group(2, 3, 4))
                          if name_date_m else None),
        "supplier": "DOLPHIN INTERNATIONAL TRANSPORTATION CO.,LTD",
        "consignee": name_date_m.group(1).strip() if name_date_m else None,
        "order_no": order_m.group(1) if order_m else None,
        "shipper": "N/A",
        "arrive_date": "N/A",
        "onboard_date": "N/A",
        "bl_no": hawb_m.group(1) if hawb_m else None,
        "mbl_no": mawb_m.group(1) if mawb_m else None,
        "port_of_loading": routing_m.group(1).strip().rstrip("-").strip() if routing_m else None,
        "port_of_discharge": "N/A",
        "volume": f"{pcs_m.group(1)} / {pcs_m.group(2)}" if pcs_m else None,
        "vessel": flight_m.group(1) if flight_m else None,
        "container_no": "N/A",
    }

    items = [{
        "description": m.group("desc").strip(),
        "amount": _kh05_num(m.group("amount")),
        "vat": _kh05_num(m.group("tax")),
    } for m in _KH05D_ITEM_RE.finditer(cleaned)]

    return {"header": {}, "items": [{**header, **it} for it in (items or [{}])]}


def parse_kh05_usd(text: str) -> Dict:
    upper = text.upper()
    if "STATEMENT OF ACCOUNT" in upper:
        return {"header": {}, "items": []}  # 彙總表不轉 (見區塊說明 C)

    cleaned = _kh05_clean(text)

    if "CUSTOMER CODE" in cleaned.upper():
        return _parse_kh05_debit_note(cleaned)  # Format D，見上方區塊說明

    no_m = _KH05_INV_NO_RE.search(cleaned)
    date_m = _KH05_DATE_RE.search(cleaned)
    customer_m = _KH05_CUSTOMER_RE.search(cleaned)
    ref_m = _KH05_REF_NO_RE.search(cleaned)
    shipper_m = _KH05_SHIPPER_RE.search(cleaned)
    shipper = shipper_m.group(1).strip()[:_KH05_SHIPPER_MAX_LEN] if shipper_m else None

    is_air = bool(_KH05_FLIGHT_RE.search(cleaned))
    if is_air:
        # Format B：進口 空運
        hawb_m = _KH05_HAWB_RE.search(cleaned)
        mawb_m = _KH05_MAWB_RE.search(cleaned)
        flight_m = _KH05_FLIGHT_RE.search(cleaned)
        qty_m = _KH05_QUANTITY_RE.search(cleaned)
        weight_m = _KH05_WEIGHT_RE.search(cleaned)
        orgn_m = _KH05_ORGN_RE.search(cleaned)
        dest_m = _KH05_DEST_RE.search(cleaned)
        volume = (f"{qty_m.group(1)} / {weight_m.group(1)}"
                  if qty_m and weight_m else (qty_m.group(1) if qty_m else
                  (weight_m.group(1) if weight_m else None)))
        header_extra = {
            "arrive_date": "N/A",
            "onboard_date": "N/A",
            "bl_no": hawb_m.group(1) if hawb_m else None,
            "mbl_no": mawb_m.group(1).rstrip(".") if mawb_m else None,
            "port_of_loading": orgn_m.group(1) if orgn_m else None,
            "port_of_discharge": dest_m.group(1) if dest_m else None,
            "volume": volume,
            "vessel": flight_m.group(1).rstrip("/") if flight_m else None,
            "container_no": "N/A",
        }
    else:
        # Format A：出口 海運
        etd_m = _KH05_ETD_RE.search(cleaned)
        eta_m = _KH05_ETA_RE.search(cleaned)
        bl_m = _KH05_BL_NO_RE.search(cleaned)
        vessel_m = _KH05_VESSEL_RE.search(cleaned)
        weight_m = _KH05_WEIGHT_RE.search(cleaned)
        measure_m = _KH05_MEASUREMENT_RE.search(cleaned)
        pol_pod_m = _KH05_POL_POD_RE.search(cleaned)
        containers = _KH05_CONTAINER_RE.findall(cleaned)
        volume = (f"{weight_m.group(1)} / {measure_m.group(1)} CBM"
                  if weight_m and measure_m else (weight_m.group(1) if weight_m else
                  (f"{measure_m.group(1)} CBM" if measure_m else None)))
        header_extra = {
            "arrive_date": _format_date_en(*eta_m.groups()) if eta_m else None,
            "onboard_date": _format_date_en(*etd_m.groups()) if etd_m else None,
            "bl_no": bl_m.group(1) if bl_m else None,
            "mbl_no": "N/A",
            "port_of_loading": pol_pod_m.group(1) if pol_pod_m else None,
            "port_of_discharge": pol_pod_m.group(2) if pol_pod_m else None,
            "volume": volume,
            "vessel": vessel_m.group(1).strip() if vessel_m else None,
            "container_no": ", ".join(containers) if containers else "N/A",
        }

    header = {
        "invoice_no": no_m.group(1) if no_m else None,
        "invoice_date": _format_date_en(*date_m.groups()) if date_m else None,
        "supplier": "DOLPHIN INTERNATIONAL TRANSPORTATION CO.,LTD",
        "consignee": customer_m.group(1).strip() if customer_m else None,
        "order_no": ref_m.group(1) if ref_m else None,
        "shipper": shipper,
        **header_extra,
    }

    items = [{
        "description": m.group("desc").strip(),
        "amount": _kh05_num(m.group("amount")),
    } for m in _KH05_ITEM_RE.finditer(cleaned)]

    vat_m = _KH05_VAT_RE.search(cleaned)
    if vat_m:
        vat_val = _kh05_num(vat_m.group(1)) if vat_m.group(1) else 0.0
        items.append({"description": "VAT 10%", "amount": "N/A", "vat": vat_val})

    return {"header": {}, "items": [{**header, **it} for it in (items or [{}])]}


def _kh05_usd_totals(text: str, which: str):
    if "STATEMENT OF ACCOUNT" in text.upper():
        return None
    cleaned = _kh05_clean(text)
    if "CUSTOMER CODE" in cleaned.upper():
        # Format D：未稅小計是獨立一行 "USD 220.00"，含稅總額是 "TOTAL : 242.00"。
        m = (_KH05D_SUBTOTAL_RE.search(cleaned) if which == "net"
             else _KH05D_TOTAL_RE.search(cleaned))
        return _kh05_num(m.group(1)) if m else None
    m = _KH05_TOTAL_RE.search(cleaned) if which == "net" else _KH05_GRAND_TOTAL_RE.search(cleaned)
    return _kh05_num(m.group(1)) if m else None


register_supplier(
    "KH05_USD", "DOLPHIN INTERNATIONAL TRANSPORTATION CO.,LTD",
    detect_kh05_usd, parse_kh05_usd,
    extract_total=lambda t: _kh05_usd_totals(t, "net"),
    extract_grand_total=lambda t: _kh05_usd_totals(t, "gross"),
)


# ===========================================================================
# 供應商 KH100_USD：DHL Logistics (Cambodia) Ltd（不在柬埔寨 TOP 名單，先編號
# KH100，只有美金帳單，2026-12-25 建立）
# ===========================================================================
#
# 跟 KH04 DHL Express (Cambodia) 是不同公司，不要混在一起 (使用者指定)。
# 文字型 PDF (iLovePDF 合併月結單)，1 頁 = 1 張單據，用 multi_page=True 逐頁
# 辨識。同一筆貨的 TAX INVOICE (發票，No=INV…) 跟 DISBURSEMENT (代墊款，
# No=K…) 各佔 1 頁；標題文字 (TAX INVOICE/DISBURSEMENT) 位置可能偏移，改用
# 費用表表頭有沒有 VAT 欄判斷。高棉文字型缺字只用英文標籤。
#
# 這份帳單版面本身有 2 個已知瑕疵 (使用者提供樣本核對、PDF 原圖確認過，不是
# 擷取程式的錯)：
#   1. DESTINATION「=」後面的國名太長時，會跟右邊 CONTAINERS 欄位印在同一個
#      位置重疊，pdfplumber 讀出來的文字會變成兩段文字交錯的亂碼 (例如
#      "AntwerpCeOnN, BTeAlIgNiuEmRS")；PDF 原圖本身也只印出被截斷的前半段
#      (例如只看得到 "Antwer")。改用代碼對照已知港口全名的清單 (隨新樣本
#      擴充，查不到就只填代碼，不要自己清理/接回亂碼文字)。
#   2. 費用明細 TOTAL 欄 (未稅金額) 的數字偶爾會被印成「第 1 位數字和其餘
#      位數中間多一個空白」(例如 "160.00" 印成 "1 60.00")，UNIT PRICE/
#      TOTAL IN USD 欄不受影響；用正則一起吃掉這個可能存在的空白即可，不用
#      特別去偵測哪幾筆才有這個問題。
_KH100_PORT_NAMES = {
    "KHKOS": "Sihanoukville, Cambodia",
    "KHPNH": "Phnom Penh, Cambodia",
    "BEANR": "Antwerpen, Belgium",
    "CLVAP": "Valparaiso, Chile",
}

_KH100_DATE_RE = re.compile(r"\bDate\s*:\s*(\d{1,2})-([A-Za-z]{3})-(\d{2})\b")
_KH100_NO_RE = re.compile(r"\bNo:\s*(\S+)")
_KH100_CUSTOMER_RE = re.compile(r"Customer Name:\s*(.+?)\s+Date\s*:")
_KH100_REF_LINE_RE = re.compile(r"REFERENCE TYPE & NUMBER\s*:([^\n]*)")
_KH100_PON_IN_LINE_RE = re.compile(r"PON\s*:\s*(\S+)")
_KH100_REFERENCE_IN_LINE_RE = re.compile(r"Reference\s*:\s*(\S+)")
_KH100_ETA_RE = re.compile(r"\bETA\s*:\s*(\S+)")
_KH100_ETD_RE = re.compile(r"\bETD\s*:\s*(\S+)")
_KH100_HBL_RE = re.compile(r"\bHBL\s*:\s*(\S+)")
_KH100_OBL_RE = re.compile(r"\bOBL\s+(\S+)")
_KH100_VESSEL_RE = re.compile(r"VESSEl\s*:\s*(.+?)\s*$", re.MULTILINE)
_KH100_ORIGIN_RE = re.compile(r"ORIGIN\s*:\s*(\S+)(?:\s*=\s*(.+?))?\s*$", re.MULTILINE)
_KH100_DEST_CODE_RE = re.compile(r"DESTINATION\s*:\s*([A-Z0-9]+)(\s*=)?")
_KH100_VOLUME_SEG_RE = re.compile(r"PAKAGE:.*?(?=Exchange Rate)", re.DOTALL)
_KH100_VOLUME_M3_RE = re.compile(r"VOLUME:\s*([\d.]+)\s*M3")
_KH100_CONTAINER_ENTRY_RE = re.compile(r"([A-Z]{3,4}\d{6,7})?\s*-\s*(\d{2}[A-Z]{2,3})")
_KH100_ITEM_HEADER_RE = re.compile(r"ITEM DESCRIPTION.*?TOTAL IN USD", re.DOTALL)
_KH100_SUMMARY_LINE_RE = re.compile(r"\(TOTAL IN USD\)([^\n]*)$", re.MULTILINE)
_KH100_AMOUNT_RE = re.compile(r"\d\s?[\d,]*\.\d{2}")
_KH100_STANDALONE_NO_RE = re.compile(r"^\d{1,2}$")
_KH100_LEAD_NO_RE = re.compile(r"^(\d{1,2})\s+(.*)$")
_KH100_ENGLISH_TAIL_RE = re.compile(r"([A-Za-z][A-Za-z0-9 ./\-'’]*)\s*$")


def detect_kh100_usd(text: str) -> bool:
    return "DHL Logistics (Cambodia)" in text


def _kh100_amt(raw: Optional[str]):
    if raw is None:
        return None
    try:
        return float(raw.replace(" ", "").replace(",", ""))
    except ValueError:
        return None


def _kh100_date_dash(token: Optional[str]) -> Optional[str]:
    """ETD/ETA 混用兩種格式，日在前：dd-mm-yy ('13-01-26') 和 d/m/yyyy
    ('7/6/2026')。"""
    if not token:
        return None
    m = re.match(r"(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})$", token.strip())
    if not m:
        return None
    day, month, year = m.groups()
    year_i = int(year)
    if year_i < 100:
        year_i += 2000
    return _format_date_en(day, month, year_i)


def _kh100_origin(text: str) -> Optional[str]:
    """ORIGIN 這一行自己獨占一行，沒有跟其他欄位重疊，直接照抄「=」後面的
    名稱；沒有「=」時照代碼。"""
    m = _KH100_ORIGIN_RE.search(text)
    if not m:
        return None
    code, name = m.group(1), m.group(2)
    return name.strip() if name else code


def _kh100_destination(text: str) -> Optional[str]:
    """DESTINATION 名稱太長時會跟 CONTAINERS 欄位重疊造成亂碼/截斷 (見區塊
    說明 1)，一律查已知港口名稱清單，查不到就只填代碼；沒有「=」時也只填
    代碼。"""
    m = _KH100_DEST_CODE_RE.search(text)
    if not m:
        return None
    code = m.group(1)
    if not m.group(2):
        return code
    return _KH100_PORT_NAMES.get(code, code)


def _kh100_volume_containers(text: str):
    """回傳 (Volume 字串, 貨櫃號碼字串)。貨櫃清單緊跟在 DESTINATION 後面，
    即使 DESTINATION 名稱重疊亂碼，貨櫃號碼/櫃型本身不受影響 (見區塊說明
    1)；用「- 櫃型」這個固定格式直接找，不靠 CONTAINERS 這個標籤字樣。
    空白的櫃號 (例如「FCIU9710111 - 40HC, - 40HC」的第 2 個) 不計入貨櫃
    號碼，但仍計入櫃型數量。"""
    seg_m = _KH100_VOLUME_SEG_RE.search(text)
    segment = seg_m.group(0) if seg_m else text
    entries = _KH100_CONTAINER_ENTRY_RE.findall(segment)
    vol_m = _KH100_VOLUME_M3_RE.search(text)
    m3 = vol_m.group(1) if vol_m else None
    if not entries:
        return (f"{m3} M3" if m3 else None), "N/A"
    type_counts: List[List] = []
    for _container_no, ctype in entries:
        for pair in type_counts:
            if pair[0] == ctype:
                pair[1] += 1
                break
        else:
            type_counts.append([ctype, 1])
    volume = " + ".join(f"{n} x {t}" for t, n in type_counts)
    if m3:
        volume = f"{volume} / {m3} M3"
    numbers = ", ".join(no for no, _ in entries if no)
    return volume, (numbers or "N/A")


def _kh100_order_no(text: str) -> Optional[str]:
    """Order No. 來源是「REFERENCE TYPE & NUMBER」這一行裡的 PON；沒有 PON
    才退回同一行的 Reference (跟上方 Date 旁邊獨立的 Reference 欄位無關)。"""
    ref_m = _KH100_REF_LINE_RE.search(text)
    segment = ref_m.group(1) if ref_m else ""
    pon_m = _KH100_PON_IN_LINE_RE.search(segment)
    if pon_m:
        return pon_m.group(1)
    ref2_m = _KH100_REFERENCE_IN_LINE_RE.search(segment)
    return ref2_m.group(1) if ref2_m else None


def _kh100_english_desc(raw: str) -> Optional[str]:
    """品名欄高棉文+英文並列，只取結尾那段英文；開頭字重複 (例「VGM VGM
    ADMINISTRATION FEE」) 去掉重複的第 1 個字。"""
    m = _KH100_ENGLISH_TAIL_RE.search(raw.strip())
    if not m:
        return None
    desc = re.sub(r"\s+", " ", m.group(1).strip())
    words = desc.split(" ")
    if len(words) > 1 and words[0] == words[1]:
        words = words[1:]
    return " ".join(words) or None


def _kh100_items(text: str) -> List[Dict]:
    """逐行比對費用明細列。項次號碼和描述可能分在兩行 (項次號碼單獨一行，
    中間再插一行高棉文殘字)，這種情況下品名那一行 (含 $ 金額) 本身就沒有
    開頭的項次號碼，直接取整行當內容即可，不用接回項次號碼 (不影響
    description/amount)。"""
    header_m = _KH100_ITEM_HEADER_RE.search(text)
    summary_m = _KH100_SUMMARY_LINE_RE.search(text)
    if not header_m or not summary_m:
        return []
    block = text[header_m.end():summary_m.start()]
    items: List[Dict] = []
    for raw_line in block.splitlines():
        line = raw_line.strip()
        if not line or "$" not in line:
            continue
        lead_m = _KH100_LEAD_NO_RE.match(line)
        rest = lead_m.group(2) if lead_m else line
        desc_part = rest.split("$", 1)[0]
        amounts = _KH100_AMOUNT_RE.findall(rest)
        if len(amounts) < 2:
            continue
        items.append({
            "description": _kh100_english_desc(desc_part),
            "amount": _kh100_amt(amounts[1]),
        })
    return items


def parse_kh100_usd(text: str) -> Dict:
    date_m = _KH100_DATE_RE.search(text)
    no_m = _KH100_NO_RE.search(text)
    customer_m = _KH100_CUSTOMER_RE.search(text)
    eta_m = _KH100_ETA_RE.search(text)
    etd_m = _KH100_ETD_RE.search(text)
    hbl_m = _KH100_HBL_RE.search(text)
    obl_m = _KH100_OBL_RE.search(text)
    vessel_m = _KH100_VESSEL_RE.search(text)
    volume, container_no = _kh100_volume_containers(text)

    header = {
        "invoice_no": no_m.group(1) if no_m else None,
        "invoice_date": (_format_date_en_from_month_name(
            date_m.group(1), date_m.group(2), int(date_m.group(3)) + 2000)
            if date_m else None),
        "supplier": "DHL Logistics (Cambodia) Ltd",
        "consignee": customer_m.group(1).strip() if customer_m else None,
        "order_no": _kh100_order_no(text),
        "arrive_date": _kh100_date_dash(eta_m.group(1)) if eta_m else "N/A",
        "onboard_date": _kh100_date_dash(etd_m.group(1)) if etd_m else "N/A",
        "bl_no": hbl_m.group(1) if hbl_m else None,
        "mbl_no": obl_m.group(1) if obl_m else None,
        "port_of_loading": _kh100_origin(text),
        "port_of_discharge": _kh100_destination(text),
        "volume": volume,
        "vessel": vessel_m.group(1).strip() if vessel_m else None,
        "container_no": container_no,
        "shipper": "N/A",
    }

    is_tax_invoice = bool(_KH100_ITEM_HEADER_RE.search(text) and
                           "VAT" in _KH100_ITEM_HEADER_RE.search(text).group(0))
    items = _kh100_items(text)
    if is_tax_invoice:
        summary_m = _KH100_SUMMARY_LINE_RE.search(text)
        summary_amounts = _KH100_AMOUNT_RE.findall(summary_m.group(1)) if summary_m else []
        vat_total = _kh100_amt(summary_amounts[2]) if len(summary_amounts) >= 3 else None
        items.append({"description": "VAT 10%", "amount": "N/A", "vat": vat_total})

    return {"header": {}, "items": [{**header, **it} for it in (items or [{}])]}


def _kh100_totals(text: str, which: str):
    summary_m = _KH100_SUMMARY_LINE_RE.search(text)
    if not summary_m:
        return None
    amounts = [_kh100_amt(a) for a in _KH100_AMOUNT_RE.findall(summary_m.group(1))]
    if not amounts:
        return None
    if which == "net":
        return amounts[1] if len(amounts) >= 2 else amounts[0]
    return amounts[-1]


register_supplier(
    "KH100_USD", "DHL Logistics (Cambodia) Ltd",
    detect_kh100_usd, parse_kh100_usd,
    multi_page=True,
    extract_total=lambda t: _kh100_totals(t, "net"),
    extract_grand_total=lambda t: _kh100_totals(t, "gross"),
)


# ===========================================================================
# 供應商 KH02-HMH_USD：HAI MAO HOUR (CAMBODIA) CO., LTD (柬埔寨，USD 計價)
# ===========================================================================
#
# Excel (.xlsx) 對帳單/發票，不是 PDF。核心引擎只交出「顯示中」工作表
# (read_spreadsheet() 已排除隱藏工作表)；statement／STATEMENT／
# statement(truck) 是彙總表，不轉 (使用者規定)。
#
# 同一家供應商有 4 種版面，用工作表內容判斷 (不是靠檔名，因為 Export/Import
# 資料夾常共用同一個檔名)：
#   A EXPORT TRUCKING (有「Delivery to」欄)：每一列是一趟車，Description 欄
#     放車牌或貨櫃號碼 (4 碼英文+7 碼數字 = 貨櫃，否則是車牌)。
#   B IMPORT TAX INVOICE (有「Container No」欄，標題 TAX INVOICE)：每個工作表
#     (DN (n)) 各一張發票，費用列抓自「No. Description Qty Price Amount」表。
#   C IMPORT REIMBURSEMENT (標題含 REIMBURSEMENT)：代墊款，版面同 B，但
#     INVOICE NO 要用「No.HMHPC…」，原本的「Invoice No」欄其實是第三方/
#     客戶單號，放 Order No.。VAT(10%) 常是 0，也要照填 (不是 N/A)。
#   D OFFICIAL RECEIPT (標題 OFFICIAL RECEIPT)：付款收據不是供應商帳單，
#     金額已經算在 B/C 裡，轉檔會重複計算，所以不轉任何費用列 (使用者規定)。
#
# 表頭「標籤: 值」的位置會變 (例如 Invoice No 在 H8 或 G10)，一律用標籤文字
# 搜尋儲存格，不假設固定欄位位置 (_hmh_text()/_hmh_num_value())。

_HMH_SUPPLIER_NAME = "HAI MAO HOUR (CAMBODIA) CO., LTD"


def detect_hmh(text: str) -> bool:
    return _HMH_SUPPLIER_NAME in text.upper()


_HMH_TO_RE = re.compile(r"^TO\s*[:៖]\s*(.+)$", re.IGNORECASE)
_HMH_HMHPC_RE = re.compile(r"No\.\s*(HMHPC\S+)", re.IGNORECASE)
_HMH_DATE_RE = re.compile(r"(\d{1,2})-([A-Za-z]+)-(\d{4})")
_HMH_DDMMYY_RE = re.compile(r"^(\d{1,2})\.(\d{1,2})\.(\d{2})$")
_HMH_CONTAINER_RE = re.compile(r"^[A-Z]{4}\d{7}$")
_HMH_QTY_FCL_RE = re.compile(r"^(\d+)[Xx](\d+'?)$")


def _hmh_right_value(rows: List[list], label: str, max_row: int = 70, exclude: Optional[str] = None):
    """掃描含 label 文字的儲存格 (大小寫不拘)：值可能接在同一格冒號 (: 或
    Khmer ៖) 後面，也可能在右邊第一個非空儲存格 (型態不轉換，數字維持數字，
    可能也是冒號開頭的文字)。找不到回傳 None。

    一格裡可能塞了好幾行不同標籤 (例如「Invoice No៖...\nDate No៖...\n
    No.HMHPC...」)：冒號後的值只取同一行，不能跨行——cell 的值要先按原始
    換行拆開逐行比對 (_vn_text() 會把換行壓成空白，用在整格會讓冒號比對
    吃到下一行的文字)，找到值才整段回傳最後再 _vn_text() 清一次空白。"""
    label_u = label.upper()
    colon_re = re.compile(re.escape(label) + r"\s*[:៖]\s*(\S.*)$", re.IGNORECASE)
    for row in rows[:max_row]:
        for j, cell in enumerate(row):
            text = _vn_text(cell)
            if not text or label_u not in text.upper():
                continue
            if exclude and exclude in text.upper():
                continue
            for line in str(cell).split("\n"):
                line_text = _vn_text(line)
                if label_u not in line_text.upper():
                    continue
                m = colon_re.search(line_text)
                if m:
                    return m.group(1).strip()
            for k in range(j + 1, len(row)):
                if row[k] not in (None, ""):
                    return row[k]
            return None
    return None


def _hmh_text(rows: List[list], label: str, max_row: int = 70) -> Optional[str]:
    val = _hmh_right_value(rows, label, max_row)
    if val in (None, ""):
        return None
    text = re.sub(r"^[:៖]\s*", "", str(val)).strip()
    return text or None


def _hmh_num_value(rows: List[list], label: str, max_row: int = 70,
                    exclude: Optional[str] = None) -> Optional[float]:
    return _vn_num(_hmh_right_value(rows, label, max_row, exclude=exclude))


def _hmh_consignee(rows: List[list], max_row: int = 20) -> Optional[str]:
    for row in rows[:max_row]:
        for cell in row:
            m = _HMH_TO_RE.match(_vn_text(cell))
            if m:
                return m.group(1).strip()
    return None


def _hmh_invoice_date(rows: List[list]) -> str:
    date_m = _HMH_DATE_RE.match(_hmh_text(rows, "Date No") or "")
    if not date_m:
        return "N/A"
    return _format_date_en_from_month_name(*date_m.groups()) or "N/A"


def _hmh_ddmmyy(text: Optional[str]) -> Optional[str]:
    """'01.12.25' (dd.mm.yy，兩位數年份，這批帳單都是 20XX 年) -> 'DD Mon YYYY'。"""
    m = _HMH_DDMMYY_RE.match(text or "")
    if not m:
        return None
    day, month, yy = m.groups()
    return _format_date_en(day, month, f"20{yy}")


def _hmh_qty(text: Optional[str]) -> Optional[str]:
    """"1X40'" -> "1 x 40'"；"2.5T"/"5T" 這類噸數照原文。"""
    if not text:
        return None
    m = _HMH_QTY_FCL_RE.match(text)
    return f"{m.group(1)} x {m.group(2)}" if m else text


def _hmh_container_list(raw: Optional[str]) -> str:
    """空運 (值是 "AIR") 填 N/A；一格裡換行塞好幾個櫃號時用 ", " 連接。"""
    if not raw or raw.strip().upper() == "AIR":
        return "N/A"
    parts = [p.strip() for p in re.split(r"[\n,]+", raw) if p.strip()]
    return ", ".join(parts) if parts else "N/A"


_HMH_OPENPYXL_CACHE: Dict[str, object] = {}


def _hmh_cell_fallback(path: Optional[str], sheet_name: Optional[str], row0: int, col0: int):
    """calamine 讀不到值時 (例如公式結果是 #REF! 錯誤，read_spreadsheet() 只給
    空字串) 改用 openpyxl 補讀這一格的快取值，取得原帳單實際顯示的文字 (照抄
    原文，含錯誤訊息，不自行清理，見 CLAUDE.md「描述文字預設照抄原文」)。
    row0/col0 是 0 起算的列/欄號，跟 SheetBook 的列資料索引一致。"""
    if not path or not sheet_name:
        return None
    wb = _HMH_OPENPYXL_CACHE.get(path)
    if wb is None:
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=True, read_only=True)
        _HMH_OPENPYXL_CACHE[path] = wb
    if sheet_name not in wb.sheetnames:
        return None
    return wb[sheet_name].cell(row=row0 + 1, column=col0 + 1).value


def _hmh_goods_row(rows: List[list], path: Optional[str] = None,
                    sheet_name: Optional[str] = None, max_row: int = 40):
    """回傳 (Container No 或 'AIR', Quantity, Weight)，從『Container No /
    Quantity / Description of Goods / Weight』表頭往下一列找對應欄位的值
    (欄位位置不固定)。Quantity/Weight 在 calamine 讀不到時 (公式結果是 #REF!
    之類的錯誤)，退而用 _hmh_cell_fallback() 補讀原帳單實際顯示的文字。"""
    for i, row in enumerate(rows[:max_row]):
        cols: Dict[str, int] = {}
        for j, cell in enumerate(row):
            text = _vn_text(cell).upper()
            if text == "CONTAINER NO":
                cols["container"] = j
            elif text == "QUANTITY":
                cols["qty"] = j
            elif text == "WEIGHT":
                cols["weight"] = j
        if "container" not in cols or i + 1 >= len(rows):
            continue
        value_row = rows[i + 1]
        # container 不用 _vn_text()：一格裡多個櫃號用換行分隔 (例 "KOCU4096938\n
        # HMMU6247390")，_vn_text() 會把換行壓成空白，換行要保留給
        # _hmh_container_list() 切開每個櫃號。
        container_cell = _vn_cell(value_row, cols.get("container"))
        container = str(container_cell).strip() if container_cell not in (None, "") else None
        qty = _vn_text(_vn_cell(value_row, cols.get("qty"))) or None
        weight = _vn_text(_vn_cell(value_row, cols.get("weight"))) or None
        if not qty and "qty" in cols:
            fallback = _hmh_cell_fallback(path, sheet_name, i + 1, cols["qty"])
            qty = str(fallback).strip() if fallback not in (None, "") else qty
        if not weight and "weight" in cols:
            fallback = _hmh_cell_fallback(path, sheet_name, i + 1, cols["weight"])
            weight = str(fallback).strip() if fallback not in (None, "") else weight
        return container, qty, weight
    return None, None, None


def _hmh_fee_header(rows: List[list], max_row: int = 40):
    """找費用明細表的表頭列 (同時有 Description 跟 Amount 的那一列)，回傳
    (列 index, {欄位: 欄號})。欄位位置不固定，用表頭文字開頭比對。"""
    for i, row in enumerate(rows[:max_row]):
        found: Dict[str, int] = {}
        for j, cell in enumerate(row):
            text = _vn_text(cell).upper()
            if not text:
                continue
            if text.startswith("DESCRIPTION") and "desc" not in found:
                found["desc"] = j
            elif text.startswith("AMOUNT") and "amount" not in found:
                found["amount"] = j
            elif text.startswith("QTY") and "qty" not in found:
                found["qty"] = j
            elif text.startswith("DELIVERY TO") and "delivery" not in found:
                found["delivery"] = j
            elif text == "DATE" and "date" not in found:
                found["date"] = j
        if "desc" in found and "amount" in found:
            return i, found
    return None, {}


def _hmh_fee_rows(rows: List[list], head_i: Optional[int]) -> List[list]:
    """費用明細表表頭之後、到「Total Balance Due」合計列為止的那些列。一定要
    在「Total Balance Due」就停下來，不能只是跳過它繼續掃——它下面的
    "Rate"／匯率、Riel 金額那幾列剛好落在跟 Description/Amount 相同的欄位，
    內容是數字 (例 Rate 欄 "4018")，會被誤判成一筆假的費用列 (desc="4018")。"""
    if head_i is None:
        return []
    out = []
    for row in rows[head_i + 1:]:
        if any("TOTAL BALANCE DUE" in _vn_text(v).upper() for v in row if _vn_text(v)):
            break
        out.append(row)
    return out


def _hmh_fee_items(rows: List[list], head_i: Optional[int], cols: Dict[str, int],
                    header: Dict) -> List[Dict]:
    """IMPORT TAX INVOICE / REIMBURSEMENT 共用：逐列讀費用名稱/金額 (照抄原文)。"""
    items: List[Dict] = []
    for row in _hmh_fee_rows(rows, head_i):
        desc = _vn_text(_vn_cell(row, cols.get("desc")))
        amount = _vn_num(_vn_cell(row, cols.get("amount")))
        if not desc or amount is None:
            continue
        items.append({**header, "description": desc.strip(), "amount": amount, "vat": "N/A"})
    return items


def _hmh_vat_item(rows: List[list], header: Dict) -> Optional[Dict]:
    """VAT 只有合計：獨立一列「VAT 10%」，AMOUNT = N/A，VAT = VAT(10%) 金額
    (0 也照填，使用者規定)。"""
    vat_total = _hmh_num_value(rows, "VAT(10%)")
    if vat_total is None:
        return None
    return {**header, "description": "VAT 10%", "amount": "N/A", "vat": round(vat_total, 2)}


def _hmh_totals_pair(rows: List[list]) -> Dict[str, Optional[float]]:
    return {"total": _hmh_num_value(rows, "TOTAL BALANCE DUE"),
            "grand_total": _hmh_num_value(rows, "GRAND TOTAL", exclude="RIEL")}


def _hmh_parse_export(rows: List[list], sheet_name: Optional[str] = None) -> Dict:
    """格式 A：EXPORT TRUCKING (工作表「Trucking fee」)，每一列是一趟車。"""
    header = {
        "invoice_no": _hmh_text(rows, "Invoice No") or "N/A",
        "invoice_date": _hmh_invoice_date(rows),
        "supplier": _HMH_SUPPLIER_NAME,
        "consignee": _hmh_consignee(rows) or "N/A",
        "order_no": "N/A", "arrive_date": "N/A",
        "bl_no": "N/A", "mbl_no": "N/A", "port_of_loading": "N/A", "shipper": "N/A",
        # 標記這筆費用來自哪張工作表，給 audit_invoice_totals() 的「同一個
        # invoice_no 剛好出現在兩張不同工作表」時各自獨立稽核用 (見
        # _hmh_totals() 的 "sheet" 鍵說明)。
        "_vt_sheet": sheet_name,
    }
    head_i, cols = _hmh_fee_header(rows)
    items: List[Dict] = []
    for row in _hmh_fee_rows(rows, head_i):
        desc = _vn_text(_vn_cell(row, cols.get("desc")))
        amount = _vn_num(_vn_cell(row, cols.get("amount")))
        if not desc or amount is None:
            continue
        # Description 欄是車牌 (例 3C-4360) 或貨櫃號碼 (4 碼英文+7 碼數字)；
        # 貨櫃號碼 -> Container no.，車牌 -> Vessel (見區塊說明)。
        is_container = bool(_HMH_CONTAINER_RE.match(desc.upper()))
        items.append({
            **header, "description": "TRUCKING", "amount": amount, "vat": "N/A",
            "onboard_date": _hmh_ddmmyy(_vn_text(_vn_cell(row, cols.get("date")))) or "N/A",
            "port_of_discharge": _vn_text(_vn_cell(row, cols.get("delivery"))) or "N/A",
            "volume": _hmh_qty(_vn_text(_vn_cell(row, cols.get("qty")))) or "N/A",
            "vessel": "N/A" if is_container else desc,
            "container_no": desc if is_container else "N/A",
        })
    vat_item = _hmh_vat_item(rows, header)
    if vat_item and items:
        items.append(vat_item)
    return {"header": header, "items": items, "totals": _hmh_totals_pair(rows)}


def _hmh_shipment_header(rows: List[list], invoice_no: Optional[str],
                          path: Optional[str] = None, sheet_name: Optional[str] = None) -> Dict:
    """IMPORT TAX INVOICE / REIMBURSEMENT 共用的抬頭 (Vessel/From/
    Destination/B/L No/Container No/Quantity/Weight)。"""
    container_raw, qty_raw, weight_raw = _hmh_goods_row(rows, path, sheet_name)
    volume = f"{qty_raw} / {weight_raw}" if qty_raw and weight_raw else "N/A"
    return {
        "invoice_no": invoice_no or "N/A",
        "invoice_date": _hmh_invoice_date(rows),
        "supplier": _HMH_SUPPLIER_NAME,
        "consignee": _hmh_consignee(rows) or "N/A",
        "arrive_date": "N/A", "mbl_no": "N/A",
        "bl_no": _hmh_text(rows, "B/L No") or "N/A",
        "port_of_loading": _hmh_text(rows, "From") or "N/A",
        "port_of_discharge": _hmh_text(rows, "Destination") or "N/A",
        "volume": volume,
        "vessel": _hmh_text(rows, "Vessel Name") or "N/A",
        "container_no": _hmh_container_list(container_raw),
        # 標記這筆費用來自哪張工作表：原帳單偶爾把同一個「No.HMHPC…」編號
        # 重複印在兩張不同工作表上 (帳單自己的編號錯誤，不是擷取錯誤，照抄
        # 原文不改 parse)，只靠 invoice_no 分組稽核會把兩張各自獨立、各自
        # 合計的發票誤併成一張。給 audit_invoice_totals() 的 "sheet" 鍵
        # (見 _hmh_totals()) 各自獨立稽核用，跟 suppliers_china_streamlit.py/
        # suppliers_vietnam_streamlit.py 既有的 "_vt_sheet" 慣例一致。
        "_vt_sheet": sheet_name,
    }


def _hmh_parse_import_tax(rows: List[list], path: Optional[str] = None,
                           sheet_name: Optional[str] = None) -> Dict:
    """格式 B：IMPORT TAX INVOICE (工作表 DN (n)，每個工作表各一張發票)。"""
    header = _hmh_shipment_header(rows, _hmh_text(rows, "Invoice No"), path, sheet_name)
    header["order_no"] = "N/A"
    head_i, cols = _hmh_fee_header(rows)
    items = _hmh_fee_items(rows, head_i, cols, header)
    vat_item = _hmh_vat_item(rows, header)
    if vat_item and items:
        items.append(vat_item)
    return {"header": header, "items": items, "totals": _hmh_totals_pair(rows)}


def _hmh_parse_reimbursement(rows: List[list], path: Optional[str] = None,
                              sheet_name: Optional[str] = None) -> Dict:
    """格式 C：IMPORT REIMBURSEMENT (代墊款；工作表 DN (n))。"No.HMHPC…" 才是
    HMH 自己的代墊款號碼 (INVOICE NO)；"Invoice No" 欄其實是客戶/第三方的
    單號 (Order No.，見區塊說明)。"""
    hmhpc_no = None
    for row in rows[:20]:
        for cell in row:
            m = _HMH_HMHPC_RE.search(_vn_text(cell))
            if m:
                hmhpc_no = m.group(1)
                break
        if hmhpc_no:
            break
    header = _hmh_shipment_header(rows, hmhpc_no, path, sheet_name)
    header["order_no"] = _hmh_text(rows, "Invoice No") or "N/A"
    head_i, cols = _hmh_fee_header(rows)
    items = _hmh_fee_items(rows, head_i, cols, header)
    vat_item = _hmh_vat_item(rows, header)
    if vat_item and items:
        items.append(vat_item)
    return {"header": header, "items": items, "totals": _hmh_totals_pair(rows)}


def _hmh_flat_text(rows: List[list]) -> str:
    return " ".join(_vn_text(v) for row in rows for v in row if _vn_text(v)).upper()


def _hmh_invoice_blocks(book) -> List[Dict]:
    """逐工作表判斷版面並擷取：statement／STATEMENT／statement(truck) 是
    彙總表不轉；OFFICIAL RECEIPT 是付款收據，不轉任何費用列 (使用者規定，
    見區塊說明 D)。用工作表內容判斷格式，不是靠檔名 (Export/Import 資料夾
    常共用同一個檔名)。"""
    parsed: List[Dict] = []
    for name, rows in book.sheets:
        if "STATEMENT" in name.upper():
            continue
        text_upper = _hmh_flat_text(rows)
        if "OFFICIAL RECEIPT" in text_upper:
            continue
        if "REIMBURSEMENT" in text_upper:
            result = _hmh_parse_reimbursement(rows, book.path, name)
        elif "DELIVERY TO" in text_upper:
            result = _hmh_parse_export(rows, name)
        elif "CONTAINER NO" in text_upper:
            result = _hmh_parse_import_tax(rows, book.path, name)
        else:
            continue
        if result["items"]:
            result["sheet"] = name
            parsed.append(result)
    return parsed


def parse_hmh_sheets(book) -> List[Dict]:
    return [{"header": p["header"], "items": p["items"]} for p in _hmh_invoice_blocks(book)]


def _hmh_totals(book) -> List[Dict]:
    """每個工作表各自回傳一筆合計，帶 "sheet" 鍵：原帳單偶爾把同一個
    invoice_no 重複印在兩張不同工作表上時，audit_invoice_totals() 會依
    "sheet" 鍵 + 費用列的 "_vt_sheet" 標記，分別比對每張工作表自己的合計，
    不會把兩張各自獨立的發票誤併成一張勾稽 (見 _hmh_shipment_header()/
    _hmh_parse_export() 的 "_vt_sheet" 說明)。"""
    entries = []
    for p in _hmh_invoice_blocks(book):
        t = p["totals"]
        entries.append({
            "invoice_no": p["header"].get("invoice_no"), "sheet": p["sheet"],
            "total": t.get("total"), "grand_total": t.get("grand_total"),
            "final_total": None,
        })
    return entries


register_supplier(
    "KH02-HMH_USD", _HMH_SUPPLIER_NAME, detect_hmh, None,
    sheet_parse=parse_hmh_sheets, sheet_totals=_hmh_totals,
)
