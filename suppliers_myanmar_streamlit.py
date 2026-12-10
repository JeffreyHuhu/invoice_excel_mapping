# -*- coding: utf-8 -*-
"""
suppliers_myanmar_streamlit.py
===============================
緬甸供應商 (MM01~) 的 detect_xxx()/parse_xxx()，用 register_supplier()
註冊到 extract_utils_streamlit.SUPPLIER_REGISTRY。寫法仿照
suppliers_indonesia_streamlit.py / suppliers_vietnam_streamlit.py。

跟其他國家共用 suppliers_common_streamlit.py 的工具函式。
"""

import re
from typing import Dict, List, Optional

from extract_utils_streamlit import register_supplier
from suppliers_common_streamlit import _format_date_en, _format_date_en_from_month_name


# ===========================================================================
# 供應商 MM01：ORIENTAL POWER LOGISTICS CO., LTD. (曜捷運通，台灣開單，
# Dest 是緬甸 YANGON) 的 "OUTBOUND INVOICE"，USD 計價
# ===========================================================================
#
# 版面：可編輯 PDF (有文字層)。頁首公司名稱/地址/電話/Remark 銀行資料每個字
# 重複 4 次 (粗體疊印)，不拿來用；公司名稱固定填 _MM01_SUPPLIER。表頭欄位
# (DATE/S/O#/FILE NO/HB/L/ON BOARD/MESSR/POL/Dest/CNEE/VSL/VOY/LINE/(CBM)/
# (KGS)/CNTR NO) 都是乾淨文字，不受疊印影響。
#
# 曜捷運通同一家公司也開「印尼」線的美金 Debit Note (見
# suppliers_indonesia_streamlit.py 的 OPL_USD)，版面幾乎一樣；用 Dest/CNEE
# 裡的 "MYANMAR" 區分成獨立供應商 MM01 (detect_opl_usd() 已經排除
# "MYANMAR" 的帳單，交給這裡認)。不要改 OPL_USD 的擷取規則。
#
# VAT：帳單完全沒有稅金欄 (vat 全部留 None，不傳 extract_grand_total，
# 見 CLAUDE.md VAT 分類第 3 種)。查核只做「費用加總 = 帳單印的合計
# US$ 小計」(extract_total)。
#
# 不填 (照修改說明)：QUANTITY、UNIT PRICE、PAYER、PREPAID AMT、CLOSING、
# Sales、Issue Place、(KGS)、P'KGS、匯率 (US$1=NT$)、銀行資料、經辦人、
# Arrive Date、MBL NO.、Shipper (都填 "N/A")。

_MM01_SUPPLIER = "ORIENTAL POWER LOGISTICS CO., LTD."


def detect_mm01(text: str) -> bool:
    upper = text.upper()
    return "OUTBOUND INVOICE" in upper and "MYANMAR" in upper


def _mm01_num(value: Optional[str]):
    if not value:
        return None
    try:
        return float(value.replace(",", ""))
    except ValueError:
        return None


def _mm01_trim(value: Optional[str]) -> Optional[str]:
    """CBM 數字去掉多餘的小數尾數 0 ('11.830' -> '11.83'、'2.918' 不變)。"""
    num = _mm01_num(value)
    return f"{num:g}" if num is not None else None


# 費用列："名稱 數量(整櫃櫃型/SET/SHPT/MINI) USD 單價 AMT PAYER US$ PREPAID AMT"，
# 例如「Ocean Freight 1X20'GP USD 720.00 720.00 Idea (Macao Comm US$ 720.00」、
# 「POL-CFS CHG(EXW-BSN) MINI USD 9.00 9.00 Idea (Macao Comm US$ 9.00」。
_MM01_ITEM_RE = re.compile(
    r"^(?P<desc>[A-Za-z][A-Za-z0-9/&().,'\- ]*?)\s+"
    r"(?P<qty>\d+X\d{2}'?[A-Z]{0,3}|MINI|[\d.,]+\s*[A-Z]+)\s+"
    r"USD\s+(?P<price>[\d.,]+)\s+(?P<amount>[\d.,]+)\s+"
    r"(?P<payer>.+?)\s+US\$\s*(?P<prepaid>[\d.,]+)\s*$")

_MM01_DATE_RE = re.compile(r"(?m)^DATE\s*:\s*(\d{1,2})/(\d{1,2})/(\d{4})\s*$")
_MM01_SO_RE = re.compile(r"S/O#\s*:\s*(\S+)")
_MM01_FILE_NO_RE = re.compile(r"FILE NO\s*:\s*(\S+)")
_MM01_HBL_RE = re.compile(r"HB/L\s*:\s*(\S+)")
_MM01_ONBOARD_RE = re.compile(r"ON BOARD\s*:\s*([A-Z]{3})\.?\s*(\d{1,2})\s*,\s*(\d{4})")
_MM01_POL_RE = re.compile(r"(?m)^POL\s*:\s*(.+?)\s*$")
_MM01_DEST_RE = re.compile(r"(?m)^Dest\s*:\s*(.+?)\s*$")
_MM01_CNEE_RE = re.compile(r"CNEE\s*:\s*(.+?)\s+CLOSING\s*:")
_MM01_VESSEL_RE = re.compile(r"VSL/VOY/LINE\s*:\s*(.+?)\s+Sales\s*:")
_MM01_CBM_RE = re.compile(r"\(CBM\)\s*:\s*([\d.,]+)")
_MM01_CNTR_LINE_RE = re.compile(r"(?m)^CNTR NO\s*:\s*(.+?)\s*$")
_MM01_ITEM_BLOCK_RE = re.compile(
    r"(?s)ITEM\s+NAME\s+QUANTITY\s+UNIT\s+PRICE\s+AMT\s+PAYER\s+PREPAID\s+AMT\s*\n"
    r"(.*?)\n\s*(?:US\$|Remark)")


def _mm01_containers(text: str):
    """CNTR NO 那一行，可能多個櫃用逗號連接；回傳 [(櫃號, 櫃型), ...]。"""
    m = _MM01_CNTR_LINE_RE.search(text)
    if not m:
        return []
    out = []
    for entry in m.group(1).split(","):
        entry = entry.strip()
        if "/" in entry:
            no, size = entry.split("/", 1)
            out.append((no.strip(), size.strip()))
    return out


def _mm01_volume(containers, cbm: Optional[str]) -> Optional[str]:
    """「CNTR NO 的櫃型 + CBM」統一寫法 (使用者修改說明指定)：
    「1 x 20'GP / 2.918 CBM」。同一張帳單只有一種櫃型 (目前樣本都如此)，
    用第 1 個櫃型、全部櫃子的數量。"""
    if not containers or not cbm:
        return None
    return f"{len(containers)} x {containers[0][1]} / {cbm} CBM"


def _mm01_items(text: str) -> List[Dict]:
    """逐行比對 _MM01_ITEM_RE；比對不到、前面已經有品項的行，視為品名續行，
    接回前一筆的 description (例如「POL Documentation Fee」+「(DOC)」->
    「POL Documentation Fee (DOC)」)。"""
    block_m = _MM01_ITEM_BLOCK_RE.search(text)
    block = block_m.group(1) if block_m else ""
    items: List[Dict] = []
    for line in block.splitlines():
        line = line.strip()
        if not line:
            continue
        m = _MM01_ITEM_RE.match(line)
        if m:
            items.append({
                "description": m.group("desc").strip(),
                "amount": _mm01_num(m.group("amount")),
                "vat": None,
            })
        elif items:
            items[-1]["description"] = f"{items[-1]['description']} {line}".strip()
    return items


def _mm01_total(text: str) -> Optional[float]:
    """明細表下方獨立一行的合計「US$ x,xxx.xx」(跟品項同一行的 US$ 不算，
    那些後面還有 PAYER 等其他文字)。"""
    m = re.search(r"(?m)^\s*US\$\s*([\d,]+\.\d{2})\s*$", text)
    return _mm01_num(m.group(1)) if m else None


def parse_mm01(text: str) -> Dict:
    date_m = _MM01_DATE_RE.search(text)
    so_m = _MM01_SO_RE.search(text)
    file_no_m = _MM01_FILE_NO_RE.search(text)
    hbl_m = _MM01_HBL_RE.search(text)
    onboard_m = _MM01_ONBOARD_RE.search(text)
    pol_m = _MM01_POL_RE.search(text)
    dest_m = _MM01_DEST_RE.search(text)
    cnee_m = _MM01_CNEE_RE.search(text)
    vessel_m = _MM01_VESSEL_RE.search(text)
    cbm_m = _MM01_CBM_RE.search(text)
    containers = _mm01_containers(text)
    cbm = _mm01_trim(cbm_m.group(1).replace(",", "")) if cbm_m else None

    header = {
        "invoice_no": file_no_m.group(1) if file_no_m else None,
        "invoice_date": (_format_date_en(date_m.group(2), date_m.group(1), date_m.group(3))
                         if date_m else None),
        "supplier": _MM01_SUPPLIER,
        "consignee": cnee_m.group(1).strip() if cnee_m else None,
        "order_no": so_m.group(1) if so_m else None,
        "arrive_date": "N/A",
        "onboard_date": (_format_date_en_from_month_name(
            onboard_m.group(2), onboard_m.group(1), onboard_m.group(3)) if onboard_m else None),
        "bl_no": hbl_m.group(1) if hbl_m else None,
        "mbl_no": "N/A",
        "port_of_loading": pol_m.group(1).strip() if pol_m else None,
        "port_of_discharge": dest_m.group(1).strip() if dest_m else None,
        "volume": _mm01_volume(containers, cbm),
        "vessel": vessel_m.group(1).strip() if vessel_m else None,
        "container_no": ", ".join(no for no, _ in containers) if containers else None,
        "shipper": "N/A",
    }
    items = _mm01_items(text) or [{}]
    return {"header": {}, "items": [{**header, **it} for it in items]}


register_supplier(
    "MM01", _MM01_SUPPLIER,
    detect_mm01, parse_mm01,
    extract_total=_mm01_total,
)
