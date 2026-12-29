# -*- coding: utf-8 -*-
"""
suppliers_myanmar_streamlit.py
===============================
緬甸供應商 (MM02~) 的 detect_xxx()/parse_xxx()，用 register_supplier()
註冊到 extract_utils_streamlit.SUPPLIER_REGISTRY。寫法仿照
suppliers_indonesia_streamlit.py / suppliers_vietnam_streamlit.py。

編號跟「261216彙總各區物流費用」緬分頁的序號一致 (使用者 2026-12-23 指定)，
不是依建立順序編號，所以號碼不連續：MM02 曜捷運通(序號2)、MM03 Maersk
(序號3)、MM06 Kuehne+Nagel(序號6)、MM08 DSV(序號8)、MM09 長榮物流
(序號9，EVERGREEN LOGISTICS CORP.，2026-12-24 建立)、MM10 Hutchison
(序號10，2026-12-24 建立)、MM11 TRANS WAGON INTENATIONAL(HK) CO.,LTD
(序號11，英文資料夾名稱「WAGON」，2026-12-29 建立；序號11 實際是 TRANS
WAGON，不是本檔案先前註解猜測的「華泓國際運輸」，已更正)。

跟其他國家共用 suppliers_common_streamlit.py 的工具函式。
"""

import datetime
import re
from typing import Dict, List, Optional

import pdfplumber

from extract_utils_streamlit import register_supplier
from suppliers_common_streamlit import (
    _format_date_en, _format_date_en_from_month_name, _dsv_parse_date,
    _vn_text, _vn_num, _vn_amount, _vn_cell, has_hutchison_logistics_header,
)


# ===========================================================================
# 供應商 MM02：ORIENTAL POWER LOGISTICS CO., LTD. (曜捷運通，台灣開單，
# Dest 是緬甸 YANGON) 的 "OUTBOUND INVOICE"，USD 計價
# ===========================================================================
#
# 版面：可編輯 PDF (有文字層)。頁首公司名稱/地址/電話/Remark 銀行資料每個字
# 重複 4 次 (粗體疊印)，不拿來用；公司名稱固定填 _MM02_SUPPLIER。表頭欄位
# (DATE/S/O#/FILE NO/HB/L/ON BOARD/MESSR/POL/Dest/CNEE/VSL/VOY/LINE/(CBM)/
# (KGS)/CNTR NO) 都是乾淨文字，不受疊印影響。
#
# 曜捷運通同一家公司也開「印尼」線的美金 Debit Note (見
# suppliers_indonesia_streamlit.py 的 OPL_USD)，版面幾乎一樣；用 Dest/CNEE
# 裡的 "MYANMAR" 區分成獨立供應商 MM02 (detect_opl_usd() 已經排除
# "MYANMAR" 的帳單，交給這裡認)。不要改 OPL_USD 的擷取規則。
#
# VAT：帳單完全沒有稅金欄 (vat 全部留 None，不傳 extract_grand_total，
# 見 CLAUDE.md VAT 分類第 3 種)。查核只做「費用加總 = 帳單印的合計
# US$ 小計」(extract_total)。
#
# 不填 (照修改說明)：QUANTITY、UNIT PRICE、PAYER、PREPAID AMT、CLOSING、
# Sales、Issue Place、(KGS)、P'KGS、匯率 (US$1=NT$)、銀行資料、經辦人、
# Arrive Date、MBL NO.、Shipper (都填 "N/A")。

_MM02_SUPPLIER = "ORIENTAL POWER LOGISTICS CO., LTD."


def detect_mm02(text: str) -> bool:
    upper = text.upper()
    return "OUTBOUND INVOICE" in upper and "MYANMAR" in upper


def _mm02_num(value: Optional[str]):
    if not value:
        return None
    try:
        return float(value.replace(",", ""))
    except ValueError:
        return None


def _mm02_trim(value: Optional[str]) -> Optional[str]:
    """CBM 數字去掉多餘的小數尾數 0 ('11.830' -> '11.83'、'2.918' 不變)。"""
    num = _mm02_num(value)
    return f"{num:g}" if num is not None else None


# 費用列："名稱 數量(整櫃櫃型/SET/SHPT/MINI/CBM) 單價幣別 單價 AMT PAYER 結算幣別
# PREPAID AMT"，例如「Ocean Freight 1X20'GP USD 720.00 720.00 Idea (Macao Comm
# US$ 720.00」、「POL-CFS CHG(EXW-BSN) MINI USD 9.00 9.00 Idea (Macao Comm
# US$ 9.00」。
# 單價偶爾不是 USD (抽樣 2026-12-10 發現)：
#   - 單價幣別 CNY (WEIGHTING CHARGE/TRUCK CHARGE/PICK UP CHARGE/GATE CHARGE
#     等地雜費)：AMT 欄是人民幣，要用句尾「US$ 換算後金額」當 AMOUNT。
#   - 單價幣別直接寫 "US$" 而不是 "USD" (CES-2602000043)。
#   - 句尾結算欄位是「NT$ 新台幣」而不是「US$」(SZXRGN26050014/020)：這種單價
#     本身是 USD 計價，AMT 欄本來就是美金，直接用 AMT。
# 規則：單價幣別是 USD/US$ 時取 AMT 欄；不是的話 (CNY 等) 改取句尾換算後的
# US$ 金額 (NT$ 換算後金額不是美金，不會出現在 CNY 單價列，不用處理)。
_MM02_ITEM_RE = re.compile(
    r"^(?P<desc>[A-Za-z][A-Za-z0-9/&().,'+\- ]*?)\s+"
    r"(?P<qty>\d+X\d{2}'?[A-Z]{0,3}|MINI|[\d.,]+\s*[A-Z]+)\s+"
    r"(?P<cur>[A-Z]{3}|US\$)\s+(?P<price>[\d.,]+)\s+(?P<amt>[\d.,]+)\s+"
    r"(?P<payer>.+?)\s+(?:US\$|NT\$)\s*(?P<term>[\d,]+(?:\.\d+)?)\s*$")

_MM02_DATE_RE = re.compile(r"(?m)^DATE\s*:\s*(\d{1,2})/(\d{1,2})/(\d{4})\s*$")
_MM02_SO_RE = re.compile(r"S/O#\s*:\s*(\S+)")
_MM02_FILE_NO_RE = re.compile(r"FILE NO\s*:\s*(\S+)")
_MM02_HBL_RE = re.compile(r"HB/L\s*:\s*(\S+)")
_MM02_ONBOARD_RE = re.compile(r"ON BOARD\s*:\s*([A-Z]{3})\.?\s*(\d{1,2})\s*,\s*(\d{4})")
_MM02_POL_RE = re.compile(r"(?m)^POL\s*:\s*(.+?)\s*$")
_MM02_DEST_RE = re.compile(r"(?m)^Dest\s*:\s*(.+?)\s*$")
_MM02_CNEE_RE = re.compile(r"CNEE\s*:\s*(.+?)\s+CLOSING\s*:")
_MM02_VESSEL_RE = re.compile(r"VSL/VOY/LINE\s*:\s*(.+?)\s+Sales\s*:")
_MM02_CBM_RE = re.compile(r"\(CBM\)\s*:\s*([\d.,]+)")
_MM02_CNTR_LINE_RE = re.compile(r"(?m)^CNTR NO\s*:\s*(.+?)\s*$")
_MM02_ITEM_BLOCK_RE = re.compile(
    r"(?s)ITEM\s+NAME\s+QUANTITY\s+UNIT\s+PRICE\s+AMT\s+PAYER\s+PREPAID\s+AMT\s*\n"
    r"(.*?)\n\s*(?:US\$|TOTAL:|Remark)")


def _mm02_containers(text: str):
    """CNTR NO 那一行，可能多個櫃用逗號連接；回傳 [(櫃號, 櫃型), ...]。"""
    m = _MM02_CNTR_LINE_RE.search(text)
    if not m:
        return []
    out = []
    for entry in m.group(1).split(","):
        entry = entry.strip()
        if "/" in entry:
            no, size = entry.split("/", 1)
            out.append((no.strip(), size.strip()))
    return out


def _mm02_volume(containers, cbm: Optional[str]) -> Optional[str]:
    """「CNTR NO 的櫃型 + CBM」統一寫法 (使用者修改說明指定)：
    「1 x 20'GP / 2.918 CBM」。同一張帳單只有一種櫃型 (目前樣本都如此)，
    用第 1 個櫃型、全部櫃子的數量。"""
    if not containers or not cbm:
        return None
    return f"{len(containers)} x {containers[0][1]} / {cbm} CBM"


def _mm02_items(text: str) -> List[Dict]:
    """逐行比對 _MM02_ITEM_RE；比對不到、前面已經有品項的行，視為品名續行，
    接回前一筆的 description (例如「POL Documentation Fee」+「(DOC)」->
    「POL Documentation Fee (DOC)」)。"""
    block_m = _MM02_ITEM_BLOCK_RE.search(text)
    block = block_m.group(1) if block_m else ""
    items: List[Dict] = []
    for line in block.splitlines():
        line = line.strip()
        if not line:
            continue
        m = _MM02_ITEM_RE.match(line)
        if m:
            cur = m.group("cur").upper()
            amount = _mm02_num(m.group("amt")) if cur in ("USD", "US$") else _mm02_num(m.group("term"))
            items.append({
                "description": m.group("desc").strip(),
                "amount": amount,
                "vat": None,
            })
        elif items:
            items[-1]["description"] = f"{items[-1]['description']} {line}".strip()
    return items


def _mm02_total(text: str) -> Optional[float]:
    """明細表下方獨立一行的合計：一般是「US$ x,xxx.xx」；少數帳單 (結算幣別是
    新台幣) 寫成「TOTAL: US$ x,xxx.xx NT$ x,xxx」(SZXRGN26050014/020)，取
    US$ 那個數字。跟品項同一行的 US$ 不算，那些後面還有 PAYER 等其他文字。"""
    m = re.search(r"(?m)^\s*(?:TOTAL:\s*)?US\$\s*([\d,]+\.\d{2})(?:\s+NT\$\s*[\d,]+)?\s*$", text)
    return _mm02_num(m.group(1)) if m else None


def _mm02_annot_lines(annots) -> List[str]:
    """同一視覺列的 PDF 批注 (FreeText annotation，preparer 在 Acrobat 加的
    額外一行) 依座標還原成一行文字。少數帳單範本列數不夠，preparer 直接用
    批注補一列費用 (例如 "EXW/LOCAL HANDING")，甚至補合計列，而不是在
    表格裡新增一列；這段文字不在 PDF 的正常內容流裡，預設 extract_text()
    不會印出來 (抽樣 2026-12-10 "ONEYSGNG..." 系列)。"""
    items = [(a["top"], a["x0"], (a.get("contents") or "").strip())
             for a in annots if (a.get("contents") or "").strip()]
    if not items:
        return []
    items.sort(key=lambda t: (round(t[0] / 5), t[1]))
    lines: List[str] = []
    cur_bucket = None
    cur: List[str] = []
    for top, _x0, content in items:
        bucket = round(top / 5)
        if cur_bucket is not None and bucket != cur_bucket:
            lines.append(" ".join(cur))
            cur = []
        cur_bucket = bucket
        cur.append(content)
    if cur:
        lines.append(" ".join(cur))
    return lines


def _mm02_insert_annot_lines(text: str, lines: List[str]) -> str:
    """批注還原的行插在既有「結算合計列」或「Remark」之前 (兩者較早出現的
    那個)，這樣才會落在 _MM02_ITEM_BLOCK_RE 擷取的範圍內，當成一般品項列
    (或合計列) 處理。"""
    stop_m = re.search(r"(?m)^\s*(?:US\$|TOTAL:|Remark)", text)
    pos = stop_m.start() if stop_m else len(text)
    return text[:pos] + "\n".join(lines) + "\n" + text[pos:]


def _mm02_page_text(pdf_path: str) -> List[str]:
    from extract_utils_streamlit import extract_pages_from_pdf
    pages = list(extract_pages_from_pdf(pdf_path))
    try:
        import pdfplumber
        with pdfplumber.open(pdf_path) as pdf:
            annot_lines = [_mm02_annot_lines(p.annots or []) for p in pdf.pages]
    except Exception:
        return pages
    return [_mm02_insert_annot_lines(text, lines) if lines and text else text
            for text, lines in zip(pages, annot_lines)]


def parse_mm02(text: str) -> Dict:
    date_m = _MM02_DATE_RE.search(text)
    so_m = _MM02_SO_RE.search(text)
    file_no_m = _MM02_FILE_NO_RE.search(text)
    hbl_m = _MM02_HBL_RE.search(text)
    onboard_m = _MM02_ONBOARD_RE.search(text)
    pol_m = _MM02_POL_RE.search(text)
    dest_m = _MM02_DEST_RE.search(text)
    cnee_m = _MM02_CNEE_RE.search(text)
    vessel_m = _MM02_VESSEL_RE.search(text)
    cbm_m = _MM02_CBM_RE.search(text)
    containers = _mm02_containers(text)
    cbm = _mm02_trim(cbm_m.group(1).replace(",", "")) if cbm_m else None

    header = {
        "invoice_no": file_no_m.group(1) if file_no_m else None,
        "invoice_date": (_format_date_en(date_m.group(2), date_m.group(1), date_m.group(3))
                         if date_m else None),
        "supplier": _MM02_SUPPLIER,
        "consignee": cnee_m.group(1).strip() if cnee_m else None,
        "order_no": so_m.group(1) if so_m else None,
        "arrive_date": "N/A",
        "onboard_date": (_format_date_en_from_month_name(
            onboard_m.group(2), onboard_m.group(1), onboard_m.group(3)) if onboard_m else None),
        "bl_no": hbl_m.group(1) if hbl_m else None,
        "mbl_no": "N/A",
        "port_of_loading": pol_m.group(1).strip() if pol_m else None,
        "port_of_discharge": dest_m.group(1).strip() if dest_m else None,
        "volume": _mm02_volume(containers, cbm),
        "vessel": vessel_m.group(1).strip() if vessel_m else None,
        "container_no": ", ".join(no for no, _ in containers) if containers else None,
        "shipper": "N/A",
    }
    items = _mm02_items(text) or [{}]
    return {"header": {}, "items": [{**header, **it} for it in items]}


register_supplier(
    "MM02", _MM02_SUPPLIER,
    detect_mm02, parse_mm02,
    extract_total=_mm02_total,
    page_text=_mm02_page_text,
)


# ===========================================================================
# 供應商 MM08：DSV Air & Sea (Myanmar) Limited 的 "INVOICE"，依幣別分成
# MM08_USD (美金) / MM08_MMK (緬甸幣) 兩個供應商代號，共用同一套
# detect/parse (使用者修改說明指定：版面相同，只依幣別分代號)
# ===========================================================================
#
# 版面：可編輯PDF (有文字層)，每份PDF有2頁 (ORIGINAL/EMAIL COPY，內容完全
# 相同)，用invoice_page只留ORIGINAL頁 (EMAIL COPY當附件，不擷取)。
#
# 幣別用CHARGES表頭 ("CHARGES IN USD／CHARGES IN MMK"、"TOTAL USD／TOTAL
# MMK") 判斷代號：USD帳單Bill-to是IDEA (MACAO COMMERCIAL OFFSHORE) LTD，
# 用ULTIMATE SHIPPER／ULTIMATE CONSIGNEE欄名；MMK帳單Bill-to是MYANMAR POU
# CHEN CO.,LTD O/B IDEA (MCO) LTD，用SHIPPER／CONSIGNEE欄名，很多欄位空白。
#
# VAT：每個品項自帶CMT欄 ("5%=9.95"→9.95、"Zero Rated"→0)，放同一列 (見
# CLAUDE.md VAT分類第1種)。查核：費用加總=SUBTOTAL (extract_total)；
# 費用加總+CMT加總=TOTAL USD／MMK (extract_grand_total)。
#
# 不填 (照修改說明)：CMT#、CUSTOMER ID、SHIPMENT、REGISTRATION#、
# DUE DATE、TERMS、CONSOL NUMBER、PRINTED BY、GOODS DESCRIPTION、WEIGHT、
# CHARGEABLE、PACKAGES、CO2、銀行資料。ULTIMATE CONSIGNEE (Adidas等) 不填。

_MM08_SUPPLIER = "DSV Air & Sea (Myanmar) Limited"


def _mm08_detect_base(text: str) -> bool:
    """除了一般的INVOICE，這家偶爾會開CREDIT NOTE (折讓/退款，格式完全
    相同，只是"INVOICE"換成"CREDIT NOTE"、日期列沒有"INVOICE"字樣，見
    下面_MM08_DATE_LINE_RE)，兩種都認 (2026-12-29抽查「無法辨識的檔案」
    MM00002870發現)。CREDIT NOTE因為"不用付款"，銀行匯款資料整段省略，
    認不到"DSV AIR & SEA (MYANMAR) LIMITED (MM1)"這個標記，改用"SHIPMENT
    DETAILS PRINTED BY"(兩種版面都有，夠獨特) 當備援標記。"""
    upper = text.upper()
    has_marker = ("DSV AIR & SEA (MYANMAR) LIMITED (MM1)" in upper
                  or "SHIPMENT DETAILS PRINTED BY" in upper)
    return has_marker and bool(
        re.search(r"(?:INVOICE|CREDIT NOTE)\s+MM\d+\s+(?:ORIGINAL|EMAIL COPY)", upper))


def detect_mm08_usd(text: str) -> bool:
    upper = text.upper()
    return _mm08_detect_base(text) and ("CHARGES IN USD" in upper or "TOTAL USD" in upper)


def detect_mm08_mmk(text: str) -> bool:
    upper = text.upper()
    return _mm08_detect_base(text) and ("CHARGES IN MMK" in upper or "TOTAL MMK" in upper)


def _mm08_invoice_page(text: str) -> bool:
    """只留ORIGINAL頁，EMAIL COPY (內容完全相同) 當附件不擷取。"""
    upper = text.upper()
    return "ORIGINAL" in upper and "EMAIL COPY" not in upper


def _mm08_num(value) -> Optional[float]:
    if value is None:
        return None
    try:
        return float(str(value).replace(",", ""))
    except ValueError:
        return None


_MM08_INVOICE_NO_RE = re.compile(r"(?:INVOICE|CREDIT NOTE)\s+(MM\d+)\s+ORIGINAL")
# CREDIT NOTE版面的日期列沒有"INVOICE"字樣 (只有"...LTD DATE29-May-26"，
# 一般INVOICE是"...LTD INVOICE DATE05-Nov-25")，"INVOICE "改成選填。
_MM08_DATE_LINE_RE = re.compile(
    r"(?m)^(?P<consignee>.+?)\s+(?:INVOICE )?DATE(?P<date>\d{1,2}-[A-Za-z]{3}-\d{2})\s*$")
_MM08_ORDER_RE = re.compile(
    r"(?s)ORDER NUMBERS / OWNER'S REFERENCE\s*\n(?P<order>.*?)\s*GOODS DESCRIPTION")
_MM08_ONBOARD_RE = re.compile(
    r"SHIPPED ON BOARD DATE\s*:?\s*(?P<day>\d{1,2})\s+(?P<mon>[A-Za-z]{3})\s+(?P<year>\d{4})")
_MM08_VOLUME_RE = re.compile(r"[\d,.]+\s*KG\s+(?P<vol>[\d,.]+)\s*M3")
_MM08_ROUTE_FULL_RE = re.compile(
    r"(?m)^[A-Z]{4,5}\s*=\s*(?P<pol>.+?)\s+(?P<etd>\d{1,2}-[A-Za-z]{3}-\d{2})\s+"
    r"[A-Z]{4,5}\s*=\s*(?P<pod>.+?)\s+(?P<eta>\d{1,2}-[A-Za-z]{3}-\d{2})\s*$")
_MM08_ROUTE_PARTIAL_RE = re.compile(
    r"(?m)^[A-Z]{4,5}\s*=\s*(?P<pol>.+?)\s+(?P<etd>\d{1,2}-[A-Za-z]{3}-\d{2})\s+"
    r"(?P<eta>\d{1,2}-[A-Za-z]{3}-\d{2})\s*$")
_MM08_CONTAINERS_RE = re.compile(r"(?s)CONTAINERS\s*\n(?P<block>.*?)\n(?:Total CO|$)")
_MM08_SHIPPING_RE = re.compile(r"OCEAN BILL OF LADING\s+HOUSE BILL OF LADING\s*\n(?P<line>[^\n]*)")
_MM08_VESSEL_BL_RE = re.compile(
    r"^(?P<vessel>.+\s/\s.+\s/\s\d+)\s+(?P<mbl>[A-Z0-9]+)\s+(?P<bl>[A-Z0-9]+)$")
_MM08_BL_ONLY_RE = re.compile(r"^[A-Z0-9]+$")
# 空運版面 (AWB)：FLIGHT / DATE MAWB HAWB，對應海運版面的 VESSEL/OCEAN BL/HOUSE
# BL；MAWB算MBL NO.、HAWB算B/L NO. (抽樣 2026-12-25 發現，之前只認海運標頭，
# 空運帳單Vessel/MBL/B-L全部抓不到)
_MM08_AIR_SHIPPING_RE = re.compile(
    r"(?m)FLIGHT\s*/\s*DATE\s+MAWB\s+HAWB\s*\n"
    r"(?P<flight>.+\s/\s\S+)\s+(?P<mawb>[A-Z0-9]+)\s+(?P<hawb>[A-Z0-9]+)\s*$")
_MM08_SHIPPER_RE = re.compile(
    r"(?:ULTIMATE SHIPPER ULTIMATE CONSIGNEE|SHIPPER CONSIGNEE)\s*\n"
    r"(?P<shipper>.+?O/B IDEA \(MCO\) LTD)")
_MM08_ITEM_BLOCK_RE = re.compile(
    r"(?s)DESCRIPTION\s+CMT IN (?:USD|MMK)\s+CHARGES IN (?:USD|MMK)\s*\n(?P<block>.*?)\nTOTAL CHARGES")
# CMT 欄位是選填的 ("Freight Exempt 21,724.80" 完全沒有 "X%=Y" 或 "Zero
# Rated"，只有 "Exempt")：沒有 CMT 標記時這筆費用沒有稅 (vat=None)，不是
# 0 (抽樣 2026-12-25 發現，之前強制要求 CMT 欄，缺標記的費用整筆被跳過，
# 漏掉金額最大的 Freight，稽核整張對不上)。
_MM08_ITEM_LINE_RE = re.compile(
    r"^(?P<desc>.*?)(?:\s+(?P<vat>\d+(?:\.\d+)?%=[\d.]+|Zero Rated|Exempt))?"
    r"\s+(?P<amt>[\d,]+\.\d{2})$")
# ORIGIN/ETD/DESTINATION/ETA 那一列之後，目的港名稱太長時會換行接著下一行
# (抽樣 2026-12-25 "Ministro Pistarini Apt/Buenos Aires,\nArgentina")，不是
# CONTAINERS/VESSEL/FLIGHT/CHARGES 等已知標頭就當延續行接回目的港。
_MM08_ROUTE_STOP_RE = re.compile(
    r"^(?:CONTAINERS|Total CO|VESSEL\s*/|FLIGHT\s*/|CHARGES)", re.IGNORECASE)


def _mm08_route(text: str):
    """ORIGIN/ETD/DESTINATION/ETA 這一列，回傳 (啟運港, ETD原文, 目的港, ETA原文)；
    目的港整欄空白時 (MMK 常見) 只有ETD/ETA兩個日期，目的港回傳None。"""
    m = _MM08_ROUTE_FULL_RE.search(text)
    if m:
        pod = m.group("pod").strip()
        rest_m = re.match(r"\s*\n([^\n]*)", text[m.end():])
        extra = rest_m.group(1).strip() if rest_m else ""
        if extra and not _MM08_ROUTE_STOP_RE.match(extra):
            pod = f"{pod} {extra}"
        return m.group("pol").strip(), m.group("etd"), pod, m.group("eta")
    m = _MM08_ROUTE_PARTIAL_RE.search(text)
    if m:
        return m.group("pol").strip(), m.group("etd"), None, m.group("eta")
    return None, None, None, None


def _mm08_shipping(text: str):
    """VESSEL / VOYAGE / IMO(LLOYDS) + OCEAN BILL OF LADING + HOUSE BILL OF LADING
    三欄merge成一行；MMK帳單常沒有VESSEL欄，資料行只剩單一個單號，算HOUSE BILL
    (B/L NO.)，MBL NO.跟Vessel都回傳None。空運帳單改認FLIGHT/MAWB/HAWB標頭，
    Vessel填航班/日期、MBL NO.=MAWB、B/L NO.=HAWB。"""
    m = _MM08_SHIPPING_RE.search(text)
    if m:
        line = m.group("line").strip()
        full = _MM08_VESSEL_BL_RE.match(line)
        if full:
            return full.group("vessel").strip(), full.group("mbl"), full.group("bl")
        if line and _MM08_BL_ONLY_RE.match(line):
            return None, None, line
    air_m = _MM08_AIR_SHIPPING_RE.search(text)
    if air_m:
        return air_m.group("flight").strip(), air_m.group("mawb"), air_m.group("hawb")
    return None, None, None


def _mm08_containers(text: str) -> Optional[str]:
    m = _MM08_CONTAINERS_RE.search(text)
    if not m:
        return None
    codes = []
    for line in m.group("block").splitlines():
        line = line.strip()
        cm = re.match(r"^([A-Z0-9]+)\s*-\s*\S+", line)
        if cm:
            codes.append(cm.group(1))
    return ", ".join(codes) if codes else None


def _mm08_vat(raw: Optional[str]) -> Optional[float]:
    """CMT 欄沒有標記 (raw=None，例如 "Freight Exempt") 時沒有稅可查，回傳
    None，不是 0：0 代表「有稅率欄、稅率是 0」(Zero Rated)，None 代表「這筆
    費用根本沒有稅欄」，兩者意思不同。"""
    if raw is None:
        return None
    if raw.strip().upper() in ("ZERO RATED", "EXEMPT"):
        return 0.0
    m = re.search(r"=([\d.]+)$", raw)
    return _mm08_num(m.group(1)) if m else 0.0


def _mm08_items(text: str) -> List[Dict]:
    """CHARGES表格逐行比對；描述換行時 (例如 MMK單品項帳單常見) 接回前一筆
    description，不是另開一筆。"""
    block_m = _MM08_ITEM_BLOCK_RE.search(text)
    if not block_m:
        return []
    items: List[Dict] = []
    for line in block_m.group("block").splitlines():
        line = line.strip()
        if not line:
            continue
        m = _MM08_ITEM_LINE_RE.match(line)
        if m:
            items.append({
                "description": m.group("desc").strip(),
                "amount": _mm08_num(m.group("amt")),
                "vat": _mm08_vat(m.group("vat")),
            })
        elif items:
            items[-1]["description"] = f"{items[-1]['description']} {line}".strip()
    return items


# CHARGES表格用LucidaConsole字型；GOODS DESCRIPTION表太長時 (貨物品項很
# 多，表格溢出到CHARGES表的版位) 兩個表疊在同一y座標，標準extract_text()
# 把兩邊字元黏成一團亂碼 (例如"4M8A9E9R11S4K3"其實是兩種字交錯)，CHARGES
# 整筆費用漏算、連"DESCRIPTION CMT IN USD CHARGES IN USD"表頭都認不出來
# (2026-12-29抽查MM08_USD「低」5份全部命中，含金額最大的Freight/CFS Fee)。
# 改成只取LucidaConsole字元，依x座標間距還原欄位空白 (這種字沒有被
# GOODS DESCRIPTION表蓋到的部分一定乾淨，不受亂碼影響)。
def _mm08_lucida_rows(chars: List[dict]) -> List[str]:
    """同一組LucidaConsole字元依top分列、依x座標間距還原欄位空白。"""
    rows: Dict[float, list] = {}
    for c in chars:
        rows.setdefault(round(c["top"], 1), []).append(c)
    lines = []
    for t in sorted(rows):
        cs = sorted(rows[t], key=lambda c: c["x0"])
        buf = [cs[0]["text"]]
        for prev, cur in zip(cs, cs[1:]):
            if cur["x0"] - prev["x1"] > 2 and buf[-1] != " ":
                buf.append(" ")
            buf.append(cur["text"])
        line = "".join(buf).strip()
        if line:
            lines.append(line)
    return lines


def _mm08_fee_lines(pdf_path: str) -> List[tuple]:
    """逐頁回傳 (品項列, 總額列)；沒有CHARGES表的頁兩邊都回傳[]。兩者都是
    LucidaConsole字，SUBTOTAL/ADD CMT/TOTAL USD的『值』本身也是這個字型
    (只是這三個值跟品項不同列)，同一頁有"TOTAL CHARGES"列 (品項表結尾)
    時以它分界，上面是品項、下面依序是SUBTOTAL/ADD CMT/TOTAL USD三個值，
    不然這三個總額數字會被誤當成多出來的品項列。表格正上方有時還有一個
    單獨的"CHARGES"小標題 (跟"TOTAL CHARGES"footer不是同一列)，要認
    "TOTAL"+"CHARGES"同一列才是footer，不能只認"CHARGES"一個字，不然會
    把這個標題誤判成footer，截斷點切在品項列之前，整表清空 (2026-12-29
    抽查「無法辨識的檔案」MM00037315發現)。"""
    pages_lines: List[tuple] = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            words = page.extract_words()
            end_top = min((w["top"] for w in words if w["text"] == "TOTAL" and w["x0"] < 100
                           and any(v["text"] == "CHARGES" and abs(v["top"] - w["top"]) < 2
                                   for v in words)), default=None)
            lucida = [c for c in page.chars if "Lucida" in c.get("fontname", "")]
            if end_top is None:
                pages_lines.append((_mm08_lucida_rows(lucida), []))
            else:
                items = [c for c in lucida if c["top"] < end_top]
                totals = [c for c in lucida if c["top"] >= end_top]
                pages_lines.append((_mm08_lucida_rows(items), _mm08_lucida_rows(totals)))
    return pages_lines


def _mm08_page_text(pdf_path: str) -> List[str]:
    """預設擷取文字為底，先拿掉可能已經亂碼/不乾淨的原生CHARGES表頭
    ("CHARGES IN")，再把這頁LucidaConsole費用列接上乾淨的表頭/表尾，讓
    _mm08_items()的既有regex永遠比對到這份乾淨版本 (不會比對到亂碼的
    原生版本)。SUBTOTAL/ADD CMT/TOTAL USD三個值如果也抓得到，一併換成
    乾淨版本：這三個標籤本身是固定的Helvetica文字、不會亂碼，但跟相鄰
    的LucidaConsole值偶爾會整個疊在一起 (2026-12-29抽查MM00037315，
    "SUBTOTAL 47467.7.3287"這種同一個值被接錯位置疊兩次的亂碼)，標籤
    後面接的數字就跟著錯。這頁沒有費用列時完全不動，含掃描頁留白字串
    讓呼叫端照常觸發OCR。"""
    from extract_utils_streamlit import extract_pages_from_pdf
    pages = extract_pages_from_pdf(pdf_path)
    fee_lines = _mm08_fee_lines(pdf_path)
    vessels = _mm08_table_vessel(pdf_path)
    out = []
    for i, text in enumerate(pages):
        items, totals = fee_lines[i] if i < len(fee_lines) else ([], [])
        if items and text:
            text = text.replace("CHARGES IN", "CHARGES-IN")
            text += ("\nDESCRIPTION CMT IN USD CHARGES IN USD\n"
                     + "\n".join(items) + "\nTOTAL CHARGES\n")
        if len(totals) == 3 and text:
            subtotal, add_cmt, total = totals
            text += f"\nSUBTOTAL {subtotal}\nADD CMT {add_cmt}\nTOTAL USD {total}\n"
        vessel = vessels[i] if i < len(vessels) else None
        if vessel and vessel[1] and vessel[2] and text:
            text += f"\nOCEAN BILL OF LADING HOUSE BILL OF LADING\n{vessel[0]} {vessel[1]} {vessel[2]}\n"
        out.append(text)
    return out


# GOODS DESCRIPTION表訂單很多時，VESSEL/OCEAN BL/HOUSE BL那一列常常跟
# 貨物說明的溢出文字疊在一起亂碼 (跟CHARGES表同一個病根)，但這個表格有
# 實體格線分隔欄位 (find_tables()認得出來)，格線切出的儲存格通常還能依
# 內部換行正確切出乾淨的VESSEL/OCEAN BL/HOUSE BL值 (抽查MM00043038/
# MM00044753/MM00049824，比對PDF視覺畫面確認每一筆都正確，含故意只有3碼
# 的OCEAN BL"270"、"S"開頭的HOUSE BL"SEDC1539960"這種乍看像亂碼其實是
# 帳單原文的值，2026-12-29)。ORIGIN/ETD/DESTINATION/ETA那一列用同樣技巧
# 試過，但儲存格內部常常整列就是字元交錯、不像VESSEL列那樣有乾淨的換行
# 子列可切，沒有可靠的辦法還原，這個函式不處理，維持None/N/A。
def _mm08_table_vessel(pdf_path: str) -> List[Optional[tuple]]:
    """逐頁回傳 (vessel, ocean_bl, house_bl) 或None (這頁沒找到/沒有這個表)。"""
    vre = re.compile(r"^[A-Z][A-Za-z0-9 .\-]*\s/\s\d+[A-Za-z]?\s/\s\d{6,8}$")
    results: List[Optional[tuple]] = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            found = None
            for t in page.find_tables():
                rows = t.extract()
                flat = "\n".join("\n".join(c for c in row if c) for row in rows)
                if "GOODS DESCRIPTION" not in flat:
                    continue
                for row in rows:
                    for ci, cell in enumerate(row):
                        if not cell:
                            continue
                        lines = cell.split("\n")
                        for li, line in enumerate(lines):
                            if not vre.match(line.strip()):
                                continue
                            vessel = line.strip()
                            ocean_bl = house_bl = None
                            for ci2, cell2 in enumerate(row):
                                if ci2 == ci or not cell2:
                                    continue
                                lines2 = cell2.split("\n")
                                if li < len(lines2) and lines2[li].strip():
                                    if ocean_bl is None:
                                        ocean_bl = lines2[li].strip()
                                    elif house_bl is None:
                                        house_bl = lines2[li].strip()
                            found = (vessel, ocean_bl, house_bl)
                            break
                        if found:
                            break
                    if found:
                        break
                if found:
                    break
            results.append(found)
    return results


def _mm08_total(text: str) -> Optional[float]:
    m = re.search(r"SUBTOTAL\s+([\d,]+\.\d{2})", text)
    return _mm08_num(m.group(1)) if m else None


def _mm08_grand_total(text: str) -> Optional[float]:
    m = re.search(r"TOTAL\s+(?:USD|MMK)\s+([\d,]+\.\d{2})", text)
    return _mm08_num(m.group(1)) if m else None


def parse_mm08(text: str) -> Dict:
    inv_no_m = _MM08_INVOICE_NO_RE.search(text)
    date_m = _MM08_DATE_LINE_RE.search(text)
    order_m = _MM08_ORDER_RE.search(text)
    pol, etd_raw, pod, eta_raw = _mm08_route(text)
    onboard_m = _MM08_ONBOARD_RE.search(text)
    vessel, mbl_no, bl_no = _mm08_shipping(text)
    vol_m = _MM08_VOLUME_RE.search(text)
    containers = _mm08_containers(text)
    shipper_m = _MM08_SHIPPER_RE.search(text)

    order_no = order_m.group("order").strip() if order_m else ""

    onboard_date = (_format_date_en_from_month_name(
        onboard_m.group("day"), onboard_m.group("mon"), onboard_m.group("year"))
        if onboard_m else (_dsv_parse_date(etd_raw) if etd_raw else None))

    header = {
        "invoice_no": inv_no_m.group(1) if inv_no_m else None,
        "invoice_date": _dsv_parse_date(date_m.group("date")) if date_m else None,
        "supplier": _MM08_SUPPLIER,
        "consignee": date_m.group("consignee").strip() if date_m else None,
        "order_no": order_no or "N/A",
        "arrive_date": _dsv_parse_date(eta_raw) if eta_raw else None,
        "onboard_date": onboard_date,
        "bl_no": bl_no,
        "mbl_no": mbl_no or "N/A",
        "port_of_loading": pol,
        "port_of_discharge": pod or "N/A",
        "volume": f"{vol_m.group('vol')} M3" if vol_m else "N/A",
        "vessel": vessel or "N/A",
        "container_no": containers or "N/A",
        "shipper": shipper_m.group("shipper").strip() if shipper_m else None,
    }
    items = _mm08_items(text) or [{}]
    return {"header": {}, "items": [{**header, **it} for it in items]}


register_supplier(
    "MM08_USD", _MM08_SUPPLIER,
    detect_mm08_usd, parse_mm08,
    extract_total=_mm08_total,
    extract_grand_total=_mm08_grand_total,
    invoice_page=_mm08_invoice_page,
    page_text=_mm08_page_text,
)
register_supplier(
    "MM08_MMK", _MM08_SUPPLIER,
    detect_mm08_mmk, parse_mm08,
    extract_total=_mm08_total,
    extract_grand_total=_mm08_grand_total,
    invoice_page=_mm08_invoice_page,
    page_text=_mm08_page_text,
)


# ===========================================================================
# 供應商 MM03：Maersk Logistics & Services Myanmar Ltd 的
# "INVOICE / TAX INVOICE"，USD 計價 (2026-12-18 建立)
# ===========================================================================
#
# 版面：可編輯 PDF (有文字層)，每份PDF 2 頁：第1頁費用明細 + Total Amount
# Due 小表格；第2頁 Container 表 + 重複的 Total Amount Due (不重複計算，
# _search()/re.search() 預設取第一個符合，天然只取第1頁那次)。
#
# 抬頭跟印尼 ID02 MAERSK (suppliers_indonesia_streamlit.py) 版面相近 (都有
# Customer No/Credit Party 字樣)，detect_maersk() 已加排除 "SERVICES
# MYANMAR" 字樣，不要再改那支函式的其他判斷式。
#
# 字型問題：部分帳單 (實測 2024 年款) 用預設 pdfplumber 設定擷取時，部分
# 欄位的空白字元寬度是 0，會被併成一長串沒有空白的文字 (例如
# "POL:YANGON PlaceofReceipt:YANGON")；換成較小的 x_tolerance (<=1) 就能
# 正確斷字。⚠️ 本機批次工具 (local_quality.py) 直接呼叫 parse_invoice_pdf()，
# 不會走 find_best_extraction() 的多組參數嘗試 (那支只有 run_regression.py/
# app.py 在用)，預設擷取設定若有這個問題不會自動修正，一定要用 page_text
# 固定改用 x_tolerance=1 (見 _mm03_page_text()，2026-12-25 抽查「低」批次
# 發現多張帳單 SUPPLIER/POL/POD/Vessel 全抓不到就是這個原因)。
#
# SUPPLIER：頁面重複出現的 "Maersk Logistics & Services Myanmar Ltd" 字樣，
# 照抄第一次出現的寫法 (使用者確認：有的帳單末尾多一個句點 "Ltd."，有的
# 沒有，照帳單原文，不要統一加或拿掉句點)。
#
# B/L NO.：HBL 優先，沒有 HBL 才用 FCR；兩者都是"獨立一行、標籤後面直接
# 接號碼、沒有冒號"的格式 (例如 "HBL RGN0637394")。某些帳單在 Total Amount
# Due 表格「之前」還有一個帶冒號的 "FCR: xxxxxx" (使用者確認不是 B/L 用的
# 號碼，是另一個內部參考號)，用「沒有冒號」這個特徵就能跟它分開，不要
# 誤認。
#
# VAT：每個品項自帶 VAT (下一行 "Myanmar-5% Commercial TAX 金額")，放同一
# 列 (CLAUDE.md VAT 分類第 1 種)。查核：費用加總 = Net value
# (extract_total)；費用加總 + VAT 加總 = Amount Due (extract_grand_total)。
#
# 不填 (照修改說明)：Due Date、Payment terms、Credit Party、Customer No、
# Sold to 地址、Place of Receipt/Delivery、CNEE (會被截斷)、Qty/UoM/Curr/
# Unit Price/ROE、Total Packages/Weight/Units、銀行資料。

_MM03_SUPPLIER_RE = re.compile(r"Maersk\s+Logistics\s+&\s+Services\s+Myanmar\s+Ltd\.?")
_MM03_HEADER_LINE_RE = re.compile(
    r"(?m)^(?P<consignee>.+?)\s+Invoice\s*Date\s*:\s*"
    r"(?P<day>\d{1,2})\.(?P<mon>[A-Za-z]{3,})\.(?P<year>\d{4})\s*$")
_MM03_DOC_NO_RE = re.compile(r"Document\s*No\.\s*:\s*(\S+)")
_MM03_ORDER_RE = re.compile(r"Your\s+reference\s*:\s*(\S+)")
_MM03_POL_RE = re.compile(r"POL\s*:\s*(.+?)\s+Place\s+of\s+Receipt")
_MM03_POD_RE = re.compile(r"POD\s*:\s*(.+?)\s+Place\s+of\s+Delivery")
_MM03_VESSEL_RE = re.compile(r"(?m)Vessel/Voyage\s*:\s*(.+?)\s*$")
_MM03_SHPR_RE = re.compile(r"(?m)SHPR\s*:\s*(.+?)\s*$")
_MM03_ETD_RE = re.compile(r"ETD\s*:\s*(\d{1,2})-([A-Za-z]{3})-(\d{4})")
_MM03_ETA_RE = re.compile(r"ETA\s*:\s*(\d{1,2})-([A-Za-z]{3})-(\d{4})")
_MM03_VOLUME_RE = re.compile(r"Volume\s*:\s*([\d.]+)\s*m3", re.IGNORECASE)
# 標準貨櫃編號格式 (ISO 6346)：4 個大寫字母 + 7 位數字，整份帳單只有
# Container ID 欄位會長這樣，其他號碼 (發票號碼、Your reference 等) 都是
# 純數字或字母數字混雜但湊不滿 4 個連續大寫字母，不會誤觸。
_MM03_CONTAINER_RE = re.compile(r"\b([A-Z]{4}\d{7})\b")
_MM03_BL_HBL_RE = re.compile(r"(?m)^HBL\s+(\S+)\s*$")
_MM03_BL_FCR_RE = re.compile(r"(?m)^FCR\s+(\S+)\s*$")
_MM03_TOTAL_RE = re.compile(r"Net\s+value\s+([\d.,]+)")
_MM03_GRAND_TOTAL_RE = re.compile(r"Amount\s+Due\s+([\d.,]+)")
# 品項起始列："1 CFS Receiving Charge 1.956 M3 USD 33.50 1.00000 65.53"；
# UOM 可能帶數字 (M3)，不能限定只有字母。金額欄 (幣別/單價/ROE/合計四個
# 欄位) 設計成選填：未達最低計費量時這一列只到 UOM 為止 (後面接一個單獨的
# ROE 數字，例如 "1 CFS Receiving Charge 0.294 M3 1.00000")，真正金額要
# 往下看 "Min. Quantity Price" 那一行 (見 _mm03_items())。USD (海運國際線)
# 跟 MMK (緬甸國內卡車，2026-12-25 新增) 版面幣別欄不同，各自一個 regex。
_MM03_ITEM_START_USD_RE = re.compile(
    r"^\d+\s+(?P<desc>.+?)\s+[\d.,]+\s+[A-Za-z0-9]+\s+"
    r"(?:USD\s+[\d.,]+\s+[\d.,]+\s+(?P<amt>[\d.,]+)|[\d.,]+)\s*$")
_MM03_ITEM_START_MMK_RE = re.compile(
    r"^\d+\s+(?P<desc>.+?)\s+[\d.,]+\s+[A-Za-z0-9]+\s+"
    r"(?:MMK\s+[\d.,]+\s+[\d.,]+\s+(?P<amt>[\d.,]+)|[\d.,]+)\s*$")
# 品項自己的 VAT，通常是下一行、只有一個金額 (跟 Total Amount Due 小表格裡
# "Myanmar-5% Commercial TAX 5.00 % 小計 稅額" 那一行不同，那行標籤後面接
# 的是稅率%，不是單一金額，不會被這個 regex 誤抓)。稅率不固定是 5% (MMK
# 版面可能是 0%)，用 \d+(?:\.\d+)?% 容許任何稅率。少數帳單這一行前面還
# 夾了一行跟這筆費用有關的獨立參考號碼 (例如 "RGN0595475"，不是 B/L NO.
# 用的那個號碼)，要跳過它才抓得到 VAT，照抄原文併進 description (見
# CLAUDE.md「描述文字預設照抄 PDF 原文」)。
_MM03_ITEM_VAT_RE = re.compile(r"^Myanmar-\d+(?:\.\d+)?\s*%\s*Commercial\s+TAX\s+([\d.,]+)$")
# 未達最低計費量時，真正金額另起一行："Min. Quantity Price 33.50 USD 33.50"，
# 取整行最後一個數字 (前面那個是單價，重複一次)。
_MM03_MIN_PRICE_RE = re.compile(r"^Min\.?\s*Quantity\s*Price\b.*?([\d.,]+)\s*$")
# 品項表結尾的標記：獨立一行的小計金額、或 "Total Packages"/"No Container"/
# "Total Amount Due" 開頭的下一段，遇到就停止把後面的文字當成續行 (不然會
# 把頁尾公司名稱、付款說明整段吃進最後一筆費用的 description)。
_MM03_TABLE_END_RE = re.compile(
    r"^(?:[\d,]+\.\d{2}$|Total\s+Packages\b|No\s+Container\b|Total\s+Amount\s+Due\b)")


def _mm03_detect_base(text: str) -> bool:
    """部分帳單用預設 pdfplumber 設定擷取時，字間空白寬度是 0，"SERVICES
    MYANMAR" 會被併成 "SERVICESMYANMAR" 沒有空白，用 \\s* 容許零個或多個
    空白才抓得到 (同一個問題也出現在 suppliers_indonesia_streamlit.py 的
    detect_maersk() 排除判斷式，兩邊要一起改)。"""
    upper = text.upper()
    return "INVOICE / TAX INVOICE" in upper and bool(re.search(r"SERVICES\s*MYANMAR", upper))


def _mm03_is_mmk(text: str) -> bool:
    """緬甸國內卡車運輸費版面 (2026-12-25 新增 MM03_MMK)：費用表/小計表表頭
    是 "Total(MMK)"，跟海運國際線的 "Total(USD)" 用這個字樣區分。"""
    return "TOTAL(MMK)" in text.upper()


def detect_mm03(text: str) -> bool:
    return _mm03_detect_base(text) and not _mm03_is_mmk(text)


def detect_mm03_mmk(text: str) -> bool:
    return _mm03_detect_base(text) and _mm03_is_mmk(text)


def _mm03_num(value: Optional[str]):
    if not value:
        return None
    try:
        return float(value.replace(",", ""))
    except ValueError:
        return None


def _mm03_scan_items(text: str, item_start_re: "re.Pattern") -> List[Dict]:
    """逐行掃描：遇到品項起始列就收集到下一個品項起始列為止。VAT 行之前
    的任何行 (例如夾雜的參考號碼) 當成 description 續行併回去；VAT 行之後
    只再多看一行 (可能是 Min. Quantity Price 的真正金額)，不繼續當續行，
    避免把頁尾公司名稱/付款說明吃進最後一筆費用。USD/MMK 兩種版面共用這
    個迴圈，只有品項起始列的幣別不同 (item_start_re 參數)。"""
    lines = [ln.strip() for ln in text.splitlines()]
    items: List[Dict] = []
    i, n = 0, len(lines)
    while i < n:
        start_m = item_start_re.match(lines[i])
        if not start_m:
            i += 1
            continue
        desc_parts = [start_m.group("desc").strip()]
        amount = _mm03_num(start_m.group("amt"))
        vat = None
        i += 1
        while i < n and not item_start_re.match(lines[i]):
            vat_m = _MM03_ITEM_VAT_RE.match(lines[i])
            if vat_m:
                vat = _mm03_num(vat_m.group(1))
                i += 1
                break
            if _MM03_TABLE_END_RE.match(lines[i]):
                break
            if lines[i]:
                desc_parts.append(lines[i])
            i += 1
        if amount is None and i < n:
            min_m = _MM03_MIN_PRICE_RE.match(lines[i])
            if min_m:
                amount = _mm03_num(min_m.group(1))
                i += 1
        items.append({
            "description": " ".join(desc_parts).strip(),
            "amount": amount,
            "vat": vat,
        })
    return items


def _mm03_items(text: str) -> List[Dict]:
    return _mm03_scan_items(text, _MM03_ITEM_START_USD_RE)


def _mm03_total(text: str) -> Optional[float]:
    m = _MM03_TOTAL_RE.search(text)
    return _mm03_num(m.group(1)) if m else None


def _mm03_grand_total(text: str) -> Optional[float]:
    m = _MM03_GRAND_TOTAL_RE.search(text)
    return _mm03_num(m.group(1)) if m else None


def parse_mm03(text: str) -> Dict:
    header_m = _MM03_HEADER_LINE_RE.search(text)
    doc_no_m = _MM03_DOC_NO_RE.search(text)
    order_m = _MM03_ORDER_RE.search(text)
    pol_m = _MM03_POL_RE.search(text)
    pod_m = _MM03_POD_RE.search(text)
    vessel_m = _MM03_VESSEL_RE.search(text)
    shpr_m = _MM03_SHPR_RE.search(text)
    etd_m = _MM03_ETD_RE.search(text)
    eta_m = _MM03_ETA_RE.search(text)
    vol_m = _MM03_VOLUME_RE.search(text)
    supplier_m = _MM03_SUPPLIER_RE.search(text)
    containers = _MM03_CONTAINER_RE.findall(text)
    bl_m = _MM03_BL_HBL_RE.search(text) or _MM03_BL_FCR_RE.search(text)

    header = {
        "invoice_no": doc_no_m.group(1) if doc_no_m else None,
        "invoice_date": (_format_date_en_from_month_name(
            header_m.group("day"), header_m.group("mon"), header_m.group("year"))
            if header_m else None),
        "supplier": supplier_m.group(0).strip() if supplier_m else None,
        "consignee": header_m.group("consignee").strip() if header_m else None,
        "order_no": order_m.group(1) if order_m else None,
        "arrive_date": (_format_date_en_from_month_name(*eta_m.groups()) if eta_m else None),
        "onboard_date": (_format_date_en_from_month_name(*etd_m.groups()) if etd_m else None),
        "bl_no": bl_m.group(1) if bl_m else None,
        "mbl_no": "N/A",
        "port_of_loading": pol_m.group(1).strip() if pol_m else None,
        "port_of_discharge": pod_m.group(1).strip() if pod_m else None,
        "volume": f"{vol_m.group(1)} M3" if vol_m else "N/A",
        "vessel": vessel_m.group(1).strip() if vessel_m else None,
        "container_no": ", ".join(containers) if containers else None,
        "shipper": shpr_m.group(1).strip() if shpr_m else None,
    }
    items = _mm03_items(text) or [{}]
    return {"header": {}, "items": [{**header, **it} for it in items]}


def _mm03_page_text(pdf_path: str) -> List[str]:
    """固定用 x_tolerance=1 擷取 (見上方字型問題說明)；本機批次工具不會
    自動多試幾組參數，這裡用 page_text 強制每次都用這組設定。"""
    from extract_utils_streamlit import extract_pages_from_pdf
    return extract_pages_from_pdf(pdf_path, x_tolerance=1)


register_supplier(
    "MM03", "Maersk Logistics & Services Myanmar Ltd",
    detect_mm03, parse_mm03,
    extract_total=_mm03_total,
    extract_grand_total=_mm03_grand_total,
    page_text=_mm03_page_text,
)


# ---------------------------------------------------------------------------
# 供應商 MM03_MMK：同一份 "INVOICE / TAX INVOICE"，緬甸國內卡車運輸費版面
# (2026-12-25 新增，使用者確認比照 MM08 的做法依幣別分代號，廠商代號/
# 公司名稱沿用 MM03)
# ---------------------------------------------------------------------------
#
# 版面跟 MM03 (USD 海運國際線) 共用大部分欄位 (Invoice Date/Document No./
# Your reference/ETD/ETA/頁尾公司名稱寫法都一樣)，但：
#   - 只有單一筆卡車費用，沒有 POL/POD/Vessel/Container (單趟卡車運輸，
#     沒有海運資訊)，這些欄位一律留 None → N/A。
#   - "CBL xxx" 這個獨立一行的參考號碼不是 B/L NO. (使用者確認：國內卡車
#     沒有提單概念，B/L NO. 固定 N/A，不要去抓 CBL 的值)。
#   - 稅率不是固定 5%，實測樣本是 0% (品項本身甚至沒有印出稅額列)；VAT
#     regex 已經改成接受任何稅率 (_MM03_ITEM_VAT_RE)，vat 抓不到就是 None。
#   - 開單抬頭的 "Issued by:" 公司有時印 "Damco Logistics Myanmar
#     Limited"，但頁尾品牌仍是 "Maersk Logistics & Services Myanmar Ltd"；
#     SUPPLIER 統一照抄頁尾那個 (跟 MM03 USD 版一致)，不要改成 Damco。

def parse_mm03_mmk(text: str) -> Dict:
    header_m = _MM03_HEADER_LINE_RE.search(text)
    doc_no_m = _MM03_DOC_NO_RE.search(text)
    order_m = _MM03_ORDER_RE.search(text)
    etd_m = _MM03_ETD_RE.search(text)
    eta_m = _MM03_ETA_RE.search(text)
    supplier_m = _MM03_SUPPLIER_RE.search(text)

    header = {
        "invoice_no": doc_no_m.group(1) if doc_no_m else None,
        "invoice_date": (_format_date_en_from_month_name(
            header_m.group("day"), header_m.group("mon"), header_m.group("year"))
            if header_m else None),
        "supplier": supplier_m.group(0).strip() if supplier_m else None,
        "consignee": header_m.group("consignee").strip() if header_m else None,
        "order_no": order_m.group(1) if order_m else None,
        "arrive_date": (_format_date_en_from_month_name(*eta_m.groups()) if eta_m else None),
        "onboard_date": (_format_date_en_from_month_name(*etd_m.groups()) if etd_m else None),
        "bl_no": "N/A",
        "mbl_no": "N/A",
        "port_of_loading": "N/A",
        "port_of_discharge": "N/A",
        "volume": "N/A",
        "vessel": "N/A",
        "container_no": "N/A",
        "shipper": "N/A",
    }
    items = _mm03_scan_items(text, _MM03_ITEM_START_MMK_RE) or [{}]
    return {"header": {}, "items": [{**header, **it} for it in items]}


register_supplier(
    "MM03_MMK", "Maersk Logistics & Services Myanmar Ltd",
    detect_mm03_mmk, parse_mm03_mmk,
    extract_total=_mm03_total,
    extract_grand_total=_mm03_grand_total,
    page_text=_mm03_page_text,
)


# ===========================================================================
# 供應商 MM06：Kuehne + Nagel Limited Myanmar (KN) 的 "SALES INVOICE"，
# MMK 計價 (2026-12-18 建立)
# ===========================================================================
#
# 版面：可編輯 PDF (有文字層，1 頁)。帳單上沒有印公司全名「Kuehne + Nagel
# Limited Myanmar」，detect_mm06() 用多個特徵組合判斷 (KN 專用欄位至少符合
# 2 項、緬甸分公司特徵至少符合 2 項，見使用者修改說明)；SUPPLIER 固定填
# _MM06_SUPPLIER (使用者指定)。detect_fn 只吃頁面文字、沒有檔名，所以修改
# 說明裡「檔名含 XXX」那兩項特徵這裡用不到，但不影響兩組都能湊到 2 項。
#
# ⚠️ suppliers_indonesia_streamlit.py 的 detect_kuehne_nagel() (供應商代號
# "KN") 只憑文字裡同時出現 "KUEHNE" 和 "NAGEL" 就判定，而 MM06 帳單裡
# IMPORT OFFICE/NOTIFY 欄位本來就印著 "KUEHNE + NAGEL S. A." 字樣，兩個字都
# 會命中；suppliers_indonesia_streamlit.py 先於本檔案註冊，所以已經在
# detect_kuehne_nagel() 加了緬甸 (RGN 發票號 + MMK 幣別) 排除，不要拿掉。
#
# 浮水印：頁面中間直排 "ORIGINAL" 字母 (L/A/N/I/G/I/R/O) 穿插在各行之間，
# 甚至插在費用列中間 (例如 "FCR FEE N 57.97 USD..."、"CFS CHARGE (EXPORT)
# I 576.64 USD...")。_MM06_ITEM_RE 容許費用金額前面多一個大寫字母；單獨
# 一個字母的行本身不符合任何擷取 regex 的結構，不用額外濾掉。
#
# CONSIGNEE／SHIPPER：都等於 "INVOICE TO" 第 1 行 (本案例的緬甸出口工廠，
# 同時是帳單的 Bill-to 對象，也是貨物的 Shipper；3 份樣本皆一致，使用者
# 修改說明也指定 CONSIGNEE 用這個欄位，不是 PDF 上另一個標示「CONSIGNEE」
# 的欄位——那個是買方 ADIDAS 子公司，修改說明明確說不填)。PDF 左右並排的
# "CONSIGNEE SHIPPER" 欄位會被 pdfplumber 併成一行 (例如 "ADIDAS ARGENTINA
# S.A. MYANMAR POU CHEN CO.,LTD")，右欄 (SHIPPER) 的值在 3 份樣本裡都剛好
# 跟 "INVOICE TO" 的值完全相同，不用另外切欄位。
#
# Volume：沿用同檔案 MM08/MM03 的寫法，直接輸出 "數字 M3" (不走
# suppliers_common_streamlit._fmt_volume()，那支函式是給 LCL 用的 "CBM"
# 單位，跟這裡帳單上印的 "VOL" 單位 M3 不同)；數字照 _mm02_trim 的方式去掉
# 多餘的小數尾數 0 ("16.570" -> "16.57"、"19.344" 不變)。
#
# VAT：整張帳單只有一列稅金 (CLAUDE.md VAT 分類第 2 種)：建一個獨立品項
# "VAT 5%"，amount=None，vat=SUBTOTAL 的 VAT AMOUNTS (緬甸商業稅固定 5%，
# 照修改說明寫死這個 Description，不要跟著 INVOICE VAT TOTAL 的稅率%動態
# 產生，寫法跟同檔案 MM03 的固定稅率 Description 一致)。查核：費用 MMK
# 加總 = SUBTOTAL NET AMOUNTS (extract_total)；NET + VAT = INVOICE TOTAL
# (extract_grand_total)。
#
# 不填 (照修改說明)：費用列下方的計算說明、USD 原幣、KN ACCOUNTING NO.、
# ACCOUNT NO.、DUE DATE、NOTIFY、IMPORT OFFICE、FEEDER、MOVEMENT TYPE、
# TERMS OF TRADE、WGHT、CO2 說明、經辦人。Order No. 在 DESCRIPTION OF
# GOODS 裡找不到 PO/P.O./ORDER NO. 字樣時填 N/A (目前樣本都是
# "AS PER ATTACHED" -> N/A)。MBL NO.、Container no. 固定 N/A (修改說明指定)。

_MM06_SUPPLIER = "Kuehne + Nagel Limited Myanmar"

_MM06_INV_RE = re.compile(
    r"INVOICE NO\.\s*/\s*DATE\s+(?P<no>\S+)\s+(?P<d>\d{1,2})\.(?P<m>\d{1,2})\.(?P<y>\d{4})")
_MM06_CONSIGNEE_RE = re.compile(r"(?m)^INVOICE TO\s*\n\s*(?P<name>.+?)\s*$")
_MM06_BL_RE = re.compile(r"KN TRACKING NO\.\s*(?P<no>[\d ]+)")
_MM06_VESSEL_RE = re.compile(
    r"(?m)VESSEL NAME\s+VOYAGE\s*\n\s*:\s*(?P<vessel>.+?)\s*:\s*(?P<voy>\S+)\s*$")
_MM06_POL_RE = re.compile(
    r"(?m)P\.\s*OF LOADING\s+ETD/ATD\s*\n\s*:\s*(?P<pol>.+?)\s*:\s*"
    r"(?P<d>\d{1,2})\.(?P<m>\d{1,2})\.(?P<y>\d{4})\s*$")
_MM06_POD_RE = re.compile(
    r"(?m)P\.\s*OF DISCHARGE\s+ETA/ATA\s*\n\s*:\s*(?P<pod>.+?)\s*:\s*"
    r"(?P<d>\d{1,2})\.(?P<m>\d{1,2})\.(?P<y>\d{4})\s*$")
_MM06_CARGO_RE = re.compile(
    r"DESCRIPTION OF GOODS\s+WGHT\s+VOL\s*\n\s*\d+\s+\S+\s+(?P<desc>.+?)\s+"
    r"(?P<wght>[\d,.]+)\s+(?P<vol>[\d,.]+)\s*\n")
_MM06_ORDER_RE = re.compile(r"(?:P\.?\s*O\.?|ORDER\s*NO\.?)\s*[:#]?\s*(\S+)", re.IGNORECASE)
# 費用列："FCR FEE N 57.97 USD 194,553.12 1"：描述、(可能插入的浮水印字母)、
# 美金原幣、USD、MMK金額、稅別代碼 (0=0%／1=5%)。浮水印字母在美金數字前後
# 都可能出現 (兩個 (?:[A-Z]\s+)? 分別容許)，描述本身不包含它 (靠 \s+ 分隔、
# 配合非貪婪比對自然切開)。
_MM06_ITEM_RE = re.compile(
    r"^(?P<desc>[A-Z][A-Za-z0-9() ./-]*?)\s+(?:[A-Z]\s+)?[\d.,]+\s*(?:[A-Z]\s+)?USD\s+"
    r"(?P<amt>[\d,]+\.\d{2})\s+(?P<tax>[01])\s*$", re.MULTILINE)
_MM06_SUBTOTAL_RE = re.compile(r"SUBTOTAL\s+MMK\s+(?P<net>[\d,]+\.\d{2})\s+(?P<vat>[\d,]+\.\d{2})")
_MM06_GRAND_TOTAL_RE = re.compile(r"INVOICE TOTAL\s+MMK\s+(?P<total>[\d,]+\.\d{2})")


def detect_mm06(text: str) -> bool:
    upper = text.upper()
    kn_hits = 0
    if "KN TRACKING NO." in upper:
        kn_hits += 1
    if "KN ACCOUNTING NO." in upper:
        kn_hits += 1
    if "SALES INVOICE" in upper and "KMSTEML" in upper:
        kn_hits += 1
    if "@KUEHNE-NAGEL.COM" in upper:
        kn_hits += 1
    if kn_hits < 2:
        return False

    mm_hits = 0
    if re.search(r"\bRGN\d+\b", upper):
        mm_hits += 1
    if re.search(r"CHARGE\s+MMK", upper) or "INVOICE TOTAL MMK" in upper:
        mm_hits += 1
    if "5.00%" in upper and "EXCHANGE RATE" in upper:
        mm_hits += 1
    if "YANGON, MYANMAR" in upper:
        mm_hits += 1
    return mm_hits >= 2


def _mm06_num(value: Optional[str]):
    if not value:
        return None
    try:
        return float(value.replace(",", ""))
    except ValueError:
        return None


def _mm06_trim(value: Optional[str]) -> Optional[str]:
    """VOL 數字去掉多餘的小數尾數 0 ('16.570' -> '16.57'、'19.344' 不變)。"""
    num = _mm06_num(value)
    return f"{num:g}" if num is not None else None


def _mm06_order_no(desc: Optional[str]) -> str:
    m = _MM06_ORDER_RE.search(desc) if desc else None
    return m.group(1) if m else "N/A"


def _mm06_items(text: str) -> List[Dict]:
    items: List[Dict] = []
    for m in _MM06_ITEM_RE.finditer(text):
        items.append({
            "description": m.group("desc").strip(),
            "amount": _mm06_num(m.group("amt")),
            "vat": None,
        })
    subtotal_m = _MM06_SUBTOTAL_RE.search(text)
    if subtotal_m:
        items.append({
            "description": "VAT 5%",
            "amount": None,
            "vat": _mm06_num(subtotal_m.group("vat")),
        })
    return items


def _mm06_total(text: str) -> Optional[float]:
    m = _MM06_SUBTOTAL_RE.search(text)
    return _mm06_num(m.group("net")) if m else None


def _mm06_grand_total(text: str) -> Optional[float]:
    m = _MM06_GRAND_TOTAL_RE.search(text)
    return _mm06_num(m.group("total")) if m else None


def parse_mm06(text: str) -> Dict:
    inv_m = _MM06_INV_RE.search(text)
    consignee_m = _MM06_CONSIGNEE_RE.search(text)
    bl_m = _MM06_BL_RE.search(text)
    vessel_m = _MM06_VESSEL_RE.search(text)
    pol_m = _MM06_POL_RE.search(text)
    pod_m = _MM06_POD_RE.search(text)
    cargo_m = _MM06_CARGO_RE.search(text)

    consignee = consignee_m.group("name").strip() if consignee_m else None

    header = {
        "invoice_no": inv_m.group("no") if inv_m else None,
        "invoice_date": (_format_date_en(inv_m.group("d"), inv_m.group("m"), inv_m.group("y"))
                         if inv_m else None),
        "supplier": _MM06_SUPPLIER,
        "consignee": consignee,
        "order_no": _mm06_order_no(cargo_m.group("desc") if cargo_m else None),
        "arrive_date": (_format_date_en(pod_m.group("d"), pod_m.group("m"), pod_m.group("y"))
                         if pod_m else None),
        "onboard_date": (_format_date_en(pol_m.group("d"), pol_m.group("m"), pol_m.group("y"))
                          if pol_m else None),
        "bl_no": re.sub(r"\s+", "", bl_m.group("no").strip()) if bl_m else None,
        "mbl_no": "N/A",
        "port_of_loading": pol_m.group("pol").strip() if pol_m else None,
        "port_of_discharge": pod_m.group("pod").strip() if pod_m else None,
        "volume": f"{_mm06_trim(cargo_m.group('vol'))} M3" if cargo_m else "N/A",
        "vessel": (f"{vessel_m.group('vessel').strip()} / {vessel_m.group('voy')}"
                   if vessel_m else None),
        "container_no": "N/A",
        "shipper": consignee,
    }
    items = _mm06_items(text) or [{}]
    return {"header": {}, "items": [{**header, **it} for it in items]}


register_supplier(
    "MM06", _MM06_SUPPLIER,
    detect_mm06, parse_mm06,
    extract_total=_mm06_total,
    extract_grand_total=_mm06_grand_total,
)


# ===========================================================================
# 供應商 MM10：Hutchison Logistics Myanmar Company Ltd. 的
# "INVOICE/DEBIT NOTE"，MMK 計價 (2026-12-24 建立)
# ===========================================================================
#
# 版面：全部是掃描檔 (Canon 掃描器 + ABBYY/IJ Scan)，PDF 內嵌的 OCR 文字層
# 不可靠 (常見數字/欄位錯位)，不能直接用 pdfplumber 原生文字層。一份 PDF
# 有 4~15 頁，只有第 1 頁是帳單，後面是報關單/DHL文件/照片/其他公司發票等
# 附件 (不轉)。用 page_text=_mm10_page_text 只對第 1 頁重新 OCR，其餘頁留空
# 字串、退回預設擷取 (沿用內嵌文字層，不用重新 OCR，附件本來就不轉，省時間)。
#
# 重新 OCR 第 1 頁要用 tesseract --psm 6 (整頁當一個文字區塊) + 灰階 +
# 自動對比：預設版面分析 (psm 3) 會把費用表的欄位拆成好幾個區塊分開輸出，
# 品名跟金額的對應順序整個打亂；psm 6 才會逐列印出
# 「品名 數量 單價 金額」(使用者 2026-12-24 比對 4 份樣本確認)。
#
# 一張單據 = 發票 (SI) + 代墊款 (DN) 兩個 Inv/DN No，各自的費用列混在同一張
# 費用表：Hutchison 自己的服務費 (Qty=1，Unit Price 跟 Amt 兩欄金額相同) 算
# SI，代墊款 (沒有 Qty/Unit Price，只有一欄金額) 算 DN。偵測時不看「哪個
# description」，只看這一列有沒有「單獨一個『1』+ 兩個相同金額」這個結構
# (比對 description 字樣不夠穩定：掃描檔 OCR 偶爾在代墊款列也黏一個雜訊
# 數字「1」，例如 "MACCS Fées 1 ' 30,000" 只有 1 個金額卻混進一個「1」，
# 這種情況看金額數量 (只有 1 個) 比看有沒有「1」準，所以用「金額數量>=2
# 且前後相等」判斷 SI，不是只看有沒有「1」)。
#
# VAT：「5% Commerical Tax for the above」是 SI 欄位裡的稅 (CLAUDE.md VAT
# 分類第 2 種，整張帳單只有一列稅金，但這裡的「整張」範圍只限 SI 那一組)：
# 建一個獨立品項，amount=None，vat=金額，invoice_no 算 SI。DN 那一組完全
# 沒有稅金 (VAT 分類第 3 種)。
#
# 查核：掃描檔品項列本身都讀得很穩定 (4 份樣本逐列核對都對)，但帳單最下方
# 「Total」/「Grand Total」這兩行的 OCR 穩定度明顯較差 (有的樣本整行漏讀、
# 有的只讀到一半)，不像品項列那麼可靠；extract_total/extract_grand_total
# 只在原文確實讀到「Total 未稅+稅後金額 代墊款金額」這一行時才回傳數字，
# 讀不到就不勾稽 (不強行用 OCR 不穩定的欄位去判定 ERROR，寧可讓查驗結果
# 停在「未勾稽」(低)，也不要因為總額被 OCR 誤讀而冒出假的 TOTAL_MISMATCH)。
#
# 不填 (照修改說明)：Job Ref.、ID No.、ID Date、Type (AIR/LCL/FCL、IMP/EXP)、
# QTY、Cargo、EDNo、ED Date、Delivery Date、From/To、TFS No、BoxTruck No.、
# PO No、Remarks。Arrive Date、on board date、MBL NO.、Port of Loading、
# Container no.、Shipper 固定 N/A (版面上沒有對應欄位)。

_MM10_SUPPLIER = "Hutchison Logistics Myanmar Company Ltd."


def detect_mm10(text: str) -> bool:
    """不能只認 "INVOICE/DEBIT NOTE"：PDF 內嵌的 OCR 文字層 (還沒被
    _mm10_page_text() 重新 OCR 以前) 常把它讀成 "TNVOTCE/DEBrr NOTE" 這種
    慘不忍睹的亂碼，但公司全名 "Hutchison Logistics Myanmar Company" 這幾個
    字本身在內嵌文字層反而讀得很穩定 (4 份樣本實測皆同)，用它當辨識依據。
    這個公司全名本身在部分掃描檔仍會被OCR拼錯 (例如 "Hutchlson
    Logistlcs"、"Hutchkon"、"l-lutchison"等各種拼字錯誤)，造成比對失敗、
    退而被 DHL/CH24/DSV_VN/KUEHNE_NAGEL 等關鍵字較寬鬆的供應商誤判命中
    (使用者 2026-12-29 抽查 MM10-辨識等級(低) 發現)。改用信頭上「HUTCHISON
    PORTS / HUTCHISON LOGISTICS」兩行 logo 字樣當備援判斷依據 (見
    suppliers_common_streamlit.py 的 has_hutchison_logistics_header())：
    這是向量版文字而非掃描 OCR，比公司全名穩定，但仍可能被誤讀單一字元
    (例如 "I" 讀成撇號 "HUTCH'SONPORTS"，實際重新轉檔樣本
    SI-0-13917- 246992019-MPC-LCL_0001.pdf 發現)，所以用寬鬆 regex 而非單純
    字串比對。要同時比對到 HUTCHISONPORTS 和 "LOGISTICS" 兩者，不能只看
    HUTCHISONPORTS——Hutchison Ports 集團旗下其他子公司 (例如貨櫃場 Myanmar
    International Terminals Thilawa Limited) 的單據信頭也印同一個
    HUTCHISONPORTS logo，但不會印 "LOGISTICS"，只看 HUTCHISONPORTS 會把那些
    非 Hutchison Logistics 帳單的附件也誤判進來 (2026-12-29 sample4.pdf
    第 7 頁 MITT Terminal Charges Collection Form 實測)。"""
    upper = text.upper()
    return ("HUTCHISON LOGISTICS MYANMAR COMPANY" in upper
            or has_hutchison_logistics_header(upper))


def _mm10_rescue_totals_text(page) -> str:
    """整頁 OCR (--psm 6) 偶爾完全讀不到頁尾「Total/Grand Total」這兩行 (見
    sample4 FCL 實測)；就算讀到，個別數字也常誤判 (6→5、1→l、0→O 等)。但
    PDF 內嵌文字層 (未經整頁 OCR 重算) 的「Total」「Grand」這兩個字本身位置
    抓得很準。改成：用內嵌文字層先定位這兩個字的座標，只對「數字本身」
    各自切一塊小範圍，用 600dpi 向量裁切 (不是把整頁圖放大，裁切清晰度才夠)
    重新 OCR，兩個數字不會因為切成同一塊而黏在一起讀不出空格。「Total」
    那一行左欄是 SI (含稅) 總額、右欄是 DN 總額 (不含稅)，4 份樣本實測皆同；
    只有部分發票才印「Grand Total」(= SI+DN 合計，兩組都有才會印)。"""
    import pytesseract
    from PIL import ImageOps
    try:
        words = page.extract_words()
    except Exception:
        return ""
    label_words = [w for w in words if w["text"].strip().lower() == "total"]
    if not label_words:
        return ""
    lines_out = []
    seen_tops = set()
    for tw in label_words:
        top = tw["top"]
        key = round(top)
        if key in seen_tops:
            continue
        seen_tops.add(key)
        same_line = [w for w in words if abs(w["top"] - top) <= 3]
        same_line.sort(key=lambda w: w["x0"])
        is_grand = any(w["text"].strip().lower() == "grand" for w in same_line)
        num_words = [w for w in same_line if w["text"].strip().lower() not in ("total", "grand")]
        if not num_words:
            continue
        nums = []
        for nw in num_words:
            x0, x1 = nw["x0"] - 4, nw["x1"] + 4
            y0, y1 = nw["top"] - 4, nw["bottom"] + 4
            try:
                crop = page.within_bbox((max(0, x0), max(0, y0),
                                          min(page.width, x1), min(page.height, y1)))
                img = crop.to_image(resolution=600).original
            except Exception:
                nums = []
                break
            gray = ImageOps.autocontrast(img.convert("L"))
            ocr_text = ""
            for psm in (7, 8, 6):
                ocr_text = pytesseract.image_to_string(
                    gray, lang="eng",
                    config=f"--psm {psm} -c tessedit_char_whitelist=0123456789,").strip()
                if re.fullmatch(r"\d[\d,]*\d|\d+", ocr_text):
                    break
            m = re.fullmatch(r"\d[\d,]*\d|\d+", ocr_text)
            if not m:
                nums = []
                break
            nums.append(m.group(0))
        if len(nums) < len(num_words):
            continue
        label = "Grand Total" if is_grand else "Total"
        lines_out.append(f"{label} " + " ".join(nums))
    return "\n".join(lines_out)


def _mm10_page_text(pdf_path: str) -> List[str]:
    """只有第 1 頁 (帳單頁) 需要重新 OCR (見上方版面說明)；其餘頁回傳空字串，
    交給 supplier_pages() 退回預設擷取 (沿用內嵌文字層，不用 OCR)。頁尾
    Total/Grand Total 另外用 _mm10_rescue_totals_text() 補救，補到的話放在
    最前面，讓 _MM10_TOTAL_LINE_RE 優先比對到這個乾淨版本 (見該函式說明)。"""
    import pdfplumber
    import pytesseract
    from PIL import ImageOps
    with pdfplumber.open(pdf_path) as pdf:
        n = len(pdf.pages)
        if n == 0:
            return []
        page = pdf.pages[0]
        image = page.to_image(resolution=300).original
        rescue = _mm10_rescue_totals_text(page)
    gray = ImageOps.autocontrast(image.convert("L"))
    text = pytesseract.image_to_string(gray, lang="eng", config="--psm 6") or ""
    if rescue:
        text = rescue + "\n" + text
    return [text] + [""] * (n - 1)


def _mm10_num(value: Optional[str]):
    if not value:
        return None
    try:
        return float(value.replace(",", ""))
    except ValueError:
        return None


_MM10_INVOICE_NOS_RE = re.compile(r"\S{1,3}\s*/\s*(\d{5,})\s+DN\s*/\s*(\d{5,})")
_MM10_DATE_RE = re.compile(
    r"Job\s*Ref\.?\s*:?\s*\S+\s+Date\s*:?\s*(?P<d>\d{1,2})/(?P<m>\d{1,2})/(?P<y>\d{4})")
_MM10_CONSIGNEE_BLOCK_RE = re.compile(r"INVOICE/DEBIT NOTE\s*\n(.*?)\n\s*No\s*\(", re.DOTALL)
_MM10_ORDER_RE = re.compile(r"Customer\s*Ref\.?\s*:\s*(?P<ref>.*?)\s*Inv\s*/\s*DN\s*No")
_MM10_BL_RE = re.compile(r"BL\s*No\.?\s*[:;.,]?\s*(?P<bl>\d{4,})?\s*EDNo")
_MM10_BOOKING_RE = re.compile(r"Booking\s*No\.?\s*:?\s*(?P<bk>\d{4,})")
_MM10_POD_RE = re.compile(r"POD\s*[:;]?\s*(?P<pod>[A-Z]{2,8})\s+BoxTruck")
_MM10_TEU_FEU_RE = re.compile(
    r"TEU\s*[:.i]?\s*(?P<teu>[0-9Oo])[^0-9A-Za-z]{0,3}FEU\s*:?\s*(?P<feu>[0-9Oo])")
_MM10_VESSEL_RE = re.compile(r"(?m)Vessel\s*Name\s*:?\s*(?P<vessel>[A-Z][A-Z ]{3,30}?)\s*$")


def _mm10_invoice_nos(text: str):
    """回傳 (SI/xxxxxxxxx, DN/xxxxxxxxx)。掃描檔 OCR 常把 "SI" 讀成 "$1"/"§1"
    (S 讀成 $/§、I 讀成 1)，"DN" 本身讀得很穩定，用 "DN/數字" 當錨點往前找
    緊接的那一組斜線號碼即可，不用管 "SI" 本身被讀成什麼。"""
    m = _MM10_INVOICE_NOS_RE.search(text)
    if not m:
        return None, None
    return f"SI/{m.group(1)}", f"DN/{m.group(2)}"


def _mm10_consignee(text: str) -> Optional[str]:
    """抬頭框公司名稱：在 "INVOICE/DEBIT NOTE" 跟地址行 "No (...)" 之間，
    客戶代碼 (例 M00083，OCR 常多讀/少讀字母變成 "MO00083"/"Mo0083") 的
    下一行就是公司名稱，取這個區塊最後一個非空行，不用管代碼本身被讀成
    什麼樣子。"""
    m = _MM10_CONSIGNEE_BLOCK_RE.search(text)
    if not m:
        return None
    lines = [ln.strip(" |") for ln in m.group(1).splitlines() if ln.strip(" |")]
    return lines[-1] if lines else None


def _mm10_order_no(text: str) -> Optional[str]:
    m = _MM10_ORDER_RE.search(text)
    if not m:
        return None
    ref = re.sub(r"[^A-Za-z0-9\-]+$", "", m.group("ref").strip())
    return ref or None


def _mm10_bl_no(text: str) -> Optional[str]:
    """BL No. 空白時填 Booking No. (使用者指定)。"""
    m = _MM10_BL_RE.search(text)
    if m and m.group("bl"):
        return m.group("bl")
    m2 = _MM10_BOOKING_RE.search(text)
    return m2.group("bk") if m2 else None


def _mm10_pod(text: str) -> Optional[str]:
    m = _MM10_POD_RE.search(text)
    return m.group("pod") if m else None


def _mm10_volume(text: str) -> Optional[str]:
    m = _MM10_TEU_FEU_RE.search(text)
    if not m:
        return None
    def _digit(ch):
        return 0 if ch.upper() == "O" else int(ch)
    teu, feu = _digit(m.group("teu")), _digit(m.group("feu"))
    if teu == 1:
        return "1 x 20'"
    if feu == 1:
        return "1 x 40'"
    return None


def _mm10_vessel(text: str) -> Optional[str]:
    m = _MM10_VESSEL_RE.search(text)
    return m.group("vessel").strip() if m else None


# 費用品名照帳單固定格式整理成的對照表 (使用者修改說明 + 4 份樣本確認)。
# SI/DN 分組不是靠這份清單判斷 (見 _mm10_items() 的金額結構判斷)，這份只負責
# 把 OCR 讀到的雜訊字樣 (例如 "Customs Secu rity Charges"、"MACCS Fées")
# 轉成乾淨的標準寫法。日後新增代墊款項目種類時，在這裡加一筆即可。
_MM10_LABELS = [
    (re.compile(r"Logistics\s+Service\s+Fees\s*-?\s*Imp", re.I), "Logistics Service Fees-Imp"),
    (re.compile(r"Logistics\s+Service\s+Fees\s*-?\s*Exp", re.I), "Logistics Service Fees-Exp"),
    (re.compile(r"Document\s+Handling\s+Fees\s*-?\s*Imp", re.I), "Document Handling Fees - Imp"),
    (re.compile(r"Document\s+Handling\s+Fees\s*-?\s*Exp", re.I), "Document Handling Fees - Exp"),
    (re.compile(r"5\s*%\s*Commer[ei]+cal\s+Tax\s+for\s+the\s+above", re.I),
     "5% Commerical Tax for the above"),
    (re.compile(r"(?P<p>LCL|FCL)\s*Customs\s+Brokerage\s+Fees\s*\(\s*Sea\s*\)\s*-?\s*Exp", re.I),
     None),  # 動態帶 LCL/FCL 前綴，見下方 _mm10_canonical_desc()
    (re.compile(r"Customs\s+Brokerage\s+Fees\s*\(\s*Air\s*\)\s*Imp", re.I),
     "Customs Brokerage Fees (Air) Imp"),
    (re.compile(r"FCL\s+Trucking\s+Port\s*-?\s*Exp", re.I), "FCL Trucking Port - Exp"),
    (re.compile(r"FCL\s+Driver\s+Allowance\s*-?\s*Exp", re.I), "FCL Driver Allowance - Exp"),
    (re.compile(r"FCL\s+Trucking\s+Logistics\s+Service\s*\(\s*Port\s*\)", re.I),
     "FCL Trucking Logistics Service (Port)"),
    # Hutchison 代辦報關表格 (Form A/D/E/CO) 的申請服務費，SI 列 (見下方
    # _MM10_SI_CANONICAL_DESCS 說明)。OCR 對這行雜訊很重，"A/D/E/CO" 這幾個
    # 字母常被拆行加空格、斜線被讀成字母 "l"，甚至 "Application" 整個字被
    # OCR 成 "Rpplication" (缺開頭 A)；不比對到 "Application" 字尾，只認
    # "Form" 跟 "CO" 這兩個比較穩定的錨點 (2026-12-30 抽查發現)。
    (re.compile(r"F\s?orm\s+A.{0,20}?CO\b", re.I), "Form A/D/E/CO Application"),
    # 提貨卡 (Product Card) 申請服務費，跟 Form A/D/E/CO Application 同性質，
    # 也是 SI 列；"Official Payment for Product Card" 才是代墊的政府規費
    # (DN)，兩者名稱雖像但不同列 (2026-12-30 抽查發現)。
    (re.compile(r"Product\s+Card\s+Application\s+Service\s+Fees\s*-?\s*Exp(?:ort)?", re.I),
     "Product Card Application Service Fees-Exp"),
    (re.compile(r"Product\s+Card\s+Application\s+Service\s+Fees\s*-?\s*Imp(?:ort)?", re.I),
     "Product Card Application Service Fees-Imp"),
    (re.compile(r"MACCS\s+F[eé]+es", re.I), "MACCS Fees"),
    (re.compile(r"Documents\s+Copying\s+Charges", re.I), "Documents Copying Charges"),
    (re.compile(r"Customs\s+Secu\s*rity\s+Charges", re.I), "Customs Security Charges"),
    (re.compile(r"Port\s+Charges", re.I), "Port Charges"),
    (re.compile(r"Entrance\s+Fees\s*\(\s*ICD\s*\)", re.I), "Entrance Fees (ICD)"),
    (re.compile(r"LO\s*/\s*LO\s+Charges\s*\(\s*MT\s+Container\s*\)", re.I),
     "LO/LO Charges (MT Container)"),
    (re.compile(r"Bridge,?\s*Toll\s+Fees", re.I), "Bridge,Toll Fees"),
    (re.compile(r"Empty\s+Container\s+Selection\s+Charge", re.I), "Empty Container Selection Charge"),
    (re.compile(r"Weight\s+Charge", re.I), "Weight Charge"),
    (re.compile(r"Demurrage\s+Charges", re.I), "Demurrage Charges"),
]
_MM10_NON_ITEM_RE = re.compile(r"^(Total|Grand\s+Total|Sub\s*Total|Amount\s+Due)\b", re.I)

# 哪些標準費用名稱固定屬於 SI (Hutchison 自己收的服務費，Qty=1/單價=金額，
# 要加 5% 稅)：Logistics Service Fees、Document Handling Fees、Customs
# Brokerage Fees (Sea/Air)、FCL Trucking 系列、Form A/D/E/CO Application、
# Product Card Application Service Fees。其餘 (MACCS Fees、Documents
# Copying Charges 等代墊款，以及任何「Official Payment for ...」字樣的列)
# 固定屬於 DN。判斷依據是「費用名稱本身」，不是 OCR 讀到幾個金額：掃描檔
# 常常漏讀 SI 列裡重複的單價那一欄 (只剩 1 個金額)，用「金額數量/是否相等」
# 當唯一依據會把這些 SI 費用誤判成 DN (使用者 2026-12-29 抽查
# MM10-辨識等級(低) 387 份，約 70+ 份有這個問題：SI 費用被歸進 DN，兩邊的
# 金額勾稽都對不上，但兩邊加總剛好等於正確的 SI+DN 合計；2026-12-30 重轉
# 306 份後，再發現 Form A/D/E/CO Application 與 Product Card Application
# Service Fees 這兩種費用也有同樣的問題，約 30 份同類帳單)。
_MM10_SI_CANONICAL_DESCS = frozenset({
    "Logistics Service Fees-Imp",
    "Logistics Service Fees-Exp",
    "Document Handling Fees - Imp",
    "Document Handling Fees - Exp",
    "Customs Brokerage Fees (Air) Imp",
    "FCL Trucking Port - Exp",
    "FCL Driver Allowance - Exp",
    "FCL Trucking Logistics Service (Port)",
    "Form A/D/E/CO Application",
    "Product Card Application Service Fees-Exp",
    "Product Card Application Service Fees-Imp",
})


def _mm10_canonical_desc(raw: str) -> Optional[str]:
    """OCR 雜訊字樣 -> 標準費用名稱。抓不到任何已知項目、但看起來是
    Total/Grand Total 這類小計列 (理論上已經被 _mm10_item_block() 的結束
    錨點擋在費用表外，這裡多一層保險) 時回傳 None，呼叫端跳過該列，不當
    成一筆假費用。真的遇到還沒收錄的新代墊款項目時，照 OCR 原文輸出
    (不要憑空丟掉，缺字再回來補這份清單)。"""
    cleaned = re.sub(r"\s+", " ", raw).strip(" :;,.")
    if not cleaned or _MM10_NON_ITEM_RE.match(cleaned):
        return None
    for pat, canonical in _MM10_LABELS:
        m = pat.search(cleaned)
        if not m:
            continue
        if canonical is None:  # LCL/FCL Customs Brokerage Fees (Sea)-Exp
            return f"{m.group('p').upper()} Customs Brokerage Fees (Sea)-Exp"
        return canonical
    return cleaned


_MM10_REMARK_CUT_RE = re.compile(r"CR|for\s+inspection", re.I)
_MM10_NUM_RE = re.compile(r"\d{1,3}(?:,\d{3})+|\d{2,}")


def _mm10_item_block(text: str) -> str:
    """費用表範圍：從 "Vessel Name" 那一行之後開始，到第一個 "Total"
    (不管是獨立一行的 "Total xxx" 還是 "Grand Total xxx"，兩者都含
    "Total" 這個字) 為止；掃描品質不穩定、兩者都讀不到時，改用條款文字
    "(All service" 當結束點；兩個都讀不到才取到全文結尾。"""
    start_m = re.search(r"Vessel\s*Name\b.*", text)
    rest = text[start_m.end():] if start_m else text
    end_m = re.search(r"\bTotal\b", rest, re.I)
    if not end_m:
        end_m = re.search(r"\(?\s*All\s+service", rest, re.I)
    return rest[:end_m.start()] if end_m else rest


def _mm10_items(text: str, si_no: str, dn_no: str) -> List[Dict]:
    """逐列判斷 SI/DN：先看費用名稱本身 (_MM10_SI_CANONICAL_DESCS)，固定是
    Hutchison 自己收的服務費 (SI) 就算 SI，固定是代墊款就算 DN；這個比對比
    OCR 數字結構準，因為掃描檔常常漏讀 SI 列裡重複的單價那一欄 (使用者
    2026-12-29 抽查發現，見上方常數說明)。只有遇到清單外的新名稱 (還沒收錄
    的費用類型) 才退回舊的數字結構判斷：有 Qty/Unit Price 欄的 SI 費用列會
    印成『品名 1 單價 junk 金額』，Qty=1，單價跟金額剛好是同一個數字印兩次；
    代墊款的 DN 費用列沒有 Qty/Unit Price 欄，只印一個金額。用『這一列抓到
    幾個金額、前後是否相等』判斷比直接找有沒有一個單獨的『1』準，因為掃描檔
    OCR 偶爾會在 DN 列也混進一個雜訊『1』(例如 "MACCS Fées 1 ' 30,000" 其實
    只有 1 個金額)，見上方供應商說明。"""
    items: List[Dict] = []
    for raw_line in _mm10_item_block(text).splitlines():
        line = raw_line.strip()
        if not line:
            continue
        trimmed = _MM10_REMARK_CUT_RE.split(line, maxsplit=1)[0]
        nums = _MM10_NUM_RE.findall(trimmed)
        if not nums:
            continue
        first_num_m = _MM10_NUM_RE.search(trimmed)
        desc = _mm10_canonical_desc(trimmed[:first_num_m.start()])
        if desc is None:
            continue
        values = [_mm10_num(n) for n in nums]
        if desc in _MM10_SI_CANONICAL_DESCS or desc.endswith("Customs Brokerage Fees (Sea)-Exp"):
            is_si = True
        else:
            is_si = len(values) >= 2 and values[0] == values[-1]
        amount = values[-1]
        if "Commerical Tax" in desc:
            items.append({"invoice_no": si_no, "description": desc, "amount": None, "vat": amount})
        else:
            items.append({"invoice_no": si_no if is_si else dn_no,
                           "description": desc, "amount": amount, "vat": None})
    return items


_MM10_TOTAL_LINE_RE = re.compile(
    r"(?<!Grand )\bTotal\b\D*?(?P<n1>\d{1,3}(?:,\d{3})+)(?:\D+(?P<n2>\d{1,3}(?:,\d{3})+))?", re.I)


def _mm10_extract_total(text: str):
    """DN 那一組完全沒有稅金 (見上方供應商說明)，帳單自己印的「Total」那一行
    第 2 個數字就是 DN 的未稅 (也是唯一) 總額；OCR 這一行常常整行漏讀，讀不到
    就不勾稽 (回傳 None，不是 0，不會被當成不一致)。"""
    _, dn_no = _mm10_invoice_nos(text)
    m = _MM10_TOTAL_LINE_RE.search(text)
    if not dn_no or not m or not m.group("n2"):
        return None
    return {dn_no: _mm10_num(m.group("n2"))}


def _mm10_extract_grand_total(text: str):
    """SI 那一組帳單自己印的「Total」第 1 個數字已經是含稅總額 (未稅費用+
    5% 稅)，直接當 SI 這張發票的含稅總額勾稽用。"""
    si_no, _ = _mm10_invoice_nos(text)
    m = _MM10_TOTAL_LINE_RE.search(text)
    if not si_no or not m:
        return None
    return {si_no: _mm10_num(m.group("n1"))}


def parse_mm10(text: str) -> Dict:
    si_no, dn_no = _mm10_invoice_nos(text)
    date_m = _MM10_DATE_RE.search(text)

    header = {
        "invoice_date": (_format_date_en(date_m.group("d"), date_m.group("m"), date_m.group("y"))
                         if date_m else None),
        "supplier": _MM10_SUPPLIER,
        "consignee": _mm10_consignee(text),
        "order_no": _mm10_order_no(text) or "N/A",
        "arrive_date": "N/A",
        "onboard_date": "N/A",
        "bl_no": _mm10_bl_no(text) or "N/A",
        "mbl_no": "N/A",
        "port_of_loading": "N/A",
        "port_of_discharge": _mm10_pod(text) or "N/A",
        "volume": _mm10_volume(text) or "N/A",
        "vessel": _mm10_vessel(text) or "N/A",
        "container_no": "N/A",
        "shipper": "N/A",
    }
    items = _mm10_items(text, si_no or "N/A", dn_no or "N/A") or [{}]
    return {"header": {}, "items": [{**header, **it} for it in items]}


register_supplier(
    "MM10", _MM10_SUPPLIER,
    detect_mm10, parse_mm10,
    multi_page=True,
    page_text=_mm10_page_text,
    extract_total=_mm10_extract_total,
    extract_grand_total=_mm10_extract_grand_total,
)


# ===========================================================================
# 供應商 MM09：EVERGREEN LOGISTICS CORP. (長榮物流，台北開單，目的港緬甸
# YANGON) 的 "INVOICE"，USD 計價，Excel 帳單 (.xls 舊格式，1 份檔案 1 張
# 工作表 Sheet0、1 張發票)
# ===========================================================================
#
# 版面：A 欄是標籤、C 欄固定 ":"、D 欄是值 (例 "B/L  No." : "ARM0447087")。
# "To" 出現 2 次：第 1 個 (表頭，Bill-to) 是 CONSIGNEE，第 2 個 (From 下面)
# 是目的港 (Port of discharge)。
#
# VAT：帳單完全沒有稅金欄 (vat 全部留 None，不傳 extract_grand_total，見
# CLAUDE.md VAT 分類第 3 種)。查核只做「費用加總 = 帳單印的 Total 列
# USD」(sheet_totals)。帳單沒有發票號碼，INVOICE NO/B/L NO. 都用 B/L No.。
#
# 不填 (照修改說明)：Quantity、Unit、Rate、Carrier、Account、Remark (銀行
# 資料)；Order No./MBL NO./Shipper 固定 "N/A"。
#
# Volume 格式是這家供應商專屬的寫法 (使用者修改說明指定「數量 + 櫃型」，
# 例 "1 x 20'"、"1 x 40'HQ")，不是全供應商共用的 _fmt_volume() 格式——
# 不要套用別家的材積格式 (CLAUDE.md「其他經驗」已說明每家格式可能不同)。

_MM09_SUPPLIER = "EVERGREEN LOGISTICS CORP."

_MM09_DATE_RE = re.compile(r"([A-Za-z]{3})\.?\s*(\d{1,2}),\s*(\d{4})")
_MM09_CONTAINER_RE = re.compile(r"([A-Z]{3,4}\d{6,7})\s*\(([^)]+)\)")


def detect_mm09(text: str) -> bool:
    upper = text.upper()
    return "EVERGREEN LOGISTICS CORP." in upper and "FREIGHT & CHARGE" in upper


def _mm09_date(value) -> Optional[str]:
    m = _MM09_DATE_RE.match(_vn_text(value))
    if not m:
        return None
    month_abbr, day, year = m.groups()
    return _format_date_en_from_month_name(day, month_abbr, year)


def _mm09_volume_containers(value):
    """Container No. 欄 (例 "CMAU2021368(20')")：回傳 (Volume, Container no.)。
    Volume 用「數量 x 櫃型」(照原文大小寫/撇號)，多種櫃型用「, 」；Container
    no. 去掉括號，多個用「, 」。"""
    text = _vn_text(value)
    items = _MM09_CONTAINER_RE.findall(text)
    if not items:
        return None, (text or None)
    numbers = ", ".join(num for num, _ in items)
    counts: Dict[str, int] = {}
    order: List[str] = []
    for _, kind in items:
        kind = kind.strip()
        if kind not in counts:
            counts[kind] = 0
            order.append(kind)
        counts[kind] += 1
    volume = ", ".join(f"{counts[k]} x {k}" for k in order)
    return volume, numbers


def _mm09_fields(rows) -> Dict[str, list]:
    """逐列掃描「標籤 : 值」列 (A 欄標籤、C 欄 ':'、D 欄值)，回傳
    標籤 (連續空白壓成一個、大寫) -> [值, ...] (可能重複，例如 "To")。"""
    fields: Dict[str, list] = {}
    for row in rows:
        if len(row) < 4 or _vn_text(row[2]) != ":":
            continue
        label = _vn_text(row[0])
        if not label:
            continue
        fields.setdefault(re.sub(r"\s+", " ", label).upper(), []).append(row[3])
    return fields


def _mm09_items_and_total(rows):
    """"Freight & Charge" 表頭列之後逐列擷取品項，直到 "Total" 列收尾 (同名
    費用可能出現 2 次，都要列，不合併)。"""
    start = None
    for i, row in enumerate(rows):
        if row and _vn_text(row[0]).upper() == "FREIGHT & CHARGE":
            start = i + 1
            break
    items: List[Dict] = []
    total = None
    if start is None:
        return items, total
    for row in rows[start:]:
        desc = _vn_text(row[0]) if row else ""
        if not desc:
            continue
        if desc.upper() == "TOTAL":
            total = _vn_num(row[9] if len(row) > 9 else None)
            break
        items.append({"description": desc, "amount": _vn_num(row[9] if len(row) > 9 else None), "vat": None})
    return items, total


def _mm09_doc(rows):
    fields = _mm09_fields(rows)

    def first(label):
        values = fields.get(label)
        return values[0] if values else None

    to_values = fields.get("TO", [])
    consignee = _vn_text(to_values[0]) or None if to_values else None
    port_of_discharge = _vn_text(to_values[1]) or None if len(to_values) > 1 else None
    raw_supplier = rows[1][0] if len(rows) > 1 else None
    supplier = str(raw_supplier).split("\n")[0].strip() if raw_supplier else None
    bl_no = _vn_text(first("B/L NO.")) or None
    volume, container_no = _mm09_volume_containers(first("CONTAINER NO."))
    items, total = _mm09_items_and_total(rows)

    header = {
        "invoice_no": bl_no,
        "invoice_date": _mm09_date(first("ISSUE DATE")),
        "supplier": supplier,
        "consignee": consignee,
        "order_no": "N/A",
        "arrive_date": _mm09_date(first("ETA")),
        "onboard_date": _mm09_date(first("O/B DATE")),
        "bl_no": bl_no,
        "mbl_no": "N/A",
        "port_of_loading": _vn_text(first("FROM")) or None,
        "port_of_discharge": port_of_discharge,
        "volume": volume,
        "vessel": _vn_text(first("VSL/VOY")) or None,
        "container_no": container_no,
        "shipper": "N/A",
    }
    items = items or [{}]
    return {"header": {}, "items": [{**header, **it} for it in items]}, bl_no, total


def sheet_parse_mm09(book) -> List[Dict]:
    return [_mm09_doc(rows)[0] for _, rows in book.sheets]


def sheet_totals_mm09(book) -> List[Dict]:
    totals = []
    for _, rows in book.sheets:
        _, bl_no, total = _mm09_doc(rows)
        totals.append({"invoice_no": bl_no, "total": total})
    return totals


register_supplier(
    "MM09", _MM09_SUPPLIER, detect_mm09, None,
    sheet_parse=sheet_parse_mm09, sheet_totals=sheet_totals_mm09,
)


# ===========================================================================
# 供應商 MM11：TRANS WAGON INTENATIONAL(HK) CO.,LTD 的 "FREIGHT INVOICE"，
# 台灣/越南出口、目的港緬甸 YANGON，USD 計價，Excel 帳單 (.xlsx，1 份檔案
# 1 張工作表、1 張發票，2026-12-29 建立)
# ===========================================================================
#
# 版面：A 欄是標籤 (有的加冒號)、B 欄是值 (POL/ETD、POD/ETA、SHIPPER、
# HOUSE B/L NO.、MASTER B/L、VESSEL/VOY、NO. OF PKGS、KGS / LBS (G)、CBM、
# CNTR. COUNT、CNTR. NO.)；INVOICE DATE／INVOICE NO 另外在 E 欄標籤、F 欄
# 值。費用列：A=品名、D=RATE、E=QTY、F=AMOUNT；「DESCRIPTION OF CHARGES
# UNIT」是費用表表頭，「TOTAL AMOUNT」(E 欄)＋金額 (F 欄) 是合計列，兩者
# 之間夾雜表頭資訊列 (HOUSE B/L NO. 等)，不是真正的費用 (「HOUSE B/L NO.」
# 那一列 F 欄可能是 0，用標籤攔截掉，不會被誤判成費用)。各標籤的冒號/空白
# 寫法每份帳單不盡相同 (例「MASTER B/L:」vs「MASTER B/L NO:」、「VESSEL/VOY」
# vs「VESSEL/VOY:」)，一律用「去掉行尾冒號後的前綴」比對，不要求完全相等。
#
# 這家貨代 (TRANS WAGON INT'L (HK) CO.,LTD) 的帳單匯款帳戶欄固定印
# "A/C NAME : TRANS WAGON INT'L (HK)CO.,LTD" (縮寫 INT'L)，剛好跟中國
# CH05_USD 的偵測字樣幾乎相同——40 份緬甸帳單原本全部被 detect_ch05_usd()
# 誤判成 CH05 (它只看 nospace 版的 "TRANSWAGONINT'L(HK)"，不管這幾個字出現
# 在帳單的哪個欄位)，CH05 的規則抓不到任何標籤 (完全是另一套版面)，所以
# 全部變成「低」。已經在 suppliers_china_streamlit.py 的 detect_ch05_usd()
# 加上 "MYANMAR POU CHEN" 排除，讓這裡能接手；不要再改 CH05_USD 的擷取
# 規則，也不要只靠調整 import 順序解決 (兩國關鍵字本來就可能撞到，用排除
# 字樣處理，跟 MM02/MM03 排除 OPL_USD／Maersk 印尼版的既有寫法一致)。
#
# SUPPLIER：固定照帳單右下角的全名寫法 "TRANS WAGON INTENATIONAL(HK)
# CO.,LTD" (注意是 "INTENATIONAL"，跟匯款帳戶欄的縮寫 "INT'L" 是同一家公司
# 兩種不同拼法，照抬頭全名這份，不要「修正」成縮寫)。
#
# VAT：帳單完全沒有稅金欄 (vat 全部留 None，不傳 extract_grand_total，見
# CLAUDE.md VAT 分類第 3 種)。查核只做「費用加總 = TOTAL AMOUNT」
# (sheet_totals)。Order No. 沒有對應概念 (CUST. REF. NO. 欄位所有樣本都是
# 空白)，固定 "N/A"。
#
# Volume：依序接「NO. OF PKGS／KGS / LBS (G)／CBM (若有獨立一列)／
# CNTR. COUNT (若有，固定帶 "CNTR. COUNT " 前綴，照抄原始值——有的是真的
# 櫃型/櫃數、有的其實是 CFS 併櫃的 CBM 數字，使用者修改說明指定兩種都照抄，
# 不要自己判斷哪個才是『真正』的材積)」，缺的部分不列，用 " / " 串起來
# (使用者修改說明指定的專屬寫法，不是全供應商共用的 _fmt_volume())。
# KGS / LBS (G) 欄位值通常已經是「數字+單位」的文字 (例"24552 KGS")，但
# CFS 併櫃版面這欄有時是純數字儲存格 (例 721.45，沒有文字單位)，這種情況
# 才補上 " KGS" (見 _mm11_kgs_text())；CNTR. COUNT 欄純數字時 (例 2.03)
# 不需要另外補單位，照抄數字本身即可。
#
# B/L NO./MBL NO./Container no.：分別對應 HOUSE B/L NO./MASTER B/L/
# CNTR. NO.，沒有對應列時固定 "N/A" (使用者修改說明明確指定)。CNTR. NO.
# 下一列 A 欄空白、B 欄有值時是接續的櫃號，要接上 (多行用單一空白接起來)。
#
# Description：品名 +「（RATE × QTY）」(全形括號、× 前後各一個半形空白，
# 使用者修改說明指定的寫法；RATE/QTY 照儲存格原始數字，去掉多餘的小數
# 尾數 0)。

_MM11_SUPPLIER = "TRANS WAGON INTENATIONAL(HK) CO.,LTD"


def detect_mm11(text: str) -> bool:
    upper = text.upper()
    if "FREIGHT INVOICE" not in upper or "TRANS WAGON" not in upper:
        return False
    if "DESCRIPTION OF CHARGES UNIT" not in upper:
        return False
    return "MYANMAR POU CHEN" in upper or "YANGON(MYANMAR)" in upper


def _mm11_norm_label(value) -> str:
    """去掉行尾冒號/空白後的大寫標籤，給「前綴比對」用 (各份帳單冒號/空白
    寫法不盡相同，見上方供應商說明)。"""
    text = _vn_text(value).upper()
    return re.sub(r"\s*:\s*$", "", text).strip()


def _mm11_date(value) -> Optional[str]:
    """INVOICE DATE 可能是 Excel 日期、也可能是文字 'mm-dd-yyyy'。"""
    if value is None:
        return None
    if isinstance(value, (datetime.datetime, datetime.date)):
        return _format_date_en(value.day, value.month, value.year)
    m = re.fullmatch(r"\s*(\d{1,2})-(\d{1,2})-(\d{4})\s*", _vn_text(value))
    return _format_date_en(m.group(2), m.group(1), m.group(3)) if m else None


_MM11_PORT_DATE_RE = re.compile(r"^(?P<port>.+?)\s*/\s*(?P<date>\d{1,2}-\d{1,2}-\d{4})\s*$")


def _mm11_port_date(value):
    """「POL / ETD」「POD / ETA」欄位值 '港口 / mm-dd-yyyy' -> (港口, 日期字串)。"""
    m = _MM11_PORT_DATE_RE.match(_vn_text(value))
    if not m:
        return None, None
    return m.group("port").strip(), _mm11_date(m.group("date"))


def _mm11_kgs_text(raw) -> Optional[str]:
    """KGS / LBS (G) 欄位：純數字儲存格 (CFS 併櫃版面，沒有文字單位) 補上
    " KGS"；已經是文字 (已含單位) 就照抄，不要重複加。"""
    text = _vn_text(raw)
    if not text:
        return None
    if isinstance(raw, (int, float)) and not isinstance(raw, bool):
        return f"{text} KGS"
    return text


def _mm11_num_text(value) -> str:
    """費用列 RATE/QTY 數字 -> 去掉多餘小數尾數 0 的文字 ('1.0' -> '1')。"""
    num = _vn_num(value)
    return f"{num:g}" if num is not None else _vn_text(value)


def _mm11_doc(rows: List[list]):
    """逐列掃描一張 MM11 帳單，回傳 ({"header":{}, "items":[...]}, 發票號碼,
    TOTAL AMOUNT)。標籤/費用列的判斷邏輯見上方供應商說明。"""
    consignee = None
    expect_consignee = False
    pol = pod = shipper = vessel = None
    onboard_date = arrive_date = None
    bl_no = mbl_no = "N/A"
    pkgs = kgs = cbm = cntr_count = None
    container_parts: List[str] = []
    awaiting_cntr_no = False
    invoice_no = invoice_date = None
    in_items = False
    items: List[Dict] = []
    total = None

    for row in rows:
        a_raw = _vn_cell(row, 0)
        b_raw = _vn_cell(row, 1)
        d_raw = _vn_cell(row, 3)
        e_raw = _vn_cell(row, 4)
        f_raw = _vn_cell(row, 5)
        a_text = _vn_text(a_raw)
        b_text = _vn_text(b_raw)

        if awaiting_cntr_no:
            if not a_text and b_text:
                container_parts.append(b_text)
                continue
            awaiting_cntr_no = False

        if expect_consignee:
            expect_consignee = False
            if a_text:
                consignee = a_text
                continue

        a_label = _mm11_norm_label(a_raw)
        e_label = _mm11_norm_label(e_raw)

        if a_label == "SHIP TO":
            expect_consignee = True
            continue
        if a_label.startswith("POL / ETD"):
            pol, onboard_date = _mm11_port_date(b_raw)
            continue
        if a_label.startswith("POD / ETA"):
            pod, arrive_date = _mm11_port_date(b_raw)
            continue
        if a_label.startswith("SHIPPER"):
            shipper = b_text or None
            continue
        if a_label.startswith("HOUSE B/L NO"):
            bl_no = b_text or "N/A"
            continue
        if a_label.startswith("MASTER B/L"):
            mbl_no = b_text or "N/A"
            continue
        if a_label.startswith("VESSEL/VOY"):
            vessel = b_text or None
            continue
        if a_label.startswith("NO. OF PKGS"):
            pkgs = b_text or None
            continue
        if a_label.startswith("KGS / LBS") or a_label.startswith("KGS/LBS"):
            kgs = _mm11_kgs_text(b_raw)
            continue
        if a_label == "CBM":
            cbm = b_text or None
            continue
        if a_label.startswith("CNTR. COUNT") or a_label.startswith("CNTR COUNT"):
            cntr_count = b_text or None
            continue
        if a_label.startswith("CNTR. NO") or a_label.startswith("CNTR NO"):
            if b_text:
                container_parts = [b_text]
                awaiting_cntr_no = True
            continue
        if a_label == "DESCRIPTION OF CHARGES UNIT":
            in_items = True
            continue
        if e_label == "INVOICE DATE":
            invoice_date = _mm11_date(f_raw)
            continue
        if e_label == "INVOICE NO":
            invoice_no = _vn_text(f_raw) or None
            continue
        if e_label == "TOTAL AMOUNT":
            total = _vn_num(f_raw)
            in_items = False
            continue
        if in_items and a_text and _vn_num(f_raw) is not None:
            desc = f"{a_text}（{_mm11_num_text(d_raw)} × {_mm11_num_text(e_raw)}）"
            items.append({"description": desc, "amount": _vn_amount(f_raw), "vat": None})

    volume_parts = [p for p in (pkgs, kgs, cbm) if p]
    if cntr_count:
        volume_parts.append(f"CNTR. COUNT {cntr_count}")
    volume = " / ".join(volume_parts) if volume_parts else None
    container_no = " ".join(container_parts) if container_parts else "N/A"

    header = {
        "invoice_no": invoice_no,
        "invoice_date": invoice_date,
        "supplier": _MM11_SUPPLIER,
        "consignee": consignee,
        "order_no": "N/A",
        "arrive_date": arrive_date,
        "onboard_date": onboard_date,
        "bl_no": bl_no,
        "mbl_no": mbl_no,
        "port_of_loading": pol,
        "port_of_discharge": pod,
        "volume": volume,
        "vessel": vessel,
        "container_no": container_no,
        "shipper": shipper,
    }
    items = items or [{}]
    return {"header": {}, "items": [{**header, **it} for it in items]}, invoice_no, total


def sheet_parse_mm11(book) -> List[Dict]:
    return [_mm11_doc(rows)[0] for _, rows in book.sheets]


def sheet_totals_mm11(book) -> List[Dict]:
    totals = []
    for _, rows in book.sheets:
        _, invoice_no, total = _mm11_doc(rows)
        totals.append({"invoice_no": invoice_no, "total": total})
    return totals


register_supplier(
    "MM11", _MM11_SUPPLIER, detect_mm11, None,
    sheet_parse=sheet_parse_mm11, sheet_totals=sheet_totals_mm11,
)
