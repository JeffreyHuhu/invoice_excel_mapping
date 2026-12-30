# -*- coding: utf-8 -*-
"""
suppliers_indonesia_streamlit.py
=================================
印尼供應商 (ID01~ID38 等) 的 detect_xxx()/parse_xxx()，全部在這裡用
register_supplier() 註冊到 extract_utils_streamlit.SUPPLIER_REGISTRY。

新增印尼供應商的作法跟以前一樣：
  1. 仿照下面任一家供應商的寫法，寫一個
       def detect_xxx(text: str) -> bool: ...
     和一個
       def parse_xxx(text: str) -> dict: ...
     parse_xxx() 要回傳 {"header": {...14個抬頭欄位...},
                          "items": [{"description":.., "amount":..}, ...]}
  2. 檔案最後呼叫一次
       register_supplier("XXX_KEY", "顯示名稱", detect_xxx, parse_xxx)
  3. detect() 的判斷順序很重要：越有可能誤判的規則 (太寬鬆的關鍵字) 要放在
     register_supplier() 呼叫順序的後面，因為 detect_supplier() 是依序詢問、
     第一個回傳 True 的就採用。

越南供應商在 suppliers_vietnam_streamlit.py；共用小工具在
suppliers_common_streamlit.py。兩支檔案都由 suppliers_streamlit.py 統一
import 觸發註冊，其他程式 (app.py/verify_app.py/run_regression.py 等) 不用改。
"""

import calendar
import collections
import difflib
import functools
import math
import os
import re
import datetime
from typing import Dict, List, Optional, Tuple

from extract_utils_streamlit import (
    _ocr_page_text, _ocr_page_with_psm, _scanned_page_indexes, extract_pages_from_pdf,
    is_fcr_or_awb, limited_pages, register_supplier, set_supplier_number, SUPPLIER_REGISTRY, SheetBook,
)
from suppliers_common_streamlit import (
    INDO_MONTHS, _search, _fmt_volume, _volume_from_text,
    _format_date_en, _format_date_en_from_month_name,
    _MONTH_ABBR_EN, _MONTH_NAME_TO_NUM, _VOLUME_BOX_RE,
    _EN_MONTHS_ABBR, _is_dhl_vnpt, _dsv_parse_date,
    _vn_text, _vn_num, _vn_amount, _vn_cell, has_hutchison_logistics_header,
)

# ===========================================================================
# 供應商 1：DWIHARTA (海運帳單，Invoice + 費用明細表格)
# ===========================================================================
#
# 版面特徵：左右兩欄並排 (例如同一列左邊 "Order No. : IMPJK26070038"，
# 右邊緊接著 "Port Of Loading : SHANGHAI, CHINA")。pdfplumber 抽取文字時，
# 同一 y 座標高度的內容會被接成同一行字串，所以每個欄位都用「遇到下一個
# 已知欄位關鍵字、或連續兩個以上空白、或換行就停止擷取」的方式抓值，
# 避免把右欄內容一起抓進來。

def detect_dwiharta(text: str) -> bool:
    # DSV 帳單的附件 (Carrier 欄) 會印 DWIHARTA，但 DWIHARTA 先註冊，所以先排除 DSV 帳單
    # (使用者 2026-11-02 回報 DSV-EDC1294431)
    if detect_dsv(text):
        return False
    # DHL 快遞帳單的收件人/託運人可能是 DWIHARTA (2026-11-03 低等級 SRGR003150988)
    if _is_dhl_express_bill(text):
        return False
    return "DWIHARTA" in text.upper()


_DWIHARTA_LABEL_WORDS = [
    r"Invoice\s*No\.?", r"Invoice\s*Date", r"Shipment\s*Type", r"Page",
    r"Order\s*No\.?", r"Arrive\s*Date", r"On\s*[Bb]oard\s*Date",
    r"B/L\s*No\.?", r"MBL\s*No\.?", r"Shipper", r"Consignee",
    r"Port\s*Of\s*Loading", r"Port\s*Of\s*Discharge", r"Reference",
    r"Volume", r"Vessel", r"Container\s*No\.?", r"Payment\s*Term",
    r"Payment\s*can\s*be\s*Transfer\s*to", r"Bank\s*Information",
    r"I\s*N\s*V\s*O\s*I\s*C\s*E", r"Sub\s*Total", r"GRAND\s*TOTAL",
    r"V\s*A\s*T", r"E\.?\s*&\s*O\.?\s*E", r"Halaman", r"\bTO\b",
    # 國內報關 (Shipment Type : Customs) 帳單的欄位
    r"Domestic\s*Origin", r"Domestic\s*Dest", r"Doc\s*No\.?", r"Order\s*Date", r"Customer",
]
_DWIHARTA_NEXT = "(?:" + "|".join(_DWIHARTA_LABEL_WORDS) + ")"
_DWIHARTA_STOP = rf"(?=\s{{2,}}|\n|$|\s*{_DWIHARTA_NEXT}\b)"
# 冒號後面只能跳過「同一行」的空白 (空格/tab)，不能用 \s* (那樣連換行都會
# 跳過)：像 "Container No. :" 或 "Volume :" 這種欄位常常沒有值、緊接著就
# 換行進到下一個標籤，如果冒號後面的空白字元允許吃掉換行，(.+?) 就會被
# 硬牽去抓下一行「下一個欄位」的文字 (例如 "Container No. :\nConsignee :
# PT. POU YUEN INDONESIA" 會被誤抓成 "Consignee : PT. POU YUEN INDONESIA"
# 當作 container_no 的值)。改成只吃同一行空白後，遇到欄位是空的，
# (.+?) 在换行前找不到任何字元可比對，整個 pattern 就不會比對成功，
# _search() 正確回傳 None，之後由 expand_to_rows() 補成 "N/A"。
_DWIHARTA_COLON = r"\s*:[ \t]*"

_DWIHARTA_HEADER_PATTERNS: Dict[str, str] = {
    "invoice_no":         rf"Invoice\s*No\.?{_DWIHARTA_COLON}(.+?){_DWIHARTA_STOP}",
    "invoice_date":       rf"Invoice\s*Date{_DWIHARTA_COLON}(.+?){_DWIHARTA_STOP}",
    "order_no":           rf"Order\s*No\.?{_DWIHARTA_COLON}(.+?){_DWIHARTA_STOP}",
    "arrive_date":        rf"Arrive\s*Date{_DWIHARTA_COLON}(.+?){_DWIHARTA_STOP}",
    "onboard_date":       rf"On\s*[Bb]oard\s*Date{_DWIHARTA_COLON}(.+?){_DWIHARTA_STOP}",
    "bl_no":              rf"\bB/L\s*No\.?{_DWIHARTA_COLON}(.+?){_DWIHARTA_STOP}",
    "mbl_no":             rf"\bMBL\s*No\.?{_DWIHARTA_COLON}(.+?){_DWIHARTA_STOP}",
    "port_of_loading":    rf"Port\s*Of\s*Loading{_DWIHARTA_COLON}(.+?){_DWIHARTA_STOP}",
    "port_of_discharge":  rf"Port\s*Of\s*Discharge{_DWIHARTA_COLON}(.+?){_DWIHARTA_STOP}",
    "volume":             rf"Volume{_DWIHARTA_COLON}(.+?){_DWIHARTA_STOP}",
    "vessel":             rf"Vessel{_DWIHARTA_COLON}(.+?){_DWIHARTA_STOP}",
    "container_no":       rf"Container\s*No\.?{_DWIHARTA_COLON}(.+?){_DWIHARTA_STOP}",
    "consignee":          rf"\bTO{_DWIHARTA_COLON}(.+?){_DWIHARTA_STOP}",
}

_DWIHARTA_LINE_ITEM_PATTERN = re.compile(
    # 幣別有時沒印 (例如 INJK-2504-0454 最後兩筆)，設為選填
    r"^(?P<desc>.+?)\s+(?P<qty>\d+)\s+(?:(?P<curr>IDR|USD)\s+)?"
    r"(?P<rate>[\d,]+)\s+(?P<amount>[\d,]+)"
    r"(?:\s+(?P<vat>[\d,]+))?\s*$"
)
_DWIHARTA_EXCLUDE_KEYWORDS = ("Description", "Sub Total", "GRAND TOTAL", "V A T", "Payment Term",
                              "A/C", "Halaman")  # 銀行帳號列、分頁字樣不是費用


def _dwiharta_clean_volume(value: Optional[str]) -> Optional[str]:
    """Volume 欄位常見寫法 'FCL - 1x40HC'，'FCL -' 只是裝櫃方式前綴，
    實際要的是後面的櫃型/數量，這裡去掉前綴只留 '1x40HC'。
    """
    if not value:
        return value
    # 材積統一寫法 (見 _fmt_volume)："1x40HC" -> "1X40HC"
    return _volume_from_text(
        re.sub(r"^(FCL|LCL)\s*-\s*", "", value.strip(), flags=re.IGNORECASE).strip())


def _dwiharta_parse_indo_date(text: Optional[str]) -> Optional[str]:
    """把 '04 Agustus 2026' 轉成 'DD.MM.YYYY'，跟其他供應商日期格式統一，
    方便比對時不因為日期寫法不同而誤判不相符。抓不到就回傳原始字串。
    """
    if not text:
        return text
    m = re.match(r"(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})", text.strip())
    if not m:
        return text
    day, month_name, year = m.groups()
    month = INDO_MONTHS.get(month_name.lower())
    if not month:
        return text
    return _format_date_en(day, month, year)


def parse_dwiharta(text: str) -> Dict:
    header: Dict[str, Optional[str]] = {}
    for code, pattern in _DWIHARTA_HEADER_PATTERNS.items():
        value = _search(pattern, text)
        # 欄位空白時會抓到同一行的下一個欄位 (例如 "Arrive Date : Port Of
        # Discharge : JAKARTA")，值以已知標籤開頭就當作沒有值
        if value and re.match(rf"{_DWIHARTA_NEXT}\s*:", value):
            value = None
        header[code] = value

    header["volume"] = _dwiharta_clean_volume(header.get("volume"))
    for date_code in ("invoice_date", "arrive_date", "onboard_date"):
        header[date_code] = _dwiharta_parse_indo_date(header.get(date_code))

    # 供應商名稱：取自 "Payment can be Transfer to :" 之後的第一個非空白行；
    # 跨頁時中間會夾分頁字樣 "Halaman 1 dari 2" (例如 INJK-2508-0710)，跳過
    m = re.search(r"Payment can be Transfer to\s*:?\s*\n(?:\s*Halaman\b.*\n)*\s*(.+)", text)
    if m:
        supplier_line = m.group(1).strip()
        stop_m = re.search(_DWIHARTA_STOP, supplier_line)
        if stop_m:
            supplier_line = supplier_line[:stop_m.start()]
        header["supplier"] = supplier_line.strip()

    # 注意：原帳單 Shipper 空白 (擷取只剩 ";") 與 Vessel 佔位符號 (". / ." 等) 是原帳單問題，
    # 已登記在 validation_streamlit.py KNOWN_SOURCE_ISSUES，不要為了這個改擷取規則。
    # Shipper 欄位的值常常換行 (例如 "Shipper : SHANGHAI LIGHT INDUSTRY AND\n
    # TEXTILE GROUP IMP. & EXP. CO.,LTD.; Container No. : ...")，不能用一般
    # 欄位的 _DWIHARTA_STOP (遇到換行就停) 處理，這裡改用允許跨行的寫法，
    # 抓到 "Container No." 前的所有文字，再把裡面的換行/多重空白收斂成
    # 一個空白，還原成一行完整的出貨方名稱。
    _shipper_m = re.search(r"Shipper\s*:\s*([\s\S]+?)\s*Container\s*No\.?\s*:", text)
    if _shipper_m:
        shipper = _shipper_m.group(1)
        # 國內報關帳單：Shipper 下一行是 "Doc No. : Consignee : ..." 等其他
        # 欄位 (Container No. 在更下面)，遇到這些標籤就停
        shipper = re.split(r"\n\s*(?:Doc\s*No\.?|Consignee|Domestic\s*(?:Origin|Dest))\s*:",
                           shipper)[0]
        header["shipper"] = re.sub(r"\s+", " ", shipper).strip()

    # 國內報關 (Shipment Type : Customs) 帳單 (使用者提示)：啟運港 = Domestic
    # Origin、目的港 = Domestic Dest；沒有 B/L，B/L NO. 與 MBL NO. 用 Order No.
    if not header.get("port_of_loading"):
        header["port_of_loading"] = _search(
            rf"Domestic\s*Origin{_DWIHARTA_COLON}(.+?){_DWIHARTA_STOP}", text)
    if not header.get("port_of_discharge"):
        header["port_of_discharge"] = _search(
            rf"Domestic\s*Dest{_DWIHARTA_COLON}(.+?){_DWIHARTA_STOP}", text)
    if not header.get("bl_no") and not header.get("mbl_no") and header.get("order_no"):
        header["bl_no"] = header["mbl_no"] = header["order_no"]

    items: List[Dict] = []
    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line or any(kw in line for kw in _DWIHARTA_EXCLUDE_KEYWORDS):
            continue
        m = _DWIHARTA_LINE_ITEM_PATTERN.match(line)
        if not m:
            continue
        amount_str = m.group("amount").replace(",", "")
        vat_str = m.group("vat")
        vat_val = None
        if vat_str:
            vat_str = vat_str.replace(",", "")
            vat_val = int(vat_str) if vat_str.isdigit() else None
        items.append({
            "description": m.group("desc").strip(),
            "amount": int(amount_str) if amount_str.isdigit() else None,
            "vat": vat_val,
        })

    return {"header": header, "items": items}


# ===========================================================================
# 供應商 2：KUEHNE NAGEL (Faktur Pajak 稅務發票 + KN Sales Invoice 混合檔)
# ===========================================================================
#
# 這家供應商的 PDF 跟 DWIHARTA 完全不同版型：
#   - 第1頁是印尼稅務局格式的「Faktur Pajak」(稅務發票)，供應商名稱、
#     費用名稱(Description)、金額(Amount) 是從這一頁抓的。
#   - 第2頁起是 Kuehne Nagel 自己的「KN Sales Invoice」，抬頭欄位
#     (Invoice No/Date、日期、港口、船名、追蹤號碼...) 是從這幾頁抓的，
#     版面同樣左右兩欄並排，沿用跟 DWIHARTA 一樣的「遇到下一個已知欄位
#     就停止」策略，只是欄位關鍵字換成 Kuehne Nagel 帳單上的英文標籤。
#   - 這種帳單沒有海運提單，改用「KN TRACKING NO.」頂替 B/L NO. 欄位；
#     MBL NO. 本來就沒有對應資訊，缺漏後續會自動補 N/A。
#   - 帳單辨識以 KN 帳單 (右上/右下角有 Kuehne Nagel 字樣) 為準，稅務發票
#     不一定每份都有；幣別依各國帳單而定，不寫死 IDR。

def detect_kuehne_nagel(text: str) -> bool:
    upper = text.upper()
    # 越南 KN (VN10，越南文電子發票/附件清單) 另有規則 KN_VN
    if "KUEHNE + NAGEL" in upper and ("HÓA ĐƠN" in upper or "HOÁ ĐƠN" in upper or "VIỆT NAM" in upper):
        return False
    # 緬甸 KN (MM06，INVOICE NO. 開頭 RGN、幣別 MMK) 另有規則 MM06，在
    # suppliers_myanmar_streamlit.py；MM06 帳單的 IMPORT OFFICE/NOTIFY 欄位
    # 本來就印著 "KUEHNE + NAGEL S. A." 字樣，"KUEHNE"/"NAGEL" 兩個字都會
    # 命中這裡，所以要先排除，不要讓這支先註冊的通用 KN 規則吃到緬甸帳單
    # (這支規則沒有處理 MM06 版面插在費用列中間的浮水印字母) (2026-12-18)。
    if re.search(r"\bRGN\d+\b", upper) and "MMK" in upper:
        return False
    # Forwarder's Certificate Receipt (FCR)、Air Waybill (HAWB) 這兩種獨立文件
    # 不是帳單，只是同一批出貨文件裡夾帶的其他單據，但內容一樣印著
    # KUEHNE/NAGEL 字樣 (使用者 2026-12-25 抽查緬甸 KN 資料夾：上千份 FCR、
    # 少數 HAWB 被誤判成這家供應商的「低」等級帳單，裡面完全沒有
    # SALES INVOICE 可擷取)。判斷邏輯跟本機批次轉檔 (local_quality.py) 的
    # 獨立 FCR/HAWB 分類共用同一支 is_fcr_or_awb()，不要分開各寫一份。
    if is_fcr_or_awb(text):
        return False
    # DSV 印尼帳單的附件 (例如 "Nama : KUEHNE NAGEL INDONESIA") 會印 KUEHNE NAGEL，
    # 但 KN 先註冊，所以這裡要先排除 DSV 帳單 (使用者 2026-11-02 回報)
    if detect_dsv(text):
        return False
    # DHL 快遞帳單的附件/託運人可能印 KUEHNE NAGEL (2026-11-03 低等級 SRGR002928462)
    if _is_dhl_express_bill(text):
        return False
    # 緬甸 MM10 Hutchison 帳單 (suppliers_myanmar_streamlit.py) 常夾帶多頁
    # 附件，其中可能有其他承運人實際印著 KUEHNE/NAGEL 字樣的文件，把整份
    # Hutchison 帳單誤判成這裡 (使用者 2026-12-29 抽查發現)。用信頭 logo
    # 字樣排除 (has_hutchison_logistics_header()，向量版文字，比掃描本文
    # 穩定；仍要同時比對到 "LOGISTICS"，Hutchison Ports 集團其他子公司
    # (例如貨櫃場 Myanmar International Terminals Thilawa Limited) 的單據
    # 也印同一個 logo 但不印 LOGISTICS，不應該被這裡排除；logo 本身也可能被
    # OCR 誤讀單一字元，所以用寬鬆 regex 而非純字串比對，見該函式說明)。
    if has_hutchison_logistics_header(upper):
        return False
    return "KUEHNE" in upper and "NAGEL" in upper


def kn_invoice_page(page: str) -> bool:
    """KN 帳單頁 = Sales Invoice (有 "SALES INVOICE" 與 "INVOICE NO.")。同一份
    PDF 常夾帶空運提單 (Air Waybill)、承運條款、代墊廠商發票等附件，上面也
    印了 Kuehne Nagel，但不是帳單 (使用者規定只擷取帳單頁)。"""
    upper = page.upper()
    return "SALES INVOICE" in upper and "INVOICE NO." in upper


# 空運 Sales Invoice (使用者 2026-10 樣本 JKT1402378、JKT1406381)：
#   "AWB NO(S) : 1066557183 / 910-18077076 FLIGHT NO(S) : WY/850; WY/117"
#   "ORIGIN AIRPORT : JAKARTA DEST. AIRPORT : NEW YORK, NY"
#   "FLIGHT DATE : 06.07.2025 ARRIVAL DATE : 07.07.2025"
#   貨物行 "236 ADIZERO ... 1,823.00 27.136 4523.00" (毛重、材積 CBM、計費重)
#   費用 "OUTLAYS GARUDA 14,503,404 Z" (代墊費，名稱只寫 OUTLAYS，使用者規定)


def _kn_parse_air(text: str, header: Dict) -> List[Dict]:
    """空運帳單：覆寫運輸相關抬頭欄位，回傳費用明細。"""
    charge_line = re.compile(
        rf"^(?P<desc>[A-Z][^\n]*?)\s+(?P<amount>{_KN_AMOUNT})\s+[A-Z0-9]\s*$", re.MULTILINE)
    awb = re.search(r"AWB NO\(S\)\s*:\s*(\S+)\s*/\s*(\S+)", text)
    if awb:
        header["bl_no"], header["mbl_no"] = awb.group(1), awb.group(2)
    header["vessel"] = _search(r"FLIGHT NO\(S\)\s*:\s*(.+?)\s*$", text)
    header["port_of_loading"] = _search(r"ORIGIN AIRPORT\s*:\s*(.+?)\s+DEST\.\s*AIRPORT", text)
    header["port_of_discharge"] = _search(r"DEST\.\s*AIRPORT\s*:\s*(.+?)\s*$", text)
    for code, label in (("onboard_date", "FLIGHT DATE"), ("arrive_date", "ARRIVAL DATE")):
        m = re.search(rf"{label}\s*:\s*(\d{{1,2}})\.(\d{{1,2}})\.(\d{{4}})", text)
        header[code] = _format_date_en(*m.groups()) if m else None
    cargo = re.search(r"VOLUME / CBM[^\n]*\n[^\n]*?([\d,]+\.\d+)\s+([\d.]+)\s+([\d.]+)\s*$",
                      text, re.MULTILINE)
    # 空運有印 CBM，材積寫 CBM (統一寫法見 _fmt_volume)
    header["volume"] = _fmt_volume(cbm=cargo.group(2), kg=cargo.group(1).replace(",", "")) if cargo else None
    header["container_no"] = None
    items = []
    for m in charge_line.finditer(text):
        desc = m.group("desc").strip()
        if desc.upper().startswith(("VAT TOTAL", "SUBTOTAL", "TOTAL")):
            continue
        if desc.upper().startswith("OUTLAYS"):
            desc = "OUTLAYS"   # 代墊廠商名稱不寫 (使用者規定)
        items.append({"description": desc,
                      "amount": _kn_clean_amount_comma_thousands(m.group("amount"))})
    return items


_KN_LABEL_WORDS = [
    r"INVOICE TO", r"SALES INVOICE", r"KN TRACKING NO\.?", r"KN ACCOUNTING NO\.?",
    r"ACCOUNT NO\.?", r"INVOICE NO\.?\s*/\s*DATE", r"DUE DATE", r"CONSIGNEE", r"SHIPPER",
    r"NOTIFY", r"FIRST VESSEL NA", r"VESSEL NAME", r"FIRST VOYAGE NU", r"VOYAGE",
    r"PL\.\s*OF RECEIPT", r"MOVEMENT TYPE", r"P\.\s*OF LOADING", r"ETD/ATD",
    r"P\.\s*OF DISCHARGE", r"ETA/ATA", r"PL\.\s*OF DELIVERY", r"DANGEROUS GOODS",
    r"TERMS OF TRADE", r"INSURAN\.\s*STATUS", r"MARKS\s*&\s*NOS", r"CHARGE",
    r"GTN SHIPPING ORDER NUMBER", r"COMMERCIAL INVOICE NUMBER", r"ESI TOKEN",
]
_KN_NEXT = "(?:" + "|".join(_KN_LABEL_WORDS) + ")"
_KN_STOP = rf"(?=\s{{2,}}|\n|$|\s*{_KN_NEXT}\b)"

# 另一種版面 (2026-10-30 使用者抽查 JKT1365247)：兩個標籤在一行、值在下一行，
#   "P. OF LOADING ETD/ATD"
#   ": JAKARTA : 07.01.2025"
# 先合併成一般版面 "P. OF LOADING : JAKARTA ETD/ATD : 07.01.2025"，後面的規則不用改
_KN_LABEL_PAIRS = [
    (r"FIRST VESSEL(?: NA)?", r"FIRST VOYAGE(?: NU)?"), (r"VESSEL NAME", r"VOYAGE"),
    (r"PL\. OF RECEIPT", r"MOVEMENT TYPE"), (r"P\. OF LOADING", r"ETD/ATD"),
    (r"P\. OF DISCHARGE", r"ETA/ATA"), (r"PL\. OF DELIVERY", r"DANGEROUS GOODS"),
    (r"TERMS OF TRADE", r"INSURAN\. STATUS"),
]
_KN_SPLIT_LABEL_RE = re.compile(
    r"(?m)^(?P<a>" + "|".join(a for a, _ in _KN_LABEL_PAIRS) + r")\s+"
    r"(?P<b>" + "|".join(b for _, b in _KN_LABEL_PAIRS) + r")[ \t]*\n"
    r":[ \t]*(?P<v1>[^\n:]*?)[ \t]*:[ \t]*(?P<v2>[^\n]*)$")


def _kn_join_split_labels(text: str) -> str:
    return _KN_SPLIT_LABEL_RE.sub(
        lambda m: f"{m['a']} : {m['v1']}  {m['b']} : {m['v2']}", text)


def _kn_clean_amount(text: Optional[str]) -> Optional[int]:
    """印尼式數字 '1.521.098,00' (句點=千分位、逗號=小數) -> 1521098。"""
    if not text:
        return None
    text = text.strip().replace(".", "")
    text = text.split(",")[0]
    return int(text) if text.isdigit() else None


def _kn_clean_port(value: Optional[str]) -> Optional[str]:
    """'LOS ANGELES, CA' -> 'LOS ANGELES'：只取城市名，逗號後的州/國碼截掉。"""
    if not value:
        return value
    return value.split(",")[0].strip()


def _kn_clean_tracking_no(value: Optional[str]) -> Optional[str]:
    """'1076 510 528' -> '1076510528'：把數字群組間的空白去掉。"""
    if not value:
        return value
    return re.sub(r"\s+", "", value.strip())


# 費用明細行 (在 KN Sales Invoice 的 "CHARGE" 區塊裡)，有兩種格式：
#   1. 有外幣金額的："THC - ORIGIN 385.00 USD 7,173,967 7"
#      格式：費用名稱 ... 外幣金額 USD 印尼幣金額 VAT代碼
#   2. 只有印尼幣的（沒有外幣換算）："SECURITY FILING 700,000 7"
#      格式：費用名稱 ... 印尼幣金額 VAT代碼
# 這是「使用者真正要的 Description」，跟 Faktur Pajak (稅務發票) 上寫的
# 那種概括性文字 (例如 "Domestic transport & ancillary services") 是兩回事：
# 稅務發票的文字只是報稅用的統稱，帳單上實際列出的每筆費用名稱才是查核
# 要比對的欄位。這裡用「結尾是 (可選的外幣金額+USD) + 印尼幣金額 + VAT
# 代碼」的格式辨識這種行，一張帳單若有多筆費用，會抓到多筆、各自展開成
# 一列 (呼應 DWIHARTA「一筆費用一列」的設計)。VAT 代碼固定是單獨一個數字
# (目前觀察到的樣本都是 "7")，不是金額的一部分——限定成單一位數字，避免
# 誤吃到後面緊接著的其他數字 (例如貨櫃追蹤號碼 "1076 285 746" 被誤判成
# 金額+VAT代碼)。金額部分也要求「英式千分位逗號」格式 (例如 "700,000")，
# 不接受沒有逗號分隔的連續數字，這樣才不會誤抓到 PO 單號、提單號這類沒
# 有千分位逗號、純數字黏在旁邊字母後面的雜訊行 (pdfplumber 有時會把側邊
# 直排文字的單個字母併進旁邊的數字行)。
#
# 幣別不寫死 IDR：KN 各國帳單的本地幣別不同 (印尼 IDR、其他國家可能是
# USD/EUR...)，本地幣金額也可能帶兩位小數 (例如 "1,234.56")，所以金額
# 接受「英式千分位逗號 (可帶兩位小數)」或「三位數以內 + 兩位小數」兩種，
# 仍然不接受沒有逗號/小數點的純數字 (理由同上，避免誤抓單號雜訊)。
_KN_AMOUNT = r"\d{1,3}(?:,\d{3})+(?:\.\d{2})?|\d{1,3}\.\d{2}"
_KN_CHARGE_LINE_PATTERN = re.compile(
    r"^(?P<desc>[A-Z][A-Za-z0-9 /\-\.,()&]+?)\s+"
    r"(?:[\d,]+\.\d{2}\s*[A-Z]{3}\s+)?"
    # 行尾是 VAT 代碼：數字，或 "Z" (N/A OUT OF SCOPE OF VAT，使用者 2026-10 樣本 JKT1394609)，
    # 或 "E" (0 % ZERO RATED EXPORT OF SERVICE，2026-10-30 JKT1418536 DEMURRAGE AND DETENTION)、
    # "O" (JKT1425521)。只收已知代碼 (貨物說明 "PRS 1,072 C" 不是費用)，而且要在同一行
    # (不可跨行：「GW 51.63」下一行的「G」不是代碼)
    rf"(?P<amount>{_KN_AMOUNT})[ \t]+(?:\d|[ZEO])[ \t]*$",
    re.MULTILINE,
)
# 不含稅的帳單 VAT 合計是 "0"，合計行剛好也像費用行，要排除
_KN_TOTAL_LINE_DESC = re.compile(r"^(?:SUBTOTAL|INVOICE\s+(?:VAT\s+)?TOTAL)\b")
# 重量行也像費用行 (例如 "GW 259.58 O"，行尾 "O" 被當成 VAT 代碼)，不是費用，要排除。
# 2026-11 樣本 JKT1519910、JKT1522151 因此多出一筆假費用，導致金額稽核 ERROR。
_KN_WEIGHT_LINE_DESC = re.compile(r"^(?:TTL\s+)?(?:GW|NW|GROSS|NET)\b")


def _kn_clean_amount_comma_thousands(text: Optional[str]):
    """英式數字 '1,521,098' / '1,234.56' (逗號=千分位、句點=小數) -> 數字。
    小數部分是 0 時回傳 int (例如 1521098)，否則回傳 float。

    注意：這跟 _kn_clean_amount() 是不同的格式！_kn_clean_amount() 是給
    Faktur Pajak (稅務發票) 上的印尼式數字用的 ('1.521.098,00'，句點千分位
    、逗號小數)；Sales Invoice 費用明細行上的金額則是英式數字 (逗號千分位)。
    兩種格式的千分位/小數符號剛好相反，混用會把 '1,521,098' 誤判成 '1'
    (把第一個逗號當成小數點切斷)，所以分開兩個函式，不要共用。
    """
    if not text:
        return None
    text = text.strip().replace(",", "")
    if not re.fullmatch(r"\d+(?:\.\d+)?", text):
        return None
    value = float(text)
    return int(value) if value.is_integer() else value


# SUBTOTAL / 含稅總額行，幣別代碼用任意三個大寫字母 (不寫死 IDR)：
#   "SUBTOTAL IDR 12,244,622 1,346,908"   (未稅合計 + VAT 合計)
#   "INVOICE TOTAL IDR 13,591,530"         (含稅總額；有些國家寫 AMOUNT DUE)
# 幣別前面可能多一個字母 ("SUBTOTAL N IDR 19,099,286 2,100,921"，2026-10-30 JKT1370073)
_KN_SUBTOTAL_PATTERN = r"SUBTOTAL\s+(?:[A-Z]\s+)?[A-Z]{3}\s+([\d,.]+)\s+([\d,.]+)"
_KN_GRAND_TOTAL_PATTERN = r"(?:INVOICE\s+TOTAL|AMOUNT\s+DUE|TOTAL\s+DUE)\s+[A-Z]{3}\s+([\d,.]+)"


# SUPPLIER：以 KN 帳單「右下角」的公司名稱為準 (稅務發票不是每份 PDF 都有)。
# 頁尾第一行長這樣，最右邊 (行尾) 那個就是右下角欄位：
#   "PT. Kuehne Nagel Indonesia Tel:+62 ... The Energy Building, 5&6 fl. SCBD PT. Kuehne Nagel Indonesia"
# 輸出統一成大寫、去掉開頭的 "PT." 公司型態字樣 -> "KUEHNE NAGEL INDONESIA"。
_KN_FOOTER_NAME = re.compile(
    r"(?:\bPT\.?\s+)?\b(Kuehne\s*\+?\s*Nagel\b[A-Za-z .&()]*?)\s*$",
    re.IGNORECASE | re.MULTILINE,
)


def _kn_extract_supplier(text: str) -> Optional[str]:
    # 優先找頁尾那行 (同一行有 Tel:/Fax:)，找不到才退回任何一行行尾的 KN 公司名稱
    candidates = [
        m for m in _KN_FOOTER_NAME.finditer(text)
        if re.search(r"\b(?:Tel|Fax)\s*:", text[text.rfind("\n", 0, m.start()) + 1:m.end()])
    ] or list(_KN_FOOTER_NAME.finditer(text))
    if not candidates:
        return None
    return re.sub(r"\s+", " ", candidates[0].group(1)).strip(" .,").upper()


# 貨櫃明細 (MARKS & NOS 區塊)：「SEAL NO.」那一行的上一行就是櫃號那一行，
# 同一行接著寫數量與櫃型，例如：
#   "FSCU5030780 1 40' GE CONTAINER SAID TO CONTAIN: 4222.68 49.423"
#   "SEAL NO. 412 CARTON(S)"
# 一個櫃號對應一個櫃型，櫃號填 Container no.，櫃型彙總成 Volume。
_KN_CONTAINER_LINE = re.compile(
    r"^([A-Z]{4}\d{7})\s+(\d+)\s+(\d{2})'\s*([A-Z]{2})\b[^\n]*\n\s*SEAL NO\.",
    re.MULTILINE,
)


def _kn_extract_containers(text: str) -> List[tuple]:
    """回傳 [(櫃號, 數量, 呎數, 櫃型), ...]，依文件順序、去除重複
    (整份內容常被重複印兩次)。"""
    seen = {}
    for m in _KN_CONTAINER_LINE.finditer(text):
        seen.setdefault(m.group(1), (m.group(1), int(m.group(2)), m.group(3), m.group(4)))
    return list(seen.values())


def _kn_container_type(kind: str) -> str:
    """KN 櫃型代碼轉成跨供應商寫法 (完整代碼)：一般用途櫃 GE 寫成 GP (跟 YUSEN 一致)，
    其他照寫，例如 HC -> HC。(2026-11-02 使用者決定)"""
    kind = kind.upper()
    # HCFOR40 (QTY TYPE 印 "40HCFOR40"，2026-11-02 使用者規定視為 40G)：照 GE 處理寫成 GP
    if kind in ("GE", "HCFOR40"):
        return "GP"
    return kind


def _kn_container_volume(containers: List[tuple]) -> Optional[str]:
    """整櫃 (FCL) 的櫃量：同樣櫃型合併數量，例如 40' GE + 40' HC + 20' GE -> "1X40GP, 1X40HC, 1X20GP"。"""
    # 材積統一寫法 (見 _fmt_volume)：多種櫃型用 ", " 隔開
    return _fmt_volume(containers=[(qty, f"{size}{_kn_container_type(kind)}") for _, qty, size, kind in containers])


def _kn_extract_po_numbers(text: str) -> Optional[str]:
    """DESCRIPTION OF GOODS 裡的 "PO NO." 清單：PO NO. 下面逐行都是 PO 號碼，
    遇到第一行不是純號碼的 (例如 "INV NO."、"INV."、"HS CODE") 就停止。
    這段常夾著直排水印的單一字母 (C/L/A/T...)，比對前先把它們去掉。"""
    # 也有寫成 "PO NO#" 的 (JKT1365247、JKT1370073)
    m = re.search(r"PO NO[.#][^\n]*\n(.*)", text, re.DOTALL)
    if not m:
        return None
    numbers: List[str] = []
    for line in m.group(1).split("\n"):
        line = re.sub(r"\b[A-Z]\b", "", line).strip()
        if not line:
            continue
        if not re.fullmatch(r"\d{6,}(?:\s+\d{6,})*", line):
            break
        numbers.extend(line.split())
    return ",".join(dict.fromkeys(numbers)) or None


def _kn_extract_charge_items(text: str) -> List[Dict]:
    """從 Sales Invoice 的費用明細行抓出每一筆 {description, amount}。
    抓不到任何一行時回傳空 list，呼叫端會用 Faktur Pajak 的概括描述當備援，
    確保至少有一筆資料而不是整張都是 N/A。
    """
    items = []
    for m in _KN_CHARGE_LINE_PATTERN.finditer(text):
        if _KN_TOTAL_LINE_DESC.match(m.group("desc")) or _KN_WEIGHT_LINE_DESC.match(m.group("desc")):
            continue
        amount = _kn_clean_amount_comma_thousands(m.group("amount"))
        items.append({"description": m.group("desc").strip(), "amount": amount})
    return items


# "CONSIGNEE SHIPPER" 這個區塊是左右兩欄並排、但 pdfplumber 抓文字時會把
# 同一行的兩欄黏成一行 (中間只隔一個空白，不是兩個以上，沒辦法用「兩個
# 空白就切開」那招拆開)，例如：
#   "ASICS JAPAN CORPORATION THE LOOK (MACAO COMMERCIAL OFFSHORE"
#   "7-2 MARUNOUCHI 2-CHOME, COMPANY LIMITED O/B PT. POUCHEN"
# 這裡用一個技巧還原：帳單下面緊接著的 "NOTIFY" 區塊，常常跟 CONSIGNEE
# 欄位是同一個收件人、逐行文字完全一樣 (地址寫兩次)，所以只要「NOTIFY
# 每一行」剛好是「CONSIGNEE/SHIPPER 對應那一行」的開頭前綴，就能把前綴
# 去掉、剩下的部分就是 SHIPPER 欄位那一行的文字；把每一行的 SHIPPER 片段
# 接起來，再依照使用者的規則，取到「LIMITED」或「LTD」等公司型態字樣為
# 止 (使用者確認：Shipper 公司全名只到這個字樣，後面接的是地址/備註，不
# 算在內)。如果 NOTIFY 跟 CONSIGNEE 不是同一個收件人 (兩個區塊行數不同，
# 或對不起來)，就代表這招用不上，回傳 None，呼叫端會改用其他方式 (沿用
# 已經可靠抓到的 consignee 值)。
_KN_LIMITED_WORD = re.compile(r"\bL(?:IMITED|TD\.?)\b", re.IGNORECASE)


def _kn_extract_shipper_via_notify(text: str) -> Optional[str]:
    block_m = re.search(r"CONSIGNEE SHIPPER\n((?:.+\n)+?)(?=NOTIFY\b)", text)
    notify_m = re.search(r"NOTIFY\n((?:.+\n)+?)(?=FIRST VESSEL|Gov doc#)", text)
    if not block_m or not notify_m:
        return None
    merged_lines = [ln for ln in block_m.group(1).split("\n") if ln.strip()]
    notify_lines = [ln for ln in notify_m.group(1).split("\n") if ln.strip()]
    if len(merged_lines) != len(notify_lines) or not merged_lines:
        return None

    fragments = []
    for merged, notify_line in zip(merged_lines, notify_lines):
        if not merged.startswith(notify_line):
            return None
        fragments.append(merged[len(notify_line):].strip())

    shipper_text = " ".join(f for f in fragments if f)
    limit_m = _KN_LIMITED_WORD.search(shipper_text)
    if not limit_m:
        return None
    return re.sub(r"\s+", " ", shipper_text[: limit_m.end()]).strip()


def parse_kuehne_nagel(text: str) -> Dict:
    text = _kn_join_split_labels(text)
    header: Dict[str, Optional[str]] = {}

    # SUPPLIER 以 KN 帳單右下角為準；只有右下角抓不到時才退回稅務發票的賣方名稱
    header["supplier"] = (
        _kn_extract_supplier(text)
        or _search(r"Pengusaha Kena Pajak:\s*\n\s*Nama\s*:\s*(.+)", text)
    )

    # 退款單 (CREDIT NOTE) 的收件人標籤是 "CREDIT TO"，不是 "INVOICE TO" (2026-02-05 JKT9112075)
    header["consignee"] = (
        _search(rf"INVOICE TO\s*\n\s*(.+?){_KN_STOP}", text)
        or _search(rf"CREDIT TO\s*\n\s*(.+?){_KN_STOP}", text)
    )
    # Sales Invoice 頁的 "CONSIGNEE SHIPPER" 這個區塊裡，SHIPPER 欄位有時
    # 跟上面的 INVOICE TO (header["consignee"]) 是同一家公司 (觀察到的部分
    # 樣本都是 PT. POU YUEN INDONESIA，這裡的 CONSIGNEE 欄位其實是另一個
    # 不同欄位，貨物真正收件地，不是我們的 consignee 標準欄位)，但不是每
    # 張都這樣 (例如這家貨主跟收件人是不同公司時)，所以優先用
    # _kn_extract_shipper_via_notify() 真正解析這個左右並排的欄位；解析不
    # 出來時才退回沿用 consignee 值。
    header["shipper"] = _kn_extract_shipper_via_notify(text) or header["consignee"]

    m = re.search(r"INVOICE NO\.\s*/\s*DATE\s+(\S+)\s+(\d{1,2})\.(\d{1,2})\.(\d{4})", text)
    if m:
        header["invoice_no"] = m.group(1)
        header["invoice_date"] = _format_date_en(m.group(2), m.group(3), m.group(4))

    header["bl_no"] = _kn_clean_tracking_no(_search(rf"KN TRACKING NO\.\s*(.+?){_KN_STOP}", text))
    # 注意：Order No. 欄位對應的是「COMMERCIAL INVOICE NUMBER」(例如
    # RYH0810074280)，不是緊接在旁邊的「GTN SHIPPING ORDER NUMBER」
    # (例如 VB26072003093319) —— 這兩個編號在版面上前後相鄰、很容易搞混，
    # 但使用者核對過的正確答案是以 COMMERCIAL INVOICE NUMBER 為準。
    # 沒有 COMMERCIAL INVOICE NUMBER 的帳單，改用 DESCRIPTION OF GOODS 裡的
    # "PO NO." 清單 (多個 PO 用 "," 串接，不加空白)。
    header["order_no"] = (
        _search(rf"COMMERCIAL INVOICE NUMBER\s*\n\s*(.+?){_KN_STOP}", text)
        or _kn_extract_po_numbers(text)
    )
    # 使用者 2026-10-30：寫「AS PER ATTACHED」但 PDF 裡沒有附件號碼 (CAK1107369 等) -> N/A
    if header["order_no"] and not re.search(r"\d", header["order_no"]):
        header["order_no"] = _kn_extract_po_numbers(text)
    # Vessel 欄位使用者確認要「船名+航次」(例如 "VANCOUVER 058N")，不是只
    # 取船名；VESSEL NAME/VOYAGE 兩個欄位左右並排在同一行 ("VESSEL NAME :
    # VANCOUVER VOYAGE : 058N")，這裡兩個都抓出來、中間用一個空白接起來。
    _kn_vessel_m = re.search(r"VESSEL NAME\s*:\s*(.+?)\s+VOYAGE\s*:\s*(.+?)(?=\n|$)", text)
    if _kn_vessel_m:
        header["vessel"] = f"{_kn_vessel_m.group(1).strip()} {_kn_vessel_m.group(2).strip()}"
    else:
        header["vessel"] = _search(rf"VESSEL NAME\s*:\s*(.+?){_KN_STOP}", text)
    header["port_of_loading"] = _kn_clean_port(_search(rf"P\.\s*OF LOADING\s*:\s*(.+?){_KN_STOP}", text))
    header["port_of_discharge"] = _kn_clean_port(_search(rf"P\.\s*OF DISCHARGE\s*:\s*(.+?){_KN_STOP}", text))
    # ⚠️ 原帳單 ETD/ATD、ETA/ATA 可能本來就是空白 (2026-11 JKT1485198 等 6 份)，
    # validation_streamlit.py 的 KNOWN_SOURCE_ISSUES 已登記為 INFO。請勿改擷取規則。
    _kn_etd_m = re.search(r"ETD/ATD\s*:\s*(\d{1,2})\.(\d{1,2})\.(\d{4})", text)
    header["onboard_date"] = (
        _format_date_en(*_kn_etd_m.groups()) if _kn_etd_m else None
    )
    _kn_eta_m = re.search(r"ETA/ATA\s*:\s*(\d{1,2})\.(\d{1,2})\.(\d{4})", text)
    header["arrive_date"] = (
        _format_date_en(*_kn_eta_m.groups()) if _kn_eta_m else None
    )

    # Volume / Container no.：
    #   - 整櫃 (FCL)：MARKS & NOS 區塊每個「SEAL NO.」上一行是櫃號+櫃型，
    #     櫃號串成 Container no.，櫃型彙總成櫃量 (例如 "1X40G+1X40H+1X20G")
    #     填 Volume，整張帳單每一列都一樣。
    #   - 散貨 (LCL)：沒有櫃號，Volume 填 "AS PER ATTACHED 重量 材積" 的材積數字。
    # 2026-11-02 使用者規定 (Volume 來源看 MOVEMENT TYPE)：
    #   - MOVEMENT TYPE 有 CFS 字樣 -> 抓 VOL (散貨，下面 else 分支)
    #   - 其他 (例如 CY/CY) 且沒有櫃號 -> 抓 QTY TYPE，"1 40' HC" 寫成 "1X40HC"
    #     (完整櫃型，跨供應商一致；GE 寫成 GP：2026-11-02 使用者決定)
    containers = _kn_extract_containers(text)
    movement = (_search(r"MOVEMENT TYPE\s*:\s*(\S+)", text) or "").upper()
    qty_types = [(int(q), f"{s}{_kn_container_type(k)}") for q, s, k in
                 re.findall(r"(\d+)\s+(\d{2})'?\s*([A-Z]{2}(?:FOR\d{2})?)\s+CONTAINER", text)]
    if "CFS" not in movement and containers:
        header["container_no"] = ", ".join(c[0] for c in containers)
        header["volume"] = _kn_container_volume(containers)
    elif "CFS" not in movement and qty_types:
        header["container_no"] = None
        header["volume"] = _fmt_volume(containers=qty_types)
    else:
        header["container_no"] = None
        m2 = re.search(r"AS PER ATTACHED\s+([\d,\.]+)\s+([\d,\.]+)", text)
        # 散貨：CBM (統一寫法見 _fmt_volume)。"AS PER ATTACHED" 後面沒有數字時 (2026-01 JKT1458864)，
        # 改抓費用行 "5.762 CBM X 24.67 USD" 的材積 (VOL 欄，使用者提示：CFS 抓 VOL)
        cbm_val = m2.group(2).replace(",", "") if m2 else None
        # 還沒有數字時，改抓貨物行 "73 CARTON(S) 692.15 6.244" 的最後一欄 (VOL)，再退回費用行 "5.762 CBM X"
        cbm_val = cbm_val or _search(r"CARTON\(S\)[^\n]*?\s[\d,]+\.\d+\s+([\d.]+)[ \t]*$", text) \
            or _search(r"([\d.]+)\s+CBM\s+X\b", text)
        header["volume"] = _fmt_volume(cbm=cbm_val) if cbm_val else None

    # 這種帳單沒有主提單，留空給 expand_to_rows() 補 N/A
    header["mbl_no"] = None

    if "AWB NO(S)" in text.upper():
        items = _kn_parse_air(text, header)
    else:
        items = _kn_extract_charge_items(text)
    # 這家供應商的 PDF 常常把同一張 Sales Invoice「整份內容」重複印兩次
    # (ORIGINAL 跟 DIGITAL COPY 各一份，直排在頁面兩側當水印文字，肉眼看
    # 不出來，但 pdfplumber 把兩份內容前後接在一起)，導致費用明細行數量
    # 剛好是真實筆數的兩倍、且前後兩半完全一樣。這裡偵測「整個清單剛好可
    # 以切成前後兩半、且兩半逐筆完全相同」時，只留前半，避免每筆費用都被
    # 誤判成重複兩筆；如果不是這種剛好對半重複的情況 (例如真的有兩筆金額
    # 剛好相同的費用)，兩半不會逐筆完全相等，不會被誤刪。
    if items and len(items) % 2 == 0:
        half = len(items) // 2
        if items[:half] == items[half:]:
            items = items[:half]

    if not items:
        # 備援：真的抓不到任何費用明細行時，退回用稅務發票 (Faktur Pajak)
        # 的概括描述+總金額，至少不要整張全空。
        description = _search(r"\n([A-Za-z][^\n]+)\nRp\s+[\d.,]+\s*x", text)
        amount_raw = _search(
            r"Harga Jual\s*/\s*Penggantian\s*/\s*Uang Muka\s*/\s*Termin\s+([\d.,]+)", text
        )
        items = [{"description": description, "amount": _kn_clean_amount(amount_raw)}]

    # VAT：費用明細行本身 (例如 "OVERTIME CHARGES EXPORT 85.00 USD
    # 1,521,098 7") 結尾那個數字只是 VAT 稅率代碼的註腳編號 (對照下面
    # "7: 11.00% GROSS / 12% NET VAT..." 的說明)，不是稅額金額；真正的
    # VAT 金額要從 "SUBTOTAL IDR 1,521,098 167,321" 這一行抓，跟費用明細
    # 金額並排在同一行 (兩個都是英式千分位逗號數字)。
    #
    # 這張帳單無論有幾筆費用明細，VAT 永遠只有「一個」整張帳單的總稅額
    # (不是每筆費用各自的稅額)，所以不能像其他供應商一樣把 vat 塞進某一
    # 筆費用明細的 dict 裡 (塞進第一筆會讓人誤以為那筆費用才有稅額)。使用
    # 者更新後的正確答案範本也是這樣處理：額外「多一列」只填 VAT 金額，
    # Description 統一填 "VAT"、Amount 留空——因此這裡額外附加一筆這樣的
    # item，讓 expand_to_rows() 展開成獨立的一列，跟正確答案的列結構對齊。
    _kn_subtotal_m = re.search(_KN_SUBTOTAL_PATTERN, text)
    if _kn_subtotal_m:
        vat_amount = _kn_clean_amount_comma_thousands(_kn_subtotal_m.group(2))
        items.append({"description": "VAT", "amount": None, "vat": vat_amount})

    return {"header": header, "items": items}


# ===========================================================================
# 供應商 3：INDO PROSTIME EXPRESS (空運帳單 AIRFREIGHT INVOICE)
# ===========================================================================
#
# 版面特徵：跟 DWIHARTA/KUEHNE NAGEL 一樣是左右並排欄位，但這份帳單並排欄位
# 之間只用「一個空白」分隔 (不是兩個以上)，例如：
#   "MAWB : 160-1655 0811 FREIGHT : COLLECT"
#   "HAWB : PT20975640 QUANTITY : 1.00 PKGS"
# 所以「遇到連續兩個以上空白就停止」這招在這裡沒用，改成完全依賴「遇到下
# 一個已知欄位關鍵字就停止」(不要求前面有幾個空白)。另外「Number :」那一列
# 因為版面關係跟收件人地址欄混在一起 (例如
# "HARDASES ABADI INDONESIA,.PT Number : 101995")，所以 invoice_no/
# invoice_date 直接用「只抓數字/日期格式」的簡單寫法，不用停止清單。
#
# 這家帳單沒有「開船日」欄位，但 FLIGHT 欄位尾碼其實藏著日期 (例如
# 'CX 777/01092026' 代表 01.09.2026)，所以 onboard_date 是從已經抓到的
# FLIGHT(vessel) 值反推出來的，不是直接抓某個「欄位:」的值。
#
# ⚠️ multi_page：這家供應商常把「同一個月份好幾張獨立發票」合併成一份
# PDF、一頁一張各自獨立的發票 (不同 invoice number)，所以跟 HYPER_MEGA/
# YJE_TATA/PANCARAN 一樣註冊成 multi_page=True，detect_indoprostime()/
# parse_indoprostime() 會被逐頁呼叫 (extract_utils.py 的
# _parse_multi_page_pdf())，text 參數是『一頁』的文字，不是整份 PDF
# 合併後的文字。

def detect_indoprostime(text: str) -> bool:
    """只認 'INDO PROSTIME EXPRESS'，不要用單純 'PROSTIME' 當關鍵字——
    PT. Indo Prostime Transport (另一家公司，另外註冊成
    detect_indoprostime_transport()/parse_indoprostime_transport()) 也會
    一樣含有 'PROSTIME' 字樣，太寬鬆的判斷式會把兩家公司的帳單搞混。"""
    upper = text.upper()
    if "INDO PROSTIME EXPRESS" in upper:
        return True
    # 掃描檔 OCR 常把字認錯 (例如 "PT. lndo Prostim€ Express" 的 I 變 l、M 變 €)，
    # 用容錯寫法補抓，仍要同時有 "INDO" 與 "EXPRESS"，不會把 TRANSPORT 誤判進來
    return bool(_INDO_EXPRESS_OCR_RE.search(upper))


_INDO_EXPRESS_OCR_RE = re.compile(r"[IL1]NDO\s+PR\w*M\S*\s+EXPRESS")


_INDO_LABEL_WORDS = [
    r"A/C\s*No\.?", r"A/C\s*name", r"Swift\s*code", r"Bank",
    r"Number", r"Date", r"Order\s*No\.?", r"Currency\s*/\s*Rate",
    r"MAWB", r"HAWB", r"QUANTITY", r"SHIPPER", r"GROSS\s*/\s*KG",
    r"CNEE", r"CONSIGNEE", r"CHARGE\s*/\s*KG", r"ORIGIN", r"FLIGHT", r"FREIGHT",
    r"PKGS", r"PIB\s*/\s*BC", r"D\s*E\s*S\s*C\s*R\s*I\s*P\s*T\s*I\s*O\s*N", r"AMOUNT",
    r"Total", r"Cheque", r"ROLL",
]
_INDO_NEXT = "(?:" + "|".join(_INDO_LABEL_WORDS) + ")"
# 注意：這裡不像 DWIHARTA/KN 要求 "\s{2,}"，因為並排欄位只隔一個空白；
# 只要「後面接著任何空白 + 下一個已知欄位關鍵字」就停止擷取。
_INDO_STOP = rf"(?=\s+{_INDO_NEXT}\b|\n|$)"
# SHIPPER 欄位有時會跟右欄下一個欄位標籤完全黏在一起、中間沒有空白
# (例如 "SHIPPER : SHANGHAI EASEMENT ELECTRIC CO., LTDGROSS /KG : 0.50"，
# "LTD" 跟 "GROSS" 中間沒有空白)，一般 _INDO_STOP 要求「下一個標籤前面
# 一定要有空白」在這裡會抓過頭，所以 SHIPPER 專用這個放寬版 (允許零個
# 空白) 的停止條件。
_INDO_STOP_LOOSE = rf"(?=\s*{_INDO_NEXT}\b|\n|$)"

_INDO_MONTH_ABBR_UPPER = [
    "JAN", "FEB", "MAR", "APR", "MAY", "JUN",
    "JUL", "AUG", "SEP", "OCT", "NOV", "DEC",
]


def _indo_format_date(day, month, year) -> Optional[str]:
    """這個供應商家族 (INDOPROSTIME EXPRESS/TRANSPORT) 的正確答案範本把
    日期欄位存成純文字 'YYYY-MON-DD' (例如 '2026-JUN-11')，不是真正的
    Excel 日期型態儲存格，所以 normalize_value() 不會幫忙轉換，日期格式
    要在這裡直接組成一樣的字串才會比對相符，跟其他供應商統一用的
    'DD Mon YYYY' (_format_date_en()) 不同，不要共用。"""
    try:
        d, m, y = int(day), int(month), int(year)
    except (TypeError, ValueError):
        return None
    # 帳單打錯的年份 (例如 FLIGHT "CX3245/19020025" 的 0025) 不輸出錯誤日期
    if not 1 <= m <= 12 or y < 2000:
        return None
    return f"{y}-{_INDO_MONTH_ABBR_UPPER[m - 1]}-{d:02d}"


_INDO_TOP_CONSIGNEE_RE = re.compile(r'^(.+?)\s+Number\s*:\s*\d+', re.MULTILINE)


def _indo_extract_top_consignee(text: str) -> Optional[str]:
    """抬頭收件人名稱印在發票最上方、"Number :" 前面那一行 (不是
    "CNEE :"/"CONSIGNEE :" 那個欄位標籤行)，例如
    'POU YUEN INDONESIA,.PT. Number : 089261' -> 'POU YUEN INDONESIA,.PT.'。
    """
    m = _INDO_TOP_CONSIGNEE_RE.search(text)
    return m.group(1).strip() if m else None


def _indo_format_volume(raw: Optional[str]) -> Optional[str]:
    """'0.50'/'1.60'/'44.00' -> '0.5 KG'/'1.6 KG'/'44 KG' (去掉多餘的零，
    補上單位 KG，跟正確答案範本的寫法一致)。"""
    if not raw:
        return None
    try:
        num = float(raw.strip())
    except ValueError:
        return None
    return f"{num:g} KG"


def _indo_extract_vessel_code(raw_flight: Optional[str]) -> Optional[str]:
    """FLIGHT 欄位原始值 (例如 'GA 863/09062026'、'VJ0855/05-08-2026') 只取
    "/" 前面的航班代碼部分當 Vessel，日期部分另外由
    _indo_parse_flight_date()/_ipt_parse_flight_date() 轉成開船日。"""
    if not raw_flight:
        return None
    code = raw_flight.split("/")[0].strip()
    # FLIGHT 欄只印日期、沒有航班代碼 ("FLIGHT : 19-11-2025"，INV. POU CHEN DESEMBER 2025)：
    # 沒有船名，日期仍由 _indo_parse_flight_date() 取開船日
    if re.fullmatch(r"\d{1,2}-\d{1,2}-\d{4}|\d{8}", code):
        return None
    return code


def _indo_add_space_after_pt(value: Optional[str]) -> Optional[str]:
    """'PT.HARDASES ABADI INDONESIA' -> 'PT. HARDASES ABADI INDONESIA'：
    PDF 版面把 'PT.' 跟公司名稱黏在一起、中間沒有空白，這裡補回一個空白，
    跟正確答案 Excel 裡的寫法對齊 (正確答案 'PT.' 後面有空白)。
    """
    if not value:
        return value
    return re.sub(r"^(PT\.)(?=\S)", r"\1 ", value.strip())


def _indo_parse_flight_date(raw_flight: Optional[str]) -> Optional[str]:
    """從 FLIGHT 欄位原始值反推開船日，支援兩種常見寫法 (帳單日期印錯時照抄，例如
    "CI761/287052025" -> 2025-MAY-87，已登記 validation_streamlit.KNOWN_SOURCE_ISSUES，不要改這裡)：
    - 'CX 777/01092026' (尾碼 8 碼數字無分隔，DDMMYYYY)
    - 'VJ0855/05-08-2026' (尾碼用 - 分隔，DD-MM-YYYY)
    回傳跟 Arrive Date 共用的 'YYYY-MON-DD' 格式 (_indo_format_date())，
    抓不到就回傳 None，讓 expand_to_rows() 補 N/A。
    """
    if not raw_flight:
        return None
    raw_flight = raw_flight.strip()
    m = re.search(r"(\d{1,2})-(\d{1,2})-(\d{4})\s*$", raw_flight)
    if not m:
        m = re.search(r"(\d{2})(\d{2})(\d{4})\s*$", raw_flight)
    if not m:
        return None
    day, month, year = m.groups()
    return _indo_format_date(day, month, year)


def _indo_clean_amount(text: Optional[str]) -> Optional[int]:
    """英式數字 '416,729' (逗號千分位) -> 416729。美金計價的帳單金額帶小數
    ('8,132,460.00'，[NIKOMAS]_IPE MARET 第 102 頁) -> 8132460。"""
    if not text:
        return None
    text = text.strip().replace(",", "")
    m = re.fullmatch(r"(\d+)(?:\.(\d{1,2}))?", text)
    if not m:
        return None
    if m.group(2) and int(m.group(2)):
        return float(text)
    return int(m.group(1))


# 費用明細行，例如：
#   "FREIGHT CHARGE (USD 23.54) (REIMBURSEMENT) 416,729"
#   "HANDLING (PPH 23) T) 650,000"   <- "T)" 是版面上一個核取方塊符號被
#                                       讀成的雜訊殘留，不是真正的文字
#   "STORAGE (INV NO : 26 0158969) 427,137"
# 這裡不限制描述文字只能是純大寫 (PT. Indo Prostime Transport 的费用名稱
# 後面可能帶 "(PPH 23)" 這種備註，描述本身仍全大寫，但為了同時兼容未來
# 可能出現的大小寫混雜備註，放寬成「任何非空白字元開頭、非 Total/VAT 行」)。
# 一律先完整抓到「最後一個金額數字」前的所有文字當描述，再用
# _indo_clean_item_desc() 去掉已知的雜訊/備註尾碼。
_INDO_ITEM_LINE_RE = re.compile(
    r"^(?!Total\b)(?!V\.?A\.?T\.?\s)(?P<desc>\S.*?)\s+(?P<amount>[\d,]+(?:\.\d{2})?)\s*$",
    re.MULTILINE,
)
# V.A.T. 另起一列印出 (例如 "V.A.T. 34,769")，正確答案範本把這一列當成
# 獨立一筆品項：description 固定寫 "VAT"、amount 留空、金額改填在 vat 欄位
# (不是把 VAT 金額當成第五筆品項的 amount)。
_INDO_VAT_LINE_RE = re.compile(r"^V\.?A\.?T\.?\s+(?P<vat>[\d,]+(?:\.\d{2})?)\s*$", re.MULTILINE)
# 费用明細只會出現在 "D E S C R I P T I O N AMOUNT" 這個表頭之後、
# "Total" 小計行之前這一段範圍內；只在這個範圍內掃描品項，才不會把帳單
# 上其他「文字 + 一串數字」的雜訊行 (地址裡的郵遞區號、電話分機、發票號碼
# 那一行) 誤判成費用項目 (跟 HANDAL 供應商的 _handal_item_region() 同樣
# 的防呆手法)。
_INDO_ITEM_REGION_START_RE = re.compile(
    r"D\s*E\s*S\s*C\s*R\s*I\s*P\s*T\s*I\s*O\s*N\s+AMOUNT.*?\n", re.IGNORECASE,
)
_INDO_ITEM_REGION_END_RE = re.compile(r"^Total\b", re.MULTILINE)


def _indo_item_region(text: str) -> str:
    start_m = _INDO_ITEM_REGION_START_RE.search(text)
    start = start_m.end() if start_m else 0
    end_m = _INDO_ITEM_REGION_END_RE.search(text, start)
    end = end_m.start() if end_m else len(text)
    return text[start:end]


def _indo_clean_item_desc(desc: str) -> str:
    desc = desc.strip()
    # PT. Indo Prostime Express 帳單裡，"(REIMBURSEMENT)" 這個備註不計入
    # 正確答案的描述文字，要去掉 (只去尾碼，不影響描述中間的其他括號備註，
    # 例如 "(USD 8.15)" 要保留)。
    desc = re.sub(r"\s*\(REIMBURSEMENT\)\s*$", "", desc, flags=re.IGNORECASE)
    # PT. Indo Prostime Transport 帳單裡，"(PPH 23)" 後面偶爾會黏一個
    # 版面核取符號雜訊 "T)"，要去掉；"(PPH 23)" 本身要保留。
    desc = re.sub(r"\s*T\)\s*$", "", desc)
    return desc.strip()


def _indo_extract_charge_items(text: str) -> List[Dict]:
    region = _indo_item_region(text)
    items = []
    for m in _INDO_ITEM_LINE_RE.finditer(region):
        items.append({
            "description": _indo_clean_item_desc(m.group("desc")),
            "amount": _indo_clean_amount(m.group("amount")),
            "vat": None,
        })
    vat_m = _INDO_VAT_LINE_RE.search(region)
    if vat_m:
        items.append({
            "description": "VAT",
            "amount": None,
            "vat": _indo_clean_amount(vat_m.group("vat")),
        })
    if not items:
        items = [{"description": None, "amount": None, "vat": None}]
    return items


def parse_indoprostime(text: str) -> Dict:
    header: Dict[str, Optional[str]] = {}

    header["invoice_no"] = _search(r"Number\s*:\s*(\d+)", text)
    _indo_inv_date_m = re.search(r"Date\s*:\s*(\d{1,2})/(\d{1,2})/(\d{4})", text)
    header["invoice_date"] = (
        _indo_format_date(*_indo_inv_date_m.groups()) if _indo_inv_date_m else None
    )
    header["supplier"] = "PT. INDO PROSTIME EXPRESS"
    header["consignee"] = _indo_extract_top_consignee(text)
    header["order_no"] = _search(rf"Order\s*No\.?\s*:\s*(.+?){_INDO_STOP}", text)
    header["bl_no"] = _search(rf"\bHAWB\s*:\s*(.+?){_INDO_STOP}", text)
    header["mbl_no"] = _search(rf"\bMAWB\s*:\s*(.+?){_INDO_STOP}", text)
    header["port_of_loading"] = _search(rf"\bORIGIN\s*:\s*(.+?){_INDO_STOP}", text)
    header["shipper"] = _search(rf"\bSHIPPER\s*:\s*(.+?){_INDO_STOP_LOOSE}", text)
    _raw_flight = _search(rf"\bFLIGHT\s*:\s*(.+?){_INDO_STOP}", text)
    header["vessel"] = _indo_extract_vessel_code(_raw_flight)
    header["volume"] = _indo_format_volume(
        _search(rf"GROSS\s*/\s*KG\s*:\s*(.+?){_INDO_STOP}", text)
    )
    header["onboard_date"] = _indo_parse_flight_date(_raw_flight)
    header["arrive_date"] = header["onboard_date"]

    # 這種空運帳單目的港固定是雅加達 (這家供應商只處理進口到雅加達的空運
    # 帳單)，帳單本文沒有單獨印出「目的港」欄位，所以固定填 Jakarta，不是
    # 從文字擷取出來的。
    header["port_of_discharge"] = "Jakarta"
    header["container_no"] = None

    items = _indo_extract_charge_items(text)

    return {"header": header, "items": items}


# ---------------------------------------------------------------------------
# PT. Indo Prostime Transport (跟上面 PT. Indo Prostime Express 是「同一套
# 版面排版、不同公司」的姊妹帳單——兩家公司名稱都含有 "PROSTIME"，所以
# detect_fn 一定要分別比對完整公司名稱 "INDO PROSTIME EXPRESS" /
# "INDO PROSTIME TRANSPORT"，不能只看 "PROSTIME" 不然會互相誤判。
#
# 跟 EXPRESS 版面的差異：
#   - Bank Information 區塊沒有 "A/C name :" 這一行 (改成固定寫死供應商
#     名稱，不用擷取)。
#   - 收件人欄位標籤是 "CONSIGNEE :"，不是 EXPRESS 的 "CNEE :"。
#   - FLIGHT 欄位尾碼日期用 "-" 分隔 (例如 "VJ0855/05-08-2026")，不是
#     EXPRESS 的無分隔 8 碼數字——共用 _indo_parse_flight_date() 已經兩種
#     格式都支援。
#   - 費用明細常見 "(PPH 23)" 備註後面黏一個版面核取符號雜訊 "T)"，以及
#     可能額外有一行獨立的 "V.A.T. 金額" (有些帳單有 VAT、有些沒有)——
#     共用 _indo_extract_charge_items() 已經處理這兩種情況。
# ---------------------------------------------------------------------------

def detect_indoprostime_transport(text: str) -> bool:
    return "INDO PROSTIME TRANSPORT" in text.upper()


# 退款單標題 (單獨一行 "CREDIT NOTE")；費用列 "DESCRIPTION (…) 金額"，金額可能已是負數
_INDO_CREDIT_TITLE = re.compile(r"(?mi)^\s*CREDIT\s+NOTE\s*$")
_INDO_CREDIT_LINE = re.compile(
    r"(?m)^\s*([A-Z][A-Z ]*?)\s*(?:\([^)\n]*\))?\s+(-?[\d,]+(?:\.\d+)?)\s*$"
)


def _indo_credit_note_items(text: str) -> List[Dict]:
    """退款單的費用列 (正數)。退款單沒有稅額，不加 VAT 列
    (空的 VAT 列會被驗證層判 ERROR "VAT 沒有 AMOUNT"，2026-11-01)。"""
    items = []
    for m in _INDO_CREDIT_LINE.finditer(text):
        amount = _apl_clean_amount(m.group(2).lstrip("-"))
        if amount is not None:
            items.append({"description": m.group(1).strip(), "amount": amount})
    return items


def parse_indoprostime_transport(text: str) -> Dict:
    header: Dict[str, Optional[str]] = {}

    header["invoice_no"] = _search(r"Number\s*:\s*(\d+)", text)
    _indo_inv_date_m = re.search(r"Date\s*:\s*(\d{1,2})/(\d{1,2})/(\d{4})", text)
    header["invoice_date"] = (
        _indo_format_date(*_indo_inv_date_m.groups()) if _indo_inv_date_m else None
    )
    header["supplier"] = "PT. INDO PROSTIME TRANSPORT"
    header["consignee"] = _indo_extract_top_consignee(text)
    header["order_no"] = _search(rf"Order\s*No\.?\s*:\s*(.+?){_INDO_STOP}", text)
    header["bl_no"] = _search(rf"\bHAWB\s*:\s*(.+?){_INDO_STOP}", text)
    header["mbl_no"] = _search(rf"\bMAWB\s*:\s*(.+?){_INDO_STOP}", text)
    header["port_of_loading"] = _search(rf"\bORIGIN\s*:\s*(.+?){_INDO_STOP}", text)
    header["shipper"] = _search(rf"\bSHIPPER\s*:\s*(.+?){_INDO_STOP_LOOSE}", text)
    _raw_flight = _search(rf"\bFLIGHT\s*:\s*(.+?){_INDO_STOP}", text)
    header["vessel"] = _indo_extract_vessel_code(_raw_flight)
    header["volume"] = _indo_format_volume(
        _search(rf"GROSS\s*/\s*KG\s*:\s*(.+?){_INDO_STOP}", text)
    )
    # 海運版面 (沒有 HAWB/MAWB/FLIGHT/GROSS，改用 H B/L、M B/L、F/M VESSEL、QTY/CBM)：
    # 空運欄位抓不到時才改用海運欄位 (使用者 2026-11-01 手改的正確答案)
    if header["bl_no"] is None:
        header["bl_no"] = _search(r"\bH B/L\s*:\s*(?!QTY)([A-Z0-9][A-Z0-9\-]*)\b", text)
    if header["mbl_no"] is None:
        header["mbl_no"] = _search(r"\bM B/L\s*:\s*([A-Z0-9][A-Z0-9\-]*)\b", text)
    if header["vessel"] is None:
        header["vessel"] = _search(r"F/M VESSEL\s*:\s*(.+?)\s*$", text)
    if header["volume"] is None:
        # LCL 寫 CBM 加 CBM (材積規則，2026-10-27，2026-11-01 改成 CBM)：QTY/CBM : 105 ROLS / 7.000 -> 7.000 CBM
        _cbm = _search(r"QTY/CBM\s*:[^/\n]*/\s*([\d.]+)", text)
        # 沒有 CBM 時退而用 "QUANTITY : 9.00 PKGS" 的件數 -> "9 PKGS" (使用者 2026-11-01 指定 KEY 值)
        _qty_m = re.search(r"QUANTITY\s*:\s*([\d.]+)\s*([A-Z]+)", text)
        if _cbm:
            header["volume"] = f"{_cbm} CBM"
        elif _qty_m:
            header["volume"] = f"{int(float(_qty_m.group(1)))} {_qty_m.group(2)}"
        else:
            header["volume"] = None
    header["onboard_date"] = _indo_parse_flight_date(_raw_flight)
    header["arrive_date"] = header["onboard_date"]
    header["port_of_discharge"] = "Jakarta"
    header["container_no"] = None

    if _INDO_CREDIT_TITLE.search(text):
        # 退款單頁 (CREDIT NOTE)：費用列是 "DEDUCTION STORAGE (INV NO : …) -14,749,333"。
        # 金額寫正數，負數由 local_quality._mark_credit_note() 處理 (2026-11-01)
        items = _indo_credit_note_items(text)
    else:
        items = _indo_extract_charge_items(text)

    return {"header": header, "items": items}


# ===========================================================================
# 供應商 4：MAERSK (PT Maersk Logistics Indonesia，海運帳單)
# ===========================================================================
#
# 欄位對應 (依使用者在正確答案 Excel 上方提示列的說明)：
#   INVOICE DATE   "Invoice Date:" (保留帳單原文 '30.Sep.2026' 點分隔格式)
#   INVOICE NO     "Original" 下方 "INVOICE 5617858220" 的號碼
#   SUPPLIER       "Issued by:" 下一行；沒有的話取帳單下方公司名稱
#   CONSIGNEE      "Sold to :"
#   Description/AMOUNT/VAT  "Description of Charges" 表格，每筆費用下一行
#                  緊接著自己的 "VAT xxx"
#   Order No.      "Commercial Invoice No:" (可能有多個號碼、以逗號分隔且跨行)
#   Arrive Date / on board date   "ETA:" / "ETD:"
#   B/L NO.        "FCR" 後面的號碼
#   Port of Loading / discharge   "POL:" / "POD:"
#   Volume         該 FCR 費用的 M3 數量；抓不到才用 "Volume :" 總材積
#   Shipper        "SHPR:"
#   MBL NO.、Vessel、Container no. 帳單沒有，留給 expand_to_rows() 補 N/A。
#
# 一張發票可能包含好幾票貨 (FCR)：每個 "FCR xxx" 開頭的區塊各有自己的
# Sold to/POL/POD/ETD/ETA/SHPR 與費用表格，區塊以費用表格最後一行的區塊
# 小計 (單獨一個數字) 結束。各區塊的運輸欄位寫進該區塊每筆 item，覆蓋整張
# 發票共用的抬頭值 (expand_to_rows() 支援 item 帶抬頭欄位)。
#
# 版面特徵：POL/POD/ETD/ETA/SHPR... 左右並排、只隔一個空白 (跟 INDOPROSTIME
# 同款排版)，用「遇到下一個已知欄位關鍵字就停止」的策略處理。
#
# 金額查核：每筆費用都有自己的 VAT；"Total Amount Due" 小表格的
#   Net value  = 費用金額加總          (extract_total)
#   Amount Due = 費用金額 + VAT 加總   (extract_grand_total)
# 兩項都相符時，VAT 加總也必然等於小表格的 VAT 那一列。
#
# 已知原帳單問題 (使用者核對原帳單確認，不是擷取錯誤，不要改規則去「修」)：
#   - ETA 本身印的就是「--」：Arrive Date 照原樣擷取成 "--"。
#   - ETA 早於 ETD。
# 這兩項登記在 validation_streamlit.KNOWN_SOURCE_ISSUES，驗證時只當附註
# (INFO，不反紅、不影響信心等級)，並註記「屬原帳單問題」。

def detect_maersk(text: str) -> bool:
    """注意：不能只看 'MAERSK' 這個字，因為其他供應商(例如 PANCARAN)的帳單
    裡 VESSEL NAME 欄位常常就是船名含 'MAERSK' (例如 'JOSEPHINE MAERSK')，
    這跟 PT Maersk Logistics Indonesia 這家供應商本身無關，會誤判。改用更
    具體的 'MAERSK LOGISTICS' 字樣判斷。

    另外排除印尼電子稅務發票 (e-Faktur / Faktur Pajak，檔名常見
    'OutputTaxInvoice-...')：賣方同樣是 MAERSK LOGISTICS INDONESIA，但版面
    跟 MAERSK 帳單完全不同，硬套 parse_maersk 只會抓出錯誤資料。暫時歸到
    未知供應商，之後再另外建立電子稅務發票的辨識規則。
    注意：正常 MAERSK 帳單後面也可能附一頁 Faktur Pajak，所以只排除
    「一開頭就是 Faktur Pajak」的單獨電子稅務發票。"""
    upper = text.upper()
    # 只看抬頭：掃描檔 OCR 常把 "Kode dan Nomor Seri" 讀錯，不能靠它判斷
    if upper.lstrip().startswith("FAKTUR PAJAK"):
        return False
    # 越南 MAERSK (VN07，越南文電子發票) 另有規則
    if "MAERSK LOGISTICS & SERVICES VI" in upper or "HÓA ĐƠN GIÁ TRỊ GIA TĂNG" in upper:
        return False
    # 緬甸 MAERSK (MM03，Maersk Logistics & Services Myanmar Ltd) 另有規則；
    # 版面跟印尼版幾乎一樣 (Customer No/Credit Party 字樣也都有)，不排除的話
    # 會被這裡誤判 (2026-12-18 新增 MM03)。部分 MM03 帳單用預設 pdfplumber
    # 設定擷取時字間空白寬度是 0，"SERVICES MYANMAR" 會被併成
    # "SERVICESMYANMAR" 沒有空白，用 \s* 容許零個或多個空白才抓得到。
    if re.search(r"SERVICES\s*MYANMAR", upper):
        return False
    # 中國 CH11 (Maersk Logistics & Services China Limited，人民幣) 另有規則；
    # 字型缺字時公司名稱才會整段殘缺讀不到這幾個字，公司名稱還看得清楚時
    # (例如帳單的「开户」/Account Name 欄、或分公司頁尾) 會被這裡誤判
    # (2026-12-27 CH11 福州/深圳分公司樣本)。
    if re.search(r"SERVICES\s*CHINA", upper):
        return False
    # DSV 帳單 (頁首 "INVOICE ID610184985 ORIGINAL"、費用表 "CHARGES IN IDR") 內文可能提到
    # MAERSK LOGISTICS，不是 MAERSK 的帳單 (2026-10-30 DSV "INVOICE - ID610184985 …")
    if "CHARGES IN IDR" in upper and re.search(r"^INVOICE\s+ID\d+\s+(?:ORIGINAL|COPY)\b", upper, re.MULTILINE):
        return False
    if "MAERSK LOGISTICS" not in upper:
        return False
    # 只看 "MAERSK LOGISTICS" 字樣不夠：這幾個字也可能只是別家供應商帳單裡
    # CONSIGNEE 的轉運代理「C/O MAERSK LOGISTICS & SERVICES MALAYSIA SDN BHD」
    # (跟 PT Maersk Logistics Indonesia 這家供應商本身無關)，上面排除清單只排
    # 得到越南版 ("… SERVICES VI")，排不到其他國家分公司字尾，整張帳單會被
    # 誤判成 MAERSK，真正的供應商 (例如 VN09 MOL) 反而漏掉 (2026-11-23 VN09
    # MOL 抽查 APR.2026_rv)。改成再額外要求帳單本身的版面標籤 (SOLD TO/
    # CUSTOMER NO/CREDIT PARTY，MAERSK 帳單一定有)，不是只有這幾個字母就算。
    return "SOLD TO" in upper or "CUSTOMER NO" in upper or "CREDIT PARTY" in upper


_MAERSK_LABEL_WORDS = [
    r"Place\s*of\s*Receipt", r"Place\s*of\s*Delivery", r"SHPR", r"CNEE",
    r"POL", r"POD", r"ETD", r"ETA", r"Sold\s*to", r"Total\s*Packages",
    r"Weight", r"Volume", r"Units",
    # 2026-11 新版面：POD 欄位右邊緊接著另一欄「Carrier Place of Delivery:」
    # 欄位標籤 (本身沒有值)，只隔一個空白，不加這個字會被併入 POD 的值裡
    # (例如 "Rotterdam Carrier")。
    r"Carrier\s*Place\s*of\s*Delivery",
]
_MAERSK_NEXT = "(?:" + "|".join(_MAERSK_LABEL_WORDS) + ")"
# 跟 INDOPROSTIME 一樣：並排欄位只隔一個空白，靠「下一個已知欄位關鍵字」
# 停止，不能靠連續空白判斷。
_MAERSK_STOP = rf"(?=\s+{_MAERSK_NEXT}\b|\n|$)"


def _maersk_parse_date(text: Optional[str]) -> Optional[str]:
    """ETD/ETA 的 '29-Aug-2026' -> 'DD Mon YYYY' ('29 Aug 2026')。
    認不出格式就原樣回傳。"""
    if not text:
        return text
    m = re.match(r"(\d{1,2})-([A-Za-z]{3})-(\d{4})", text.strip())
    if not m:
        return text
    return _format_date_en_from_month_name(*m.groups()) or text


def _maersk_extract_invoice_date(text: str) -> Optional[str]:
    """INVOICE DATE 保留帳單原文的點分隔格式 '30.Sep.2026' (正確答案 Excel
    是這種文字儲存格；比對與輸出 Excel 時 _coerce_to_date() 都認得)。"""
    m = re.search(r"Invoice\s*Date\s*:\s*(\d{1,2})\.([A-Za-z]{3,})\.(\d{4})", text)
    if not m:
        return _search(r"Invoice\s*Date\s*:\s*(\S+)", text)
    month_i = _MONTH_NAME_TO_NUM.get(m.group(2).upper()[:3])
    if month_i is None:
        return None
    return f"{int(m.group(1)):02d}.{_MONTH_ABBR_EN[month_i - 1]}.{m.group(3)}"


def _maersk_clean_amount(text: Optional[str]) -> Optional[int]:
    """英式數字 '1,677,125' (逗號千分位、無小數) -> 1677125。"""
    if not text:
        return None
    text = text.strip().replace(",", "")
    return int(text) if text.isdigit() else None


# 費用明細表格 "ItemDescription of Charges ... Qty UoM Total(IDR)"：
#   "1 CFS Receiving Charge 4.094 M3 1,677,125"  -> 項次+名稱+數量+單位+金額
#   "VAT 184,484"                                -> 這筆費用自己的 VAT
#   名稱太長會被換行，例如：
#   "2 Origin Terminal Handling 4.094 M3 361,055"
#   "Charge"                                     -> 續行，併回上一筆名稱
#   "VAT 39,716"
#   未達最低計費量時，金額不在項次那一行，而是另起一行：
#   "9 CFS Receiving Charge 0.850 M3"
#   "VAT 25,830"
#   "Min. Quantity Price 2,348.19 234,819"       -> 最後一個數字才是金額
# 用逐行掃描處理這些不固定的情況。
# 掃描檔 OCR 常把項次讀成 "3." (多一個句點)，所以句點設為選填
_MAERSK_ITEM_START_PATTERN = re.compile(
    # qty 可能有千分位逗號 (例如 "2,416.000 KG")，沒有允許的話整行不會被當成項次
    # UOM 後面可能直接接金額 ("... M3 1,677,125")，也可能是新版面多了
    # "Curr Unit Price ROE" 三欄 ("... EA USD 439.70 18,311.870 8,051,729")，
    # 用貪婪 ".*" 吃掉中間多出來的欄位，只取整行最後一個數字當金額。
    r"^(?P<num>\d+)\.?\s+(?P<desc>.+?)\s+(?P<qty>[\d,]+(?:\.\d+)?)\s+"
    r"(?P<uom>[A-Za-z][A-Za-z0-9]*)(?:\s+(?:.*\s+)?(?P<amount>[\d,]+))?\s*$"
)
# 標籤前可能多一段稅率 ("11% VAT 885,690")，稅率設為選填
_MAERSK_VAT_LINE_PATTERN = re.compile(r"^(?:\d+%\s*)?VAT\s+([\d,]+)\s*$")
_MAERSK_MIN_PRICE_PATTERN = re.compile(r"^Min\.?\s*Quantity\s*Price\b.*?([\d,]+)\s*$")
# 費用表格最後的區塊小計：整行只有一個數字 (多位數+千分位逗號)。
# 不可只要求 "一個以上的數字"：2026-11 新版面金額欄小數點 ".00" 因排版位移
# 被拆成獨立一行的 "00"，長度只有 2 位、沒有逗號，要排除掉，否則表格會被
# 誤判提早結束 (後面的 VAT 行、小計行都讀不到)。
_MAERSK_TABLE_END_PATTERN = re.compile(r"^[\d,]{3,}$")
# 金額欄小數點被拆成獨立一行的雜訊 (只有 1~2 位數字，例如 "00")
_MAERSK_STRAY_DECIMAL_PATTERN = re.compile(r"^\d{1,2}$")


def _maersk_extract_items(block: str) -> Tuple[List[Dict], Optional[str]]:
    """擷取一個 FCR 區塊的費用明細，回傳 (items, 該區塊 M3 數量)。"""
    # 文字層是 "ItemDescription"，掃描檔 OCR 是 "Item Description"
    m = re.search(r"Item\s*Description\s+of\s+Charges[^\n]*\n(.*)", block, re.DOTALL)
    if not m:
        return [], None
    lines = []
    for ln in m.group(1).split("\n"):
        ln = ln.strip()
        if _MAERSK_STRAY_DECIMAL_PATTERN.match(ln):
            continue  # 金額小數點位移雜訊，略過不當成表格結尾也不當成內容
        if _MAERSK_TABLE_END_PATTERN.match(ln):
            break
        if ln:
            lines.append(ln)

    items: List[Dict] = []
    volume = None
    i = 0
    while i < len(lines):
        start_m = _MAERSK_ITEM_START_PATTERN.match(lines[i])
        if not start_m:
            i += 1
            continue
        if volume is None and start_m.group("uom").upper() == "M3":
            volume = start_m.group("qty")
        desc_parts = [start_m.group("desc").strip()]
        amount = _maersk_clean_amount(start_m.group("amount"))
        vat = None
        i += 1
        # 到下一筆項次開頭之前：VAT 行、最低計費金額行，其餘是名稱續行
        while i < len(lines) and not _MAERSK_ITEM_START_PATTERN.match(lines[i]):
            vat_m = _MAERSK_VAT_LINE_PATTERN.match(lines[i])
            min_m = _MAERSK_MIN_PRICE_PATTERN.match(lines[i])
            if vat_m:
                vat = _maersk_clean_amount(vat_m.group(1))
            elif min_m and amount is None:
                amount = _maersk_clean_amount(min_m.group(1))
            elif vat is None:
                desc_parts.append(lines[i])
            i += 1
        items.append({
            "description": " ".join(desc_parts).strip(),
            "amount": amount,
            "vat": vat,
        })
    return items, volume


def _maersk_split_fcr_blocks(text: str) -> List[str]:
    """依 "FCR xxx" 行切出每一票貨的區塊 (第一個 FCR 之前是發票抬頭)；
    找不到 FCR 行時整份當成一個區塊。"""
    starts = [m.start() for m in re.finditer(r"^FCR\s+\S+\s*$", text, re.MULTILINE)]
    if not starts:
        return [text]
    return [text[s:e] for s, e in zip(starts, starts[1:] + [len(text)])]


def _maersk_order_no(text: str) -> Optional[str]:
    """"Commercial Invoice No:" 後面的號碼；多個號碼時會以逗號分隔並跨行
    (甚至從號碼中間斷行)，所以把到 "Total Amount Due" 之前的文字去掉空白
    直接接起來。"""
    m = re.search(r"Commercial\s*Invoice\s*No\s*:\s*(.*?)\n\s*Total\s*Amount\s*Due",
                  text, re.DOTALL)
    if not m:
        # 沒有 "Commercial Invoice No:" 標籤的版面 (空運式)：號碼單獨印在
        # "Total Amount Due" 上一行，例如 "618 56964740, IYH0810089417, PEK"。
        # 這種寫法保留原文空白 (使用者 2026-11-01 正確答案)。
        m_line = re.search(r"\n([0-9][0-9A-Z ,]*)[ \t]*\n\s*Total\s*Amount\s*Due", text)
        if m_line:
            return m_line.group(1).strip() or None
        return _search(r"Commercial\s*Invoice\s*No\s*:\s*(\S+)", text)
    return re.sub(r"\s+", "", m.group(1)) or None


def _maersk_extract_total(text: str) -> Optional[int]:
    """"Total Amount Due" 小表格的 'Net value' (未稅總額)。"""
    return _maersk_clean_amount(_search(r"Net\s+value\s+([\d,]+)", text))


def _maersk_extract_grand_total(text: str) -> Optional[int]:
    """"Total Amount Due" 小表格的 'Amount Due' (含稅總額)。"""
    return _maersk_clean_amount(_search(r"Amount\s*Due\s+([\d,]+)", text))


def parse_maersk(text: str) -> Dict:
    header: Dict[str, Optional[str]] = {}

    header["invoice_no"] = _search(r"\bINVOICE\s+(\d+)\b", text)
    header["invoice_date"] = _maersk_extract_invoice_date(text)
    header["order_no"] = _maersk_order_no(text)
    # SUPPLIER：第 2 頁 "Issued by:" 下一行；只有第 1 頁時退而取費用表格
    # 下方 ("Total Packages" 那行之後) 的公司名稱
    header["supplier"] = (
        _search(r"Issued by:\s*\n(.+)", text)
        or _search(r"Total\s*Packages.*\n(.+)", text)
        # 2026-11 新版面沒有 "Issued by:"/"Total Packages"，改抓頁尾公司
        # 名稱的字樣 (每頁都會重複印這行)。
        or _search(r"(PT\s+Maersk\s+Logistics\s+Indonesia)", text)
    )
    header["consignee"] = _search(rf"Sold\s*to\s*:\s*(.+?){_MAERSK_STOP}", text)
    total_volume = _search(r"Volume\s*:\s*([\d.,]+)\s*m3", text)

    items: List[Dict] = []
    for n, block in enumerate(_maersk_split_fcr_blocks(text)):
        block_items, block_volume = _maersk_extract_items(block)
        shipment = {
            # 海運用 FCR 號碼；空運式版面沒有 FCR，改用 HAWB (使用者 2026-11-01 提示)。
            # 2026-11 新版面沒有 "FCR xxx" 標籤，只有一個無標籤的參考號碼獨立一行
            # 緊接在 "Sold to :" 之前 (例如 "JKT3328452")，使用者確認當 B/L NO.
            "bl_no": (
                _search(r"^FCR\s+(\S+)", block)
                or _search(r"^HAWB\s+(\S+)", block)
                or _search(r"^([A-Z]{2,5}\d{5,})\s*\n\s*Sold\s*to\s*:", block)
            ),
            # 空運式版面的航班號 "Flight Details: SQ961" 對應 Vessel 欄位 (使用者提示)
            "vessel": _search(r"Flight\s*Details\s*:\s*(\S+)", block),
            "port_of_loading": _search(rf"\bPOL\s*:\s*(.+?){_MAERSK_STOP}", block),
            "port_of_discharge": _search(rf"\bPOD\s*:\s*(.+?){_MAERSK_STOP}", block),
            "onboard_date": _maersk_parse_date(
                _search(rf"\bETD\s*:\s*(.+?){_MAERSK_STOP}", block)
            ),
            "arrive_date": _maersk_parse_date(
                _search(rf"\bETA\s*:\s*(.+?){_MAERSK_STOP}", block)
            ),
            # 材積統一寫法 (見 _fmt_volume)：散貨 CBM
            "volume": _fmt_volume(cbm=(block_volume or total_volume or "").replace(",", "") or None),
            # Shipper：帳單上 "SHPR:" 後面的公司名稱 (跟 "Sold to:" 的帳單
            # 對象可能不是同一家，不要直接沿用 consignee 的值)。
            "shipper": _search(rf"\bSHPR\s*:\s*(.+?){_MAERSK_STOP}", block),
        }
        if n == 0:
            header.update(shipment)  # 抬頭沿用第一票貨的值
        items.extend({**item, **shipment} for item in block_items)

    return {"header": header, "items": items}


# ===========================================================================
# 供應商 5：HYPER MEGA SHIPPING (⚠️ 特殊：一份 PDF 裡有好幾張各自獨立的發票)
# ===========================================================================
#
# 這家供應商跟前四家有一個根本性的不同：其他供應商不管 PDF 有幾頁，整份都
# 是「同一張發票」(欄位分散在不同頁面，但發票號碼只有一個)；HYPER MEGA
# 則是把好幾張完全獨立的發票 (各自的發票號碼、日期、費用明細都不一樣)
# 直接合併成一份 PDF、一頁就是一張發票。如果照舊把所有頁面文字合併成一個
# 字串再抓欄位，正規表示式只會抓到「第一個」出現的發票號碼/日期，後面幾張
# 發票的資料會直接遺失。
#
# 解法：註冊時傳入 multi_page=True，detect_hyper_mega()/parse_hyper_mega()
# 改成「逐頁」被呼叫 (extract_utils.py 的 _parse_multi_page_pdf() 會對每一
# 頁分別呼叫 detect()，承認的頁面才呼叫 parse() 並各自展開成列)，之後比對
# 正確率時也會用 invoice_no 把列分組、各自跟正確答案表格裡對應的發票比對
# (compare_multi_invoice_rows())，而不是只比對第一張發票。
#
# 版面特徵 (跟 INDOPROSTIME/MAERSK 一樣是單一空白分隔的並排欄位)：
#   - "Shipper" 那一列版面重疊、文字層是亂序的 (例如
#     'Shipper   : THE LOOK (MACAO...OFFSHOVReEss) eClO LTD : VANCOUVER 047S')，
#     但很穩定地固定用「這一列最後一個冒號後面的內容」代表 Vessel 欄位值，
#     不需要真的解出 Shipper 公司名稱本身。
#   - "Consignee" 那一列在公司名稱後面也有一段類似的亂碼，用「第一個左括號
#     之前」的文字取代 stop-lookahead 就好。
#   - 少數頁面 MBL No. 後面會多一個「-」尾巴 (排版問題)，擷取後要去掉。

def detect_hyper_mega(text: str) -> bool:
    upper = text.upper()
    # TATA 的代墊費用說明也會寫 "REIMBURSEMENT - PT HYPER MEGA SHIPPING (INJK…)"
    # (使用者 2026-10 抽樣 TH20251541)：抬頭是 TATA 就不是 HYPER MEGA
    if "TATA HARMONI" in upper[:300]:
        return False
    return "HYPER MEGA" in upper


_HYPER_LABEL_WORDS = [
    r"I\s*N\s*V\s*O\s*I\s*C\s*E", r"NPWP", r"Invoice\s*No\.?", r"Invoice\s*Date",
    r"Shipment\s*Type", r"Page", r"Order\s*No\.?", r"Port\s*of\s*Origin",
    r"Arrive\s*Date", r"Port\s*of\s*Discharge", r"B/L\s*No\.?", r"Reference",
    r"MBL\s*No\.?", r"CBM\s*/\s*Package", r"Shipper", r"Consignee",
    r"Description", r"Payment\s*Term", r"Sub\s*Total", r"DPP", r"V\s*A\s*T",
    r"GRAND\s*TOTAL",
]
_HYPER_NEXT = "(?:" + "|".join(_HYPER_LABEL_WORDS) + ")"
_HYPER_STOP = rf"(?=\s+{_HYPER_NEXT}\b|\n|$)"

_EN_MONTHS_FULL = {
    "january": 1, "february": 2, "march": 3, "april": 4, "may": 5, "june": 6,
    "july": 7, "august": 8, "september": 9, "october": 10, "november": 11,
    "december": 12,
    # 印尼文月份全名 (EXPRESS_MAXIMUM 帳單簽名處的日期用印尼文，例如
    # "2 Januari 2026")，拼法跟英文不同的月份才需要額外列出，一樣的
    # (September) 共用英文那組即可。
    "januari": 1, "februari": 2, "maret": 3, "mei": 5, "juni": 6, "juli": 7,
    "agustus": 8, "oktober": 10, "desember": 12,
}


def _hyper_parse_date(text: Optional[str]) -> Optional[str]:
    """'06 October 2025' -> '06.10.2025'，跟 MAERSK 一樣要轉成
    'DD.MM.YYYY'，因為正確答案 Excel 的 Arrive Date 欄位是 Excel 日期
    格式，比對時 normalize_value() 會把它格式化成這種點分隔格式。
    """
    if not text:
        return text
    m = re.match(r"(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})", text.strip())
    if not m:
        return text
    day, month_name, year = m.groups()
    month = _EN_MONTHS_FULL.get(month_name.lower())
    if not month:
        return text
    return _format_date_en(day, month, year)


def _hyper_clean_amount_id(text: Optional[str]) -> Optional[int]:
    """印尼式數字 '16.990,00' (句點=千分位、逗號=小數) -> 16990。"""
    if not text:
        return None
    text = text.strip().replace(".", "")
    text = text.split(",")[0]
    return int(text) if text.isdigit() else None


def _hyper_clean_trailing_dash(value: Optional[str]) -> Optional[str]:
    """少數頁面 MBL No. 後面多一個「-」尾巴 (排版問題)，例如
    'OOLU2311247390-'，去掉結尾的連字號/多餘符號。
    """
    if not value:
        return value
    return value.strip().rstrip("-").strip()


# 費用名稱裡「- 9 okt」這種印尼文月份縮寫的日期註記，使用者的正確答案會把
# 它當成備註拿掉 (例如 'ADMINISTRATION FEE - 9 okt' -> 'ADMINISTRATION
# FEE')，但像 'STORAGE CHARGE - Masa 1 : 3 Days' 這種「- Masa ...」是用來
# 區分兩筆不同 STORAGE CHARGE 的關鍵字，正確答案反而完整保留，不能一併
# 清掉。所以只清「- 數字 + 印尼文月份縮寫」這種明確是日期的樣式。
_HYPER_DESC_DATE_SUFFIX = re.compile(
    r"\s*-\s*\d{1,2}\s*(?:jan|feb|mar|apr|mei|jun|jul|agu|sep|okt|nov|des)\w*\s*$",
    re.IGNORECASE,
)


def _hyper_clean_description(desc: Optional[str]) -> Optional[str]:
    if not desc:
        return desc
    return _HYPER_DESC_DATE_SUFFIX.sub("", desc).strip()


# 費用明細行，例如 "OCEAN FREIGHT CHARGES 1,000 IDR 16.990,00 16.990,00 1,1 %"
# 或 "MONITORING CHARGE 2,000 IDR 300.000,00 600.000,00 11 %"：
# 費用名稱 + 數量 + 幣別 IDR + 單價 + 金額 + VAT百分比。要的是「金額」那個
# 數字 (VAT% 前面那個)，不是單價 (前一個數字)，因為數量不是 1 時兩者不同
# (例如 MONITORING CHARGE 數量 2、單價 300,000、金額才是 600,000)。
_HYPER_ITEM_PATTERN = re.compile(
    r"^(?P<desc>[A-Z][A-Za-z0-9 \-:.]+?)\s+[\d,]+\s+IDR\s+[\d.,]+\s+"
    r"(?P<amount>[\d.,]+)\s+[\d,]+\s*%\s*$",
    re.MULTILINE,
)


def _hyper_extract_items(text: str) -> List[Dict]:
    items = []
    for m in _HYPER_ITEM_PATTERN.finditer(text):
        items.append({
            "description": _hyper_clean_description(m.group("desc").strip()),
            "amount": _hyper_clean_amount_id(m.group("amount")),
        })
    return items


def parse_hyper_mega(text: str) -> Dict:
    """注意：這是 multi_page 供應商，text 是『一頁』的文字 (不是整份 PDF
    合併後的文字)，呼叫端 (_parse_multi_page_pdf()) 只會對通過
    detect_hyper_mega() 的頁面呼叫這個函式。
    """
    header: Dict[str, Optional[str]] = {}

    header["invoice_no"] = _search(rf"Invoice\s*No\.?\s*:\s*(.+?){_HYPER_STOP}", text)
    header["invoice_date"] = _hyper_parse_date(
        _search(rf"Invoice\s*Date\s*:\s*(.+?){_HYPER_STOP}", text)
    )
    header["supplier"] = _search(r"(?i)^\s*(PT\.\s*Hyper\s*Mega\s*Shipping)", text)
    header["consignee"] = _search(r"Consignee\s*:\s*([^(\n]+)", text)
    header["order_no"] = _search(rf"Order\s*No\.?\s*:\s*(.+?){_HYPER_STOP}", text)
    header["port_of_loading"] = _search(rf"Port\s*of\s*Origin\s*:\s*(.+?){_HYPER_STOP}", text)
    header["arrive_date"] = _hyper_parse_date(
        _search(rf"Arrive\s*Date\s*:\s*(.+?){_HYPER_STOP}", text)
    )
    header["port_of_discharge"] = _search(rf"Port\s*of\s*Discharge\s*:\s*(.+?){_HYPER_STOP}", text)
    header["bl_no"] = _search(rf"B/L\s*No\.?\s*:\s*(.+?){_HYPER_STOP}", text)
    header["mbl_no"] = _hyper_clean_trailing_dash(
        _search(rf"MBL\s*No\.?\s*:\s*(.+?){_HYPER_STOP}", text)
    )
    # Vessel 欄位版面跟 Shipper 重疊、文字層亂序，但「這一列最後一個冒號
    # 後面的內容」穩定地就是 Vessel 值 (參見本區塊開頭的說明)。
    header["vessel"] = _search(r"Shipper\s*:.*:\s*(.+?)\s*$", text)
    m = re.search(r"CBM\s*/\s*Package\s*:\s*(?:LCL|FCL)\s*/\s*([\d,]+)\s*/", text)
    # 材積統一寫法 (見 _fmt_volume)："0,5100" -> "0.5100 CBM"
    header["volume"] = _fmt_volume(cbm=m.group(1).replace(",", ".")) if m else None

    # 這種帳單沒有獨立的「開船日」欄位、也沒有貨櫃資訊，缺漏後續會自動
    # 補 N/A。
    header["onboard_date"] = None
    header["container_no"] = None

    items = _hyper_extract_items(text)
    if not items:
        items = [{"description": None, "amount": None}]

    return {"header": header, "items": items}


# ===========================================================================
# 註冊所有供應商
# ===========================================================================
# detect_kuehne_nagel() 的關鍵字 "KUEHNE"+"NAGEL" 很具體不會誤判，
# detect_dwiharta() 同理只認 "DWIHARTA" 字樣，detect_indoprostime() 只認
# "PROSTIME" 字樣，detect_maersk() 只認 "MAERSK" 字樣，detect_hyper_mega()
# 只認 "HYPER MEGA" 字樣，五者互不衝突，順序不影響結果。未來新增供應商時，
# 關鍵字盡量挑「該公司獨有、不會出現在其他供應商帳單」的字串 (公司全名、
# 統編、帳單編號前綴等)；如果新供應商也是「一份 PDF 有好幾張獨立發票」，
# 記得跟 HYPER MEGA 一樣在 register_supplier() 傳入 multi_page=True。

# ===========================================================================
# 供應商 6a：YJE (ShenZhen) International Logistics (⚠️ multi_page)
# ===========================================================================
#
# 這家帳單版面很單純：每一頁就是一張完整獨立的發票 (跟 HYPER MEGA 一樣，
# 一份 PDF 裡可能塞好幾張不同發票號碼/日期/費用明細的獨立帳單，一頁一張)，
# 所以一樣用 multi_page=True 逐頁辨識/擷取。
#
# 版面特徵：
#   - 標題公司名稱是 "YJE (ShenZhen) International Logistics Co., Ltd."，
#     但正確答案 Excel 的 SUPPLIER 欄位填的是帳單下方 "AGENT:" 那一行
#     ("PT TATA HARMONI SARANATAMA")，不是抬頭公司名稱。
#   - PDF 裡的冒號是全形 "："，不是半形 ":"，抓值時兩種都要接受。
#   - "TO：" 收件人欄位偶爾會多一個句點 ("PT. POU YUEN INDONESIA")，
#     偶爾沒有 ("PT POU YUEN INDONESIA")，正確答案統一是不帶句點的寫法，
#     擷取後要把 "PT." 開頭正規化成 "PT "。
#   - 金額用歐式寫法 (逗號當小數點)，例如 "US$1,72" 代表 1.72、
#     "US$115,00" 代表 115.00，轉換時把逗號換成小數點再轉成數字。
#   - 沒有 Order No./Arrive Date/on board date/MBL NO./Port of
#     Loading/Port of discharge/Volume/Vessel/Container no.，全部留空
#     讓 expand_to_rows() 補 N/A。

def detect_yje(text: str) -> bool:
    """⚠️ 2026-11-18 抽樣「YJE_TATA-辨識等級(低)」發現：TATA 的收據格式
    (tata_receipt) 常有一筆品項是「REIMBURSEMENT - INVOICE YJE (SHENZHEN)
    INTERNATIONAL LOGISTICS CO.,LTD.」(TATA 代墊、轉收 YJE 自己開的帳單)，
    這一行本身就同時含有 "YJE" 跟 "INTERNATIONAL LOGISTICS" 兩個字樣，會被
    誤判成「這一頁是 YJE 自己的帳單」，整頁改用 parse_yje() 擷取、所有欄位
    全部抓空 (真正該用的是 parse_tata_receipt())。用 "NOMOR INVOICE" 沒出現
    排除 (跟 detect_tata_classic() 互相排除的方式一樣，tata_receipt 專屬
    這個字樣，YJE 自己的帳單不會有)。"""
    upper = text.upper()
    return ("YJE" in upper and "INTERNATIONAL LOGISTICS" in upper
            and "NOMOR INVOICE" not in upper)


def _yje_clean_consignee(value: Optional[str]) -> Optional[str]:
    """'PT. POU YUEN INDONESIA' -> 'PT POU YUEN INDONESIA'：正確答案統一
    不帶句點的寫法，PDF 上偶爾會多一個句點，擷取後去掉。
    """
    if not value:
        return value
    return re.sub(r"^(PT)\.\s*", r"\1 ", value.strip())


def _yje_clean_amount(text: Optional[str]) -> Optional[float]:
    """歐式金額 'US$1,72' (逗號=小數點) -> 1.72。"""
    if not text:
        return None
    text = text.strip().replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return None


_YJE_ITEM_PATTERN = re.compile(
    r"^(?P<desc>[A-Za-z][A-Za-z0-9 +\-]*?)\s+\d+\s+SET\s+US\$(?P<amount>[\d,\.]+)\s*$",
    re.MULTILINE,
)


def _yje_extract_items(text: str) -> List[Dict]:
    items = []
    for m in _YJE_ITEM_PATTERN.finditer(text):
        items.append({
            "description": m.group("desc").strip(),
            "amount": _yje_clean_amount(m.group("amount")),
        })
    return items


_YJE_MONTH_ABBR_UPPER = [
    "JAN", "FEB", "MAR", "APR", "MAY", "JUN",
    "JUL", "AUG", "SEP", "OCT", "NOV", "DEC",
]


def _yje_format_date(day, month_name, year) -> Optional[str]:
    """YJE 帳單正確答案範本的日期欄位是純文字 'YYYY-MON-DD' (例如
    '2026-JUL-31')，不是真正的 Excel 日期型態儲存格，跟其他供應商共用的
    'DD Mon YYYY' (_format_date_en_from_month_name()) 不一樣，不要共用。
    """
    month_i = _MONTH_NAME_TO_NUM.get(str(month_name).strip().upper()[:3])
    if month_i is None:
        return None
    try:
        d, y = int(day), int(year)
    except (TypeError, ValueError):
        return None
    return f"{y}-{_YJE_MONTH_ABBR_UPPER[month_i - 1]}-{d:02d}"


def parse_yje(text: str) -> Dict:
    """注意：這是 multi_page 供應商，text 是『一頁』的文字。"""
    header: Dict[str, Optional[str]] = {}

    header["invoice_no"] = _search(r"Inv\.?\s*No\s*[:：]\s*(\S+)", text)
    _yje_inv_m = re.search(r"Inv\s*Date\s*[:：]\s*(\d{4})-([A-Za-z]{3,})-(\d{1,2})", text)
    header["invoice_date"] = (
        _yje_format_date(
            _yje_inv_m.group(3), _yje_inv_m.group(2), _yje_inv_m.group(1)
        )
        if _yje_inv_m
        else _search(r"Inv\s*Date\s*[:：]\s*(\S+)", text)
    )
    header["supplier"] = _search(r"AGENT\s*[:：]\s*(.+)$", text)
    header["consignee"] = _yje_clean_consignee(_search(r"TO\s*[:：]\s*(.+)$", text))
    header["bl_no"] = _search(r"HAWB\s*[:：]\s*(\S+)", text)

    # 這種帳單沒有 Order No./Arrive Date/開船日/MBL NO./港口/材積/船名/
    # 貨櫃資訊，留空給 expand_to_rows() 補 N/A
    for code in ("order_no", "arrive_date", "onboard_date", "mbl_no",
                 "port_of_loading", "port_of_discharge", "volume",
                 "vessel", "container_no"):
        header[code] = None

    items = _yje_extract_items(text)
    if not items:
        items = [{"description": None, "amount": None}]

    return {"header": header, "items": items}


# ===========================================================================
# 供應商 6b：PT TATA HARMONI SARANATAMA (⚠️ multi_page，YJE 帳單的第二種格式)
# ===========================================================================
#
# 這是同一個供應商關係下的「第二種帳單格式」：YJE 的帳單上會寫
# "AGENT: PT TATA HARMONI SARANATAMA"，而這裡是 TATA 自己開立的印尼文
# 稅務/報關費用發票，版面、欄位、金額格式都跟 YJE 那份完全不同，所以另外
# 寫一組 detect_tata_xxx()/parse_tata_xxx()，用不同的 key 註冊 (辨識關鍵字互不
# 衝突：YJE 帳單裡沒有 "TAMAN DUTAMAS" 字樣，TATA 帳單裡也沒有
# "INTERNATIONAL LOGISTICS" 字樣)。
#
# 版面特徵 (跟 INDOPROSTIME/MAERSK 一樣是單一空白分隔的並排欄位)：
#   - 一份 PDF 一樣可能塞好幾張獨立發票、一頁一張，所以也是 multi_page=True。
#   - "NO. DESCRIPTION AMOUNT (Rp)" 表格裡每筆費用前面有項次編號，
#     "HANDLING FEE" 那一筆後面偶爾會多一個貨運追蹤號碼尾巴 (例如
#     "HANDLING FEE YJE123965498")，正確答案只要 "HANDLING FEE" 本身，
#     要把追蹤號碼去掉；判斷方式是看緊接在費用名稱後面的那個字有沒有
#     包含數字 (追蹤號碼一定有數字，費用名稱單字不會)。
#   - 正確答案除了表格裡列出的費用明細，還多一筆 "DPP"（未稅金額，
#     表格下方單獨列出的小計），要額外抓出來當成一筆 Description/Amount。
#   - 金額是英式千分位、無小數 ('159,840' -> 159840)。
#   - Arrive Date/on board date 兩欄的值相同，都是來自 "Date :" 那個
#     出貨日期欄位 (跟到達日/開船日不是嚴格對應，但正確答案兩欄填的是
#     同一個值)。
#   - SUPPLIER 固定是發票最下方 "Nama :" 那一行 ("PT. TATA HARMONI
#     SARANATAMA")。

def detect_tata_classic(text: str) -> bool:
    """TATA 帳單的第一種格式："INVOICE" 標題 + "NO :"/"INV Date :" 這種
    英文排版 (見下面 parse_tata_classic())。用 "NOMOR INVOICE" 沒出現
    (那是第二種格式的專屬字樣) 來跟第二種格式互相排除。
    ⚠️ 2026-11-23 抽樣 HE 開頭掃描發票發現：同一份掃描檔常夾帶
    "SHIPMENT AIRWAYBILL" 附件頁，這張附件也印著公司抬頭 "Taman Dutamas"
    (TATA 自己開的提單)，上面會誤判成這個格式；附件頁只列出、不擷取 (見
    CLAUDE.md「附件頁」規則)，先排除。這張附件偶爾也會印到收件人
    "NIKOMAS GEMILANG"，不能靠收件人名稱分辨真假發票頁。
    ⚠️ 2026-11-24 抽樣再發現：用「有沒有出現 SHIPMENT AIRWAYBILL 字樣」排除
    不夠可靠——同一頁不同次 OCR (供應商群組會依分數挑最佳候選，見
    _tata_pouyuen_pages()) 偶爾把這個詞拆成兩半、順序顛倒 (例如
    "...CY\n\nTAIRWAYBILL\n\n'SHIPMEN\n\n..."），字面比對不到，附件頁還是會
    被誤判 (HE25001916 樣本：附件頁剛好也印著跟正本一樣的運費/PPN 數字，
    被誤判成第二張「空白發票」，拖累信心等級)。改成反過來『正面』判斷：
    TATA 自己的真正發票頁 (classic 跟 receipt 兩種格式都一樣) 一定會印
    "REIMBURSEMENT" 這個費用分類字樣 (NON REIMBURSEMENT／REIMBURSEMENT -
    ...)，附件頁 (提單/稅務發票/Packing List) 不會用這個字——比起「附件頁
    有哪些雜訊字樣」，這個正面特徵更穩定，不受 OCR 把附件頁雜字拆散/重組
    影響。
    """
    upper = text.upper()
    if "REIMBURSEMENT" not in upper:
        return False
    return "TAMAN DUTAMAS" in upper and "NOMOR INVOICE" not in upper


_TATA_LABEL_WORDS = [
    r"MAWB", r"HAWB", r"Telp", r"Attn", r"Flight", r"Date", r"QTY",
    # ⚠️ 2026-11-24 抽樣 HE26001207 重新轉檔發現："No," 這個標籤本身也會被
    # OCR 把 "o" 讀成 "a" ("Na.")，放寬成 "N[oa]"——後面要求 \b 邊界，
    # 不會誤配到 "Nama"(後面接 m，不是邊界)。
    r"Shipper", r"Address", r"Consignee", r"ORIGIN", r"N[oa]",
]
_TATA_NEXT = "(?:" + "|".join(_TATA_LABEL_WORDS) + ")"
_TATA_STOP = rf"(?=\s+{_TATA_NEXT}\b|\n|$)"


def _tata_clean_amount(text: Optional[str]) -> Optional[int]:
    """千分位、無小數 -> 整數。多數費用用逗號千分位 ('4,585,728' ->
    4585728)，但同一張發票裡 GUDANG FEE 偶爾混用句點千分位 ('56.443' ->
    56443，2026-11-16 抽樣 HC2609 系列發現)，兩種符號都當千分位去掉。"""
    if not text:
        return None
    text = text.strip().replace(",", "").replace(".", "")
    return int(text) if text.isdigit() else None


# Shipper 欄位有時候名稱太長會換行，但因為帳單是雙欄排版 (左欄是收件人
# Address 繼續行、右欄才是 Shipper 繼續行)，pdfplumber 抓文字時兩欄會被
# 併成同一行：換行後那一行通常是左欄的地址續字 "BARAT" (印尼文「西爪哇」
# 的後半，JAWA BARAT = 西爪哇省)，但如果 Shipper 名稱也換行，就會變成
# "BARAT BRANCH" 這種「地址續字 + Shipper 續字」黏在同一行——這裡把
# "BARAT" 這個已知的地址續字去掉，剩下的部分 (如果有) 才是 Shipper 的
# 換行續字，要接回 Shipper 名稱後面。
_TATA_SHIPPER_RE = re.compile(
    r"\bShipper\s*:\s*(?P<main>.+?)\s*\n(?P<next_line>[^\n]*)\n", re.MULTILINE
)
_TATA_SHIPPER_WRAP_RE = re.compile(r"^BARAT\b\s*(?P<cont>.*)$", re.IGNORECASE)


def _tata_extract_shipper(text: str) -> Optional[str]:
    m = _TATA_SHIPPER_RE.search(text)
    if not m:
        return None
    shipper = m.group("main").strip()
    wrap_m = _TATA_SHIPPER_WRAP_RE.match(m.group("next_line").strip())
    if wrap_m:
        cont = wrap_m.group("cont").strip()
        if cont:
            shipper = f"{shipper} {cont}"
    return shipper or None


def _tata_parse_date(text: Optional[str]) -> Optional[str]:
    """'2026-08-24' -> '24.08.2026'，跟其他供應商一樣統一成 'DD.MM.YYYY'
    (正確答案 Excel 這幾欄是 Excel 日期格式)。掃描檔 OCR 偶爾把分隔符號讀成
    '/' 而不是 '-' (例如 '2025/07/17'，2026-11-18 抽樣 ASICS 系列發現)，
    兩種分隔符號都接受。
    """
    if not text:
        return text
    m = re.match(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", text.strip())
    if not m:
        return text
    year, month, day = m.groups()
    return _format_date_en(day, month, year)


# 費用明細行，例如 "1 GUDANG FEE Rp 159,840" 或
# "4 HANDLING FEE YJE123965498 Rp 4,585,728"：項次 + 費用名稱 + (偶爾多一個
# 含數字的追蹤號碼尾巴) + Rp + 金額。用「後面緊接的字是否含數字」判斷那個字
# 是追蹤號碼還是費用名稱的一部分，避免把 "LOCAL EXPRESS CHARGE" 這種全大寫
# 費用名稱誤判成「名稱+尾碼」。金額字元類別同時收逗號、句點 (見
# _tata_clean_amount 的說明，GUDANG FEE 偶爾用句點千分位)。
_TATA_ITEM_PATTERN = re.compile(
    r"^\d+\s+(?P<desc>[A-Z][A-Z ]*?)(?:\s+(?=[A-Z0-9]*\d)[A-Z0-9]+)?\s+Rp\s+(?P<amount>[\d,.]+)\s*$",
    re.MULTILINE,
)
# "PPN 12%" 這一行是加值稅 (正確答案範本新增 VAT 欄位後，這一筆要變成
# description="PPN 12%"、amount 留空、金額改填 vat 欄位，不是普通第五筆
# 品項的 amount)。注意：這裡取代了舊版的 "DPP" 列——DPP (稽核用的課稅
# 基礎，有時候不等於 SUB-TOTAL，是 HANDLING FEE 另外乘上 11/12 算出來的
# 中間值) 新版正確答案範本已經不要求輸出，只保留真正印在帳單上的 PPN
# 金額。
# ⚠️ 2026-11-24 抽樣「PYI JANUARI 2025」(HC 開頭、REIMBURSEMENT/NON
# REIMBURSEMENT 逐項列的子版面) 發現：這種版面每筆費用 (含 PPN 這一列) 前面
# 都印著項次編號 ("4 PPN 12% Rp 39,085")，原本要求 "PPN" 緊接在行首，項次
# 編號會讓整行配不到，PPN/VAT 整筆漏抓 (含稅總額稽核因此也會跟著不一致)。
# 項次編號放寬成可有可無 (跟 _TATA_ITEM_PATTERN 同一個觀察)。
_TATA_PPN_PATTERN = re.compile(r"^(?:\d+\s+)?(?P<desc>PPN\s*\d+%)\s+Rp\s+(?P<vat>[\d,.]+)\s*$", re.MULTILINE)

# ⚠️ 2026-11-22 抽樣「YJE_TATA-辨識等級(低)」發現：TATA classic 格式還有一種
# 掃描版 (發票號碼開頭是 "HE"，例如 HE25001516)，只有單一筆「NON
# REIMBURSEMENT HANDLING FEE」費用，版面跟上面「1 GUDANG FEE Rp 159,840」
# 這種表格列完全不同 (沒有 "Rp" 緊接在金額前面)，上面的 _TATA_ITEM_PATTERN
# 配不到，原本整張發票 0 筆明細。這裡用「HANDLING FEE 後面第一個金額」當
# 退路，只有在 _TATA_ITEM_PATTERN/_TATA_PPN_PATTERN 都抓不到東西時才用
# (避免跟其他 classic 子版面衝突)。
# VAT 用印尼「DPP Nilai Lain」公式算出來 (VAT = 未稅金額 × 11%，跟 TATA A/F
# 格式同一套規則，見 _yje_tata_extract_grand_total() 的說明)，不直接相信
# OCR 讀到的 PPN/TOTAL 文字——這兩個數字常常只印在金額欄位附近、沒有緊鄰
# 的文字標籤，OCR 版面分析模式 (psm) 不同時, 讀到的位數/順序都會跑掉，用
# 公式算比用 OCR 數字可靠。
_TATA_HE_HANDLING_FEE_RE = re.compile(
    r"HANDLING\s*FEE[^\n\d]{0,20}(\d[\d., ]{2,15}\d)", re.IGNORECASE
)
# ⚠️ 2026-11-23 抽樣再發現：部分 HE 發票「HANDLING FEE」跟金額間的 OCR 雜字
# 更長 (例如 "HANDLING FEE i - ee ee 7.458.436")，上面的退路抓不到時，改抓
# "SUB-TOTAL" 後面第一個金額 (跟 HANDLING FEE 金額一定相等，單筆收據格式)。
_TATA_HE_SUBTOTAL_LABEL_RE = re.compile(
    r"SUB[- ]?TOTAL[^\n\d]{0,20}(\d[\d., ]{2,15}\d)", re.IGNORECASE
)
# ⚠️ 2026-11-24 抽樣「PYI JANUARI 2025」(HC 開頭、REIMBURSEMENT/NON
# REIMBURSEMENT 逐項列的這種子版面，目前還沒有獨立 detect，被歸進
# tata_classic) 發現：品項行是 "3 HANDLING FEE 2024006335 Rp 355,320"，
# "HANDLING FEE" 跟真正金額之間夾著一個 HAWB 參考號 (本身就是一串數字)，
# 上面 _TATA_HE_HANDLING_FEE_RE 會把參考號誤當金額 (差到幾十億，整張稽核
# 報「嚴重不一致」)。這種版面金額一定印在 "Rp" 後面，先試這個更精準的寫法
# (用 ".*?" 跳過中間不管是什麼的雜字/參考號，直接找 "Rp" 後面那個金額)，
# 找不到才退回上面兩個退路 (給完全沒有 "Rp" 字樣的版面用)。
_TATA_HE_HANDLING_FEE_RP_RE = re.compile(
    r"HANDLING\s*FEE.*?\bRp\.?\s*(\d[\d., ]{2,15}\d)", re.IGNORECASE
)


def _tata_he_clean_amount(text: Optional[str]) -> Optional[int]:
    """跟 _tata_clean_amount 一樣，但先去掉數字欄位中間混進的多餘空白
    (OCR 把直線表格框誤讀成空白，例如 '2.41 8.952')。"""
    if not text:
        return None
    return _tata_clean_amount(text.replace(" ", ""))


def _tata_he_subtotal(text: str) -> Optional[int]:
    """抓 TATA classic 掃描版 (HE 開頭發票) 的未稅金額 (HANDLING FEE 後面
    第一個金額，抓不到才退到 SUB-TOTAL 後面第一個金額)。
    ⚠️ 2026-11-24 抽樣「PYI JANUARI 2025」(HC 開頭、REIMBURSEMENT/NON
    REIMBURSEMENT 逐項列的子版面) 發現：這個函式假設 HANDLING FEE 是『唯一』
    未稅費用，但這種子版面常常還有 DECALARE/DECLARE ORIGIN FEE、GUDANG FEE
    等其他未稅費用跟 HANDLING FEE 並列，HANDLING FEE 的金額不等於未稅總額
    (會漏算其他費用，稽核不一致)。這種版面本身沒有印任何「未稅小計」標籤
    (直接從品項跳到 PPN/TOTAL)，與其用 HANDLING FEE 金額硬充未稅總額，不如
    回傳 None (不稽核未稅小計，交給含稅總額稽核 extract_grand_total 去對)。
    """
    if re.search(r"DECA?LARE\s+ORIGIN\s+FEE|GUDANG\s+FEE", text, re.IGNORECASE):
        return None
    m = (_TATA_HE_HANDLING_FEE_RP_RE.search(text)
         or _TATA_HE_HANDLING_FEE_RE.search(text)
         or _TATA_HE_SUBTOTAL_LABEL_RE.search(text))
    if not m:
        return None
    return _tata_he_clean_amount(m.group(1))


def _tata_extract_items(text: str) -> List[Dict]:
    items = []
    for m in _TATA_ITEM_PATTERN.finditer(text):
        items.append({
            "description": m.group("desc").strip(),
            "amount": _tata_clean_amount(m.group("amount")),
            "vat": None,
        })
    ppn_m = _TATA_PPN_PATTERN.search(text)
    if ppn_m:
        items.append({
            "description": ppn_m.group("desc").strip(),
            "amount": None,
            "vat": _tata_clean_amount(ppn_m.group("vat")),
        })
    if not items:
        subtotal = _tata_he_subtotal(text)
        if subtotal is not None:
            items.append({
                "description": "NON REIMBURSEMENT HANDLING FEE",
                "amount": subtotal,
                "vat": None,
            })
            items.append({
                "description": "PPN 12%",
                "amount": None,
                "vat": round(subtotal * 0.11),
            })
    return items


def parse_tata_classic(text: str) -> Dict:
    """注意：這是 multi_page 供應商，text 是『一頁』的文字。"""
    header: Dict[str, Optional[str]] = {}

    # ⚠️ 2026-11-18 抽樣 ASICS/NIKOMAS 系列掃描檔發現：OCR 偶爾把 "NO" 這個
    # 字漏掉，整行只剩 "» HC25011872"/"> HC25012424"/": HC25011872" (冒號
    # 常被 OCR 認成 ">"/"»" 這種類似符號，不固定是哪一個，"NO" 字樣也可能
    # 整個漏掉)；沒有抓到時退回找 "INVOICE" 標題後面第一個「符號 <值>」這一
    # 行 (發票號碼固定印在這個位置)。"INV Date" 後面的冒號也有同樣的 OCR
    # 誤讀，一起放寬。
    header["invoice_no"] = _search(r"(?m)^NO\s*:\s*(\S+)", text) or _search(
        r"\bINVOICE\b\s*\n+\s*[:>»]\s*(\S+)", text)
    if not header["invoice_no"]:
        # ⚠️ 2026-11-22 抽樣 HE 開頭掃描發票發現：這個子版面是雙欄排版，
        # "TO :" 跟 "No. :" 併成同一行 ("TO: PT NIKOMAS GEMILANG No. :
        # HE25001516")，發票號碼不在行首，上面兩種寫法都配不到。這裡限定
        # 一定要先看到 "TO" 才找 "No. :"，避免跟抬頭地址 "Blok B1 No. 27"
        # 的 "No." 搞混 (地址在 "TO :" 這一行之前，不會符合)。
        # ⚠️ 2026-11-23 再發現：「TO」常被 OCR 讀成小寫或混合大小寫
        # ("To:"/"to;")，且「No.」後面的冒號偶爾被讀成分號，兩個符號都放寬
        # 成 "[:;]"，"TO" 不分大小寫。
        # ⚠️ 2026-11-24 再發現："No." 的句點偶爾被 OCR 讀成逗號 ("No,  :
        # HE26001207")，句點放寬成 "[.,]"。
        # ⚠️ 2026-11-24 同一份 HE26001207 重新轉檔再發現：同一個 "No," 字樣
        # 另一次 OCR 把 "o" 讀成 "a" ("Na." )，"N" 後面那個字母也放寬成
        # "[oa]"，不只句點/逗號。
        header["invoice_no"] = _search(r"[Tt][Oo]\s*[:;].*?\bN[oa][.,]?\s*[:;]\s*(\S+)", text)
    if not header["invoice_no"]:
        # ⚠️ 2026-11-23 再發現：雙欄排版偶爾整段被拆散 ("TO:"/"Altn.:"/
        # "MAWB"/"HAWB" 幾個標籤先各自成行，值另外排在後面)，上面「TO 後面
        # 接 No.」的寫法完全配不到。退回只找「No. : <值>」本身，不要求前面
        # 先出現 TO——地址 "Blok B1 No. 27" 這種寫法後面沒有冒號/分號，不會
        # 誤配到。
        header["invoice_no"] = _search(r"\bN[oa][.,]?\s*[:;]\s*(\S+)", text)
    header["invoice_date"] = _tata_parse_date(
        _search(r"IN[VY]\s*Date\s*[:>»]\s*(\d{4}[-/]\d{1,2}[-/]\d{1,2})", text)
    )
    if not header["invoice_date"]:
        # ⚠️ 2026-11-22 抽樣 HE 開頭掃描發票發現：這個子版面的 "INV Date" 是
        # 英文月份縮寫 ("INV Date Aug 23, 2025")，沒有冒號，上面數字格式的
        # regex 配不到。
        # ⚠️ 2026-11-23 再發現："INV" 的 V 偶爾被 OCR 讀成 "Y" ("INY Date")，
        # 放寬成 "IN[VY]"。
        m = re.search(r"IN[VY]\s*Date\s*[:>»]?\s*([A-Za-z]{3})\w*\.?\s+(\d{1,2}),?\s+(\d{4})", text)
        if m:
            header["invoice_date"] = _format_date_en_from_month_name(
                m.group(2), m.group(1), m.group(3))
    # ⚠️ 2026-11-22 抽樣 HE 開頭掃描發票發現："Nama" 後面的冒號常被 OCR 讀成
    # "!"，"Nama" 本身偶爾也被讀錯 ("Numa")；這個 classic 格式固定只有 TATA
    # 自己開立 (parse_tata_classic 只處理這一種版面)，抓不到就直接退回寫死
    # 的供應商名稱，不用再放寬 regex 硬猜。
    # ⚠️ 2026-11-22 補充：原本抓到行尾 ($) 偶爾連簽名人名字一起抓進來
    # ("PT. TATA HARMONI SARANATAMA IRMA")，公司名稱其實固定只有這四個字，
    # 抓到 "SARANATAMA" 就該停了 ("HARMON." 容忍 OCR 把 "I" 讀成 "!" 之類的
    # 單字元誤讀，見 HE26000762 樣本)。
    # ⚠️ 2026-11-23 抽樣再發現："HARMON." 的萬用字元太寬，連真的讀成別的字母
    # (例如 "HARMONE") 都會配到，把這個 OCR 誤讀字原封不動輸出，讀起來根本
    # 看不出是「哈莫尼」；限定成常見 "I" 的 OCR 誤讀符號 (!/1/|/l)，不是這幾
    # 個字元就配不到，退回下面寫死的正確名稱。
    header["supplier"] = _search(
        r"Nama\s*:\s*(PT\.\s*TATA\s+HARMON[Il!1|]\s+SARANATAMA)", text
    ) or "PT TATA HARMONI SARANATAMA"
    # ⚠️ 2026-11-23 抽樣 HE 開頭掃描發票再發現："TO :" 的冒號偶爾被 OCR 讀成
    # 分號 "TO;"，冒號放寬成 "[:;]" (跟上面 invoice_no 退路同一個觀察)；"TO"
    # 本身也可能被讀成小寫或混合大小寫 ("To:")，一起放寬。
    header["consignee"] = _search(rf"[Tt][Oo]\s*[:;]\s*(.+?){_TATA_STOP}", text)
    if not header["consignee"] or re.fullmatch(r"A[lt]t?n\.?[:;]?", header["consignee"], re.IGNORECASE):
        # ⚠️ 2026-11-23 抽樣再發現：雙欄排版偶爾把 "TO:"/"Altn.:"/"MAWB"/
        # "HAWB" 幾個標籤先各自成行、值另外排在後面 (見上面 invoice_no 同一個
        # 觀察)，"TO :" 後面接到的不是收件人名稱而是下一個標籤 "Altn.:"。這個
        # 子版面的收件人固定是 NIKOMAS GEMILANG，退回直接找這個已知名稱。
        header["consignee"] = _search(r"(PT\.?\s*NIKOMAS\s*GEMILANG)", text)
    header["mbl_no"] = _search(rf"\bMAWB\s*:\s*(.+?){_TATA_STOP}", text)
    header["bl_no"] = _search(rf"\bHAWB\s*:\s*(.+?){_TATA_STOP}", text)
    header["vessel"] = _search(rf"\bFlight\s*:\s*(.+?){_TATA_STOP}", text)
    # 材積統一寫法 (見 _fmt_volume)："3 PKG / 32 KG" -> "32 KG"
    header["volume"] = _volume_from_text(_search(rf"\bQTY\s*:\s*(.+?){_TATA_STOP}", text))
    header["port_of_loading"] = _search(rf"\bORIGIN\s*:\s*(.+?){_TATA_STOP}", text)
    header["shipper"] = _tata_extract_shipper(text)

    # 注意：不能用 r"\bDate\s*:\s*..." 這種寬鬆寫法，因為同一頁最上方
    # "INV Date :2026-08-24 15:55:13" 也符合這個樣式 (字面上 "Date :" 前面
    # 剛好也有一個單字邊界)，會被誤抓成「出貨日期」；這裡用負向後顧排除
    # 緊接在 "INV " 後面的那個 "Date :"，只抓 Consignee 那一行真正的出貨
    # 日期 "Date :2026-08-16"。
    ship_date = _tata_parse_date(
        _search(r"(?<!INV )Date\s*:\s*(\d{4}-\d{1,2}-\d{1,2})", text)
    )
    if not ship_date:
        # HE 開頭掃描發票的出貨日期是 "Date : 24-Jul-25" (日-英文月份縮寫-兩位數年)，
        # 沿用既有的 _dsv_parse_date() 轉換，不重寫一份。
        m = re.search(r"(?<!INV )Date\s*:\s*(\d{1,2}-[A-Za-z]{3}-\d{2})\b", text)
        if m:
            ship_date = _dsv_parse_date(m.group(1))
    header["arrive_date"] = ship_date
    header["onboard_date"] = ship_date

    # 這種帳單沒有 Order No./目的港/貨櫃資訊，留空給 expand_to_rows() 補 N/A
    header["order_no"] = None
    header["port_of_discharge"] = None
    header["container_no"] = None

    items = _tata_extract_items(text)
    if not items:
        items = [{"description": None, "amount": None}]

    return {"header": header, "items": items}


# ---------------------------------------------------------------------------
# TATA 的第二種格式：印尼文稅務收據 (⚠️ "NOMOR INVOICE #" 排版)
# ---------------------------------------------------------------------------
#
# 這是同一家 TATA 供應商的「另一種帳單樣式」，抬頭是公司自己的印尼文格式
# 收據 (不是英文 "INVOICE" 那種)，版面、欄位名稱都跟 parse_tata_classic()
# 那份完全不同：
#   "NOMOR INVOICE # : TH20250064"、"TANGGAL : 03-01-2025"、
#   "JATUH TEMPO : 02-02-2025"、"PELANGGAN"/"DETAIL PEMBAYARAN" 左右並排、
#   "NO KETERANGAN PAJAK JUMLAH (Rp.)" 費用明細表格。
#
# 費用明細表格的排版有個陷阱：大多數費用是「項次 描述 X 金額」單行
# (例如 "2 NON REIMBURSEMENT AE - AGENCY FEE (PER AWB) X 750.000")，但
# 第一筆費用因為描述文字太長、換行排版，pdfplumber 抽出來的順序會變成
# 「描述(第一行)」→「項次 金額」(沒有 X 標記，descriptions 跟金額被拆到
# 不同行) →「描述續行(括號補充)」三行分開，例如：
#   'REIMBURSEMENT - INVOICE STORAGE PT GAPURA ANGKASA'
#   '1 1.061.202'
#   '(70125000125)'
# 所以擷取邏輯改成逐行的簡易狀態機 (_tata_receipt_extract_items())：遇到
# 「項次 描述 X 金額」單行就直接算一筆；遇到「項次 金額」(沒有 X、數字前面
# 不是描述文字) 就用「前面还没歸戶的描述行」當作這一筆的描述，並且再往後看
# 一行，如果那一行不是新項次開頭 (不是「數字 開頭」)，就當作描述的續行一併
# 併入。金額是印尼式千分位、無小數 ('1.061.202' -> 1061202，用句點而不是
# 逗號)，跟 parse_tata_classic() 的英式千分位 (逗號) 剛好相反，不要共用同
# 一個金額清理函式。
#
# 這張帳單沒有 Order No./到達日/開船日/裝卸貨港/材積/貨櫃資訊，正確答案
# 全部是 N/A，留 None 給 expand_to_rows() 補齊即可。
#
# SUPPLIER 名稱這裡直接寫死成 "PT TATA HARMONI SARANATAMA"：這份收據的
# 公司抬頭因為排版關係被拆成 "PT TATA HARMONI" / "SARANATAMA" 兩行 (中間
# 還夾著一個 logo 圖示對應的亂碼字元)，直接組字串比逐行拼接可靠。

def detect_tata_receipt(text: str) -> bool:
    return "NOMOR INVOICE" in text.upper()


def _tata_receipt_parse_date(text: Optional[str]) -> Optional[str]:
    """'03-01-2025' (DD-MM-YYYY) -> '03.01.2025'。"""
    if not text:
        return None
    m = re.match(r"(\d{1,2})-(\d{1,2})-(\d{4})\s*$", text.strip())
    if not m:
        return None
    day, month, year = m.groups()
    return _format_date_en(day, month, year)


def _tata_receipt_clean_amount(text: Optional[str]) -> Optional[int]:
    """印尼式千分位 '1.061.202' (句點千分位，無小數) -> 1061202。少數行的
    金額改用逗號千分位 (例如 '650,000'，2026-11-22 抽樣掃描版發現)，兩種
    符號都當千分位去掉。"""
    if not text:
        return None
    text = text.strip().replace(".", "").replace(",", "")
    return int(text) if text.isdigit() else None


#   "3 NON REIMBURSEMENT AE - AGENCY FEE (PER AWB) X 750.000" (含 PPN 稅率
#   標記 "X")，或
#   "2 REIMBURSEMENT - INVOICE CENTURY LOGISTICS CO.,LTD. 4.125.420" (沒有
#   "X" 標記，REIMBURSEMENT 類的費用單行時常常沒有這個標記)。
# "X" 不是每筆都有，所以設成可有可無。
# 名稱可能有單引號、分號等任何符號 (例如 "LIFT OFF 1x20'"、"INT'L"、
# "MITRA; (LIFT OFF")，所以名稱不限字元；先判斷下面的「項次 (X) 金額」行
# ⚠️ 2026-11-22 抽樣「YJE_TATA-辨識等級(低)」掃描版發現：這份表格有格線，
# OCR 常把格線讀成緊接在項次後面的 "|" (例如 "4 | NON REIMBURSEMENT...")，
# 項次數字本身也偶爾被整個讀錯成不相干的符號 (例如 "1" 讀成 "}")。項次後面
# 放寬成「數字或任何一個非文字符號」+「任意句點/空白/直線雜訊」，不要求
# 緊接著就是描述文字，否則整筆被跳過 (狀態機會把跳過的行併進下一筆描述，
# 等於整筆費用憑空消失)。同一個理由，"X" 稅率標記大小寫都要收 (OCR 常讀成
# 小寫 "x")。
#   少數行的金額用逗號千分位 (例如 "650,000"，2026-11-22 抽樣掃描版發現：
#   同一行描述裡 "Min=Rp 650,000" 也混進一個逗號數字，靠 "$" 錨定行尾、
#   非貪婪比對自然會先吃掉前面的雜訊數字，只留最後一個當金額)。
# ⚠️ 2026-11-23 抽樣「INV TATA HARMONI TH2026xxxx-THS2133xx」系列再發現：
# pdfplumber 把表格直線框認成文字 "|"，會插在行首 (項次前)、"X" 跟金額之間、
# 行尾 (金額後面)，原本只在項次前後留一點容忍 (".\s|]*")，"X" 跟金額間、
# 行尾沒有容忍，這幾種位置都放寬成可以有任意個空白/"|"。
_TATA_RECEIPT_FULL_ITEM_LINE = re.compile(
    r"^[|\s]*(?:\d+|[^\w\s])[.\s|]*(?P<desc>[A-Za-z].*?)[\s|]+(?:X[\s|]*)?(?P<amount>[\d.,]+)(?:\s+\d{1,2})?[\s|]*$",
    re.IGNORECASE,
)
# 名稱換行時的金額行：「項次 金額」或「項次 X 金額」(例如 "4 X 600.000")
# ⚠️ 2026-11-23 抽樣「INV TH20256155」再發現：金額後面偶爾黏著一個獨立、
# 跟千分位格式無關的 1~2 位雜訊數字 (例如 "x 714.000 4"，金額本身是正常的
# 句點千分位格式，後面多一個孤立的 "4")。原本金額一定要是行尾最後一組數字
# (錨定 "$")，會整個誤抓成那個雜訊數字 ("4")，正確金額反而被當成描述的一
# 部分漏掉。加一個「可有可無、前面有空白的 1~2 位數字」尾段，讓正規的金額
# 本身 (有千分位符號、位數較多) 優先比對到，雜訊留給這個新尾段吸收掉。
_TATA_RECEIPT_NUM_AMOUNT_ONLY_LINE = re.compile(
    r"^[|\s]*(?:\d+|[^\w\s])[.\s|]*(?:X[\s|]*)?(?P<amount>[\d.,]+)(?:\s+\d{1,2})?[\s|]*$", re.IGNORECASE)

# ⚠️ 2026-11-23 抽樣再發現："Subtotal" 常被 OCR 讀成 "Subsotal"/"Suptatal"/
# "Supiotal" 等 (B/P、T/I、O/A 互相誤讀)，但這些誤讀版本都還是「SU + 任意 3
# 字元 + TAL」共 8 個字元；用這個寬鬆形狀取代寫死的 "Subtotal"，才抓得到表格
# 結尾、不會把 Subtotal 這一行誤判成一筆費用明細 (金額會整張發票雙重計算)。
_TATA_RECEIPT_SUBTOTAL_TOKEN_RE = re.compile(r"\bSU\w{3}TAL\b", re.IGNORECASE)


def _tata_receipt_extract_items(text: str) -> List[Dict]:
    """逐行狀態機擷取費用明細，見上面區塊註解說明「第一筆換行排版」的
    特殊處理方式。只在 "KETERANGAN...JUMLAH" 表頭跟 "PESAN"/"Subtotal"
    之間的區塊裡找，避免抓到表格外其他也剛好符合格式的雜訊行。
    ⚠️ 2026-11-23 抽樣再發現兩個邊界問題：
    (1) 表頭 "KETERANGAN PAJAK JUMLAH" 三個字之間偶爾被 OCR 塞進雜字 (例如
        "PAJAK ! JUMLAH")，原本要求純空白 (\\s+) 會配不到，整段表頭失效，
        連帶把表格前面的發票抬頭/地址都當成一筆費用 (金額變成無意義的 1)。
        字之間的分隔放寬成任意非英數字元。
    (2) "Subtotal" (含上面誤讀版本) 常常跟其他雜字黏在同一行 (例如 "MAWB:
        738-05318423 | Subsotal 7,228,082")，不是獨佔一行開頭，原本要求
        行首就不會比對到，表格結尾值測失敗、整份文字 (含表格外雜訊) 都被
        當成擷取範圍。改成只要這一行「含有」結尾字樣就視為表格結束，不要求
        在行首。
    (3) 2026-11-26 抽樣 TH20261752/TH20262414 發現：品項太多時，費用明細表格
        會跨兩個實體頁 (這是 multi_page 供應商，一次只收到『一頁』文字)——
        表頭 "KETERANGAN...JUMLAH" 印在第 1 頁，表尾 "PESAN"/"Subtotal" 卻在
        第 2 頁才出現。原本「表頭+表尾都要在同一頁文字裡才算抓到範圍」，抓
        不到表尾就整頁 (含表頭上方的公司地址/收件人/銀行資訊) 都當成擷取
        範圍，結果第 1 筆品項 (金額跟描述分行印刷時) 把這些雜訊全部併進
        description。改成：先找表頭，找到了就只取「表頭之後到頁尾」(不取
        表頭之前)；表尾沒在這頁出現時就用到頁尾為止，不要整頁都算。表頭
        找不到 (純接續頁，沒有表頭也沒有雜訊可以誤併) 才維持原來的整頁。
    """
    header_m = re.search(
        r"KETERANGAN[^A-Za-z0-9]{0,3}PAJAK[^A-Za-z0-9]{0,3}JUMLAH.*?\n",
        text, re.IGNORECASE,
    )
    if header_m:
        after_header = text[header_m.end():]
        end_m = re.search(
            r"\n[^\n]*?(?:PESAN|" + _TATA_RECEIPT_SUBTOTAL_TOKEN_RE.pattern + r")",
            after_header, re.DOTALL | re.IGNORECASE,
        )
        block = after_header[:end_m.start()] if end_m else after_header
    else:
        block = text

    lines = block.split("\n")
    items: List[Dict] = []
    pending: List[str] = []
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line:
            i += 1
            continue
        if _TATA_RECEIPT_SUBTOTAL_TOKEN_RE.search(line) or "PESAN" in line.upper():
            break
        m_num_only = _TATA_RECEIPT_NUM_AMOUNT_ONLY_LINE.match(line)
        m_full = None if m_num_only else _TATA_RECEIPT_FULL_ITEM_LINE.match(line)
        if m_full:
            items.append({
                # 描述結尾可能黏到表格格線 OCR 殘字 ("|")，見上面 regex 放寬的說明。
                "description": m_full.group("desc").strip().rstrip("|").strip(),
                "amount": _tata_receipt_clean_amount(m_full.group("amount")),
            })
            pending = []
        elif m_num_only:
            desc = " ".join(pending).strip()
            pending = []
            if i + 1 < len(lines):
                nxt = lines[i + 1].strip()
                if nxt and not re.match(r"^\d+\s", nxt):
                    desc = f"{desc} {nxt}".strip()
                    i += 1
            items.append({
                "description": desc,
                "amount": _tata_receipt_clean_amount(m_num_only.group("amount")),
            })
        else:
            pending.append(line)
        i += 1
    return items


#   "SHIP : CHAEI YANG VN CO LTD\nNO,BC: ..." (單獨一行，名稱後面直接換行)，
#   或 "SHIP:BAIKSAN CO.,LTD. Bayar Diterima\nKOREA Sisa Tagihan: ..." (沒有
#   空格、而且因為跟右欄的「Bayar Diterima」排版擠在同一行，名稱後面要在
#   遇到 "Bayar" 這個右欄標籤字樣時就停止，不要吃到右欄文字；下一行的國家
#   名稱 "KOREA" 是收件地點，不屬於 Shipper，不要抓)。
# ⚠️ 右欄緊鄰的標籤字樣不只 "Bayar"：有些帳單版面是 "SHIP:xxx Total
# 9.269.986" (右欄印的是 "Total" 不是 "Bayar")，兩種都要能停止擷取，不要
# 把右欄文字併進 Shipper 名稱裡。
_TATA_RECEIPT_SHIP_PATTERN = r"SHIP\s*:\s*(.+?)(?:\s+(?:Bayar|Total)\b|\s*\n)"

# Volume/材積：帳單上沒有專屬標籤，是獨立一行印著「數量代碼/重量KG(S)」的
# 格式 (例如 "7PK/26KGS"、"1PK/17KGS"、"7BG/132KGS"、"3CTN/109KG"、
# "7PKG/117KG"——單位有時候是 "KG" 沒有尾巴的 "S"，兩種都要吃)，這一行在
# 版面上的上下位置會因為有沒有船名/航班資訊而不同 (有時緊接在 "11.0%:"
# 之後、有時緊接在 "Total:" 之後)，所以不用位置判斷，直接用格式本身 (數字
# +英文代碼+ "/" + 數字 + "KG"/"KGS"，獨佔一整行) 掃描整份文字找。
_TATA_RECEIPT_VOLUME_RE = re.compile(r"(?m)^(\d+[A-Za-z]+/\d+\s*[Kk][Gg][Ss]?)\s*$")

# PPN 稅金行：跟 parse_tata_classic() 的 "PPN 12% Rp xxx" 格式不同，這種
# 帳單印成 "PPN 12% 12.645" (沒有 "Rp" 前綴，金額是印尼式千分位、無小數)，
# 而且這一行印在費用明細表格 ("KETERANGAN...JUMLAH" 到 "Subtotal" 之間)
# 外面 (緊接在 Subtotal 後面)，所以不能跟 _tata_receipt_extract_items() 共用
# 同一個擷取範圍，要另外對整份文字單獨搜尋。百分比動態抓出來組字串 (不要
# 寫死 12%，避免哪張帳單稅率不同時字串對不上，跟 TRANS_DAYA_PRIMA/APL 的
# VAT 費用名稱慣例一致)。
#
# ⚠️ 版面陷阱：有些帳單因為沒有另一行獨立印「11.0%:」這個利率小標籤 (跟
# Volume 那一行搶同一個位置)，導致這個小標籤被擠到 PPN 這一行裡面、夾在
# 百分比跟金額中間，變成 "PPN 12% 11.0% 331.458" 這種三個數字的格式，真正
# 的金額是「最後」那個數字，不是中間那個 "11.0" (那只是利率小標籤被誤排
# 進來，不是金額)。用一個可有可無的 "NN.N%" 群組吃掉這個小標籤，確保金額
# 一定抓到行尾真正的數字。
#   掃描版「FLT/DT:...09.04.2026 PPN 12% 11.0% 575.190」把左欄資訊跟 PPN
#   併成同一行 (2026-11-22 抽樣發現)，"PPN" 不一定在行首，拿掉 "^" 錨點，
#   只靠 "$" 錨定行尾確保抓到的是這一行真正結尾的稅額數字。
_TATA_RECEIPT_PPN_RE = re.compile(
    r"(?m)\bPPN\s*(?P<pct>\d+)%\s+(?:\d+\.\d+%\s+)?(?P<vat>[\d.]+)\s*$"
)


def parse_tata_receipt(text: str) -> Dict:
    """注意：這是 multi_page 供應商，text 是『一頁』的文字。"""
    header: Dict[str, Optional[str]] = {}

    # ⚠️ 2026-11-18 抽樣「YJE_TATA-辨識等級(低)」掃描檔發現：OCR 偶爾把
    # "NOMOR INVOICE # :"/"TANGGAL :" 的冒號漏掉 (例如 "NOMOR INVOICE #
    # TH20250032"、"TANGGAL 02-01-2025")，原本冒號是必填，整個抓不到值。
    # 改成冒號可有可無。
    # ⚠️ 2026-11-22 抽樣掃描版補充：冒號偶爾被 OCR 讀成「»」這種符號 (不是
    # 遺漏，是讀成別的符號，原本的 ":?" 吃不到)，符號跟真正的值之間還有空白
    # 隔開；另外值前面偶爾會多出一個不相干的雜訊數字 (例如 "» 7TH20261819"，
    # 正確應該是 "TH20261819")，抓到之後再把這種「數字直接接兩個大寫字母」
    # 的雜訊前綴去掉。
    header["invoice_no"] = _search(
        r"NOMOR\s*INVOICE\s*#\s*(?:[^\w\s]+\s+)?(\S+)", text
    )
    if header["invoice_no"]:
        header["invoice_no"] = re.sub(r"^\d+(?=[A-Z]{2})", "", header["invoice_no"])
    header["invoice_date"] = _tata_receipt_parse_date(
        _search(r"TANGGAL\s*:?\s*(\d{1,2}-\d{1,2}-\d{4})", text)
    )
    header["supplier"] = "PT TATA HARMONI SARANATAMA"
    # 掃描版 "PELANGGAN" 跟值之間偶爾多一行空白、值前面偶爾多一個表格格線
    # 殘字 "|" (2026-11-22 抽樣發現)，放寬可有可無。
    header["consignee"] = _search(
        r"PELANGGAN\s*\n\s*\|?\s*(.+?)\s+DETAIL\s*PEMBAYARAN", text)
    # ⚠️ 2026-10 修正：MAWB:/HAWB: 後面的值可能帶空格 (例如 "738-5567 8873")，
    # 原本用 \S+ 只抓到第一個空白前的片段，改成抓到整行結尾才不會截斷。
    # ⚠️ 2026-11-22 掃描版補充：MAWB 的值跟右欄 "Subtotal ..." 併成同一行
    # OCR 輸出，遇到這個右欄標籤就要先停，不能抓到換行才停。
    header["bl_no"] = _search(r"\bHAWB\s*:\s*(.+?)(?:\s+Subtotal\b|\n)", text)
    header["mbl_no"] = _search(r"\bMAWB\s*:\s*(.+?)(?:\s+Subtotal\b|\n)", text)
    header["vessel"] = _search(r"FLT\s*/\s*DT\s*:\s*([^/\n]+)/", text)
    # ⚠️ 2026-10 新增：這次使用者提供的新樣本帳單上其實有印 Shipper (SHIP :)
    # 跟材積 (獨立一行的 qty/weight)，舊版完全沒有擷取、一律留空；這兩個
    # 欄位整張發票只有一個值，不分品項 (不像 TATA A/F 格式逐行各自不同)。
    header["shipper"] = _search(_TATA_RECEIPT_SHIP_PATTERN, text)
    _volume_m = _TATA_RECEIPT_VOLUME_RE.search(text)
    # 材積統一寫法 (見 _fmt_volume)："3CTN/109KG" -> "109 KG"
    header["volume"] = _volume_from_text(_volume_m.group(1).strip()) if _volume_m else None

    # 海運 (使用者提示，例如 SC2608-1058)：表格下方印 "HB/L:" "MB/L:"
    # "SHIPPER:" "ORIGIN:" "VESSEL: ... Total 43.332.814" (右欄 Total 擠在同一行)
    # 與每櫃一行的 "FCL 1x20': EGHU3354377"
    header["bl_no"] = header["bl_no"] or _search(r"\bHB/L\s*:\s*(.+?)\s*\n", text)
    header["mbl_no"] = header["mbl_no"] or _search(r"\bMB/L\s*:\s*(.+?)\s*\n", text)
    header["shipper"] = header["shipper"] or _search(
        r"\bSHIPPER\s*:\s*(.+?)(?:\s+(?:Bayar|Total)\b|\s*\n)", text)
    header["vessel"] = header["vessel"] or _search(
        r"\bVESSEL\s*:\s*(.+?)(?:\s+(?:Bayar|Total)\b|\s*\n)", text)
    header["port_of_loading"] = _search(
        r"\bORIGIN\s*:\s*(.+?)(?:\s+(?:Bayar|Total)\b|\s*\n)", text)
    containers = re.findall(r"(?m)^\s*(?:FCL|LCL)\s+[^:\n]*:\s*([A-Z]{4}\d{7})", text)
    header["container_no"] = ", ".join(containers) or None

    # 這種帳單沒有 Order No./到達日/開船日/目的港，留空給 expand_to_rows() 補 N/A
    header["order_no"] = None
    header["arrive_date"] = None
    header["onboard_date"] = None
    header["port_of_discharge"] = None

    items = _tata_receipt_extract_items(text)

    # PPN 稅金：整張帳單只有一個稅額 (不是逐筆品項各自的稅額)，獨立附加
    # 成一筆「只有 description/vat」的 item，展開成獨立一列，Order No. 等
    # 其他抬頭欄位留 None 讓 expand_to_rows() 補 N/A。
    # ⚠️ 2026-11-24 抽樣 TH20250865 發現：這張發票分兩個實體頁，第 2 頁是
    # 出貨資訊/PPN 小結頁，沒有費用明細表 (KETERANGAN...JUMLAH)，
    # _tata_receipt_extract_items() 在這頁回傳空列表。原本「抓不到品項就補
    # 一筆全 N/A 佔位列」的判斷在 PPN 加進來之前就做了，造成這頁多出一筆
    # 沒意義的空列 (Description/AMOUNT 都是 N/A)，PPN 才是這頁真正要保留的
    # 一筆。改成先加 PPN，確認「連 PPN 都沒有」才補佔位列。
    _ppn_m = _TATA_RECEIPT_PPN_RE.search(text)
    if _ppn_m:
        items.append({
            "description": f"PPN {_ppn_m.group('pct')}%",
            "amount": None,
            "vat": _tata_receipt_clean_amount(_ppn_m.group("vat")),
        })
    if not items:
        items = [{"description": None, "amount": None}]

    return {"header": header, "items": items}


# ---------------------------------------------------------------------------
# TATA 的第三種格式：A/F 空運費率明細表 (⚠️ "Kurs 1 USD" 排版，一行一筆貨物)
# ---------------------------------------------------------------------------
#
# 這是同一家 TATA 供應商的「第三種帳單樣式」：空運 (Air Freight) 費率
# 明細表，整張發票是『一行一筆貨物』的表格，欄位是
# "NO DATE Shipper Country ATTN HAWB Qty WEIGHT Kurs 1 USD A/F PPn 12% tati"，
# 跟 parse_tata_classic()（單筆發票、抬頭式欄位 MAWB:/HAWB:/Flight: 等）、
# parse_tata_receipt()（印尼文稅務收據 NOMOR INVOICE 排版）完全不同：
#   - 每一行自己帶著 Shipper/HAWB/重量/金額(A/F)/VAT(PPn 12%)，正確答案的
#     Description 欄位固定填表頭欄位名稱本身的字面 "A/F"，Amount 欄位是
#     這一行的 A/F 金額、VAT 欄位是這一行的 PPn 12% 金額、Shipper 欄位是
#     這一行自己的託運人名稱（不是整張發票共用一個，每一列各自覆蓋，用法
#     跟 PANCARAN/PT. TRANS DAYA PRIMA 的「每筆品項自帶抬頭欄位覆寫」一樣）。
#     Volume 欄位填這一行的 WEIGHT 換算成 "數字 kgs" 字串 (去除多餘的小數
#     尾零，例如 '4,00 kgs' -> '4 kgs'、'12,50 kgs' -> '12.5 kgs')。
#   - ⚠️ 兩欄並排版面陷阱：Shipper/Country 兩個欄位常常其中一個換行，而且
#     pdfplumber 抽出來的順序是「換行的上半段先印在這一行『前面』、下半段
#     印在這一行『後面』」(不是單純往下接一行)，例如：
#       'SINCETECH (FUJIAN) TECHNOLOGY CO'          <- Shipper 上半段 (前)
#       '3 4/Aug/25 CHINA RZR RONG YJE...'          <- 本行本體 (中間只剩 Country)
#       'LTD'                                        <- Shipper 下半段 (後)
#     或是 Country 換行而 Shipper 完整印在本行：
#       'HONG'                                       <- Country 上半段 (前)
#       '2 1/Aug/25 BILLION BASE INTL CO LTD RZR...' <- 本行本體 (Shipper 完整)
#       'KONG'                                        <- Country 下半段 (後)
#     判斷方式：先用已知國家字樣清單 (_TATA_AF_KNOWN_COUNTRIES) 檢查本行主
#     體裡「日期跟 ATTN 之間」的文字 (mid)：
#       (a) mid 整段剛好就是一個已知國家名稱 -> Shipper 是空的，要去抓前後
#           兩行拼回來 (Country 已經在本行裡了，不用管前後行)。
#       (b) mid 結尾找不到任何已知國家名稱 -> Shipper 整段就是 mid 本身，
#           前後兩行是 Country 的換行殘字 (不需要輸出，直接丟棄但要消耗掉
#           這兩行，避免被鄰居那一筆誤吃)。
#       (c) mid 結尾剛好是已知國家名稱、前面還有剩餘文字 -> 單行沒有換行，
#           Shipper 就是去掉國家字樣後的剩餘文字，不要去動前後行。
#   - ⚠️ 已知的雜訊列陷阱：帳單第一筆資料列有時候會混入一筆完全不合理的
#     雜訊資料 (日期離譜 (例如 '1/Oct/19'，跟發票本身的月份 2025/08 完全
#     對不上)、匯率離譜偏低 (例如 'Rp 440'，印尼盾兌美元匯率正常絕對遠高於
#     1000))，這種列不是真正的貨運項目，是帳單製作過程殘留的錯誤資料，正確
#     答案把它整筆排除。這裡用「匯率 (Kurs) 數值是否小於 1000」當判斷依據
#     (比用日期更穩定、不受帳期月份影響)：Kurs < 1000 直接跳過該列，不計入
#     items。
#   - 金額 (A/F) 是印尼式千分位、無小數 ('1.716.000' -> 1716000)；VAT
#     (PPn 12%) 是印尼式千分位 + 逗號小數 ('167.475,7' -> 167475.7)。
#   - SUPPLIER 固定抓發票最下方 "Nama :" 那一行 (跟 parse_tata_classic() 一
#     樣的慣例，但這份帳單的 "Nama :" 後面沒有 "PT." 的句點，是 "PT " 沒有
#     句點，所以不能照抄 classic 版的 regex，要放寬成不要求句點)。
#   - CONSIGNEE 抓 "To :" 那一行，但帳單上寫的是
#     "PT POU CHEN INDONESIA ( ASICS)"，正確答案只要 "PT POU CHEN
#     INDONESIA"，後面的括號備註 "( ASICS)" 要去掉。
#   - ⚠️ 稽核機制 (使用者規定，見 ASWER Excel 說明)：
#       A/F 運費總額 + VAT 12% (FREIGHT ONLY) = TOTAL AMOUNT，100 IDR 以內都不算錯誤。
#     對應實作：extract_total 抓 "A/F" 小計行、extract_grand_total 抓 "TOTAL AMOUNT"。
#     容許誤差 100 IDR 是所有印尼供應商的共同規則 (見 extract_utils audit_tolerance())。
#     帳單的 VAT 是 DPP × 12%，DPP = A/F × 11/12 (印尼 DPP Nilai Lain)，
#     所以逐列 VAT 其實是 A/F 的 11%，這是帳單本身的算法，不是擷取錯誤。
#     第 1 列 "1/Oct/19" (匯率 440) 不在小計內，已被上面的 Kurs < 1000 規則排除。
#   - ⚠️ 2026-10 補充：ON BOARD DATE/B/L NO./啟運港 其實每一筆品項各自有自
#     己的值 (就是每行自己的 DATE/HAWB/Country 欄位)，不是整張發票共用、也
#     不是真的沒有 —— 這點最初的樣本 (sample7) 剛好只有一張發票、沒機會注意
#     到跟 Order No./Arrive Date/MBL NO./目的港/船名/貨櫃號碼這些「真的沒有
#     對應資訊」的欄位混在一起看待。所以 onboard_date 要用品項自己的 DATE
#     欄位 (例如 '31/Jul/25' -> '31 Jul 2025')、bl_no 用品項自己的 HAWB 欄位
#     (例如 'YJE123808864')、port_of_loading 用品項自己的 Country 欄位 (例如
#     'CHINA'/'HONG KONG'/'VIETNAM'/'TAIWAN')，在每筆 item dict 裡用
#     HEADER_FIELD_CODES 覆寫的慣例各自帶上這三個 key (見
#     _tata_af_extract_items())，不要固定留 None。Order No./MBL NO./目的港/
#     船名/貨櫃號碼這幾個欄位帳單上真的沒有對應資訊，維持留 None 給
#     expand_to_rows() 補 N/A。

def detect_tata_af(text: str) -> bool:
    """用表頭唯一的 'Kurs 1 USD' 字樣辨識，不會跟 classic/receipt 兩種
    TATA 格式或 YJE 衝突。"""
    return "KURS 1 USD" in text.upper()


# ⚠️ 2026-11-23 抽樣「NIKOMAS AGUSTUS/JANUARI 2026」(A/F 格式掃描版) 發現：
# 掃描品質太差時，表格框線的 OCR 雜字常直接黏在項次編號前面 (例如
# "pa 17/Apr/26"、"poe 17/Apr/26")，原本要求行首就是項次數字或日期本身
# (用 re.match + "^")，這幾筆整行配不到、整筆消失。項次編號本來就沒有輸出
# 到任何欄位 (純粹比對用)，所以拿掉 "no" 群組跟 "^" 錨點，改用 re.search()
# 找「日期開始到行尾」這一段，行首雜字不管多亂都不影響——反正真正辨別一筆
# 品項的是後面「kgs...金額...VAT」這段很獨特的結構，不會誤配到其他無關的行。
#
# 同一批樣本也發現 Kurs (匯率) 那一欄常常整個被 OCR 漏讀 (例如 "6,00 kgs|
# 975.384 107.292,2"，"kgs" 後面直接接金額，沒有 "Rp <匯率>" 這一段)，
# Kurs 本身不輸出到任何欄位 (只用來判斷雜訊列跟 PYI 的 GUDANG/DECLARE
# 公式)，所以整段改成可有可無；"kgs" 後面也可能黏著表格框線殘字 "|"，一併
# 放寬容忍。
_TATA_AF_ITEM_LINE_RE = re.compile(
    r"(?P<date>\d{1,2}/(?:[A-Za-z]{3}|\d{1,2})/\d{2,4})\s*(?P<mid>.*?)\s*"
    r"(?P<attn>[A-Z]+\s+RONG|[A-Z0-9-]+(?:\s*\([A-Z0-9]+\))?)\s+(?P<hawb>\S+)\s+(?P<qty>\d+)\s*(?:PKGS\s+)?"
    r"(?P<weight>[\d,]+)\s*kgs[|\s]*(?:Rp\s+(?P<kurs>[\d.]+)[|\s]+)?"
    r"(?:Rp\s+(?P<fee1>[\d.]+)\s+)?(?:Rp\s+(?P<fee2>[\d.]+)\s+)?"
    r"(?P<amount>[\d.]+)\s+"
    r"(?P<vat>[\d.,]+)(?:\s+(?P<declare>[\d.,]+|-))?\s*$"
)
# ⚠️ 2026-10 補充：mid 跟 attn 之間原本要求至少一個空白 (\s+)，但有些品項
# 整個 Shipper/Country 都被拆到前後兩行、本行本體剩下 "DATE RZR RONG ..."
# 這種「日期跟 ATTN 之間只剩一個空白」的極端情況 (例如 HC25013192 第 3 筆
# "3 28/Jul/25 RZR RONG YJE123807268 ...")，要求至少一個空白會讓這整行配不
# 上 regex、整筆品項直接憑空消失 (比錯誤拆欄更嚴重)。改成 \s* 讓 mid 可以
# 為空字串時兩個分隔空白共用同一個空白字元，不會因此漏掉整筆資料。
#
# ⚠️ 2026-11-16 抽樣 ASICS 系列補充：ATTN 偶爾寫成含括號/連字號的格式
# (例如 "PCI-SB (B0EK)")，不是單純全大寫單字，也不是 "XXX RONG" 兩個字，
# 原本的 attn 字元類別只收全大寫字母，抓不到這種格式、整筆品項消失 (例如
# HC25010969 第 6 筆)。改成同時收數字跟連字號、後面可選一段括號備註。
#
# ⚠️ 2026-11-16 抽樣 NIKOMAS 系列補充：NIKE 品牌的明細行，VAT 後面多一欄
# "DECLARE" 金額 (= 該筆 Kurs 匯率 × 固定 USD 5.35，會算進 TOTAL AMOUNT，
# 但不算進 A/F 小計、也不計稅，見 _tata_af_extract_items() 的說明)，原本
# 的規則要求 VAT 後面就是行尾，這一欄多出來的數字讓整行比對失敗、整筆品項
# 消失。改成這欄可有可無 (declare)，有抓到的話另外輸出成一筆獨立品項；這欄
# 偶爾印成 "-" (沒有 DECLARE 金額)，一樣要吃掉這個字元，不然行尾比對失敗。
#
# ⚠️ 2026-11-16 抽樣 NIKOMAS 系列已知限制：ATTN 偶爾是兩個單字的人名
# (例如 "ND TSAI"，不是 "XXX RONG" 這種固定字尾)。試過放寬 attn 吃兩個單字，
# 會連帶誤吃到其他供應商既有樣本的 Shipper/Country 多字名稱 (迴歸測試退步，
# 已改回)，所以沒有收這個寬鬆選項。這種兩字人名目前仍會讓 mid 多吃一個字，
# 使得這一筆的 Shipper 多一個字、Port of Loading 抓不到 (變成 N/A)，但
# Description/AMOUNT/VAT 這些主要欄位不受影響，仍然正確。
#
# ⚠️ 2026-11-17 抽樣 ASICS MARET 2025 補充：少數品項沒有 "PKGS" 字樣 (例如
# "5 3/Mar/25 ASIATAN INTERNATIONAL LIMITED LENI IDEX13702 1 23,00 kgs Rp
# 16.800 2.820.720 310.279,2"，QTY 後面直接接重量，沒有 "PKGS")，原本
# "PKGS" 是必填字樣，這一筆會整筆消失。改成 "PKGS" 可有可無。
#
# ⚠️ 2026-11-17 抽樣 NIKOMAS JAN 2025 補充：少數品項的 DATE 欄用
# "DD/MM/YYYY" 數字月份 (例如 "04/01/2025")，不是 "DD/Mon/YY" 英文月份縮寫
# (這張帳單其他品項都是 "DD/Mon/YY"，同一張帳單兩種格式混用)；而且日期跟
# Shipper 之間偶爾沒有空白 ("04/01/2025DUKSUNG...")。原本日期格式只認
# "DD/Mon/YY"、日期跟 mid 之間要求至少一個空白，這兩個條件任一不符就會讓
# 整筆品項消失。改成日期格式兩種都接受，日期跟 mid 之間的空白也放寬成可有
# 可無 (呼叫 _tata_af_parse_item_date() 轉換時兩種格式都支援，見該函式)。
#
# ⚠️ 2026-11-17 抽樣 NIKOMAS JAN 2025 補充：少數品項開頭沒有項次編號
# (例如 "8/Jan/25 TAIWAN 2024006452 1 PKGS 1,50 kgs Rp 16.475 177.930
# 19.572,3 88.141"，直接從日期開始，沒有 "3 " 這種項次)。原本項次編號是
# 必填，這種列會整筆消失。改成項次編號可有可無 (不影響輸出，這個欄位本來
# 就沒有對應到任何標準欄位)。
#
# ⚠️ 2026-11-17 抽樣 NIKOMAS JUNI 2026 已知限制：極少數品項完全沒有 HAWB
# (例如 "5 21/May/26 TAIWAN 1 PKGS 7,50 kgs Rp 17.719 1.063.140 116.945,4
# 94.796"，Country 後面直接接 QTY，中間沒有 HAWB 欄)。HAWB 目前是必填
# 欄位，這種列仍會整筆消失；樣本目前只看到 1 筆，先不處理 (avoid 放寬
# HAWB 必填造成其他列誤判)。
#
# ⚠️ 2026-11-17 抽樣 PYI 系列補充：PYI 的表頭多兩欄「GUDANG FEE」「DECLARE
# ORIGIN FEE」(表頭印成兩行 "GUDANG DECLARE" / "MSA ORGIN FEE"，位置被拆
# 開)，欄位值印在 Kurs 跟 A/F 金額之間，各自前面都有 "Rp"，兩欄都是選填
# (0、1 或 2 個都可能出現)：
#   - 都沒有："...Rp 17.719 4.252.560 467.781,6" (直接 kurs -> amount)
#   - 只有一個："...Rp 18.141 Rp 97.054 943.332 103.766,5"
#   - 兩個都有："...Rp 18.141 Rp 13.486 Rp 97.054 798.204 87.802,4"
# 兩欄不會算進 A/F 小計 (DPP 的計算基礎)，但都會加進 TOTAL AMOUNT：
# TOTAL AMOUNT = A/F + GUDANG FEE + DECLARE ORIGIN FEE + VAT12%。
# 只有一個值時無法直接從位置判斷是哪一欄，用「是否等於 Kurs × 5.35 (容許
# 四捨五入誤差 1)」判斷：符合公式的是 DECLARE ORIGIN FEE (跟 NIKOMAS 的
# DECLARE 同一個算法)，不符合的是 GUDANG FEE (帳單本身金額，沒有固定公式)。
# 兩欄分別獨立成一筆品項，amount 留空、金額放 vat 欄 (理由跟 DECLARE 一樣，
# 見 _tata_af_extract_items() 原本的 DECLARE 說明：這樣不會被算進 A/F 小計，
# 但會被算進含稅總額)。

# 已知的國家字樣清單 (多字的排在前面，優先比對)：目前樣本出現這四種，
# 之後遇到新國家字樣再加進來即可。
_TATA_AF_KNOWN_COUNTRIES = ["HONG KONG", "CHINA", "VIETNAM", "TAIWAN", "ANGUILLA"]

# 本行主體以外、不該被誤當成 Shipper/Country 換行殘字的行首字樣 (帳單下方
# 小計/備註/銀行資訊區塊)。
_TATA_AF_SKIP_LINE_PREFIXES = (
    "A/F", "DPP", "VAT", "TOTAL", "Terbilang", "Note", "REVISI",
    "PER ALL", "PAYBLE", "BANK", "Branch", "Address", "Swift", "Account", "Nama",
)


def _tata_af_strip_country_suffix(mid: str):
    """mid 結尾若是已知國家名稱，回傳 (去掉國家字樣後的剩餘文字, 國家字樣)；
    完全找不到就回傳 (mid 原樣去空白, None)。"""
    stripped = mid.strip()
    upper = stripped.upper()
    for country in _TATA_AF_KNOWN_COUNTRIES:
        if upper == country:
            return "", country
        if upper.endswith(" " + country):
            return stripped[: -(len(country) + 1)].strip(), country
    return stripped, None


# "HONG KONG" 換行時常被拆成「HONG」「KONG」兩個單字分居前後兩行 (見下面
# _tata_af_split_wrapped_line())，這兩個單字本身不是任何其他已知國家字樣的
# 前/後綴，不會跟 CHINA/VIETNAM/TAIWAN 誤判。
_TATA_AF_COUNTRY_WORD_FRAGMENTS = {"HONG", "KONG"}


def _tata_af_split_wrapped_line(line: str):
    """把一行『換行殘字』(Shipper 續行或 Country 續行，或兩者黏在同一行)
    拆成 (這一行裡屬於 Shipper 的部分, 這一行裡屬於 Country 的部分或
    None)。例如 'HONGKONG HONGYANG WEAVING HONG' -> ('HONGKONG HONGYANG
    WEAVING', 'HONG')；純粹的 'KONG' -> ('', 'KONG')；完全沒有國家字樣的
    'STRING CO LIMITED KONG' 裡的 'KONG' 一樣會被拆開 -> ('STRING CO
    LIMITED', 'KONG')。"""
    stripped = line.strip()
    if not stripped:
        return "", None
    upper = stripped.upper()
    for country in _TATA_AF_KNOWN_COUNTRIES:
        if upper == country:
            return "", country
        if upper.endswith(" " + country):
            return stripped[: -(len(country) + 1)].strip(), country
    tokens = stripped.split()
    if tokens and tokens[-1].upper() in _TATA_AF_COUNTRY_WORD_FRAGMENTS:
        return " ".join(tokens[:-1]).strip(), tokens[-1].upper()
    return stripped, None


def _tata_af_clean_amount(text: Optional[str]) -> Optional[int]:
    """印尼式千分位、無小數 '1.716.000' -> 1716000。"""
    if not text:
        return None
    text = text.strip().replace(".", "")
    return int(text) if text.isdigit() else None


# ⚠️ 2026-11-16 抽樣 NIKOMAS 系列發現：表格下方 "A/F"/"TOTAL AMOUNT" 這兩行
# 小計，金額數字常被切成兩三段、中間多一個空白 (例如 "A/F 1 9.205.642" 其實
# 是 19.205.642、"TOTAL AMOUNT 1 6 .754.577" 其實是 16.754.577)，推測是帳單
# PDF 排版造成的字元斷行假象，不是真的有空白。斷點位置不固定 (有時緊接數
# 字、有時緊接句點)，所以不特定切法，直接把這一行「標籤後面所有數字/句點/
# 逗號/空白」整段抓下來，再把空白去掉重新拼回完整數字。只限同一行內
# (字元類別不含 \n)，不會跨行誤吃到下一行 (例如 DPP) 的數字。
def _tata_af_total_line(text: str, label: str) -> Optional[int]:
    """抓 '^<label>\\s+<數字(可能被空白切斷)>$' 這一行，去掉內部空白後清成整數。"""
    m = re.search(rf"^{re.escape(label)}[ \t]+(?P<raw>[\d.,\t ]+)$", text, re.MULTILINE)
    if not m:
        return None
    raw = "".join(m.group("raw").split())
    return _tata_af_clean_amount(raw)


# ⚠️ 2026-11-17 抽樣 ASICS AGUSTUS 2026 發現：同一個斷字假象也會發生在
# "No. :" 發票號碼這一行，例如 "No. : H C2608-2462" 其實是 "HC2608-2462"
# (第一個字元被空白隔開)，不只會發生在 A/F/TOTAL AMOUNT 這兩個數字小計行。
# 原本的 "No\.\s*:\s*(\S+)" 只抓到空白前的 "H"，整張發票號碼都錯，連帶讓
# 同一份 PDF 裡本來各自獨立的發票被錯誤分組、稽核金額全部加在一起。這裡
# 一樣用「整行抓下來、去掉內部空白重新拼回」的做法，不限定只有數字。
_TATA_AF_LINE_STOP_WORDS = {"TELP", "ATTN", "MAWB", "HAWB", "FLIGHT", "CONSIGNEE", "ADDRESS", "INV"}


def _tata_af_line_tokens(text: str, label: str) -> Optional[str]:
    """抓 '<label>\\s*<值(可能被空白切斷)>'，去掉內部空白後回傳整段文字。
    label 不要求在行首 (例如 "No. :" 前面還有收件人地址)；遇到下一個已知
    欄位關鍵字就停止 (避免這一行後面還接著別的欄位時誤吃進來)。"""
    m = re.search(rf"{re.escape(label)}\s*(?P<raw>[^\n]+)", text)
    if not m:
        return None
    tokens = []
    for tok in m.group("raw").split():
        if tok.rstrip(":").upper() in _TATA_AF_LINE_STOP_WORDS:
            break
        tokens.append(tok)
    raw = "".join(tokens)
    return raw or None


def _tata_af_clean_vat(text: Optional[str]) -> Optional[float]:
    """印尼式千分位 + 逗號小數 '167.475,7' -> 167475.7。"""
    if not text:
        return None
    text = text.strip().replace(".", "").replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return None


def _tata_af_clean_kurs(text: Optional[str]) -> Optional[int]:
    if not text:
        return None
    text = text.strip().replace(".", "").replace(",", "")
    return int(text) if text.isdigit() else None


def _tata_af_parse_item_date(text: Optional[str]) -> Optional[str]:
    """每一筆品項自己帶的 DATE 欄位轉成統一的 'DD Mon YYYY' 格式，對應到
    這筆品項覆寫用的 onboard_date。兩種格式都看過：'31/Jul/25' (英文月份縮寫
    + 兩位數年份，一律視為 20XX) 跟 'DD/MM/YYYY' 數字月份 + 四位數年份
    (2026-11-17 抽樣 NIKOMAS JAN 2025 發現同一張帳單兩種格式混用)。"""
    if not text:
        return None
    stripped = text.strip()
    m = re.match(r"^(\d{1,2})/([A-Za-z]{3})/(\d{2})$", stripped)
    if m:
        day, month_name, yy = m.group(1), m.group(2), m.group(3)
        return _format_date_en_from_month_name(day, month_name, 2000 + int(yy))
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})$", stripped)
    if m:
        day, month, year = m.group(1), m.group(2), m.group(3)
        return _format_date_en(day, month, year)
    return None


def _tata_af_format_weight(text: Optional[str]) -> Optional[str]:
    """'12,50' -> '12.5 kgs'；'4,00' -> '4 kgs' (去除多餘小數尾零)。"""
    if not text:
        return None
    text = text.strip().replace(",", ".")
    try:
        value = float(text)
    except ValueError:
        return None
    return _fmt_volume(kg=f"{value:g}")   # 材積統一寫法 (見 _fmt_volume)


def _tata_af_take_adjacent(lines, idx, item_line_idx_set, consumed) -> str:
    """嘗試把 idx 這一行當成換行殘字『消耗掉』：不是本體行、沒被消耗過、
    非空、不是帳單下方小計/備註區塊的開頭字樣，才會真的被使用並標記消耗；
    否則回傳空字串 (不使用，也不消耗)。"""
    if idx < 0 or idx >= len(lines):
        return ""
    if idx in item_line_idx_set or idx in consumed:
        return ""
    line = lines[idx].strip()
    if not line or line.startswith(_TATA_AF_SKIP_LINE_PREFIXES):
        return ""
    consumed.add(idx)
    return line


def _tata_af_extract_items(text: str) -> List[Dict]:
    lines = text.split("\n")
    item_line_idx = [
        i for i, line in enumerate(lines)
        if _TATA_AF_ITEM_LINE_RE.search(line.strip())
    ]
    item_line_idx_set = set(item_line_idx)
    consumed = set()
    items: List[Dict] = []

    for i in item_line_idx:
        m = _TATA_AF_ITEM_LINE_RE.search(lines[i].strip())
        # 日期後面偶爾黏著表格框線 OCR 殘字 ("_|"、"|")，不屬於 Shipper 名稱。
        mid = m.group("mid").lstrip("_|").strip()
        shipper_leftover, country = _tata_af_strip_country_suffix(mid)
        shipper = shipper_leftover

        if country is None or (country is not None and shipper_leftover == ""):
            # 這一行本體沒辦法同時確定完整的 Shipper 跟 Country (mid 完全
            # 沒有國家字樣、或 mid 整段就是國家名稱本身)：去抓前後兩行的
            # 換行殘字，每一行都可能同時混著 Shipper 續字 + Country 續字
            # (例如 'HONGKONG HONGYANG WEAVING HONG'：前半是 Shipper 公司
            # 名稱本身帶 'HONGKONG' 字樣、後半 'HONG' 其實是 'HONG KONG'
            # 這個國家被拆到兩行的其中一半)，不能直接整行當 Shipper 或整行
            # 當 Country，要先用 _tata_af_split_wrapped_line() 各自拆開再
            # 分別歸類、重新組合。
            before_raw = _tata_af_take_adjacent(lines, i - 1, item_line_idx_set, consumed)
            after_raw = _tata_af_take_adjacent(lines, i + 1, item_line_idx_set, consumed)
            before_shipper, before_country = _tata_af_split_wrapped_line(before_raw)
            after_shipper, after_country = _tata_af_split_wrapped_line(after_raw)
            shipper = " ".join(
                part for part in (before_shipper, shipper_leftover, after_shipper) if part
            ).strip()
            if country is None:
                # mid 本身没有國家字樣時才需要用前後行拼出來的 Country 片段；
                # 若 mid 整段就是完整國家名稱 (country 已知)，維持原值不覆寫。
                country_fragments = [c for c in (before_country, after_country) if c]
                country = " ".join(country_fragments) if country_fragments else None
        # else: mid 結尾就有完整的國家名稱、前面還有剩餘文字 -> 單行沒換
        # 行，shipper 已經是正確值，不要去動前後行。

        kurs = _tata_af_clean_kurs(m.group("kurs"))
        if kurs is not None and kurs < 1000:
            # 已知陷阱：匯率離譜偏低的雜訊列 (見上方區塊註解)，直接跳過。
            continue

        onboard_date = _tata_af_parse_item_date(m.group("date"))
        items.append({
            "description": "A/F",
            "amount": _tata_af_clean_amount(m.group("amount")),
            "vat": _tata_af_clean_vat(m.group("vat")),
            "volume": _tata_af_format_weight(m.group("weight")),
            "shipper": shipper or None,
            # 每筆品項自帶的 DATE/HAWB/Country 欄位，覆寫整張發票共用的抬頭
            # 值 (這張帳單沒有單一共用的 onboard_date/bl_no/port_of_loading，
            # 每一筆貨運各自不同)。
            "onboard_date": onboard_date,
            "bl_no": m.group("hawb") or None,
            "port_of_loading": country,
        })

        # PYI 專屬的 "GUDANG FEE"/"DECLARE ORIGIN FEE" 欄 (見上面
        # _TATA_AF_ITEM_LINE_RE 的說明)：都放在 vat 欄，理由跟下面的 NIKE
        # DECLARE 一樣。只有一個值時用「是否等於 Kurs × 5.35」分辨是哪一欄。
        fee1 = _tata_af_clean_amount(m.group("fee1"))
        fee2 = _tata_af_clean_amount(m.group("fee2"))
        gudang_fee = declare_origin_fee = None
        if fee1 is not None and fee2 is not None:
            gudang_fee, declare_origin_fee = fee1, fee2
        elif fee1 is not None:
            expected_declare = round(kurs * 5.35) if kurs else None
            if expected_declare is not None and abs(fee1 - expected_declare) <= 1:
                declare_origin_fee = fee1
            else:
                gudang_fee = fee1
        for desc, value in (("GUDANG FEE", gudang_fee), ("DECLARE ORIGIN FEE", declare_origin_fee)):
            if value is not None:
                items.append({
                    "description": desc,
                    "amount": None,
                    "vat": value,
                    "shipper": shipper or None,
                    "onboard_date": onboard_date,
                    "bl_no": m.group("hawb") or None,
                    "port_of_loading": country,
                })

        # NIKE 品牌專屬的 "DECLARE" 欄位 (見上面 _TATA_AF_ITEM_LINE_RE 的
        # 說明)：另外獨立成一筆品項。這筆金額放在 vat 欄 (不是 amount)，
        # 原因是稽核機制 (extract_utils.audit_invoke_totals()) 的「未稅
        # 小計」只加總 amount 欄、「含稅總額」才會把 amount+vat 一起加總，
        # 而 DECLARE 剛好符合這個特性：不計入 A/F 未稅小計，但會算進
        # TOTAL AMOUNT；用法跟 PPN 12% 那一筆 (amount=None、金額放 vat 欄)
        # 是同一個道理，不是真的 VAT 稅額，只是借用同一個「加總進含稅總額」
        # 的位置。
        declare_raw = m.group("declare")
        if declare_raw and declare_raw != "-":
            items.append({
                "description": "DECLARE",
                "amount": None,
                "vat": _tata_af_clean_amount(declare_raw),
                "shipper": shipper or None,
                "onboard_date": onboard_date,
                "bl_no": m.group("hawb") or None,
                "port_of_loading": country,
            })

    return items


def parse_tata_af(text: str) -> Dict:
    """注意：這是 multi_page 供應商，text 是『一頁』的文字。"""
    header: Dict[str, Optional[str]] = {}

    # "No. :" 後面的發票號碼偶爾被斷字假象拆開 (例如 "No. : H C2608-2462"
    # 其實是 "HC2608-2462"，見 _tata_af_line_tokens() 的說明)，用同一招
    # 整行抓下來、去掉內部空白重新拼回。
    header["invoice_no"] = _tata_af_line_tokens(text, "No. :")

    date_m = re.search(r"Inv\s*Date\s*:\s*(\d{1,2})/(\d{1,2})/(\d{4})", text)
    header["invoice_date"] = (
        _format_date_en(date_m.group(1), date_m.group(2), date_m.group(3))
        if date_m else None
    )

    # "Nama :" 後面這份帳單沒有句點 ("PT " 不是 "PT.")，跟 classic 格式的
    # 寫法不同，不要求句點。⚠️ 2026-11-18 抽樣 ASICS JULI 2026 發現：少數
    # 發票的頁尾完全沒有印這一行 (單頁帳單、不是被切到下一頁)，抓不到時
    # 退回寫死的供應商名稱 (這個群組固定是 TATA，跟 tata_receipt/
    # tata_pouyuen 已經在用的作法一致)。
    header["supplier"] = _search(r"Nama\s*:\s*(.+)$", text) or "PT TATA HARMONI SARANATAMA"

    consignee_raw = _search(r"\bTo\s*:\s*(.+)$", text)
    if consignee_raw:
        consignee_raw = re.sub(r"\s*\([^)]*\)\s*$", "", consignee_raw).strip()
    header["consignee"] = consignee_raw or None

    for code in (
        "order_no", "arrive_date", "onboard_date", "bl_no", "mbl_no",
        "port_of_loading", "port_of_discharge", "vessel", "container_no",
        "volume", "shipper",
    ):
        header[code] = None

    items = _tata_af_extract_items(text)
    if not items:
        items = [{"description": None, "amount": None}]

    return {"header": header, "items": items}


# ===========================================================================
# TATA 第四種格式：PYI (PT. POU YUEN INDONESIA) 月結空運帳單
# ===========================================================================
#
# ⚠️ 2026-11-16 抽樣發現：跟 tata_af (第三種格式) 版面很像 (同樣是
# "Kurs 1 USD ... A/F ... PPn 12%" 表格)，但有三個關鍵差異，不能套用同一組
# regex：
#   1. 日期是 "DD/MM/YYYY" 數字格式 (例如 "20/01/2026")，不是
#      "DD/Mon/YY" 英文月份縮寫 (tata_af 的 "20/Jun/25")。
#   2. 表頭是 "CONSIGNEE"，不是 "Shipper...ATTN"：沒有獨立的 ATTN 欄，一行
#      只有「公司名稱 + 國家」，不會像 tata_af 那樣遇到 Shipper/Country/ATTN
#      三個欄位換行交錯的情況 (目前樣本沒看到換行殘字，版面比較單純)。
#   3. A/F 金額跟 VAT 都有小數 (逗號小數，例如 "2.658.981,60")，不是
#      tata_af 的整數金額。
# 小計用 "SUB-TOTAL"/"TOTAL" (沒有 "Rp"、也沒有 "AMOUNT")，跟 classic 格式
# 的 "SUB-TOTAL Rp ..."/"TOTAL Rp ..." 也不一樣，稽核規則另外加在
# _yje_tata_extract_total()/_yje_tata_extract_grand_total() 裡 (見那兩個
# 函式的新增分支)。
#
# 目前只有 3 份樣本 (PYI FEB 2026 的 p1/p33/p34)，版面統一、乾淨，沒有觀察
# 到 tata_af 那種換行/斷字異常，先用這個單純版本；之後遇到新樣本再補。

def detect_tata_pyi(text: str) -> bool:
    """用表頭 "CONSIGNEE" 字樣跟 tata_af 的 "Shipper" 互斥 (同一欄位、不同
    名稱)，避免跟 tata_af 衝突 (兩者都有 "Kurs 1 USD" 字樣)。"""
    upper = text.upper()
    return "KURS 1 USD" in upper and "CONSIGNEE" in upper


_TATA_PYI_ITEM_LINE_RE = re.compile(
    r"^(?P<no>\d+)\s+(?P<day>\d{1,2})/(?P<month>\d{1,2})/(?P<year>\d{4})\s+"
    r"(?P<mid>.*?)\s+(?P<hawb>\S+)\s+(?P<qty>\d+)\s+(?P<weight>[\d,]+)\s*kgs\s+"
    r"Rp\s+(?P<kurs>[\d.]+)\s+(?P<amount>[\d.,]+)\s+(?P<vat>[\d.,]+)\s*$",
    re.MULTILINE,
)


def _tata_pyi_clean_decimal(text: Optional[str]) -> Optional[float]:
    """印尼式千分位 + 逗號小數 '2.658.981,60' -> 2658981.6。"""
    if not text:
        return None
    text = text.strip().replace(".", "").replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return None


def _tata_pyi_extract_items(text: str) -> List[Dict]:
    items = []
    for m in _TATA_PYI_ITEM_LINE_RE.finditer(text):
        shipper, country = _tata_af_strip_country_suffix(m.group("mid"))
        items.append({
            "description": "A/F",
            "amount": _tata_pyi_clean_decimal(m.group("amount")),
            "vat": _tata_pyi_clean_decimal(m.group("vat")),
            "volume": _tata_af_format_weight(m.group("weight")),
            "shipper": shipper or None,
            # 跟 tata_af 一樣，每筆品項自帶的 DATE/HAWB/Country 覆寫整張發票
            # 共用的抬頭值 (這張帳單也沒有單一共用的
            # onboard_date/bl_no/port_of_loading)。
            "onboard_date": _format_date_en(m.group("day"), m.group("month"), m.group("year")),
            "bl_no": m.group("hawb") or None,
            "port_of_loading": country,
        })
    return items


def parse_tata_pyi(text: str) -> Dict:
    """注意：這是 multi_page 供應商，text 是『一頁』的文字。"""
    header: Dict[str, Optional[str]] = {}

    # 同 parse_tata_af()：發票號碼偶爾被斷字假象拆開，整行抓下來重新拼回。
    header["invoice_no"] = _tata_af_line_tokens(text, "No. :")

    date_m = re.search(r"(?m)^\s*DATE\s*:\s*(\d{1,2})/(\d{1,2})/(\d{4})", text)
    header["invoice_date"] = (
        _format_date_en(date_m.group(1), date_m.group(2), date_m.group(3))
        if date_m else None
    )

    # 退回寫死的供應商名稱 (見 parse_tata_af() 同一處的說明)。
    header["supplier"] = _search(r"Nama\s*:\s*(.+)$", text) or "PT TATA HARMONI SARANATAMA"

    consignee_raw = _search(r"\bTo\s*:\s*(.+)$", text)
    if consignee_raw:
        consignee_raw = re.sub(r"\s*\([^)]*\)\s*$", "", consignee_raw).strip()
    header["consignee"] = consignee_raw or None

    for code in (
        "order_no", "arrive_date", "onboard_date", "bl_no", "mbl_no",
        "port_of_loading", "port_of_discharge", "vessel", "container_no",
        "volume", "shipper",
    ):
        header[code] = None

    items = _tata_pyi_extract_items(text)
    if not items:
        items = [{"description": None, "amount": None}]

    return {"header": header, "items": items}


# ===========================================================================
# TATA 第五種格式：POU YUEN 空運帳單 (沒有 "Kurs 1 USD" 字樣)
# ===========================================================================
#
# ⚠️ 2026-11-17 抽樣「未知供應商」資料夾發現 (HC2608-2469/2470、
# HC2609-2156/2157)：版面跟 tata_af 很像 (同樣是 "NO DATE SHIPPER ATTN HAWB
# Incoterm ... A/F" 表格、同樣的 "A/F + VAT 12% (FREIGHT ONLY) [+ GUDANG FEE
# + DECLARE ORIGIN FEE] = TOTAL AMOUNT" 小計)，但表頭沒有 "Kurs 1 USD" 字樣
# (原本 detect_tata_af() 靠這個字樣辨識)，af 的 detect 完全不會承認這種頁面，
# 之前被歸類成「未知供應商」。跟 af 的差異：
#   1. 品項沒有重量 (kgs) 欄，Kurs/費用數字前面也沒有 "Rp" 字樣。
#   2. 品項沒有單筆 VAT 欄：VAT 12%、GUDANG FEE、DECLARE ORIGIN FEE 都只在
#      帳單下方各印一列小計 (沒有值時那一列是空白，等於 0)，不是像 PYI 那樣
#      每筆品項各自帶 (見 CLAUDE.md「VAT 與總額稽核」案例 2：整張帳單只有
#      一列稅金，建一個獨立品項，amount 留空、金額放 vat 欄)。
#   3. 品項太多時會跨到第 2 頁，第 2 頁只剩品項尾段 + 小計，沒有表頭 (沒有
#      "No. :"/"Inv Date :"/"To :"/"Nama :" 任何一個)。YJE_TATA 是
#      multi_page=True 的「一頁一張發票」群組，這種跨頁發票如果照原樣逐頁
#      丟給 detect/parse，第 2 頁會因為抓不到發票號碼而被誤判成另一張無關
#      的「N/A」發票 (見 _tata_pouyuen_pages() 的說明)，所以額外註冊了
#      page_text 回呼，在 detect/parse 看到頁面文字之前先把這種續頁併回
#      前一頁。
#
# Shipper/ATTN/HAWB/Incoterm/Country 常態性跨 2~3 行換行 (跟 tata_af 一樣的
# 版面陷阱)，但這些欄位不是必填欄位 (必填只有 INVOICE NO/SUPPLIER/
# CONSIGNEE/Description/AMOUNT)，這裡先不處理換行重組，只保留單行抓到的
# 部分，不影響 AMOUNT 正確性跟金額稽核。

def detect_tata_pouyuen(text: str) -> bool:
    """跟 tata_af/tata_pyi 互斥 (那兩種都有 "KURS 1 USD" 字樣，這種沒有)。
    表頭頁用品項列特徵辨識；跨頁續頁沒有表頭時，退回看帳單下方
    "DECLARE ORIGIN FEE" 小計列 (這個標籤目前只有 PYI/這種格式會印成單獨
    一列，PYI 已經在前面被 "KURS 1 USD" 排除掉)。"""
    upper = text.upper()
    if "KURS 1 USD" in upper or "CONSIGNEE" in upper:
        return False
    if _TATA_POUYUEN_ITEM_LINE_RE.search(text):
        return True
    return bool(re.search(r"^DECLARE ORIGIN FEE\b", text, re.MULTILINE))


_TATA_POUYUEN_ITEM_LINE_RE = re.compile(
    r"^(?:(?P<no>\d+)\s+)?(?P<date>\d{1,2}/[A-Za-z]{3}/\d{2,4})\s+(?P<mid>.*?)\s+"
    r"(?P<kurs_usd>\d+,\d+)\s+(?P<kurs_idr>[\d.]+)\s+"
    r"(?:(?P<fee1>[\d.]+)\s+)?(?:(?P<fee2>[\d.]+)\s+)?"
    r"(?P<amount>[\d.]+)\s*$",
    re.MULTILINE,
)


def _tata_pouyuen_score(text: str) -> int:
    """這份 OCR 文字能抓到幾個表頭欄位 (invoice_no/invoice_date/supplier/
    consignee)，用來在「方向偵測版」跟「不轉向版」兩種 OCR 結果之間選比較
    好的一份 (見 _tata_pouyuen_pages() 的說明)。呼叫 parse_yje_or_tata() 走
    一般的格式判斷流程，不管這頁實際是哪一種 TATA 版面都適用。"""
    try:
        header = parse_yje_or_tata(text).get("header", {})
    except Exception:
        return 0
    return sum(1 for k in ("invoice_no", "invoice_date", "supplier", "consignee") if header.get(k))


def _tata_pouyuen_pages(pdf_path: str) -> List[str]:
    """把「沒有表頭、看起來是 POU YUEN 續頁」的頁面併回前一頁 (見上方格式
    說明第 3 點)。只在『前一頁是 POU YUEN 表頭頁』且『這一頁本身沒有
    No./Kurs 1 USD/CONSIGNEE，但有 POU YUEN 的品項或小計特徵』兩個條件都
    成立時才合併，避免誤併到其他格式 (classic/receipt/af/pyi) 各自獨立的
    單頁發票。

    ⚠️ 2026-11-18 發現的副作用：幫 YJE_TATA 註冊 page_text 之後，
    extract_pages_from_pdf() 內部有個省算力判斷 (_page_needs_full_ocr())，
    看到「這家供應商有註冊 page_text」就假設該函式會自己處理掃描頁的 OCR，
    不再對掃描頁做高解析度重做，留在低解析度 (150dpi) 的快速 OCR 結果——但
    這支函式本身沒有做任何 OCR，只是呼叫 extract_pages_from_pdf() 再重新
    排頁，所以等於掃描頁全部被迫降級成低解析度 OCR。低解析度在雙欄版面
    (抬頭標籤跟值分左右兩欄) 常把欄位順序讀亂 (例如 NIKOMAS 系列抽樣發現
    "INVOICE / Inv Date / To / ..." 標籤全部先讀完、後面才接著讀到
    "HC25013249 / 2025-08-05 10:15:44 / PT NIKOMAS GEMILANG / ..." 對應的
    值，完全脫節)。這裡補一次高解析度 OCR，用 _ocr_page_text() (不是
    _ocr_page_with_psm())，因為要跟「沒有註冊 page_text 時」原本的高解析度
    重做行為完全一致 (含方向偵測；2026-11-18 發現改用
    _ocr_page_with_psm(..., 3) 少了方向偵測，部分本來就印歪的掃描頁
    (INV TH 系列) 反而比原來更差)。

    ⚠️ 2026-11-18 再發現：方向偵測也不是每次都對 (程式裡其他地方也有同樣
    的警告)，ASICS 系列又有幾份反而是「方向偵測版」比「不轉向版」更差 (表頭
    欄位抓到的比較少)。兩種各有各的失手樣本，沒有哪一個全面比較好，所以
    兩個版本都跑一次、用『實際解析結果抓到幾個表頭欄位』(見
    _tata_pouyuen_score()) 當裁判，不是憑經驗猜；只有方向偵測版表頭資訊
    不完整時才多花一次 OCR 試不轉向版，大部分乾淨的掃描頁不會多花這筆算力。
    """
    pages = extract_pages_from_pdf(pdf_path)
    scanned_idx = _scanned_page_indexes(pdf_path)
    if scanned_idx:
        import pdfplumber
        with pdfplumber.open(pdf_path) as pdf:
            for i in scanned_idx:
                base_page = pages[i]
                redo = _ocr_page_text(pdf_path, i, pdf.pages[i])
                if redo.strip() and _tata_pouyuen_score(redo) < 4:
                    alt = _ocr_page_with_psm(pdf_path, i, 3)
                    if alt.strip() and _tata_pouyuen_score(alt) > _tata_pouyuen_score(redo):
                        redo = alt
                # ⚠️ 2026-11-23 抽樣「INV TATA HARMONI TH2026xxxx-THS2133xx」
                # (NOMOR INVOICE 收據格式) 發現：_scanned_page_indexes() 把這一頁
                # 誤判成需要 OCR (其實頁面本身就有乾淨的文字層，不是掃描圖)，
                # 上面 redo 重新 OCR 出來的反而是亂碼、比原本的文字層差很多。
                # 跟上面「方向偵測版 vs 不轉向版」同一套判斷方式，原文字層
                # (base_page) 表頭分數更高就用它，不要無條件相信 OCR 一定更好。
                if base_page.strip() and _tata_pouyuen_score(base_page) > _tata_pouyuen_score(redo):
                    redo = base_page
                # ⚠️ 2026-11-23 再發現：上面那個比較只看表頭 4 欄，這個收據格式
                # (NOMOR INVOICE) 表頭常常兩邊都是滿分、差別其實在費用明細
                # 筆數 (OCR 重跑這一頁常常把表格對不齊、品項行配不到 regex)；
                # 原文字層抓到的品項筆數更多就用它。
                if base_page.strip() and "NOMOR INVOICE" in base_page.upper():
                    if len(_tata_receipt_extract_items(base_page)) > len(_tata_receipt_extract_items(redo)):
                        redo = base_page
                # ⚠️ 2026-11-22 抽樣發現：TATA classic 掃描版「NON REIMBURSEMENT
                # HANDLING FEE」單筆收據 (HE 開頭發票)，表頭欄位常常已經是滿分
                # (不會進到上面 < 4 的重做)，但金額欄位用預設/psm 3 OCR 常漏讀
                # 位數 (例如 '1.799.490' 掉成 '1.799.49')，psm 6 (整頁當一個
                # 文字區塊) 讀出來的金額才完整——這裡看到這個版面特徵字樣就一定
                # 多試一次 psm 6，只有真的讀到金額才採用，避免白白換成更差的結果。
                #
                # ⚠️ 2026-11-23 再發現：上面「redo = _ocr_page_text() 直接重跑」
                # 這一步本身常常把金額整個讀丟 (換行緊接在 "HANDLING FEE" 後面，
                # 金額位數完全消失)。psm 6 還是優先試 (跟舊版行為一致，已經驗證
                # 過的樣本都是靠 psm 6 讀到完整位數才過關，不能改掉這個順序)；
                # 只有 psm 6 也讀不到金額時，才退回 extract_pages_from_pdf()
                # 原本那份 (base_page，免費、不用再 OCR，常常金額還在，只是
                # 標籤跟金額間多了幾個 OCR 雜字)。
                # ⚠️ 2026-11-23 再發現：收據格式 (NOMOR INVOICE) 的品項裡本來就會
                # 同時出現 "REIMBURSEMENT" 跟 "HANDLING" 字樣 (例如 "NON
                # REIMBURSEMENT AE - HANDLING PENGIRIMAN BARANG...")，跟 HE 單筆
                # 收據格式的判斷式撞在一起；這裡一定要排除收據格式，否則上面
                # 已經選好的 base_page (品項筆數更多) 會被這裡的 psm 6 蓋掉。
                def _is_he_page(t: str) -> bool:
                    up = t.upper()
                    return "REIMBURSEMENT" in up and "HANDLING" in up and "NOMOR INVOICE" not in up

                if (redo.strip() and _is_he_page(redo)) or _is_he_page(base_page):
                    alt6 = _ocr_page_with_psm(pdf_path, i, 6)
                    if alt6.strip() and _tata_he_subtotal(alt6) is not None:
                        redo = alt6
                    elif _tata_he_subtotal(redo) is None and _tata_he_subtotal(base_page) is not None:
                        redo = base_page
                if redo.strip():
                    pages[i] = redo
    merged: List[str] = []
    for text in pages:
        upper = text.upper()
        prev_upper = merged[-1].upper() if merged else ""
        prev_is_pouyuen_header = (
            bool(merged) and "NO. :" in prev_upper
            and "KURS 1 USD" not in prev_upper and "CONSIGNEE" not in prev_upper
        )
        this_is_continuation = (
            "NO. :" not in upper and "KURS 1 USD" not in upper and "CONSIGNEE" not in upper
            and (_TATA_POUYUEN_ITEM_LINE_RE.search(text)
                 or re.search(r"^DECLARE ORIGIN FEE\b", text, re.MULTILINE))
        )
        if prev_is_pouyuen_header and this_is_continuation:
            merged[-1] = merged[-1] + "\n" + text
        else:
            merged.append(text)
    return merged


def _tata_pouyuen_extract_items(text: str) -> List[Dict]:
    items: List[Dict] = []
    for m in _TATA_POUYUEN_ITEM_LINE_RE.finditer(text):
        shipper, country = _tata_af_strip_country_suffix(m.group("mid"))
        items.append({
            "description": "A/F",
            "amount": _tata_af_clean_amount(m.group("amount")),
            "shipper": shipper or None,
            "onboard_date": _tata_af_parse_item_date(m.group("date")),
            "port_of_loading": country,
        })

    # VAT/GUDANG FEE/DECLARE ORIGIN FEE 都是帳單下方單獨一列小計 (不是每筆
    # 品項各自帶，跟 PYI 不一樣)，沒有值的列等於 0，不另外建立品項 (比照
    # CLAUDE.md「某些月份才有的費用項目，只在金額大於 0 時才加入」)。
    for label in ("GUDANG FEE", "DECLARE ORIGIN FEE", "VAT 12% (FREIGHT ONLY)"):
        value = _tata_af_total_line(text, label)
        if value:
            items.append({"description": label, "amount": None, "vat": value})

    return items


def parse_tata_pouyuen(text: str) -> Dict:
    """注意：這是 multi_page 供應商，text 經過 _tata_pouyuen_pages() 處理，
    跨頁發票已經併回同一份文字，表頭/品項/小計都在同一個 text 裡。"""
    header: Dict[str, Optional[str]] = {}
    header["invoice_no"] = _tata_af_line_tokens(text, "No. :")

    date_m = re.search(r"Inv\s*Date\s*:\s*(\d{1,2})/(\d{1,2})/(\d{4})", text)
    header["invoice_date"] = (
        _format_date_en(date_m.group(1), date_m.group(2), date_m.group(3))
        if date_m else None
    )

    # 供應商名稱固定，不靠帳單下方的 "Nama :" 搜尋 (跟 tata_receipt 作法一致)。
    header["supplier"] = "PT TATA HARMONI SARANATAMA"
    header["consignee"] = _search(r"\bTo\s*:\s*(.+)$", text)

    for code in (
        "order_no", "arrive_date", "onboard_date", "bl_no", "mbl_no",
        "port_of_loading", "port_of_discharge", "vessel", "container_no",
        "volume", "shipper",
    ):
        header[code] = None

    items = _tata_pouyuen_extract_items(text)
    if not items:
        items = [{"description": None, "amount": None}]

    return {"header": header, "items": items}


# ⚠️ 2026-11 效能優化：_parse_multi_page_pdf() 對『每一頁』都先呼叫
# entry["detect"]()、通過後再呼叫 entry["parse"]()，YJE_TATA 這個合併群組
# 原本在這兩次呼叫裡各自重新判斷一次「這頁是 YJE 還是 TATA 的哪一種格式」
# (detect_yje_or_tata() 判斷一次，parse_yje_or_tata() 又判斷一次)，等於同一
# 頁文字的格式判斷跑兩遍。改用這個小快取只判斷一次、記住結果，detect 跟
# parse 兩次呼叫共用同一個答案 (同一頁的 text 字串內容相同，一定會命中
# 快取)。maxsize 給 64 只是避免無上限成長，不影響結果 (值一樣就會是同一個
# 快取結果)。實測這段 detect/parse 邏輯本身只占整頁擷取時間 (pdfplumber)
# 的 0.3% 以下，這裡純粹是整理程式碼，不是效能瓶頸，不影響任何既有判斷
# 順序 (YJE 優先，TATA 三種格式維持 classic/receipt/af 原本的優先順序)。
@functools.lru_cache(maxsize=64)
def _yje_tata_classify(text: str) -> Optional[str]:
    # 判斷順序照原本 detect_yje_or_tata()/detect_tata() 的優先順序：YJE 優先，
    # TATA 的 classic/receipt/af 維持 classic、receipt、af 這個順序 (classic
    # 跟 receipt 本來就是互斥的——classic 自己的判斷式已經排除 receipt 的
    # 專屬字樣——這裡只是為了跟原本的呼叫順序完全一致，不要改動結果)。
    if detect_yje(text):
        return "yje"
    if detect_tata_classic(text):
        return "tata_classic"
    if detect_tata_receipt(text):
        return "tata_receipt"
    # PYI 版面要先判斷 (比 af 嚴格：同時要求 "Kurs 1 USD" 跟 "CONSIGNEE"
    # 兩個字樣都出現)，af 只看 "Kurs 1 USD"，兩者都會命中同一頁；af 排前面
    # 的話 PYI 頁會被誤判成 af、日期格式不同整頁抓不到品項。
    if detect_tata_pyi(text):
        return "tata_pyi"
    if detect_tata_af(text):
        return "tata_af"
    if detect_tata_pouyuen(text):
        return "tata_pouyuen"
    return None


# ---------------------------------------------------------------------------
# YJE 與 TATA 合併成同一個「供應商群組」註冊 (重要修正)
# ---------------------------------------------------------------------------
#
# 問題根因：使用者反映「有時候 TATA 的帳單會跟 YJE 合成同一份 PDF 一起請
# 款」，但之前是把 YJE、TATA 各自獨立註冊成兩個供應商 (key="YJE"、
# key="TATA")。多供應商辨識/擷取流程是「先用整份 PDF 的文字判斷屬於哪一個
# 供應商 key (detect_supplier())，再固定用那一個 key 對應的
# detect()/parse() 逐頁處理 (_parse_multi_page_pdf())」。當同一份 PDF 裡
# 同時混著 YJE 格式頁面跟 TATA 格式頁面時，整份 PDF 的文字裡「YJE」跟
# 「TATA」的關鍵字都會出現，detect_supplier() 依序詢問每個已註冊供應商，
# 一旦先問到的 "YJE" 承認了 (回傳 True)，就會把整份 PDF 都當成 "YJE" 這個
# key 處理；之後逐頁擷取時，只會用 YJE 自己的 detect_yje()/parse_yje() 去
# 跑每一頁，TATA 格式的頁面因為通不過 detect_yje() 而被直接跳過、不會被
# 擷取，也就不會出現在「逐欄比對明細」裡——這就是使用者回報「TATA 沒有顯示
# 出來」的真正原因，不是 TATA 的擷取規則本身壞掉。
#
# 修正方式：不要分成兩個供應商 key，改成註冊「同一個」multi_page 供應商，
# 但 detect()/parse() 內部『每一頁』都同時检查兩種格式——是 YJE 格式就用
# parse_yje()，是 TATA 格式就用對應的 parse_tata_xxx()，兩種格式都不是才判定這頁不
# 屬於這個供應商。這樣不管一份 PDF 裡是純 YJE、純 TATA，還是兩種混在一起，
# 每一頁都會被個別正確辨識並擷取，不會因為「整份 PDF 先綁定同一個 key」而
# 漏掉另一種格式的頁面。

def detect_yje_or_tata(text: str) -> bool:
    # DHL Express 帳單 (抬頭 "DHL Express … REGULAR INVOICE") 的附件頁可能出現 TATA
    # 的關鍵字 (2026-10-27 抽樣 SRGR003222411 等 8 份被誤認)：看抬頭排除。
    # ⚠️ 2026-11-23 抽樣再發現：BDOIR/JKTIR 開頭的 DHL Express 帳單 (收件人同樣是
    # NIKOMAS GEMILANG) 抬頭常被 OCR 掃得整段亂碼、抓不到 "DHL EXPRESS" 開頭，
    # 單看頭 300 字會漏判。改用跟其他供應商 (INDOPROSTIME/MAERSK/EXPRESS 等)
    # 一致的 _is_dhl_express_bill() 判斷 (整份文字找 "BIROTIKA SEMESTA" +
    # "DHL EXPRESS")，不限定要出現在開頭。
    head = text[:300].upper()
    if head.lstrip().startswith("DHL EXPRESS") and ("INVOICE" in head or "DEBIT NOTE" in head):
        return False
    if _is_dhl_express_bill(text):
        return False
    return _yje_tata_classify(text) is not None


def parse_yje_or_tata(text: str) -> Dict:
    """注意：這是 multi_page 供應商，text 是『一頁』的文字。每一頁各自
    判斷是 YJE 格式還是 TATA 哪一種格式，呼叫對應的 parse 函式；因為只有先
    通過 detect_yje_or_tata() 的頁面才會呼叫到這裡，_yje_tata_classify()
    一定不是 None。這裡跟 detect_yje_or_tata() 共用同一個快取結果，不會對
    同一頁文字重複判斷格式。
    """
    fmt = _yje_tata_classify(text)
    if fmt == "yje":
        return parse_yje(text)
    if fmt == "tata_receipt":
        return parse_tata_receipt(text)
    if fmt == "tata_pyi":
        return parse_tata_pyi(text)
    if fmt == "tata_af":
        return parse_tata_af(text)
    if fmt == "tata_pouyuen":
        return parse_tata_pouyuen(text)
    return parse_tata_classic(text)


# ===========================================================================
# 供應商 7：PT. TRANS DAYA PRIMA (⚠️ multi_page：一份 PDF 裡有好幾張獨立發票)
# ===========================================================================
#
# 版面特徵：跟 YJE/TATA/HYPER MEGA 一樣，一份 PDF 裡可能塞好幾張各自獨立的
# "Sales Invoice"，一頁一張 (各自不同的發票號碼/日期/費用明細)，所以一樣要
# multi_page=True 逐頁辨識/擷取。
#
#   - 抬頭三欄位 (Invoice Date、Invoice Number、收件人 Consignee) 版面固定
#     在同一個位置：
#       "Invoice Date Invoice Number
#        26 Jan 2026 0183-TDP-GSI2-I-2026
#        PT. GLOSTAR INDONESIA
#        PT. GLOSTAR INDONESIA - JL. Raya Sukabumi ..."
#     日期/發票號碼在同一行，收件人在緊接著的下一行 (下下一行才是重複一次
#     的收件人+地址，不用管)。
#   - ⚠️ 費用明細『不一定』只有一筆：有些帳單一張只有一筆費用，有些一張有
#     兩、三筆。而且**正確答案的 Order No. 欄位是「每一筆費用明細各自的
#     DO No.」，不是整張帳單共用同一個值**——同一張帳單裡不同費用列的
#     Order No. 可能不一樣。所以這裡改成逐行掃描，每一筆費用明細各自帶著
#     自己的 order_no 一起回傳 (參見 extract_utils.expand_to_rows()：item
#     dict 裡如果帶了 HEADER_FIELD_CODES 裡的欄位，會覆蓋掉整張帳單共用的
#     抬頭值，只套用在這一列)。
#   - 費用明細行有兩種版面：
#     (a) 完整版 (有 DO No./DO Date/部門代碼)，例如：
#         "GSI-2 FCL Trucking 40" GTO20260120-077 20 Jan 2026 B 9308 JIN 1 4.920.000 4.920.000"
#         格式：費用名稱 + DO No. + DO Date + 部門代碼(單一大寫字母+數字+
#         字母) + 數量 + 單價 + 總價。DO No. 若因為欄寬不夠被自動換行拆成
#         兩截 (例如 "00055/TDP/SJ-" 留在這一行、"01/2026" 被擠到下一行單
#         獨一行)，這裡會偵測「這一截結尾是 '-' 或 '/' 這種明顯還沒結束的
#         符號，且下一行是一個獨立的短字串」，把兩截拼回完整的 DO No.。
#     (b) 簡化版 (沒有 DO No./DO Date/部門代碼，例如另外加收的手續費)：
#         "Handling GSI-2 Operational 2 300.000 600.000"
#         格式：費用名稱 + 數量 + 單價 + 總價，這種費用沒有對應的 DO No.，
#         Order No. 留 None 讓 expand_to_rows() 補 N/A。
#     逐行掃描時两種版面互斥判斷 (完整版比對不到才試簡化版)，避免像
#     "Biaya LOLO 1.431.900" 這種只有一個數字的稅金/雜費小計行被誤判成
#     費用明細 (簡化版需要「數量+單價+總價」三個數字都存在才會比對到)。
#   - 費用名稱 (Description) 偶爾帶有貨櫃呎吋的引號 (例如
#     'LCL Lokal Serang - GSI-2 40"' 代表 40 呎櫃)，正確答案裡這個引號被
#     拿掉了 (只留 'LCL Lokal Serang - GSI-2 40')，擷取後要清掉引號字元。
#   - 金額是印尼式千分位 (句點分隔、無小數)，例如 '2.975.000' -> 2975000。
#   - 目的港：帳單右側偶爾會有 "P.O.D : USA" 這一行，正確答案的 Port of
#     discharge 欄位就是抓這個值；沒有這一行的帳單維持 N/A。
#   - 沒有到達日/開船日/提單/主提單/啟運港/材積/船名/貨櫃資訊 (帳單上雖然
#     另外印了 Vessel/Flight/Cont No 等欄位，但正確答案不會把這些對應到
#     我們的欄位，一律留 N/A，避免抓多)，缺漏後續會自動補 N/A。

def detect_trans(text: str) -> bool:
    return "TRANS DAYA PRIMA" in text.upper()


# 完整版費用明細行 (費用名稱 + DO No. + DO Date + 部門代碼 + 數量 + 單價 +
# 總價)，見上方說明。用 fullmatch 逐行比對 (不是在整段文字裡 search)，
# 避免跟簡化版費用行搶著比對同一行文字。
#
# 28 張帳單批次發現：部門代碼有時是「字母+空白+數字+空白+字母」(例如
# "B 9303 UWV")，有時中間完全沒有空白、黏成一個詞 (例如 "B9239TEK")，
# 兩種排版都要能吃進去，否則這一行會整個比對不到完整版，退回簡化版規則
# 時又因為部門代碼含數字、不符合簡化版的「純字母」限制，導致 DO No./DO
# Date/部門代碼全部被誤併進費用名稱 (desc) 裡。這裡把部門代碼中間的空白
# 從「一定要有」(\s+) 改成「可有可無」(\s*)，兩種排版都吃得到。
_TRANS_FULL_ITEM_PATTERN = re.compile(
    r"^(?P<desc>.+?)\s+(?P<do_no>\S+)\s+(?P<do_date>\d{1,2}\s+[A-Za-z]{3}\s+\d{4})\s+"
    r"(?P<dept>[A-Z]\s*\d+\s*[A-Z]+)\s+(?P<qty>\d+)\s+(?P<unit_price>[\d.,]+)\s+"
    r"(?P<total>[\d.,]+)$"
)
# 簡化版費用明細行 (沒有 DO No./DO Date/部門代碼)：費用名稱 + 數量 + 單價 +
# 總價，三個數字缺一不可，避免誤吃到只有一個數字的稅金/雜費小計行。
# 注意：這種行偶爾在「費用名稱」跟「數量」之間會多夾一個部門代碼的雜字
# (例如 'Handling GSI-2 Operational 2 300.000 600.000' 裡的 'Operational'，
# 版面上其實落在 Department 欄位的位置，只是這一行沒有印出完整代碼)，這裡
# 用一個可有可無的 dept 群組吃掉它，不要讓它被誤併進 desc 裡。
_TRANS_SIMPLE_ITEM_PATTERN = re.compile(
    r"^(?=[A-Za-z])(?P<desc>.+?)\s+(?:(?P<dept>[A-Za-z]+)\s+)?"
    r"(?P<qty>\d+)\s+(?P<unit_price>[\d.,]+)\s+(?P<total>[\d.,]+)$"
)


def _trans_parse_date(text: Optional[str]) -> Optional[str]:
    """'26 Jan 2026' -> '26.01.2026'，跟其他供應商一樣統一成 'DD.MM.YYYY'
    (正確答案 Excel 這欄是 Excel 日期格式)。沿用 MAERSK 已定義的
    _EN_MONTHS_ABBR 英文月份縮寫對照表，不用重複定義一份。
    """
    if not text:
        return text
    m = re.match(r"(\d{1,2})\s+([A-Za-z]{3})\s+(\d{4})", text.strip())
    if not m:
        return text
    day, month_abbr, year = m.groups()
    month = _EN_MONTHS_ABBR.get(month_abbr.lower())
    if not month:
        return text
    return _format_date_en(day, month, year)


def _trans_clean_amount(text: Optional[str]) -> Optional[int]:
    """印尼式數字 '2.975.000' (句點千分位，無小數) -> 2975000。"""
    if not text:
        return None
    text = text.strip().replace(".", "").replace(",", "")
    return int(text) if text.isdigit() else None


def _trans_clean_desc(text: Optional[str]) -> Optional[str]:
    """單純去除前後空白。

    注意：這裡原本會把貨櫃呎吋標示的引號字元拿掉 (例如 '... 40"' ->
    '... 40')，但這次使用者新增 VAT/Shipper 欄位時一併送來的新版正確答案
    (sample1/sample2 的 'LCL Lokal Serang - GSI-2 40"'、'GSI-2 FCL Trucking
    40"') 都保留了引號，跟舊版規則相反，所以改成照抄 PDF 原文、不拿掉
    引號。
    """
    if not text:
        return text
    return text.strip()


def _trans_extract_items(text: str) -> List[Dict]:
    """逐行掃描費用明細表格區塊：完整版比對不到才試簡化版；完整版的
    DO No. 若被換行拆成兩截，往下併一行。回傳的每一筆 item 都各自帶著
    自己的 order_no (完整版有、簡化版沒有→None)，讓 expand_to_rows()
    對這一列做逐筆覆蓋，而不是整張帳單套用同一個 Order No.。
    """
    lines = text.split("\n")
    items: List[Dict] = []
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        m = _TRANS_FULL_ITEM_PATTERN.match(line.strip())
        if m:
            do_no = m.group("do_no")
            if i + 1 < len(lines):
                nxt = lines[i + 1].strip()
                looks_like_suffix = (
                    do_no.endswith(("-", "/"))
                    and nxt
                    and re.fullmatch(r"\S+", nxt)
                    and not _TRANS_FULL_ITEM_PATTERN.match(nxt)
                    and not _TRANS_SIMPLE_ITEM_PATTERN.match(nxt)
                )
                if looks_like_suffix:
                    do_no = do_no + nxt
                    i += 1  # 續行已經併進上一筆，跳過不要再單獨處理一次
            # 注意：Amount 欄位對應的是「Total Price」(單價 x 數量) 那一欄，
            # 不是「Unit Price」(單價)——先前有一版錯以為是單價，是因為之前
            # 送測的樣本數量都剛好是 1，單價跟總價數字一樣看不出差別；這次
            # 使用者確認 Handling GSI-2 那筆 (數量 2、單價 300.000、總價
            # 600.000) 正確答案填的是總價 (600.000)，而且用 Sub Total 反推
            # 也對得起來 (Sub Total = 所有費用明細的總價加總，不是單價加
            # 總)，才確認真正要抓的是 Total Price 這一欄。
            items.append({
                "description": _trans_clean_desc(m.group("desc")),
                "amount": _trans_clean_amount(m.group("total")),
                "order_no": do_no.strip(),
            })
            i += 1
            continue

        m2 = _TRANS_SIMPLE_ITEM_PATTERN.match(line.strip())
        if m2:
            items.append({
                "description": _trans_clean_desc(m2.group("desc")),
                "amount": _trans_clean_amount(m2.group("total")),
                "order_no": None,
            })
        i += 1

    items.extend(_trans_extract_cost_items(text))
    return items


# 有些帳單在費用明細表格下面、Sub Total 之前，另外有一個「Cost Description
# Total」小表格列出額外的雜費 (例如吊櫃/堆存費)，之前的版本完全沒有把這幾
# 筆費用列進 Excel。格式很單純：費用名稱 + 金額 (印尼式千分位)，跟上面主
# 表格「數量+單價+總價」三欄的格式不同，只有一個數字，所以用一個獨立、更
# 簡單的規則抓，不會跟上面的完整版/簡化版費用行搶著比對同一行。這幾筆費用
# 沒有對應的 DO No.，Order No. 留 None 讓 expand_to_rows() 補 N/A。
#
# 28 張帳單批次發現：同一張帳單如果牽涉兩個以上的貨櫃，「Biaya LOLO」/
# 「Biaya Penumpukan」這兩種費用會各出現兩筆以上，靠費用名稱後面緊接的
# 一串參考代號 (例如 "Biaya LOLO 263300806"、"Biaya LOLO JKTG00484400")
# 來區分是哪個貨櫃的費用；正確答案的 Description 欄位是整段文字(含代號)
# 一起列出來，不會把代號拆開，所以 desc 的字元集合除了英文字母、空白，也
# 要能吃進數字/字母混合的代號本身，靠非貪婪比對讓代號優先被併入 desc，
# 金額欄位 (有千分位小數點、不含空白) 永遠留到最後一段才匹配。
# 費用名稱也會有 "&"、"/" (例如 "Biaya Dokumen & Other charges"、
# "Biaya Bongkar / Muat")，所以 desc 不限字元，只要求英文字母開頭。
_TRANS_COST_ITEM_PATTERN = re.compile(r"^(?P<desc>[A-Za-z].*?)\s+(?P<amount>[\d.]+)\s*$")


def _trans_extract_cost_items(text: str) -> List[Dict]:
    # 兩頁的帳單：Cost Description 在第 1 頁底部，Sub Total 在第 2 頁，
    # 所以也要在頁尾 "Halaman 1 dari 2" 或文字結尾停下 (2026-10-31
    # GSI-1 AGUSTUS 2025 等 74 張雜費全部漏抓，金額勾稽不符)。
    m = re.search(
        r"Cost\s*Description\s*Total\s*\n((?:.*\n)*?)(?=Sub\s*Total\b|Halaman\s+\d+\s+dari\b|\Z)",
        text + "\n",
    )
    if not m:
        return []
    items: List[Dict] = []
    for line in m.group(1).split("\n"):
        line_m = _TRANS_COST_ITEM_PATTERN.match(line.strip())
        if line_m:
            items.append({
                "description": _trans_clean_desc(line_m.group("desc")),
                "amount": _trans_clean_amount(line_m.group("amount")),
                "order_no": None,
            })
    return items


def parse_trans(text: str) -> Dict:
    """注意：這是 multi_page 供應商，text 是『一頁』的文字。"""
    header: Dict[str, Optional[str]] = {}

    m = re.search(
        r"Invoice\s*Number\s*\n\s*(\d{1,2}\s+[A-Za-z]{3}\s+\d{4})\s+(\S+)\s*\n(.+?)\n",
        text,
    )
    if m:
        header["invoice_date"] = _trans_parse_date(m.group(1))
        header["invoice_no"] = m.group(2).strip()
        header["consignee"] = m.group(3).strip()

    header["supplier"] = _search(r"^(PT\.\s*TRANS\s*DAYA\s*PRIMA)", text)
    # P.O.D 的值永遠是單一字詞 (例如 "USA")，不要用「吃到這一行結尾」的寫
    # 法；28 張帳單批次裡，牽涉兩個貨櫃的帳單排版會把 "Other Cost ..."
    # 也擠到同一行 (例如 "P.O.D : USA Other Cost 4.621.763")，吃到行尾會
    # 把這些多餘文字一起抓進來，只取緊接著冒號後面的第一個詞就好。
    header["port_of_discharge"] = _search(r"P\.O\.D\s*:\s*(\S+)", text)

    # 大部分這種帳單右下角沒有船名/貨櫃資訊 (整頁找不到 "Vessel :"/"Cont No
    # :" 這兩個關鍵字)，留 None 讓 expand_to_rows() 補 N/A；少數有海運貨櫃
    # 的帳單則會印在 Remarks 旁邊一小塊 "Vessel : PHEN BASIN Flight/Voy No.
    # : 125N" + "Cont No : OOCU7801321"，這裡才需要真的抓出來。Vessel 欄位
    # 使用者的正確答案是「船名+航次」接在一起 (跟 KUEHNE NAGEL 同一套規則)。
    # 28 張帳單批次裡，牽涉兩個貨櫃的帳單排版會把 "VAT (11%) ..." 擠到
    # "Vessel :" 這一行的尾端 (例如 "Vessel : MERATUS JAYAGIRI VAT (11%)
    # 1.148.400"，下一行才是 "Flight/Voy No. : 603N")，所以船名那一段要在
    # 遇到 "VAT" 字樣時就先停止，避免把金額也併進船名。
    _trans_vessel_m = re.search(
        r"Vessel\s*:\s*(.+?)\s+(?:VAT\b.*?\s+)?Flight/Voy No\.\s*:\s*(.+?)(?=\s+VAT\b|\n|$)",
        text,
    )
    header["vessel"] = (
        f"{_trans_vessel_m.group(1).strip()} {_trans_vessel_m.group(2).strip()}"
        if _trans_vessel_m else None
    )
    # 牽涉兩個貨櫃的帳單會有兩個「Cont No :」(每個貨櫃各自一段 Vessel/
    # Flight/P.O.D/Cont No 區塊)，正確答案是「每個貨櫃號碼都列出來，用逗號
    # +空白連接」，不是只取第一個；用 findall 把所有出現過的貨櫃號碼都抓出
    # 來 (只取冒號後緊接著的第一個詞，不含後面可能擠在同一行的 "Other
    # Cost ..." 文字)，依出現順序去重後用 ", " 接起來。
    _trans_container_nos = re.findall(r"Cont No\s*:\s*(\S+)", text)
    header["container_no"] = (
        ", ".join(dict.fromkeys(_trans_container_nos)) if _trans_container_nos else None
    )

    # 這種帳單沒有到達日/開船日/提單/主提單/啟運港/材積/Shipper 資訊 (帳單
    # 上完全沒有印這些欄位，不是抓不到，是本來就不適用)，留空給
    # expand_to_rows() 補 N/A。Order No. 現在是逐筆費用各自帶自己的值
    # (見 _trans_extract_items())，這裡的抬頭預設值留 None，沒有費用明細
    # 帶值時才會用到 (整張帳單抓不到任何費用行的防禦性情況)。
    for code in ("arrive_date", "onboard_date", "bl_no", "mbl_no",
                 "port_of_loading", "volume", "shipper", "order_no"):
        header[code] = None

    items = _trans_extract_items(text)
    if not items:
        items = [{"description": None, "amount": None}]

    # VAT：跟 KUEHNE NAGEL 一樣，這種帳單無論有幾筆費用明細，VAT 永遠只有
    # 「一個」整張帳單的總稅額 (印在 "VAT (11%) 327.250" 這一行)，不是每筆
    # 費用各自的稅額，所以不塞進某一筆費用明細裡，額外附加一筆「只有 vat、
    # 沒有 amount/order_no」的 item，展開成獨立的一列，Order No. 留 None
    # 讓 expand_to_rows() 補 N/A (這一列本來就沒有對應的 DO No.)。
    #
    # ⚠️ 2026-10 修正 (使用者提供新版正確答案 OK_VAT.xlsx 明確要求)：這一列
    # 的 Description/費用名稱欄位不能留空 (之前是 None → 補 N/A)，要填
    # "VAT (11%)" 這個費用名稱字串，百分比直接照抄 PDF 印的數字 (不要寫死
    # 11，避免萬一哪張帳單印的稅率不是 11% 時字串對不上)。
    _trans_vat_m = re.search(r"VAT\s*\((\d+)%\)\s*([\d.,]+)", text)
    vat_amount = _trans_clean_amount(_trans_vat_m.group(2)) if _trans_vat_m else None
    if vat_amount is not None:
        items.append({"description": f"VAT ({_trans_vat_m.group(1)}%)",
                      "amount": None, "order_no": None, "vat": vat_amount})

    return {"header": header, "items": items}


# ===========================================================================
# 供應商 8：PT. FEMARIA BUANA CARGO (單頁、單張發票，費用明細表格)
# ===========================================================================
#
# 版面特徵：抬頭欄位分散在多行、常常跟右邊另一個欄位擠在同一行 (例如
# "To : Pouchen Indonesia,PT Invoice IDR No. : 53299/PCI/INV/2026")，用
# 「遇到下一個已知欄位關鍵字就停止擷取」的方式抓值。
#
# 費用明細行格式："編號.(代碼)-費用名稱 中間的參考碼 金額"，例如：
#   "1.(602)-LIFTOFF HJS/K20260136472IHM 699.300,00"
#   "5.HANDLING CHARGES PPh 23 300.000,00"     (中間參考碼可能是兩個字 "PPh 23")
#   "4.BIAYA SEGEL CONTAINER - 25.000,00"       (中間參考碼可能只是一個 "-")
# 金額都是最後一欄 (Amount IDR)，因為 Amout USD / Kurs 兩欄是空的，
# pdfplumber 抽取出來的文字只剩一個數字。
#
# ⚠️ 2026-09 修正 (使用者明確確認)：「描述」欄位要保留完整原文，包含開頭的
# "(代碼)-" 前綴跟後面真正的參考/追蹤號碼 (例如 "(601)-LIFTON BSA/K1-1223501"
# 整段都要留)；只有當中間那個位置本身就只是「PPh 23」或單一個「-」這種純
# 佔位符號 (代表這筆費用沒有參考號碼) 時才把它拿掉，其餘一律照抄 PDF 原文。
# 舊版程式曾經無條件拿掉 "(代碼)-" 前綴跟參考號碼，跟這次使用者提供的正確
# 答案不符，已經修正、並回頭把 test_samples/FEMARIA/sample1_ref.xlsx 也
# 訂正成同一套規則 (詳見下面 _femaria_extract_items() 的說明)。
#
# 費用明細表格還有一個排版陷阱：有些費用 (目前看到的是 "(401)-STORAGE/
# WAREHOUSE" 這筆倉租費) 描述文字太長，會被拆成三行：
#   "(401)-STORAGE/WAREHOUSE"                  <- 這筆費用的『前段』標籤，
#                                                  單獨一行、沒有編號也沒有金額
#   "3. NPCT1/NPCT/20260829/00102... 2.208.624,00"  <- 編號 + 參考號碼 + 金額
#   "BANKADM/ STAMP"                           <- 這筆費用的『後段』標籤，
#                                                  單獨一行、緊接在編號行後面
# 正確答案要把這三行重組成
# "(401)-STORAGE/WAREHOUSEBANKADM/ STAMP NPCT1/NPCT/20260829/00102..."
# (前段跟後段直接黏在一起、中間不留空白，然後空一格接編號行自己的參考
# 號碼)。判斷「下一行是不是這筆費用的後段續行」的依據是：只有在這筆費用
# 前面已經有一行『前段』還沒被用掉時，才去看下一行是不是續行；單行費用
# (前面沒有累積任何前段) 後面即使緊接著別的東西，也不會被誤吞。
_FEMARIA_DESC_FIXUPS = {
    "THC-TERMINALHANDLINGCHARGE": "THC-TERMINAL HANDLING CHARGE",
}

_FEMARIA_NUMBERED_LINE = re.compile(
    r"^(?P<num>\d+)\.\s*(?P<rest>.+?)\s+(?P<amount>[\d.]+,\d{2})\s*$"
)
_FEMARIA_STOP_MARKER = re.compile(r"jumlah\s*transaksi", re.IGNORECASE)


def detect_femaria(text: str) -> bool:
    return "FEMARIA BUANA CARGO" in text.upper()


def _femaria_parse_date(text: Optional[str]) -> Optional[str]:
    """'2026-01-09' (YYYY-MM-DD) -> '09.01.2026'，統一成跟其他供應商一樣
    的 'DD.MM.YYYY'。
    """
    if not text:
        return text
    m = re.match(r"(\d{4})-(\d{1,2})-(\d{1,2})", text.strip())
    if not m:
        return text
    year, month, day = m.groups()
    return _format_date_en(day, month, year)


def _femaria_clean_amount(text: Optional[str]) -> Optional[int]:
    """印尼式數字 '2.276.380,00' (句點千分位、逗號小數) -> 2276380。"""
    if not text:
        return None
    text = text.strip().split(",")[0].replace(".", "")
    return int(text) if text.lstrip("-").isdigit() else None


def _femaria_clean_desc(text: Optional[str]) -> Optional[str]:
    """不拿掉 '(代碼)-' 前綴 (使用者要求保留完整原文)，只修正已知的沾黏
    文字 (用子字串取代，不要求整段字串完全相符，因為這段文字現在可能夾在
    前綴/參考號碼中間)。"""
    if not text:
        return text
    text = text.strip()
    for bad, good in _FEMARIA_DESC_FIXUPS.items():
        text = text.replace(bad, good)
    return text


def _femaria_strip_ref_placeholder(text: str) -> str:
    """去掉句尾純佔位符號的「參考號碼」："... PPh 23" 或 "... -"，這兩種
    代表「這筆費用沒有參考/追蹤號碼」，不是真正的內容；其餘真正的參考
    號碼 (例如 "BSA/K1-1223501") 一律保留，不在這裡處理。"""
    text = re.sub(r"\s+-\s*$", "", text)
    text = re.sub(r"\s+PPh\s*23\s*$", "", text, flags=re.IGNORECASE)
    return text.strip()


def _femaria_add_space_after_comma(value: Optional[str]) -> Optional[str]:
    """'Pouchen Indonesia,PT' -> 'Pouchen Indonesia, PT'。"""
    if not value:
        return value
    return re.sub(r",(\S)", r", \1", value.strip())


def _femaria_clean_placeholder_dash(value: Optional[str]) -> Optional[str]:
    """'BL/AWB No. : -' 這種欄位值整個就是一個 '-'，代表帳單上沒有填這個
    資訊 (不是真的提單號碼叫 '-')，回傳 None 讓 expand_to_rows() 補 N/A。
    """
    if value is None:
        return None
    return None if value.strip() == "-" else value


_FEMARIA_VOLUME_PATTERN = re.compile(
    r"Detail\s*pty\s*/\s*Gross_wt\s*/\s*:\s*(.+?)\s*/\s*\d+\s*KGS",
    re.IGNORECASE,
)


def _femaria_parse_volume(text: str) -> Optional[str]:
    """'Detail pty /Gross_wt/ : (1x20 FT) /0 KGS /0Cubic' 只有一組貨櫃
    資訊時，正確答案只留括號裡面的內容 ('1x20 FT')；但遇到像
    '(1x20 FT) (3x40 FT) (3x40 HQ) /0 KGS /0Cubic' 這種同一張帳單裝多種
    櫃型/批次的情況，正確答案要連括號跟全部幾組一起保留
    ('(1x20 FT) (3x40 FT) (3x40 HQ)')，不能只抓第一組就停。
    """
    m = _FEMARIA_VOLUME_PATTERN.search(text)
    if not m:
        return None
    raw = m.group(1).strip()
    groups = re.findall(r"\([^)]*\)", raw)
    if len(groups) <= 1:
        single = re.match(r"^\((.+)\)$", raw)
        return single.group(1).strip() if single else raw
    return raw


def _femaria_extract_items(text: str) -> List[Dict]:
    """逐行處理，見上面區塊註解說明的「三行拆分費用」重組規則。"""
    items: List[Dict] = []
    pending: List[str] = []
    started = False
    lines = text.split("\n")
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line:
            i += 1
            continue
        if _FEMARIA_STOP_MARKER.search(line):
            break

        m = _FEMARIA_NUMBERED_LINE.match(line)
        if m:
            started = True
            rest = _femaria_strip_ref_placeholder(m.group("rest"))
            prefix = "".join(pending)
            pending = []
            # 只有「這筆費用前面已經有未使用的前段文字」時，才去看下一行
            # 是不是這筆費用的後段續行，避免把下一筆費用的前段誤吞進來。
            if prefix and i + 1 < len(lines):
                nxt = lines[i + 1].strip()
                if nxt and not re.match(r"^\d+\.", nxt) and not _FEMARIA_STOP_MARKER.search(nxt):
                    prefix = f"{prefix}{nxt}"
                    i += 1
            desc = f"{prefix} {rest}".strip() if prefix else rest
            items.append({
                "description": _femaria_clean_desc(desc),
                "amount": _femaria_clean_amount(m.group("amount")),
                "vat": None,
            })
        elif started:
            pending.append(line)
        # 還沒出現過第一筆編號費用之前的雜訊列 (表頭文字等) 一律忽略。
        i += 1
    return items


def parse_femaria(text: str) -> Dict:
    header: Dict[str, Optional[str]] = {}

    header["supplier"] = _search(r"^(PT\.\s*FEMARIA\s*BUANA\s*CARGO)", text)
    header["consignee"] = _femaria_add_space_after_comma(
        _search(r"To\s*:\s*(.+?)\s+Invoice\s+IDR\s+No", text)
    )
    header["invoice_no"] = _search(r"Invoice\s+IDR\s+No\.\s*:\s*(\S+)", text)
    header["invoice_date"] = _femaria_parse_date(
        _search(r"Jakarta\s*,\s*(\d{4}-\d{1,2}-\d{1,2})", text)
    )
    # 材積統一寫法 (見 _fmt_volume)："(1x20 FT) (3x40 HQ)" -> "1X20, 3X40HQ"
    header["volume"] = _volume_from_text(_femaria_parse_volume(text))
    header["vessel"] = _search(r"Vessel\s*/\s*Voyage\s*:\s*(.+?)\s+ATA", text)
    header["bl_no"] = _femaria_clean_placeholder_dash(
        _search(r"BL/AWB\s+No\.\s*:\s*(\S+)", text)
    )
    header["mbl_no"] = header["bl_no"]
    header["shipper"] = _search(r"Shipper\s*:\s*(.+?)\s+SPJK\s*/\s*SPJM\s*Date", text)

    # 這種帳單沒有到達日/開船日/啟運港/目的港/貨櫃號碼/Order No.，留空給
    # expand_to_rows() 補 N/A (SPJK/SPJM Date、ATA、Uitslag Date 印出來的都是
    # 假的佔位日期 '0000-00-00 00:00:00'，不是真的日期，所以不擷取)。
    for code in ("order_no", "arrive_date", "onboard_date",
                 "port_of_loading", "port_of_discharge", "container_no"):
        header[code] = None

    # 這家供應商帳單沒有單獨的 VAT 項目、也沒有整張帳單合計的 VAT 總額，
    # 所以每筆費用明細的 vat 一律是 None，讓 expand_to_rows() 補 N/A，不用
    # 額外寫擷取規則。
    items = _femaria_extract_items(text)
    if not items:
        items = [{"description": None, "amount": None, "vat": None}]

    return {"header": header, "items": items}


# ===========================================================================
# 供應商 9：PT. EXPRESS MAXIMUM (單頁、單張發票，費用明細表格)
# ===========================================================================
#
# 版面特徵：費用明細每一列在 PDF 裡實際橫跨兩行 (SHIPPER 欄位名稱、ATTN
# 欄位人名太長會換行接到下一行，例如 "BIG" 換行接 "CORPORATION")，但這兩個
# 欄位都不是正確答案要比對的欄位，所以直接用 fullmatch 只認第一行 (有完整
# 9 個欄位、以兩個逗號分隔數字結尾的那一行)，換行的接續行 (只有零星文字、
# 對不上這個樣式) 直接跳過即可，不需要特別處理續行合併。
#
# 費用明細行的 9 個欄位依序是：
#   DATE  SHIPPER  AWB_NO  DESCRIPTION  ATTN  C/T  W/T  CHARGE(USD)
#   CHARGE(IDR)  TAX(IDR)
# 正確答案的 Amount 欄位對應 CHARGE(IDR) (倒數第二個數字)，不是 CHARGE(USD)
# 也不是最後的 TAX(IDR)。到達日/開船日/提單號碼/主提單號碼都是這一列自己
# 的 DATE/AWB_NO，不是整張帳單共用一個值，所以每筆費用都各自帶自己的
# arrive_date/onboard_date/bl_no/mbl_no，讓 expand_to_rows() 做逐筆覆蓋
# (即使這次的樣本兩筆費用剛好同一個 AWB/日期，未來遇到同一張發票裡有多個
# 不同貨運批次時也不會出錯)。
_EXPRESS_ITEM_PATTERN = re.compile(
    r"^\d{1,2}/[A-Za-z]{3}/\d{2}\s+(?P<shipper>.+?)\s+(?P<awb>[A-Z]{2,10}\d{4,})\s+"
    r"(?P<desc>[A-Z]+)\s+\S+\s+"
    r"[\d.]+\s+[\d.]+\s+[\d.,]+\s+(?P<amount>[\d,]+)\s+[\d,]+$"
)
_EXPRESS_DATE_PATTERN = re.compile(r"^(\d{1,2})/([A-Za-z]{3})/(\d{2})")


def detect_express(text: str) -> bool:
    # DHL 快遞帳單的託運人可能是 EXPRESS MAXIMUM (2026-11-03 低等級 SRGR003191724)
    if _is_dhl_express_bill(text):
        return False
    return "EXPRESS MAXIMUM" in text.upper()


def _express_parse_long_date(text: Optional[str]) -> Optional[str]:
    """'1 September 2026' -> '01.09.2026' (跟 HYPER_MEGA 共用的英文月份
    全名對照表 _EN_MONTHS_FULL)。
    """
    if not text:
        return text
    m = re.match(r"(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})", text.strip())
    if not m:
        return text
    day, month_name, year = m.groups()
    month = _EN_MONTHS_FULL.get(month_name.lower())
    if not month:
        return text
    return _format_date_en(day, month, year)


def _express_parse_item_date(text: Optional[str]) -> Optional[str]:
    """'26/Aug/26' (DD/英文月份縮寫/YY) -> '26.08.2026'，年份只有兩位數，
    這張帳單樣本都是 2000 年後的日期，補成 20YY。
    """
    if not text:
        return text
    m = _EXPRESS_DATE_PATTERN.match(text.strip())
    if not m:
        return text
    day, month_abbr, year_2digit = m.groups()
    month = _EN_MONTHS_ABBR.get(month_abbr.lower())
    if not month:
        return text
    return _format_date_en(day, month, f"20{year_2digit}")


def _express_clean_amount(text: Optional[str]) -> Optional[int]:
    """英式千分位逗號 '3,737,160' -> 3737160。"""
    if not text:
        return None
    text = text.strip().replace(",", "")
    return int(text) if text.isdigit() else None


def _express_extract_items(text: str) -> List[Dict]:
    """逐行掃描費用明細表格區塊，只認完整的 9 欄費用行 (換行的續行文字對
    不上樣式，直接被跳過)。每筆費用各自帶自己的 arrive_date/onboard_date/
    bl_no/mbl_no (都來自同一行的 DATE/AWB_NO)，交給 expand_to_rows() 做
    逐筆覆蓋。這是「海運/多筆 AWB」那種版面才有的表格，走空運「DETAILS OF
    PAYMENT」版面 (見 _express_extract_payment_items()) 的帳單這裡會抓不到
    任何一行，回傳空列表。
    """
    items: List[Dict] = []
    for line in text.split("\n"):
        stripped = line.strip()
        m = _EXPRESS_ITEM_PATTERN.match(stripped)
        if not m:
            continue
        date_m = _EXPRESS_DATE_PATTERN.match(stripped)
        item_date = _express_parse_item_date(date_m.group(0)) if date_m else None
        awb = m.group("awb").strip()
        items.append({
            "description": m.group("desc").strip(),
            "amount": _express_clean_amount(m.group("amount")),
            "arrive_date": item_date,
            "onboard_date": item_date,
            "bl_no": awb,
            "mbl_no": awb,
        })
    return items


# 空運「DETAILS OF PAYMENT」版面的費用行，例如：
#   "Air Freight Charge $ 3.700 $ 166.500 Rp 2,794,869"
#   "Costoms Clearance Fee Rp 250,000"
# 費用名稱後面可能有 0～多組 "$ 數字" (美金單價/小計)，最後一定是
# "Rp 金額" (印尼盾金額，才是正確答案要的 AMOUNT)。"Total"/"Sub. Total"/
# "Tax (...)"/"Deposit" 這些彙總列雖然格式很像，但不是真正的費用項目，
# 要另外排除。
_EXPRESS_PAYMENT_ITEM_PATTERN = re.compile(
    r"^(?P<desc>[A-Za-z][A-Za-z .]*?)\s+(?:\$\s*[\d,]+\.?\d*\s+)*Rp\.?\s*(?P<amount>[\d,]+)$"
)
_EXPRESS_PAYMENT_ITEM_SKIP_PATTERN = re.compile(
    r"^(total|sub\.?\s*total|grand\s*total|tax|deposit)\b", re.IGNORECASE
)


def _express_extract_payment_items(text: str) -> List[Dict]:
    """空運帳單「DETAILS OF PAYMENT」表格版面 (跟 _express_extract_items()
    的海運多筆 AWB 表格是兩種完全不同的版面，同一家供應商依貨運方式各自
    印出不同格式的帳單)。逐行掃描，只認「費用名稱 + (可選)美金單價 +
    Rp 印尼盾金額」這種格式，Total/Sub. Total/Grand Total (含 "GRAND TOTAL
    in IDR" 這種後面還帶文字的變化)/Tax(...)/Deposit 這些彙總列要排除，
    不是真正的費用明細。
    """
    items: List[Dict] = []
    for line in text.split("\n"):
        stripped = line.strip()
        m = _EXPRESS_PAYMENT_ITEM_PATTERN.match(stripped)
        if not m:
            continue
        desc = m.group("desc").strip()
        if _EXPRESS_PAYMENT_ITEM_SKIP_PATTERN.match(desc):
            continue
        items.append({
            "description": desc,
            "amount": _express_clean_amount(m.group("amount")),
        })
    return items


def parse_express(text: str) -> Dict:
    header: Dict[str, Optional[str]] = {}

    # 公司名稱固定就是這家供應商，不用每次都從 PDF 抓：有些帳單的抬頭
    # logo 用特殊字型印刷，pdfplumber 抽出來的文字會變成每個字母重複好
    # 幾次的亂碼 (例如 "PPPPTTTT....EEEEXXXXPPPPRRRREEEE..." 其實是
    # "PT.EXPRESS MAXIMUM")，與其花力氣解碼亂碼字型，不如直接固定這個
    # 值，兩種帳單版面都適用。
    header["supplier"] = "PT.EXPRESS MAXIMUM"
    header["consignee"] = _search(r"COMPANY\s*:\s*(.+?)\s*$", text)
    header["invoice_no"] = _search(r"INVOICE\s+NO\s*:\s*(\S+)", text)
    header["invoice_date"] = _express_parse_long_date(
        _search(r"Tangerang\s*,\s*(\d{1,2}\s+[A-Za-z]+\s+\d{4})", text)
    )

    # 這種帳單沒有 Order No./啟運港/目的港/材積/船名/貨櫃號碼，留空給
    # expand_to_rows() 補 N/A。
    for code in ("order_no", "port_of_loading", "port_of_discharge",
                 "volume", "vessel", "container_no"):
        header[code] = None

    items = _express_extract_items(text)
    if items:
        # 海運/多筆 AWB 版面：到達日/開船日/提單號碼/主提單號碼改成逐筆
        # 費用各自帶自己的值 (見 _express_extract_items())，這裡不用整張
        # 發票共用一個值。
        for code in ("arrive_date", "onboard_date", "bl_no", "mbl_no"):
            header[code] = None
    else:
        # 空運「DETAILS OF PAYMENT」版面：整張發票只有一組 DATE/HAWB/MAWB，
        # 所有費用項目共用同一個值 (不像海運版面每筆費用各自的 AWB 可能不
        # 同)。HAWB (House AWB，供應商自己的貨運單號) 對應 B/L NO.，
        # MAWB (Master AWB，航空公司的主提單號，格式含空白例如
        # "180 4357 0774") 對應 MBL NO.，跟 DHL/其他供應商「提單/主提單」
        # 欄位的用法一致。這種版面沒有 Arrive Date 的概念 (空運當天直飛，
        # 帳單只印一個 DATE)，留空給 expand_to_rows() 補 N/A。
        header["arrive_date"] = None
        header["onboard_date"] = _express_parse_long_date(
            _search(r"^DATE\s*:\s*(\d{1,2}\s+[A-Za-z]+\s+\d{4})", text)
        )
        header["bl_no"] = _search(r"^HAWB\s*:\s*(\S+)", text)
        header["mbl_no"] = _search(r"^MAWB\s*:\s*(.+?)\s*$", text)
        items = _express_extract_payment_items(text)

    if not items:
        items = [{"description": None, "amount": None}]

    return {"header": header, "items": items}


# ===========================================================================
# 帳單金額稽核：從各供應商帳單原文抓出「未稅總額」(Total (Excl. VAT) /
# Sub Total / SUBTOTAL / Net value…，各供應商命名不同)，讓
# extract_utils.audit_invoice_totals() 拿去跟系統擷取到的費用明細加總互相
# 核對，一致就不用管，不一致就跳出警示 (見 app.py / verify_app.py)。
#
# 這裡只是「抓數字」，直接沿用各供應商自己既有的金額格式清理函式
# (千分位符號、小數點慣例每家都不一樣)，抓不到就回傳 None，代表這張帳單
# 這次沒辦法稽核 (不算「不一致」，呼叫端不會顯示警示)。
# ===========================================================================

def _dwiharta_extract_total(text: str) -> Optional[int]:
    m = _search(r"Sub\s*Total\s+([\d,]+)", text)
    if not m:
        return None
    m = m.replace(",", "")
    return int(m) if m.isdigit() else None


def _dwiharta_amount(pattern: str, text: str) -> Optional[int]:
    m = _search(pattern, text)
    m = m.replace(",", "") if m else None
    return int(m) if m and m.isdigit() else None


def _dwiharta_extract_vat_total(text: str) -> Optional[int]:
    """帳單合計區的 "V A T 201,348" (每筆費用各自的 VAT 欄加總)。"""
    return _dwiharta_amount(r"(?m)^[ \t]*V\s?A\s?T[ \t]+([\d,]+)[ \t]*$", text)


def _dwiharta_extract_grand_total(text: str) -> Optional[int]:
    """"E.& O.E GRAND TOTAL 37,479,532" = Sub Total + V A T。"""
    return _dwiharta_amount(r"GRAND\s*TOTAL\s+([\d,]+)", text)


def _kn_extract_total(text: str) -> Optional[int]:
    # "SUBTOTAL IDR 1,521,098 167,321" 是 Sales Invoice 費用明細行上的英式
    # 數字 (逗號千分位、無小數)，要用 _kn_clean_amount_comma_thousands()，
    # 不是給 Faktur Pajak 印尼式數字用的 _kn_clean_amount()。
    return _kn_clean_amount_comma_thousands(_search(_KN_SUBTOTAL_PATTERN, text))


def _kn_extract_grand_total(text: str) -> Optional[int]:
    # "INVOICE TOTAL IDR 1,688,419" 是含稅總額 (= SUBTOTAL + VAT)，用來做
    # 『未稅加總 + VAT 加總 = 含稅總額』的稽核 (見
    # extract_utils.audit_invoice_totals())。跟上面的 SUBTOTAL 是不同行，
    # 用 "INVOICE TOTAL" 這個獨有字樣區分，不會跟 SUBTOTAL 那一行搶到。
    return _kn_clean_amount_comma_thousands(_search(_KN_GRAND_TOTAL_PATTERN, text))


def _indo_extract_grand_total(text: str) -> Optional[int]:
    """注意：INDOPROSTIME (EXPRESS/TRANSPORT) 都是 multi_page 供應商，text
    是『一頁』的文字。帳單上印的 "Total" 是含稅總額 (如果這張帳單有
    V.A.T. 的話，已經把 VAT 加進去了)，所以要註冊成 extract_grand_total
    (跟『擷取到的費用明細加總 + VAT 加總』互相稽核)，不是 extract_total
    (未稅總額)——這家供應商帳單本文沒有單獨印出未稅小計。
    退款單 (CREDIT NOTE) 的 Total 印成負數 (例如 'Total -14,749,333')，
    但費用明細改抓成正數 (_indo_credit_note_items())，這裡要去掉負號取
    絕對值，才能跟明細加總對上，不然會被判成 NO_TOTAL_AUDIT (查無總額)。"""
    raw = _search(r"^Total\s+(-?[\d,]+(?:\.\d{2})?)\s*$", text)
    return _indo_clean_amount(raw.lstrip("-")) if raw else None


def _hyper_extract_total(text: str) -> Optional[int]:
    """注意：HYPER_MEGA 是 multi_page 供應商，text 是『一頁』的文字。"""
    return _hyper_clean_amount_id(_search(r"Sub\s*Total\s+([\d,.]+)", text))


def _yje_tata_extract_total(text: str) -> Optional[int]:
    """YJE_TATA 是合併群組，同一份 PDF 可能混著 3 種版面 (YJE 英文費率表、
    TATA 印尼文 INVOICE 收據、TATA 稅務收據)，各自的未稅小計標示方式跟
    金額格式都不同，依序嘗試；都抓不到就回傳 None (這一頁不稽核，不是
    「不一致」——例如 YJE 英文費率表目前還沒有對應的規則)。
    """
    # TATA A/F 空運帳單：表格下方的 "A/F 41.631.725" 小計行 (見 TATA 第三種格式的稽核說明)
    total = _tata_af_total_line(text, "A/F")
    if total is not None:
        return total
    # TATA PYI 月結帳單："SUB-TOTAL 9.860.284" (沒有 "Rp"，見 PYI 格式說明)
    m = _search(r"^SUB-TOTAL\s+([\d.]+)\s*$", text)
    if m:
        return _tata_af_clean_amount(m)
    m = _search(r"SUB-TOTAL\s+Rp\s+([\d,]+)", text)
    if m:
        return _tata_clean_amount(m)
    # ⚠️ 2026-11 修正：部分 NOMOR INVOICE 收據把 "Subtotal" 跟金額印成
    # "Subtotal: 42.157.835" (冒號緊接在字後面，中間沒有空白)，原本的
    # "Subtotal\s+" 只吃得到空白，吃不到冒號，整個抓不到值，這一頁就變成
    # 沒有稽核 (NO_TOTAL_AUDIT)，信心被迫降為「低」。改成冒號可有可無。
    m = _search(r"Subtotal\s*:?\s*([\d.,]+)", text)
    if m:
        return _tata_receipt_clean_amount(m)
    # TATA classic 掃描版「NON REIMBURSEMENT HANDLING FEE」單筆收據 (HE 開頭
    # 發票)：上面幾種 SUB-TOTAL/Subtotal 字樣都配不到 (這個版面的金額跟文字
    # 標籤常脫節，見 _tata_he_subtotal() 的說明)，直接用同一個退路函式。
    # ⚠️ 2026-11-24 抽樣「PYI JANUARI 2025」發現：PYI 月結帳單每筆品項是
    # "3 HANDLING FEE 2024006335 Rp 355,320" (HANDLING FEE 跟金額之間還夾著
    # 一個 HAWB 參考號)，_tata_he_subtotal() 設計給 HE classic 單筆收據用
    # (標籤後面緊接著就是金額，沒有夾雜其他數字)，套用到 PYI 頁會把夾在中間
    # 的參考號誤當成金額 (差到幾十億，整張稽核報「嚴重不一致」)。這個退路只
    # 適用 tata_classic 版面，PYI 本來就沒有「未稅小計」這個標籤 (直接從品項
    # 跳到 PPN/TOTAL)，不該套用，抓不到就該回傳 None (不稽核)，不要用這個
    # 退路硬猜。
    if _yje_tata_classify(text) == "tata_classic":
        return _tata_he_subtotal(text)
    return None


def _yje_tata_extract_grand_total(text: str) -> Optional[int]:
    """TATA 稅務發票 (classic 格式) 本身印的 "TOTAL" 已經是含稅總額 (=
    SUB-TOTAL + PPN)，用來做『擷取到的費用明細加總 + VAT 加總 = 含稅
    總額』的稽核 (見 extract_utils.audit_invoice_totals())。用「行首就是
    TOTAL」限定，不能只找 "TOTAL" 字樣，否則會跟前面 "SUB-TOTAL ..." 那
    一行搶到 (那一行不是以 "TOTAL" 開頭，是 "SUB-TOTAL" 開頭，一般不會
    誤配，這裡額外加 ^ 錨點更保險)；YJE 英文費率表跟 TATA 稅務收據目前
    還沒有對應的含稅總額規則，抓不到就回傳 None (不稽核，不是「不
    一致」)。
    """
    # TATA A/F 空運帳單：表格下方的 "TOTAL AMOUNT 46.211.215" (A/F + VAT 12% + DECLARE，見 DECLARE 欄位說明)
    total = _tata_af_total_line(text, "TOTAL AMOUNT")
    if total is not None:
        return total
    # TATA PYI 月結帳單："TOTAL 10.944.915" (沒有 "Rp"、也沒有 "AMOUNT"，見 PYI 格式說明)
    m = _search(r"^TOTAL\s+([\d.]+)\s*$", text)
    if m:
        return _tata_af_clean_amount(m)
    m = _search(r"^TOTAL\s+Rp\s+([\d,]+)\s*$", text)
    if m:
        return _tata_clean_amount(m)
    # ⚠️ 2026-11 修正：NOMOR INVOICE 收據的含稅總額印成 "Total: 42.443.835"
    # (字首小寫 "T"、冒號緊接字後、句點千分位)，跟前面兩種格式都不同，原本
    # 完全沒有對應規則，這一頁的含稅總額抓不到，整張發票信心被迫降為「低」。
    m = _search(r"^Total\s*:?\s*([\d.]+)\s*$", text)
    if m:
        return _tata_receipt_clean_amount(m)
    # ⚠️ 2026-11-22 抽樣掃描版發現：NOMOR INVOICE 收據的 "Total" 整個標籤有時
    # 被 OCR 漏讀 (跟左欄資訊併成同一行後消失)，改找 "Sisa Tagihan" (未付
    # 餘額)：這些帳單抽樣時都還沒收到款，餘額等於含稅總額。
    m = _search(r"Sisa\s*Tagihan\s*\|?\s*:?\s*([\d.]+)\s*$", text)
    if m:
        return _tata_receipt_clean_amount(m)
    # TATA classic 掃描版「NON REIMBURSEMENT HANDLING FEE」單筆收據 (HE 開頭
    # 發票)：帳單印的 TOTAL 數字常常讀錯位數 (OCR 版面問題，見
    # _tata_he_subtotal() 的說明)，含稅總額改用印尼「DPP Nilai Lain」公式算
    # (未稅金額 × 1.11 = 未稅 + VAT 11%)，比相信 OCR 讀到的 TOTAL 文字可靠。
    # ⚠️ 2026-11-24：同上 extract_total() 的理由，這個退路只適用
    # tata_classic，不要套到 PYI 頁 (PYI 品項行標籤跟金額之間常夾著參考號，
    # 會誤算)。
    if _yje_tata_classify(text) != "tata_classic":
        return None
    subtotal = _tata_he_subtotal(text)
    return round(subtotal * 1.11) if subtotal is not None else None


def _trans_extract_total(text: str) -> Optional[int]:
    """注意：TRANS_DAYA_PRIMA 是 multi_page 供應商，text 是『一頁』的文字。

    這裡要跟系統擷取出來的「所有費用明細加總」(不含 VAT 那一列) 互相核對，
    但帳單上的 "Sub Total" 只是主費用表格 (Service Description 那個表格)
    的未稅小計，不包含 "Cost Description" 那個小表格裡的額外雜費 (例如
    Biaya LOLO/Biaya Penumpukan)——這些雜費另外加總成 "Other Cost" 這個
    獨立欄位，沒有雜費的帳單這裡會印 "Other Cost 0"。所以這裡要用
    「Sub Total + Other Cost」才會跟 (主費用 + Cost Description 費用) 的
    加總對得起來，單用 Sub Total 核對，有雜費的帳單一定會被誤判成不一致。
    """
    sub_total = _trans_clean_amount(_search(r"Sub\s*Total\s+([\d.,]+)", text))
    other_cost = _trans_clean_amount(_search(r"Other\s*Cost\s+([\d.,]+)", text))
    if sub_total is None:
        return None
    return sub_total + (other_cost or 0)


def _trans_extract_grand_total(text: str) -> Optional[int]:
    """注意：TRANS_DAYA_PRIMA 是 multi_page 供應商，text 是『一頁』的文字。

    帳單右下角單獨一行印著 "Total 14.982.004" (= Sub Total + VAT + Other
    Cost，含稅總額)，用來做『未稅加總 + VAT 加總 = 含稅總額』的稽核 (見
    extract_utils.audit_invoice_totals())。要用「行首就是 Total」限定，
    不能只找 "Total" 字樣，否則會跟前面 "Sub Total ..." 那一行搶到。
    """
    return _trans_clean_amount(_search(r"^Total\s+([\d.,]+)\s*$", text))


def _femaria_extract_total(text: str) -> Optional[int]:
    # "Jumlah Transaksi : 7 Total : 7.499.546,00" 跟 "Total\nJumlah
    # Transaksi : 10 86.999.502,00" 兩種排版都有出現過 ("Total" 字樣位置
    # 因為 pdfplumber 斷行方式不同而前後不定)，統一只抓「Jumlah Transaksi
    # : 數字」後面緊接著的那個金額，不管前面有沒有多一個 "Total :"。
    return _femaria_clean_amount(
        _search(r"Jumlah\s*Transaksi\s*:\s*\d+\s*(?:Total\s*:\s*)?([\d.,]+)", text)
    )


def _express_extract_total(text: str) -> Optional[int]:
    return _express_clean_amount(_search(r"TOTAL\s+\$\s*[\d.]+\s+([\d,]+)\s+[\d,]+", text))


def _pan_extract_total(text: str) -> Optional[int]:
    return _pan_clean_amount(_search(r"Sub\s*Total\s+([\d,.]+)", text))


def _pancaran_extract_total(text: str) -> Optional[int]:
    return _pancaran_clean_amount(_search(r"Sub\s*Total\s+([\d,]+)", text))


def _dhl_extract_total(text: str) -> Optional[int]:
    if _dhl_is_forwarding(text):
        # 未稅小計 "SUBTOTAL 7.316.854" (不含 PPN)；月結單一份 PDF 裡好幾張
        # 發票各自一個 SUBTOTAL，要全部加總才能跟全部發票的費用明細加總
        # 做稽核 (2026-11-24 低等級 DGF 月結單，見 _parse_dhl_forwarding())
        amounts = [a for a in (_dhl_fwd_amount(v) for v in re.findall(r"SUBTOTAL\s+([\d.,]+)", text))
                   if a is not None]
        return sum(amounts) if amounts else None
    if _dhl_is_inbound_charges(text):
        # 進口代墊費用的未稅小計 "Sub-Total 27,826,122 265,129"
        return _dhl_clean_amount(_search(r"Sub-Total\s+([\d,]+)", text))
    return _dhl_clean_amount(_search(r"Total\s+Amount\s*\(IDR\)\s+(-?[\d,]+)", text))


def _dsv_extract_total(text: str) -> Optional[int]:
    """注意：DSV 是 multi_page 供應商，text 是『一頁』的文字。
    頁首有 "INVOICE ID610295705 ORIGINAL/COPY" 時回傳 {發票號碼: 總額}，直接歸給這張。
    費用說明可能提到另一張發票 ("THE ALREADY BILL UNDER ID610295704")，核心用「頁面上
    出現的發票號碼」歸屬時會配錯張 (2026-10-30 GLOSTAR_12DECEMBER：705 的小計配給 704)。"""
    # 掃描檔的數字間可能有空白 ("SUBTOTAL 240 . 067"、"SUBTOTAL 2 5 8 .12 3"、"SUBTOTAL 1.2 50 421"，
    # 2026-11-02 掃描 EDC1103787/EDC1107472/EDC1591126)：抓數字、空白、點，去掉空白後要是「數字與點」才採用
    # 標籤跟數字之間可能有表格框線雜訊 ("SUBTOTAL| 1.526.656"、"SUBTOTAL] 1.150.000")，
    # 結尾的 "L" 也可能整個漏讀 ("SUBTOTA 900.000"，2026-11-15 掃描 EDC1591119/EDC1591125/
    # EDC1591126/RAF0492357 第 2 頁)：標籤只要求到 "SUBTOTA"，"L" 跟雜訊字元都當作選填。
    raw = _search(r"SUBTOTAL?[^\d\n]{0,3}(\d[\d .]{0,20}\d|\d)", text)
    nospace = re.sub(r"\s", "", raw) if raw else ""
    total = _dsv_clean_amount(nospace) if re.fullmatch(r"\d+(?:\.\d+)*", nospace) else None
    # 副本 (COPY) 的附屬頁跟正本的附屬頁內容相同，也會印出一樣的 SUBTOTAL；
    # 品項擷取已經用 detect_dsv() 排除副本頁，這裡的小計擷取也要排除，否則
    # 同一張發票的未稅總額被正本+副本各算一次，變成明細加總的 2 倍
    # (2026-11-23 使用者回報 DSV-辨識等級(低) 大量 TOTAL_NET_MISMATCH)
    if total is not None and _dsv_is_copy_only(text):
        return None
    # CREDIT NOTE 頁也要能歸屬自己的小計 (2026-11-14 HARDASES_16OKTOBER)
    inv = _dsv_invoice_no(
        _search(r"^(?:INVOICE|CREDIT\s+NOTE)\s+([I1]D\d+)\b", text)) if total is not None else None
    return {inv: total} if inv else total


def _evergreen_extract_grand_total(text: str) -> Optional[int]:
    """帳單最下面獨立一行、只有 "IDR 數字" 的那一行是含稅總額 (VAT 已經
    算進去的最終應付金額)。"""
    return _evergreen_clean_amount(_search(r"^IDR\s+([\d,]+(?:\.\d+)?)\s*$", text))


def _evergreen_extract_vat(text: str) -> Optional[int]:
    """"VAT IDR 197,638.00" 是整張帳單只有一個的稅額總計 (不是逐筆費用
    各自的稅額)，跟 KUEHNE_NAGEL/TRANS_DAYA_PRIMA/APL 一樣另外獨立成一筆
    合成列 (見 _evergreen_extract_items())，不要跟費用明細混在一起算。"""
    return _evergreen_clean_amount(_search(r"VAT\s+IDR\s+([\d,]+(?:\.\d+)?)", text))


def _evergreen_extract_total(text: str) -> Optional[int]:
    """EVERGREEN_LOGISTICS 帳單原文沒有直接寫『未稅總額』，只有『含稅總額』
    (獨立一行、只有 "IDR 數字") 跟 "VAT IDR 數字" 兩個數字，未稅總額 =
    含稅總額 - VAT。
    """
    grand_total = _evergreen_extract_grand_total(text)
    vat = _evergreen_extract_vat(text)
    if grand_total is None or vat is None:
        return None
    return grand_total - vat


# --- DWIHARTA Excel 對帳彙總表 rekap (使用者 2026-10-28：要當帳單擷取) --------
# 一張工作表好幾個發票區塊 (2026-10-28 抽樣 "rekap 202602")：發票號碼 INJK-2602-0896
# 在表頭上方，每列一趟車，TRUCKING 到 JUMLAH 之前都是費用，"TOTAL" 列勾稽，
# 下方簽名日期 "Jakarta, 13 Feb 2026" 當發票日期。沒有稅額 (稅在 PDF 發票上)。
# rekap 表的簽名日期月份：2025 年的檔案寫 "Okt"、"Agst" 縮寫 (不影響 PDF 用的 INDO_MONTHS)
_DWIHARTA_SHEET_MONTHS = {**INDO_MONTHS, "okt": 10, "agst": 8, "agt": 8, "des": 12}


def _dwiharta_sign_date(text: str) -> Optional[str]:
    """簽名行 "Jakarta, 08 Juni 2026" -> "08 Jun 2026"；抓不到回傳 None。"""
    m = re.search(r"Jakarta\s*,\s*(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})", text, re.I)
    if not m:
        return None
    month = _DWIHARTA_SHEET_MONTHS.get(m.group(2).lower()) or next(
        (i for i in range(1, 13) if datetime.date(2000, i, 1).strftime("%b").lower()
         == m.group(2)[:3].lower()), None)
    if not month:
        return None
    return datetime.date(int(m.group(3)), int(month), int(m.group(1))).strftime("%d %b %Y")


def _dwiharta_sheets(book) -> Tuple[List[Dict], List[Dict]]:
    docs, totals = [], []
    for _, rows in book.sheets:
        heads = [i for i, r in enumerate(rows)
                 if {"TRUCKING", "JUMLAH", "FEET"} <= {_vn_text(c).strip().upper() for c in r}]
        for n, head in enumerate(heads):
            stop = heads[n + 1] if n + 1 < len(heads) else len(rows)
            above = " ".join(_vn_text(c) for r in rows[max(0, head - 7):head] for c in r if c not in (None, ""))
            inv = re.findall(r"INJK-\d{4}-\d{4}", above)
            if not inv:
                continue
            labels = [_vn_text(c).strip().upper() for c in rows[head]]
            start, end = labels.index("TRUCKING"), labels.index("JUMLAH")
            cont_col = next((k for k, v in enumerate(labels) if "CONTAINER" in v), None)
            feet_col = labels.index("FEET")
            consignee = next((_vn_text(c).strip() for r in rows[max(0, head - 7):head] for c in r
                              if _vn_text(c).strip().upper().startswith("PT.")), None)

            def label(k):
                sub = _vn_text(_vn_cell(rows[head + 1], k)).strip()
                return re.sub(r"\s+", " ", f"{_vn_text(rows[head][k]).strip()} {sub}").strip()

            # 簽名日期：取 "PT.DWIHARTA LOGISTICS" 正上方那一格 (M 欄)；抓不到才掃整段文字
            above = [_vn_text(_vn_cell(rows[i - 1], k)) for i in range(head + 1, stop)
                     for k, c in enumerate(rows[i]) if "DWIHARTA LOGISTICS" in _vn_text(c).upper()]
            date = next((d for d in map(_dwiharta_sign_date, above) if d), None)
            items, total = [], None
            for r in rows[head + 1:stop]:
                text = " ".join(_vn_text(c) for c in r if c not in (None, ""))
                is_total = re.search(r"\bTOTAL\b", text.upper()) is not None
                # 明細列以 JUMLAH 欄有金額為準：有的明細列 NO. 欄空白，原本會漏掉
                if not is_total and total is None and _vn_num(_vn_cell(r, end)) is not None:
                    box = _vn_text(_vn_cell(r, cont_col)).strip() if cont_col is not None else ""
                    feet = _vn_text(_vn_cell(r, feet_col)).strip()
                    extra = {"container_no": box if re.search(r"\d", box) else None,
                             "volume": f"1X{feet}" if re.fullmatch(r"\d{2}'?", feet) else None}
                    for k in range(start, end):
                        amount = _vn_amount(_vn_cell(r, k))
                        if amount:
                            items.append({"description": label(k), "amount": amount, "vat": None, **extra})
                elif total is None and is_total:
                    total = _vn_num(_vn_cell(r, end))
                if date is None:
                    date = _dwiharta_sign_date(text)
            if not items:
                continue
            docs.append({"header": {"invoice_no": inv[-1], "supplier": "PT. DWIHARTA LOGISTINDO",
                                    "consignee": consignee, "invoice_date": date}, "items": items})
            totals.append({"invoice_no": inv[-1], "total": total, "grand_total": None, "final_total": None})
    # 同一發票號碼出現在兩個區塊 (2026-10 rekap 202603：整段 copy 貼上)：費用重複兩次，
    # 備註成原帳單問題；金額稽核照常列 ERROR (使用者 2026-10-31 確認)
    counts: Dict[str, int] = {}
    for t in totals:
        counts[t["invoice_no"]] = counts.get(t["invoice_no"], 0) + 1
    for t in totals:
        if counts[t["invoice_no"]] > 1:
            t["note"] = "原帳單問題：同一張表重複列出此發票，費用重複兩次"
    return docs or [{"header": {}, "items": [{"description": None, "amount": None}]}], totals


register_supplier(
    "DWIHARTA", "PT. DWIHARTA LOGISTINDO", detect_dwiharta, parse_dwiharta,
    extract_total=_dwiharta_extract_total,
    extract_vat_total=_dwiharta_extract_vat_total,
    extract_grand_total=_dwiharta_extract_grand_total,
    sheet_parse=lambda book: _dwiharta_sheets(book)[0], sheet_totals=lambda book: _dwiharta_sheets(book)[1],
)
register_supplier(
    "KUEHNE_NAGEL", "KUEHNE NAGEL INDONESIA", detect_kuehne_nagel, parse_kuehne_nagel,
    extract_total=_kn_extract_total, extract_grand_total=_kn_extract_grand_total,
    invoice_page=kn_invoice_page,
    # FA Single Invoice 後面約 20 頁是掃描附件：不 OCR (一份 1~7 分鐘 → 1~2 秒)
    ocr_attachments=False,
)
register_supplier(
    "INDOPROSTIME_EXPRESS", "PT. INDO PROSTIME EXPRESS", detect_indoprostime, parse_indoprostime,
    multi_page=True, extract_grand_total=_indo_extract_grand_total,
)
register_supplier(
    "INDOPROSTIME_TRANSPORT", "PT. INDO PROSTIME TRANSPORT",
    detect_indoprostime_transport, parse_indoprostime_transport,
    multi_page=True, extract_grand_total=_indo_extract_grand_total,
)
register_supplier(
    "MAERSK", "PT MAERSK LOGISTICS INDONESIA", detect_maersk, parse_maersk,
    extract_total=_maersk_extract_total, extract_grand_total=_maersk_extract_grand_total,
)
register_supplier(
    "HYPER_MEGA", "PT. HYPER MEGA SHIPPING", detect_hyper_mega, parse_hyper_mega,
    multi_page=True, extract_total=_hyper_extract_total,
)
register_supplier(
    "YJE_TATA", "YJE (ShenZhen) International Logistics / PT TATA HARMONI SARANATAMA",
    detect_yje_or_tata, parse_yje_or_tata, multi_page=True,
    extract_total=_yje_tata_extract_total,
    extract_grand_total=_yje_tata_extract_grand_total,
    page_text=_tata_pouyuen_pages,
    # ⚠️ 2026-11-24 TH20250865 樣本：tata_receipt 子格式有些發票跨兩個實體
    # 頁，第 2 頁只印出貨資訊/PPN 小結，沒有收件人名稱，見
    # extract_utils_streamlit.py 的 register_supplier() 說明。
    backfill_fields=("consignee",),
)
register_supplier(
    "TRANS_DAYA_PRIMA", "PT. TRANS DAYA PRIMA", detect_trans, parse_trans,
    multi_page=True, extract_total=_trans_extract_total,
    extract_grand_total=_trans_extract_grand_total,
)
register_supplier(
    "FEMARIA", "PT. FEMARIA BUANA CARGO", detect_femaria, parse_femaria,
    extract_total=_femaria_extract_total,
)
# ===========================================================================
# 供應商 10：PT. PAN EKSPRES INTERNATIONAL (單頁、單張發票，費用明細表格)
# ===========================================================================
#
# 版面特徵：左右兩欄並排 (跟 DWIHARTA 類似)，例如同一列左邊是收件公司/
# 抬頭欄位，右邊緊接著 WO.No/Inv.No/Inv.Date 等欄位，用「遇到下一個已知
# 欄位關鍵字就停止擷取」的方式抓值。CONSIGNEE 比較特殊：「TO :」跟它的值
# 不在同一行 (那一行右邊剛好被 "WO.No : ..." 佔走)，值是接在下一行、
# 銜接到 "Inv.No" 關鍵字前面。
#
# 到達日/開船日分別對應 ETA (估計到達時間) / ETD (估計出發時間)，日期格式
# 是 'DD-Mon-YYYY' (三字英文月份縮寫)，沿用 MAERSK 已定義的
# _EN_MONTHS_ABBR 對照表。
#
# 費用明細行格式："編號 費用名稱 數量 單位 幣別 單價 金額"，例如：
#   "1 HANDLING SERVICE 1 Dokumen IDR 450,000.00 450,000.00"
# 表頭本身就明寫最後一欄是 "Amount"，所以直接取最後一個數字。
def detect_pan_ekspres(text: str) -> bool:
    return "PAN EKSPRES INTERNATIONAL" in text.upper()


_PAN_ITEM_PATTERN = re.compile(
    r"^\d+\s+(?P<desc>.+?)\s+[\d.]+\s+\S+\s+[A-Z]{3}\s+[\d,]+\.\d{2}\s+"
    r"(?P<amount>[\d,]+\.\d{2})$"
)


def _pan_parse_date(text: Optional[str]) -> Optional[str]:
    """'09-Sep-2026' -> '09.09.2026' (跟 MAERSK/TRANS_DAYA_PRIMA 共用的
    英文月份縮寫對照表 _EN_MONTHS_ABBR)。
    """
    if not text:
        return text
    m = re.match(r"(\d{1,2})-([A-Za-z]{3})-(\d{4})", text.strip())
    if not m:
        return text
    day, month_abbr, year = m.groups()
    month = _EN_MONTHS_ABBR.get(month_abbr.lower())
    if not month:
        return text
    return _format_date_en(day, month, year)


def _pan_clean_amount(text: Optional[str]) -> Optional[int]:
    """'450,000.00' (逗號千分位、句點小數) -> 450000。"""
    if not text:
        return None
    text = text.strip().replace(",", "")
    try:
        return int(round(float(text)))
    except ValueError:
        return None


def _pan_extract_items(text: str) -> List[Dict]:
    items: List[Dict] = []
    for line in text.split("\n"):
        m = _PAN_ITEM_PATTERN.match(line.strip())
        if not m:
            continue
        items.append({
            "description": m.group("desc").strip(),
            "amount": _pan_clean_amount(m.group("amount")),
        })
    return items


def parse_pan_ekspres(text: str) -> Dict:
    header: Dict[str, Optional[str]] = {}

    header["supplier"] = _search(r"^(PT\.\s*PAN\s*EKSPRES\s*INTERNATIONAL)", text)
    header["consignee"] = _search(r"TO\s*:.*?\n\s*(.+?)\s+Inv\.No", text)
    header["invoice_no"] = _search(r"Inv\.No\s*:\s*(\S+)", text)
    header["invoice_date"] = _pan_parse_date(
        _search(r"Inv\.Date\s*:\s*(\d{1,2}-[A-Za-z]{3}-\d{4})", text)
    )
    header["bl_no"] = _search(r"BL\.No\s*:\s*(\S+)", text)
    header["mbl_no"] = header["bl_no"]
    header["vessel"] = _search(r"Vessel\s*:\s*(.+?)\s*$", text)
    header["port_of_loading"] = _search(r"POL\s*:\s*(.+?)\s+No AJU", text)
    header["port_of_discharge"] = _search(r"POD\s*:\s*(.+?)\s+Party", text)
    # 材積統一寫法 (見 _fmt_volume)：散貨用 "Measurement : 3" (CBM)，沒有才用
    # "Gross Weight : 1296" (KG)；"Party : 48 ROLLS" 是件數，不是材積
    header["volume"] = _fmt_volume(cbm=_search(r"Measurement\s*:\s*([\d.]+)", text),
                                   kg=_search(r"Gross Weight\s*:\s*([\d.]+)", text))
    header["arrive_date"] = _pan_parse_date(
        _search(r"ETA\s*:\s*(\d{1,2}-[A-Za-z]{3}-\d{4})", text)
    )
    header["onboard_date"] = _pan_parse_date(
        _search(r"ETD\s*:\s*(\d{1,2}-[A-Za-z]{3}-\d{4})", text)
    )

    # 這種帳單沒有 Order No./貨櫃號碼 (Container No 這欄印出來但值是空的)，
    # 留空給 expand_to_rows() 補 N/A。
    header["order_no"] = None
    header["container_no"] = None

    items = _pan_extract_items(text)
    if not items:
        items = [{"description": None, "amount": None}]

    return {"header": header, "items": items}


register_supplier(
    "EXPRESS_MAXIMUM", "PT.EXPRESS MAXIMUM", detect_express, parse_express,
    extract_total=_express_extract_total,
)
register_supplier(
    "PAN_EKSPRES", "PT. PAN EKSPRES INTERNATIONAL",
    detect_pan_ekspres, parse_pan_ekspres,
    extract_total=_pan_extract_total,
)


# ===========================================================================
# 供應商 11：PT. PANCARAN SRIKANDI LOGISTIK (單頁、單張發票，費用明細表格)
# ===========================================================================
#
# 版面特徵：
#   - Invoice No 的標籤跟值分兩行印出 ("Invoice No:" 換行才是
#     "INV.2609.0014")。
#   - REFERENCE NO. (對應 Order No.) 跟 Container No. 這兩個欄位的值都很
#     長，會換行接到下一行，而且換行處常常跟右邊另一欄的文字擠在同一行
#     (例如 REFERENCE NO. 那一行右邊接著 Qty/Commodity 說明文字)。正確
#     答案 Excel 裡這兩欄本身也是保留原本 PDF 斷行位置的多行文字 (用
#     '\n' 分段，比對時 normalize_value() 會把換行當空白處理，所以只要
#     斷行的文字內容跟順序一樣，斷在哪一行不影響比對結果)。
#   - REFERENCE NO. 只取「值」的第一個字詞 (中間用空白隔開的字才是接在
#     它後面的 Qty/Commodity 說明，不算 Order No. 的一部分)，續行同理只
#     取續行的第一個字詞。
#   - Container No. 沒有额外文字混在同一行，續行只要是「全部由大寫字母/
#     數字/逗號組成」的整行文字，就當作是還在延續同一個貨櫃號碼清單，
#     遇到不是這種格式的行 (例如換頁後單獨一個逗號、或後面的 Amount
#     表格) 就停止。
def detect_pancaran(text: str) -> bool:
    return "PANCARAN SRIKANDI LOGISTIK" in text.upper()


# 這家供應商的 VAT 是「每一筆品項自己的一欄」，不是像 TATA 那種另外獨立
# 一筆 PPN 列：同一張發票裡有些品項有印出 VAT 金額 (帶小數點，例如
# "27,500.00")、有些完全沒印 (留空)，所以 VAT 要接在 Amount 後面當成
# 「可選」的尾段來抓，抓不到就是 None (不是 0)。
_PANCARAN_ITEM_PATTERN = re.compile(
    r"^\d+\s+(?P<desc>.+?)\s+\d+\s+[\d,]+\s+(?P<amount>[\d,]+)"
    r"(?:\s+(?P<vat>[\d,]+\.\d+))?$"
)


def _pancaran_clean_amount(text: Optional[str]) -> Optional[int]:
    """'75,660,000' (逗號千分位、無小數) -> 75660000；
    VAT 欄位偶爾帶 '.00' 小數 (例如 '27,500.00') 一樣去掉小數部分取整數。"""
    if not text:
        return None
    text = text.strip().replace(",", "")
    text = text.split(".")[0]
    return int(text) if text.isdigit() else None


def _pancaran_extract_order_no(text: str) -> Optional[str]:
    lines = text.split("\n")
    for i, line in enumerate(lines):
        m = re.search(r"REFERENCE\s+NO\.\s*:\s*(\S+)", line)
        if not m:
            continue
        parts = [m.group(1)]
        if i + 1 < len(lines):
            nxt = lines[i + 1].strip()
            if nxt.startswith("/"):
                m2 = re.match(r"(\S+)", nxt)
                if m2:
                    parts.append(m2.group(1))
        return "\n".join(parts)
    return None


def _pancaran_extract_container_no(text: str) -> Optional[str]:
    # 陸運帳單 (INV.2510.0007~0012) 的 Container No. 欄印車牌 ("B 9197 PCC,")：照抄，不要改擷取規則。
    # 使用者 2026-10-30 確認是原帳單問題，登記在 validation_streamlit.KNOWN_SOURCE_ISSUES["PANCARAN"]
    lines = text.split("\n")
    for i, line in enumerate(lines):
        m = re.search(r"JOB\s+NO\.\s*:\s*\S+\s+(.+)$", line)
        if not m:
            continue
        parts = [m.group(1).strip()]
        prev = lines[i - 1].strip() if i else ""
        # 貨櫃清單在 JOB NO. 上一行，最後一個號碼被切開
        # ("…,DENU9999888,TCLU" + "JOB NO. : EXPJK25110020 6576305,"，使用者 2026-10 樣本 INV.2511.0045)；
        # 也會切在英文字母中間 ("…,MTK" + "U4230035," INV.2505.0004、"…,BM" + "OU4893979," INV.2511.0044)：
        # 兩段英文字母合起來 4 碼才接
        tail = re.search(r"(?:^|,)([A-Z]{1,4})$", prev)
        head = re.match(r"([A-Z]{0,3})\d{7}\b", parts[0])
        if (tail and head and re.fullmatch(r"[A-Z0-9,]+", prev)
                and len(tail.group(1)) + len(head.group(1)) == 4):
            parts = [(prev + parts[0]).rstrip(",")]
        j = i + 1
        while j < len(lines):
            nxt = lines[j].strip()
            if len(nxt) > 1 and re.fullmatch(r"[A-Z0-9,]+", nxt):
                parts.append(nxt)
                j += 1
            else:
                break
        return "\n".join(parts)
    return None


def _pancaran_extract_items(text: str) -> List[Dict]:
    items: List[Dict] = []
    for line in text.split("\n"):
        m = _PANCARAN_ITEM_PATTERN.match(line.strip())
        if not m:
            continue
        items.append({
            "description": m.group("desc").strip(),
            "amount": _pancaran_clean_amount(m.group("amount")),
            "vat": _pancaran_clean_amount(m.group("vat")) if m.group("vat") else None,
        })
    return items


def _pancaran_extract_grand_total(text: str) -> Optional[int]:
    """'GRAND TOTAL 8,913,458' 本身就是含稅總額 (= Sub Total + V A T)。"""
    return _pancaran_clean_amount(_search(r"GRAND\s+TOTAL\s+([\d,]+)", text))


# REFERENCE NO. 那一行 (跟它的續行) 右邊其實還擠著 "Qty :" 欄位的值
# (雙欄排版被 pdfplumber 併成同一行)：
#   "REFERENCE NO. : 94079840 EXPOR - 1x40HC"
#        -> Order No. = "94079840"，Qty(=Volume) = "EXPOR - 1x40HC"
#   "REFERENCE NO. : PYI-...167 LCL - 13x40HC LCL - 2xBOXCDDLCL -"
#   "/171/175/176/178/180/181/182 1xBOXFUSO"
#        -> Order No. 兩行合併，Volume 兩行合併
# 正確答案範本裡，"EXPOR -"/"IMPOR -" 這種單純的出口/進口標記會被拿掉，
# 只留真正的材積內容 (例如 "EXPOR - 1x40HC" -> "1x40HC")；但其他像
# "LCL - 13x40HC" 這種不是出口/進口標記的字樣則照原樣保留。
_PANCARAN_EXPOR_IMPOR_PREFIX_RE = re.compile(r"^(?:EXPOR|IMPOR)\s*-\s*", re.IGNORECASE)


def _pancaran_extract_volume(text: str) -> Optional[str]:
    lines = text.split("\n")
    for i, line in enumerate(lines):
        m = re.search(r"REFERENCE\s+NO\.\s*:\s*(\S+)\s+(.+)$", line)
        if not m:
            continue
        parts = [m.group(2).strip()]
        if i + 1 < len(lines):
            nxt = lines[i + 1].strip()
            if nxt.startswith("/"):
                m2 = re.match(r"\S+\s+(.+)$", nxt)
                if m2:
                    parts.append(m2.group(1).strip())
        value = "\n".join(p for p in parts if p)
        value = _PANCARAN_EXPOR_IMPOR_PREFIX_RE.sub("", value)
        return value or None
    return None


def parse_pancaran(text: str) -> Dict:
    header: Dict[str, Optional[str]] = {}

    header["supplier"] = _search(r"A\.N\.\s*(PT\..+?)\s*$", text)
    header["consignee"] = _search(r"CONSIGNEE\s*:\s*(.+?)\s*$", text)
    header["invoice_no"] = _search(r"Invoice\s+No\s*:\s*\n\s*(\S+)", text)
    header["invoice_date"] = _express_parse_long_date(
        _search(r"DATE\s*:\s*(\d{1,2}\s+[A-Za-z]+\s+\d{4})", text)
    )
    header["order_no"] = _pancaran_extract_order_no(text)
    header["container_no"] = _pancaran_extract_container_no(text)
    header["bl_no"] = _search(r"JOB\s+NO\.\s*:\s*(\S+)", text)
    # REFERENCE NO. 只寫裝載方式 (例如 "LCL"，沒有任何數字) 時不是單號，
    # Order No. 改用 JOB NO. (使用者提示，例如 INV.2509.0051)
    if header["order_no"] and not re.search(r"\d", header["order_no"]):
        header["order_no"] = header["bl_no"]
    # 材積統一寫法 (見 _fmt_volume，使用者 2026-10-27)：卡車車型也照「數量X車型」，
    # "LCL - 13x40HC LCL - 2xBOXCDDLCL - 1xBOXFUSO" -> "13X40HC, 2XBOXCDD, 1XBOXFUSO"
    raw_volume = _pancaran_extract_volume(text)
    boxes = re.findall(r"(\d+)\s*[xX]\s*([A-Za-z0-9]+?)(?=LCL|FCL|[^A-Za-z0-9]|$)", raw_volume or "")
    header["volume"] = _fmt_volume(containers=boxes) or raw_volume
    header["shipper"] = _search(r"(?m)^SHIPPER\s*:\s*(.+?)(?:;|\s*$)", text)

    pol_pod = _search(r"(?m)^POL\s*/\s*POD\s*:\s*(.+)$", text)
    if pol_pod and "/" in pol_pod:
        pol, pod = pol_pod.split("/", 1)
        header["port_of_loading"] = pol.strip() or None
        header["port_of_discharge"] = pod.strip() or None
    else:
        header["port_of_loading"] = pol_pod
        header["port_of_discharge"] = None

    # 沒有船名時帳單印 ". / ." 或 "- / -"：照抄原文 (使用者答案)，驗證層把
    # 「船名沒有文字」列為 PANCARAN 的例外
    header["vessel"] = _search(r"(?m)^VESSEL\s+NAME\s*:\s*(.+)$", text)

    # 這種帳單沒有到達日/開船日/主提單號碼，留空給 expand_to_rows() 補 N/A。
    for code in ("arrive_date", "onboard_date", "mbl_no"):
        header[code] = None

    items = _pancaran_extract_items(text)
    if not items:
        items = [{"description": None, "amount": None, "vat": None}]

    return {"header": header, "items": items}


register_supplier(
    "PANCARAN", "PT. PANCARAN SRIKANDI LOGISTIK",
    detect_pancaran, parse_pancaran,
    extract_total=_pancaran_extract_total,
    extract_grand_total=_pancaran_extract_grand_total,
)


# ===========================================================================
# 供應商 12：PT BIROTIKA SEMESTA / DHL EXPRESS
# ===========================================================================
#
# ⚠️ 2026-09 重新設計：DHL 帳單第 1 頁是「彙總表」(依服務類型/費用類型列出
# 全發票的合計金額)，第 2 頁以後才是「各票 (Air Waybill) 各自的費用明細」
# (每一個 Air Waybill Number 是一票獨立的貨物，各自有自己的起訖地、日期、
# 基本運費、額外費用明細)。舊版程式只抓第 1 頁彙總表 (等於把全發票所有票
# 的同類費用加總成一筆)，沒有拆到「每一票」的層級，也沒有 bl_no/起訖港/
# 日期這些明細欄位；使用者要求整套重寫，改成從第 2 頁以後逐票拆解，
# bl_no/onboard_date/port_of_loading/port_of_discharge 都是「每一票各自
# 的值」(用 item 覆寫抬頭欄位的機制處理，見 parse_dhl_regular())。
#
# 本供應商同時有兩種實際見過的帳單子格式，用 _dhl_is_regular(text) 判斷
# 走哪一條路：
#
# (A) 「一般」格式 (_parse_dhl_regular)：PDF 有內嵌文字層 (或 OCR 品質
#     夠好)，第 2 頁以後的表頭有 "Air Waybill Number" / "Shippers
#     Reference" 字樣，每一票的主要那一行長相固定：
#       "<AWB> [Shippers Reference...] <日期> <起運地代碼>, <起運地地區>
#        <目的地代碼>, <目的地地區> EXPRESS <重量><重量代碼?> <件數>
#        <基本運費> <VAT金額> <稅別代碼> <含稅小計>"
#     後面接著的幾行 (跟寄件人/收件人地址擠在同一行) 才是這一票的「額外
#     費用」明細，每一行格式是 "<費用名稱> <金額> <VAT金額> <稅別代碼>
#     <含稅小計>"。因為費用名稱前面常常黏著寄件人/收件人名稱、地址這些
#     雜訊文字 (版面把好幾欄硬擠成一行)，沒辦法單純用「這一行開頭的大寫
#     單字」來判斷費用名稱，改成先從第 1 頁「Analysis of Extra Charges」
#     區塊 (這裡沒有跟其他欄位擠在一起，乾淨可靠) 動態收集「這張發票實際
#     出現過的額外費用名稱」當作白名單，再拿這份白名單去比對第 2 頁以後
#     雜訊行裡「費用名稱 金額 VAT 代碼 小計」這個固定樣式，就能準確從
#     雜訊中挑出正確的費用名稱，不會被前面的地址/人名文字誤導。基本運費
#     (每一票主要那一行) 的服務名稱固定使用第 1 頁彙總表的「Type of
#     Service」欄位值 (例如 "EXPRESS WORLDWIDE NONDOC")，因為同一張發票
#     裡每一票用的都是同一種服務。
#
# (B) 「掃描檔關務/完稅費用」格式 (_parse_dhl_scanned_customs)：本系統
#     第一家掃描檔供應商，PDF 沒有文字層，全部文字要靠 OCR 備援機制辨識，
#     常見於「DUTIES & TAXES」這種基本運費是 0、只有進口稅捐相關費用的
#     帳單。OCR 出來的第 2 頁明細表格式比 (A) 更不規則 (欄位常常對不齊、
#     稅別/VAT 欄位可能整個缺漏)，(A) 的固定樣式規則套不上去，維持原本
#     專門處理這種格式的邏輯 (第 1 頁彙總表 + Analysis of Extra Charges
#     區塊逐行擷取，比對第 2 頁明細只抓 Air Waybill Number/日期，其餘
#     欄位這種格式本來就沒有更細的資訊可拆)。
#
# parse_dhl() 先嘗試 (A)，抓不到任何一票 (代表不是這種乾淨格式) 才 fall
# back 到 (B)，不用額外去判斷「是不是掃描檔」。


def _is_dhl_express_bill(text: str) -> bool:
    """DHL Express 國內/快遞帳單 (供應商抬頭 "PT BIROTIKA SEMESTA/DHL EXPRESS")。
    託運人、收件人、附件 (Faktur Pajak) 常印 EXPRESS MAXIMUM、KUEHNE NAGEL、
    DWIHARTA 等名稱，這些供應商先註冊、detect 只看字串，會先把 DHL 帳單認走，
    所以他們的 detect 要先呼叫這裡排除 (2026-11-03 低等級 SRGR003191724/002928462/003150988)。"""
    upper = text.upper()
    return "BIROTIKA SEMESTA" in upper and "DHL EXPRESS" in upper


def detect_dhl(text: str) -> bool:
    upper = text.upper()
    # "BIROTIKA SEMESTA" 是這家供應商的公司全名，比「DHL-VNPT」排除閘門更specific：
    # 越南出貨到印尼的帳單，附件常混一張越南海關收據，上面也印著 "DHL - VNPT"，
    # 會被閘門誤擋掉真正的 BIROTIKA SEMESTA 帳單 (2026-11-24 D000799338/D000803090)。
    if "BIROTIKA SEMESTA" in upper:
        return True
    if _is_dhl_vnpt(text):
        return False
    # 緬甸 MM10 Hutchison 帳單 (suppliers_myanmar_streamlit.py) 的附件偶爾夾帶
    # 真正的 DHL 快遞託運單，整份 PDF 的文字 (detect_supplier() 用
    # extract_text_from_pdf() 合併全部頁面) 會混進 "DHL EXPRESS" 字樣，把這份
    # Hutchison 帳單誤判成 DHL (2026-12-24 樣本 20251000.pdf)。MM10 自己的
    # detect 比對第 1 頁重新 OCR 過的文字才找得到帳單內容，這裡用公司全名排除，
    # 不影響其他真正的 DHL 帳單 (不會印這幾個字)。"HUTCHISON LOGISTICS
    # MYANMAR" 這個公司全名本身在部分掃描檔會被OCR拼錯 (Hutchlson等)，排除
    # 失敗，另外加信頭 logo 字樣 (has_hutchison_logistics_header()，向量版
    # 文字，比掃描本文穩定) 當備援排除依據 (使用者 2026-12-29 抽查發現)；
    # 要同時比對到 "LOGISTICS"，Hutchison Ports 集團其他子公司的單據也印
    # 同一個 logo 但不印 LOGISTICS，不應該被這裡排除；logo 本身也可能被
    # OCR 誤讀單一字元，所以用寬鬆 regex 而非純字串比對，見該函式說明。
    if "HUTCHISON LOGISTICS MYANMAR" in upper or has_hutchison_logistics_header(upper):
        return False
    # 柬埔寨 KH04 DHL Express (Cambodia) Ltd. 帳單 (suppliers_cambodia_streamlit.py)
    # 也印著 "DHL EXPRESS"，會被這裡先認走；用這家公司的稅籍號碼 (VAT No.
    # L001-100045197) 排除，不影響其他真正的 DHL 帳單 (2026-12-25)。
    if "L001-100045197" in text:
        return False
    return "DHL EXPRESS" in upper or _dhl_is_forwarding(text)


def _dhl_fix_ocr_zero(value: Optional[str]) -> Optional[str]:
    """OCR 常把發票編號裡的數字 '0' 認成英文字母 'O'，這裡換回數字 0。
    例外：BDO 開頭是帳單本身的前綴，保留字母 O (BDOIR00043036，使用者 2026-11-03 確認，
    可用檔名核對)，只換前綴之後的 O。"""
    if not value:
        return value
    if value.startswith("BDO"):
        return "BDO" + value[3:].replace("O", "0")
    return value.replace("O", "0")


def _dhl_parse_date(text: Optional[str]) -> Optional[str]:
    """'31-12-2024' (DD-MM-YYYY) -> '31.12.2024'。"""
    if not text:
        return text
    m = re.match(r"(\d{1,2})-(\d{1,2})-(\d{4})", text.strip())
    if not m:
        return text
    day, month, year = m.groups()
    return _format_date_en(day, month, year)


def _dhl_clean_amount(text: Optional[str]) -> Optional[int]:
    """'662,295' (逗號千分位、無小數) -> 662295。Credit Note 的負數 '-662,295' 也回傳正數：
    退款單金額一律寫正數，負數由本機 local_quality 處理 (2026-11-01 使用者規定)。"""
    if not text:
        return None
    text = text.strip().replace(",", "").lstrip("-")
    return int(text) if text.isdigit() else None


def _dhl_is_credit_note(text: str) -> bool:
    """DHL CREDIT NOTE (INBOUND/OUTBOUND CREDIT NOTE)：抬頭寫 "CREDIT NOTE"。"""
    return "CREDIT NOTE" in text.upper()


def _dhl_common_header(text: str) -> Dict[str, Optional[str]]:
    """兩種子格式共用的抬頭欄位 (收件人/供應商名稱/發票號碼/發票日期)。"""
    header: Dict[str, Optional[str]] = {}
    lines = text.split("\n")
    first_line = lines[0].strip()
    # CREDIT NOTE 的號碼照帳單印的字母 O 保留 (使用者 2026-11-03 確認 BDOIR...)，不換成 0
    fix_zero = (lambda v: v) if _dhl_is_credit_note(text) else _dhl_fix_ocr_zero
    # Credit Note 的抬頭標籤是 "Credit Number:" (2026-11-03 DHL CREDIT NOTE BDOIR00043483)
    # 標籤 OCR 常讀成 "Inveice"，用 Inv\w{2,5} 容許 (sample16/20 收件人 = Invoice Number 同一行左側文字)；
    # 標籤大小寫也可能被掃描成全小寫 "invoice Number:" (2026-11-24 低等級 JKTIR00901237、JKTZR00574164)，
    # 不分大小寫比對，否則會退到下面的 else 分支，把整行 (含 "invoice Number: ..." 殘字) 當成收件人
    m = re.search(r"^([^\n]+?)[ \t]+(?:Inv\w{2,5}|Credit)[ \t]+Number[ \t]*:", text,
                  re.MULTILINE | re.IGNORECASE)
    # 抬頭標籤 OCR 常讀成 "Inveice Number" 而對不上，改用第一行；第一行後面常黏 OCR 雜訊
    # (2026-11-04 DHL sample20："PT. BIROTIKA SEMESTA (ielanal ;")，只取公司全名
    birotika = re.match(r"(PT\.?\s*BIROTIKA\s+SEMESTA)\b", first_line, re.IGNORECASE)
    if m:
        header["consignee"] = m.group(1).strip()
    elif birotika:
        header["consignee"] = birotika.group(1)
    elif re.match(r"^(?:Inv\w{2,5}|Credit)\s+Number\s*:", first_line, re.IGNORECASE):
        # 另一種掃描版面：發票號碼標籤單獨佔第一行 (沒有收件人同行)，收件人公司名
        # 在下一個非空行 (2026-11-24 低等級 BDOIR00051385："Invoice Number: BDOIRO0051385"
        # 後空一行才是 "POU YUEN INDONESIA PT")，不能直接用 first_line 當收件人
        header["consignee"] = next((ln.strip() for ln in lines[1:] if ln.strip()), None)
    else:
        header["consignee"] = first_line or None
    header["supplier"] = _search(r"(PT\s+BIROTIKA\s+SEMESTA)\s*/\s*DHL\s+EXPRESS", text)
    if header["supplier"]:
        header["supplier"] = f"{header['supplier']} / DHL EXPRESS"

    # OCR 掃描版常把「標籤欄一整排、值欄一整排」分開掃描 (先四行標籤：
    # Invoice Number:/Account Number:/Tax ID:/Invoice Date:，空一行，再
    # 四行對應的值)，不是每個標籤緊接著自己的值；有文字層的版面則是
    # "Invoice Number: BDOIR00043036" 緊接在同一行。兩種都試，抓到哪個
    # 算哪個。
    m = re.search(
        r"(?:Invoice|Credit)\s+Number\s*:\s*\n"
        r"Account\s+Number\s*:\s*\n"
        r"Tax\s+ID\s*:\s*\n"
        r"Invoice\s+Date\s*:\s*\n\s*\n"
        r"(\S+)\n(\S+)\n(\S+)\n(\d{1,2}-\d{1,2}-\d{4})",
        text,
    )
    if m:
        header["invoice_no"] = fix_zero(m.group(1))
        header["invoice_date"] = _dhl_parse_date(m.group(4))
    else:
        # OCR 會把號碼切成 "JKTIRO 1003993"、"JKTIROO8 18492" (數字中間有空白)，
        # 先容許空白再把空白去掉 (2026-11-02 低等級 INV JKTIR01003993、DHL sample1)
        spaced = _search(r"(?:Invoice|Credit)\s+Number\s*:\s*([A-Za-z]{3,6}[O0]*\s*\d[\d ]{5,})", text)
        header["invoice_no"] = fix_zero(
            (spaced.replace(" ", "") if spaced else None)
            # 一定要有數字：掃描版有時把發票號碼印在標籤「前面」，OCR 順序
            # 亂掉後「Invoice Number:」後面接到的是別的欄位的文字 (例如
            # "MR."，2026-11-18 低等級 JKTZR00635043)，純 \S+ 會誤抓，
            # 加上至少一個數字才當候選，抓不到才退到下面的全文件掃描
            or _search(r"(?:Invoice|Credit)\s+Number\s*:\s*(\S*\d\S*)", text)
            or _search(r"\b([A-Z]{2,6}[O0-9]{6,})\b", text)
        )
        header["invoice_date"] = _dhl_parse_date(
            _search(r"Invoice\s+Date\s*:\s*\n?\s*(\d{1,2}-\d{1,2}-\d{4})", text)
        )
    if not header["invoice_date"]:
        # 掃描檔標籤常被 OCR 讀錯，例如 "inveice Date: 16-06-2026" (INV JKTIR01003993，2026-11-02)
        m = re.search(r"[Ii]nv\w{2,5}\s+Date\s*:\s*(\d{1,2}-\d{1,2}-\d{4})", text)
        if m:
            header["invoice_date"] = _dhl_parse_date(m.group(1))
    if not header["invoice_date"]:
        # INBOUND CHARGES INVOICE (D 開頭發票，2026-11-02 低等級 D000464655 等)：
        # 標籤只寫 "Date :"，日期格式是 DD/MM/YYYY，轉成 DD-MM-YYYY 再沿用上面的轉換
        # 標籤常被 OCR 讀成 "Data"/"Dato"/"Dale"/"Dalo"，冒號也可能讀成 ">" (2026-11-16
        # D000799338/D000794106)；壞掉的那一份數值通常不是純數字 (例如 "Q2/08/2026")，
        # 正規表示式會自動跳過，改抓後面乾淨的 "Payment Due Date" 那一份。
        m = re.search(r"(?<![A-Za-z])Da\w{1,2}\s*[:>]\s*(\d{1,2})/(\d{1,2})/(\d{4})", text)
        if m:
            header["invoice_date"] = _dhl_parse_date(f"{m.group(1)}-{m.group(2)}-{m.group(3)}")
    return header


# 這些抬頭欄位，這家供應商的帳單本身沒有共通值 (逐票才有，或這種子格式本來
# 就沒有)：各子格式 parse 完都要清空，避免殘留上一個樣本快取/預設值。4 個
# 子格式各自需要清的欄位不完全一樣 (有些欄位已經在前面抓到、不能清掉)，用
# keep 排除不要清的欄位。
_DHL_UNUSED_HEADER_FIELDS = (
    "order_no", "arrive_date", "mbl_no", "bl_no", "onboard_date",
    "port_of_loading", "port_of_discharge", "volume", "vessel", "container_no")


def _dhl_clear_unused_header(header: Dict, keep: Tuple[str, ...] = (),
                             use_setdefault: bool = False) -> None:
    for code in _DHL_UNUSED_HEADER_FIELDS:
        if code in keep:
            continue
        if use_setdefault:
            header.setdefault(code, None)
        else:
            header[code] = None


# ---------------------------------------------------------------------------
# (A) 一般格式：逐票 (Air Waybill) 拆解
# ---------------------------------------------------------------------------

# 數字前面可能有負號 "-"：Credit Note 的金額、件數、重量都是負數 (2026-11-03 BDOIR00043483)
# 服務名稱可能帶時間 ("EXPRESS 12:00 NONDOC" 保證正午送達，2026-11-16 JKTR002759007/
# JKTR002811899/JKTR003053585 低等級)：名稱中間要容許數字跟冒號。
_DHL_SERVICE_NAME_PATTERN = re.compile(
    r"Type of Service.*?\n(?:.*\n)*?"
    r"(?P<svc>[A-Z][A-Z0-9:/ &]+[A-Z])\s+-?\d+\s+-?[\d.]+\s+-?\d+\s+"
    r"-?[\d,]+\s+-?[\d,]+\s+-?[\d,]+\s+-?[\d,]+"
)
# 明細頁每一組服務類型結尾都有自己的小計行，例如：
#   "Service Sub Total - EXPRESS DOMESTIC 43.50 4 954,963 451,221 15,468 1,421,652"
#   "Service Sub Total - EXPRESS WORLDWIDE nondoc 0.50 1 614,980 290,578 9,961 915,519"
# 一張帳單可能混合多種服務類型 (例如 EXPRESS DOMESTIC + EXPRESS WORLDWIDE NONDOC
# 混開在同一張發票，2026-11-14 BDOR003153885)，每票要用「這一票之後、最近一個小計行」
# 的名稱當 Description，不能整張帳單套用同一個名稱 (之前都抓第 1 頁彙總表的第一列，
# 混合多服務類型時後面的票會被標成前面那一種服務)。
# 服務名稱可能帶時間 ("EXPRESS 12:00 nondoc" 保證正午送達，2026-11-16 JKTR003053585
# 低等級)：名稱中間要容許數字跟冒號。
_DHL_SERVICE_SUBTOTAL_PATTERN = re.compile(
    r"Service Sub Total - (?P<name>[A-Za-z][A-Za-z0-9:/ &]*[A-Za-z])\s+-?[\d.]+\s+-?\d+\s+"
    r"-?[\d,]+\s+-?[\d,]+\s+-?[\d,]+\s+-?[\d,]+"
)
_DHL_EXTRA_CHARGE_NAMES_PATTERN = re.compile(
    r"Analysis of Extra Charges.*?\n(?P<block>.*?)Total Extra Charges", re.DOTALL
)
# 名稱可能含 "-" ("NON-CONVEYABLE PIECE - WEIGHT 700,000"，2026-11-02 BDOIR00047737)
# 也可能帶時間 ("PREMIUM 12:00" 正午送達加收，2026-11-16 JKTR002759007/JKTR002811899/
# JKTR003053585 低等級)：名稱結尾可以是數字，中間容許數字跟冒號。
_DHL_EXTRA_CHARGE_NAME_LINE = re.compile(r"^([A-Z][A-Z0-9:/ &-]*[A-Z0-9])\s+-?[\d,]+\s*$", re.MULTILINE)

# 每一票主要那一行 (基本運費)，例如：
#   "7387602585 26-12-2024 XMN, FUJIAN PROVINCE BDO, BANDUNG EXPRESS 14.50
#    B 2 1,693,221 20,319 A 1,713,540"
#   "6278270375 1738854338 TL 1DN 27-12-2024 HKG, HONG KONG BDO, BANDUNG
#    EXPRESS 1.00W 1 467,761 5,613 A 473,374"  (AWB 後面多一段 Shippers
#    Reference，用 "(?:\s+\S.*?)?" 這種寬鬆寫法吃掉，不用管它實際內容)
# 起運/目的地各自是「代碼 (2-4 個大寫字母) + 逗號 + 地區名稱」，兩個地名
# 中間只隔一個空白 (跟 INDOPROSTIME/MAERSK 同款並排欄位排版問題)，靠
# 「目的地代碼一定是大寫字母」這個特徵切開，不用連續空白判斷。
_DHL_MAIN_LINE_PATTERN = re.compile(
    # AWB 和日期中間是 Shippers Reference (可能沒有)
    r"^(?P<awb>\d{6,12})(?:\s+(?P<ref>\S.*?))?\s+(?P<date>\d{1,2}-\d{1,2}-\d{4})\s+"
    # 地名可能有括號、句點、撇號、連字號 ("MAA, CHENNAI (MADRAS)"，2026-10-27 抽樣)、
    # 也可能有 "&" ("SZV, SUZHOU & SURROUNDING"，2026-11-14 BDOR003153885)
    r"(?P<ocode>[A-Z]{2,4}),\s*(?P<oregion>[A-Za-z][A-Za-z ().'\-&]*?)\s+"
    # 進口關稅類 (INBOUND REGULAR INVOICE) 的服務名稱是 "DUTIES & TAXES"，名稱可能在換行處斷開
    # (2026-11-03 BDOIR00049351)，所以 DUTIES 那一行只剩 "DUTIES &"
    r"(?P<dcode>[A-Z]{2,4}),\s*(?P<dregion>[A-Za-z][A-Za-z ().'\-&]*?)\s+(?:EXPRESS\s+|DUTIES\s*&\s*(?:TAXES\s+)?)"
    r"(?P<weight>-?[\d.]+)\s*[A-Z]?\s+(?P<items>-?\d+)\s+"
    # VAT 欄可能沒有 (DUTIES & TAXES 行只有 "Z" 代碼，例如 "0.00 0 0 Z 0")，沒有就當 0
    r"(?P<charge>-?[\d,]+)\s+(?:(?P<vat>-?[\d,]+)\s+)?[A-Z]\s+(?P<total>-?[\d,]+)\s*$",
    re.MULTILINE,
)


# 稅額調整行，例如 "A TAX CODE ADJUSTMENT 8 8" (VAT、含稅金額)
_DHL_TAX_ADJ_RE = re.compile(
    r"^(?P<desc>A TAX CODE ADJUSTMENT)\s+(?P<vat>[\d,]+)\s+[\d,]+\s*$", re.MULTILINE)


def _dhl_extract_charge_name_whitelist(text: str) -> List[str]:
    """從第 1 頁「Analysis of Extra Charges」區塊收集這張發票實際出現過
    的額外費用名稱，當作白名單去比對第 2 頁以後跟雜訊擠在同一行的費用
    明細，避免把地址/人名文字誤判成費用名稱 (見上面區塊註解)。"""
    m = _DHL_EXTRA_CHARGE_NAMES_PATTERN.search(text)
    if not m:
        return []
    names = _DHL_EXTRA_CHARGE_NAME_LINE.findall(m.group("block"))
    # 名稱長的排前面，避免比對時被同樣開頭的較短名稱截斷 (目前沒有這種
    # 案例，但先寫成通用寫法)。
    return sorted(set(n.strip() for n in names), key=len, reverse=True)


def _dhl_is_regular(text: str) -> bool:
    upper = text.upper()
    return "AIR WAYBILL" in upper and "SHIPPERS" in upper


def _parse_dhl_regular(text: str) -> Optional[Dict]:
    main_matches = list(_DHL_MAIN_LINE_PATTERN.finditer(text))
    if not main_matches:
        return None  # 不是這種乾淨格式，讓 parse_dhl() fall back 到 (B)

    svc_m = _DHL_SERVICE_NAME_PATTERN.search(text)
    service_name = svc_m.group("svc").strip() if svc_m else None

    # 每票各自的服務類型：取這一票之後最近一個「Service Sub Total」小計行的
    # 名稱；找不到 (沒有小計行的舊格式) 就退回整張帳單共用的 service_name。
    subtotal_matches = list(_DHL_SERVICE_SUBTOTAL_PATTERN.finditer(text))

    def _service_name_for(pos: int) -> Optional[str]:
        for sm in subtotal_matches:
            if sm.start() >= pos:
                return sm.group("name").strip().upper()
        return service_name

    whitelist = _dhl_extract_charge_name_whitelist(text)
    extra_pattern = None
    if whitelist:
        # 費用名稱可能被換行切開：跟地址擠在同一行的只有前半 ("…SHIPMENT VALUE
        # 170,000 1,870 A 171,870")，後半 ("PROTECTION") 落到下一行 (2026-10-31
        # BDOIR00044998)。所以除了完整名稱，也接受至少兩個字的前綴，再對回白名單
        # 裡的完整名稱，白名單的防誤判效果不變。
        # 另外，第一段夠長的單字也接受 (例如 "NON-CONVEYABLE" 在主行、"PIECE - WEIGHT" 落到下一行，
        # 2026-11-02 BDOIR00047737)；太短的單字 (FUEL) 不接受，避免誤判地址文字
        prefixes = {" ".join(n.split()[:k]) for n in whitelist
                    for k in range(1 if len(n.split()[0]) >= 6 else 2, len(n.split()) + 1)}
        alt = "|".join(re.escape(p) for p in sorted(prefixes, key=len, reverse=True))
        extra_pattern = re.compile(
            rf"(?P<desc>{alt})\s+(?P<amount>-?[\d,]+)\s+(?P<vat>-?[\d,]+)\s+[A-Z]\s+(?P<total>-?[\d,]+)"
        )

    boundaries = [m.start() for m in main_matches] + [len(text)]
    items: List[Dict] = []
    for idx, m in enumerate(main_matches):
        block = text[m.start():boundaries[idx + 1]]
        bl_no = m.group("awb")
        onboard_date = _dhl_parse_date(m.group("date"))
        port_of_loading = f"{m.group('ocode')}, {m.group('oregion')}".strip()
        port_of_discharge = f"{m.group('dcode')}, {m.group('dregion')}".strip()
        overrides = {
            "bl_no": bl_no,
            # Order No. = Shippers Reference 的第一段 (使用者 2026-10-31 KEY 值：
            # "1738854338 TL 1DN" 只取 "1738854338")
            "order_no": m.group("ref").split()[0] if m.group("ref") else None,
            "onboard_date": onboard_date,
            "port_of_loading": port_of_loading,
            "port_of_discharge": port_of_discharge,
            # 材積 = 每票的 Weight in Kg (使用者 2026-10-27 答案 "14.5 KG")
            # 重量 0 (進口關稅費用沒有重量) 的材積寫數字 0 (使用者 2026-11-03 答案)
            "volume": (0 if float(m.group("weight")) == 0
                       else _fmt_volume(kg=f"{float(m.group('weight')):g}")),
        }

        # 每筆費用自帶 VAT (使用者 2026-10-27 答案)
        items.append({
            "description": _service_name_for(m.start()),
            "amount": _dhl_clean_amount(m.group("charge")),
            "vat": _dhl_clean_amount(m.group("vat") or "0"),
            **overrides,
        })
        if extra_pattern:
            for em in extra_pattern.finditer(block):
                desc = em.group("desc").strip()
                # 前綴對回白名單裡的完整名稱 (白名單已依長度排序，先找到的是最長的)
                desc = next((n for n in whitelist if n == desc or n.startswith(desc + " ")), desc)
                items.append({
                    "description": desc,
                    "amount": _dhl_clean_amount(em.group("amount")),
                    "vat": _dhl_clean_amount(em.group("vat")),
                    **overrides,
                })

    # 稅額調整 (只有 VAT 與含稅金額、沒有未稅金額)：整張帳單一列，不屬於任何一票，
    # 金額 N/A、VAT 填金額 (2026-11-03 BDOR002924715 使用者答案)。明細頁與第 1 頁的
    # 彙總都有這一行，只取第一次出現的那一列。
    adj = _DHL_TAX_ADJ_RE.search(text)
    if adj:
        items.append({"description": adj.group("desc"), "amount": None,
                      "vat": _dhl_clean_amount(adj.group("vat"))})

    header = _dhl_common_header(text)
    # 這種帳單抬頭本身沒有共通的到達日/主提單號碼/材積/船名/貨櫃號碼/
    # Order No.；bl_no/onboard_date/port_of_loading/port_of_discharge 這
    # 四個欄位改成逐票用上面 items 各自的 overrides 覆寫 (expand_to_rows()
    # 會自動處理)，這裡的抬頭預設值留 None 就好。
    _dhl_clear_unused_header(header)

    return {"header": header, "items": items}


# ---------------------------------------------------------------------------
# (B) 掃描檔關務/完稅費用格式 (OCR)
# ---------------------------------------------------------------------------
#
# 這份帳單一張發票橫跨兩頁掃描圖檔：第 1 頁是「服務類型/金額」總覽表
# (品項/金額都在這一頁，OCR 品質也最好)；第 2 頁是「Air Waybill/Shippers
# Reference/Shipment Origin Date」明細表，且第 2 頁整頁被掃描成轉了 90 度
# (OCR 備援機制裡的方向偵測會自動轉正，這裡不用處理)，轉正後 OCR 出來的
# 文字順序仍然會把同一列的欄位「擠成一行」(不像原始表格那樣分欄)，但因為
# 一張發票只有一票資料，用「這一行前三個數字依序是 Air Waybill/Shippers
# Reference/Shipment Origin Date」的位置規則就能可靠取出；基本運費是 0
# (這種帳單沒有基本運費，只有關稅相關費用)，也沒有 VAT/稅別代碼可拆，
# 套不上 (A) 的固定樣式規則，維持原本專門處理這種格式的簡單邏輯。
#
# 已知的 OCR 誤判：Invoice Number 裡的數字 '0' 常被辨識成英文字母 'O'
# (例如 'JKTIR00818492' 被讀成 'JKTIROO818492' 或 'JKTIRO0818492')，這個
# 發票編號的格式固定是「英文字母開頭 + 純數字」，前面的英文字母部分剛好
# 不含字母 O，所以直接把整個擷取到的編號裡的 'O' 全部換成 '0' 是安全的
# 修正方式；之後如果遇到其他 OCR 常誤判的字元，比照這個做法在擷取後加一
# 個修正函式即可。
# 名稱可能含 "-" ("NON-CONVEYABLE PIECE - WEIGHT 367,500"，2026-11-03 JKTIR00983864)
# 也可能帶時間 ("PREMIUM 12:00" 正午送達加收，2026-11-16 JKTR002759007/JKTR002811899
# 低等級，只有第 1 頁彙總表時走這條路)：名稱結尾可以是數字，中間容許數字跟冒號。
_DHL_CUSTOMS_ITEM_PATTERN = re.compile(r"^([A-Z][A-Z0-9:/ -]*[A-Z0-9])\s+([\d,]+)$")
_DHL_CUSTOMS_AWB_ROW_PATTERN = re.compile(
    r"(\d{6,12})\s+(\d{6,12})\s+(\d{1,2}-\d{1,2}-\d{4})\s+JKT"
)
# 第 2 頁「Air Waybill…」明細表那一行的啟運港/目的港，例如：
#   "1902246286 0853008513 23-12-2024 JKT, JAKARTA HAK, SOUTH CHINA AREA
#    DUTIES & .! 0"
# 港口代碼後面一定緊接著逗號，用這個特徵跟後面的地區名稱切開 (跟
# _DHL_MAIN_LINE_PATTERN 的 ocode/dcode 同樣的做法)；用 "DUTIES" 當右邊界，
# 因為這個掃描格式的 Type of Service 固定是 "DUTIES & TAXES"。
_DHL_CUSTOMS_PORT_PATTERN = re.compile(
    r"\d{6,12}\s+\d{6,12}\s+\d{1,2}-\d{1,2}-\d{4}\s+"
    r"(?P<origin>[A-Z]{2,4},\s*[A-Za-z ]+?)\s+"
    r"(?P<dest>[A-Z]{2,4},\s*[A-Za-z ]+?)\s+DUTIES"
)
_DHL_CUSTOMS_SUMMARY_LINE_PATTERN = re.compile(
    # 第 1 頁「Type of Service」彙總表那一列，欄位依序是：Number of
    # Shipments / Total Weight / Number of Items / Standard Shipping
    # Charge / Total Extra Charges / VAT / Total (incl. VAT)，共用的欄位
    # 數量在不同帳單上會有點差異 (pdfplumber 有時會把某條分隔線抽成一個
    # 雜訊字元 "=")，所以這裡只把「名稱後面一整串數字/雜訊 token」都框起
    # 來，實際要取第幾個 token 由 _dhl_customs_extract_items() 依固定順序
    # (前 4 個一定是 Shipments/Weight/Items/StandardCharge) 自己判斷，
    # 不在正規表示式裡死板規定總共有幾欄。
    # 服務名稱可能帶時間 ("EXPRESS 12:00 NONDOC" 保證正午送達，2026-11-16
    # JKTR002759007/JKTR002811899 低等級)：名稱中間要容許數字跟冒號。
    r"^([A-Z][A-Z0-9:/ &]+[A-Z])\s+((?:[\d.,]+|=)(?:\s+(?:[\d.,]+|=))*)\s*$"
)

# 稅號/收件資訊的行：NPWP、NITKU (OCR 會讀成 NiTKU/NITKV/NIVKU…)、Identitas、BARANG
_DHL_TAX_ID_LINE_RE = re.compile(r"NPWP|N[I1][TV][KY]|IDENTIT|BARANG", re.I)


def _dhl_customs_extract_items(text: str) -> List[Dict]:
    """擷取每一筆費用項目：

    1. 第 1 頁最上面「Type of Service」彙總表的服務類型列 (例如
       "DUTIES & TAXES")，金額是「Standard Shipping Charge」欄——這種
       關務/完稅費用帳單通常這欄是 0 (沒有基本運費，只有額外費用)，但
       這一列本身仍然算一筆費用明細 (金額 0)，要跟其他供應商「有抓到
       Type of Service 這一列就算一筆」的邏輯一致，不能因為金額剛好是 0
       就跳過不算。
    2. 「Analysis of Extra Charges」區塊逐行擷取費用名稱/金額，這個區塊
       OCR 品質最好、沒有跟其他欄位擠在同一行，比第 2 頁明細表可靠。只
       在「Analysis of Extra Charges」到「Total Extra Charges」這個範圍
       內找，避免誤吃到後面付款資訊裡剛好也符合「大寫字+空白+數字」格式
       的行 (例如匯款帳號 "ACCOUNT NO 956907730")。
    """
    items: List[Dict] = []
    lines = text.split("\n")

    # 彙總表可能有好幾種服務 (EXPRESS WORLDWIDE DOC / NONDOC / DOMESTIC，2026-10-27
    # 抽樣)：從表頭到 "Total" 列之間每一列都是一筆
    in_summary = False
    for line in lines:
        stripped_line = line.strip()
        if stripped_line.startswith("Type of Service"):
            in_summary = True
            continue
        # OCR 掃描檔的表頭常讀壞 (in_summary 沒設到)：抓到服務列之後遇到 Total 也停，
        # 不然後面 "NPWP 0013 1077 4306 2000" 會被當成一筆 (f008 抽樣)
        if (in_summary or items) and stripped_line.upper().startswith("TOTAL"):
            break
        m = _DHL_CUSTOMS_SUMMARY_LINE_PATTERN.match(stripped_line)
        if not m:
            continue
        # 稅號行 ("NPWP 0013 1077 4306 2000"、OCR 讀成 "NiTKU …") 不是服務列，
        # 會被誤當成費用 (2026-10-31 JKTZR00561616 等 17 份)
        if _DHL_TAX_ID_LINE_RE.search(m.group(1)):
            continue
        # 前 4 個 token 固定是 Number of Shipments / Total Weight /
        # Number of Items / Standard Shipping Charge，第 4 個 (index 3)
        # 才是我們要的金額，後面欄位數量不一定 (可能混著雜訊 "=") 所以不管。
        tokens = [t for t in m.group(2).split() if t != "="]
        if len(tokens) < 4:
            continue
        amount = _dhl_clean_amount(tokens[3])
        # 金額 0 (DUTIES & TAXES) 的 VAT 是 0；其他服務的 VAT 由 _dhl_allocate_vat() 分配
        items.append({"description": m.group(1).strip(), "amount": amount if amount is not None else 0,
                      "vat": 0 if not amount else None})
    # 第 2 頁每筆額外費用 "DUTY TAX PAID 290,000 293,190" = 名稱、金額、含稅小計：
    # VAT = 含稅小計 - 金額 (使用者 2026-10-27 答案：DUTY TAX PAID VAT 3,190，其餘 0)
    line_totals = {}
    for line in lines:
        for mm in re.finditer(r"([A-Z][A-Z &]+[A-Z])\s+([\d,]+)\s+([\d,]+)\s*$", line.strip()):
            amt, tot = _dhl_clean_amount(mm.group(2)), _dhl_clean_amount(mm.group(3))
            if amt is not None and tot is not None and tot >= amt:
                line_totals[(mm.group(1).strip(), amt)] = tot - amt

    in_extra_section = False
    # OCR 讀壞 "Analysis of Extra Charges" 標題時，從彙總表的 Total 列下一行開始
    has_title = any(ln.strip().upper().startswith("ANALYSIS OF EXTRA CHARGES") for ln in lines)
    for line in lines:
        stripped = line.strip()
        if stripped.upper().startswith("ANALYSIS OF EXTRA CHARGES") or (
                not has_title and not in_extra_section and items
                and re.match(r"Total\s+\d", stripped)):
            in_extra_section = True
            continue
        if not in_extra_section:
            continue
        if stripped.upper().startswith("TOTAL EXTRA CHARGES"):
            break
        # OCR 雜訊："FUELSURCHARGE —— 1,756,394 ," -> "FUEL SURCHARGE 1,756,394"
        stripped = re.sub(r"[\s—–_|.,-]+$", "", stripped)
        # 名稱中間的 " - " (NON-CONVEYABLE PIECE - WEIGHT) 是真實名稱，不當成雜訊刪掉
        stripped = re.sub(r"\s+[—–_|]+\s+", " ", stripped)
        stripped = stripped.replace("FUELSURCHARGE", "FUEL SURCHARGE")
        m = _DHL_CUSTOMS_ITEM_PATTERN.match(stripped)
        if not m:
            continue
        desc = m.group(1).strip()
        if desc in ("TOTAL EXTRA CHARGES", "TOTAL DISCOUNTS", "TOTAL VAT"):
            continue
        amount = _dhl_clean_amount(m.group(2))
        vat = next((v for (name, amt), v in line_totals.items()
                    if amt == amount and name.endswith(desc)), None)
        items.append({"description": desc, "amount": amount, "vat": vat})
    return items


_DHL_VAT_CODE_RE = re.compile(
    r"^(?P<code>[A-Z])[a-z]?\s+[A-Za-z][A-Za-z ]*?\s+(?P<rate>\d+(?:\.\d+)?)%\s+(?P<base>[\d,]+)\s+(?P<vat>[\d,]+)\s*$",
    re.MULTILINE)


def _dhl_allocate_vat(text: str, items: List[Dict]) -> None:
    """只有第 1 頁彙總表 (沒有逐票明細) 時，費用沒有自己的 VAT：用「Analysis of
    VAT」每個稅別的稅基 (例如 "A Taxable 1.10% 580,000 6,380") 找出加總剛好等於
    稅基的費用，稅額分給這些費用 (多筆時依金額比例，尾差放最後一筆)；其餘費用
    VAT = 0 (使用者 2026-10-27 答案)。找不到對應的費用時，稅額單獨一筆。"""
    from itertools import combinations
    # 沒有任何費用自帶 VAT (第 2 頁沒有逐項含稅小計) 時不分攤，稅額整張獨立一列
    # (使用者 2026-11-03 JKTIR00983864：這份帳單沒有各項目的 VAT，用一列 VAT)
    allocate = any(it.get("vat") is not None for it in items if it.get("amount"))
    pending = [it for it in items if it.get("vat") is None and it.get("amount")]
    if not pending:
        for it in items:
            if it.get("vat") is None:
                it["vat"] = 0
        return
    codes = [(m.group("base"), m.group("vat")) for m in _DHL_VAT_CODE_RE.finditer(text)]
    if not codes:
        # 稅別那行讀不到稅額 (OCR)：用第 1 頁 "Total Amount (IDR) 未稅 VAT 含稅"
        m = re.search(r"Total\s+Amount\s*\(IDR\)\s+([\d,]+)\s+([\d,]+)\s+[\d,]+", text)
        codes = [m.groups()] if m else []
    for base_text, vat_text in codes:
        base, vat = _dhl_clean_amount(base_text), _dhl_clean_amount(vat_text)
        if not base or not vat:
            continue
        group = tuple(pending) if allocate and sum(it["amount"] for it in pending) == base else None
        for size in range(1, min(len(pending), 6) + 1) if allocate and not group else ():
            group = next((g for g in combinations(pending, size)
                          if sum(it["amount"] for it in g) == base), None)
            if group:
                break
        if not group:
            items.append({"description": "VAT", "amount": None, "vat": vat})
            continue
        left = vat
        for it in group[:-1]:
            it["vat"] = round(vat * it["amount"] / base)
            left -= it["vat"]
        group[-1]["vat"] = left
        pending = [it for it in pending if it not in group]
    for it in items:
        if it.get("vat") is None and it.get("amount") is not None:
            it["vat"] = 0


def _parse_dhl_scanned_customs(text: str) -> Dict:
    header = _dhl_common_header(text)

    m = _DHL_CUSTOMS_AWB_ROW_PATTERN.search(text)
    if m:
        header["bl_no"] = m.group(1)
        header["order_no"] = m.group(2)
        header["onboard_date"] = _dhl_parse_date(m.group(3))
    else:
        header["bl_no"] = None
        header["order_no"] = None
        header["onboard_date"] = None

    port_m = _DHL_CUSTOMS_PORT_PATTERN.search(text)
    header["port_of_loading"] = port_m.group("origin").strip() if port_m else None
    header["port_of_discharge"] = port_m.group("dest").strip() if port_m else None

    _dhl_clear_unused_header(header, keep=("order_no", "bl_no", "onboard_date",
                                           "port_of_loading", "port_of_discharge"))

    items = _dhl_customs_extract_items(text)
    _dhl_allocate_vat(text, items)
    if not items:
        # 掃描檔一筆費用都擷取不到：判無法判讀 (使用者 2026-10-31 確認，掃描檔 JKTZR00561616、
        # JKTZR00623780)，驗證層會判 ERROR，原因寫「無法判讀」
        items = [{"description": "UNREADABLE", "amount": None, "vat": None}]

    return {"header": header, "items": items}


# (C) INBOUND DUTY INVOICE (JKTZR…，2026-10-27 抽樣)：一票，表頭 "Waybill Origin Shipper
#     Destination…"，第一行 "5087356190 SGN, HO CHI MINH JKT, JAKARTA"；費用行
#     "07-05-2026 IMPORT EXPORT DUTIES 370,461 z 370,461" (名稱、金額、稅別、[VAT]、含稅)，
#     左邊可能夾著 "Description of Goods: SLAB TEST: 09 SET " 這段貨物說明。
_DHL_DUTY_ITEM_RE = re.compile(
    # 稅別代碼 OCR 常把 "A" 讀成數字 "4" (兩者字形相近)，code 多容許這個值
    # (2026-11-18 低等級 JKTZR00625305 等多份：缺的正是 DISBURSEMENT 這筆帶
    # VAT 的費用，第二筆代碼 "A" 被讀成 "4"，整行比對不到，整筆費用漏掉)
    # 代碼後面 OCR 有時多一個雜訊符號 "A." (2026-11-18 低等級 JKTZR00635043 等)，
    # 用 [.,]? 容許
    r"(?P<desc>[A-Z][A-Z &/]*[A-Z])\s+(?P<amount>[\d,]+)\s+(?P<code>[A-Za-z]{1,2}|4)[.,]?\s+"
    r"(?:(?P<vat>[\d,]+)\s+)?(?P<total>[\d,]+)\s*$")


def _dhl_is_duty(text: str) -> bool:
    # OCR 可能讀掉標題 (f002 抽樣)：也看費用表頭 "Charge Description"
    return ("DUTY INVOICE" in text[:400].upper() or "Charge Description" in text) \
        and "Type of Service" not in text


def _parse_dhl_duty(text: str) -> Dict:
    header = _dhl_common_header(text)
    m = re.search(r"^(\d{8,12})\s+([A-Z]{3},\s*[A-Z][A-Z .()'-]*?)\s+([A-Z]{3},\s*[A-Z][A-Z .()'-]*?)\s*$",
                  text, re.MULTILINE)
    if m:
        header.update(bl_no=m.group(1), port_of_loading=m.group(2), port_of_discharge=m.group(3))
    items: List[Dict] = []
    item_codes: List[str] = []  # 跟 items 一一對應的稅別代碼，備援補費用判斷要用
    for line in text.splitlines():
        line = line.strip()
        if line.upper().startswith(("ANALYSIS OF VAT", "TOTAL")):
            if items:
                break
            continue
        date = re.match(r"(\d{1,2}-\d{1,2}-\d{4})\s+", line)
        if date:
            header.setdefault("onboard_date", _dhl_parse_date(date.group(1)))
            line = line[date.end():]
        # 左欄的貨物說明 ("Description of Goods: SLAB TEST: 09 SET ") 去掉
        # (OCR 會把 Description 讀成 "Detcription"，所以只認 "of Goods:")
        line = re.sub(r"^.*?of Goods:.*?\d+\s*(?:SETS?|PCS?|CTNS?|PKGS?|UNITS?|EA)\s+(?:0\s+)?",
                      "", line, flags=re.I)
        line = re.sub(r"^\s*0?\s?ISBURSEMENT\b", "DISBURSEMENT", line)   # OCR 掉了 D
        im = _DHL_DUTY_ITEM_RE.search(line)
        if not im or _DHL_TAX_ID_LINE_RE.search(line):
            continue
        amount = _dhl_clean_amount(im.group("amount"))
        total = _dhl_clean_amount(im.group("total"))
        # 收件人名稱後面黏著稅號數字 ("BERTECH…BRANC 4549749626746")，金額不合理 (2026-10-31
        # JKTZR00623780)：單筆超過 1,000 億 IDR 視為讀錯，不列入
        if amount is None or amount > 100_000_000_000:
            continue
        # 稅別代碼 "Z" 固定是 0% (稅別分析表另外會列 "Z Duty and Tax 0.0%")，不用
        # amount/total 相減推算：中間「未稅金額」欄位 OCR 常把個別數字讀錯 (例如
        # 300,566 讀成 200,566，2026-11-16 JKTZR00712580 低等級)，相減會把這筆
        # OCR 誤差誤判成一筆假的 VAT；Z 碼直接當 VAT=0，未稅金額採信 total 欄
        # (跟稅別分析表的課稅基礎一致，比中間欄位可靠)。
        if im.group("code").upper() == "Z":
            vat = 0
            if total is not None and amount != total:
                amount = total
        elif im.group("vat"):
            vat = _dhl_clean_amount(im.group("vat"))
        else:
            vat = total - amount if amount is not None and total is not None else None
        items.append({"description": im.group("desc").strip(), "amount": amount, "vat": vat})
        item_codes.append(im.group("code").upper())
    # 掃描檔「DISBURSEMENT」那一行常被貨物說明欄的雜訊字元插在費用名稱跟
    # 金額中間 (OCR 把這些雜訊字元也印出來)，整行 regex 比對失敗，漏掉這一
    # 整筆費用 (2026-11-18 低等級 JKTZR00651097 等)。"Analysis of VAT" 稅別
    # 表的課稅基礎不會被貨物說明欄污染，比較乾淨：缺這筆費用時才用它補回。
    # 只在這個稅別代碼完全沒抓到任何費用時才補：代碼底下可能同時有兩筆以上
    # 費用 (例如 DISBURSEMENT + BONDED STORAGE 都是 A 碼)，稅別表這行是
    # 同代碼全部費用的合計、不是單筆金額，拿合計跟「單筆金額對不上」當判斷
    # 會把合計誤當成另一筆費用、重複多算一次 (2026-11-24 低等級 JKTZR00609428：
    # A 碼已經抓到 190,000+20,500 兩筆，又把合計 210,500 當第三筆 DISBURSEMENT
    # 加回去，整張未稅總額多算了一倍 210,500)。
    for m in _DHL_VAT_CODE_RE.finditer(text):
        if m.group("rate") in ("0", "0.0"):
            continue
        code = m.group("code").upper()
        if code in item_codes:
            continue
        base = _dhl_clean_amount(m.group("base"))
        vat = _dhl_clean_amount(m.group("vat"))
        if base:
            items.append({"description": "DISBURSEMENT", "amount": base, "vat": vat or 0})
            item_codes.append(code)
    _dhl_clear_unused_header(header, keep=("bl_no", "onboard_date", "port_of_loading",
                                           "port_of_discharge"), use_setdefault=True)
    # 一筆費用都擷取不到：判無法判讀 (同掃描版型，使用者 2026-10-31 確認)
    return {"header": header, "items": items or [{"description": "UNREADABLE", "amount": None, "vat": None}]}


# ---------------------------------------------------------------------------
# (C) PT DHL GLOBAL FORWARDING INDONESIA 海運費用帳單 (2026-11-02 新版型)
# ---------------------------------------------------------------------------
#
# 抬頭是 "PT. DHL GLOBAL FORWARDING INDONESIA"，一張帳單對應一組 HBL/MBL，
# 不是逐票拆解。費用是「Charges」表，每一列 "Org. <費用名稱> 11%=<VAT>
# <金額>"，每一列自帶 VAT (金額與 VAT 用「.」當千分位，例如 2.387.500)。
# 航程、船名/提單、貨櫃列都是單行固定樣式，用 regex 直接抓。
# 費用名稱前面的 "Org. " 是帳單的費用類別標籤，答案 Excel 不保留，這裡一併去掉。

_DHL_FWD_CHARGE_PATTERN = re.compile(
    r"^Org\.\s+(?P<desc>.+?)\s+\d+%=(?P<vat>[\d.]+)\s+(?P<amount>[\d.]+)\s*$", re.MULTILINE)
# "IDJKT = Jakarta, Java, Indonesia 03-09-26 NLRTM = Rotterdam, Netherlands 19-10-26"
_DHL_FWD_ROUTE_PATTERN = re.compile(
    r"^(?P<ocode>[A-Z]{5}) = (?P<oname>.+?)\s+(?P<etd>\d{2}-\d{2}-\d{2})\s+"
    r"(?P<dcode>[A-Z]{5}) = (?P<dname>.+?)\s+(?P<eta>\d{2}-\d{2}-\d{2})\s*$", re.MULTILINE)
# "ITAL BONNY / N104 / 9786970 N425911687 BDOA07275" (船名 / 航次, IMO, MBL, HBL)
_DHL_FWD_VESSEL_PATTERN = re.compile(
    r"^(?P<vessel>.+? / \S+?) / \d+\s+(?P<mbl>\S+)\s+(?P<hbl>\S+)\s*$", re.MULTILINE)
# "BMOU3159810 - 40GP"
_DHL_FWD_CONTAINER_PATTERN = re.compile(
    r"^(?P<cno>[A-Z]{4}\d{7}) - (?P<size>\d{2})(?P<kind>[A-Z]{1,2})\s*$", re.MULTILINE)


# 跟 DSV (ID06) 共用同一套帳單樣板 (兩家都有 "PPN IN IDR"/"CHARGES IN IDR"
# 欄位表頭)，用公司全名 "DHL GLOBAL FORWARDING INDONESIA" 互相區分；"PPN IN IDR"
# 這組字 OCR 常把空白吃掉或把 D 讀成 O ("PPNINIOR"/"PPNINIDR"，2026-11-24 低等級
# "INVOICE DGF - SEPTEMBER 2026"：完全比對不到字串，整份帳單判不出供應商)，
# 改用寬鬆 regex 容許這些變形。
_DHL_FWD_PPN_HEADER_RE = re.compile(r"PPN\s*I\s*N\s*[I1L]?\s*[DO0]\s*R", re.IGNORECASE)


def _dhl_is_forwarding(text: str) -> bool:
    return ("DHL GLOBAL FORWARDING INDONESIA" in text.upper()
            and bool(_DHL_FWD_PPN_HEADER_RE.search(text)))


def _dhl_fwd_amount(text: Optional[str]) -> Optional[int]:
    """'2.387.500' (點當千分位) -> 2387500；None 或非數字回傳 None。
    掃描版偶爾同一份文件裡摘要金額改用逗號當千分位 ('4,538,260'，2026-11-24
    低等級 "INVOICE DGF - SEPTEMBER 2026" 月結單的 SUBTOTAL/TOTAL 行)，
    逐項費用列仍是點，兩種分隔符都接受。"""
    if not text:
        return None
    digits = re.sub(r"[.,]", "", text)
    return int(digits) if digits.isdigit() else None


def _dhl_parse_short_date(text: Optional[str]) -> Optional[str]:
    """'03-09-26' (DD-MM-YY) -> '03 Sep 2026'。"""
    m = re.match(r"(\d{1,2})-(\d{1,2})-(\d{2})$", text or "")
    return _format_date_en(m.group(1), m.group(2), 2000 + int(m.group(3))) if m else None


def _parse_dhl_forwarding_one(text: str) -> Dict:
    """單張發票的抬頭 + 費用明細 (不處理月結單拆分，見 _parse_dhl_forwarding())。"""
    header: Dict[str, Optional[str]] = {"supplier": "PT. DHL GLOBAL FORWARDING INDONESIA"}
    # 不要求整行結尾就是發票號碼："INVOICE U0606373 Page 1 of 1" 這種後面還黏著
    # 頁碼字樣的也要抓到 (2026-11-24 低等級 "INVOICE DGF - SEPTEMBER 2026" 月結單)
    header["invoice_no"] = _search(r"^INVOICE\s+([A-Z]\d{5,})\b", text)
    # 標籤跟日期之間常被 OCR 誤讀成 "[" 或 "|" 而不是空白 ("DATE[08-Sep-26"，
    # 2026-11-24 低等級 DGF 月結單)，用 \W* 取代 \s*
    date_m = re.search(r"INVOICE DATE\W*(\d{1,2})-([A-Za-z]{3})-(\d{2})", text)
    header["invoice_date"] = (
        _format_date_en_from_month_name(date_m.group(1), date_m.group(2), 2000 + int(date_m.group(3)))
        if date_m else None)
    # 左上角客戶名稱 (INVOICE DATE 前面那一段) 同時是 Shipper 與 CONSIGNEE (2026-11-02 使用者確認)
    client = _search(r"^(.+?)\s+INVOICE DATE", text)
    header["shipper"] = client
    header["consignee"] = client
    header["order_no"] = _search(r"REFERENCE TYPE & NUMBERS\s*\n(.+)", text)

    route = _DHL_FWD_ROUTE_PATTERN.search(text)
    header["port_of_loading"] = f"{route.group('ocode')} = {route.group('oname')}" if route else None
    header["port_of_discharge"] = f"{route.group('dcode')} = {route.group('dname')}" if route else None
    header["onboard_date"] = _dhl_parse_short_date(route.group("etd")) if route else None
    header["arrive_date"] = _dhl_parse_short_date(route.group("eta")) if route else None

    vessel = _DHL_FWD_VESSEL_PATTERN.search(text)
    header["vessel"] = vessel.group("vessel") if vessel else None
    header["mbl_no"] = vessel.group("mbl") if vessel else None
    header["bl_no"] = vessel.group("hbl") if vessel else None

    containers = list(_DHL_FWD_CONTAINER_PATTERN.finditer(text))
    header["container_no"] = ", ".join(m.group("cno") for m in containers) or None
    header["volume"] = _fmt_volume(
        containers=[(1, f"{m.group('size')}{m.group('kind')}") for m in containers])

    # 每一列費用自帶 VAT (見上面區塊註解)
    items = [{"description": m.group("desc").strip(),
              "amount": _dhl_fwd_amount(m.group("amount")),
              "vat": _dhl_fwd_amount(m.group("vat"))}
             for m in _DHL_FWD_CHARGE_PATTERN.finditer(text)]
    return {"header": header, "items": items}


# "INVOICE U0606370" 這一行是每張發票自己的開頭 (見 _parse_dhl_forwarding_one()
# 的 header["invoice_no"] 擷取方式)，月結單用它當分界切開每張發票
_DHL_FWD_INVOICE_SPLIT_RE = re.compile(r"^INVOICE\s+[A-Z]\d{5,}\b", re.MULTILINE)


def _parse_dhl_forwarding(text: str) -> Dict:
    """一份 PDF 可能是「月結單」，裡面塞了好幾張各自獨立的發票 (各自有自己的
    發票號碼、收件人、航程、小計；2026-11-24 低等級 "DGF - NIKOMAS OKTOBER
    2026"、"INVOICE DGF - SEPTEMBER 2026")，不是單純同一張發票印成好幾頁。
    原本整份文件當一張發票解析，會把所有發票的費用明細混在一起、只套用
    第 1 張發票的發票號碼，金額稽核當然對不上。

    用 "INVOICE <號碼>" 這一行當分界切成每張發票各自的區塊，分別抓抬頭跟
    費用；每筆費用明細都帶上自己那張發票的完整抬頭 (expand_to_rows() 支援
    item 覆寫抬頭欄位)，避免把不同發票的費用、發票號碼、收件人混在一起。
    只有一張發票 (大多數樣本) 時結果跟原本寫法完全一樣。"""
    starts = [m.start() for m in _DHL_FWD_INVOICE_SPLIT_RE.finditer(text)]
    if len(starts) <= 1:
        return _parse_dhl_forwarding_one(text)
    items: List[Dict] = []
    first_header: Dict[str, Optional[str]] = {}
    for i, start in enumerate(starts):
        end = starts[i + 1] if i + 1 < len(starts) else len(text)
        chunk = _parse_dhl_forwarding_one(text[start:end])
        if i == 0:
            first_header = chunk["header"]
        for item in chunk["items"]:
            merged = dict(chunk["header"])
            merged.update(item)
            items.append(merged)
    return {"header": first_header, "items": items}


def dhl_invoice_page(text: str) -> bool:
    """排除海關進口報關文件 (PIB，"Pemberitahuan Impor Barang Untuk Ditimbun") 附件頁：
    進口帳單常每一票 AWB 各附一份 PIB，頁數一多會把帳單真正的費用明細頁稀釋掉、擾亂判斷
    (使用者 2026-11-18 低等級 BDOIR00051385：20 頁裡有十幾頁是各票的 PIB)。用完整標題
    "PEMBERITAHUAN IMPOR BARANG" 判斷，不能只用 "PEMBERITAHUAN" (真正帳單頁有時也會印到
    這個詞，JKTZR00561616 低等級樣本，_dhl_is_unreadable() 的註解也提過這個陷阱)。"""
    return "PEMBERITAHUAN IMPOR BARANG" not in text.upper()


def _dhl_is_unreadable(text: str) -> bool:
    """海關報關文件 (BC 1.1 艙單) 被混進 DHL 帳單，且沒有任何帳單表格標記：
    無法判讀，不硬拆成費用項目 (使用者 2026-10-31 確認：判 ERROR，原因無法判讀；BDOIR00051508)。
    注意：PEMBERITAHUAN 也會出現在真正的掃描帳單裡 (JKTZR00561616)，不能當判定條件。"""
    upper = text.upper()
    has_invoice_table = any(k in upper for k in (
        "AIR WAYBILL", "TYPE OF SERVICE", "DUTY INVOICE", "CHARGE DESCRIPTION",
        "ANALYSIS OF", "SERVICE SUB TOTAL", "INBOUND CHARGES INVOICE", "BILLING DETAILS"))
    return "BC 1.1" in upper and not has_invoice_table


# ---------------------------------------------------------------------------
# (D) INBOUND CHARGES INVOICE (進口代墊費用帳單，2026-11-03 新格式)
# ---------------------------------------------------------------------------
#
# 只有第 1 頁有 "INBOUND CHARGES INVOICE" 抬頭，是帳單；第 2 頁以後是海關 PIB、
# 繳款單、稅務發票、運單等附件，不擷取 (使用者 2026-11-03 答案說明)。
# 費用在第 1 頁 "Billing Details" 區塊，每一行 "<費用名稱> <未稅> <VAT> <含稅>"。
# HWB Number 就是 B/L NO. (每張帳單一個，套用到每一列)。

# 掃描版的 "Payment Terms" 常被 OCR 讀成 "Payment Tons"，所以結束標記多放幾種 (2026-11-03 D000794106)
_DHL_IC_BLOCK_RE = re.compile(r"Billing Details(?P<block>.*?)(?:Payment\s+T|Sub-?\s*Total|Please Pay)", re.DOTALL)
_DHL_IC_ITEM_RE = re.compile(
    # 名稱可能有括號 "Bonded Storage (1 day(s))" (2026-11-03 D000811556)
    # VAT 欄是 0 時 OCR 常把數字 '0' 讀成雜訊字元 ('O'、'i)' 等，2026-11-16 D000799338/
    # D000803090 低等級)：VAT 欄放寬成任意一個非空白詞，解析不出數字時當 0 (見呼叫端)。
    r"^(?P<desc>[A-Za-z][A-Za-z0-9 \-()/.]*?)\s+(?P<amount>[\d,]+)\s+(?P<vat>\S+)\s+(?P<total>[\d,]+)\s*$",
    re.MULTILINE)


def _dhl_is_scan_reimburse(text: str) -> bool:
    """掃描版 INBOUND 代墊費用 (2026-11-03 D000794106)：版面跟 INBOUND CHARGES 相同，
    但預設 OCR 常漏讀 "INBOUND CHARGES INVOICE" 抬頭 (抬頭印在框內)，所以改認 "Reimburse"
    收款句 + "Billing Details" 費用表。psm 6 會把 Please 讀成 Piease，所以只認 REIMBURS。"""
    upper = text.upper()
    return "REIMBURS" in upper and "BILLING DETAILS" in upper


def _dhl_is_inbound_charges(text: str) -> bool:
    return "INBOUND CHARGES INVOICE" in text.upper() or _dhl_is_scan_reimburse(text)


# 機場代碼只有英文字母，OCR 常把 S 讀成 5 (SGN → 5GN)
_DHL_AIRPORT_OCR_FIX = str.maketrans("0158", "OISB")


def _dhl_fill_shipment_details(text: str, header: Dict) -> None:
    """INBOUND 帳單的 Shipment Details 區塊 (起運地、目的地、到達日、重量)，有印才填。
    標籤用寬鬆寫法因為 OCR 會讀壞 ("Deslinallan"、"Data")。發票號碼 OCR 常丟掉字首 D
    (6000794106)，所以只取 9 碼數字，前面補 D。"""
    m = re.search(r"Inv\w{2,5}\s+Number\s*[:;]\s*\S*?(\d{9})\b", text)
    if m:
        header["invoice_no"] = "D" + m.group(1)
    origin = _search(r"Origin:\s*([A-Z0-9]{3})\b", text)
    dest = _search(r"Des\w*:\s*([A-Z0-9]{3})\b", text)
    header["port_of_loading"] = origin.translate(_DHL_AIRPORT_OCR_FIX) if origin else None
    header["port_of_discharge"] = dest.translate(_DHL_AIRPORT_OCR_FIX) if dest else None
    arrival = _search(r"Arriv\w*\s+Da\w*:\s*(\d{1,2}/\d{1,2}/\d{4})", text)
    header["arrive_date"] = _dhl_parse_date(arrival.replace("/", "-")) if arrival else None
    # 體積欄照 Shipment Details 的 Weight 印 "3.5 KG" (只有重量 → 材積規則)
    weight = _search(r"Weight:\s*(\d+(?:\.\d+)?)", text)
    header["volume"] = f"{float(weight):g} KG" if weight else None


def _parse_dhl_inbound_charges(text: str) -> Dict:
    header = _dhl_common_header(text)
    # 掃描版 psm 6 會把 ":" 讀成 ">" (2026-11-03 D000794106)
    header["bl_no"] = _search(r"HWB Number\s*[:>]\s*(\d+)", text)
    _dhl_fill_shipment_details(text, header)
    block = _DHL_IC_BLOCK_RE.search(text)
    items = [{"description": m.group("desc").strip(),
              "amount": _dhl_clean_amount(m.group("amount")),
              "vat": _dhl_clean_amount(m.group("vat"))
              if _dhl_clean_amount(m.group("vat")) is not None else 0}
             for m in _DHL_IC_ITEM_RE.finditer(block.group("block") if block else "")]
    return {"header": header, "items": items}


# ---------------------------------------------------------------------------
# (E) 掃描版多票帳單 (2026-11-03 JKTR002728131 SCAN)
# ---------------------------------------------------------------------------
#
# 第 1 頁是彙總表；第 2 頁是前 3 票的 Air Waybill 表，OCR 把每個欄位打散成幾段
# (票號、日期、起運/目的地、重量、標準運費、額外費用名稱/金額、VAT/總計)，
# 各段依票的順序排列；第 3 頁是最後一票 (一行主行 + 額外費用行)。
# 重量只有 DHL 體積重量 "W" 的數字可用，OCR 讀不到寫 N/A (使用者 2026-11-03)。

_DHL_SCAN_AWB_LINE_RE = re.compile(r"^(\d{10})(?:\s+(\d{10}))?$")
_DHL_SCAN_ROUTE_RE = re.compile(r"^[A-Z]{3}, [A-Z ]+$")
_DHL_SCAN_WEIGHT_W_RE = re.compile(r"(\d+\.\d+)\s+W\b")
_DHL_SCAN_VAT_LINE_RE = re.compile(r"^([\d,]+)\s*A\s*=?\s*([\d,]+)$")
_DHL_SCAN_P3_MAIN_RE = re.compile(
    r"^(?P<awb>\d{10})\s+(?P<ref>\d{10})\s+(?P<date>\d{2}-\d{2}-\d{4})\s+"
    r"(?P<origin>[A-Z]{3}, [A-Z ]+?)\s+(?P<dest>[A-Z]{3}, [A-Z ]+?)\s+EXPRESS\s+"
    r"(?P<items>\d+)\s+(?P<charge>[\d,]+)\s+(?P<vat>[\d,]+)\s+A\s+(?P<total>[\d,]+)\s*$",
    re.MULTILINE)
_DHL_SCAN_P3_EXTRA_RE = re.compile(
    r"(?P<desc>DEMAND SURCHARGE|FUEL SURCHARGE)\s+(?P<amount>[\d,]+)\s+(?P<vat>[\d,]+)\s*A\s+[\d,]+")


def _parse_dhl_scan_multi(text: str) -> Optional[Dict]:
    lines = [s.strip() for s in text.split("\n")]

    def find(pred, start=0, end=None):
        end = len(lines) if end is None else end
        return next((i for i in range(start, end) if pred(lines[i])), None)

    p2 = find(lambda s: s.startswith("Number of Pages: 2 of"))
    p3 = find(lambda s: s.startswith("Number of Pages: 3 of"))
    if p2 is None or p3 is None or p3 <= p2:
        return None
    i_dest = find(lambda s: s.startswith("Destination / Consignee"), p2, p3)
    i_type = find(lambda s: s.startswith("Type of"), p2, p3)
    i_charge = find(lambda s: s == "Charge", p2, p3)
    i_extra = find(lambda s: s.startswith("Extra Charges"), p2, p3)
    i_extra_amt = find(lambda s: s == "Extra", i_extra or p2, p3)
    i_vat = find(lambda s: s.startswith("VAT / Code"), p2, p3)
    if None in (i_dest, i_type, i_charge, i_extra, i_extra_amt, i_vat):
        return None

    # 票號 (可能跟 Shipper's Reference 同一行，也可能分行)
    awbs: List[List[Optional[str]]] = []
    for s in lines[p2:i_dest]:
        if re.fullmatch(r"0853\d{6}", s) and awbs and awbs[-1][1] is None:
            awbs[-1][1] = s  # 獨立一行的 Shipper's Reference
            continue
        m = _DHL_SCAN_AWB_LINE_RE.match(s)
        if m:
            awbs.append([m.group(1), m.group(2)])
    dates = [s for s in lines[p2:i_dest] if re.fullmatch(r"\d{2}-\d{2}-\d{4}", s)]
    origins = [s for s in lines[p2:i_dest] if _DHL_SCAN_ROUTE_RE.match(s)]
    dests = [s for s in lines[i_dest:i_type] if _DHL_SCAN_ROUTE_RE.match(s)]

    # 重量：每票的 "EXPRESS" 行開始一個區塊，只取 DHL 體積重量 (W)
    blocks: List[List[str]] = []
    for s in lines[i_type:i_charge]:
        if s.startswith("EXPRESS"):
            blocks.append([])
        if blocks:
            blocks[-1].append(s)
    weights = [(_DHL_SCAN_WEIGHT_W_RE.search(" ".join(b)) or [None, None])[1] for b in blocks]

    # 標準運費 "2 4,877,574" = 件數、金額
    std = [_dhl_clean_amount(m.group(1)) for s in lines[i_charge + 1:i_extra]
           if (m := re.fullmatch(r"\d+\s+([\d,]+)", s))]
    names = [s for s in lines[i_extra + 1:i_extra_amt] if re.fullmatch(r"[A-Z][A-Z ]+", s)
             and s != "DESCRIPTION"]
    amts = [_dhl_clean_amount(s) for s in lines[i_extra_amt + 1:i_vat] if re.fullmatch(r"[\d,]+", s)]
    vats = [(_dhl_clean_amount(m.group(1)), _dhl_clean_amount(m.group(2)))
            for s in lines[i_vat + 1:p3] if (m := _DHL_SCAN_VAT_LINE_RE.match(s))]

    n = len(awbs)
    if not (n and len(dates) == n and len(origins) == n and len(dests) == n
            and len(weights) == n and len(std) == n and len(names) == 2 * n
            and len(amts) == 2 * n and len(vats) == 3 * n):
        return None  # 版面對不上：讓呼叫端改用掃描檔備援

    p3_text = "\n".join(lines[p3:])
    service = _search(r"^(EXPRESS WORLDWIDE [A-Z]+)\s*$", text)
    items: List[Dict] = []

    def add(k, awb, ref, date, origin, dest, weight, charge_row, extra_rows):
        overrides = {
            "bl_no": awb,
            "order_no": ref,
            "onboard_date": _dhl_parse_date(date),
            "port_of_loading": origin,
            "port_of_discharge": dest,
            "volume": _fmt_volume(kg=f"{float(weight):g}") if weight else None,
        }
        for desc, amount, vat in [charge_row, *extra_rows]:
            items.append({"description": desc, "amount": amount, "vat": vat, **overrides})

    for k in range(n):
        awb, ref = awbs[k]
        add(k, awb, ref, dates[k], origins[k], dests[k], weights[k],
            (service, std[k], vats[3 * k][0]),
            [(names[2 * k + j], amts[2 * k + j], vats[3 * k + j + 1][0]) for j in (0, 1)])

    # 第 3 頁：最後一票
    for m in _DHL_SCAN_P3_MAIN_RE.finditer(p3_text):
        nxt = _DHL_SCAN_P3_MAIN_RE.search(p3_text, m.end())
        block = p3_text[m.end(): nxt.start() if nxt else len(p3_text)]
        extras = [(e.group("desc"), _dhl_clean_amount(e.group("amount")), _dhl_clean_amount(e.group("vat")))
                  for e in _DHL_SCAN_P3_EXTRA_RE.finditer(block)]
        add(n, m.group("awb"), m.group("ref"), m.group("date"), m.group("origin"), m.group("dest"), None,
            (service, _dhl_clean_amount(m.group("charge")), _dhl_clean_amount(m.group("vat"))), extras)

    header = _dhl_common_header(text)
    _dhl_clear_unused_header(header)
    return {"header": header, "items": items}


# ---------------------------------------------------------------------------
# (F) 掃描版多票 AWB 帳單，psm 12 重新 OCR (2026-11-18 低等級 BDOIR00051385、
#     INV JKTIR002732507 等)
# ---------------------------------------------------------------------------
#
# 跟 (A) 一樣是「清楚」版面 (有 Air Waybill/Shippers Reference 表頭)，但掃描
# 品質不夠好，預設 OCR (相當於 psm 3) 會把同一票的欄位拆成好幾個不相鄰的
# 文字區塊、順序打亂，_parse_dhl_regular() 的單行 regex 完全抓不到。改用
# psm 12 (把每一塊文字當獨立區塊，不嘗試重組成段落) 重新 OCR 這一頁 (見
# register_supplier() 的 ocr_psm 清單)，輸出會變成「一行一個值」，但還是
# 按照每一票的視覺順序排列 (票號 → 日期+起運地 → 目的地 → EXPRESS →
# 重量代碼 → 件數/運費 → VAT/代碼 → 含稅小計 → 寄件人 → 收件人 → …接著
# 額外費用 → 下一票)，只是中間常夾雜地址、聯絡人這些雜訊行。
#
# 策略跟逐行比對硬湊不同：一票的「主要 9 個值」用一個鎖定連續 9 行的
# regex 整段比對 (這 9 行之間沒有雜訊夾雜，掃描夠清楚的票一定連續)；額外
# 費用則在這一票範圍內找「名稱 (白名單) + 金額 + VAT/代碼 + 小計」這 4 行
# 連續出現的地方，中間的雜訊行會被跳過。任何一個數字被 OCR 讀壞 (例如
# "2L341A" 應該是 "20,341 A") 就讓該 regex 整段比對不到，這一票 (或這筆
# 額外費用) 直接漏掉，不湊假數字；整張一票都拼不出來就回傳 None，讓
# parse_dhl() 退回「無法判讀」。只救得回掃描品質夠好、OCR 沒把數字讀錯的
# 部分，不是每一份都能救回來 (使用者 2026-11-18 確認接受這個取捨)。

_PSM12_MAIN_RE = re.compile(
    # psm 12 常在每個文字區塊之間多印空白行，欄位之間一律用 \s+ (可以跨過
    # 空白行)；只有「同一行」的欄位 (票號+Shippers Reference、件數+運費同一
    # 行時) 才用 [ \t]+ (不能跨行，避免吃到下一個欄位)
    r"(?P<awb>\d{6,12})(?:[ \t]+(?P<ref>\S{5,}))?\s+"
    # 日期可能印成 "24-12-2024"，掃描品質差時日跟月中間的 "-" 會被 OCR 吃掉
    # 變成 "0409-2026" (日 04、月 09、年 2026)，兩種寫法都接受
    # 日期跟起運地可能同一行 ("24-12-2024 JKT, JAKARTA")，也可能各佔一行
    # (2026-11-18 低等級 INV JKTIR002732507 第 2 票)，用 \s+ 兩種都接受
    r"(?:(?P<d1>\d{2})-(?P<m1>\d{2})-(?P<y1>\d{4})|(?P<d2>\d{2})(?P<m2>\d{2})-(?P<y2>\d{4}))\s+"
    r"(?P<origin>[A-Z]{2,4},\s*[A-Z][A-Z ().'’\-&]*?)\s+"
    r"(?P<dest>[A-Z]{2,4},\s*[A-Z][A-Z ().'’\-&]*?)\s+"
    r"EXPRESS\s+"
    r"(?P<weight>-?\d+(?:\.\d+)?)[ \t]*(?P<wcode>[A-Za-z])\s+"
    # 件數/運費可能同一行 ("2 6,834,533")，也可能各佔一行
    r"(?:(?P<items1>\d+)[ \t]+(?P<charge1>[\d,]+)|(?P<items2>\d+)\s+(?P<charge2>[\d,]+))\s+"
    r"(?P<vat>[\d,]+)[ \t]*[A-Za-z]\s+"
    r"(?P<total>[\d,]+)"
)


_PSM12_AWB_LINE_HAS_BOTH_PORTS_RE = re.compile(
    r"^\d{6,12}\b.*[A-Z]{2,4},\s*[A-Z][A-Za-z ().'-]+.*[A-Z]{2,4},\s*[A-Z][A-Za-z ().'-]+", re.MULTILINE)


def _dhl_is_scan_awb_scrambled(text: str) -> bool:
    """(A) 乾淨版面「掃描品質不好」的頁才用 psm 12 重新 OCR。只看
    _dhl_is_regular()/_parse_dhl_regular() 抓不抓得到不夠準：DUTIES & TAXES
    這種子版型，起運地/目的地印在同一行 (跟票號同一行)，單獨這一頁本來就
    抓不到 (要跟第 1 頁合看)，但那不代表掃描品質差，psm 12 反而會把它搞亂
    (2026-11-18 迴歸測試 sample1 低等級)。真正需要 psm 12 的掃描品質差版面，
    起運地跟目的地中間夾著收發件人姓名/地址，不會印在票號同一行，用這個
    區分 (BDOIR00051385、INV JKTIR002732507)。"""
    if not _dhl_is_regular(text):
        return False
    if _PSM12_AWB_LINE_HAS_BOTH_PORTS_RE.search(text):
        return False
    upper = text.upper()
    if "NUMBER OF PAGES: 2 OF" in upper or "NUMBER OF PAGES: 3 OF" in upper:
        # 這是 (E) 掃描版 3 頁多票帳單專用的頁碼標記 (_parse_dhl_scan_multi())，
        # 已經有專門的拆解邏輯處理，不要用 psm 12 蓋過去 (2026-11-18 迴歸測試
        # sample19 低等級)
        return False
    return _parse_dhl_regular(text) is None


def _parse_dhl_scan_awb_psm12(text: str) -> Optional[Dict]:
    main_matches = list(_PSM12_MAIN_RE.finditer(text))
    if not main_matches:
        return None  # psm 12 也拼不出乾淨的一票，讓 parse_dhl() 退回「無法判讀」

    svc_m = _DHL_SERVICE_NAME_PATTERN.search(text)
    service_name = svc_m.group("svc").strip() if svc_m else "EXPRESS WORLDWIDE"
    subtotal_matches = list(_DHL_SERVICE_SUBTOTAL_PATTERN.finditer(text))

    def _service_name_for(pos: int) -> str:
        for sm in subtotal_matches:
            if sm.start() >= pos:
                return sm.group("name").strip().upper()
        return service_name

    # 這份帳單的「Analysis of Extra Charges」只列名稱、沒有附金額時，
    # _dhl_extract_charge_name_whitelist() 抓不到白名單 (2026-11-18 低等級
    # INV JKTIR002732507)：退回最常見的兩種額外費用名稱當白名單
    whitelist = _dhl_extract_charge_name_whitelist(text) or ["DEMAND SURCHARGE", "FUEL SURCHARGE"]
    alt = "|".join(re.escape(n) for n in sorted(whitelist, key=len, reverse=True))
    extra_re = re.compile(
        rf"(?P<desc>{alt})\s+(?P<amount>[\d,]+)\s+"
        rf"(?P<vat>[\d,]+)[ \t]*[A-Za-z]\s+(?P<total>[\d,]+)")

    boundaries = [m.start() for m in main_matches] + [len(text)]
    items: List[Dict] = []
    for idx, m in enumerate(main_matches):
        block = text[m.end():boundaries[idx + 1]]
        day, month, year = (m.group("d1", "m1", "y1") if m.group("d1")
                             else m.group("d2", "m2", "y2"))
        items_count = m.group("items1") or m.group("items2")
        charge = m.group("charge1") or m.group("charge2")
        overrides = {
            "bl_no": m.group("awb"),
            "order_no": m.group("ref").split("/")[0] if m.group("ref") else None,
            "onboard_date": _format_date_en(day, month, year),
            "port_of_loading": m.group("origin").strip(),
            "port_of_discharge": m.group("dest").strip(),
            "volume": (0 if float(m.group("weight")) == 0
                       else _fmt_volume(kg=f"{float(m.group('weight')):g}")),
        }
        items.append({
            "description": _service_name_for(m.start()),
            "amount": _dhl_clean_amount(charge),
            "vat": _dhl_clean_amount(m.group("vat")),
            **overrides,
        })
        if extra_re:
            for em in extra_re.finditer(block):
                items.append({
                    "description": em.group("desc").strip(),
                    "amount": _dhl_clean_amount(em.group("amount")),
                    "vat": _dhl_clean_amount(em.group("vat")),
                    **overrides,
                })

    header = _dhl_common_header(text)
    _dhl_clear_unused_header(header)
    return {"header": header, "items": items}


def _dhl_audit_balances(result: Dict, text: str) -> Optional[bool]:
    """result 的費用加總 (含 VAT) 是否等於整張帳單的含稅總額；沒有總額規則
    可比對時回傳 None (不判斷，呼叫端當作「沒理由不信任」處理)。"""
    total = _dhl_extract_grand_total(text)
    if total is None:
        return None
    s = sum((it.get("amount") or 0) + (it.get("vat") or 0) for it in result["items"])
    return abs(s - total) <= 1


def _dhl_pick_regular_or_psm12(regular: Dict, text: str) -> Dict:
    """(A) 乾淨版面的單行 regex 掃描品質不好時，偶爾會在打散的文字裡誤湊出
    一筆不完整的假比對 (2026-11-18 低等級 INV JKTIR002732507：只湊到第 1
    票、漏了第 2 票跟額外費用)。只有在 (A) 的結果金額稽核『不通過』、改用
    (F) psm 12 重新 OCR 的結果『通過』時才換，其餘情況 (稽核通過、或兩者
    都不通過、或沒有總額規則可比對) 一律還是信任 (A)，不要亂猜——避免這個
    備援影響其他原本就該用 (A)/(E)/(B)/(C)/(D) 的既有樣本 (2026-11-18 迴歸
    測試 sample1/sample19 曾被誤蓋過，見這兩份樣本的既有正確答案)。"""
    if _dhl_audit_balances(regular, text) is False:
        psm12 = _parse_dhl_scan_awb_psm12(text)
        if psm12 is not None and _dhl_audit_balances(psm12, text) is True:
            return psm12
    return regular


def parse_dhl(text: str) -> Dict:
    if _dhl_is_unreadable(text):
        # 標記值要跟 validation_streamlit.UNREADABLE_DESC 一致 (驗證層判 ERROR)
        result = {"header": _dhl_common_header(text),
                  "items": [{"description": "UNREADABLE", "amount": None, "vat": None}]}
    elif _dhl_is_forwarding(text):
        result = _parse_dhl_forwarding(text)
    elif _dhl_is_inbound_charges(text):
        result = _parse_dhl_inbound_charges(text)
    elif _dhl_is_duty(text):
        result = _parse_dhl_duty(text)
    elif _dhl_is_regular(text) and (regular := _parse_dhl_regular(text)) is not None:
        result = _dhl_pick_regular_or_psm12(regular, text)
    elif _dhl_is_regular(text) and (scan_multi := _parse_dhl_scan_multi(text)) is not None:
        result = scan_multi
    elif (_dhl_is_regular(text) and (psm12 := _parse_dhl_scan_awb_psm12(text)) is not None
          and _dhl_audit_balances(psm12, text) is True):
        result = psm12
    else:
        result = _parse_dhl_scanned_customs(text)
    # OCR 把抬頭讀成 "PT GIROTIKA SEMESTA" 時供應商會抓不到：供應商固定
    result["header"]["supplier"] = result["header"].get("supplier") or "PT BIROTIKA SEMESTA / DHL EXPRESS"
    return result


def _dhl_extract_grand_total(text: str) -> Optional[int]:
    """含稅總額 = 每一票最後單獨一行的總費用 (例如 "2,917,670" = 該票費用 + VAT)
    加總 (使用者 2026-10-27 提示：每一票的項目總額 + VAT = 每一票的總費用)；
    找不到就用第 1 頁 Total Amount (IDR) 的含稅總額。"""
    if _dhl_is_forwarding(text):
        # 含稅總額 "TOTAL IDR 8.121.708"；月結單好幾張發票各自一個 TOTAL IDR，
        # 全部加總才能跟全部發票的費用+VAT 加總做稽核 (見 _dhl_extract_total())
        amounts = [a for a in (_dhl_fwd_amount(v)
                                for v in re.findall(r"^TOTAL IDR\s+([\d.,]+)", text, re.MULTILINE))
                   if a is not None]
        return sum(amounts) if amounts else None
    if _dhl_is_inbound_charges(text):
        # 進口代墊費用的應付總額 "Please Pay This Amount: IDR 28,091,251"；
        # "IDR" 跟數字之間可能被 OCR 雜訊字元卡住 ("IDR} 482,316"，2026-11-16
        # D000803090 低等級)，用 \W* 取代 \s+ 容許非數字雜訊。
        return _dhl_clean_amount(_search(r"Please Pay This Amount:\s*IDR\W*([\d,]+)", text))
    # 只看逐票明細 (第一個 "Air Waybill" 表頭到最後一個 "Service Sub Total")，
    # 不吃到後面附件 (報關單、商業發票) 裡單獨一行的數字
    start = text.find("Air Waybill")
    end = text.rfind("Service Sub Total")
    detail = text[start:end] if 0 <= start < end else ""
    per_shipment = re.findall(r"^\s*(-?\d{1,3}(?:,\d{3})+)\s*$", detail, re.MULTILINE)
    m = re.search(r"Total\s+Amount\s*\(IDR\)\s+-?[\d,]+\s+-?[\d,]+\s+(-?[\d,]+)", text)
    printed = _dhl_clean_amount(m.group(1)) if m else None
    if per_shipment:
        total = sum(_dhl_clean_amount(v) for v in per_shipment)
        # 最後一票之後的獨立費用 (例如 PLASTIC FLYER、A TAX CODE ADJUSTMENT) 不在任何一票的
        # 小計行，每票加總會少算；兩者不同時以第 1 頁的含稅總額為準 (2026-11-03 BDOR002924715)
        return printed if printed is not None and total != printed else total
    return printed


register_supplier(
    "DHL", "PT BIROTIKA SEMESTA / DHL EXPRESS",
    detect_dhl, parse_dhl,
    extract_total=_dhl_extract_total, extract_grand_total=_dhl_extract_grand_total,
    # 掃描版 INBOUND 的 Billing Details 金額欄、Destination 預設 OCR 讀錯 (302,432 → 402,442、JKT → JIT)，
    # psm 6 (整頁當成一個文字區塊) 讀得對；只對掃描版 INBOUND 頁換 OCR 模式 (2026-11-03 D000794106)。
    # 掃描版多票 AWB 帳單預設 OCR 把欄位拆散、順序打亂時，改用 psm 12 (離散文字區塊)，
    # 看 _dhl_is_scan_awb_scrambled() 說明 (2026-11-18 低等級 BDOIR00051385 等)
    # 多票 AWB 那組 verify=False：這一頁單獨拿出來核算總額沒有意義 (含稅總額
    # 要跟第 1 頁彙總表合看)，改信任 _parse_dhl_scan_awb_psm12() 自己的嚴格比對
    # 多票 AWB 那組 verify=False (原因見上)，require_detect=False：這一頁單獨
    # 拿出來常抓不到供應商關鍵字 (只有第 1 頁彙總表有)，signal 不可靠，改信任
    # gate 自己的內容判斷；INBOUND 那組兩個都維持預設 True，跟原來行為一致
    ocr_psm=[(6, _dhl_is_scan_reimburse), (12, _dhl_is_scan_awb_scrambled, False, False)],
    invoice_page=dhl_invoice_page,
)


# ===========================================================================
# 供應商 13：PT DSV Transport Indonesia (multi_page，一份 PDF 裡有好幾張
# 各自獨立的發票，但『一張發票』實際上橫跨兩個實體頁面)
# ===========================================================================
#
# 這份 PDF 版面比較特別：一張發票印出來是 2 頁 ("Page 1 of 2"/"Page 2 of
# 2")，一份 PDF 又可能塞好幾張這樣的發票 (這次樣本是 3 張發票、共 6 頁)。
# 好在每張發票需要的欄位 (抬頭 + 費用明細金額) 全部都印在「Page 1 of 2」
# 那一頁上，「Page 2 of 2」只有 SUBTOTAL/PPN/TOTAL 這種彙總數字跟匯款
# 資訊，我們的 16 個標準欄位都用不到，所以不用真的把兩頁文字合併，讓
# detect_dsv() 只認「Page 1 of 2」那一頁 (靠這頁才有的 "CHARGES IN IDR"
# 表頭關鍵字判斷)，multi_page 架構逐頁辨識時「Page 2 of 2」會被跳過，剛好
# 就是我們要的效果 (不會多出一筆重複/空白的列)。
#
# 費用明細每一項的說明文字會換行 (例如 "THC (Terminal Handling Charge) -
# Greater of (Min\nRate IDR 73427,00, 8,471 Cubic Meter(s) @ IDR\n
# 73427,00/M3)")，但只有「第一行」的結尾會是這一項的 PPN 金額 + 正式金額
# 兩個數字，續行都是說明文字沒有這種「結尾兩個數字」的樣式，所以逐行比對
# 就能只抓到每一項的第一行，不用特別處理續行合併。正確答案的 Amount 對應
# 的是 "CHARGES IN IDR" 這一欄 (行尾最後一個數字)，不是前面的
# "PPN IN IDR" 那一欄。
def _dsv_is_copy_only(text: str) -> bool:
    """這一頁 (或這張發票的附屬頁) 是不是只有「副本 (COPY)」頭銜、沒有
    「正本 (ORIGINAL)」頭銜。detect_dsv() 跟 _dsv_extract_total() 都要用，
    避免副本頁重複計入 (發票本身或未稅總額)。"""
    return bool(re.search(r"^(?:INVOICE|CREDIT\s+NOTE)\s+\S+\s+COPY\b", text, re.MULTILINE)
                and not re.search(r"^(?:INVOICE|CREDIT\s+NOTE)\s+\S+\s+ORIGINAL\b", text, re.MULTILINE))


def detect_dsv(text: str) -> bool:
    """每張發票除了正本 ("INVOICE ID610286388 ORIGINAL") 還附一頁內容相同的
    副本 ("… COPY")。只有副本的頁不算 (逐頁擷取時會略過)，不然發票號碼抓
    不到、費用也會重複算一次。有些出貨單是「更正前一張發票」的 CREDIT NOTE
    ("CREDIT NOTE ID620023184 ORIGINAL")，頭銜不是 INVOICE，要一併辨識
    ORIGINAL/COPY，否則 COPY 頁也會被當成獨立發票重複計入
    (2026-11-14 HARDASES_16OKTOBER)。"""
    upper = text.upper()
    if "CHARGES IN IDR" not in upper:
        return False
    # "CHARGES IN IDR" 這個欄位名稱不是 DSV 獨有的：PT KINTETSU WORLD
    # EXPRESS INDONESIA 的帳單也用同一欄名，但完全沒有「INVOICE 發票號碼
    # ORIGINAL/COPY」這個 DSV 固定會印的頭銜 (Kintetsu 只印 "TAX INVOICE
    # 61013029882500"，沒有 ORIGINAL/COPY 字樣)，會被誤判成 DSV 帳單，擷取
    # 出一堆抓不到值的欄位 (2026-11-23 使用者回報「61013029882500 - INV.pdf」
    # 誤判)。注意：不能改成要求整頁出現 "DSV" 字樣——正本的「Page 1 of 2」
    # 品項頁本身並不會印 DSV 公司名稱 (只有「Page 2 of 2」附屬頁才有)，那樣
    # 改會讓品項頁偵測失敗 (2026-11-23 regression sample1/sample2 證實)。
    if not re.search(r"^(?:INVOICE|CREDIT\s+NOTE)\s+\S+\s+(?:ORIGINAL|COPY)\b", text, re.MULTILINE):
        return False
    return not _dsv_is_copy_only(text)


_DSV_ITEM_PATTERN = re.compile(
    # 舊版 PPN 欄前面有稅率 "11%=333.313" (2026-10-30 DSV 2024-12 "Multiple Invoices … Total 2_6")
    r"^(?P<desc>.+?)\s+-\s+.*?\s+(?:\d+%=)?(?P<ppn>[\d.]+)\s+(?P<amount>[\d.]+)$",
    re.MULTILINE,
)
# 空運版型的航班/主單/分單行 (2026-11-02 DSV 掃描 EDC1103787)
_DSV_AIR_FLIGHT_PATTERN = re.compile(
    r"^(?P<flight>[A-Z0-9]{2}\d{2,4})\s*/\s*\S+\s*/\s*\S+\s+(?P<mawb>\d[\d-]*)\s+(?P<hawb>[A-Z0-9][A-Z0-9-]*)\s*$",
    re.MULTILINE,
)
# 船名/航次 | 船運號碼 (OCEAN BILL OF LADING) | 分提單號碼 (HOUSE BILL OF LADING)。
# 第 4 段 (IMO/REFERENCE) 可能有逗號與空白 ("CID1850383, CSG322832")，前面一律略過
_DSV_VESSEL_BL_PATTERN = re.compile(
    r"^(?P<vessel>.+?)\s*/\s*(?P<voyage>\S+)\s*/\s*\S+\s*/\s*(?:[^\n]*?\s)?"
    r"(?P<ocean_bl>[A-Z0-9]+),?\s+(?P<house_bl>[A-Z0-9]+)$",
    re.MULTILINE,
)
# 船運號碼可能換行接在下一行 ("OOLU2323060790, EDC1665906" 下面還有 "ONEYSING15012400")
_DSV_OCEAN_BL_CONT_PATTERN = re.compile(r"[ \t]*\n[ \t]*(?P<bl>[A-Z]+\d{6,})[ \t]*(?=\n|$)")
# 費用行的金額讀不出來 ("Customs EDI Fee - Base Rate IDR 300000,00 33.000 ys")：仍列出，金額 N/A
_DSV_UNREADABLE_ITEM_PATTERN = re.compile(
    r"^(?P<desc>[A-Za-z][^\n]*?)[ \t]+(?:\d+%=)?(?P<ppn>\d{1,3}\.\d{3})[ \t]+(?P<junk>[A-Za-z][^\n]*)$",
    re.MULTILINE,
)


def _dsv_invoice_no(value: Optional[str]) -> Optional[str]:
    """DSV 發票號碼一律是 ID 開頭；掃描時 I 常被讀成 1 ("1D610315221"，2026-11-02)。"""
    return re.sub(r"^1D", "ID", value) if value else value


def _dsv_clean_amount(text: Optional[str]) -> Optional[int]:
    """'3.140.183' (句點千分位、無小數) -> 3140183。"""
    if not text:
        return None
    text = text.strip().replace(".", "")
    return int(text) if text.isdigit() else None


# 有些費用名稱後面沒有 " - 說明" ("Detention 598.541 5.441.280"，使用者 2026-10
# 樣本 ID610196477)；只在 CHARGES 表格裡用，避免抓到其他兩個數字結尾的行
_DSV_ITEM_PLAIN_PATTERN = re.compile(
    # 免稅費用的 PPN 欄寫 "Exempt" ("Reimbursement Storage JAS Exempt 265.243")
    r"^(?P<desc>[A-Za-z].*?)\s+(?:\d+%=)?(?P<ppn>\d{1,3}(?:\.\d{3})*|Exempt)\s+(?P<amount>\d{1,3}(?:\.\d{3})*)$",
    re.MULTILINE,
)


def _dsv_extract_items(text: str) -> List[Dict]:
    items: List[Dict] = []
    matches = list(_DSV_ITEM_PATTERN.finditer(text))
    # 續頁沒有 "TOTAL CHARGES"，到 "Continued Over" 為止 (抽樣 ID610286388)
    # 掃描檔的表頭行尾可能有 OCR 雜訊 ("CHARGES IN IDR}")，表頭後面到換行都略過 (2026-11-02 DSV 掃描 EDC1103787)
    sec = re.search(r"CHARGES IN IDR[^\n]*\n(.*?)\n\s*(?:TOTAL CHARGES|Continued Over)", text, re.DOTALL)
    if not matches:
        matches = list(_DSV_ITEM_PLAIN_PATTERN.finditer(sec.group(1))) if sec else []
    elif sec:
        # 同一張也可能混著沒有 " - 說明" 的費用 ("B/L (Bill of Lading) 16.500 150.000"，
        # 2026-10-28 抽樣 ID610199356)：表格裡其他行也用簡單格式補上，依原文順序
        dash_lines = {m.group(0) for m in matches}
        plain = [m for m in _DSV_ITEM_PLAIN_PATTERN.finditer(sec.group(1)) if m.group(0) not in dash_lines]
        if plain:
            order = sec.group(1)
            matches = sorted([m for m in matches if m.group(0) in order] + plain,
                             key=lambda m: order.find(m.group(0))) + [m for m in matches if m.group(0) not in order]
    for m in matches:
        items.append({
            # 名稱後面的費率說明不要 ("Overtime charge IDR 175000,00/hours/truck")
            "description": re.sub(r"\s+IDR\s+[\d.,]+/.*$", "", m.group("desc").strip()),
            "amount": _dsv_clean_amount(m.group("amount")),
            # 費用明細行裡 "PPN IN IDR" 這一欄就是這筆費用的稅額 (VAT)，
            # 跟 "CHARGES IN IDR" (amount) 並排在同一行，_DSV_ITEM_PATTERN
            # 本來就有抓這個群組，只是先前沒有用上。
            "vat": _dsv_clean_amount(m.group("ppn")),
        })
    # 金額讀不出來的費用行：照列，金額 N/A，讓驗證層標出來 (2026-11-02 EDC1591119 Customs EDI Fee)
    if sec:
        # 已經被上面的 dash/plain 格式抓到的整行不要再比對一次，否則費用說明裡
        # 剛好有「數字 + 英文字」的片段 (例如 "Seal - Security Seal @IDR 10.000 X
        # 500 PCS 550.000 5.000.000" 的 "10.000 X") 會被誤認成另一筆讀不出金額的
        # 費用，多出一筆重複的 None 列 (2026-11-15 抽樣 ID610210169)。
        already = {m.group(0) for m in matches}
        for m in _DSV_UNREADABLE_ITEM_PATTERN.finditer(sec.group(1)):
            if m.group(0) in already:
                continue
            desc = m.group("desc").strip()
            # "Total CTN : 78"、"Total CBM : 6.174 CBM" 是費用表後面附的件數/材積
            # 小計，不是費用列 (2026-11-15 抽樣 NIKOMAS_08SEPTEMBER)，不要當成金額
            # 讀不出來的費用列出
            if re.match(r"^Total\s+(?:CTN|CBM)\b", desc, re.IGNORECASE):
                continue
            # VAT 也不填：金額與稅額都 N/A 才會被驗證層判為缺漏 (有稅額的 N/A 金額會被當成稅金列)
            items.append({
                "description": re.split(r"\s+-\s+|\s+IDR\s", desc)[0],
                "amount": None,
                "vat": None,
            })
    return items


def parse_dsv(text: str) -> Dict:
    header: Dict[str, Optional[str]] = {}

    header["supplier"] = "PT DSV Transport Indonesia"
    # CREDIT NOTE (更正前一張發票的單據) 也用自己的編號當發票號碼 (2026-11-14 HARDASES_16OKTOBER)
    header["invoice_no"] = _dsv_invoice_no(
        _search(r"(?:INVOICE|CREDIT\s+NOTE)\s+(\S+)\s+ORIGINAL", text))

    # 掃描檔的標籤可能變成 "INVOICEDATE" 或前面多一個 "["：("PT. HARDASES ABADI INDONESIA [INVOICEDATE 23-Apr-26"，
    # 2026-11-02 掃描 INV000000484196)
    m = re.search(
        r"^(.+?)\s*\[?\s*INVOICE\s*DATE\s+(\d{1,2}-[A-Za-z]{3}-\d{2})", text, re.MULTILINE
    )
    if m:
        header["consignee"] = m.group(1).strip()
        header["invoice_date"] = _dsv_parse_date(m.group(2))
    else:
        header["consignee"] = None
        header["invoice_date"] = None
        # 掃描檔的 "INVOICE DATE" 行可能整行掉字，改抓帳單寄送對象：「PT.」開頭、下一行是 JL 地址
        m = re.search(r"^(PT\.?\s[^\n]+?)\s*\n\s*JL\b", text, re.MULTILINE)
        header["consignee"] = m.group(1).strip() if m else None

    # "ULTIMATE SHIPPER" 跟 "ULTIMATE CONSIGNEE" 兩欄的名稱是左右並排、
    # 兩欄中間沒有明顯分隔符號 (pdfplumber 抽取後變成同一行文字直接黏在
    # 一起，例如 "PT. GLOSTAR INDONESIA ADIDAS SPOR MALZEMLERI...")，沒辦
    # 法單純用正則表達式切開兩欄。但觀察到的樣本裡，ULTIMATE SHIPPER 的值
    # 每一張都跟最上面「帳單寄送對象」(也就是 header["consignee"]) 完全
    # 一樣 (都是同一家委任 DSV 出貨的公司)，所以直接沿用已經可靠抓到的
    # consignee 值，不用再另外處理那兩欄黏在一起的文字。
    header["shipper"] = header["consignee"]

    # 欄位空白時下一行就是 "GOODS DESCRIPTION" 標題，不是單號 (2026-10-30 ID610184985)；
    # 撇號也可能是 "OWNER’'S"
    # 整行照抄 (使用者 2026-10-30 決定，例如 "FIAT, OCTOBER, PWJ")
    # 沒有任何數字的 ORDER 不計入 (validation_streamlit.py SUPPLIER_EXEMPTIONS)，不要在這裡改擷取規則
    header["order_no"] = _search(r"OWNER\S{0,3}S REFERENCE\s*\n\s*(?!GOODS DESCRIPTION)(.+)", text)

    # 港口照抄整段 "IDJKT = Jakarta, Java, Indonesia" (使用者 2026-10-25 規定)。
    # ETA 可能沒有印 ("… 28-Feb-25 ZAJNB = Johannesburg, South Africa"，樣本 ID610160512)
    m = re.search(
        r"^([A-Z]{5}\s*=\s*[^\n]+?)\s+(\d{1,2}-[A-Za-z]{3}-\d{2})\s+([A-Z]{5}\s*=\s*[^\n]+?)"
        r"(?:\s+(\d{1,2}-[A-Za-z]{3}-\d{2}))?\s*$",
        text, re.MULTILINE,
    )
    if m:
        # 名稱太長會換行，行尾留下逗號 ("MYPKG = Port Klang (Pelabuhan Klang),")
        header["port_of_loading"] = m.group(1).strip(" ,")
        header["onboard_date"] = _dsv_parse_date(m.group(2))
        header["port_of_discharge"] = m.group(3).strip(" ,")
        header["arrive_date"] = _dsv_parse_date(m.group(4))
    else:
        header["port_of_loading"] = None
        header["onboard_date"] = None
        header["port_of_discharge"] = None
        header["arrive_date"] = None

    # 船名/提單只在 "… HOUSE BILL OF LADING" 表頭到 "ORIGIN" 之間找，避免抓到頁尾網址。
    # 併櫃 (LCL) 只有一個號碼 "/ EDC1118207"：那是 House B/L，船名、MBL 填 N/A
    # (使用者 2026-10 樣本 ID610160512)
    header["vessel"] = header["bl_no"] = header["mbl_no"] = None
    sec = re.search(r"HOUSE BILL OF LADING\s*\n(.*?)\n\s*ORIGIN\b", text, re.DOTALL)
    if sec:
        m = _DSV_VESSEL_BL_PATTERN.search(sec.group(1))
        if m:
            header["vessel"] = f"{m.group('vessel').strip()} / {m.group('voyage').strip()}"
            # 使用者 2026-11-02 規定：OCEAN BILL OF LADING → B/L NO.，HOUSE BILL OF LADING → MBL NO.
            cont = _DSV_OCEAN_BL_CONT_PATTERN.match(sec.group(1), m.end())
            ocean = [m.group("ocean_bl")] + ([cont.group("bl")] if cont else [])
            header["bl_no"] = ", ".join(ocean)
            header["mbl_no"] = m.group("house_bl").strip()
            # MBL NO. 只有英文、沒有數字是原帳單問題 (validation_streamlit.py KNOWN_SOURCE_ISSUES)，不要在這裡改擷取規則
        else:
            m = re.search(r"^\s*/\s*([A-Z0-9]+)\s*$", sec.group(1), re.MULTILINE)
            header["bl_no"] = m.group(1) if m else None
    # 空運版型沒有 "HOUSE BILL OF LADING" 區塊，改用 "FLIGHT / DATE & REFERENCE MAWB HAWB" 那一行
    # ("CX776 / 18-Jan / CID1713939 16085812311 EDC1103787")：船名=航班，MBL=MAWB，B/L=HAWB
    if header["mbl_no"] is None:
        m = _DSV_AIR_FLIGHT_PATTERN.search(text)
        if m:
            header["vessel"] = m.group("flight")
            header["mbl_no"] = m.group("mawb")
            header["bl_no"] = m.group("hawb")

    # 貨櫃號碼只在 "CONTAINERS" 區塊找；沒有這個區塊 (併櫃) 時填 N/A，
    # 不要抓到費用名稱 "THC (Terminal Handling Charge)"
    # 只收標準貨櫃號碼 (4 個字母 + 7 個數字)；空運的貨盤 "176-22905820 (LD-1…)" 不是貨櫃，填 N/A
    sec = re.search(r"^CONTAINERS\s*\n(.*?)(?:\n\s*(?:Total CO|CO₂|CHARGES)\b|\Z)",
                    text, re.DOTALL | re.MULTILINE)
    m = re.search(r"^([A-Z]{4}\d{7})\s*\(", sec.group(1), re.MULTILINE) if sec else None
    header["container_no"] = m.group(1) if m else None

    m = re.search(r"[\d.]+\s*KG\s+([\d.]+)\s*M3", text)
    # VOLUME 欄被其他文字蓋住讀不到時，用費用說明的 "1,001 Cubic Meter(s)"
    m_cbm = None if m else re.search(r"(\d+),(\d{3})\s+Cubic Meter", text)
    # 材積統一寫法 (見 _fmt_volume)：整櫃數 "PCIU9246720 (40HC - …) / FCL" ->
    # "1X40HC"；散貨寫 CBM
    fcl = re.findall(r"^\S+\s*\((\w+)\s*-[^)]*\)\s*/\s*FCL", sec.group(1), re.MULTILINE) if sec else []
    header["volume"] = _fmt_volume(
        containers=[(1, kind) for kind in fcl],
        cbm=(m.group(1) if m else f"{m_cbm.group(1)}.{m_cbm.group(2)}" if m_cbm else None))

    items = _dsv_extract_items(text)
    if not items:
        items = [{"description": None, "amount": None}]

    return {"header": header, "items": items}


def _dsv_pages(pdf_path: str) -> List[str]:
    """DSV 掃描帳單頁用 400 dpi、psm 4 重做 OCR：預設 OCR 會整行漏掉 "INVOICE DATE"
    與日期 (2026-11-02 掃描 EDC1103787，400 dpi psm 4 讀得到 "INVOICE DATE 21-Jan-25")。
    只重做認得出 DSV 帳單的掃描頁，其他頁維持原樣。"""
    pages = extract_pages_from_pdf(pdf_path)
    for i in _scanned_page_indexes(pdf_path):
        if not (detect_dsv(pages[i]) or re.search(r"INVOICE\s*\w{0,2}\d{9}\s*ORIGINAL", pages[i])):
            continue
        # psm 4 有時整行漏掉 "INVOICE DATE" 那一行 (2026-11-02 掃描 RAF0492357)，psm 6 讀得到，
        # 但 psm 6 整頁換掉會改變其他欄位 (訂單號、發票號碼)，所以只把 psm 6 的「發票日期那一行」接到 psm 4 後面
        text = _ocr_page_with_psm(pdf_path, i, 4)
        if not re.search(r"INVOICE\s*DATE", text):
            m = re.search(r"^[^\n]*INVOICE\s*DATE\s+\d{1,2}-[A-Za-z]{3}-\d{2}[^\n]*$",
                          _ocr_page_with_psm(pdf_path, i, 6), re.MULTILINE)
            if m:
                text = text + "\n" + m.group(0)
        pages[i] = text
    return pages


register_supplier(
    "DSV", "PT DSV Transport Indonesia",
    detect_dsv, parse_dsv, multi_page=True,
    extract_total=_dsv_extract_total,
    page_text=_dsv_pages,
)


# ===========================================================================
# 供應商 14：P.T. EVERGREEN LOGISTICS INDONESIA (海運帳單)
# ===========================================================================
#
# 版面特徵：跟 INDOPROSTIME/MAERSK 同款「左右並排欄位、只隔一個空白」排版，
# 例如：
#   "HBL : RWRD501600002926 CONTAINER NO : KMTU9431774"
#   "MBL : KMTCPUSK052666 CONSIGNEE : PT. POU YUEN INDONESIA"
#   "DESTINATION : JAKARTA ETD/ETA : 20260701"
# 一樣用「遇到下一個已知欄位關鍵字就停止」處理。
#
# 日期是 8 位數字的 YYYYMMDD (例如 'Invoice Date : 20260814'，
# 'ETD/ETA : 20260701')，沒有分隔符號，用 _evergreen_parse_yyyymmdd()
# 轉成 'DD.MM.YYYY'。這家帳單只有一個 ETD/ETA 日期同時代表到離岸，正確
# 答案只對應到 arrive_date，onboard_date 這張帳單沒有，留 None 補 N/A。
#
# 費用明細行是 "全大寫描述 + IDR + 金額" (例如 'OCEAN FREIGHT IDR
# 11,562,850')；VAT 那一行 (稅金) 正確答案沒有列成單獨一筆費用明細 (直接
# 併入總額，不算費用明細)，所以擷取時要排除 "VAT" 這一行，避免多算一筆。

def detect_evergreen(text: str) -> bool:
    return "EVERGREEN LOGISTICS" in text.upper()


_EVERGREEN_LABEL_WORDS = [
    r"To", r"Invoice\s*No\.?", r"Invoice\s*Date", r"HBL", r"MBL",
    r"CONTAINER\s*NO", r"CONSIGNEE", r"DESTINATION", r"ETD\s*/\s*ETA",
    r"VSL\s*/\s*VOY",
]
_EVERGREEN_NEXT = "(?:" + "|".join(_EVERGREEN_LABEL_WORDS) + ")"
_EVERGREEN_STOP = rf"(?=\s+{_EVERGREEN_NEXT}\b|\n|$)"


def _evergreen_parse_yyyymmdd(text: Optional[str]) -> Optional[str]:
    """'20260814' (YYYYMMDD，無分隔符號) -> '14.08.2026'。"""
    if not text:
        return None
    m = re.match(r"(\d{4})(\d{2})(\d{2})\s*$", text.strip())
    if not m:
        return None
    year, month, day = m.groups()
    return _format_date_en(day, month, year)


def _evergreen_parse_yyyymmdd_slash(text: Optional[str]) -> Optional[str]:
    """'20260701' (YYYYMMDD) -> '01 Jul 2026'。

    這家供應商正確答案 Excel 裡 arrive_date (ETD/ETA) 這一格過去是「純
    文字」'YYYY/MM/DD' (不是 Excel 日期型態儲存格)，為了配合全系統統一
    改成「月份英文縮寫」的顯示格式，已經請使用者把這一格也改成跟其他
    日期欄位一樣的 'DD Mon YYYY' 文字寫法，所以這裡直接沿用跟
    _evergreen_parse_yyyymmdd() 一樣的共用格式化函式即可。"""
    if not text:
        return None
    m = re.match(r"(\d{4})(\d{2})(\d{2})\s*$", text.strip())
    if not m:
        return None
    year, month, day = m.groups()
    return _format_date_en(day, month, year)


def _evergreen_clean_amount(text: Optional[str]) -> Optional[int]:
    """英式數字 '11,562,850' 或 '4,660,097.00' (逗號千分位，可能有小數點)
    -> 11562850 / 4660097。小數部分是整數金額就轉成 int，不是整數才保留
    小數 (目前觀察到的樣本小數都是 .00，但以防萬一仍支援非整數金額)。
    """
    if not text:
        return None
    text = text.strip().replace(",", "")
    try:
        num = float(text)
    except ValueError:
        return None
    return int(num) if num.is_integer() else num


# 費用明細行，例如 "OCEAN FREIGHT IDR 11,562,850" 或 "ALL IN LOCAL CHARGES
# IDR 4,660,097.00" (金額後面可能有 ".00" 小數)。VAT 這一行 (稅金) 不算
# 進費用明細 (正確答案 Excel 沒有列這一筆)，用負向前瞻排除。
_EVERGREEN_ITEM_PATTERN = re.compile(
    r"^(?!VAT\b)(?P<desc>[A-Z][A-Z /]+?)\s+IDR\s+(?P<amount>[\d,]+(?:\.\d+)?)\s*$",
    re.MULTILINE,
)


def _evergreen_extract_items(text: str) -> List[Dict]:
    items = []
    for m in _EVERGREEN_ITEM_PATTERN.finditer(text):
        items.append({
            "description": m.group("desc").strip(),
            "amount": _evergreen_clean_amount(m.group("amount")),
        })
    vat = _evergreen_extract_vat(text)
    if vat is not None:
        # 跟 APL 同一套慣例：只有一筆費用明細時 (不會混淆稅額對應哪一筆)，
        # VAT 那一列的 Description 直接沿用那筆費用的描述；兩筆以上費用
        # 明細時 (無法判斷稅額對應哪一筆) 留空。
        vat_desc = items[0]["description"] if len(items) == 1 else None
        items.append({"description": vat_desc, "amount": None, "vat": vat})
    return items


def parse_evergreen(text: str) -> Dict:
    header: Dict[str, Optional[str]] = {}

    header["invoice_no"] = _search(r"Invoice\s*No\.?\s*:\s*(\S+)", text)
    header["invoice_date"] = _evergreen_parse_yyyymmdd(
        _search(r"Invoice\s*Date\s*:\s*(\d{8})", text)
    )
    header["supplier"] = _search(
        r"^(P\.T\.\s*EVERGREEN\s+LOGISTICS\s+INDONESIA)\s*$", text
    )
    header["consignee"] = _search(rf"\bCONSIGNEE\s*:\s*(.+?){_EVERGREEN_STOP}", text)
    header["bl_no"] = _search(rf"\bHBL\s*:\s*(.+?){_EVERGREEN_STOP}", text)
    header["mbl_no"] = _search(rf"\bMBL\s*:\s*(.+?){_EVERGREEN_STOP}", text)
    header["port_of_discharge"] = _search(
        rf"\bDESTINATION\s*:\s*(.+?){_EVERGREEN_STOP}", text
    )
    header["arrive_date"] = _evergreen_parse_yyyymmdd_slash(
        _search(rf"\bETD\s*/\s*ETA\s*:\s*(.+?){_EVERGREEN_STOP}", text)
    )
    header["vessel"] = _search(rf"\bVSL\s*/\s*VOY\s*:\s*(.+?){_EVERGREEN_STOP}", text)
    header["container_no"] = _search(
        rf"\bCONTAINER\s*NO\s*:\s*(.+?){_EVERGREEN_STOP}", text
    )

    # 這張帳單沒有訂單編號/開船日/裝貨港/材積/Shipper 資訊，留空給
    # expand_to_rows() 補 N/A。
    header["order_no"] = None
    header["onboard_date"] = None
    header["port_of_loading"] = None
    header["volume"] = None
    header["shipper"] = None

    items = _evergreen_extract_items(text)
    if not items:
        items = [{"description": None, "amount": None, "vat": None}]

    return {"header": header, "items": items}


register_supplier(
    "EVERGREEN_LOGISTICS", "P.T. EVERGREEN LOGISTICS INDONESIA",
    detect_evergreen, parse_evergreen,
    extract_total=_evergreen_extract_total,
    extract_grand_total=_evergreen_extract_grand_total,
)


# ===========================================================================
# 供應商：PT. APL LOGISTICS (單頁、單張發票，VAT 只有整張發票一個總額)
# ===========================================================================
#
# 版面特徵：
#   - "BILLED TO :\nPT. NIKOMAS GEMILANG NO. 2026-0904-0114\n..." -> 公司
#     名稱後面緊接著 "NO." 跟發票號碼，同一行。
#   - 費用明細表格有兩種排版 (同一家供應商、不同帳單會混用)：
#       (a) "Description Amount (IDR)"：單一貨幣，例如
#           "OVERTIME CHARGES 700,000.00"
#       (b) "Description Amount (USD) Amount (IDR)"：雙貨幣並排，例如
#           "SEAL FEE 12.00 217,872.00" (12.00 是美金、217,872.00 才是
#           正確答案要的 Amount(IDR))。
#     兩種排版用同一個規則處理：一律取「這一行最後一個金額數字」當
#     Amount，前面如果還有一個金額數字 (美金) 就直接略過不用。
#   - 費用明細表格裡偶爾會有「不是真正費用」的參考資訊行夾在裡面 (例如
#     "LI No: JKTL246686"、"BOOKING NO.\n319263"，或費用名稱後面額外幾行
#     備註如 "ETD 30 AUG 2026")，這些行结尾不是「數字.兩位小數」，用同一個
#     正規表示式掃描時會自然被跳過，不需要額外的排除邏輯。
#   - VAT 只有整張帳單一個總額 (不是逐筆列出)，跟 KUEHNE_NAGEL/
#     TRANS_DAYA_PRIMA 一樣，獨立成一筆 description=None/amount=None/
#     vat=稅額 的合成列，附加在費用明細最後面。
#   - 開船日 (onboard_date/ETD) 有兩個可能的來源，依序嘗試：
#       1. 費用明細備註裡的 "ETD 30 AUG 2026" (英文月份縮寫)，如果有的話
#          這個才是正確答案要的值 (比帳單最上方 "We debit your account
#          for: ... - ETD : 09/09/2026" 那個日期更準)。
#       2. 沒有備註的帳單 (例如雙貨幣排版那種，費用明細裡沒有額外備註)，
#          改抓最上方那一行的 "ETD : 10/03/2026" (美式 MM/DD/YYYY)。
#   - Order No./Arrive Date/MBL NO./Port of discharge/Volume/Vessel/
#     Container no./Shipper 這張帳單都沒有對應資訊，留空給
#     expand_to_rows() 補 N/A。Port of Loading 兩個樣本都是 "Jakarta"
#     (帳單本身沒有印出「啟運港」這個標籤，固定用這家供應商所在地)。

def detect_apl(text: str) -> bool:
    upper = text.upper()
    # 越南 APL (VN11，越南文電子發票) 另有規則 APL_VN
    if "APL LOGISTICS VIỆT NAM" in upper or "HÓA ĐƠN GIÁ TRỊ GIA TĂNG" in upper or _is_dhl_vnpt(text):
        return False
    # DSV 越南帳單的出貨方可能是 "APL Logistics Vietnam Company Limited"
    # (2026-10-28 DSV AIR & SEA_JUL.2026_BY SHIPMENT.pdf 第 169 頁)，不是 APL 開的帳單
    if "DSV AIR & SEA" in upper:
        return False
    return "APL LOGISTICS" in upper


def apl_invoice_page(page: str) -> bool:
    """APL 帳單頁 = 有 "BILLED TO" 的頁，或退款單 (CREDIT NOTE 標題)。同一份 PDF 常夾帶
    Faktur Pajak、寶成的領料單 (Items release form) 等附件 (使用者 2026-10 樣本 2025-1217-0135)。"""
    upper = page.upper()
    if upper.lstrip().startswith("FAKTUR PAJAK"):
        return False
    return "BILLED TO" in upper or bool(_APL_CREDIT_NOTE_TITLE.search(page))


# 退款單 (CREDIT NOTE)：標題單獨一行；沒有 "BILLED TO"、沒有費用明細表格 (使用者 2026-11-01 APL CREDIT NOTE 樣本)
_APL_CREDIT_NOTE_TITLE = re.compile(r"(?mi)^\s*CREDIT\s+NOTE\s*$")


def parse_apl_credit_note(text: str) -> Dict:
    """APL 退款單：一張退款單 = 一列 (有預扣稅扣除項時兩列)，金額照抄 PDF 正數。
    負數由 local_quality._mark_credit_note() 在寫 Excel 前統一處理。
    Description 照抄明細第一行 (例如 "Revise inv# <原發票號碼>"、"VOID FCR# ...")；
    Order No. 填退款單號碼 CN.xxx。
    同一供應商兩種版面 (2026-11 使用者樣本 POU CHEN)：
      (a) GLOSTAR：金額有小數 ("25,579,263.00")，沒有預扣稅。
      (b) POU CHEN：金額沒有小數 ("20,434,544")，多一筆
          "WHT 23, 2% Deducted (368,190)" 預扣稅扣除項 (另外獨立成一列，
          vat 填扣除金額；跟 PUTRA_SEJAHTERA_SENTOSA 的 PPH 扣除項同一種
          表示法，2026-11-14 使用者確認)。"""
    header: Dict[str, Optional[str]] = {}
    header["supplier"] = "PT. APL LOGISTICS"
    # "April 24th, 2025" / "Oct 7th, 2026" -> 2025-04-24 (寫入時轉成日期)
    dm = re.search(r"\b([A-Za-z]{3})[A-Za-z]*\s+(\d{1,2})(?:st|nd|rd|th)?,\s*(\d{4})", text)
    header["invoice_date"] = (_format_date_en_from_month_name(dm.group(2), dm.group(1), dm.group(3))
                              if dm else None)
    # 原發票號碼：Reference 的 "DI No. 2025-0305-0018"
    header["invoice_no"] = _search(r"DI No\.\s*(\d{4}-\d{4}-\d{4})", text)
    # 消費者公司名稱：日期那一行後面緊接著的 "PT. XXX" (可能同一行後面還有
    # "Credit Note Number :" 標籤，要去掉)。不寫死公司名稱，才能套用到不同客戶。
    cm = re.search(r"\b\d{4}\s*\n\s*(PT\.[^\n]*)", text)
    header["consignee"] = (
        re.split(r"\s+Credit Note Number\s*:?", cm.group(1))[0].strip() if cm else None
    )
    header["order_no"] = _search(r"(CN\.[\w/.\-]+)", text)
    header["port_of_loading"] = "Jakarta"
    for key in ("arrive_date", "onboard_date", "bl_no", "mbl_no", "port_of_discharge",
                "volume", "vessel", "container_no", "shipper"):
        header[key] = None

    # 明細第一行：描述 + 金額 (金額可能有小數也可能沒有)，在 "(in IDR)" 表頭
    # 之後、"E & O.E. TOTAL" 總計之前。
    item_m = re.search(
        r"\(in IDR\)\s*\n(.+?)\s+([\d,]+(?:\.\d{2})?)\s*\n", text,
    )
    items = [{
        "description": item_m.group(1).strip() if item_m else None,
        "amount": _apl_clean_amount(item_m.group(2)) if item_m else None,
    }]
    # 預扣稅扣除項 (只有 POU CHEN 這種版面才有)：另外獨立成一列，
    # amount=None、vat 填扣除金額 (正數，跟其他列一樣交給 _mark_credit_note() 統一轉負數)。
    wht_m = re.search(r"\b(WHT[^\n(]*Deducted)\s*\(([\d,]+)\)", text)
    if wht_m:
        items.append({
            "description": wht_m.group(1).strip(),
            "amount": None,
            "vat": _apl_clean_amount(wht_m.group(2)),
        })
    return {"header": header, "items": items}


# 名稱可能有 "%" (例如 "OVERNIGHT 100%")
_APL_ITEM_PATTERN = re.compile(
    # 名稱也可能有撇號 ("THC - 96'"，2026-10-28 抽樣 INV. 2025-0221-0084)
    r"^(?P<desc>[A-Z][A-Z0-9 /\-\.%']*?)\s+(?:[\d,]+\.\d{2}\s+)?(?P<amount>[\d,]+\.\d{2})\s*$",
    re.MULTILINE,
)


def _apl_clean_amount(text: Optional[str]):
    """英式數字 '700,000.00' -> 700000；有小數時保留 ('180,995.52' ->
    180995.52)：雙貨幣排版的 IDR 金額常有小數，逐筆四捨五入會讓加總跟
    Subtotal 差幾元 (例如 2025 年 FCR 131065 那張差 2 元)。"""
    if not text:
        return None
    text = text.strip().replace(",", "")
    try:
        value = round(float(text), 2)
    except ValueError:
        return None
    return int(value) if value.is_integer() else value


# 表頭後面 / Subtotal 前面的描述行：全大寫、沒有小寫字母，排除銀行資料與附註
_APL_DESC_LINE = re.compile(r"^[A-Z][A-Z0-9 ,/\-\.%'&()]*$")
_APL_NOT_DESC = re.compile(r"BANKERS|^PT\. APL|CITIBANK|QUARTER|^JL\.|^NO\.|RUPIAHS|NOTICE|^DESCRIPTION|^AMOUNT")
_APL_HEADER_LINE = re.compile(r"^\s*(?:Amount \(IDR\)|Description|DDeess\w*)")
_APL_AMOUNT_LINE = re.compile(r"^\s*([\d,]+\.\d{2})\s*$")


def _apl_body_items(text: str) -> List[Dict]:
    """費用明細 (不含 VAT)。同一家供應商有三種版面 (2026-10 抽樣 APL 低等級)：
      (a) "Description Amount (IDR)" 同一行、金額同一行 (原本的規則)
      (b) 表頭兩行 ("Amount (IDR)" 在前、"Description" 在後)、金額同一行
      (c) 描述與金額分開印 (金額行印在 Subtotal 前的別處)，依序一一對應
    """
    lines = text.split("\n")
    sub_i = next((i for i, l in enumerate(lines) if l.strip().startswith("Subtotal")), None)
    heads = [i for i in range(sub_i or 0) if _APL_HEADER_LINE.match(lines[i])] if sub_i else []
    if not heads:
        return []
    # (a)
    items = []
    m = re.search(r"(?:Description|DDeessccrriippttiioonn)\s+Amount.*?\n(.*?)\nSubtotal", text, re.DOTALL)
    if m:
        for im in _APL_ITEM_PATTERN.finditer(m.group(1)):
            items.append({"description": im.group("desc").strip(),
                          "amount": _apl_clean_amount(im.group("amount"))})
    if items:
        return items
    # (b) 表頭之後、Subtotal 之前，一行一筆
    for im in _APL_ITEM_PATTERN.finditer("\n".join(lines[heads[0]:sub_i])):
        items.append({"description": im.group("desc").strip(),
                      "amount": _apl_clean_amount(im.group("amount"))})
    if items:
        return items
    # (c) 描述行數 = 金額行數 才對應；對不上就不猜，留空讓查驗報錯
    descs = [l.strip() for l in lines[heads[0]:sub_i]
             if _APL_DESC_LINE.match(l.strip()) and not _APL_NOT_DESC.search(l.strip())]
    amounts = [_apl_clean_amount(am.group(1)) for am in
               (_APL_AMOUNT_LINE.match(l) for l in lines[:sub_i]) if am]
    if descs and len(descs) == len(amounts):
        return [{"description": d, "amount": a} for d, a in zip(descs, amounts)]
    return []


def _apl_extract_items(text: str) -> List[Dict]:
    # 千分位逗號前多打空白 ("7,061 ,230.00"，原帳單文字層的錯字)，先併回去
    text = re.sub(r"(\d)\s+,(\d)", r"\1,\2", text)
    items = _apl_body_items(text)
    vat = _apl_clean_amount(_search(r"VAT\s*:\s*([\d,]+\.\d{2})", text))
    if vat is not None:
        # ⚠️ 2026-10 修正 (使用者提供新版正確答案明確要求)：VAT 那一列的
        # Description 不分單筆/多筆費用明細，一律固定填 "VAT"(照抄 PDF 上
        # "VAT : 77,000.00" 這個標籤，PDF 沒有印百分比，跟 TRANS_DAYA_PRIMA
        # 的 "VAT (11%)" 不同，不要套錯格式)。舊版「只有一筆費用時沿用該筆
        # description、多筆時留空」的規則已經不符合新正確答案，廢棄。
        items.append({"description": "VAT", "amount": None, "vat": vat})
    return items


def _apl_extract_total(text: str) -> Optional[int]:
    return _apl_clean_amount(_search(r"Subtotal\s*:\s*([\d,]+\.\d{2})", text))


def _apl_extract_grand_total(text: str) -> Optional[int]:
    return _apl_clean_amount(_search(r"Total Amount\s*:\s*([\d,]+\.\d{2})", text))


def parse_apl(text: str) -> Dict:
    if _APL_CREDIT_NOTE_TITLE.search(text) and "BILLED TO" not in text.upper():
        return parse_apl_credit_note(text)
    header: Dict[str, Optional[str]] = {}

    # 掃描檔 OCR 會把 logo 讀成同一行 ("APL PT. APL LOGISTICS")，不限行首
    header["supplier"] = _search(r"(PT\.\s*APL\s*LOGISTICS)", text)

    # 掃描檔 OCR 會在 "BILLED TO:" 後面多讀出雜訊 ("BILLED TO: “et :")
    m = re.search(r"BILLED TO\s*:[^\n]*\n\s*(.+?)\s+NO\.\s*(\S+)", text)
    header["consignee"] = m.group(1).strip() if m else None
    header["invoice_no"] = m.group(2).strip() if m else None
    # 版面變形：公司名稱後面沒有 "NO."，或號碼與 "NO." 分開、號碼中間夾空白 ("2026-091 6-0231")
    if header["consignee"] is None:
        m2 = re.search(r"BILLED TO\s*:[^\n]*\n\s*([^\n]+)", text)
        if m2:
            header["consignee"] = re.split(r"\s+NO\.", m2.group(1))[0].strip()
    if header["invoice_no"] is None:
        m3 = re.search(r"\bNO\.\s*(\d[\d\- ]*\d)", text)
        if m3:
            header["invoice_no"] = re.sub(r"\s", "", m3.group(1))

    _apl_inv_m = re.search(r"Jakarta,\s*([A-Za-z]+)\s+(\d{1,2}),\s*(\d{4})", text)
    header["invoice_date"] = (
        _format_date_en_from_month_name(
            _apl_inv_m.group(2), _apl_inv_m.group(1)[:3], _apl_inv_m.group(3)
        )
        if _apl_inv_m else None
    )
    # 簽名處的 "Jakarta, October 28, 2025" 有時只在影像裡，文字層抓不到：
    # 發票號碼 "2025-1028-0019" 的前半段就是 年-月日 (使用者 2026-11-01 規定)
    if header["invoice_date"] is None and header["invoice_no"]:
        _apl_no_m = re.match(r"(\d{4})-(\d{2})(\d{2})-", header["invoice_no"])
        if _apl_no_m:
            header["invoice_date"] = _format_date_en(
                _apl_no_m.group(3), _apl_no_m.group(2), _apl_no_m.group(1))

    # 開船日：先試費用明細備註裡的 "ETD 30 AUG 2026"，沒有才退回最上方
    # "We debit your account for: ... - ETD : 10/03/2026" (美式 MM/DD/YYYY)。
    _apl_etd_note_m = re.search(r"\bETD\s+(\d{1,2})\s+([A-Za-z]{3})\s+(\d{4})", text)
    if _apl_etd_note_m:
        header["onboard_date"] = _format_date_en_from_month_name(
            _apl_etd_note_m.group(1), _apl_etd_note_m.group(2), _apl_etd_note_m.group(3)
        )
    else:
        _apl_etd_hdr_m = re.search(r"\bETD\s*:\s*(\d{1,2})/(\d{1,2})/(\d{4})", text)
        header["onboard_date"] = (
            _format_date_en(_apl_etd_hdr_m.group(2), _apl_etd_hdr_m.group(1),
                             _apl_etd_hdr_m.group(3))
            if _apl_etd_hdr_m else None
        )

    header["bl_no"] = _search(r"\b(?:LI\s*No|FCR\s*No)\s*:\s*(\S+)", text)
    # 帳單上沒有印出「啟運港」這個標籤，但兩個樣本都是從 Jakarta 出貨，
    # 固定填 "Jakarta" (這家供應商公司本身就在 Jakarta)。
    header["port_of_loading"] = "Jakarta"

    # 這張帳單沒有單號/到貨日/主提單/目的港/材積/船名/貨櫃/出貨方資訊，
    # 留空給 expand_to_rows() 補 N/A。
    header["order_no"] = None
    header["arrive_date"] = None
    header["mbl_no"] = None
    header["port_of_discharge"] = None
    header["volume"] = None
    header["vessel"] = None
    header["container_no"] = None
    header["shipper"] = None

    items = _apl_extract_items(text)
    if not items:
        items = [{"description": None, "amount": None, "vat": None}]

    return {"header": header, "items": items}


register_supplier(
    "APL", "PT. APL LOGISTICS", detect_apl, parse_apl,
    extract_total=_apl_extract_total, extract_grand_total=_apl_extract_grand_total,
    invoice_page=apl_invoice_page,
)


# ===========================================================================
# 供應商：PT. GALUH INTI BAHARI (單頁、單張發票，稅額逐筆列在費用明細裡)
# ===========================================================================
#
# 版面特徵：
#   - "TO PT. HARDASES ABADI INDONESIA No. Invoice : 2601312-KWTGIB" ->
#     收件公司跟發票號碼同一行，中間用 "No. Invoice :" 分隔。
#   - "Wonopringgo Tgl. Invoice : 07 Agt 2026" -> 發票日期用印尼文月份縮寫
#     (Agt=Agustus、Sep=September...)，跟 DWIHARTA 的印尼文全名不同，所以
#     用這家供應商自己的縮寫對照表 _GALUH_MONTH_ABBR，不沿用 INDO_MONTHS。
#   - 費用明細表格 "No. KETERANGAN JUMLAH" 之後是逐行費用，格式
#     "<序號> <費用名稱> <金額>" (金額千分位用句點，例如 "9.400.000")；
#     這家供應商跟其他供應商不同的地方是：PPN/PPh 稅額**不是整張帳單只有
#     一個總額的獨立列**，而是逐筆直接列在費用明細裡 (沒有前面的序號)，
#     例如 "PPN 11% 16.500"、"PPh 2% -191.000" (PPh 是從金額裡「扣除」，
#     所以是負數)。這兩種稅額行各自獨立成一筆 description=稅額名稱/
#     amount=None/vat=稅額 的列，不套用其他供應商「VAT 只有一個總額」的
#     合成列慣例 (那種慣例的 description 規則不適用，這裡本來就有自己的
#     description)。
#   - 有些費用名稱後面會黏著一段日期備註 (例如 "Trucking 27 Juli 2026"、
#     "TRUCKING PER TGL 31 AGUSTUS - 05 SEPTEMBER 2026")，正確答案只要
#     名稱本身 ("Trucking"/"TRUCKING")，日期備註要用
#     _galuh_strip_date_suffix() 去掉。
#   - 帳單本身沒有另外印出「未稅總額」，費用明細加總 (不含稅額列) 直接
#     加上 PPN/PPh 稅額就等於帳單最下面的 "Total" (已經是含稅後的總額)，
#     所以只註冊 extract_grand_total，不註冊 extract_total (沒有獨立的未稅
#     小計可以比對)。
#   - 收件公司 (consignee) 通常從最上面 "TO <公司名> No. Invoice :" 抓；
#     但遇到像 ASICS 這張帳單時，帳單本身用簡稱 "PT. POUCHEN ( ASICS )"，
#     實際報表第二頁 (same PDF 的「REKAPITULASI TAGIHAN...」明細頁) 開頭
#     印出的才是正確答案要的正式公司全名 "PT. POU CHEN INDONESIA\nNo
#     :2601512-KWTGIB"，所以優先找「行首是 PT. 開頭、後面接 No : <發票號>
#     的那一行」，有找到就用那個覆寫，沒有 (單頁帳單通常沒有這一行) 才退
#     回用最上面 "TO ..." 那一行。第二頁掃描品質差時，OCR 常在公司名稱後面
#     多讀出一段雜訊符號 (例如 "PT. POU CHEN INDONESIA =) >"，2026-11-22
#     樣本 0500152)，兩種來源都會先用 _galuh_clean_consignee() 截掉這段。
#   - 這張帳單沒有訂單編號/到貨日/開船日/提單號/主提單號/啟運港/目的港/
#     材積/船名/貨櫃號/出貨方資訊，留空給 expand_to_rows() 補 N/A。

def detect_galuh(text: str) -> bool:
    return "GALUH INTI BAHARI" in text.upper()


_GALUH_MONTH_ABBR = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "mei": 5, "jun": 6,
    "jul": 7, "agt": 8, "sep": 9, "okt": 10, "nov": 11, "des": 12,
}


def _galuh_parse_date(day, month_abbr: Optional[str], year) -> Optional[str]:
    if not month_abbr:
        return None
    month = _GALUH_MONTH_ABBR.get(str(month_abbr).strip().lower()[:3])
    if not month:
        return None
    return _format_date_en(day, month, year)


def _galuh_clean_amount(text: Optional[str]) -> Optional[int]:
    """印尼式數字 '9.400.000' (句點千分位) -> 9400000；PPh 常見是負數
    '-191.000' -> -191000，int() 本身就支援前面的負號，不用特別處理。
    """
    if not text:
        return None
    text = text.strip().replace(".", "").replace(",", "")
    try:
        return int(text)
    except ValueError:
        return None


_GALUH_BLOCK_PATTERN = re.compile(
    r"No\.\s*KETERANGAN\s*JUMLAH\s*\n(.*?)\nTotal\s+[\d.,]+\s*$",
    re.DOTALL | re.MULTILINE,
)
# 掃描檔 OCR 會把千分位句點讀成逗號 ("-2.528,800")，金額接受兩種符號
# 稅額名稱大小寫不一定 ("PPN 11%"、"PPn 11%"、"PPh 2%")
_GALUH_TAX_LINE_PATTERN = re.compile(r"^(?P<desc>PP[NnHh]\s+\d+%)\s+(?P<amount>-?[\d.,]+)\s*$")
_GALUH_ITEM_LINE_PATTERN = re.compile(
    r"^\d+\s+(?P<desc>.+?)\s+(?P<amount>\d{1,3}(?:\.\d{3})*)\s*$"
)
# 掃描版：從 "Tgl. Invoice" 那行之後到 "Terbilang" (金額大寫) 為止。表頭
# "KETERANGAN JUMLAH" 有時 OCR 讀不到，Total 那行常是亂碼，都不當邊界
_GALUH_SCAN_BLOCK_PATTERN = re.compile(
    r"Tgl\.\s*Invoice[^\n]*\n(.*?)\n[^\n]*Terbilang", re.DOTALL | re.IGNORECASE)
_GALUH_SCAN_ITEM_LINE_PATTERN = re.compile(
    r"^(?P<desc>[A-Za-z].+?)\s+(?P<amount>\d{1,3}(?:\.\d{3})+)\s*$")
_GALUH_MONTH_NAMES = (
    "Januari|Februari|Maret|April|Mei|Juni|Juli|Agustus|September|"
    "Oktober|November|Desember"
)


def _galuh_strip_date_suffix(desc: Optional[str]) -> Optional[str]:
    """去掉費用名稱後面黏著的日期備註，例如 'Trucking 27 Juli 2026' ->
    'Trucking'、'TRUCKING PER TGL 31 AGUSTUS - 05 SEPTEMBER 2026' ->
    'TRUCKING'。沒有日期備註的名稱 (例如 'Fiat Dokumen'、'TOTAL BIAYA
    EKSTERNAL NON PPH 2%') 原樣保留。
    """
    if not desc:
        return desc
    desc = re.sub(r"\s+(?:PER\s+)?TGL\b.*$", "", desc, flags=re.IGNORECASE)
    desc = re.sub(
        # 也去掉日期區間 ("Trucking 06 - 14 April 2026")
        rf"\s+\d{{1,2}}(?:\s*-\s*\d{{1,2}})?\s+(?:{_GALUH_MONTH_NAMES})\s+\d{{4}}.*$",
        "", desc, flags=re.IGNORECASE,
    )
    return desc.strip()


def _galuh_clean_consignee(name: Optional[str]) -> Optional[str]:
    """掃描檔 OCR 常在公司名稱後面黏一段雜訊符號 (例如 "PT. POU CHEN
    INDONESIA =) >"，來自頁面上的印章/圖示被 OCR 誤判成文字)，只留公司名稱
    合法會出現的字元 (英數字、空白、句點、括號、& / -)，從第一個不合法字元
    處截斷 (2026-11-22 樣本 0500152)。
    """
    if not name:
        return name
    m = re.match(r"[A-Za-z0-9()./&\-\s]*", name)
    cleaned = m.group(0).strip() if m else name
    return cleaned or name


def _galuh_rejoin_split_tax_lines(block: str) -> str:
    """費用項目筆數變多時，PDF 版面「KETERANGAN」跟「JUMLAH」兩欄的垂直
    對齊會跟著跑掉，導致 PPN/PPh 那一列的金額被 pdfplumber 拆到跟名稱不同
    的一行，例如 (3 筆費用項目的帳單)：
        PPN 11% 33.000
        -194.000
        PPh 2%
    "PPh 2%" 自己落單一行、金額 "-194.000" 反而黏在上一行。這裡用正規表
    示式把「金額自己一行 + 緊接著下一行是稅額名稱」重新接回同一行，變成
    跟原本版面一致的 "PPh 2% -194.000"，這樣不管這張帳單有幾筆費用明細
    (進而讓 PPN/PPh 那一列被往下擠或對齊跑掉)，後面逐行解析都不用再為
    「金額跟名稱被拆開」的情況另外特判。
    """
    return re.sub(
        r"^(-?[\d.]+)\s*\n\s*(PP[NnHh]\s+\d+%)\s*$",
        r"\2 \1",
        block,
        flags=re.MULTILINE,
    )


def _galuh_extract_items(text: str) -> List[Dict]:
    block_m = _GALUH_BLOCK_PATTERN.search(text)
    item_pattern = _GALUH_ITEM_LINE_PATTERN
    if not block_m:
        # 掃描檔 (使用者 2026-10 樣本 0500084/KWTGIB/2025)
        block_m = _GALUH_SCAN_BLOCK_PATTERN.search(text)
        item_pattern = _GALUH_SCAN_ITEM_LINE_PATTERN
    if not block_m:
        return []
    block = _galuh_rejoin_split_tax_lines(block_m.group(1))
    items: List[Dict] = []
    for line in block.splitlines():
        line = line.strip()
        if not line:
            continue
        if item_pattern is _GALUH_SCAN_ITEM_LINE_PATTERN:
            # 掃描版 OCR 會帶出表格線與序號 ("1 |TRUCKING ..."、"| PPh 2% ..."、
            # "1. |TRUCKING ..."：序號後面偶爾多一個句點，2026-11-23 樣本 0500150)
            line = re.sub(r"^(?:\d+[.\s]*)?\|+\s*", "", line)
            # 序號後面沒有表格線 ("1 TRUCKING PER TGL …"，2026-10-28 抽樣 0500085)
            line = re.sub(r"^\d{1,2}\s+(?=[A-Za-z])", "", line)
            # 行尾表格線 OCR 也會讀成 "}" / "]" ("… 14.130.000 }"，2026-10-30 0500003)
            line = re.sub(r"\s*[|}\]]+\s*$", "", line)
        tax_m = _GALUH_TAX_LINE_PATTERN.match(line)
        if tax_m:
            items.append({
                "description": tax_m.group("desc").strip(),
                "amount": None,
                "vat": _galuh_clean_amount(tax_m.group("amount")),
            })
            continue
        item_m = item_pattern.match(line)
        # 掃描版的範圍到 Terbilang 為止，會包含 "Total 184.730.049" 那行
        if item_m and re.fullmatch(r"total", item_m.group("desc").strip(), re.IGNORECASE):
            continue
        if item_m:
            items.append({
                "description": _galuh_strip_date_suffix(item_m.group("desc").strip()),
                "amount": _galuh_clean_amount(item_m.group("amount")),
                "vat": None,
            })
    if not items and item_pattern is _GALUH_SCAN_ITEM_LINE_PATTERN:
        items = _galuh_extract_items_positional(block)
    return items


def _galuh_extract_items_positional(block: str) -> List[Dict]:
    """OCR 掃描品質差時，偶爾把整欄金額先讀在一起、後面才接著讀出所有名稱
    (跟一般「名稱/金額同一行」的版面完全脫鉤，2026-11-23 樣本 0500150 的
    contrast 重新 OCR 結果)。這裡退回成「依出現順序」逐一配對：第 1 個金額
    配第 1 個名稱，以此類推 (只取第一個金額所在行之後的名稱，排除前面的
    地址等雜訊；金額、名稱數量對不上就放棄，不亂猜)。
    """
    lines = [l.strip() for l in block.splitlines()]
    amount_idxs = [i for i, l in enumerate(lines)
                   if re.fullmatch(r"-?\d{1,3}(?:[.,]\d{3})+", l)]
    if not amount_idxs:
        return []
    start = amount_idxs[0]
    amounts = [lines[i] for i in amount_idxs if i >= start]
    labels = [l for i, l in enumerate(lines)
              if i >= start and l and i not in amount_idxs
              and not re.fullmatch(r"total", l, re.IGNORECASE)]
    if not amounts or len(amounts) != len(labels):
        return []
    items: List[Dict] = []
    for label, amount in zip(labels, amounts):
        tax_m = re.match(r"^(PP[NnHh]\s+\d+%)", label)
        amt = _galuh_clean_amount(amount)
        if tax_m:
            items.append({"description": tax_m.group(1).strip(), "amount": None, "vat": amt})
        else:
            items.append({"description": _galuh_strip_date_suffix(label), "amount": amt, "vat": None})
    return items


def _galuh_extract_grand_total(text: str) -> Optional[int]:
    total = _galuh_clean_amount(_search(r"^Total\s+([\d.,]+)\s*$", text))
    if total is None:
        # 掃描檔 OCR 常漏掉 Total 那行，用金額大寫 "Terbilang: ... rupiah" 換算
        # 冒號後面的雜訊符號 OCR 有時讀成 "|"、有時讀成 "["（2026-11-13
        # 樣本 0500153、0500002：ocr_psm=6 重新辨識那一頁後變成 "["，原本
        # 只接受 "|" 會比對失敗，改成不限定符號，只要不是英文字母都跳過）
        words = _search(r"Terbilang\s*:\s*[^A-Za-z]*([A-Za-z ]+?)\s+rupiah", text)
        total = _indo_words_to_int(words) if words else None
    return total


def parse_galuh(text: str) -> Dict:
    header: Dict[str, Optional[str]] = {}

    # 統一輸出正式名稱：掃描檔 OCR 常少空格、前面黏 logo 文字
    # ("PT. GALUH INTIBAHARI"、"“GALUH PT. GALUH INTI BAHARI")
    header["supplier"] = ("PT. GALUH INTI BAHARI"
                          if re.search(r"PT[.,]\s*GALUH\s*INTI\s*BAHARI", text) else None)
    # 掃描檔 OCR 常把標點讀錯 ("No, Invoice ; 0500084/KWTGIB/2025")
    header["invoice_no"] = _search(r"No[.,]\s*Invoice\s*[:;]\s*(\S+)", text)

    # 掃描檔 OCR 常把日、月黏在一起 ("Tgl. Invoice ; 03Jan 2025")
    _galuh_date_m = re.search(r"Tgl\.\s*Invoice\s*[:;]\s*(\d{1,2})\s*([A-Za-z]+)\s+(\d{4})", text)
    header["invoice_date"] = (
        _galuh_parse_date(*_galuh_date_m.groups()) if _galuh_date_m else None
    )
    if not header["invoice_date"]:
        # 掃描檔 OCR 有時把日期放到標籤上一行 ("… RW 000 - 03 Feb 2025" /
        # "… Tgl. Invoice :")：在 No. Invoice 到 Tgl. Invoice 之間找
        sec = re.search(r"No[.,]\s*Invoice(.*?)Tgl\.\s*Invoice", text, re.DOTALL)
        for d in re.finditer(r"\b(\d{1,2})\s*([A-Za-z]{3,})\s+(\d{4})\b", sec.group(1) if sec else ""):
            header["invoice_date"] = _galuh_parse_date(*d.groups())
            if header["invoice_date"]:
                break

    # consignee：優先找報表明細頁開頭「PT. 開頭、後面接 No : <發票號>」那
    # 一行 (比最上面的 "TO ..." 簡稱更正式/更準確)，找不到才退回 "TO ..."。
    _galuh_rekap_m = re.search(r"^(PT\..+?)\s+No\s*:\s*\S+\s*$", text, re.MULTILINE)
    if _galuh_rekap_m:
        header["consignee"] = _galuh_clean_consignee(_galuh_rekap_m.group(1).strip())
    else:
        header["consignee"] = _galuh_clean_consignee(
            # 掃描檔 OCR 會讀成 "TO :" 自己一行、公司名稱在下一行 (2026-10-30 0500086)
            _search(r"\bTO\s*:?\s+(.+?)\s+No[.,]\s*Invoice", text)
            # 掃描檔 OCR 把 "No. Invoice" 排到 "TO …" 上一行，"TO …" 自己一行
            or _search(r"(?m)^\s*TO\s+(PT\b.+?)\s*$", text))

    # 這張帳單沒有訂單編號/到貨日/開船日/提單號/主提單號/啟運港/目的港/
    # 材積/船名/貨櫃號/出貨方資訊，留空給 expand_to_rows() 補 N/A。
    header["order_no"] = None
    header["arrive_date"] = None
    header["onboard_date"] = None
    header["bl_no"] = None
    header["mbl_no"] = None
    header["port_of_loading"] = None
    header["port_of_discharge"] = None
    header["volume"] = None
    header["vessel"] = None
    header["container_no"] = None
    header["shipper"] = None

    items = _galuh_extract_items(text)
    if items and not any(re.match(r"PP[NnHh]", it.get("description") or "") for it in items):
        # 掃描檔 OCR 把名稱欄與金額欄分開讀："PPh 2%" 單獨一行、"-4.618.400" 單獨一行
        # (2026-10-28 抽樣 "Nike - Per 20 januari - 01 Februari 25 - 0500150")
        label = _search(r"^\s*(PP[Hh]\s+\d+%)\s*$", text)
        neg = _search(r"^\s*(-\d{1,3}(?:[.,]\d{3})+)\s*$", text)
        if label and neg:
            items.append({"description": label, "amount": None, "vat": _galuh_clean_amount(neg)})
    if not items:
        items = [{"description": None, "amount": None, "vat": None}]

    return {"header": header, "items": items}


register_supplier(
    "GALUH", "PT. GALUH INTI BAHARI", detect_galuh, parse_galuh,
    extract_grand_total=_galuh_extract_grand_total,
    # 掃描帳單的金額欄跟名稱分得很開，預設 OCR 模式會漏掉整欄金額
    ocr_psm=6,
)


# ===========================================================================
# 供應商：PT. TRANS ECOMET GLOBAL (⚠️ multi_page：一份 PDF 塞好幾張各自
# 獨立的發票，一頁一張，跟 HYPER MEGA/PANCARAN 同一種型態)
# ===========================================================================
#
# 版面特徵：
#   - 每一頁最上面都會出現收款帳戶那一行「...rekening: PT. TRANS ECOMET
#     GLOBAL...」，這是最穩定、不會跟其他供應商混淆的關鍵字。
#   - 這份 PDF 的「冒號」在不同頁會印在不一樣的位置：有的頁面冒號是獨立字元
#     (正常的 "Shipper : ADIDAS")，有的頁面冒號卻黏在數字/字母中間
#     (例如 "HB/L No SNC20:260296"、"Negara Asal THAILAND:")，這單純是
#     PDF 排版的渲染問題，冒號本身從來不是用來切欄位的分隔符號、也不是
#     值的一部分。解法：parse 一開始就把整頁文字裡所有的 ":" 直接拿掉
#     (`t = text.replace(":", "")`)，之後全部規則只認「標籤後面接的內容」，
#     不依賴冒號，兩種渲染方式都會變成同一種乾淨的文字可以共用同一套
#     regex (例如 "SNC20:260296" 拿掉冒號後就是正確答案要的 "SNC20260296"，
#     "GAR:UDA" 拿掉冒號後就是 "GARUDA")。
#   - Shipper 公司名稱偶爾會換行(例如 "CONG TY TNHH KHOA HOC CONG NGHE HUA"
#     跨到下一行才接 "CHANG VINA" 才結束)，換行的那一段剛好夾在地址第一行
#     "JL. RAYA SERANG KM.71 DESA" 跟地址第二行 "TAMBAK, KIBIN, SERANG,"
#     中間，用一個「可選的中間擷取群組」處理即可，見 _ecomet_extract_shipper()。
#   - Container no. 可能是「單一個 - (沒有貨櫃)」或「好幾個貨櫃號跨好幾行」
#     (換行方式跟 HYPER MEGA 的 Shipper 欄位類似)，一路抓到下一個已知標籤
#     "ETD" 那一行為止，見 _ecomet_extract_container()。
#   - Vessel 欄位：空運帳單用 "Flight" 欄位值；海運帳單用 "Voyage" 欄位值，
#     Voyage 沒有資料時印成 "- -"，正確答案裡簡化成單一個 "-"。
#   - Volume (材積) 欄位：正確答案一律是「Nett Weight 的第一個數字 + " KG"」，
#     不管 PDF 上是不是已經印了 "KG" 單位、也不管後面還有幾個重複的重量值
#     (多貨櫃的帳單 Nett Weight 會印成 "0 / 0 / 0" 這種多值，答案只取第一個)。
#   - Port of discharge (目的港) 這份帳單從頭到尾都沒有印出來 (因為收件方
#     固定是印尼的 PT. NIKOMAS GEMILANG)，正確答案固定是 "INDONESIA"，
#     這裡直接用常數帶入，不用去 PDF 找一個不存在的欄位。
#   - 費用明細有兩段獨立編號 (都是從 1 開始)：「No Biaya Jumlah」那一段是
#     一般費用 (含 PPN，PPN 那一列要進 vat 欄位、不是 amount，跟 GALUH的
#     PPN/PPh 列處理方式一樣)，「No Reimbursement Keterangan Jumlah」那
#     一段是代墊費用，部分項目後面會多一個 "ket: ..." 備註 (例如
#     "Storage ket: RP 1.006.110 Rp 1,116,782.00")，真正要的金額是最後的
#     "Rp ..."，不是 "ket:" 後面那個印尼文備註數字，描述只取 "ket:" 前面
#     的文字。
#   - Order No./Invoice Date 這張帳單完全沒有對應欄位，正確答案固定是
#     "N/A"，留 None 讓 expand_to_rows() 自動補即可。

def detect_ecomet(text: str) -> bool:
    return "ECOMET" in text.upper()


def _ecomet_clean_amount(text: Optional[str]) -> Optional[int]:
    if not text:
        return None
    text = text.strip().replace(",", "")
    try:
        return int(float(text))
    except ValueError:
        return None


def _ecomet_parse_date(text: Optional[str]) -> Optional[str]:
    """'26-Apr-26' -> '26 Apr 2026' (2 位數年份一律視為 20XX)。"""
    if not text:
        return None
    m = re.match(r"(\d{1,2})-([A-Za-z]+)-(\d{2,4})", text.strip())
    if not m:
        return None
    day, month_abbr, year = m.groups()
    month = _MONTH_NAME_TO_NUM.get(month_abbr.strip().upper()[:3])
    if not month:
        return None
    year_i = int(year)
    if year_i < 100:
        year_i += 2000
    return _format_date_en(day, month, year_i)


def _ecomet_clean_dash(value: Optional[str]) -> Optional[str]:
    """Voyage 沒有資料時印成 '- -' 這種多個破折號，正確答案簡化成單一個
    '-'；其他正常值原樣回傳 (只去頭尾空白)。
    """
    if value is None:
        return None
    value = value.strip()
    if re.fullmatch(r"[-\s]+", value):
        return "-"
    return value


def _ecomet_extract_shipper(flat: str) -> Optional[str]:
    """Shipper 公司名稱可能跨行 (換行那一段夾在地址第一行跟第二行中間)，
    見本區塊開頭的版面說明。flat 是把整頁文字的換行都換成空白之後的版本。
    """
    m = re.search(
        r"Shipper\s+(.+?)\s+JL\.\s*RAYA\s*SERANG\s*KM\.?\s*71\s*DESA"
        r"\s*(.*?)\s*TAMBAK,?\s*KIBIN,?\s*SERANG,?\s*BANTEN\s*Consignee",
        flat,
    )
    if not m:
        return None
    main, overflow = m.group(1).strip(), m.group(2).strip()
    return (main + " " + overflow).strip() if overflow else main


def _ecomet_extract_container(t: str) -> Optional[str]:
    """Container no. 可能單行 (單一個 '-' 或單一個貨櫃號)，也可能好幾個
    貨櫃號跨好幾行，一路抓到下一個已知標籤 'ETD' 那一行為止。
    """
    m = re.search(r"Container\s+(.+?)\s+Qty", t)
    if not m:
        return None
    first = m.group(1)
    tail_m = re.search(r"Container\s+.+?\n((?:(?!ETD).+\n)*)ETD", t)
    extra = tail_m.group(1).replace("\n", " ") if tail_m else ""
    parts = [p.strip() for p in (first + " " + extra).split("/") if p.strip()]
    if not parts:
        return None
    if all(p == "-" for p in parts):
        return "-"
    return " / ".join(parts)


_ECOMET_ITEM_LINE = re.compile(
    r"^\d+\s+(?P<desc>.+?)(?:\s+ket\b.*?)?\s+Rp\s+(?P<amount>[\d,]+\.\d{2})$"
)
_ECOMET_PPN_LINE = re.compile(
    r"^(?P<desc>PPN\s+[\d.]+)\s+Rp\s+(?P<amount>[\d,]+\.\d{2})$"
)


def _ecomet_extract_items(t: str) -> List[Dict]:
    items: List[Dict] = []
    for raw_line in t.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        m_ppn = _ECOMET_PPN_LINE.match(line)
        if m_ppn:
            items.append({
                "description": m_ppn.group("desc").strip(),
                "amount": None,
                "vat": _ecomet_clean_amount(m_ppn.group("amount")),
            })
            continue
        m_item = _ECOMET_ITEM_LINE.match(line)
        if m_item:
            items.append({
                "description": m_item.group("desc").strip(),
                "amount": _ecomet_clean_amount(m_item.group("amount")),
                "vat": None,
            })
    return items


def parse_ecomet(text: str) -> Dict:
    """注意：這是 multi_page 供應商，text 是『一頁』的文字 (不是整份 PDF
    合併後的文字)，呼叫端 (_parse_multi_page_pdf()) 只會對通過
    detect_ecomet() 的頁面呼叫這個函式。

    一開始先把整頁文字裡的 ':' 全部拿掉，解決這份 PDF 冒號亂跑的排版問題
    (見本區塊開頭說明)，後面全部規則都在這個「乾淨版」文字 t 上操作。
    """
    t = text.replace(":", "")
    flat = re.sub(r"\s+", " ", t)

    header: Dict[str, Optional[str]] = {}

    header["invoice_no"] = _search(r"No\s+(\S+)\s+Kepada", flat)
    header["invoice_date"] = None

    header["consignee"] = _search(r"Kepada\s+(.+?)\s+Shipper", flat)
    header["supplier"] = _search(
        r"rekening\s+(PT\.\s*TRANS\s*ECOMET\s*GLOBAL)", flat
    )
    header["shipper"] = _ecomet_extract_shipper(flat)

    header["order_no"] = None

    m_eta = re.search(
        r"ETD\s*/\s*ETA\s+(\d{1,2}-[A-Za-z]+-\d{2,4})\s*/\s*(\d{1,2}-[A-Za-z]+-\d{2,4})",
        flat,
    )
    header["onboard_date"] = _ecomet_parse_date(m_eta.group(1)) if m_eta else None
    header["arrive_date"] = _ecomet_parse_date(m_eta.group(2)) if m_eta else None
    # 帳單整頁沒有發票日期：使用者規定用 ETD (開船日) 當發票日期
    header["invoice_date"] = header["onboard_date"]

    header["bl_no"] = _search(r"HB/L\s*No\s+(\S+)", flat)
    # 冒號後面多一個空白時，拿掉冒號會變成兩段 ("BSWCG: K260717" -> BSWCGK260717，
    # 使用者 2026-10-25 確認)
    m_split = re.search(r"HB/L\s*No\s+([A-Z0-9]+):\s+([A-Z0-9]*\d[A-Z0-9]*)\b", text)
    if m_split:
        header["bl_no"] = m_split.group(1) + m_split.group(2)
    header["mbl_no"] = _search(r"MB/L\s*No\s+(\S+)", flat)
    # 同 HB/L：冒號後面有空白時會切成兩段 ("MEDUW: A335548" -> MEDUWA335548，
    # 2026-10 中 folder 的 D26-02-0154 / D26-02-0197 確認)
    m_mbl_split = re.search(r"MB/L\s*No\s+([A-Z0-9]+):\s+([A-Z0-9]*\d[A-Z0-9]*)\b", text)
    if m_mbl_split:
        header["mbl_no"] = m_mbl_split.group(1) + m_mbl_split.group(2)
    # Negara Asal 跟 Tipe 分別在不同的物理行 (右欄位逐行往下錯開一列)，
    # 不能用 flat (整頁合併成一行) 去抓到 Tipe 當結尾，國家名稱本身都是
    # 單一個字 (THAILAND/CIKANDE/ITALIA/VIETNAM/JAPAN)，直接抓下一個空白
    # 前的單字即可。
    # 標籤也可能被值切開："Negara KOREA" / "Asal :"、"Nett 3412" / "Weight :"
    # (使用者 2026-10 樣本 C25-03-0200)
    header["port_of_loading"] = (_search(r"Negara\s*Asal\s+(\S+)", flat)
                                 or _search(r"Negara\s+(\S+)\s+Asal\b", flat))
    header["port_of_discharge"] = "INDONESIA"

    m_weight = (re.search(r"Nett\s*Weight\s+([\d.,]+)", flat)
                or re.search(r"Nett\s+([\d.,]+)\s+Weight\b", flat))
    # 材積統一寫法 (見 _fmt_volume，使用者 2026-10-27)：Tipe 有櫃數寫櫃量
    # ("FCL // 1X40'HC COLLECT" -> "1X40HC"、"LCL - 2X40' + 1X20'" -> "2X40, 1X20")；
    # 沒有就寫 CBM ("CBM 25.21"，空運是 "0 / 0" 視為沒有)；再沒有寫 Nett Weight KG
    tipe = _search(r"Tipe\s+([^\n]*)", text.replace(":", "")) or ""
    boxes = re.findall(r"(\d+)X(\d{2}'?(?:HC)?)", tipe)
    header["volume"] = _fmt_volume(
        containers=boxes,
        cbm=_search(r"\bCBM\s+([\d.,]+)", flat),
        kg=m_weight.group(1) if m_weight else None)

    flight = _search(r"Flight\s+(.+?)\s+Gross", flat)
    voyage = _search(r"Voyage\s+(.+?)\s+CBM", flat)
    header["vessel"] = flight if flight else _ecomet_clean_dash(voyage)

    header["container_no"] = _ecomet_extract_container(t)

    items = _ecomet_extract_items(t)
    if not items:
        items = [{"description": None, "amount": None, "vat": None}]

    return {"header": header, "items": items}


def _ecomet_extract_grand_total(text: str) -> Optional[int]:
    """金額稽核：費用 + 代墊 (Reimbursement) + PPN = Grand Total (使用者 2026-10-25
    要求)。沒有代墊表時帳單只印 "Total Rp …"。"""
    t = text.replace(":", "")
    m = (re.search(r"Grand\s*Total\s+Rp\.?\s*([\d,.]+)", t, re.IGNORECASE)
         or re.search(r"^\s*Total\s+Rp\.?\s*([\d,.]+)", t, re.MULTILINE | re.IGNORECASE))
    return _ecomet_clean_amount(m.group(1)) if m else None


# --- ECOMET Excel 對帳彙總表 REKAP EXPORT (使用者 2026-10-28：要當帳單擷取) ----
# 每張工作表一個品牌 (ASICS/NIKE/ADIDAS)，每列一個貨櫃，JOB NO 當發票號碼 (2026-11-01 答案檔)：
# TRUCKING 到 JUMLAH 之間的欄都是費用 (OT/ON、EARLY STACKING、LOLO / BANDARA…)，
# 下一列是各欄合計 (JUMLAH = 全部費用，用來勾稽)。沒有稅額與含稅合計。
# 表格下方留有舊範本 (2019 年資料、"TO : Bpk UUT")，只讀第一段。
# 客戶抬頭每張工作表不同，放在明細列上。
# 工作表 "xxx REVISE" 存在時，同名的 "xxx" 工作表不讀 (2026-10-28 抽樣
# "REKAP EXPORT NIKOMAS PERIODE 23 FEBRUARI - 28 FEBRUARI 2026"：ASICS REVISE / ASICS)。
# 2026-11-01 POUCHEN 11 月樣本：ASICS 與 ASICS (2) 都要讀，兩筆都保留 (答案檔照此)。
_ECOMET_SUPPLIER = "PT. TRANS ECOMET GLOBAL"


def _ecomet_rekap_items(rows: List[list]) -> Tuple[List[Dict], List[Tuple[str, float]], Dict[str, str]]:
    # 回傳 (費用明細, [(JOB NO, 該列 JUMLAH)], {JOB NO: 原帳單問題說明})。
    # 找不到表頭時回傳空值。
    # 客戶抬頭每個分頁各自不同 (ASICS 是 POU CHEN，NIKE/ADIDAS 是 NIKOMAS)，所以放在明細上。
    head = next((i for i, r in enumerate(rows[:20])
                 if {"TRUCKING", "JUMLAH", "CONTAINER"} <= {_vn_text(c).strip().upper() for c in r}), None)
    if head is None:
        return [], [], {}
    labels = [_vn_text(c).strip().upper() for c in rows[head]]
    start, end = labels.index("TRUCKING"), labels.index("JUMLAH")
    col = {k: labels.index(k) for k in ("CONTAINER", "NO POLISI", "JOB NO :") if k in labels}
    consignee = next((_vn_text(c).strip() for r in rows[1:head] for c in r
                      if _vn_text(c).strip().upper().startswith("PT.") and "ECOMET" not in _vn_text(c).upper()), None)

    def label(k):
        sub = _vn_text(_vn_cell(rows[head + 1], k)).strip() if head + 1 < len(rows) else ""
        return re.sub(r"\s+", " ", f"{_vn_text(rows[head][k]).strip()} {sub}").strip()

    items: List[Dict] = []
    jumlah: List[Tuple[str, float]] = []
    notes: Dict[str, str] = {}                           # JOB NO -> 原帳單 JUMLAH 問題說明
    blank_run = 0                                        # 連續整列空白的列數
    for r in rows[head + 1:]:
        if _vn_num(_vn_cell(r, 0)) is not None:          # 明細列 (NO 欄是序號)
            blank_run = 0
            job = _vn_text(_vn_cell(r, col["JOB NO :"])).strip() if "JOB NO :" in col else ""
            if not job:
                continue
            container = _vn_text(_vn_cell(r, col["CONTAINER"])).strip() if "CONTAINER" in col else ""
            plate = _vn_text(_vn_cell(r, col["NO POLISI"])).strip() if "NO POLISI" in col else ""
            d = _vn_cell(r, 1)                           # TANGGAL ORDER
            date = d.strftime("%d %b %Y") if isinstance(d, (datetime.date, datetime.datetime)) else None
            extra = {"invoice_no": job, "invoice_date": date, "consignee": consignee,
                     "container_no": container or None, "vessel": plate or None,
                     "volume": None, "order_no": None}
            fee_sum = 0.0
            for k in range(start, end):
                amount = _vn_amount(_vn_cell(r, k))
                if amount:
                    items.append({"description": label(k), "amount": amount, "vat": None, **extra})
                    fee_sum += amount
            row_total = _vn_num(_vn_cell(r, end))
            jumlah.append((job, row_total or 0))
            # 原帳單常見問題：這一列加了費用，但 JUMLAH (該列小計) 沒跟著更新
            # (使用者 2026-11-18 確認：原帳單問題，金額稽核仍是 ERROR，只附上原因)
            if fee_sum and abs(fee_sum - (row_total or 0)) > 1 and job not in notes:
                notes[job] = ("原帳單本列 JUMLAH 留空" if not row_total
                              else "原帳單本列 JUMLAH 未把新增費用算入")
        elif _vn_num(_vn_cell(r, start)) is not None:
            break                                        # 各欄合計列：第一段到這裡結束 (後面是舊範本)
        elif all(not _vn_text(c).strip() for c in r):
            blank_run += 1
            if blank_run >= 2:
                break                                    # 連續兩列整列空白，且沒有合計列：
                                                           # 本段資料已結束 (原帳單沒填 JUMLAH)，
                                                           # 不往下讀到舊範本殘留資料
        else:
            blank_run = 0
    return items, jumlah, notes


def _ecomet_sheets(book) -> Tuple[List[Dict], List[Dict]]:
    # 所有顯示中的工作表都照原樣讀 (例如 ASICS 與 ASICS (2) 各有同一櫃的費用，答案檔兩筆都保留)。
    # 合計 = 所有分頁的該列 JUMLAH 加總。
    items_by_job: Dict[str, List[Dict]] = {}
    jumlah: Dict[str, float] = {}
    notes: Dict[str, str] = {}
    revised = {n.upper().replace("REVISE", "").strip() for n, _ in book.sheets if "REVISE" in n.upper()}
    for name, rows in book.sheets:
        if name.upper().strip() in revised:
            continue                                     # 有 REVISE 版時以 REVISE 為準
        got, jl, nts = _ecomet_rekap_items(rows)
        for it in got:
            items_by_job.setdefault(it["invoice_no"], []).append(it)
        for job, v in jl:
            jumlah[job] = jumlah.get(job, 0) + v
        for job, note in nts.items():
            notes.setdefault(job, note)
    if not items_by_job:
        return [{"header": {}, "items": [{"description": None, "amount": None}]}], []
    docs, totals = [], []
    for job, items in items_by_job.items():
        header = {"invoice_no": job, "supplier": _ECOMET_SUPPLIER, "consignee": None, "invoice_date": None}
        docs.append({"header": header, "items": items})
        total_entry = {"invoice_no": job, "total": jumlah.get(job, 0), "grand_total": None, "final_total": None}
        if job in notes:
            total_entry["note"] = notes[job]
        totals.append(total_entry)
    return docs, totals


register_supplier(
    "ECOMET", "PT. TRANS ECOMET GLOBAL", detect_ecomet, parse_ecomet,
    multi_page=True, extract_grand_total=_ecomet_extract_grand_total,
    sheet_parse=lambda book: _ecomet_sheets(book)[0], sheet_totals=lambda book: _ecomet_sheets(book)[1],
)


# ============================================================
# HANDAL (PT. Handal Mandiri Transindo)
# ------------------------------------------------------------
# 兩種 PDF 版型都用同一套 detect/parse：
#   (a) 掃描檔 (例如 47 頁的月結單，一頁一張發票) - 文字層存在但是亂碼
#       (OCR 數字誤讀，例如 8→g, 0→o, 1→4)，用 force_ocr=True 強制走
#       獨立的 OCR pipeline (extract_pages_from_pdf_force_ocr)，不信任
#       pdfplumber 原生抓到的文字層。
#   (b) 可編輯 PDF (例如 HG12240926.pdf) - 沒有任何欄位標籤文字，只有
#       編號+描述+單價+金額的表格列，直接用 pdfplumber 原生文字即可。
# ============================================================

_HANDAL_NUM = r'\d{1,3}(?:[,.]\d{3})+'  # 要求至少一個千分位符號 (>=1000)，避免把
# 描述文字裡本來就有的小數字 (例如 "TRUCKING LAUT 40 (PPH 23)" 裡的 40、23，
# 或 "CUSTOM CLEARANCE (PART OFF 10)" 裡的 10) 誤判成金額
# 千分位符號接受逗號或句點：印尼文原文用句點 (例如 "3.420.000")，但掃描檔
# OCR 常把句點誤讀成逗號，兩種都要接受，不然那一行會整行配對錯位，金額
# 套到下一筆費用 (使用者 2026-11-18 樣本 PCI-JUNI 2026 確認)
# 掃描檔 OCR 會把數量 "3" 讀成 "-" ("SEGEL 25,000 - 75,000")
_HANDAL_SEP = r'[\s.,;+\-]*'

# 費用名稱整段被 OCR 讀成無法辨識的亂碼、但金額還讀得到時的標記 (見
# _handal_extract_items_core())。值要跟 validation_streamlit._HANDAL_UNRECOGNIZED_DESC
# 一致，驗證層遇到這個標記只標 WARN (信心等級最多「中」)，不是 ERROR。
_HANDAL_UNRECOGNIZED_DESC = "UNRECOGNIZED (OCR)"

_HANDAL_NON_ITEM_PREFIXES = (
    "DESCRIPTION", "QTY", "UNIT PRICE", "AMOUNT", "NO.", "NO ",
    "VESSEL", "DATE", "INVIOCE", "INVOICE", "NO.BC", "NO. BC",
    "SHIPPING REMARKS", "KEPADA YTH", "DEBIT NOTE", "E.M.K", "EMKU",
    "PT. HANDAL", "HANDAL MANDIRI", "FINANCE", "PAYMENT BY",
    "HARAP DITRANSFER", "BANK", "NO. REK", "KOMPLEK", "TELP",
    "FOR AND ON BEHALF", "TOTAL", "#", "RIBU RUPIAH", "JUTA",
    "JL RAYA", "JL.", "KAWASAN INDUSTRI", "SERANG", "TAMBAK",
    "KAB ", "RAYA SERANG",
    # 收件地址 (例如 GLOSTAR 的 "BOJONG CIKEMBAR SUKABUMI JAWA BARAT," 與
    # 單獨一行的 "INDONESIA")，不是費用項目
    "JL ", "BOJONG", "INDONESIA",
    # 單獨一行的 "PART OFF" 是 "CUSTOM CLEARANCE (PART OFF n)" 的標籤殘字 (使用者 2026-11 樣本 NIKO-AGUST 2025 第 37 頁)
    "PART OFF",
)

_HANDAL_CODE_RE = re.compile(r'\b([A-Z]{4,8}\d{6,10})\b')
_HANDAL_ORDER_NO_RE = re.compile(r'(?<![A-Z])([A-Z])(\d{5,7})(?!\d)')
# 發票號碼後面可能多一個字母，例如 "HG01240125S"
_HANDAL_INVOICE_NO_RE = re.compile(r'\bHG\s?\d{8}[A-Z]{0,2}\b')  # 2026-11-01：後綴可能是 SS (250112SS)；掃描檔 OCR 常在 HG 後多一個空白 ("HG 10670826")
# 掃描檔嚴重 OCR 誤判時 (HANDAL-辨識等級(低) 2026-11-23 抽查)，數字層的 0/5/1
# 偶爾被讀成字母 O/S/I/l (使用者確認：發票號碼不會出現 "HGi..." 這種開頭，
# 出現就是 "HG1..." 被誤讀，是確定的字元對照，不是機率猜測)。嚴格版
# (_HANDAL_INVOICE_NO_RE) 抓不到時才用這個救援，且救回結果必須剛好是 8 碼
# 數字才採用，否則維持 None (無法確定時不猜)。
_HANDAL_INVOICE_NO_OCR_MAP = str.maketrans({"O": "0", "o": "0", "S": "5", "s": "5", "I": "1", "i": "1", "l": "1"})
_HANDAL_INVOICE_NO_LOOSE_RE = re.compile(r'\bHG\s?([0-9OoSsIil]{8})\b')


def _handal_find_invoice_no(text: str) -> Optional[str]:
    """抓發票號碼，嚴格版抓不到時用 OCR 字元對照表救援 (見上方說明)。"""
    m = _HANDAL_INVOICE_NO_RE.search(text)
    if m:
        return re.sub(r'\s', '', m.group(0))
    m = _HANDAL_INVOICE_NO_LOOSE_RE.search(text)
    if not m:
        return None
    digits = m.group(1).translate(_HANDAL_INVOICE_NO_OCR_MAP)
    return f"HG{digits}" if digits.isdigit() else None
_HANDAL_INVOICE_DATE_RE = re.compile(r'\b(\d{1,3}\s+[A-Za-z]+\s+\d{4})\b')  # 掃描檔 OCR 會在日期前多黏一個數字 ("608 August 2025")
_HANDAL_ROUTE_RE = re.compile(r'([A-Z][A-Z ]*?) *- *([A-Z][A-Z ]*?) *- *(\d{1,2}/\d{1,2}/\d{4})')
# 多種櫃型用逗號連起來，例如 "1X20,6X40"
_HANDAL_VOLUME_RE = re.compile(r'\b(\d{1,2}X\d{2,3}(?:,\s*\d{1,2}X\d{2,3})*)\b')
# 沒有欄位標籤的版型 (使用者 2026-10 樣本 HG02360225)：B/L 是獨立一行
# "250162C (000177)"，MBL 是 B/L 上面某一行的單一代碼 ("EGLV149411233840"、
# "002FX00666")，發票日期+號碼的下一行是「船名 航次 Order No.」
_HANDAL_BL_LINE_RE = re.compile(r'^\s*(\d{6}[A-Z]{1,2}\s*\(\d{6}\))\s*$', re.MULTILINE)  # 2026-11-01：可能是 SS
_HANDAL_CONSIGNEE_RE = re.compile(r'\b([A-Z][A-Z\s]{2,40}\.\s*PT)\b')
# 總額要自己一行：掃描檔 OCR 常漏掉總額那行，舊規則會把最後一筆費用
# ("COLLECTION FEE 701,000 701,000") 的金額當成總額 (使用者 2026-10 樣本 NIKO-MEI 2025)
_HANDAL_TOTAL_RE = re.compile(r'^\s*(\d{1,3}(?:[,.]\d{3})+)\s*\n+\s*#', re.MULTILINE)
# 金額大寫 "# Tiga Puluh Dua Juta ... Rupiah #"
_HANDAL_WORDS_RE = re.compile(r'^\s*#\s*([A-Za-z ]+?)\s+Rupiah\s*#', re.MULTILINE | re.IGNORECASE)
_INDO_DIGITS = {"satu": 1, "dua": 2, "tiga": 3, "empat": 4, "lima": 5, "enam": 6,
                "tujuh": 7, "delapan": 8, "sembilan": 9}
_INDO_SCALES = {"ribu": 1_000, "juta": 1_000_000, "milyar": 10 ** 9, "miliar": 10 ** 9}


def _indo_words_to_int(words: str) -> Optional[int]:
    """印尼文金額大寫轉數字，例如 'Tiga Puluh Dua Juta Dua Ribu' -> 32002000。
    有不認得的字 (OCR 雜訊) 就回傳 None，不猜。"""
    total = group = num = 0
    for w in words.lower().split():
        if w in _INDO_DIGITS:
            num += _INDO_DIGITS[w]
        elif w == "sepuluh":
            num += 10
        elif w == "sebelas":
            num += 11
        elif w == "seratus":
            group += 100
        elif w == "seribu":
            total += 1000
        elif w == "belas":
            num += 10
        elif w == "puluh":
            group += num * 10
            num = 0
        elif w == "ratus":
            group += num * 100
            num = 0
        elif w in _INDO_SCALES:
            total += (group + num) * _INDO_SCALES[w]
            group = num = 0
        else:
            return None
    value = total + group + num
    return value or None
_HANDAL_GROUPED_NUM_RE = re.compile(r'\d{1,3}(?:[,.]\d{3})+')


def _looks_like_handal_item_desc(line: str) -> bool:
    text = line.strip()
    if not text or len(text) < 3 or len(text) > 48:
        return False
    if not text[0].isalpha() or not text[0].isupper():
        return False
    # 真正的費用項目名稱整行都是大寫；只要出現小寫字母，幾乎都是 OCR 把
    # VESSEL 欄位等雜訊文字誤讀成英數混合的殘留，不是費用項目。
    if re.search(r'[a-z]', text):
        return False
    # 船名行常有 OCR 底線 ("SINAR SANUR 136S_")；"INVIOCE" 標籤會被讀成 "NVI"、"VMIOCE"
    if '_' in text or difflib.SequenceMatcher(None, text, "INVOICE").ratio() >= 0.6:
        return False
    upper = text.upper()
    for prefix in _HANDAL_NON_ITEM_PREFIXES:
        if upper.startswith(prefix):
            return False
    if re.search(r'\.\s*PT\b', upper):
        return False
    # 掃描檔的雜訊行：船名那行的 "MESSRS" 標籤 (OCR 讀成 "MSS)"、"MESS 55]")、
    # 印花稅票 "SEPULUH RIBU RUPIAH" / "METERAI"
    if re.match(r'^(?:MESSRS|M[ES]{1,6}[\W\d])', upper) or re.search(r'RUPIA|SEPULUH|^METE', upper):
        return False
    if re.search(r'\d{1,2}/\d{1,2}/\d{4}', text):
        return False
    if re.match(r'^[A-Z][A-Z ]*-[A-Z ]+-', upper):
        return False
    # 船名 + 航次 (例如 "MTT SENARI 040E")：名稱後面是 3～4 位數航次，不是費用
    # OCR 會在船名前面多讀雜訊字元 ("VSSS5] SINAR SUNDA 194S")，所以允許開頭有數字與括號
    if re.match(r'^[A-Z0-9\[\] ]*[A-Z]{3,} \d{3,4}[A-Z]?$', upper):
        return False
    if (_HANDAL_CODE_RE.search(upper) or _HANDAL_ORDER_NO_RE.search(upper)
            or _HANDAL_INVOICE_NO_RE.search(upper)):
        return False
    # 4 個以上連續數字、但不是千分位逗號分隔格式 -> 很可能是編號/代碼，不是費用名稱
    stripped_grouped = _HANDAL_GROUPED_NUM_RE.sub('', upper)
    if re.search(r'\d{4,}', stripped_grouped):
        return False
    allowed = re.sub(r'[A-Z0-9 /()=*.,\-]', '', upper)
    if len(allowed) > 2:
        return False
    if len(re.findall(r'[A-Z]', upper)) < 2:
        return False
    return True


def _handal_amount_to_int(s):
    if not s:
        return None
    s = s.replace(",", "").replace(".", "").strip()
    return int(s) if s.isdigit() else None


_HANDAL_MONTHS_EN = {
    "jan": 1, "january": 1, "feb": 2, "february": 2, "mar": 3, "march": 3,
    "apr": 4, "april": 4, "may": 5, "jun": 6, "june": 6, "jul": 7, "july": 7,
    "aug": 8, "august": 8, "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10, "nov": 11, "november": 11, "dec": 12, "december": 12,
}


def _handal_parse_date_monthname(s):
    if not s:
        return None
    m = re.match(r'(\d{1,3})\s+([A-Za-z]+)\s+(\d{4})', s.strip())
    if not m:
        return None
    day, month_name, year = m.groups()
    # 三位數日期：前面多黏一個 OCR 雜訊數字，取最後兩碼 ("608 August" -> "08")
    if len(day) == 3:
        day = day[-2:]
    # 掃描檔 OCR 常把 "14" 讀成 "44" (使用者 2026-11 樣本 NIKOMAS AGUST 2026)：
    # 日期不可能超過 31，所以第一碼 4 改成 1
    if int(day) > 31 and day[0] == "4":
        day = "1" + day[1:]
    return _format_date_en_from_month_name(day, month_name, year)


def _handal_parse_date_slash(s):
    if not s:
        return None
    m = re.match(r'(\d{1,2})/(\d{1,2})/(\d{4})', s.strip())
    if not m:
        return None
    d, mo, y = m.groups()
    return _format_date_en(d, mo, y)


def _handal_clean_port(s: str) -> str:
    s = re.sub(r'\s+', ' ', s).strip()
    s = re.sub(r'^(PT)\s+', '', s)
    return s


_HANDAL_COMBINED_ITEM_RE = re.compile(
    # 名稱後面可能有 OCR 讀出的標點雜訊 ("SEGEL , ; 25,000 25,000")
    rf'^(?:\d+\s+)?(?P<desc>[A-Z][A-Za-z0-9 /().=*\->]*?)[\s,;:]+(?:\d+[\s,;:]+)?'
    rf'(?P<unit>{_HANDAL_NUM}){_HANDAL_SEP}(?P<amount>{_HANDAL_NUM})(?!\d)[^\n0-9]*$'
)
# 名稱 + 數量 + 單價 + 金額四個都寫出來、但金額不到 1,000 (沒有千分位逗號) 的
# 版型 (使用者 2026-11-18 樣本 251104S："COLLECTION FEE 1 900 900")：
# 數量這一欄一定要有 (跟 _HANDAL_COMBINED_ITEM_RE 不同，這裡不是「可選」)，
# 且單價要等於「金額 / 數量」，兩個條件都符合才夠明確，避免把描述文字裡的
# 小數字 (例如 "TRUCKING LAUT 40 (PPH 23)" 的 40、23) 誤判成金額。
_HANDAL_SMALL_ITEM_RE = re.compile(
    r'^(?:\d+\s+)?(?P<desc>[A-Z][A-Za-z /().=*\->]*?)[\s,;:]+(?P<qty>\d{1,2})[\s,;:]+'
    r'(?P<unit>\d{1,3})[\s,;:]+(?P<amount>\d{1,3})(?!\d)[^\n0-9]*$'
)
# 單價跟金額之間偶爾夾一個 OCR 誤讀的項目編號殘字 ("1,500,000 7 1,500,000"，
# 使用者 2026-11-23 樣本 NIKO-JAN 2025 HG00070125)：雜訊兩邊一定要是「真正的
# 空白字元」才容許 (不能用 _HANDAL_SEP，那裡面的逗號/句點會讓雜訊這個可選
# 群組誤吃到金額本身的千分位數字，導致金額被截斷——這是 _HANDAL_SEP 本身
# 退回原樣優先比對，只有它比對不到時才試這個分支，不影響既有樣本)。
_HANDAL_PAIR_ONLY_RE = re.compile(
    rf'^(?P<unit>{_HANDAL_NUM})(?:{_HANDAL_SEP}|\s+\d{{1,2}}\s+)(?P<amount>{_HANDAL_NUM})(?!\d)[^\n0-9]*$'
)
_HANDAL_SINGLE_NUM_RE = re.compile(
    rf'^(?P<amount>{_HANDAL_NUM})(?!\d)[^\n0-9]*$'
)


def _handal_clean_vessel_tokens(tokens: List[str]) -> List[str]:
    """船名前面的 OCR 雜訊字詞去掉 (使用者 2026-11 樣本 NIKO-AGUST 2025 確認正確船名 "STARSHIP VENUS 2506S")：
    開頭的字詞若是「沒有母音」「含數字」「只有 1～2 字」或是 "MESS…" 標籤殘字，就去掉；遇到第一個正常字詞就停。"""
    out = list(tokens)
    while len(out) > 2:
        tok = out[0]
        noise = (len(tok) <= 2 or re.search(r'\d', tok) or not re.search(r'[AEIOU]', tok)
                 or tok.startswith("MESS"))
        if not noise:
            break
        out.pop(0)
    return out


def _handal_extract_vessel(text: str, order_no):
    if order_no:
        for line in text.splitlines():
            if order_no in line:
                before = line.split(order_no)[0]
                words = _handal_clean_vessel_tokens(re.findall(r'[A-Z0-9]+', before))
                if words:
                    candidate = ' '.join(words)
                    if len(candidate) >= 3:
                        return candidate
    lines = text.splitlines()
    for i, line in enumerate(lines):
        if 'VESSEL' in line.upper():
            for nxt in lines[i + 1:i + 3]:
                words = re.findall(r'[A-Z0-9]+', nxt)
                if words:
                    candidate = ' '.join(words)
                    if len(candidate) >= 3:
                        return candidate
    return None


def _handal_extract_header(text: str) -> Dict:
    h: Dict = {}

    m = _HANDAL_CONSIGNEE_RE.search(text)
    h['consignee'] = re.sub(r'\s+', ' ', m.group(1)).strip() if m else None

    m = _HANDAL_ROUTE_RE.search(text)
    if m:
        h['port_of_loading'] = _handal_clean_port(m.group(1))
        h['port_of_discharge'] = _handal_clean_port(m.group(2))
        h['onboard_date'] = _handal_parse_date_slash(m.group(3))
    else:
        h['port_of_loading'] = h['port_of_discharge'] = h['onboard_date'] = None

    m = _HANDAL_VOLUME_RE.search(text)
    # 散貨 (LCL) 沒有櫃型，材積欄寫重量 (例如 "614KG")
    m_kg = None if m else re.search(r'\b(\d[\d,.]*\s?KG)\b', text)
    # 材積統一寫法 (見 _fmt_volume)："1X20,6X40" -> "1X20, 6X40"、"614KG" -> "614 KG"
    h['volume'] = _volume_from_text(m.group(1) if m else (m_kg.group(1) if m_kg else None))

    m = _HANDAL_CODE_RE.search(text)
    code = m.group(1) if m else None
    h['bl_no'] = code
    h['mbl_no'] = code

    h['invoice_no'] = _handal_find_invoice_no(text)

    m = _HANDAL_INVOICE_DATE_RE.search(text)
    h['invoice_date'] = _handal_parse_date_monthname(m.group(1)) if m else None

    m = _HANDAL_ORDER_NO_RE.search(text)
    h['order_no'] = (m.group(1) + m.group(2)) if m else None

    h['vessel'] = _handal_extract_vessel(text, h['order_no'])

    bl_m = _HANDAL_BL_LINE_RE.search(text)
    if bl_m:
        # 沒有欄位標籤的版型：依位置抓
        h['bl_no'] = re.sub(r'\s+', ' ', bl_m.group(1))
        before = [ln.strip() for ln in text[:bl_m.start()].splitlines() if ln.strip()]
        # 2026-11-01：MBL 可能帶 "-NB" 後綴 (CMPJKT2501114-NB)
        codes = [ln for ln in before if re.fullmatch(r'[A-Z0-9-]{8,20}', ln) and re.search(r'\d', ln)]
        h['mbl_no'] = codes[-1] if codes else None
        lines = text.splitlines()
        for i, ln in enumerate(lines):
            if _HANDAL_INVOICE_NO_RE.search(ln) and i + 1 < len(lines):
                vm = re.match(r'^\s*(.+?)\s+(\d{6})\s*$', lines[i + 1])
                if vm:
                    h['vessel'], h['order_no'] = vm.group(1).strip(), vm.group(2)
                break

    h['supplier'] = "PT. Handal Mandiri Transindo"
    h['arrive_date'] = None
    h['container_no'] = None
    h['shipper'] = None

    return h


def _handal_words_total(text: str) -> Optional[int]:
    m = _HANDAL_WORDS_RE.search(text)
    return _indo_words_to_int(m.group(1)) if m else None


def _handal_item_region(text: str) -> str:
    """只取『總金額數字出現以前』的文字範圍來找費用項目，把發票下方的簽名、
    銀行帳號、電話、地址等雜訊文字整段排除，避免被誤判成費用項目。
    總額數字跟金額大寫不一致時，那個數字其實是最後一筆費用 (欄位分開的
    掃描版)，改在金額大寫那行切。"""
    m = _HANDAL_TOTAL_RE.search(text)
    words_m = _HANDAL_WORDS_RE.search(text)
    words = _indo_words_to_int(words_m.group(1)) if words_m else None
    if m and (words is None or _handal_amount_to_int(m.group(1)) == words):
        return text[:m.start()]
    return text[:words_m.start()] if words_m else text


def _handal_pair_blocks(nums: List) -> Optional[List]:
    """欄位分開的掃描版：單價欄、金額欄一段一段交錯 (4 個單價、4 個金額、
    3 個單價、3 個金額…)，每段單價跟金額一樣。找出一對對相同的段落，取金額段。"""
    out, i = [], 0
    while i < len(nums):
        for k in range(1, (len(nums) - i) // 2 + 1):
            if nums[i:i + k] == nums[i + k:i + 2 * k]:
                out += nums[i + k:i + 2 * k]
                i += 2 * k
                break
        else:
            return None
    return out


def _handal_pick_amounts(nums: List, n: int, target: Optional[int]) -> List:
    """名稱跟數字分開時，從數字清單挑出 n 筆金額；有總額時挑加總相符的排法。"""
    cands = []
    # 沒有 "Rupiah" 行的掃描檔：總額接在金額後面，且等於前面金額的加總 (使用者 2026-11 樣本 NIKOMAS AGUST 2026 第 11 頁)
    if len(nums) == 2 * n + 1 and nums[-1] in (sum(nums[:n]), sum(nums[n:2 * n])):
        nums = nums[:-1]
    if len(nums) == n:
        cands.append(nums)
    elif len(nums) == 2 * n:
        # 金額段優先：欄位分開時 (單價段、金額段各一段)，整段對齊最可靠
        blocks = _handal_pair_blocks(nums)
        if blocks and len(blocks) == n:
            cands.append(blocks)
        cands += [nums[n:], nums[1::2]]
    for c in cands:
        if target is not None and None not in c and sum(c) == target:
            return c
    return cands[0] if cands else (nums + [None] * n)[:n]


_HANDAL_OCR_DIGIT_MAP = str.maketrans({"g": "9", "G": "9", "o": "0", "O": "0", "A": "0",
                                       "l": "1", "I": "1", "S": "5"})
# 只修「含千分位逗號」的數字欄：'777,AAA' -> '777,000'、'3,g92,o4o' -> '3,992,040'
# (使用者 2026-11 樣本 NIKOMAS AGUST 2026)。不碰發票號碼與英文字 (SEGEL、LIFT)。
_HANDAL_OCR_AMOUNT_TOKEN_RE = re.compile(r'(?<![A-Za-z])(?=[0-9gGoOAlIS,]*,)[0-9gGoOAlIS,]{5,}(?![A-Za-z])')


def _handal_fix_custom_word(m) -> str:
    """只改『看起來像 CUSTOM』的字 (相似度 >= 0.6)，CUSTOMS 也統一寫 CUSTOM (使用者答案一律 CUSTOM，2026-11 樣本 251104 / NIKO-AGUST 2025)；
    正確的 CUSTOM 原樣保留。"""
    word = m.group(1)
    if word.upper() == "CUSTOM":
        return word
    if word.upper() == "CUSTOMS" or difflib.SequenceMatcher(None, word.upper(), "CUSTOM").ratio() >= 0.6:
        return "CUSTOM"
    return word


def _handal_fix_ocr_digits(line: str) -> str:
    return _HANDAL_OCR_AMOUNT_TOKEN_RE.sub(lambda m: m.group(0).translate(_HANDAL_OCR_DIGIT_MAP), line)


def _handal_extract_items(text: str):
    items = _handal_extract_items_core(text)
    # 金額在 "# … Rupiah #" 大寫行之後時，那一行會把金額切掉 (使用者 2026-11 樣本 NIKO-AGUST 2025 第 67 頁)：
    # 一筆都抓不到時，移除大寫行再抓一次
    if not items:
        m = _HANDAL_WORDS_RE.search(text)
        if m:
            items = _handal_extract_items_core(text[:m.start()] + text[m.end():])
    return items


def _handal_extract_items_core(text: str):
    region = _handal_item_region(text)
    # 有 "DESCRIPTION" 表頭時從表頭開始 (上面的船名行不是費用)；
    # "For and on behalf" (簽名欄) 之後只收數字 (欄位分開的掃描版金額在後面)
    head = re.search(r'^\s*DESCRIPTION\b.*$', region, re.MULTILINE)
    # 掃描檔 OCR 有時把表頭印在費用名稱之後 (使用者 2026-11 樣本 NIKOMAS AGUST 2026 第 11 頁)：
    # 表頭前面已有費用名稱時，不切掉，免得名稱跟著被丟掉
    if head and not any(_looks_like_handal_item_desc(ln.strip())
                        for ln in region[:head.start()].splitlines()):
        region = region[head.end():]
    elif head:
        region = region[:head.start()] + region[head.end():]
    lines = [l.strip() for l in region.splitlines()]
    items = []
    pending_descs = []
    pending_numbers = []
    in_sign = False

    for line in lines:
        # 掃描檔 OCR 會帶出表格線 ("SEGEL | 25,000 25,000") 與行尾的撇號
        # ("TRUCKING LAUT 40 (PPH 23) 3,420,000 '"，抽樣 PCI-FEB 2025)
        line = re.sub(r'\s*\|\s*', ' ', line).strip()
        line = re.sub(r"\s+[^\w\s()]{1,2}$", "", line)             # 行尾雜訊 "'"
        line = re.sub(r"(?<=\s)[^\w\s(),.\-/>]{1,2}(?=\s)", "", line)  # 中間雜訊 "°" (保留 "CUSTOM > 5 CBM" 的 ">")
        line = re.sub(r"\s{2,}", " ", line)
        line = _handal_fix_ocr_digits(line)
        # 數量 "3" 旁邊的 OCR 底線與重複數字 ("(PART OFF 3_ 3 300,000") 只留到括號：(PART OFF 3)
        # (使用者 2026-11 樣本 251104_SAMPLE，2026-11-03 確認)
        line = re.sub(r'\(PART OFF (\d+)_ \d+', r'(PART OFF \1)', line)
        # 行首的 OCR 引號 ("‘COLLECTION FEE 737,000"，使用者 2026-11 樣本 NIKO-AGUS 2025 第 61 頁) 去掉
        line = re.sub(r'^[‘’“”"\'`|]+\s*', '', line)
        # 行首單個符號取代了名稱的第一個字母 (">USTOM CLEARANCE 300,000 300,000"，
        # 使用者 2026-11-24 樣本 PCI-APR 2025 HG05020425：原字應是 "CUSTOM")：
        # 這家費用名稱一定要大寫字母開頭才會被認成費用項目 (見
        # _looks_like_handal_item_desc)，符號卡在開頭會讓整行被跳過、金額漏算，
        # 先去掉緊接字母前的單個非字母數字符號。
        line = re.sub(r'^[^\w\s]{1}(?=[A-Za-z])', '', line)
        # OCR 把 "ADM REPAIR" 讀成 "ADM IR’ Fe\"" (使用者 2026-11 樣本 NIKO-AGUST 2025 第 34 頁)：還原成 ADM REPAIR
        line = re.sub(r'^ADM\s+IR\S*\s*F\w*.*$', 'ADM REPAIR', line)
        # CUSTOM 的字型錯字 / OCR 錯字 ("CU$TOM"、"cusToM"、"cusroM"、"CUSTOiTI") 統一寫成 CUSTOM
        # (使用者 2026-11 樣本 NIKO-AGUST 2025_SAMPLE，2026-11-03 確認)。CUSTOMS 是真的字，不改。
        line = re.sub(r'(?<![A-Za-z])([A-Za-z$]{5,8})(?=\s+CLEARANCE\b)', _handal_fix_custom_word, line,
                      flags=re.IGNORECASE)
        # 名稱跟數字之間偶爾被 OCR 多塞一兩個小寫雜字 ("SEGEL oo 25,000"，使用者
        # 2026-11-18 樣本 NIKO-AGUST 2026 第 36 頁)：這家費用名稱全部是大寫
        # (見 _looks_like_handal_item_desc)，行內出現的小寫字一定是雜訊，先拿掉
        # 才能跟大寫名稱比對到，不然整行會被誤判成不是費用項目而漏算。
        line = re.sub(r'(?<=[A-Z])\s+[a-z]{1,4}(?=\s+\d)', '', line)
        # 單價跟金額兩個數字之間偶爾被 OCR 多塞一兩個小寫雜字 ("2,940,000 le
        # 2,940,000"，使用者 2026-11-23 樣本 NIKO-APR 2025 HG05230425)：雜訊前面
        # 是數字不是大寫字母，上面那條規則抓不到，這裡補一條「前後都是數字」的
        # 版本，一樣只刪 1~4 個小寫字母，不影響真正的英文名稱。
        # 注意：這裡不可以放寬到大寫字母或數字——曾經試過放寬，"CUSTOM > 5 CBM
        # 45,000 90,000" 這種單位是真的英文字 "CBM"，會被誤判成雜訊整個刪掉
        # (使用者 2026-11-24 樣本 sample4.pdf 確認)。大寫雜字 ("Y")、孤立數字雜字
        # ("7") 目前沒有安全的通用判斷方式，維持原樣交人工核對，不猜。
        line = re.sub(r'(?<=\d)\s+[a-z]{1,4}(?=\s+\d)', '', line)
        # 右括號跟金額之間偶爾被 OCR 多塞一兩個小寫雜字 ("TRUCKING LAUT 20
        # (PPH 23) i 2,940,000"，使用者 2026-11-24 樣本 NIKO-OKT 2025
        # HG17311025 等)：雜訊前面是右括號，不是大寫字母也不是數字，上面兩條
        # 規則都抓不到，這裡補第三條版本。
        line = re.sub(r'(?<=\))\s+[a-z]{1,4}(?=\s+\d)', '', line)
        # 單價跟金額兩個數字之間偶爾被 OCR 多塞一個孤立的右括號 ("2,940,000 )
        # 2,940,000"，使用者 2026-11-24 樣本 NIKO-MAR 2026 HG04250326)：這個
        # ")" 沒有對應的 "(" (不是 "(PPH 23)" 那種正常括號)，純粹是雜訊，兩邊都
        # 是數字時直接拿掉，不影響正常的 "(PART OFF 3)" 這類合法括號 (那些前面
        # 不是數字)。
        line = re.sub(r'(?<=\d)\s+\)\s+(?=\d)', ' ', line)
        if not line:
            continue
        if re.match(r'for and on', line, re.IGNORECASE):
            in_sign = True
        if in_sign and not re.match(r'^[\d,.\s]+$', line):
            continue

        m = _HANDAL_COMBINED_ITEM_RE.match(line)
        if m and _looks_like_handal_item_desc(m.group('desc')):
            items.append({
                "description": m.group('desc').strip(),
                "amount": _handal_amount_to_int(m.group('amount')),
                "vat": None,
            })
            continue

        ms = _HANDAL_SMALL_ITEM_RE.match(line)
        if ms and _looks_like_handal_item_desc(ms.group('desc')):
            qty, unit, amount = int(ms.group('qty')), int(ms.group('unit')), int(ms.group('amount'))
            if unit * qty == amount:
                items.append({"description": ms.group('desc').strip(), "amount": amount, "vat": None})
                continue

        # 單價欄是 OCR 雜訊 ("COLLECTION FEE ?23,000 523,000"，使用者 2026-11 樣本 NIKO-AGUST 2025 第 56 頁)：
        # 取最後一個完整金額，名稱若像費用名稱就直接收
        mg = re.match(rf'^(?P<desc>[A-Z][A-Z ]+?)\s+(?=\S*,\d{{3}})\S*[^\d,\s]\S*(?:\s+\S+)*?\s+(?P<amount>{_HANDAL_NUM})$', line)
        if mg and _looks_like_handal_item_desc(mg.group('desc')):
            items.append({
                "description": mg.group('desc').strip(),
                "amount": _handal_amount_to_int(mg.group('amount')),
                "vat": None,
            })
            continue

        m2 = _HANDAL_PAIR_ONLY_RE.match(line)
        if m2:
            pending_numbers.append(_handal_amount_to_int(m2.group('amount')))
            continue

        # 名稱只接單價、金額欄在別處 ("THC 3,168,000")：只留名稱，金額從數字欄配
        mu = re.match(rf'^(?P<desc>.+?)\s+{_HANDAL_NUM}$', line)
        if mu and _looks_like_handal_item_desc(mu.group('desc')):
            pending_descs.append(mu.group('desc').strip())
            continue

        if _looks_like_handal_item_desc(line):
            pending_descs.append(line)
            continue

        m3 = _HANDAL_SINGLE_NUM_RE.match(line)
        if m3:
            pending_numbers.append(_handal_amount_to_int(m3.group('amount')))
            continue

    if pending_descs:
        total = _handal_extract_total(text)
        done = sum(it["amount"] or 0 for it in items)
        if pending_numbers and total is not None and pending_numbers[-1] == total:
            pending_numbers = pending_numbers[:-1]   # 總額那行 (金額欄最後)
        n = len(pending_descs)
        amounts = _handal_pick_amounts(pending_numbers, n,
                                       None if total is None else total - done)
        for desc, amount in zip(pending_descs, amounts):
            # 掃描檔表頭雜訊 (OCR 讀成 "NVIO"、"E.NLK.L E.M.K.U") 只有名稱、沒有金額：不是費用，跳過
            if amount is None:
                continue
            items.append({"description": desc, "amount": amount, "vat": None})
        # 費用名稱整段被 OCR 讀成無法辨識的亂碼時 (_looks_like_handal_item_desc
        # 判定不是費用名稱，整行被跳過，不會進 pending_descs)，認得到的名稱數
        # (n) 會少於帳單真正的費用筆數 (使用者 2026-11-23 樣本 NIKO-JAN 2025
        # HG00270125/HG00070125)：UNIT PRICE/AMOUNT 兩欄攤平成一份數字清單時，
        # 長度會是真正筆數 m 的兩倍 (兩欄數字逐筆相等)，m 大於 n 代表有
        # (m-n) 筆費用的名稱認不出來。這些筆的金額不能跟著名稱一起丟掉，
        # 不然金額勾稽會對不上；標記成 _HANDAL_UNRECOGNIZED_DESC (值要跟
        # validation_streamlit._HANDAL_UNRECOGNIZED_DESC 一致，驗證層會標 WARN
        # 提醒人工核對正確名稱)，金額照抓到的填。
        if len(pending_numbers) % 2 == 0:
            m = len(pending_numbers) // 2
            if m > n and all(pending_numbers[i] == pending_numbers[m + i] for i in range(m)):
                for amount in pending_numbers[n:m]:
                    items.append({"description": _HANDAL_UNRECOGNIZED_DESC, "amount": amount, "vat": None})
    elif pending_numbers:
        # 名稱整段被 OCR 讀成雜訊、連 pending_descs 都沒有進去 (不是「名稱認得、
        # 金額另欄」的狀況)，但該行本身的單價/金額欄還讀得到 (_HANDAL_PAIR_ONLY_RE/
        # _HANDAL_SINGLE_NUM_RE 比對到)：不能整筆丟掉，否則金額勾稽會少算 (使用者
        # 2026-11-23 樣本 NIKO-APR 2025 HG05190425："721,500 721,500"/"25,000
        # 25,000" 兩行完全沒有名稱可配對，之前整個被丟棄)。標記成
        # _HANDAL_UNRECOGNIZED_DESC，金額照抓到的填，驗證層只標 WARN。
        total = _handal_extract_total(text)
        nums = pending_numbers
        done = sum(it["amount"] or 0 for it in items)
        # 總額標籤被 OCR 整段吃掉時，金額數字會變成最後一行孤兒數字留在
        # pending_numbers 裡 (不是費用)；且常常跟大寫金額本身又有一兩位數字
        # 誤讀的落差 (使用者 2026-11-23 樣本 HG05230425："19,604,414" 應為
        # "19,694,414")，不能只用「完全相等」判斷。改成比較「去掉最後一筆」
        # 跟「留著最後一筆」哪個跟總額更接近，去掉後更接近就代表那筆其實是
        # 總額，不是費用 (沒有總額可比對時不做這個判斷，維持原樣)。
        if nums and total is not None:
            with_last = abs((done + sum(nums)) - total)
            without_last = abs((done + sum(nums[:-1])) - total)
            if without_last < with_last:
                nums = nums[:-1]
        for amount in nums:
            items.append({"description": _HANDAL_UNRECOGNIZED_DESC, "amount": amount, "vat": None})

    return items


def detect_handal(text: str) -> bool:
    """有些 HANDAL 帳單沒有供應商名稱，用發票號碼格式 "HG" + 8 位數字辨認
    (使用者提示)；再要求有印尼文金額大寫結尾 "… Rupiah #"，避免其他文件剛好
    出現類似號碼。舊規則要 "CUSTOM CLEARANCE"，帳單寫 "CUSTOMS CLEARANCE"
    時會漏認。"""
    upper = text.upper()
    if "HANDAL MANDIRI TRANSINDO" in upper or "HANDAL" in upper:
        return True
    # Excel 對帳彙總表 (2026-10-28 抽樣)：沒有公司名稱，用 "INVOICE NO : HET…" 加表頭 NO POL
    if _HANDAL_XLS_INV_RE.search(upper) and "NO POL" in upper:
        return True
    return bool(_HANDAL_INVOICE_NO_RE.search(text) and re.search(r"RUPIAH\s*#", upper))


# --- HANDAL Excel 對帳彙總表 (使用者 2026-10-28：要當帳單擷取) -----------------
# 每張工作表一張發票 (HT = 拖車 HET…、HL = 吊櫃 HEL…)，抬頭 "INVOICE NO : HET21691225"
# 或 "NO INVOICE = HET20550425"；每列一個貨櫃，FEET 右邊到 JUMLAH 之前都是費用
# (TRUCKING、CUSTOM、LIFT ON / LIFT OFF、BONGKARAN BANDARA…)，下一列是各欄合計。
# 沒有稅額與發票日期。沒有發票號碼的工作表 ("ON ADIDAS" 加收紀錄) 不擷取。
_HANDAL_XLS_INV_RE = re.compile(r"(?:INVOICE\s*NO|NO\s*INVOICE)\s*[:=]\s*(HE[A-Z]\d{8})")
# 品牌暱稱 -> 集團公司名稱 (使用者 2026-11-18 確認，跟同系列其他份帳單一致)
_HANDAL_BRAND_CONSIGNEES = {"ADIDAS": "PT. GLOSTAR INDONESIA", "NIKE": "NIKOMAS GEMILANG"}
# 抬頭「TANGGAL D1 月1 [年1] SAMPAI DENGAN D2 月2 年2」這段期間 (使用者 2026-12-31
# 確認：ADIDAS 183 NA626、ADIDAS 134 NA577 兩份帳單發現，TGL 欄本身不可靠，要
# 改用這段期間校正年份，見 _handal_period()/_handal_tgl_date() 說明)。
_HANDAL_PERIOD_RE = re.compile(
    r"TANGGAL\s+(\d{1,2})\s+([A-Z]+)\s*(\d{4})?\s*SAMPAI\s+DENGAN\s+(\d{1,2})\s+([A-Z]+)\s+(\d{4})")
_HANDAL_TGL_TEXT_RE = re.compile(r"^(\d{1,2})/(\d{1,2})/(\d{2,4})$")


def _handal_period(top: str) -> Optional[Tuple[datetime.date, datetime.date]]:
    """帳單抬頭「TANGGAL 29 DESEMBER SAMPAI DENGAN 03 JANUARI 2025」這段期間，比
    每列自己的 TGL 欄更可靠：TGL 欄曾經年份打錯 (例如 2005，應該是 2024)，也可能
    是純文字格式 ("02/01/25") 完全抓不到型別。抬頭沒有年份 (常見只在結尾月份
    標年份) 時，用月份是否跨年 (12月接1月) 判斷起始年份要不要減 1。抓不到這段
    抬頭文字就回傳 None，呼叫端退回原本只看 TGL 欄本身的做法。"""
    m = _HANDAL_PERIOD_RE.search(top)
    if not m:
        return None
    d1, mon1, y1, d2, mon2, y2 = m.groups()
    month1, month2 = INDO_MONTHS.get(mon1.lower()), INDO_MONTHS.get(mon2.lower())
    if not month1 or not month2:
        return None
    year2 = int(y2)
    year1 = int(y1) if y1 else (year2 - 1 if month1 > month2 else year2)
    try:
        return (datetime.date(year1, month1, int(d1)), datetime.date(year2, month2, int(d2)))
    except ValueError:
        return None


def _handal_tgl_date(value, period: Optional[Tuple[datetime.date, datetime.date]]) -> Optional[datetime.date]:
    """TGL 欄儲存格 -> 校正後的日期。真日期型別取它的月/日，純文字格式
    ("02/01/25") 直接解析數字；年份一律改用 period (帳單抬頭期間) 校正，哪個
    月份對得上就用那邊的年份，TGL 欄自己的年份不可靠 (見 _handal_period())。
    period 抓不到、或月份兩邊都對不上時，退回原本的做法：真日期型別才採用、
    照抄它自己的年份；純文字格式維持抓不到 (不要冒然猜年份)。"""
    is_real_date = isinstance(value, (datetime.date, datetime.datetime))
    if is_real_date:
        day, month, year = value.day, value.month, value.year
    else:
        m = _HANDAL_TGL_TEXT_RE.match(_vn_text(value).strip())
        if not m:
            return None
        day, month, year = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if year < 100:
            year += 2000
    if period:
        start, end = period
        if month == start.month:
            year = start.year
        elif month == end.month:
            year = end.year
        elif not is_real_date:
            return None  # 文字格式月份跟期間對不上，不硬猜年份
    elif not is_real_date:
        return None  # 沒有期間可以校正，文字格式維持抓不到 (跟改之前一樣)
    try:
        return datetime.date(year, month, day)
    except ValueError:
        return None


def _handal_rekap_sheet(rows: List[list]) -> Optional[Tuple[Dict, Dict]]:
    head = next((i for i, r in enumerate(rows[:15])
                 if {"NO POL", "FEET", "JUMLAH"} <= {_vn_text(c).strip().upper() for c in r}), None)
    if head is None:
        return None
    top = " ".join(_vn_text(c) for r in rows[:head] for c in r if c not in (None, "")).upper()
    inv = _HANDAL_XLS_INV_RE.search(top)
    if not inv:
        return None
    period = _handal_period(top)
    labels = [_vn_text(c).strip().upper() for c in rows[head]]
    feet_col, end = labels.index("FEET"), labels.index("JUMLAH")
    cont_col = next((k for k, v in enumerate(labels) if v.startswith("NO CONT")), None)
    consignee = next((_vn_text(c).strip() for r in rows[:head] for c in r
                      if re.match(r"PT\.?\s", _vn_text(c).strip().upper())), None)
    if not consignee:
        # 抬頭沒寫 PT. ("NIKOMAS GEMILANG"，2026-10-28 抽樣 "NIKE 205 ( 22 JUNI - 27 JUNI ) NN648")：
        # 用第一列的公司名稱 (不是 "…FACTORY" 引號列、TRUCKING / INVOICE 列)
        consignee = next((t for r in rows[:head] for t in (_vn_text(c).strip() for c in r)
                          if re.fullmatch(r"[A-Z][A-Z .&,]{5,}", t.upper()) and not t.startswith('"')
                          and not re.match(r"(TRUCKING|INVOICE|NO\s)", t.upper())), None)
    if not consignee:
        # 連 "NIKOMAS GEMILANG" 這種沒有 PT. 的公司名都沒寫，只有引號包住的品牌
        # 暱稱 ("ADIDAS FACTORY"、"NIKE FACTORY")：用品牌對照表補上同系列其他份
        # 帳單確認過的公司名 (使用者 2026-11-18 確認：ADIDAS FACTORY = PT.
        # GLOSTAR INDONESIA，NIKE FACTORY = NIKOMAS GEMILANG)
        brand = next((t for r in rows[:head] for t in (_vn_text(c).strip() for c in r)
                      if re.fullmatch(r'"[A-Z ]+ FACTORY"', t.upper())), None)
        if brand:
            consignee = _HANDAL_BRAND_CONSIGNEES.get(
                next((k for k in _HANDAL_BRAND_CONSIGNEES if k in brand.upper()), None))

    def label(k):
        sub = _vn_text(_vn_cell(rows[head + 1], k)).strip() if head + 1 < len(rows) else ""
        return re.sub(r"\s+", " ", f"{_vn_text(rows[head][k]).strip()} {sub}").strip()

    items, total, dates = [], None, []
    for r in rows[head + 1:]:
        # 明細列：NO POL~FEET 這段任何一欄有值就算 (2026-11-18 抽樣發現 NO 欄本身
        # 偶爾打錯，變成空白或亂碼字串如 "15221:28"；只靠 NO 欄判斷會把這種明細列
        # 誤判成合計列，導致後面的明細全部漏算)。只有這段整段空白才是合計列。
        if any(_vn_text(_vn_cell(r, c)).strip() for c in range(1, feet_col + 1)):
            feet = _vn_text(_vn_cell(r, feet_col)).strip()
            # 貨櫃欄寫車型 ("WINGBOX"、"BOX"，沒有數字) 時不是貨櫃號碼
            box = _vn_text(_vn_cell(r, cont_col)).strip() if cont_col is not None else ""
            extra = {"container_no": box if re.search(r"\d", box) else None,
                     "volume": f"1X{feet}" if re.fullmatch(r"\d{2}'?", feet) else None}
            for k in range(feet_col + 1, end):
                amount = _vn_amount(_vn_cell(r, k))
                if amount:
                    lbl = label(k)
                    # DISCOUNT 欄是從 JUMLAH 裡扣掉的折扣 (例如 "DIPOTONG 500 KARNA
                    # TERLAMBAT")，不是另外加收的費用，要記成負數才會跟 JUMLAH 對得上
                    if "DISCOUNT" in lbl.upper():
                        amount = -amount
                    items.append({"description": lbl, "amount": amount, "vat": None, **extra})
            d = _handal_tgl_date(_vn_cell(r, 1), period)
            if d is not None:
                dates.append(d)
        elif _vn_num(_vn_cell(r, end)) is not None:
            total = _vn_num(_vn_cell(r, end))                 # 各欄合計列
            break
    if not items:
        return None
    # 表上沒有發票日期：暫用最後一個裝貨日 (TGL MUAT)，年份用抬頭期間校正過
    # (見 _handal_tgl_date())
    header = {"invoice_no": inv.group(1), "supplier": "PT. HANDAL MANDIRI TRANSINDO", "consignee": consignee,
              "invoice_date": max(dates).strftime("%d %b %Y") if dates else None}
    return ({"header": header, "items": items},
            {"invoice_no": inv.group(1), "total": total, "grand_total": None, "final_total": None})


def _handal_sheets(book) -> Tuple[List[Dict], List[Dict]]:
    got = [g for g in (_handal_rekap_sheet(rows) for _, rows in book.sheets) if g]
    # 同一個 Excel 檔案裡，拖車 (TR/HT) 跟吊櫃 (HL) 是同一批貨、同一個收件公司，
    # 但抬頭的 PT. 公司名只印在第一個分頁：其他分頁抓不到就補用同檔已抓到的值。
    consignee = next((g[0]["header"]["consignee"] for g in got if g[0]["header"].get("consignee")), None)
    if consignee:
        for g in got:
            g[0]["header"].setdefault("consignee", None)
            if not g[0]["header"]["consignee"]:
                g[0]["header"]["consignee"] = consignee
    return ([g[0] for g in got] or [{"header": {}, "items": [{"description": None, "amount": None}]}],
            [g[1] for g in got])


def parse_handal(text: str) -> Dict:
    header = _handal_extract_header(text)
    items = _handal_extract_items(text)
    if not items:
        items = [{"description": None, "amount": None, "vat": None}]
    return {"header": header, "items": items}


def _handal_extract_total(text: str):
    # 金額大寫比數字可靠：OCR 漏掉總額那行時，金額前一行是最後一筆費用
    words = _handal_words_total(text)
    if words is not None:
        return words
    m = _HANDAL_TOTAL_RE.search(text)
    return _handal_amount_to_int(m.group(1)) if m else None


register_supplier(
    "HANDAL", "PT. Handal Mandiri Transindo", detect_handal, parse_handal,
    multi_page=True, force_ocr=True,
    extract_total=_handal_extract_total,
    sheet_parse=lambda book: _handal_sheets(book)[0], sheet_totals=lambda book: _handal_sheets(book)[1],
)


# ---------------------------------------------------------------------------
# 供應商 21：PT. PUTRA SEJAHTERA SENTOSA
# ---------------------------------------------------------------------------
# multi_page：一份 PDF 裡塞了好幾張各自獨立的發票，一頁一張 (每頁都有自己
# 的 Invoice No./Date，跟 HYPER MEGA/YJE_TATA 同一種型態)。
#
# 這家供應商有 PPN (加值稅，1,1% 的印花稅率寫法) 跟 PPH (預扣所得稅) 兩種
# 稅金欄位，各自獨立一列 (VAT 呈現方式分類第 2 種「獨立一列稅金」，見
# add-invoice-supplier skill)，描述照抄 PDF 原文標籤 (例如 "PPN 1,1 %"、
# "PPH 2%"，百分比用 regex 動態抓出來，不要寫死)：
#   - "PPN x %"：一般加值稅，要『加』進含稅總額 (GRAND TOTAL = DPP + PPN)。
#   - "PPH x%"：預扣所得稅，是由付款方代扣、要從含稅總額『扣』掉才等於
#     實付金額 (TOTAL YANG DIBAYAR = GRAND TOTAL - PPH)，不是加總的稅金，
#     所以用 register_supplier() 的 deduction_prefixes=("PPH",) 標記，稽核
#     含稅總額時才不會被誤算進去 (見 extract_utils_streamlit.py 的
#     audit_invoice_totals() 說明)。
#
# 三段式金額查核機制 (使用者明確要求)：
#   1. DPP (未稅小計) + PPN = GRAND TOTAL           -> extract_total/extract_grand_total
#   2. GRAND TOTAL - PPH 2% = TOTAL YANG DIBAYAR     -> extract_final_total + deduction_prefixes
# ---------------------------------------------------------------------------

def detect_putra_sejahtera_sentosa(text: str) -> bool:
    return "PUTRA SEJAHTERA SENTOSA" in text.upper()


def _pss_clean_amount(text: Optional[str]) -> Optional[int]:
    if not text:
        return None
    cleaned = text.replace(",", "").strip()
    return int(cleaned) if cleaned.isdigit() else None


def _pss_format_date(day, month, year) -> Optional[str]:
    """正確答案 Excel 的 INVOICE DATE 欄位是純文字 'DD/MM/YYYY'
    (不是 Excel 日期型別，跟大多數供應商統一轉成的 'DD Mon YYYY' 不同)，
    所以這家供應商要輸出一樣的純文字格式才會比對相符，不要套用共用的
    _format_date_en()。"""
    try:
        day_i, month_i, year_i = int(day), int(month), int(year)
    except (TypeError, ValueError):
        return None
    return f"{day_i:02d}/{month_i:02d}/{year_i}"


def _pss_clean_description(desc: Optional[str]) -> Optional[str]:
    """右括號前的空白 (例如 'ADIDAS )' vs 'ADIDAS)') 不要統一清掉——
    不同月份的正確答案 Excel 對這個空白的要求不一致，有時跟 PDF 原文
    一樣有空白、有時沒有，沒有通用規則可以判斷，所以照抄 PDF 原文最準。
    這個函式保留只是為了未來若發現某一批帳單真的需要清理空白時可以用。
    """
    return desc


def parse_putra_sejahtera_sentosa(text: str) -> Dict:
    """注意：這是 multi_page 供應商，text 是『一頁』的文字 (每頁各自是一張
    獨立發票)，呼叫端 (_parse_multi_page_pdf()) 只會對通過
    detect_putra_sejahtera_sentosa() 的頁面呼叫這個函式。
    """
    header: Dict[str, Optional[str]] = {
        "order_no": None, "arrive_date": None, "onboard_date": None,
        "bl_no": None, "mbl_no": None, "port_of_loading": None,
        "port_of_discharge": None, "volume": None, "vessel": None,
        "container_no": None, "shipper": None,
    }

    header["invoice_no"] = _search(r"Invoice\s*No\.?\s*:\s*(\S+)", text)

    date_m = re.search(r"\bDate\s*:\s*(\d{1,2})/(\d{1,2})/(\d{4})", text)
    header["invoice_date"] = (
        _pss_format_date(date_m.group(1), date_m.group(2), date_m.group(3))
        if date_m else None
    )
    if not header["invoice_date"]:
        # 抬頭的 Date 讀不到時，改抓右下角簽署日期 "JAKARTA, 11 AGUSTUS 2026"
        # (使用者提示)
        sign_m = re.search(r"JAKARTA,\s*(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})", text, re.IGNORECASE)
        month = INDO_MONTHS.get(sign_m.group(2).lower()) if sign_m else None
        if month:
            header["invoice_date"] = _pss_format_date(sign_m.group(1), month, sign_m.group(3))

    header["supplier"] = _search(r"(?i)^\s*(PT\.\s*PUTRA SEJAHTERA SENTOSA)", text)
    # 抬頭的 "TO : PT. XXX (ADIDAS ADCI) Invoice No. : ..." 後面括號裡的
    # 品牌/專案註記不是集團公司名稱的一部分，正確答案 Excel 裡的
    # CONSIGNEE 欄位不含這個括號，擷取時要在遇到 "(" 或 "Invoice No" 就停。
    header["consignee"] = _search(
        r"\bTO\s*:\s*(.+?)(?:\s*\(|\s+Invoice\s*No)", text
    )

    items: List[Dict] = []

    desc_m = re.search(r"(JASA TRANSPORTASI\s*\([^\n]*?\))", text)
    amount_m = re.search(r"TOTAL BIAYA TRUCKING\s+([\d,]+)", text)
    if desc_m or amount_m:
        items.append({
            "description": (
                _pss_clean_description(desc_m.group(1).strip()) if desc_m else None
            ),
            "amount": _pss_clean_amount(amount_m.group(1)) if amount_m else None,
            "vat": None,
        })

    # 代墊/報銷費用 (Non DPP 的部分，不列入 PPN 計稅基礎)：有些月份的
    # 帳單會多一筆 "TOTAL BIAYA REIMBURSEMENT"，金額是 0 時代表這張帳單
    # 沒有這筆費用，正確答案 Excel 也不會有這一列，所以只在金額 > 0 時
    # 才加進 items。
    reimb_m = re.search(r"TOTAL BIAYA REIMBURSEMENT\s+([\d,]+)", text)
    reimb_amount = _pss_clean_amount(reimb_m.group(1)) if reimb_m else None
    if reimb_amount:
        items.append({
            "description": "TOTAL BIAYA REIMBURSEMENT",
            "amount": reimb_amount,
            "vat": None,
        })

    # 其他費用合計行，例如 "TOTAL BIAYA LAINNYA ` 1,785,000 1,785,000"、
    # "TOTAL BIAYA KETERLAMBATAN Rp. 5,000,000" (名稱後面可能夾 "`"、"Rp.")；
    # 金額 > 0 才列 (使用者 2026-10 樣本)
    for m in re.finditer(r"(?m)^(TOTAL BIAYA (?!TRUCKING|REIMBURSEMENT)[A-Z ]+?)\s+[`'\s]*"
                         r"(?:Rp\.?\s*)?([\d,]+)", text):
        amount = _pss_clean_amount(m.group(2))
        if amount:
            items.append({"description": m.group(1).strip(), "amount": amount, "vat": None})

    # PPN (加值稅)：描述照抄 PDF 原文的 "PPN x %" 標籤，百分比動態抓出來。
    ppn_m = re.search(r"\bPPN\s+(\d[\d,]*\s*%)\s+([\d,]+)", text)
    if ppn_m:
        items.append({
            "description": f"PPN {ppn_m.group(1).strip()}",
            "amount": None,
            "vat": _pss_clean_amount(ppn_m.group(2)),
        })

    # PPH (預扣所得稅)：描述照抄 PDF 原文的 "PPH x%" 標籤。這一筆的 vat
    # 在稽核含稅總額時會被 deduction_prefixes=("PPH",) 排除、改去稽核
    # 「實付金額」(GRAND TOTAL - PPH)，不是加進 GRAND TOTAL 的稅金。
    pph_m = re.search(r"\bPPH\s+(\d[\d,]*\s*%)\s+([\d,]+)", text)
    if pph_m:
        items.append({
            "description": f"PPH {pph_m.group(1).strip()}",
            "amount": None,
            "vat": _pss_clean_amount(pph_m.group(2)),
        })

    if not items:
        items = [{"description": None, "amount": None, "vat": None}]

    return {"header": header, "items": items}


def _pss_extract_dpp(text: str) -> Optional[int]:
    """未稅總額，稽核第 1 段 (未稅總額 + PPN = GRAND TOTAL) 用。

    DPP (Dasar Pengenaan Pajak) 是「需要課 PPN 稅的那一部分」未稅金額，
    對應 items 裡的 TOTAL BIAYA TRUCKING；如果這張帳單還有一筆
    "Non DPP"（不課稅的代墊/報銷費用，對應 TOTAL BIAYA REIMBURSEMENT），
    兩者加起來才是完整的「未稅總額」，才會等於 items 裡 amount 的加總
    (TRUCKING + REIMBURSEMENT)。沒有 Non DPP 那筆費用時，Non DPP 本身
    就是 0，加總等於 DPP 本身，不影響舊有行為。"""
    dpp_m = re.search(r"\bDPP\s+([\d,]+)", text)
    if not dpp_m:
        return None
    dpp = _pss_clean_amount(dpp_m.group(1))
    if dpp is None:
        return None
    non_dpp_m = re.search(r"\bNon DPP\s+([\d,]+)", text)
    non_dpp = _pss_clean_amount(non_dpp_m.group(1)) if non_dpp_m else None
    return dpp + (non_dpp or 0)


def _pss_extract_grand_total(text: str) -> Optional[int]:
    """含稅總額，稽核第 1 段 (DPP + PPN = GRAND TOTAL) 用。延遲費這類沒有
    GRAND TOTAL 的帳單，改用 "TOTAL Rp. 5,000,000"。"""
    m = (re.search(r"GRAND TOTAL\s+([\d,]+)", text)
         or re.search(r"(?<!BIAYA )\bTOTAL\s+Rp\.?\s*([\d,]+)", text))
    return _pss_clean_amount(m.group(1)) if m else None


def _pss_extract_total_paid(text: str) -> Optional[int]:
    """實付金額 (TOTAL YANG DIBAYAR)，稽核第 2 段：
    GRAND TOTAL - PPH = TOTAL YANG DIBAYAR 用。"""
    m = re.search(r"TOTAL YANG DIBAYAR\s+([\d,]+)", text)
    return _pss_clean_amount(m.group(1)) if m else None


# --- PUTRA Excel 帳單 (使用者 2026-10-28：REKAP TAGIHAN 要當帳單擷取) ----------
# 兩種版面，每張顯示中的工作表是一張發票：
#   1. REKAP TAGIHAN (REKAPITULASI BIAYA)：每列一趟車，費用欄用代號列 A.~G. 標示
#      (A~F 課 PPN、G = LOLO NON-DPP)，H. = JUMLAH。表尾 DPP / PPN / Non DPP /
#      GRAND TOTAL / PPH 23 / TOTAL YANG DITAGIHKAN。發票號碼在抬頭 "NO. INV : PSS-…"
#      (ADIDAS 2025-01 抬頭有兩個 NO. INV，上一張的沒刪，取最後一個)。
#   2. INVOICE (跟 PDF 發票同格式)：工作表轉成文字，沿用 PDF 的擷取與三段稽核。
# 同一張發票 PDF 也有時，資料庫依「供應商 + 發票號碼」只留一份。
_PSS_SUPPLIER = "PT. PUTRA SEJAHTERA SENTOSA"


def _pss_cell_text(value) -> str:
    """儲存格 -> PDF 文字寫法：整數金額加千分位 (153490000.0 -> 153,490,000)。"""
    if isinstance(value, float) and abs(value - round(value)) < 0.01:
        value = int(round(value))
    if isinstance(value, int) and not isinstance(value, bool):
        return f"{value:,}"
    if isinstance(value, (datetime.date, datetime.datetime)):
        return value.strftime("%d/%m/%Y")
    return re.sub(r"\s+", " ", str(value)).strip()


def _pss_sheet_as_text(rows: List[list]) -> str:
    return "\n".join("  ".join(t for t in (_pss_cell_text(c) for c in r if c not in (None, "")) if t)
                     for r in rows)


def _pss_rekap_sheet(rows: List[list]) -> Optional[Tuple[Dict, Dict]]:
    """REKAP TAGIHAN 一張工作表 -> (發票, 合計)；不是這個版面回傳 None。"""
    head = next((i for i, r in enumerate(rows[:15])
                 if {"TANGGAL", "TRUCKING"} <= {_vn_text(c).strip().upper() for c in r}), None)
    if head is None:
        return None
    letters = next((i for i in range(head + 1, min(head + 4, len(rows)))
                    if sum(bool(re.fullmatch(r"[A-H]\.?", _vn_text(c).strip())) for c in rows[i]) >= 3), None)
    if letters is None:
        return None
    code = {k: _vn_text(c).strip().rstrip(".") for k, c in enumerate(rows[letters])
            if re.fullmatch(r"[A-H]\.?", _vn_text(c).strip())}
    labels = [_vn_text(c).strip().upper() for c in rows[head]]
    # JUMLAH 欄是每列的小計 (= 各費用欄加總)，不是費用項目：不當成品項，只當合計欄
    jumlah_col = labels.index("JUMLAH") if "JUMLAH" in labels else None
    sum_col = next((k for k, v in code.items() if v == "H"), jumlah_col)
    # 費用欄 = 第一個字母欄到合計欄之間的所有欄 (有的欄沒印字母，例如 SEPT 1386 的 BONGKAR GLORIUS，
    # 但它的金額有計入 JUMLAH)
    first_fee = min(code) if code else 0
    last_fee = sum_col if sum_col is not None else max(code, default=0) + 1
    # FEET (貨櫃尺寸 20' / 40') 與 CONTAINER 是貨櫃資訊，不是費用項目
    non_fee = {labels.index(h) for h in ("JUMLAH", "FEET", "CONTAINER") if h in labels}
    fee_cols = [k for k in range(first_fee, last_fee) if k not in non_fee]

    def label(k):
        parts = [_vn_text(_vn_cell(rows[i], k)).strip() for i in range(head, letters)]
        return re.sub(r"\s+", " ", " ".join(p for p in parts if p))

    container_col = labels.index("CONTAINER") if "CONTAINER" in labels else None
    feet_col = labels.index("FEET") if "FEET" in labels else None
    top = " ".join(_vn_text(c) for r in rows[:head] for c in r if c not in (None, ""))
    inv = re.findall(r"NO\.\s*INV\s*:\s*(\S+)", top)
    consignee = next((re.sub(r"\s*-\s*FCL.*$", "", _vn_text(c).strip()) for r in rows[:head] for c in r
                      if _vn_text(c).strip().upper().startswith("PT.") and "PUTRA" not in _vn_text(c).upper()), None)
    header = {"invoice_no": inv[-1] if inv else None, "supplier": _PSS_SUPPLIER, "consignee": consignee,
              "invoice_date": None}
    items: List[Dict] = []
    # net_tolerance：未稅合計的容許誤差 (±5 IDR)，帳單合計因進位差幾元不算錯誤 (使用者 2026-10-31 確認)
    totals = {"invoice_no": header["invoice_no"], "total": None, "grand_total": None, "final_total": None,
              "net_tolerance": 5}
    dpp_val = non_dpp_val = None
    for r in rows[letters + 1:]:
        first = _vn_text(_vn_cell(r, 0)).strip()
        nums = [x for x in (_vn_num(c) for c in r) if x is not None]
        # 明細列：NO 欄是序號，或 TANGGAL 欄是日期 (有的列 NO 欄空白，例如 SEPT 1386)
        is_detail = _vn_num(_vn_cell(r, 0)) is not None or \
            re.match(r"\d{4}-\d{2}-\d{2}", _vn_text(_vn_cell(r, 1)).strip()) is not None
        if is_detail:
            box = _vn_text(_vn_cell(r, container_col)).strip() if container_col is not None else ""
            feet = _vn_text(_vn_cell(r, feet_col)).strip() if feet_col is not None else ""
            extra = {"container_no": box if box and box.upper() != "BOX" else None,
                     "volume": f"1X{feet}" if re.fullmatch(r"\d{2}'?", feet) else None}
            for k in fee_cols:
                amount = _vn_amount(_vn_cell(r, k))
                if amount:
                    items.append({"description": label(k), "amount": amount, "vat": None, **extra})
        elif not first and sum_col is not None and totals["total"] is None and nums:
            totals["total"] = _vn_num(_vn_cell(r, sum_col))   # 各欄合計列：JUMLAH = 全部費用
        elif nums:
            text = first.upper()
            # 表尾標籤列的金額一律印在 H 欄 (跟每列 JUMLAH 同一欄)：直接用
            # sum_col 取值，不要用「這一列最後一個數字」(nums[-1])——有的月份
            # 這一列右側會多出跟費用無關的雜訊數字 (例如簽名日期旁殘留的單據
            # 編號)，取最後一個數字會抓錯 (使用者 2025-11 ASICS 1867 樣本：
            # DPP 列最後一個數字其實是 "80500617707" 這種不相關殘留值)。
            col_value = _vn_num(_vn_cell(r, sum_col)) if sum_col is not None else None
            value = col_value if col_value is not None else nums[-1]
            m = re.search(r"PPN\s*(\d[\d,]*)\s*%", text)
            if m:
                items.append({"description": f"PPN {m.group(1)} %", "amount": None, "vat": round(value, 2)})
            m = re.search(r"PPH\s*(?:\d+\s*,\s*)?(\d[\d,]*)\s*%", text)
            if m:
                # Excel 帳單的 PPH 23 是代扣稅，要從含稅總額扣掉：存成負數 (使用者 2026-10-31 確認)
                items.append({"description": f"PPH {m.group(1)}%", "amount": None, "vat": -round(value, 2)})
            if "GRAND TOTAL" in text:
                totals["grand_total"] = value
            elif "TOTAL YANG DITAGIH" in text or "TOTAL YANG DIBAYAR" in text:
                totals["final_total"] = value
            # 表尾標籤列 "1. DPP (A,B,C,D,E,F)" 或 "1. HARGA JUAL (A,B,C,D,E,F)"
            # / "3. Non DPP (G)"：這是 Excel 本身用 SUM 公式算出來的未稅小計，
            # 比各欄合計列的 JUMLAH (H) 更可靠——原帳單偶爾在個別明細列漏加
            # TRUCKING (A) 到 JUMLAH，但這個標籤列是對 A~F 整欄 SUM，不受單列
            # 漏算影響 (使用者 2026-11-13 ASICS 1079 樣本：JUMLAH 合計列比
            # DPP+NonDPP 少 3,420,000)。
            # 有些月份 (PPN 12% 新制「Nilai Lain」版面) 把這一列改標成
            # "HARGA JUAL (A,B,C,D,E,F)"，下面另外多一列 "DPP (No,1 x 10%)"
            # 只是計稅用的中間值 (= HARGA JUAL 的 10%，不是真正未稅總額)。
            # 用「標籤後面有沒有括號列出 A~F 這些欄位字母」判斷才是真正的未稅
            # 小計，不要只認 "DPP" 這個字——"DPP (No,1 x 10%)" 這種計稅中間列
            # 不可當成未稅總額 (使用者 2026-11-20 PUTRA_SEJAHTERA_SENTOSA
            # 樣本：誤抓這列造成 ADIDAS/ASICS JAN 2025 帳單判定「低」)。
            if re.search(r"\bNON\s*DPP\b", text):
                non_dpp_val = value
            elif re.search(r"\(\s*[A-Z](?:\s*,\s*[A-Z]){1,}\s*\)", text):
                dpp_val = value
        sign = re.search(r"JAKARTA\s*,\s*(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})",
                         " ".join(_vn_text(c) for c in r if c not in (None, "")), re.I)
        if sign and INDO_MONTHS.get(sign.group(2).lower()):
            header["invoice_date"] = _pss_format_date(sign.group(1), INDO_MONTHS[sign.group(2).lower()],
                                                      sign.group(3))
        # 簽名行是 "JAKARTA, 24/11/2025" (DD/MM/YYYY)
        slash = re.search(r"JAKARTA\s*,\s*(\d{1,2})/(\d{1,2})/(\d{4})",
                          " ".join(_vn_text(c) for c in r if c not in (None, "")), re.I)
        if slash and header["invoice_date"] is None:
            header["invoice_date"] = _pss_format_date(slash.group(1), slash.group(2), slash.group(3))
    # 簽名行只寫 "JAKARTA,"，日期印在下面幾列的 P 欄日期格 (例如 SAP 0053、0102)
    if header["invoice_date"] is None:
        for i, r in enumerate(rows):
            if not any(k >= 13 and "JAKARTA" in _vn_text(c).upper() for k, c in enumerate(r)):
                continue
            cell = next((c for j in range(i, min(i + 3, len(rows))) for c in rows[j]
                         if isinstance(c, (datetime.date, datetime.datetime))), None)
            if cell is not None:
                header["invoice_date"] = _pss_format_date(cell.day, cell.month, cell.year)
                break
    if dpp_val is not None:
        totals["total"] = dpp_val + (non_dpp_val or 0)
    return {"header": header, "items": items or [{"description": None, "amount": None, "vat": None}]}, totals


def _pss_sheets(book) -> Tuple[List[Dict], List[Dict]]:
    docs, totals = [], []
    for name, rows in book.sheets:
        rekap = _pss_rekap_sheet(rows)
        if rekap:
            docs.append(rekap[0])
            totals.append(rekap[1])
            continue
        text = _pss_sheet_as_text(rows)
        if not re.search(r"Invoice\s*No", text, re.I) or "TOTAL BIAYA" not in text.upper():
            continue
        doc = parse_putra_sejahtera_sentosa(text)
        doc["header"]["supplier"] = doc["header"].get("supplier") or _PSS_SUPPLIER
        docs.append(doc)
        totals.append({"invoice_no": doc["header"].get("invoice_no"), "total": _pss_extract_dpp(text),
                       "grand_total": _pss_extract_grand_total(text),
                       "final_total": _pss_extract_total_paid(text)})
    return docs or [{"header": {}, "items": [{"description": None, "amount": None}]}], totals


register_supplier(
    "PUTRA_SEJAHTERA_SENTOSA", "PT. Putra Sejahtera Sentosa",
    detect_putra_sejahtera_sentosa, parse_putra_sejahtera_sentosa,
    multi_page=True,
    extract_total=_pss_extract_dpp,
    extract_grand_total=_pss_extract_grand_total,
    extract_final_total=_pss_extract_total_paid,
    deduction_prefixes=("PPH",),
    sheet_parse=lambda book: _pss_sheets(book)[0], sheet_totals=lambda book: _pss_sheets(book)[1],
)




# ===========================================================================
# 供應商 ID08：OPL (ORIENTAL POWER LOGISTICS，廠商代號 100004377)
# ===========================================================================
# 印尼端由 PT. NCL INTER LOGISTIK INDONESIA 開立 "SALES REIMBURSEMENT"
# (CUSTOMER CODE : ORIPOLO02 = Oriental Power)。版面左右兩欄並排，每個欄位
# 抓到下一個已知標籤就停：
#   INV NO. / INV DATE (17/Sep/2026) / YOUR REF (= Order No.，使用者提示)
#   SHIPPER / CONSIGNEE / AWB/BL NO. / MAWB/OBL NO. / POL / POD / VESSEL
#   ATD (開船日) / ETA (到達日) / CONTAINER NO / 20'/40'/45' : 1 / 0 / 0 (材積 1X20G)
# 費用明細：DESCRIPTION QTY UNIT RATE CUR EX-RATE VAT AMOUNT，VAT 欄是稅率
# (0%)，每筆稅額 = 金額 × 稅率；合計區 SUB TOTAL / VAT / TOTAL : IDR 做勾稽。

def detect_opl(text: str) -> bool:
    """印尼當地帳單 (PT. NCL INTER LOGISTIK INDONESIA 開立，OPL 在印尼的代理)。
    同一家也會附提單 (B/L) 文件，上面也有 NCL 名稱但不是請款單，所以
    要同時有 "INV NO." 才算。OPL 美金 Debit Note 不在這裡，見 detect_opl_usd()。"""
    upper = text.upper()
    return "NCL INTER LOGISTIK" in upper and re.search(r"\bINV\s*NO\.", upper) is not None


def detect_opl_usd(text: str) -> bool:
    """OPL 美金 Debit Note (台灣曜捷運通開立，不是印尼當地帳單)，供應商 OPL_USD。"""
    # 柬埔寨 KH01 帳單偶爾會附一張 ORIENTAL POWER LOGISTICS (台灣曜捷) 開的分包
    # 發票當附件頁，不代表這份 PDF 本身是 OPL 帳單 (2026-12-09 SE26090200008.pdf
    # 誤判)。KH01 自己的稅籙號碼一定會出現在它自己的帳單頁，用它排除；不要改
    # KH01 的擷取規則，這裡只是避免 OPL_USD 搶著認。
    if "L001-103007369" in text:
        return False
    upper = text.upper()
    # Dest 是緬甸 (YANGON, MYANMAR) 的 OUTBOUND INVOICE 歸獨立供應商 MM02
    # (suppliers_myanmar_streamlit.py，2026-12-10)，不要搶著認；不要改 MM02
    # 的擷取規則，這裡只是避免 OPL_USD 搶著認。
    if "MYANMAR" in upper:
        return False
    # Dest 是孟加拉 (CHATTOGRAM, BANGLADESH／PAYER 寶成孟加拉 TBAPOH00) 的
    # OUTBOUND DEBIT NOTE/INVOICE 歸獨立供應商 BD05_OPL_USD
    # (suppliers_bangladesh_streamlit.py，2026-12-26)，不要搶著認；不要改
    # BD05_OPL_USD 的擷取規則，這裡只是避免 OPL_USD 搶著認。
    if "BANGLADESH" in upper or "TBAPOH" in upper:
        return False
    # 掃描的空運 INVOICE ("OLCCGK251026")：預設 OCR 漏讀 FILE NO，會被誤認成 ORIENTAL_MULTIMODAL。
    # 有公司名稱 + INVOICE/DEBIT NOTE 標題 + HB/L 就算；擷取時 _opl_pages 會重新 OCR
    scanned_dn = re.search(r"ORIENTAL\s*POWER\s*LOGISTICS", upper) and re.search(r"[HAUB]B/L", upper) \
        and re.search(r"(?m)^\W*(?:OUTBOUND\s+)?(?:INVOICE|DEBIT\s+NOTE)\W*$", upper)
    return _is_opl_dn(text) or bool(scanned_dn)


# --- OPL 美金 Debit Note (使用者 2026-10-28：OPL 就是曜捷運通，"OUTBOUND DN" 就是
# OPL 美金 Debit Note) ---------------------------------------------------------------
# 台灣曜捷運通開的 "OUTBOUND INVOICE" / "OUTBOUND DEBIT NOTE"，金額是美金。抬頭的
# 公司名稱每個字重複 4 次 (粗體疊印)，不用。欄位：DATE (MM/DD/YYYY，有些沒有)、
# S/O#、FILE NO、HB/L、ON BOARD、POL、Dest、CNEE、VSL/VOY/LINE、(CBM)/(KGS)、CNTR NO。
# 明細：ITEM NAME QUANTITY UNIT PRICE AMT COLLECT AMT ("SEA FREIGHT 2.877 CBM USD 36.00
# 103.57 US$ 103.57"、數量可能寫 "MINI")，合計 "TOTAL: US$ 487.58" 或只有 "US$ 259.95"。
# 供應商名稱固定 _OPL_DN_SUPPLIER：資料庫用它判斷幣別是 USD (SUPPLIER_CURRENCY)。
_OPL_DN_SUPPLIER = "ORIENTAL POWER LOGISTICS CO., LTD"
_OPL_DN_ITEM_RE = re.compile(
    # 數量："2.877 CBM"、"1 SET"、"MINI"、整櫃 "1X20'GP"
    r"^(?P<desc>[A-Z][A-Z0-9/&().\- ]*?)\s+(?:[\d.,]+\s+[A-Z]+|MINI|\d+X\d{2}'?[A-Z]{0,2})\s+USD\s+[\d,.]+\s+"
    r"(?P<amount>[\d,.]+)\s+US\$\s*[\d,.]+\s*$")

# 整張帳單只有一筆整櫃包乾費用、品名欄空白 (直接從櫃型開頭，"SPOE2505038")：
# "1X20'GP US$ 830.00 830.00 PT. POU YUEN IND US$ 830.00"
_OPL_BLANK_DESC_ITEM_RE = re.compile(
    r"^(?P<qty>\d+X\d{2}'?[A-Z]{0,2}|MINI)\s+U[S$]{1,2}\s*[\d,.]+\s+(?P<amount>[\d,.]+)\s+\S.*\S\s+"
    r"[UN][ST]\$\s*[\d,.]+\s*$")


def _is_opl_dn(text: str) -> bool:
    upper = text.upper()
    # 掃描檔 OCR 偶爾把 FILE NO 讀成 PILE NO。空運帳單 (AT- 開頭的 FILE NO，2026-10-29 OPL
    # 資料夾 "AASZX2509417 (PT.NIKOMAS SZX 2ND).pdf") 抬頭只寫 "INVOICE"，要有公司名稱才算
    # 標題讀成亂碼時 ("JKTHCSE2601010H")，有 S/O# 欄也算；HB/L 會讀成 AB/L ("SPOE2509124…")、
    # UB/L ("HKGJKT25090024")、BB/L ("HKGJKT25110676")
    # OCR 也會把 DEBIT 讀成 "DEB iT"、S/O# 讀成 "5/O#" ("OLJKT2509010")
    # INVOICE 中間多讀出一個字母 ("INVOILCE")、S/O# 的 O 讀成數字 0 ("S/0#")
    # ("HKGJKT25030197")
    title = re.search(r"OUTBOUND\s+(?:INVOI.?CE|DEB\s?IT\s+NOTE)", upper) or re.search(r"[S5]/[O0]#", upper) or (
        re.search(r"(?m)^\s*INVOICE\s*$", upper) and "ORIENTAL POWER" in upper)
    return bool(title) and re.search(r"[FP]ILE NO", upper) is not None \
        and re.search(r"[HAUB]B/L", upper) is not None


def _opl_dn_total(text: str) -> Optional[float]:
    # 掃描檔 OCR 會多讀出 "=" / ":" ("US$ =: 1,320.00")，或在前面多讀出雜訊 ("- 7 US$ 639.20")。
    # 掃描檔有時把右邊的 PREPAID AMT 欄拆成一行一個 "US$ 435.00"，總額在最後 ("KHHJKT2511640")
    # 總額前面也會多一個 "."、"—-" 或雜字 ("a US$  . 357.75"、"HKGJKT25080662"；"US$ —- 176.00")
    # 小數點後也可能多一個空白 ("US$ 658 . 32"，"HKGJKT25030047")
    # 文字版有些版型合計行是 "TOTAL: US$ 678.84 NT$ 22,343" (美金後面還接新台幣換算，
    # "520825 (PT. NIKOMAS GOA 2ND)"、"SPOE2505046")：美金數字後面容許再接一段 NT$ 金額
    # 千分位逗號後面偶爾多讀出一個空白 ("US$ = -3, 982.68"，"SHKJKT25040021A-K"；
    # "US$ 5, 558. 00"，"SHKJKT25100703A-N")
    # US$ 後面偶爾多讀出「«」雜訊符號 ("«US$ «5,371.97"，"SHKJKT25100500A-P")
    # 總額後面偶爾多讀出一個句點 ("US$ 7,337.32."，"HKGJKT2503196A")
    found = re.findall(r"(?m)^[^A-Za-z\n]{0,8}?(?:[a-z]{1,2}\s+){0,2}(?:TOTAL\s*:\s*)?US\$\s*[=:.\s\-—~«»]*?\s*"
                       r"(\d+(?:\s*[,.]\s*\d+)*)\.?\s*(?:NT\$\s*[\d,.]+)?\s*$",
                       text)
    if not found:
        # 合計行被其他文字黐成一行 ("--BBAANNKK DDEETTAAIILLSS:: US$ 987.60"，"OLJKT2507006"：
        # Remark 的 "BANK DETAILS" 跟合計行版面重疊)：退而求其次，找「整行只有一個 US$」且
        # 結尾是乾淨數字的那一行 (明細列通常有兩個 US$：UNIT PRICE 跟 PREPAID AMT，不會誤判；
        # 但單價是 HKD 的明細列只有一個 US$ ("HKGJKT24120372A" 的 PARKING FEE 用 HKD 計價)，
        # 要排除明細列常見的單位字樣，不然會把某一筆費用誤判成總額)
        # ⚠️ 單位字樣本身也會被 OCR 讀錯 (使用者 2026-11-23 抽查 "HKGJKT25030603A"："1 SET
        # HKD" 讀成 "1 SEE HK)"，"SET"/"HKD" 兩個關鍵字都認不出來，單位排除失效，誤把這筆
        # 費用當總額)：改認 PAYER 欄「PT.」這個字樣——每一筆明細都有 PAYER 公司名稱 (PT.
        # NIKOMAS/PT. POU YUEN/...)，真正的總額行不會有，比單位字樣可靠，兩個條件都要排除。
        for line in reversed(text.splitlines()):
            if line.count("US$") == 1 and "PT." not in line.upper() \
                    and not re.search(r"\b(?:SET|KGS|CBM|USD|HKD|CIN)\b", line.upper()):
                m = re.search(r"US\$\s*[=:.\s\-—~«»]*?\s*(\d+(?:\s*[,.]\s*\d+)*)\.?\s*$", line)
                if m:
                    found = [m.group(1)]
                    break
    if not found:
        # 連「US$」三個字都認不出來時 (整行雜訊蓋過頭，"JKTHCSE2509041A" 的
        # "ere, vllS$ 7,076.39" 完全沒有可比對的 "US$" 字樣)：這一行固定印在
        # "Remark: -BANK DETAILS" 正上方，退而求其次抓這一行結尾那組乾淨的金額數字。
        lines = text.splitlines()
        for i, line in enumerate(lines):
            if i and re.match(r"\s*Remark\s*:", line, re.IGNORECASE):
                m = re.search(r"(\d{1,3}(?:,\s?\d{3})*\.\d{2})\.?\s*$", lines[i - 1])
                if m:
                    found = [m.group(1)]
                break
    # 小數點前後多空白
    return _opl_amount(re.sub(r"\s", "", found[-1])) if found else None


# --- OPL 美金 Debit Note 掃描檔 (2026-10-29 OPL 資料夾 "HKGJKT25110203(NIKOMAS HKG 62ND).pdf"
# 等約 800 份：第 1 頁 DN 掃描、第 2 頁提單) -----------------------------------------------
# 明細欄位：ITEM NAME QUANTITY UNIT PRICE AMT PAYER PREPAID AMT。預設 OCR 會被表頭下的虛線
# (掃描歪了約 0.5 度) 干擾，第一列 O/F 讀成亂碼；先轉正、擦掉橫線，再用 600 dpi + psm 4
# (400 dpi 會把 HB/L 的 HKGJKT 讀成 HRGJKT、FILE NO 讀成 PILE NO)。明細對不上總額時改用
# 500 dpi 黑白再讀一次。
_OPL_SCAN_DPI = 600
_OPL_SCAN_ITEM_RE = re.compile(
    # 費用名稱 + 數量 ("1X40'HQ"、"1x20'GP"、"3.570 CBM"、"1 SET"、"2 SHPT"、"MINI"；OCR 會把
    # "1 SET" 讀成 "| SET"/"1 SEI"、"2 SHPT" 讀成 "2. SHPT")，後面接 US$ 單價、AMT、PAYER、
    # PREPAID/COLLECT AMT
    # 名稱和數量之間會多讀出 "—-"、"~=—"、"_" ("O/F —-1X20'GP"、"SE25091000010")
    # 行首也會多讀出 "— "、"~ "、"“" ("OLJKT2511021" 的 "— DOC-POD")
    r"^[|.\s\-—–~“\"'_«‘;:\\]*(?P<desc>[A-Z0-9]\S*(?:\s+\S+)*?)[\s.,\-—–~=_'‘]+"
    # 也會把 "2X40'HQ" 讀成 "2440 'HQ"、"5BLS"/"4BLS"/"10BLS" 讀成 "SBLS"/"S5BLS"/"ABLS"/"LOBLS"、
    # "1 SET" 讀成 "{ SET"/"1s SET"/"lL SET"、MINI 讀成 "MINT"/"MINTI"/"MINI]"、"KGS USD" 黏成 "KGSUSD"
    # "7X40'HQ" 讀成 "TX40'HQ"/"7K40'HQ" ("XM25100326")
    # 數字和引號之間多一個空白 ("1X20 'GP"，"HKGJKT24120372A")：引號前容許一個空白，
    # 跟下面 "2440 'HQ" 那個 alt 一樣容許，否則幣別 (HKD) 判斷會被漏掉的 "'GP" 卡住
    # 整櫃數量開頭的 "1" 讀成方括號、引號前多一個空白、單引號讀成雙引號 ("[X40 \"HQ"，"VN25E1784")
    r"(?P<qty>\d+\s*[Xx]\s*\d{2}\s?'?\S*|\d+\s*4\s*\d{2}\s?'\S*|[\dTIl\[{(]?[XxK]\d{2}\s?['\"]?\S*|[\d.,]+\s*KGS(?=USD)"
    # 單位後面偶爾直接接句點才接空白 ("180 CIN." 是 "180 CTN" 的 OCR 誤讀，"HKGJKT24120372A"
    # 的 "TRUCK CHARGE (PAXAR) 180 CIN. USD …")：但不可讓 "PT." (PAYER 欄公司名稱開頭) 被
    # 誤判成單位，所以排除 "PT."；單位偶爾讀成小寫 ("1 ser"，"HKGJKT25090471A" 的
    # "CUSTOM. CLEARANCE 1 ser USD…")，大小寫都接受
    r"|S?\d[\d.,]*[a-z]?\s*(?!PT\.)[A-Za-z]{2,5}\.?"
    # "1 SET" 的 "1" 讀成大寫 "L" ("L SET"/"L SRT"，"HKGJKT25010148A"、"HKGJKT25090471A"、
    # "JKTHCSE2509041A")：原本只接受小寫 l，補大寫 L
    r"|[|iIlLt][lLI]?\s+[A-Z]{2,5}"
    # "1CNTR" 讀成 "ICNTR" ("VN25E1609"、"VN25E1682")；"1 SET" 讀成一串雜字 "=—S—s1sSSET"
    # ("JKTHCSE2509073J")：有數字、結尾是單位就算數量
    # "8 CBM" 讀成 "& CBM" ("SHKJKT25110571A")；品名本身也有 "&"，所以後面一定要接單位
    # 真正的數量括號 (例如 OCR 把 "8 CBM" 讀成 "[CBM]") 後面接的是幣別，不會是任意英文字；
    # 限定成已知單位字樣，否則會把品名續接的括號說明 (例如 "PARKING FEE (FM 1 SET HKD..."
    # 的 "(FM"、"PARKING FEE (FM PRIDE'S 2. SET HKD..." 的 "(FM" 後面接人名而非數量)
    # 誤判成數量 ("HKGJKT24120372A" 系列)
    r"|\d?[{(\[\])]\s*(?:CBM|KGS|SETS?|SHPTS?|CNTRS?)\b"
    # 羅馬數字 I/II 跟數量黏在一起 ("GATE CHARGE (ASIATAN) [1 SET..."、"PARKING FEE (ASTATAN)
    # {1 SRT..."，"HKGJKT24120372A")：括號雜訊直接接數字+單位，不像上面那組是先接單位字
    r"|[{(\[]\d\s*[A-Z]{2,5}"
    # "7BLS" 讀成 "TBLS" (7 誤讀成 T，跟上面 "7X40'HQ" 讀成 "TX40'HQ" 同一種字型混淆，
    # "SHKJKT25080703A-G" 的 "Doc-POD TBLS US 60.00 420.00")
    r"|&\s*(?:CBM|SETS?|SHPTS?|CNTRS?)(?=\s)|[LI1]?[SOA0](?:BLS?|SETS?|SHPTS?|CBM)|T(?:BLS?)|MIN[ITl1]{1,2}[\]|]?\d*"
    # "1CNTR" 讀成 "ICNTR" 之外，字母順序也會讀錯 ("ICTNR"，"VN25E1784" 的 "VGM ICTNR")
    r"|[|iIl](?:CNTR|CTNR)S?|\S*\d\S*(?:SETS?|SHPTS?|CNTRS?)"
    # 數量沒有單位 ("CUSTOM CLEARANCE-WAN 1 US$ 130.00"、"PORT SECURITY-C 4.63 US$ 1.30"，
    # 文字版 "JKTHCSE2508031A"、"JKTHCSE2508057A-G")
    r"|\d[\d.,]*(?=\s+U[S$]))"
    r"(?:\s+|(?<=KGS)(?=USD))(?P<rest>.*U[S$]{1,2}.*)$")
_OPL_SCAN_MONEY_RE = re.compile(r"(?<![\d.])(\d{1,3}(?:,\s?\d{3})*\.\d{2})(?![\d])")


def _opl_scan_item(line: str) -> Optional[Dict]:
    """掃描 DN 的一列明細。金額：AMT 欄 (倒數第 2 個金額) 跟行尾 PREPAID AMT 一樣就用它；
    不一樣時 (OCR 把其中一欄讀錯，例如 PREPAID 800.00 讀成 300.00) 用 AMT 欄，交給總額稽核把關。"""
    m = _OPL_SCAN_ITEM_RE.match(line)
    if not m:
        return None
    # OCR 會把小數點讀成兩個 ("339..23"、"140..00")
    # 千分位逗號讀成分號 ("US$1;500.00")
    rest = re.sub(r"(\d)\s?\.\.\s?(\d)", r"\1.\2", m.group("rest"))
    rest = re.sub(r"(\d);(\d{3}\.)", r"\1,\2", rest)
    # 小數點漏讀成空白 ("USD 39 23 39 23 … US$ 339..23"、"326 00")
    rest = re.sub(r"(?<![\d.,])(\d{1,3}(?:,\d{3})*) (\d{2})(?![\d.,])", r"\1.\2", rest)
    nums = [float(n.replace(",", "").replace(" ", "")) for n in _OPL_SCAN_MONEY_RE.findall(rest)]
    if not nums:
        return None
    # 港幣等外幣費用 ("GATE CHARGE 2 SET HKD 570.00 1,140.00 PT.… US$ 147.49"，"HKGJKT25090022A")：
    # 單價、AMT 是外幣，只有行尾 PREPAID AMT 是美金，一定用它
    if re.match(r"\W*(?:HK[D)]|RMB|CNY|TWD|NTD?|JPY|EUR|SGD)\b", rest):
        return {"description": m.group("desc").strip(" .,"), "amount": nums[-1], "vat": None,
                "_alt": nums[-1]}
    amount = nums[-1] if len(nums) < 3 or nums[-1] == nums[-2] else nums[-2]
    # 另一欄讀到的不同金額 (_parse_opl_dn 用它讓明細對平總額)
    other = nums[-1] if amount != nums[-1] else (nums[-2] if len(nums) >= 2 else amount)
    return {"description": m.group("desc").strip(" .,"), "amount": amount, "vat": None, "_alt": other}


def _opl_deskew(gray):
    """投影法找傾斜角 (-1.5~1.5 度)：轉正後逐列平均亮度的變異數最大的角度。只用 PIL。"""
    from PIL import Image
    small = gray.resize((gray.width // 4, gray.height // 4))
    best, best_score = 0.0, -1.0
    for step in range(-15, 16):
        rows = list(small.rotate(step / 10, fillcolor=255).resize((1, small.height), Image.BOX).getdata())
        mean = sum(rows) / len(rows)
        score = sum((v - mean) ** 2 for v in rows)
        if score > best_score:
            best, best_score = step / 10, score
    return gray.rotate(best, fillcolor=255, resample=Image.BICUBIC) if best else gray


def _opl_erase_hlines(gray, ratio: float = 0.25):
    """表格橫線 (一列像素暗點超過 ratio) 塗白，上下各多擦 1 列。"""
    from PIL import Image, ImageDraw
    bw = gray.point(lambda v: 0 if v < 128 else 255)
    rows = list(bw.resize((1, bw.height), Image.BOX).getdata())
    draw = ImageDraw.Draw(gray)
    for y, v in enumerate(rows):
        if v < 255 * (1 - ratio):
            draw.rectangle([0, y - 1, gray.width, y + 1], fill=255)
    return gray


def _opl_scan_ocr(pdf_path: str, page_index: int, dpi: int = _OPL_SCAN_DPI, bw: bool = False,
                  psm: int = 4) -> str:
    import pdfplumber
    import pytesseract
    from PIL import ImageOps
    with pdfplumber.open(pdf_path) as pdf:
        image = pdf.pages[page_index].to_image(resolution=dpi).original
    gray = _opl_erase_hlines(_opl_deskew(ImageOps.autocontrast(image.convert("L"))))
    if bw:
        gray = gray.point(lambda v: 0 if v < 160 else 255)
    return pytesseract.image_to_string(gray, config=f"--psm {psm}") or ""


def _opl_scan_score(text: str) -> int:
    """OCR 結果好不好：2 = 明細對平總額且有 CONSIGNEE、發票日期、發票號碼、開船日沒有「00 號」
    這種不可能的日期；1 = 只對平總額，或開船日被 OCR 誤讀成 00 號 (使用者 2026-11-23：
    "MAR. 00,2025" 其實是 "MAR. 06,2025"，OCR 把個位數 6 讀成 0。沒有月份有 00 號，當成可疑
    結果降分，逼下面的重試迴圈改用別的 dpi/psm 設定，不要用這份有問題的開船日)；0 = 對不平。"""
    parsed = _parse_opl_dn(text)
    total = _opl_dn_total(text)
    if total is None or abs(sum(i["amount"] or 0 for i in parsed["items"]) - total) > 0.01:
        return 0
    header = parsed["header"]
    if re.search(r"\bON\s*BOARD\s*:\s*[A-Z]{3}\.?\s*00\s*,", text.upper()):
        return 1
    return 2 if header.get("consignee") and header.get("invoice_date") and header.get("invoice_no") else 1


def _opl_scan_diff(text: str) -> Optional[float]:
    """明細加總跟帳單總額的差距 (抓不到總額時回傳 None)。雜訊很重的掃描頁常常每種
    dpi/psm 設定都對不平總額 (score 一律 0)，這時用差距大小當次要排序依據：寧可選
    「少漏一兩筆」的版本，也不要選「漏掉一大半品項」的版本。"""
    total = _opl_dn_total(text)
    if total is None:
        return None
    parsed = _parse_opl_dn(text)
    return abs(sum(i["amount"] or 0 for i in parsed["items"]) - total)


def _opl_dn_scan_page(fast_text: str) -> bool:
    """快速 OCR 看起來是 DN 頁：有公司名稱或標題，加上 DN 的任一欄位。快速 OCR 常漏讀
    FILE NO ("OLCXML2508090C05"、"SE25092500012")，所以 S/O#、HB/L、ITEM NAME、US$ 也算。"""
    fast = fast_text.upper()
    return re.search(r"ORIENTAL\s*POWER|OUTBOUND|DEBIT\s*NOTE", fast) is not None \
        and re.search(r"[FP]ILE\s*NO|S/O#|HB/L|ITEM\s*NAME|US\$", fast) is not None


def _opl_pages(pdf_path: str) -> List[str]:
    """逐頁文字：只有「掃描的 DN 頁」自己 OCR (見上)，其他頁回傳空字串，退回預設擷取。"""
    import pdfplumber
    from extract_utils_streamlit import _ocr_page_fast, _stamp_only_scan
    pages = []
    with pdfplumber.open(pdf_path) as pdf:
        for page_index, pg in enumerate(limited_pages(pdf)):
            # 整頁掃描圖上只疊了少量文字層 ("JKTHCSE2510070J" 的蓋章)：當掃描頁 (見 _stamp_only_scan)
            if any(c["text"].strip() for c in pg.chars) and not _stamp_only_scan(pg, pg.extract_text() or ""):
                # 文字版 DN 跨頁 ("SHKJKT25090149A" 第 2 頁只有明細尾段和總額)：前一頁是沒有總額
                # 的文字版 DN、這頁是沒有 FILE NO 的續頁時，接到前一頁；其他文字頁維持預設擷取
                text = pg.extract_text() or ""
                prev = (pdf.pages[page_index - 1].extract_text() or "") \
                    if page_index and not pages[-1] and "OUTBOUND" in text else ""
                if prev and _is_opl_dn(prev) and _opl_dn_total(prev) is None and not _is_opl_dn(text):
                    pages[-1] = prev + "\n" + text
                pages.append("")
                continue
            if not _opl_dn_scan_page(_ocr_page_fast(pdf_path, page_index, pg)[0]):
                pages.append("")
                continue
            text = _opl_scan_ocr(pdf_path, page_index)
            score = _opl_scan_score(text)
            diff = _opl_scan_diff(text)
            # 這一頁第一次 (預設 dpi/psm) 讀到的總額當基準，後面比對「加總缺口」只跟這個基準比，
            # 不可以換成別的候選人自己讀到的總額：總額本身印得比較大、比明細數字好讀，其他候選人
            # 偏偏把總額也讀錯時 (例如 "140.00"，明顯不合理) 不可以用它取代這個基準 (見下)。
            base_total = _opl_dn_total(text)
            others = []
            # 明細對不上總額、或缺 CONSIGNEE/發票日期時，依序改用 500 dpi 黑白、600 dpi psm 6
            # 重讀，分數較高才採用。雜訊很重的掃描頁 (整欄文字黐在一起，"OLCXML2501005C05"、
            # "SE25011500013"、"JKTHCSE2501061E"、"OLCXML2501085C01") 這兩種都救不回來，改用
            # psm 3 (全自動版面分析，不假設單欄) 才讀得出來，分別要搭配 500/600/700 dpi
            # ("OLJKT2502015" 的合計行整個被漏讀，600 dpi psm 3 才讀得到)
            # psm 6 + 黑白二值化在 500/700 dpi 對平總額 ("OLCXMF25090013"、"SPOE2501058"、
            # "SHKJKT25090059A-F"、"HKGJKT25090200A"、"JKTHCSE2503011A")，預設 600 dpi 或
            # 彩階 (bw=False) 讀不到這個組合
            # ⚠️ 每一種設定都對不平總額時 (使用者 2026-11-23 抽查 "SHKJKT25010098(PT. NIKOMAS
            # SHK 3RD)"：psm 4 把 O/F、TRUCK CHARGE 兩筆整筆漏讀，缺口 1,463；psm 3 這兩筆都讀
            # 對了，缺口只剩 153 的 TRUCK CHARGE KUN SHENG 這一筆) ——分數同分時改比對「加總跟
            # 基準總額的差距」，留住缺口比較小 (漏得比較少) 的那個版本。一定要先確認候選人自己讀
            # 到的總額跟基準總額一樣才能換，否則會換到一個總額也讀錯、剛好跟明細加總誤差互相抵消
            # 的版本 (表頭也可能跟著壞掉)，比原來更糟。
            for retry in ({"dpi": 500, "bw": True}, {"psm": 6}, {"psm": 3}, {"dpi": 500, "psm": 3},
                          {"dpi": 700, "psm": 3, "bw": True}, {"dpi": 700, "psm": 4},
                          {"dpi": 500, "psm": 6, "bw": True}, {"dpi": 700, "psm": 6, "bw": True}):
                if score == 2:
                    break
                alt = _opl_scan_ocr(pdf_path, page_index, **retry)
                alt_score = _opl_scan_score(alt)
                alt_diff = _opl_scan_diff(alt)
                alt_total = _opl_dn_total(alt)
                same_total = (base_total is not None and alt_total is not None
                              and abs(alt_total - base_total) < 0.01)
                if alt_score > score or (alt_score == score and same_total and alt_diff is not None
                                          and (diff is None or alt_diff < diff)):
                    text, score, diff, alt = alt, alt_score, alt_diff, text
                others.append(alt)
            pages.append(_opl_fill_header(text, others, pdf_path, page_index))
    # 明細太多印到第 2 頁 ("SHKJKT25110571A")：續頁只有標題和明細，沒有 FILE NO，總額在續頁。
    # 前一頁沒有總額時，把續頁接在後面，續頁本身改當附件
    for i in range(len(pages) - 1):
        if pages[i] and pages[i + 1] and _opl_dn_total(pages[i]) is None \
                and not _is_opl_dn(pages[i + 1]):
            pages[i] = pages[i] + "\n" + pages[i + 1]
            pages[i + 1] = ""
    return pages


def _opl_fill_header(text: str, others: List[str], pdf_path: str, page_index: int) -> str:
    """採用的 OCR 版本缺 CONSIGNEE/發票號碼/發票日期時，從其他版本 (同一頁) 補那一行；
    CONSIGNEE 還是沒有，再單獨讀 MESSR 那一行 (_opl_messr_band)。補的行加在最後。"""
    header = _parse_opl_dn(text)["header"]
    extra = []
    for key in ("consignee", "invoice_no", "invoice_date"):
        if header.get(key):
            continue
        for alt in others:
            line = _opl_header_lines(alt)[key]
            if line and _parse_opl_dn(line)["header"].get(key):
                extra.append(line)
                break
    if not header.get("consignee") and not any(_parse_opl_dn(ln)["header"].get("consignee") for ln in extra):
        messr = _opl_messr_band(pdf_path, page_index)
        if messr:
            extra.append(f"MESSR : {messr}")
    # 開船日被 OCR 誤讀成「00 號」(月份不會有 00 號，使用者 2026-11-23："MAR. 00,2025" 其實是
    # "MAR. 06,2025")：這種錯誤跟明細金額無關，_opl_scan_score 對平總額的那一輪挑不到正確版本，
    # 所以直接在這裡找同一頁試過的其他 OCR 版本，哪一個開船日不是 00 號就改用那個日期。要直接
    # 取代 text 裡的數字，不能只把補的行加在最後——_search 一律比對到最前面那次 (原本錯的那行)。
    onboard_bad = re.search(r"(ON\s*BOARD\s*:\s*[A-Z]{3}\.?\s*)00(\s*,)", text, re.IGNORECASE)
    if onboard_bad:
        for alt in others:
            alt_day = re.search(r"ON\s*BOARD\s*:\s*[A-Z]{3}\.?\s*(\d{1,2})\s*,", alt, re.IGNORECASE)
            if alt_day and alt_day.group(1) != "00":
                text = (text[:onboard_bad.start()] + onboard_bad.group(1) + alt_day.group(1)
                        + onboard_bad.group(2) + text[onboard_bad.end():])
                break
    return "\n".join([text] + extra)


def _opl_dn_date(value: Optional[str]) -> Optional[str]:
    """'09/18/2026' (月/日/年) 或 'SEP. 18,2026' -> '18 Sep 2026'。"""
    m = re.match(r"(\d{1,2})/(\d{1,2})/(\d{4})$", value or "")
    if m:
        return datetime.date(int(m.group(3)), int(m.group(1)), int(m.group(2))).strftime("%d %b %Y")
    m = re.match(r"([A-Za-z]{3})\.?\s*(\d{1,2})\s*,\s*(\d{4})", value or "")
    return _format_date_en_from_month_name(m.group(2), m.group(1), m.group(3)) if m else value


# 使用者 2026-10-29：OPL 美金 DN 的 CONSIGNEE 統一成標準全名。掃描檔 OCR 會讀出各種寫法與雜字
# ("PT.POUYUEN INDONESTA"、"PT GLOSTAR INDONESIA a"、"PT. NIKOMAS GEMILANG ON BOARD: …")。
# 比對時只看大寫字母 (去掉空白、標點)；對不到的維持原值。
_OPL_STD_CONSIGNEES = [
    (r"NIK\w{0,2}AS|GEM[IT1L]LANG", "PT. NIKOMAS GEMILANG"),
    (r"GLOSTAR", "PT. GLOSTAR INDONESIA"),
    (r"POUY[UV][ER]?[NR]", "PT. POU YUEN INDONESIA"),
    (r"POUCHENI", "PT. POU CHEN INDONESIA"),
    (r"HARDASES|HARD\w{0,4}NDONE", "PT. HARDASES ABADI INDONESIA"),
    (r"KAYUEN", "PT. KA YUEN INDONESIA"),
    (r"CHANGYANG", "PT. CHANG YANG MATERIAL PLASTICS"),
]


def _opl_std_consignee(value: Optional[str]) -> Optional[str]:
    if not value:
        return value
    letters = re.sub(r"[^A-Z]", "", value.upper())
    for pattern, name in _OPL_STD_CONSIGNEES:
        if re.search(pattern, letters):
            return name
    return value


def _opl_cnee(text: str) -> Optional[str]:
    """CNEE 欄。文字版 PDF 有時 CNEE 跟收件人 email 疊印，抽出來變成一個字一個字交錯
    ("E P m T a . i l N : I K p O …"，"SHKJKT25090149A")：這種值不用，改用 MESSR。"""
    value = _search(r"CNEE\s*:\s*(.+?)(?:\s+CLOSING\s*:|$)", text)
    words = (value or "").split()
    if not words or "@" in value or sum(len(w) == 1 for w in words) > len(words) / 2:
        return None
    return value


def _opl_messr(text: str) -> Optional[str]:
    """MESSR (請款對象)。掃描檔同一行右邊的 ON BOARD / POL 會讀進來，後面也常接小寫雜字
    ("MESSR :PT. NIKOMAS GEMILANG ee neat aan")：公司名稱是大寫，遇到含小寫的字就停。"""
    value = _search(r"(?m)MESS[RK]\s*:\s*(.+?)(?:\s+(?:POL|ON\s*BOARD)\s*:|$)", text)
    if not value:
        return None
    # 集團公司直接用標準全名 (帳單也有大小寫混合的 "PT. Glostar Indonesia"，"HKGJKT25090023")
    std = _opl_std_consignee(value)
    if std != value:
        return std
    words = []
    for word in value.split():
        if re.search(r"[a-z]", word) or not re.search(r"[A-Z]{2}", word) and words[-1:] != ["PT."]:
            break
        words.append(word)
    # 只讀到 "PT." 不算 (讓 _opl_fill_header 從其他 OCR 版本或單行 OCR 補)
    name = " ".join(words).strip(" |,")
    return name if re.search(r"[A-Z]{3}", re.sub(r"^P[TY][.,]?", "", name)) else None


def _opl_header_lines(text: str) -> Dict[str, Optional[str]]:
    """表頭欄位的整行原文 (給 _opl_pages 從其他 OCR 版本補缺的行)。"""
    keys = {"consignee": r"(?:CNEE|MESS[RK])\s*:", "invoice_no": r"[FP]ILE NO\s*:",
            "invoice_date": r"^\s*DATE\s*:\s*\d|印表日期"}
    return {k: _search(rf"(?m)^(.*(?:{pat}).*)$", text) for k, pat in keys.items()}


def _opl_messr_band(pdf_path: str, page_index: int) -> Optional[str]:
    """MESSR 那行跟下一行地址貼得很近，psm 4 整行漏掉 ("HKGJKT25080687")：找到 ON BOARD 的
    位置，只切它下面那一條 (左邊 60%，避開右邊的 POL)，用 psm 7 單行 OCR。"""
    import pdfplumber
    import pytesseract
    from PIL import ImageOps
    with pdfplumber.open(pdf_path) as pdf:
        image = pdf.pages[page_index].to_image(resolution=_OPL_SCAN_DPI).original
    gray = _opl_deskew(ImageOps.autocontrast(image.convert("L")))
    top = gray.crop((0, 0, gray.width, gray.height // 2))
    data = pytesseract.image_to_data(top, config="--psm 4", output_type=pytesseract.Output.DICT)
    for i, word in enumerate(data["text"]):
        if word.upper().startswith("BOARD") and i and data["text"][i - 1].upper() == "ON":
            y, h = data["top"][i], data["height"][i]
            # 行距每份略有不同：依序試三種上下範圍，讀到 MESSR 就停
            for start, end in ((0.7, 2.5), (0.5, 2.2), (1.0, 2.9)):
                band = gray.crop((0, int(y + h * start), int(gray.width * 0.6), int(y + h * end)))
                messr = _opl_messr(pytesseract.image_to_string(band, config="--psm 7"))
                if messr:
                    # OCR 常把 INDONESIA 讀成 INDONESTA
                    return re.sub(r"\bINDONES[TI1l]A\b", "INDONESIA", messr).rstrip(".")
            return None
    return None


def _opl_swap_alt(items: List[Dict], total: float) -> None:
    import itertools
    gap = round(total - sum(it["amount"] for it in items), 2)
    diff = [it for it in items if round(it["_alt"] - it["amount"], 2)]
    if not gap or len(diff) > 12:
        return
    for size in range(1, len(diff) + 1):
        hits = [combo for combo in itertools.combinations(diff, size)
                if round(sum(it["_alt"] - it["amount"] for it in combo) - gap, 2) == 0]
        if hits:
            if len(hits) == 1:
                for it in hits[0]:
                    it["amount"] = it["_alt"]
            return


def _opl_dn_invoice_no(text: str) -> Optional[str]:
    """發票號碼 = FILE NO (例 CT-2609538)。掃描檔 OCR 會把 "IP-" 讀成 "[P-" ("TXGJKT2509567")。"""
    return re.sub(r"^[\[|lI1]P-", "IP-", _search(r"[FP]ILE NO\s*:\s*(\S+)", text) or "") or None


def _parse_opl_dn(text: str) -> Dict:
    onboard = _opl_dn_date(_search(r"ON BOARD\s*:\s*([A-Z]{3}\.?\s*\d{1,2}\s*,\s*\d{4})", text))
    kg = _search(r"\(KGS\)\s*:\s*([\d,.]+)", text)
    cntr = re.findall(r"CNTR NO\s*:\s*([A-Z]{4}\d{7})(?:/(\d{2}'?[A-Z]{0,2}))?", text)
    # 整櫃 (明細數量寫 "1X20'GP") 用櫃型；併櫃 (CFS/CBM 計價) 用 CBM
    fcl = re.search(r"\s\d+X\d{2}'", text) is not None
    header = {
        "supplier": _OPL_DN_SUPPLIER,
        # 使用者 2026-10-28：發票號碼 = FILE NO (例 CT-2609538)，發票日期 = 印表日期 (09/24/2026)。
        # 同一個 FILE NO 可能有好幾張 HB/L 各自請款 (抽樣 CT-2609648)：資料庫對這個供應商
        # 改用逐列判斷重複 (expense_normalize.SUPPLIER_NO_OWN_INVOICE)，不會少算
        "invoice_no": _opl_dn_invoice_no(text),
        # 沒有印表日期時用 DATE，再沒有用開船日
        "invoice_date": _opl_dn_date(_search(r"印表日期\s*:\s*(\d{1,2}/\d{1,2}/\d{4})", text))
        or _opl_dn_date(_search(r"(?m)^\s*DATE\s*:\s*(\d{1,2}/\d{1,2}/\d{4})", text)) or onboard,
        # 有些 DN 沒有 CNEE 欄 ("HKGJKT25080662")：改用 MESSR (請款對象)
        "consignee": _opl_std_consignee(_opl_cnee(text) or _opl_messr(text)),
        # 掃描檔 OCR 會在冒號前後多讀 "=" / ";" ("S/O# =: 25110203"、"HB/L =: HKGJKT…")
        # "S/O# :; 25110369" ("OESIN25100084")、"S/O# + 25100365" ("XM25100326")
        # O 讀成數字 0 ("S/0# : 25030197"，"HKGJKT25030197")
        "order_no": _search(r"[S5]/[O0]#\s*[=:;]*\s*:[\s;]*(\S+)", text)
        or _search(r"[S5]/[O0]#\s*[=;+]+\s*(\d+)", text),
        "onboard_date": onboard,
        # 胡志明 → 雅加達的 HB/L 開頭是 JKTHCSE，OCR 會讀成 "JETHCSE"/"SKTHCSE" ("HARDASES跨月份更新帳單"、
        # "JKTHCSE2510070V")
        # 台中 → 雅加達的 TXGJKT 會讀成 "TAGJKT" ("TXGJKT2509567")
        # JKT 的 J 讀成 I ("SHKIKT26010049")
        "bl_no": re.sub(r"^([A-Z]{3})[I1l]KT(?=\d)", r"\1JKT", re.sub(r"^TAGJKT(?=\d)", "TXGJKT", re.sub(
            r"^(?:J[A-Z]|[S5]K)THCSE(?=\d)", "JKTHCSE",
            _search(r"[HAUB]B/L\s*[=s|]*\s*:\s*(\S+)", text) or ""))) or None,
        "port_of_loading": _search(r"POL\s*:\s*(.+?)\s*$", text),
        "port_of_discharge": _search(r"Dest\s*:\s*(.+?)\s*$", text),
        "vessel": _search(r"VSL/VOY/LINE\s*:\s*(.+?)(?:\s+\(Normal\))?(?:\s+Sales\s*:|$)", text),
        "container_no": ", ".join(c for c, _ in cntr) if cntr else None,
        "volume": _fmt_volume(containers=[(1, size) for _, size in cntr if size] if fcl else None,
                              cbm=_search(r"\(CBM\)\s*:\s*([\d.]+)", text),
                              kg=kg.replace(",", "") if kg else None),
    }
    items = [{"description": m.group("desc").strip(), "amount": _opl_amount(m.group("amount")), "vat": None}
             for m in (_OPL_DN_ITEM_RE.match(ln.strip()) for ln in text.splitlines()) if m]
    # 掃描檔 (見 _opl_pages)：只看 ITEM NAME 到 Remark 之間。表頭會讀成 "ITEM bh NAME"，
    # 或整行漏掉 ("OLJKT2509026")：這時從 P'KGS 那行之後開始。掃描檔也可能有一兩列剛好
    # 符合上面的文字版規則 ("KHHJKT2512649" 只抓到 DOCUMENT 一列)，取抓到較多列的結果
    block = _search(r"(?s)ITEM.{0,6}NAME[^\n]*\n(.*?)(?:\n\s*Remark|\Z)", text) \
        or _search(r"(?s)P'KGS[^\n]*\n(.*?)(?:\n\s*Remark|\Z)", text) or ""
    scanned = [it for it in (_opl_scan_item(ln.strip()) for ln in block.splitlines()) if it]
    total = _opl_dn_total(text)
    if scanned and total is not None:
        # AMT 欄和 PREPAID AMT 欄讀到不同金額 (例如 49.00 / 69.00) 時，找「換成另一欄就剛好
        # 對平總額」的列 (兩個值都是帳單上讀到的，不是推算)。可能好幾列都讀錯
        # ("HKGJKT25100107A")：試所有組合，最少列數的組合只有一個才換
        _opl_swap_alt(scanned, total)
        # OCR 把 PREPAID AMT 欄整欄拆開讀 ("PT.NIKOMAS GEMIL US$ 120.00" 一列一行)，明細行只剩單價
        # ("CFS CHARGE 3 CBM US$ 40.00"，2026-10-30 "TXGJKT2509567")：這欄的筆數跟明細一樣、
        # 加總剛好等於總額時，改用這欄金額
        if round(sum(it["amount"] for it in scanned) - total, 2):
            payer = [_opl_amount(a.replace(" ", "")) for a in re.findall(
                r"(?m)^\W*P[TY]\s*\.?\s*[A-Z][^\n]*?US\$\s*[=:.\s\-—~_]*(\d[\d,]*\.\d{2})\.?\s*$", text)]
            if len(payer) == len(scanned) and None not in payer and round(sum(payer) - total, 2) == 0:
                for it, amt in zip(scanned, payer):
                    it["amount"] = amt
    for it in scanned:
        it.pop("_alt")
    if len(scanned) > len(items):
        items = scanned
    if not items:
        # 整張帳單只有一筆「整櫃包乾」費用，品名欄本身是空白，直接從櫃型開頭
        # ("1X20'GP US$ 830.00 830.00 PT. POU YUEN IND US$ 830.00"，"SPOE2505038")：
        # 品名留空 (照抄 PDF 原文，PDF 上本來就沒有文字)
        for ln in text.splitlines():
            m = _OPL_BLANK_DESC_ITEM_RE.match(ln.strip())
            if m:
                items = [{"description": None, "amount": _opl_amount(m.group("amount")), "vat": None}]
                break
    return {"header": header, "items": items or [{"description": None, "amount": None, "vat": None}]}


_OPL_LABELS = [
    r"CUSTOMER\s*CODE", r"INV\s*NO\.", r"INV\s*DATE", r"JOB\s*NO\.", r"TERM", r"SALESMAN",
    r"REF\s*JOB\s*NO\.", r"ATTN", r"SHIPPER", r"VESSEL", r"CONSIGNEE", r"POL", r"POD",
    r"AWB/BL\s*NO\.", r"MAWB/OBL\s*NO\.", r"GROSS\s*WT", r"ATD", r"VOLUME", r"ETA",
    r"NO\.\s*OF\s*PKGS", r"CARRIER", r"YOUR\s*REF", r"CONTAINER\s*NO", r"INCOTERM",
    # 空運版 (2026-11-08，"INVOICE (A4) Outstading-AIR AMD" NCLR26040482)：
    # "CONSIGNEE : PT NIKOMAS GEMILANG ORIGIN : HO CHI MINH, VIETNAM" 兩欄併成一行
    r"ORIGIN", r"DEST", r"MAWB\s*NO\.", r"HAWB\s*NO\.", r"CHARGE\s*WT", r"REMARKS",
]
_OPL_STOP = r"(?=\s+(?:" + "|".join(_OPL_LABELS) + r")\s*:|\s*\n|\s*$)"


def _opl_field(label: str, text: str) -> Optional[str]:
    return _search(rf"(?<![A-Z/]){label}\s*:[ \t]*(\S.*?){_OPL_STOP}", text)


def _opl_amount(value: Optional[str]) -> Optional[float]:
    if not value:
        return None
    # 掃描檔總額後面偶爾多讀出一個句點 ("US$ 7,337.32."，"HKGJKT2503196A")
    try:
        return float(value.replace(",", "").rstrip("."))
    except ValueError:
        return None


_OPL_ITEM_RE = re.compile(
    # QTY 可能是 "MINI" (minimum charge，沒有實際數量，"O/F MINI CBM 20.000 …")；
    # 也可能帶千分位逗號 ("AIR FREIGHT 4,335.00 KGS …")。RATE 和 CUR 之間可能沒有空格
    # ("220.000USD"，"NCLR26030207")。
    r"^(?P<desc>[A-Z].*?)\s+(?P<qty>MINI|[\d,.]+)\s+(?P<unit>\S+)\s+(?P<rate>[\d,.]+)\s*"
    r"(?P<cur>[A-Z]{3})\s+(?P<ex>[\d,.]+)\s+(?P<vat>[\d.]+)%\s+(?P<amount>[\d,.]+)\s*$")


def _opl_volume(text: str) -> Optional[str]:
    """材積統一寫法 (見 _fmt_volume)："20'/40'/45' : 1 / 0 / 0" -> "1X20G"；
    沒有櫃數用 "VOLUME : 27.450 M3"，再沒有用 "GROSS WT : 2,592.00 KGS"。"""
    m = re.search(r"20'/40'/45'\s*:\s*(\d+)\s*/\s*(\d+)\s*/\s*(\d+)", text)
    boxes = [(n, f"{size}G") for n, size in zip(m.groups(), ("20", "40", "45"))] if m else []
    kg = _search(r"GROSS WT\s*:\s*([\d,.]+)\s*KGS", text)
    return _fmt_volume(containers=boxes,
                       cbm=_search(r"VOLUME\s*:\s*([\d.]+)\s*M3", text),
                       kg=kg.replace(",", "") if kg else None)


def _opl_date(value: Optional[str]) -> Optional[str]:
    """INV DATE '17/Sep/2026' -> '17 Sep 2026'；ATD/ETA '04/09/2026' 原樣保留。"""
    m = re.match(r"(\d{1,2})/([A-Za-z]{3})/(\d{4})$", value or "")
    return _format_date_en_from_month_name(*m.groups()) if m else value


def _opl_split_dns(text: str) -> List[str]:
    """一份 PDF 有好幾張 DN (使用者 2026-10-30 改成逐張擷取："SHKJKT25080429-432,461,506"
    6 張共用一個 FILE NO、"SHKJKT25110300A"、"NIKOMAS 跨月份更新帳單")：在每個
    OUTBOUND INVOICE / DEBIT NOTE 標題切開。每段都要剛好一個 FILE NO，否則不切 (回傳 [text])。"""
    starts = [m.start() for m in re.finditer(r"(?mi)^[^\n]{0,6}OUTBOUND\s+(?:INVOICE|DEB\s?IT\s+NOTE)", text)]
    if len(starts) < 2:
        return [text]
    chunks = [text[a:b] for a, b in zip(starts, starts[1:] + [len(text)])]
    chunks[0] = text[:starts[1]]
    if any(len(re.findall(r"[FP]ILE NO", c)) != 1 for c in chunks):
        return [text]
    # 同一張 DN 掃描兩次 (FILE NO、HB/L、總額都相同) 只留一張 (比照 DHL，使用者 2026-10-28)
    seen, kept = set(), []
    for c in chunks:
        key = (_search(r"[FP]ILE NO\s*:\s*(\S+)", c), _search(r"[HAUB]B/L\s*[=s|]*\s*:\s*(\S+)", c),
               _opl_dn_total(c))
        if key not in seen:
            seen.add(key)
            kept.append(c)
    return kept


# 逐張 DN 擷取時，每列帶自己 DN 的欄位
_OPL_DN_ROW_FIELDS = ("invoice_no", "invoice_date", "consignee", "order_no", "onboard_date", "bl_no",
                      "port_of_loading", "port_of_discharge", "vessel", "container_no", "volume")


def parse_opl(text: str) -> Dict:
    if _is_opl_dn(text):
        chunks = _opl_split_dns(text)
        if len(chunks) == 1:
            return _parse_opl_dn(text)
        parsed = [_parse_opl_dn(c) for c in chunks]
        # 掃描頁沒讀到日期時，用同一個 FILE NO 其他張的日期 (同一次印表)
        dates = {p["header"]["invoice_no"]: p["header"]["invoice_date"]
                 for p in reversed(parsed) if p["header"]["invoice_date"]}
        items = []
        for p in parsed:
            h = p["header"]
            h["invoice_date"] = h["invoice_date"] or dates.get(h["invoice_no"])
            items += [dict(it, **{k: h.get(k) for k in _OPL_DN_ROW_FIELDS}) for it in p["items"]]
        return {"header": parsed[0]["header"], "items": items}
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    header = {
        "supplier": lines[0] if lines else None,
        "invoice_no": _opl_field(r"INV\s*NO\.", text),
        "invoice_date": _opl_date(_opl_field(r"INV\s*DATE", text)),
        # "SALES REIMBURSEMENT" 版：標籤和值分兩行 ("CONSIGNEE :\n: PT. POU CHEN INDONESIA POL …"，
        # "NCLR26080891")
        "consignee": _opl_field(r"CONSIGNEE", text)
        or _search(r"(?m)CONSIGNEE\s*:[ \t]*\n\s*:\s*(.+?)(?:\s+POL\b.*)?$", text)
        # CONSIGNEE 後面沒有冒號 ("CONSIGNEE PT GLOSTAR INDONESIA POL : ..."，"NCLR26030186")
        or _search(r"(?m)^CONSIGNEE\s+(?!:)(.+?)\s+POL\s*:", text),
        "order_no": _opl_field(r"YOUR\s*REF", text),
        "arrive_date": _opl_field(r"ETA", text),
        "onboard_date": _opl_field(r"ATD", text),
        # 空運版標籤不同：HAWB NO. / MAWB NO. / ORIGIN / DEST (跟其他供應商一樣
        # HAWB 放 B/L、MAWB 放 MBL)；空運版沒有航班號碼，Vessel 留空
        "bl_no": _opl_field(r"AWB/BL\s*NO\.", text) or _opl_field(r"HAWB\s*NO\.", text),
        "mbl_no": _opl_field(r"MAWB/OBL\s*NO\.", text) or _opl_field(r"MAWB\s*NO\.", text),
        "port_of_loading": _opl_field(r"POL", text) or _opl_field(r"ORIGIN", text),
        "port_of_discharge": _opl_field(r"POD", text) or _opl_field(r"DEST", text),
        "volume": _opl_volume(text),
        "vessel": _opl_field(r"VESSEL", text),
        "container_no": _opl_field(r"CONTAINER\s*NO", text),
        "shipper": _opl_field(r"SHIPPER", text),
    }
    items = []
    for idx, ln in enumerate(lines):
        m = _OPL_ITEM_RE.match(ln)
        if not m and 0 < idx < len(lines) - 1 and not re.search(r"\d", lines[idx - 1] + lines[idx + 1]):
            # 費用名稱太長，數字自成一行，名稱分在上下兩行 ("FUEL\n1.0000 SHPT 88.200 USD … 1,532,475.88
            # \nSURCHARGE_CRECIMIENTO"，"COAU7269061950 SR-JKTHCSE2605025A")
            m = _OPL_ITEM_RE.match(f"{lines[idx - 1]} {lines[idx + 1]} {ln}")
        if m:
            amount = _opl_amount(m.group("amount"))
            rate = float(m.group("vat"))
            items.append({"description": m.group("desc"), "amount": amount,
                          "vat": round(amount * rate / 100, 2) if amount is not None else None})
    vat_total = _opl_vat_total(text)
    if items and vat_total is not None:
        # 合計區的 VAT 另列一筆 (使用者答案)
        items.append({"description": "VAT", "amount": None, "vat": vat_total})
    return {"header": header, "items": items}


def _opl_extract_total(text: str):
    if _is_opl_dn(text):
        chunks = _opl_split_dns(text)
        if len(chunks) == 1:
            return _opl_dn_total(text)
        # 一份 PDF 有好幾張 DN、各自不同發票號碼 (例如 "SHKJKT25110300A" 同時有
        # CT-2511211、CT-2511443)：逐張各自的總額回傳 {發票號碼: 總額}，讓
        # audit_invoice_totals() 逐票勾稽 (比照 DSV 的做法)，否則每一張單獨的
        # FILE NO 在「每票勾稽」裡會被當成「帳單上找不到總額」而拖累整張 PDF
        # 的信心等級 (即使每一張自己其實都勾稽得過)。同一個 FILE NO 出現在
        # 好幾張 DN 時加總 (抽樣 CT-2609648)。
        totals: Dict[str, float] = {}
        for c in chunks:
            inv_no, total = _opl_dn_invoice_no(c), _opl_dn_total(c)
            if inv_no and total is not None:
                totals[inv_no] = totals.get(inv_no, 0.0) + total
        return totals or None
    return _opl_amount(_search(r"SUB\s*TOTAL\s*:\s*([\d,.]+)", text))


def _opl_vat_total(text: str) -> Optional[float]:
    return _opl_amount(_search(r"(?m)^\s*VAT\s*:\s*([\d,.]+)", text))


def _opl_extract_grand_total(text: str) -> Optional[float]:
    return _opl_amount(_search(r"(?<!SUB )TOTAL\s*:\s*IDR\s*([\d,.]+)", text))


register_supplier(
    "OPL", "PT. NCL INTER LOGISTIK INDONESIA", detect_opl, parse_opl,
    extract_total=_opl_extract_total,
    extract_vat_total=_opl_vat_total,
    extract_grand_total=_opl_extract_grand_total,
    # 美金 DN 掃描檔：DN 頁自己 OCR，後面的提單頁當附件 (NCL 帳單沒有 DN 頁，維持全部頁面)
    page_text=_opl_pages, invoice_page=_is_opl_dn,
)
# 美金 DN 拆出成獨立供應商 OPL_USD (2026-10-31，使用者要求)：解析邏輯共用上面的 parse_opl
# (它會走 _is_opl_dn 分支)，只有偵測與供應商 key 不同。OPL (NCL 印尼當地帳單) 不再吃 DN。
register_supplier(
    "OPL_USD", "ORIENTAL POWER LOGISTICS CO., LTD.", detect_opl_usd, parse_opl,
    extract_total=_opl_extract_total,
    extract_vat_total=_opl_vat_total,
    extract_grand_total=_opl_extract_grand_total,
    page_text=_opl_pages, invoice_page=_is_opl_dn,
)

# ===========================================================================
# 供應商 FEDEX：PT. FedEx Express International (印尼區TOP20 第17名，2026-12-17 新增)
# ===========================================================================
# 版面：原生可擷取文字的英文 Invoice，有 "(FREIGHT)" 跟 "(DUTY / TAX / OTHER
# CHARGES)" 兩種子版型，欄位結構相同，這裡不用特別分辨。第 1 頁是整張發票的
# 彙總 (Sub Total / PPN (VAT) / Grand Total (IDR))，第 2 頁起是逐票明細，
# 每一票 (Air Waybill) 各自一個區塊：
#   "Ship Date MM/DD/YYYY ... Air Waybill Number <單號> ...
#    Freight Charges <金額> (不一定有)
#    Discounts <名稱> (<金額>) (不一定有，括號表示要減)
#    Other Charges <名稱> <金額> (可有多筆，DUTY/TAX 版型全部費用都在這裡)
#    Indonesia VAT <金額>
#    Total <金額>"
# 左右兩欄文字會合成一行 (收件人地址等雜訊會黏在金額關鍵字前面)，但金額
# 關鍵字跟自己的數字仍在同一行結尾，用 search/findall 找關鍵字不用管前面
# 黏到什麼；"Air Waybill Number" 與下一個 "Ship Date" 之間就是這一票的區塊。
# 已驗證：每一票 (Freight Charges - Discounts + 所有 Other Charges) + VAT
# = 該票 Total；全部票的 Total 加總 = 第 1 頁 Grand Total (IDR)。
#
# 使用者資料夾裡還有一種「幾乎沒有文字、只有條碼」的小檔案 (檔名帶月份，
# 例如 "871759426 Ags2025.pdf")，疑似掃描封面或下載收據。pdfplumber 原生
# 讀不到文字，要靠 OCR 補，但這類掃描檔影像品質差，OCR 結果不穩定 (同一份
# 檔案重跑 OCR，"Air Waybill Number"/"Discounts"/金額數字等關鍵字每次可能
# 讀出不同的錯字或順序，驗證過會變)，regex 抓不穩是影像品質問題，不是規則
# 寫錯，不要為了這種檔案反覆調整 regex。遇到這種模糊掃描檔，維持信心「低」
# 讓人工覆核即可 (使用者 2026-12-29 確認)。
def detect_fedex(text: str) -> bool:
    upper = text.upper()
    return "FEDEX EXPRESS INTERNATIONAL" in upper and "INVOICE" in upper


_FEDEX_BODY_START_RE = re.compile(r"Details?\s+by\s+Payment\s+Type")
_FEDEX_SHIP_SPLIT_RE = re.compile(r"(?=Ship Date\s+\d{1,2}/\d{1,2}/\d{4})")
_FEDEX_AWB_RE = re.compile(r"Air Waybill Number\s+(\S+)")
_FEDEX_SHIP_DATE_RE = re.compile(r"Ship Date\s+(\d{1,2})/(\d{1,2})/(\d{4})")
_FEDEX_FREIGHT_RE = re.compile(r"Freight Charges\s+(-?[\d,]+)\s*$", re.MULTILINE)
_FEDEX_DISCOUNT_RE = re.compile(r"Discounts\s+(.+?)\s*\(([\d,]+)\)\s*$", re.MULTILINE)
_FEDEX_OTHER_RE = re.compile(r"Other Charges\s+(.+?)\s+(-?[\d,]+)\s*$", re.MULTILINE)
#   部分月份版型在 "Indonesia VAT" 跟金額中間多插入稅率 "(1.1%)" (2026-12-29
#   新增；857/858 開頭發票號的樣本可見)，用 (?:\([^)]*\))? 接住，不影響原本
#   沒有稅率字樣的版型。
_FEDEX_VAT_RE = re.compile(r"Indonesia VAT\s*(?:\([^)]*\))?\s*(-?[\d,]+)\s*$", re.MULTILINE)


def _fedex_amount(s: Optional[str]) -> Optional[int]:
    if not s:
        return None
    try:
        return int(s.replace(",", ""))
    except ValueError:
        return None


def parse_fedex(text: str) -> Dict:
    header = {
        "supplier": "PT. FedEx Express International",
        "invoice_no": _search(r"Invoice Number:\s*(\d+)", text),
        "invoice_date": _search(r"Invoice Date:\s*(\d{1,2}\s+[A-Za-z]+\s+\d{4})", text),
        "consignee": _search(r"Account Number:\s*\S+\s*\n\s*(.+)", text),
    }
    items: List[Dict] = []
    start_m = _FEDEX_BODY_START_RE.search(text)
    body = text[start_m.start():] if start_m else ""
    for chunk in _FEDEX_SHIP_SPLIT_RE.split(body):
        if "Air Waybill Number" not in chunk:
            continue
        awb_m = _FEDEX_AWB_RE.search(chunk)
        date_m = _FEDEX_SHIP_DATE_RE.search(chunk)
        common = {
            "bl_no": awb_m.group(1) if awb_m else None,
            "onboard_date": (_format_date_en(date_m.group(2), date_m.group(1), date_m.group(3))
                             if date_m else None),
        }
        freight_m = _FEDEX_FREIGHT_RE.search(chunk)
        if freight_m:
            items.append({"description": "Freight Charges",
                          "amount": _fedex_amount(freight_m.group(1)), "vat": None, **common})
        for desc, amt in _FEDEX_DISCOUNT_RE.findall(chunk):
            items.append({"description": f"Discounts {desc.strip()}",
                          "amount": -(_fedex_amount(amt) or 0), "vat": None, **common})
        for desc, amt in _FEDEX_OTHER_RE.findall(chunk):
            items.append({"description": f"Other Charges {desc.strip()}",
                          "amount": _fedex_amount(amt), "vat": None, **common})
        vat_m = _FEDEX_VAT_RE.search(chunk)
        if vat_m:
            items.append({"description": "Indonesia VAT",
                          "amount": None, "vat": _fedex_amount(vat_m.group(1)), **common})
    return {"header": header, "items": items}


def _fedex_extract_total(text: str) -> Optional[int]:
    return _fedex_amount(_search(r"Sub Total\s*(-?[\d,]+)", text))


def _fedex_extract_grand_total(text: str) -> Optional[int]:
    return _fedex_amount(_search(r"Grand Total \(IDR\)\s*([\d,]+)", text))


register_supplier(
    "FEDEX", "PT. FedEx Express International", detect_fedex, parse_fedex,
    extract_total=_fedex_extract_total,
    extract_grand_total=_fedex_extract_grand_total,
)


# ============================================================
# SINAR JAYA MAKMUR ABADI (印尼區TOP20.xlsx 第 19 名) — Excel 帳單
# ============================================================
# 2026-12-17 新增。帳單是舊版 .xls (BIFF)，一個檔案裡常常同時放好幾張
# 工作表：這次真正要請款的發票 + 供應商自己留下的舊版工作副本。
#
# ⚠️ 跟其他 Excel 供應商不同：這家供應商「所有」分頁都是顯示中 (包含
# 2008 年留下的舊版工作副本 SJMA-III-*)，不能用隱藏/顯示來分辨哪個是
# 這次的帳單。改用內容判斷：真正的發票分頁，發票號碼一定帶供應商自己
# 的代號 "SJM" (例如 "290A / SJM-GSI / VII / 25")；舊版工作副本用完全
# 不同的編號 ("001/III/08")，不含 "SJM"，據此排除。
#
# 觀察到的 3 種版面 (哪種都可能同時出現在同一個檔案裡)：
# 1. 「簡單收據」(Sheet1，或 TRUCKING 分頁)：只有一組發票號碼
#    (可能拆成 A/B/C 幾張子發票)，NO/DESCRIPTION/AMOUNT 三欄，沒有稅金，
#    明細加總 = 帳單印的合計。
# 2. "Invoice"/"receipt" 分頁 (JOB DESCRIPTION / CHARGES DESCRIPTION)：
#    TRUCKING、BY. OVERNIGHT 這類費用後面常接 2~3 列「同一個費用的不同
#    數量級距」(只有一列數量=1 才是真正金額，其餘級距是 0，直接加總即
#    可)；有一列 PPN 稅金，明細加總 + PPN = TOTAL INVOICE / TOTAL。
# 3. "CUSTOM + OFC INV" 分頁：編號分組 + "-" 開頭的子項目各自列金額，
#    沒有稅金，明細加總 = 帳單印的合計。
#
# ⚠️ 重複 PPN 列：少數帳單同一分頁印了兩列 PPN (可能數值相同，也可能
# 不同)，但手算驗證過只有「第一列」PPN 才是真正算進 TOTAL 的稅額，
# 第二列是殘留的舊版公式值 (2025-12 抽樣 "108- I -( E-DES-108 )" 跟
# "206 - VII -( E-JUL-008 )" 兩份樣本都證實這點)。這裡固定只取同一分頁
# 第一次出現的 PPN，之後的 PPN 列一律忽略，不要改成「全部加總」。
#
# ⚠️ 收件人沒有萬用預設值：同一個檔案裡可能同時有兩個不同客戶的發票
# (例如 098-GLOSTAR.xls 的 "CUSTOM + OFC INV" 分頁是開給 PT. XINCHEN
# RESEARCH INDONESIA，"TRUCKING" 分頁才是開給 PT. GLOSTAR INDONESIA)，
# 不能假設整批檔案都算 Glostar。抓不到收件人就留 None，不要用資料夾裡
# 最常見的客戶名稱頂替。
#
# ⚠️ "Invoice"/"receipt" 版面的 "TO" 欄位常常留空 (版面上根本沒印收件
# 客戶)，這是這次 60 份低信心樣本幾乎全部缺收件人的主因。好在同一份
# 檔案一定有 "Kwitansi" 分頁，裡面 "Sudah Terima dari : PT. ..." (印尼文
# 「已收到款項，來自...」) 就是這次請款的客戶，拿來補 "TO" 留空時的收件
# 人 (見下面 _sinar_jaya_kwitansi_consignee()，2026-12-29 新增)。只在
# 「TO」抓不到時才用這個補，抓得到就不覆蓋 (維持上面「同檔案可能兩個
# 客戶」的判斷)。
#
# ⚠️ "Kwitansi" 分頁不是帳單，是已經開立的子發票 (例如 290A/290B) 的
# 收款確認單，金額會跟 Invoice/receipt 分頁重複，不能另外當成一張發票
# 擷取——好在它的版面沒有 "DESCRIPTION" 表頭，下面 _sinar_jaya_sheet()
# 找不到表頭就會直接跳過，不用額外特別判斷分頁名稱。
#
# ⚠️ 2026 年度資料夾改成 PDF (檔名 "001-GLOSTAR.pdf" 這類)，是 SINAR JAYA
# 開給 PT. GLOSTAR INDONESIA 的 KWITANSI (收款單)，版面跟 Excel 帳單完全
# 不同 (見下面 "KWITANSI PDF" 區塊，2026-12-29 新增)。
#
# ⚠️ 字母 I 重複亂碼：這批 PDF 的文字層會把字母 I 印成 II (例如
# "INDONESIA" 讀成 "IINDONESIIA"、"DESCRIPTION" 讀成 "DESCRIIPTIION"、
# 發票編號 "SJM-GSI" 讀成 "SJM-GSII")，不同檔案出現機率不一致，不能直接
# 把所有 "II" 都改回 "I" (會誤改羅馬數字月份 VII/VIII/XII 裡真正的連續
# I)。因此：
#   - 辨識 (detect) 用 "I 可以 1 或 2 個" 的 regex 接住兩種寫法。
#   - 發票編號、品項代碼照抄 PDF 文字原文，不「修正」亂碼 (使用者 2026-
#     12-29 確認：007 的正確答案就是 "007A/SJM-GSII/II/26"，保留重複的
#     I)。
_SINAR_JAYA_NAME_RE = re.compile(r"SI{1,2}NAR\s+JAYA\s+MAKMUR\s+ABADI{1,2}")


def detect_sinar_jaya(text: str) -> bool:
    return bool(_SINAR_JAYA_NAME_RE.search(text.upper()))


_SINAR_JAYA_SJM_RE = re.compile(r"SJM[-\s]?[A-Z]+", re.IGNORECASE)
_SINAR_JAYA_INV_RE = re.compile(
    r"[0-9]+\s?[A-Z]?\s*/\s*SJM[-\s]?[A-Z]+\s*/\s*[IVXL]+\s*/\s*'?\d{2,4}", re.IGNORECASE)
_SINAR_JAYA_DATE_RE = re.compile(r"^(\d{1,2})\s+([A-Za-z]+)\.?,?\s*'?\s*(\d{2,4})$")
_SINAR_JAYA_ORDER_RE = re.compile(r"^[EI]\s*-\s*[A-Z]{3,6}\s*-\s*[\d,\s]+$", re.IGNORECASE)
_SINAR_JAYA_VESSEL_LABEL_RE = re.compile(r"VESSEL\s*/\s*FLIGHT|EX\.?\s*VESSEL", re.IGNORECASE)
_SINAR_JAYA_BL_LABEL_RE = re.compile(r"B\s*/?\s*L\s*NO", re.IGNORECASE)
_SINAR_JAYA_TOTAL_RE = re.compile(r"^TOTAL\b", re.IGNORECASE)
_SINAR_JAYA_SAY_RE = re.compile(r"^(SAY\s*:?|IN\s*WORD)$", re.IGNORECASE)
_SINAR_JAYA_SKIP_LABEL_RE = re.compile(r"^(-+|:+|RP\.?|\d+)$", re.IGNORECASE)
_SINAR_JAYA_TO_RE = re.compile(r"^TO\s*:?\s*(PT\.?\s+\S.*)$", re.IGNORECASE)
_SINAR_JAYA_TERIMA_RE = re.compile(r"TERIMA\s*DARI", re.IGNORECASE)


def _sinar_jaya_date(text: str) -> Optional[str]:
    m = _SINAR_JAYA_DATE_RE.match(text.strip())
    if not m:
        return None
    day, month_name, year = m.groups()
    month = _EN_MONTHS_ABBR.get(month_name[:3].lower())
    if not month:
        return None
    if len(year) == 2:
        year = "20" + year
    return _format_date_en(day, month, year)


def _sinar_jaya_row_value(row: list, pattern: "re.Pattern") -> Optional[str]:
    """同一列裡找到 label 後，往右抓下一個有內容、不是單純 ':' 的儲存格當值。"""
    texts = [_vn_text(c) for c in row]
    for i, t in enumerate(texts):
        if pattern.search(t):
            for t2 in texts[i + 1:]:
                t2s = t2.strip()
                if t2s and t2s != ":":
                    return t2s
    return None


def _sinar_jaya_consignee(rows: List[list]) -> Optional[str]:
    """表頭區塊 (前 10 列) 找收件公司："TO : PT. ..." 單一儲存格，或是
    "PT." 跟公司名稱分開兩個儲存格這兩種寫法都要支援。抓不到就回傳
    None，不要用批次常見客戶名稱頂替 (見上方 098-GLOSTAR.xls 的說明)。"""
    for r in rows[:10]:
        texts = [_vn_text(c) for c in r]
        for i, t in enumerate(texts):
            ts = t.strip()
            m = _SINAR_JAYA_TO_RE.match(ts)
            if m:
                return re.sub(r"\s+", " ", m.group(1)).strip()
            if re.fullmatch(r"PT\.?", ts, re.IGNORECASE):
                for t2 in texts[i + 1:]:
                    if t2.strip():
                        return f"PT. {t2.strip()}"
    return None


def _sinar_jaya_kwitansi_consignee(book) -> Optional[str]:
    """"TO" 欄位常常留空 (真正帳單版面沒印收件客戶)，但同一份檔案的
    "Kwitansi" 收款確認分頁一定有 "Sudah Terima dari : PT. ..." (印尼文
    "已收到款項，來自..."，即這次請款的客戶)。抽樣 60 份全部都找得到這一
    列，拿來補 "TO" 留空時的收件人 (2026-12-29)。不限定分頁名稱，直接掃
    全部分頁找這個標籤，比對分頁名稱更不怕命名方式不同。"""
    for _, rows in book.sheets:
        for r in rows[:20]:
            v = _sinar_jaya_row_value(r, _SINAR_JAYA_TERIMA_RE)
            if v:
                return re.sub(r"\s+", " ", v).strip()
    return None


def _sinar_jaya_sheet(rows: List[list]) -> Optional[Tuple[Dict, Dict]]:
    all_text = " ".join(_vn_text(c) for r in rows for c in r)
    if not _SINAR_JAYA_SJM_RE.search(all_text):
        return None  # 舊版工作副本或空白分頁，不是這次的帳單
    inv_m = _SINAR_JAYA_INV_RE.search(all_text)
    if not inv_m:
        return None
    invoice_no = re.sub(r"\s+", " ", inv_m.group(0)).strip()

    desc_header_idx = next((i for i, r in enumerate(rows[:20])
                             if any("DESCRIPTION" in _vn_text(c).upper() for c in r)), None)
    if desc_header_idx is None:
        return None  # 例如 "Kwitansi" 收款確認分頁，沒有費用明細表頭

    consignee = _sinar_jaya_consignee(rows)
    date_text = None
    order_no = None
    for r in rows[:10]:
        for c in r:
            t = _vn_text(c).strip()
            if date_text is None:
                date_text = _sinar_jaya_date(t)
            if order_no is None and _SINAR_JAYA_ORDER_RE.match(t):
                order_no = re.sub(r"\s+", " ", t).strip()
    vessel = next((v for r in rows[:40]
                   if (v := _sinar_jaya_row_value(r, _SINAR_JAYA_VESSEL_LABEL_RE))), None)
    if vessel == "-":
        vessel = None
    bl_no = next((v for r in rows[:40]
                  if (v := _sinar_jaya_row_value(r, _SINAR_JAYA_BL_LABEL_RE))), None)

    item_rows = rows[desc_header_idx + 1:]
    say_idx = next((i for i, r in enumerate(item_rows)
                     if any(_SINAR_JAYA_SAY_RE.match(_vn_text(c).strip()) for c in r)),
                    len(item_rows))
    item_rows = item_rows[:say_idx]
    amount_col = max((j for r in item_rows for j, c in enumerate(r) if _vn_num(c) is not None),
                      default=None)
    if amount_col is None:
        return None

    items: List[Dict] = []
    current: Optional[Dict] = None
    vat = None
    vat_label = None
    vat_seen = False
    grand_total = None
    for idx, r in enumerate(item_rows):
        texts = [_vn_text(c) for c in r]
        label = next((t.strip() for t in texts[:amount_col]
                      if t.strip() and not _SINAR_JAYA_SKIP_LABEL_RE.match(t.strip())), None)
        amount = _vn_num(_vn_cell(r, amount_col))
        if label:
            if _SINAR_JAYA_TOTAL_RE.match(label):
                grand_total = amount
                current = None
                continue
            if label.upper().startswith("PPN"):
                # 同一分頁只取第一次出現的 PPN，之後重複的 PPN 列略過
                # (驗證過第二列是殘留的舊版公式值，見檔案開頭區塊註解)
                if not vat_seen:
                    vat, vat_label = amount, label
                    vat_seen = True
                current = None
                continue
            current = {"description": re.sub(r"^-+\s*", "", label).strip(),
                       "amount": amount or 0, "vat": None, "_row": idx}
            items.append(current)
        elif current is not None and amount and idx - current["_row"] <= 3:
            current["amount"] += amount
            current["_row"] = idx
    for it in items:
        it.pop("_row", None)
        if not it["amount"]:
            it["amount"] = None
    items = [it for it in items if it["amount"] is not None]
    if not items:
        return None
    if vat:
        items.append({"description": vat_label, "amount": None, "vat": vat})
    if grand_total is None:
        # 沒有印 "TOTAL" 字樣的版面 (簡單收據/CUSTOM+OFC INV)：帳單合計
        # 一定是明細表最後一列有金額的那一列
        for r in reversed(item_rows):
            v = _vn_num(_vn_cell(r, amount_col))
            if v is not None:
                grand_total = v
                break

    header = {
        "invoice_no": invoice_no, "supplier": "PT. SINAR JAYA MAKMUR ABADI",
        "consignee": consignee, "invoice_date": date_text,
        "order_no": order_no, "vessel": vessel, "bl_no": bl_no,
    }
    return ({"header": header, "items": items},
            {"invoice_no": invoice_no, "total": None, "grand_total": grand_total, "final_total": None})


def _sinar_jaya_sheets(book) -> Tuple[List[Dict], List[Dict]]:
    invoices: List[Dict] = []
    totals: List[Dict] = []
    fallback_consignee = None
    for _, rows in book.sheets:
        got = _sinar_jaya_sheet(rows)
        if got:
            invoice, total = got
            if invoice["header"]["consignee"] is None:
                if fallback_consignee is None:
                    fallback_consignee = _sinar_jaya_kwitansi_consignee(book) or ""
                invoice["header"]["consignee"] = fallback_consignee or None
            invoices.append(invoice)
            totals.append(total)
    return invoices, totals


# ------------------------------------------------------------
# KWITANSI PDF (2026 年度，開給 PT. GLOSTAR INDONESIA)
# ------------------------------------------------------------
# 表頭固定 3 行：
#   1. "PT. GLOSTAR INDONESIA 006/SJM-GSI/I/'26"      → 發票編號 (年份前帶 ')
#   2. "...地址..., 03-Feb-26"                         → 發票日期
#   3. "...地址... E-JAN-067"                          → Order No. (逗號分隔
#      多個也算同一個 Order No.，照抄不拆開)
# 品項表格每一列："序號 代碼 Rp 金額"，代碼就是這一筆 kwitansi 的編號
# (例如 "006A/SJM-GSI/I/26")，整張發票可能只有 1 筆 (無子序號) 或 A/B/C
# 多筆。表格下方沒有序號、只有 "Rp 金額" 的那一列是總額，不轉成品項，
# 只拿來勾稽 (extract_total)。沒有稅金 (VAT 一律 N/A)。
_SINAR_JAYA_KWITANSI_HEADER_INV_RE = re.compile(r"(\d+/SJM-GSI{1,2}/[IVXL]+/)'(\d{2,4})")
_SINAR_JAYA_KWITANSI_DATE_RE = re.compile(r",\s*(\d{1,2})-([A-Za-z]{3})-(\d{2,4})\b")
_SINAR_JAYA_KWITANSI_ORDER_RE = re.compile(r"\b(E-[A-Z]{3}-[\d,]+)")
_SINAR_JAYA_KWITANSI_ITEM_RE = re.compile(
    # 代碼跟 "Rp" 中間偶爾多一個逗號 (文字層雜訊，例如 "012/SJM-GSI/IV/26, Rp ...")
    r"^\d+\s+(\d+[A-Z]?/SJM-GSI{1,2}/[IVXL]+/\d{2,4}),?\s*Rp\s*([\d.,\s]+)$", re.MULTILINE)
_SINAR_JAYA_KWITANSI_TOTAL_RE = re.compile(r"^Rp\s*([\d.,\s]+)$", re.MULTILINE)
# ⚠️ 已知例外 (2026-12-29 實測 155 份只有這 1 份)：051-GLOSTAR.pdf 表頭的
# 羅馬數字月份跟年份前的 "'" 被文字層拆錯位 ("050/SJM-GSI/II/I'26"，品項列
# 本身是乾淨的 "050/SJM-GSI/III/26")。這跟其他檔案「I 單純重複」不同，是
# 字元被搬到別的位置，沒有穩定規律可以還原，不要猜規則去接這種情況
# (猜錯會把發票編號的羅馬數字猜成錯的月份，比維持「低」人工覆核更糟)。
# 維持信心「低」，交給人工覆核。


def _sinar_jaya_kwitansi_amount(raw: str) -> Optional[float]:
    """印尼數字格式 ("." 千分位、"," 小數點)；文字層偶爾在數字中間多插入
    一個空白 (例如 "1 .163.280,00")，先去掉所有空白再轉換。"""
    s = re.sub(r"\s+", "", raw or "").rstrip(".,")
    if not s:
        return None
    try:
        return float(s.replace(".", "").replace(",", "."))
    except ValueError:
        return None


def _sinar_jaya_kwitansi_parse(text: str) -> Dict:
    inv_m = _SINAR_JAYA_KWITANSI_HEADER_INV_RE.search(text)
    if not inv_m:
        return {"header": {}, "items": [{}]}
    invoice_no = inv_m.group(1) + inv_m.group(2)

    invoice_date = None
    date_m = _SINAR_JAYA_KWITANSI_DATE_RE.search(text)
    if date_m:
        day, month_abbr, year = date_m.groups()
        if len(year) == 2:
            year = "20" + year
        invoice_date = _format_date_en_from_month_name(day, month_abbr, year)

    order_no = None
    order_m = _SINAR_JAYA_KWITANSI_ORDER_RE.search(text)
    if order_m:
        order_no = re.sub(r"\s+", "", order_m.group(1))

    items = [{"description": f"KWITANSI {code}", "amount": amount, "vat": None}
             for code, amount_raw in _SINAR_JAYA_KWITANSI_ITEM_RE.findall(text)
             if (amount := _sinar_jaya_kwitansi_amount(amount_raw))]
    if not items:
        return {"header": {}, "items": [{}]}

    header = {
        "invoice_no": invoice_no, "supplier": "PT. SINAR JAYA MAKMUR ABADI",
        "consignee": "PT. GLOSTAR INDONESIA", "invoice_date": invoice_date,
        "order_no": order_no,
    }
    return {"header": header, "items": items}


def _sinar_jaya_kwitansi_extract_total(text: str) -> Optional[float]:
    m = _SINAR_JAYA_KWITANSI_TOTAL_RE.search(text)
    return _sinar_jaya_kwitansi_amount(m.group(1)) if m else None


register_supplier(
    "SINAR_JAYA", "PT. SINAR JAYA MAKMUR ABADI", detect_sinar_jaya, _sinar_jaya_kwitansi_parse,
    sheet_parse=lambda book: _sinar_jaya_sheets(book)[0],
    sheet_totals=lambda book: _sinar_jaya_sheets(book)[1],
    extract_total=_sinar_jaya_kwitansi_extract_total,
)


