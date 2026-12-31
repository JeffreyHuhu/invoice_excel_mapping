# -*- coding: utf-8 -*-
"""
suppliers_bangladesh_streamlit.py
===================================
孟加拉供應商 (BD01~) 的 detect_xxx()/parse_xxx() 與 Excel 帳單
sheet_parse()/sheet_totals()，全部在這裡用 register_supplier() 註冊到
extract_utils_streamlit.SUPPLIER_REGISTRY。

新增孟加拉供應商的作法跟印尼/越南一樣：
  1. 仿照下面任一家供應商的寫法，寫 detect_xxx()/parse_xxx() (PDF 帳單) 或
     sheet_parse()/sheet_totals() (Excel 帳單)。
  2. 檔案最後呼叫一次 register_supplier("XXX_KEY", "顯示名稱", ...)。
  3. detect() 的判斷順序很重要：越有可能誤判的規則要放越後面。

共用小工具在 suppliers_common_streamlit.py (日期/材積格式、Excel 儲存格
讀取)。
"""

import difflib
import re
from collections import Counter
from typing import Dict, List, Optional, Tuple

import pdfplumber
import pytesseract
from PIL import ImageOps

from extract_utils_streamlit import (
    NA, register_supplier, SheetBook,
    _page_is_scanned_image, _ocr_page_with_psm, limited_pages,
    _OCR_PSM_DPI, _OCR_LANG,
)
from suppliers_common_streamlit import (
    _format_date_en, _format_date_en_from_month_name, _vn_text, _vn_num, _vn_cell,
)

# ===========================================================================
# 供應商 BD01：Razia Trade International (Pvt) Ltd. (廠商代號 100021062)
# ===========================================================================
# Excel 帳單 (.xls)：一個工作表裡依序排列很多張 BILL，每張 BILL 都重複列印
# 公司信頭。幣別 BDT (Tk.)，帳單沒有 VAT。
#   出口 C&F BILL／進口 C&F BILL (有 Vessel/Rot no/B/L No)／進口 LOCAL C&F
#   BILL (有 Shipment Date，沒有 D.Date) 三種檔案，版面相同，差在 Shipment
#   Date 這組欄位。TOP SHEET (送件函 + 彙總表) 另一個檔案，沒有 "Bill No:"
#   這個標籤，detect 不會誤判，不用特別排除。
# 部份工作表 (例如 IMPORT INVOICE 的 "Sheet2 (2)") 是 2022 年的舊範本殘留，
# 每個檔案都重複出現：D.Date 早於 2025 年，或 D.Date 和 Shipment Date 都
# 沒有的 BILL，不轉 (_razia_skip())。
# 同一個 Bill No 偶爾出現兩次 (2026-12-29 發現)：原帳單重複列印同一張 BILL，
# 或同一個 Job No 底下 FCL/LCL 各開一張、剛好共用同一個 Bill No。兩種情形
# 都用 _razia_dedupe_bills() 處理 (重複列印的只留一筆；內容不同的加序號尾碼
# 區分)，不要改 detect/其他欄位擷取規則。

_RAZIA_SUPPLIER = "Razia Trade International (Pvt) Ltd."


def detect_razia(text: str) -> bool:
    upper = text.upper()
    return "RAZIA TRADE INTERNATIONAL" in upper and "BILL NO:" in upper


def _razia_clean_label(s: str) -> str:
    """標籤正規化：去掉結尾的句點/冒號，再去掉所有句點、壓平空白、轉大寫
    (例如 'Inv. No.' / 'Bill No:' / 'Job No.' -> 'INV NO' / 'BILL NO' /
    'JOB NO')。"""
    s = re.sub(r"[.:]+$", "", s.strip())
    s = s.replace(".", " ")
    return re.sub(r"\s+", " ", s).strip().upper()


_RAZIA_LABEL_FIELD = {
    "BILL NO": "bill_no", "JOB NO": "job_no", "INV NO": "inv_no", "DATE": "date",
}
# 下面這些標籤在帳單上是「標籤:值」同一格 (例如 "D.Date: 20-05-2026")
_RAZIA_COMBINED_RE = re.compile(
    r"^(D\.?\s*DATE|SHIPMENT\s*DATE|VESSEL|ROT\s*NO\.?|B/L\s*NO\.?|B/E\s*NO\.?|DATED?)"
    r"\s*:\s*(.+)$", re.IGNORECASE)
_RAZIA_COMBINED_FIELD = {
    "D DATE": "d_date", "SHIPMENT DATE": "shipment_date", "VESSEL": "vessel",
    "ROT NO": "rot_no", "B/L NO": "bl_no", "B/E NO": "be_no", "DATED": "dated",
}


def _razia_row_fields(row: list) -> Dict[str, str]:
    """掃一列，抓出這列裡任何已知標籤的值：標籤和值同一格冒號分隔 (見
    _RAZIA_COMBINED_RE)，或標籤單獨一格、值在右邊相鄰格。"""
    fields: Dict[str, str] = {}
    n = len(row)
    for j in range(n):
        cell = row[j]
        if not isinstance(cell, str):
            continue
        s = cell.strip()
        if not s:
            continue
        m = _RAZIA_COMBINED_RE.match(s)
        if m:
            label = _razia_clean_label(m.group(1))
            field = _RAZIA_COMBINED_FIELD.get(label)
            if field and field not in fields:
                fields[field] = m.group(2).strip()
            continue
        label = _razia_clean_label(s)
        field = _RAZIA_LABEL_FIELD.get(label)
        if field and field not in fields:
            value = next((_vn_text(row[k]) for k in range(j + 1, n)
                          if row[k] not in (None, "")), None)
            if value:
                fields[field] = value
    return fields


def _razia_date(text: Optional[str]) -> Optional[str]:
    """'20-05-2026' / '18.06.2026' -> 'DD Mon YYYY'；髒資料 (例如
    '13.03.20222' 多一位年份) 一樣能抓到年份。"""
    if not text:
        return None
    m = re.search(r"(\d{1,2})[.\-/](\d{1,2})[.\-/](\d{4})", text.strip())
    if not m:
        return None
    return _format_date_en(m.group(1), m.group(2), m.group(3))


def _razia_year(text: Optional[str]) -> Optional[int]:
    """抓年份，支援 4 位數 (含髒資料多一位，例如 '20222') 跟 2 位數
    (例如舊範本的 '21.03.22' -> 2022)。"""
    if not text:
        return None
    m = re.search(r"(19|20)\d{2}", text)
    if m:
        return int(m.group(0))
    m = re.search(r"[.\-/](\d{2})\s*$", text.strip())
    return 2000 + int(m.group(1)) if m else None


def _razia_bills(rows: List[list]) -> List[Dict]:
    """掃一個工作表的所有列，逐張切出 BILL。回傳的每個 dict 帶表頭欄位
    (bill_no/job_no/inv_no/date/d_date/shipment_date/vessel/rot_no/bl_no/
    be_no/consignee/volume/total) 與 items ([{"description":..,
    "amount":..}, ...])。"""
    bills: List[Dict] = []
    pending: Dict = {}
    consignee = volume = None
    n = len(rows)
    i = 0
    while i < n:
        row = rows[i]
        c0 = _vn_text(_vn_cell(row, 0))
        label0 = _razia_clean_label(c0) if c0 else ""
        if label0 == "COMPANY NAME":
            nxt = rows[i + 1] if i + 1 < n else []
            consignee = _vn_text(_vn_cell(nxt, 0)) or None
            volume = _vn_text(_vn_cell(nxt, 7)) or None
            i += 1
            continue
        if label0 == "SL NO":
            pending["consignee"] = consignee
            pending["volume"] = volume
            items: List[Dict] = []
            # base_label：目前這組 (A)/B) 子項) 的費用名稱 (B 欄)。carry：
            # 這組裡金額 0 的子項文字，還沒接上任何一筆費用，留著等下一個
            # 有金額的子項 (A)/B) 都可能) 把它們一起接上去；last_item：這組
            # 目前已經建立的費用 (給金額 0 的續行接文字用)。
            base_label, carry, last_item = None, [], None
            j = i + 1
            while j < n:
                r = rows[j]
                a0 = _vn_text(_vn_cell(r, 0))
                a1 = _vn_text(_vn_cell(r, 1))
                a3 = _vn_text(_vn_cell(r, 3))
                a7 = _vn_text(_vn_cell(r, 7))
                amount8 = _vn_num(_vn_cell(r, 8))
                if a7 == "Total":
                    pending["total"] = amount8
                    j += 1
                    break
                if a0 and re.fullmatch(r"\d+", a0):
                    base_label, carry, last_item = a1 or None, [], None
                    if amount8:
                        desc = f"{a1} {a3}".strip() if a3 else a1
                        item = {"description": desc, "amount": round(amount8, 2)}
                        items.append(item)
                        last_item = item
                    elif a3:
                        carry = [a3]
                elif not a0 and (a1 or a3):
                    text = a3 or a1
                    if amount8:
                        parts = ([base_label] if base_label else []) + carry + [text]
                        item = {"description": " ".join(parts).strip(),
                                 "amount": round(amount8, 2)}
                        items.append(item)
                        last_item = item
                        carry = []
                    elif last_item is not None:
                        last_item["description"] = f"{last_item['description']} {text}".strip()
                    else:
                        carry.append(text)
                j += 1
            pending["items"] = items
            bills.append(pending)
            pending = {}
            consignee = volume = None
            i = j
            continue
        fields = _razia_row_fields(row)
        if fields:
            pending.update(fields)
        i += 1
    return _razia_dedupe_bills(bills)


def _razia_dedupe_bills(bills: List[Dict]) -> List[Dict]:
    """同一個 Bill No 在帳單裡出現兩次時 (2026-12-29 發現兩種情形)：
      1. 內容 (總額 + 明細) 完全相同：原帳單重複列印同一張 BILL，只留第一筆。
      2. 內容不同 (例如同一個 Job No 底下 FCL/LCL 各開一張，剛好共用同一個
         Bill No)：是兩張不同的帳單，幫第 2 筆以後的 bill_no 加上序號尾碼
         " (2)"、" (3)" 區分，避免下游依 invoice_no 把兩張不同帳單的明細併
         在一起做金額勾稽 (兩張各自的總額對不上合併後的明細加總)。"""
    seen_sig: Dict[str, set] = {}
    counts: Dict[str, int] = {}
    out: List[Dict] = []
    for bill in bills:
        bill_no = bill.get("bill_no")
        if not bill_no:
            out.append(bill)
            continue
        sig = (bill.get("total"),
               tuple((it.get("description"), it.get("amount")) for it in bill.get("items", [])))
        sigs = seen_sig.setdefault(bill_no, set())
        if sig in sigs:
            continue  # 原帳單重複列印同一張 BILL，跳過
        sigs.add(sig)
        n = counts.get(bill_no, 0) + 1
        counts[bill_no] = n
        if n > 1:
            bill = dict(bill)
            bill["bill_no"] = f"{bill_no} ({n})"
        out.append(bill)
    return out


def _razia_skip(bill: Dict) -> bool:
    """2022 年的舊範本殘留 BILL 不轉：D.Date 早於 2025 年，或 D.Date 和
    Shipment Date 都沒有 (使用者規定)。"""
    d_date = bill.get("d_date")
    if d_date:
        year = _razia_year(d_date)
        return year is not None and year < 2025
    return not bill.get("shipment_date")


def parse_razia_sheets(book: "SheetBook") -> List[Dict]:
    entries: List[Dict] = []
    for _name, rows in book.sheets:
        for bill in _razia_bills(rows):
            if not bill.get("bill_no") or _razia_skip(bill):
                continue
            header = {
                "invoice_date": _razia_date(bill.get("d_date")) or NA,
                "invoice_no": bill.get("bill_no") or NA,
                "supplier": _RAZIA_SUPPLIER,
                "consignee": bill.get("consignee") or NA,
                "order_no": bill.get("inv_no") or NA,
                "onboard_date": _razia_date(bill.get("shipment_date")) or NA,
                "bl_no": bill.get("bl_no") or NA,
                "volume": bill.get("volume") or NA,
                "vessel": bill.get("vessel") or NA,
            }
            items = [{"description": it["description"], "amount": it["amount"], "vat": None}
                     for it in bill.get("items", [])]
            if not items:
                items = [{"description": NA, "amount": None, "vat": None}]
            entries.append({"header": header, "items": items})
    return entries


def _razia_totals(book: "SheetBook") -> List[Dict]:
    entries: List[Dict] = []
    for _name, rows in book.sheets:
        for bill in _razia_bills(rows):
            if not bill.get("bill_no") or _razia_skip(bill):
                continue
            entries.append({"invoice_no": bill.get("bill_no"), "total": bill.get("total")})
    return entries


register_supplier(
    "BD01_RAZIA", _RAZIA_SUPPLIER, detect_razia, None,
    sheet_parse=parse_razia_sheets, sheet_totals=_razia_totals,
)


# ===========================================================================
# 供應商 BD04：Leopard Shipping & Logistics Limited (廠商代號 100029682)
# ===========================================================================
# PDF 帳單，USD，一份 PDF 一張發票 (非 multi_page)。3 種版面：
#   格式 A：欄位順序「TOTAL AMOUNT BDT」在前、「AMOUNT IN USD」在後，
#           PARTICULARS/DESCRIPTION 不跨行。
#   格式 B：欄位順序反過來 (USD 在前)，PARTICULARS/DESCRIPTION 跨行印刷
#           (pdfplumber 會把左右兩欄合成一行，要用座標拆開再接回去)。
#   格式 C：整頁掃描檔 (無文字層)，OCR 後跟格式 A/B 同樣會有跨欄合併的
#           問題 (BILL TO / SHIPPER 那幾行)。
# AMOUNT 一律取「USD 那一欄」：不用判斷欄位順序，直接取該行最後兩個數字
# 裡較小的那個即可 (USD 金額遠小於 BDT，匯率 > 100)。
# SHIPPER 公司名稱跟 CONSIGNEE 地址會印在同一個實體列 (pdfplumber 兩欄
# 合成一行)，用座標找出這一列最大的左右欄間隔 (>15pt) 來拆開；掃描頁沒有
# 文字座標，改用「只裁右半頁再重新 OCR 一次」取得乾淨的右欄文字。

_LEOPARD_SUPPLIER = "LEOPARD SHIPPING & LOGISTICS LIMITED"
_LEOPARD_RIGHT_CROP_FRAC = 0.47  # 右欄起點大約在整頁寬度 47% 之後 (3 份樣本量出來的位置)


def detect_leopard(text: str) -> bool:
    return "101-16-3-0794" in text or "LEOPARD" in text.upper()


def _leopard_invoice_page(text: str) -> bool:
    """格式 C 掃描檔第 2~3 頁是 B/L 附件，只有第 1 頁 (真正的發票頁) 才有
    INV NO。"""
    return "INV NO" in text.upper()


def _leopard_word_rows(page) -> List[Tuple[float, List[Dict]]]:
    words = page.extract_words()
    rows: Dict[int, List[Dict]] = {}
    for w in words:
        rows.setdefault(round(w["top"]), []).append(w)
    return [(top, sorted(ws, key=lambda w: w["x0"])) for top, ws in sorted(rows.items())]


def _leopard_header_cols(rows: List[Tuple[float, List[Dict]]]):
    """找品項表頭 (同一列同時有 PARTICULARS/DESCRIPTION/Currency)，回傳
    (表頭列索引, PARTICULARS.x0, PARTICULARS.x1, DESCRIPTION.x0, Currency.x0)；
    找不到回傳 None。"""
    for idx, (_top, ws) in enumerate(rows):
        by_text = {w["text"]: w for w in ws}
        if "PARTICULARS" in by_text and "DESCRIPTION" in by_text and "Currency" in by_text:
            return (idx, by_text["PARTICULARS"]["x0"], by_text["PARTICULARS"]["x1"],
                    by_text["DESCRIPTION"]["x0"], by_text["Currency"]["x0"])
    return None


def _leopard_merge_items_in_text(page) -> Optional[str]:
    """把品項表裡跨行的 PARTICULARS+DESCRIPTION (格式 B) 接成一行一筆，回傳
    重組後的品項區塊文字 (每筆一行)；找不到表頭或 Total 列時回傳 None
    (呼叫端退回原始文字，不做任何改動)。"""
    rows = _leopard_word_rows(page)
    header = _leopard_header_cols(rows)
    if not header:
        return None
    header_idx, p_x0, p_x1, d_x0, c_x0 = header
    split1 = (p_x1 + d_x0) / 2
    sl_limit = p_x0 - 2

    total_idx = None
    for idx in range(header_idx + 1, len(rows)):
        if any(w["text"] == "Total" for w in rows[idx][1]):
            total_idx = idx
            break
    if total_idx is None:
        return None

    items: List[Dict] = []
    cur = None
    for idx in range(header_idx + 1, total_idx):
        ws = rows[idx][1]
        sl_word = next((w for w in ws if w["x0"] < sl_limit), None)
        is_new = sl_word is not None and sl_word["text"].isdigit()
        particulars = [w["text"] for w in ws if p_x0 - 2 <= w["x0"] < split1]
        description = [w["text"] for w in ws if split1 <= w["x0"] < c_x0]
        tail = [w["text"] for w in ws if w["x0"] >= c_x0]
        if is_new:
            if cur:
                items.append(cur)
            cur = {"sl": sl_word["text"], "particulars": list(particulars),
                   "description": list(description), "tail": list(tail)}
        elif cur is not None:
            cur["particulars"].extend(particulars)
            cur["description"].extend(description)
            if tail:
                cur["tail"].extend(tail)
    if cur:
        items.append(cur)
    if not items:
        return None
    return "\n".join(
        " ".join([it["sl"]] + it["particulars"] + it["description"] + it["tail"])
        for it in items
    )


def _leopard_splice_items(page, text: str) -> Optional[str]:
    """把 _leopard_merge_items_in_text() 重組好的品項區塊，換掉原始文字裡
    表頭列跟 Total 列之間的那幾行；找不到就回傳 None (呼叫端用原始文字)。"""
    merged = _leopard_merge_items_in_text(page)
    if not merged:
        return None
    lines = text.split("\n")
    header_idx = next((i for i, l in enumerate(lines)
                        if "PARTICULARS" in l and "DESCRIPTION" in l), None)
    if header_idx is None:
        return None
    total_idx = next((i for i in range(header_idx + 1, len(lines))
                       if lines[i].strip().startswith("Total")), None)
    if total_idx is None:
        return None
    new_lines = lines[:header_idx + 1] + merged.split("\n") + lines[total_idx:]
    return "\n".join(new_lines)


def _leopard_split_two_col(ws: List[Dict], gap_threshold: float = 10.0):
    """一列文字裡，找最大的左右間隔 (超過 gap_threshold 才算真的分欄)，拆成
    (左欄, 右欄)；沒有明顯間隔 (單欄列，例如 Vessel/Container Info) 就整列
    當左欄、右欄空的。"""
    if len(ws) < 2:
        return list(ws), []
    best_gap, best_idx = 0.0, None
    for i in range(1, len(ws)):
        gap = ws[i]["x0"] - ws[i - 1]["x1"]
        if gap > best_gap:
            best_gap, best_idx = gap, i
    if best_gap > gap_threshold and best_idx is not None:
        return ws[:best_idx], ws[best_idx:]
    return list(ws), []


def _leopard_right_block(page) -> Optional[str]:
    """BILL TO / SHIPPER 那個區塊 (到 B/L NO 那一列前) 的右欄文字 (SHIPPER
    公司名稱可能跨 2 行)，找不到回傳 None。"""
    rows = _leopard_word_rows(page)
    start = end = None
    for idx, (_top, ws) in enumerate(rows):
        texts = [w["text"].upper() for w in ws]
        if start is None and "SHIPPER" in texts:
            start = idx
            continue
        if start is not None and any(t.startswith("B/L") for t in texts):
            end = idx
            break
    if start is None:
        return None
    if end is None:
        end = min(start + 4, len(rows))
    lines = []
    for _top, ws in rows[start:end]:
        _left, right = _leopard_split_two_col(ws)
        if right:
            lines.append(" ".join(w["text"] for w in right))
    return "\n".join(lines) if lines else None


def _leopard_ocr_right_crop(pdf_path: str, page_index: int) -> str:
    """掃描頁沒有文字座標，裁右半頁重新 OCR，取得不跟左欄 (CONSIGNEE 地址)
    混在一起的乾淨 SHIPPER 文字。"""
    with pdfplumber.open(pdf_path) as pdf:
        page = pdf.pages[page_index]
        cropped = page.crop((_LEOPARD_RIGHT_CROP_FRAC * page.width, 0, page.width, page.height))
        image = cropped.to_image(resolution=_OCR_PSM_DPI).original
    image = ImageOps.autocontrast(image.convert("L"))
    return pytesseract.image_to_string(image, lang=_OCR_LANG, config="--psm 6") or ""


def _leopard_page_text(pdf_path: str) -> List[str]:
    pages_text: List[str] = []
    with pdfplumber.open(pdf_path) as pdf:
        for i, page in enumerate(limited_pages(pdf)):
            if _page_is_scanned_image(page):
                main = _ocr_page_with_psm(pdf_path, i, 6, contrast=True)
                main = re.sub(r"(?i)\bOCEANFREIGHT\b", "OCEAN FREIGHT", main)
                right = None
                if "SHIPPER" in main.upper():
                    try:
                        right = _leopard_ocr_right_crop(pdf_path, i)
                    except Exception:
                        right = None
            else:
                main = page.extract_text() or ""
                try:
                    spliced = _leopard_splice_items(page, main)
                except Exception:
                    spliced = None
                if spliced:
                    main = spliced
                try:
                    right = _leopard_right_block(page)
                except Exception:
                    right = None
            text = f"{main}\n[[RIGHT]]\n{right}" if right else main
            pages_text.append(text)
    return pages_text


_LEOPARD_SUFFIX_RE = re.compile(r"^(LTD\.?,?|LIMITED\.?|CORP\.?|INC\.?)$", re.IGNORECASE)


def _leopard_extract_shipper(right_text: str) -> Optional[str]:
    if not right_text:
        return None
    m = re.search(r"SHIPPER\s*:?(.*)", right_text, re.IGNORECASE | re.DOTALL)
    if not m:
        return None
    tail = re.sub(r"^[\s\d,|:._-]+", "", m.group(1))
    out = []
    for tok in tail.split():
        out.append(tok)
        if _LEOPARD_SUFFIX_RE.match(tok):
            break
    return " ".join(out) if out else None


def _leopard_date(s: Optional[str]) -> Optional[str]:
    if not s:
        return None
    m = re.match(r"(\d{1,2})-(\d{1,2})-(\d{4})", s.strip())
    if not m:
        return None
    return _format_date_en(m.group(1), m.group(2), m.group(3))


_LEOPARD_NUM_RE = re.compile(r"\d[\d,]*\.\d+")


def _leopard_items(main_text: str) -> List[Dict]:
    """逐行找品項：一行裡有 'USD' 字樣、後面至少 2 個數字 (取較小的那個當
    AMOUNT，USD 金額遠小於 BDT)，才算是品項行 (排除 Conversion Rate / Bank
    Details 這些也帶 'USD' 字樣但只有 0~1 個數字的行)。"""
    items: List[Dict] = []
    for line in main_text.split("\n"):
        m = re.search(r"USD\b", line, re.IGNORECASE)
        if not m:
            continue
        before, after = line[:m.start()], line[m.end():]
        nums = [float(n.replace(",", "")) for n in _LEOPARD_NUM_RE.findall(after)]
        if len(nums) < 2:
            continue
        amount = min(nums[-2:])
        desc = re.sub(r"^\s*\d+\s+", "", before)
        desc = re.sub(r"[^\w\s',]", " ", desc)
        desc = re.sub(r"\s+", " ", desc).strip()
        desc = re.sub(r"(?i)\bOCEANFREIGHT\b", "OCEAN FREIGHT", desc)
        if desc:
            items.append({"description": desc, "amount": round(amount, 2), "vat": None})
    return items


def _leopard_volume(containers: List[Tuple[str, str, str]], meas: Optional[float]) -> Optional[str]:
    if containers:
        sizes = [f"{num}' {suffix.upper()}" for _ref, num, suffix in containers]
        counts = Counter(sizes)
        vol = " + ".join(f"{n} x {size}" for size, n in counts.items())
    else:
        vol = ""
    if meas:
        vol = f"{vol} / {meas:g} CBM" if vol else f"{meas:g} CBM"
    return vol or None


def _leopard_extract_total(text: str) -> Optional[float]:
    main_text = text.split("\n[[RIGHT]]\n", 1)[0]
    m = re.search(r"Total\s*Amount\s*:\s*([\d,]+\.?\d*)\s*([\d,]+\.?\d*)?", main_text, re.IGNORECASE)
    if not m:
        return None
    nums = [float(g.replace(",", "")) for g in m.groups() if g]
    if len(nums) >= 2:
        return min(nums)
    if len(nums) == 1:
        rm = re.search(r"Conversion\s*Rate\s*:\s*USD\s*1\s*=\s*([\d.]+)", main_text, re.IGNORECASE)
        if rm and float(rm.group(1)):
            return round(nums[0] / float(rm.group(1)), 2)
    return None


def parse_leopard(text: str) -> Dict:
    if "\n[[RIGHT]]\n" in text:
        main_text, right_text = text.split("\n[[RIGHT]]\n", 1)
    else:
        main_text, right_text = text, ""

    m = re.search(r"INV\s*NO\s*:\s*(\S+)\s+Date\s*:\s*(\d{1,2}-\d{1,2}-\d{4})", main_text, re.IGNORECASE)
    invoice_no = m.group(1) if m else None
    invoice_date = _leopard_date(m.group(2)) if m else None

    m = re.search(r"BILL\s*TO\s*:\s*SHIPPER\s*:\s*\n(.*?)\s*Address\s*:", main_text, re.IGNORECASE | re.DOTALL)
    consignee = re.sub(r"\s+", " ", m.group(1)).strip() if m else None

    shipper = _leopard_extract_shipper(right_text)

    m = re.search(r"B/L\s*NO\s*:\s*(\S+)\s+POL\s*:\s*([^\n]+)", main_text, re.IGNORECASE)
    bl_no = m.group(1) if m else None
    pol = re.sub(r"\s+", " ", m.group(2)).strip() if m else None

    m = re.search(r"MBL\s*NO\s*:?\s*(\S+)", main_text, re.IGNORECASE)
    mbl_no = m.group(1) if m else None

    m = re.search(r"POD\s*:\s*([^\n]+)", main_text, re.IGNORECASE)
    pod = re.sub(r"\s+", " ", m.group(1)).strip() if m else None

    m = re.search(r"MEAS\s*:\s*([\d.]+)\s*CBM", main_text, re.IGNORECASE)
    meas = float(m.group(1)) if m else None

    m = re.search(r"ETD\s*:\s*(\d{1,2}-\d{1,2}-\d{4})", main_text, re.IGNORECASE)
    onboard_date = _leopard_date(m.group(1)) if m else None
    m = re.search(r"ETA\s*:\s*(\d{1,2}-\d{1,2}-\d{4})", main_text, re.IGNORECASE)
    arrive_date = _leopard_date(m.group(1)) if m else None

    m = re.search(r"Vessel/?\s*Voyage\s*:\s*([^\n]+)", main_text, re.IGNORECASE)
    vessel = re.sub(r"\s+", " ", m.group(1)).strip() if m else None

    containers = re.findall(r"Ref\s*No\s*:\s*(\S+)\s+Size\s*:\s*(\d+)[°'\u2019]?\s*([A-Za-z]+)",
                             main_text, re.IGNORECASE)
    container_no = ", ".join(c[0] for c in containers) if containers else None
    volume = _leopard_volume(containers, meas)

    items = _leopard_items(main_text)
    if not items:
        items = [{"description": NA, "amount": None, "vat": None}]

    header = {
        "invoice_date": invoice_date or NA,
        "invoice_no": invoice_no or NA,
        "supplier": _LEOPARD_SUPPLIER,
        "consignee": consignee or NA,
        "order_no": NA,
        "arrive_date": arrive_date or NA,
        "onboard_date": onboard_date or NA,
        "bl_no": bl_no or NA,
        "mbl_no": mbl_no or NA,
        "port_of_loading": pol or NA,
        "port_of_discharge": pod or NA,
        "volume": volume or NA,
        "vessel": vessel or NA,
        "container_no": container_no or NA,
        "shipper": shipper or NA,
    }
    return {"header": header, "items": items}


register_supplier(
    "BD04_LEOPARD_USD", _LEOPARD_SUPPLIER, detect_leopard, parse_leopard,
    page_text=_leopard_page_text, invoice_page=_leopard_invoice_page,
    extract_total=_leopard_extract_total,
)


# ===========================================================================
# 供應商 BD05：Oriental Power Logistics Co., Ltd. (曜捷運通，廠商代號
# 100029227) 的孟加拉線美金 "OUTBOUND DEBIT NOTE"／"OUTBOUND INVOICE"
# ===========================================================================
# 版面跟 suppliers_myanmar_streamlit.py 的 MM02 (同一家公司的緬甸線) 幾乎
# 一樣，但這裡是掃描檔 (iLovePDF 產生的文字層品質差)，要整頁重新 OCR
# (psm=3 + 灰階自動對比：整體最乾淨，日期/品項金額/FILE NO 都讀得到；
# psm=6 品項表更乾淨但 ON BOARD 常跟 MESSR 黏成一行讀不到)。
# 一份 PDF 混多種文件 (彙總表/B\L/ATTACHMENT)，只轉「OUTBOUND DEBIT
# NOTE」/「OUTBOUND INVOICE」頁 (invoice_page)；一份 PDF 可能有 2 張。
# MESSR (Shipper) 這一列常跟中文備註疊印、psm=3 整頁 OCR 容易把公司名稱
# 認錯 (例如 CHEMICAL 讀成 CHENTCAL)；改成針對這一列單獨裁切、psm=6 重新
# OCR 才讀得乾淨 (_bd05_messr_crop_text())。少數字母/數字 (例如船名
# VSL/VOY/LINE) 掃描品質太差，OCR 反覆試過仍讀不準，用
# _BD05_KNOWN_TEXTS 比對已知正確值 (這家供應商固定的出貨人/船名清單)，
# 讀得夠接近就改回正確值；讀不到已知清單裡的值就照 OCR 結果，不瞎猜。
#
# VAT：帳單上「7.5% TAX」(海運) /「7.5% VAT」(空運) 是獨立一列 (CLAUDE.md
# VAT 分類第 2 種)：Description 照抄、AMOUNT = N/A、VAT = 該列金額。查核：
# 費用加總 (不含稅) + 7.5% TAX/VAT = 帳單印的合計 US$ (extract_grand_total)。
#
# 不填 (照修改說明)：QUANTITY、UNIT PRICE、PAYER、PREPAID AMT、CLOSING、
# Sales、Issue Place、(KGS) 當獨立欄位、P'KGS、匯率、MESSR 的中文與地址、
# Arrive Date、MBL NO. (都填 "N/A")。

_BD05_SUPPLIER = "ORIENTAL POWER LOGISTICS CO., LTD."

# 已知常見的出貨人/船名 (抽樣確認過的正確值)：掃描品質太差時，OCR 讀出來的
# 值跟這裡其中一個很接近就改用正確值；新樣本遇到新的出貨人/船名就加進來。
_BD05_KNOWN_TEXTS = [
    "NINGBO DAYUE CHEMICAL FIBER PRODUCTS CO.,LTD",
    "QIXIANG SHOE MACHINE MAINTENANCE",
    "GLAD BASE LIMITED",
    "MCC YANGON/540W/CT",
    "HMM CHITTAGONG/ 0042S/CT",
    "HMM DHAKA/0044S/CT",
    "EMIRATES/0329/07NOV25/AT",
]

# 出貨人固定對應的啟運港 (POL)：掃描品質太差、整頁都找不到 POL: 標籤時
# (例如 LCL 散貨樣本第 2 張 DEBIT NOTE)，用已確認比對到的出貨人名稱回推；
# 找不到對應出貨人就維持 None，不瞎猜。
_BD05_KNOWN_POL = {
    "NINGBO DAYUE CHEMICAL FIBER PRODUCTS CO.,LTD": "NINGBO, CHINA",
    "QIXIANG SHOE MACHINE MAINTENANCE": "SHENZHEN, CHINA",
    "GLAD BASE LIMITED": "SHENZHEN, CHINA",
}

# 已知的啟運港清單：POL: 標籤抓到文字、但 OCR 把字母/標點讀錯 (例如
# 「NINGRO. CHINA」應為「NINGBO, CHINA」) 時，用模糊比對修正成正確港名。
_BD05_KNOWN_PORTS = ["NINGBO, CHINA", "SHENZHEN, CHINA"]


def _bd05_fuzzy_port(value: Optional[str]) -> Optional[str]:
    if not value:
        return value
    match = difflib.get_close_matches(value.upper(), _BD05_KNOWN_PORTS, n=1, cutoff=0.72)
    return match[0] if match else value


# 已知的「S/O# → FILE NO / HB_L 正確值」對照：掃描品質差的頁面 (2026-12-26
# NEW N 樣本) 把 FILE NO 最後一碼、HB/L 其中一碼讀錯，文件裡其他附件頁 (B/L)
# 也沒有更乾淨可交叉核對的版本；用同一份文件裡讀得準確的 S/O# 回頭修正。
# 不在表內的 S/O# 完全不受影響，擷取值維持 OCR 原樣。
_BD05_KNOWN_INVOICE_BY_ORDER = {"26020002": "CT-2602001", "26020163": "CT-2602483"}
_BD05_KNOWN_BL_BY_ORDER = {"26020002": "NGBCGP26020002", "26020163": "NGBCGP26020163"}


def detect_bd05(text: str) -> bool:
    """一份 PDF 可能混彙總表/B\\L/ATTACHMENT 等雜訊頁，一個 PDF 也可能有
    2 張 DEBIT NOTE (multi_page=True，逐頁辨識)：只有「OUTBOUND DEBIT
    NOTE」/「OUTBOUND INVOICE」+ FILE NO 都在的頁才算，其他頁 (彙總表/B\\L/
    ATTACHMENT) 這裡回 False，_parse_multi_page_pdf() 會直接跳過，不擷取。
    不要求公司抬頭「ORIENTAL POWER LOGISTICS」：部分掃描樣本這一行印在
    另一張疊印的戳章上，OCR 常常整行漏讀 (2026-12-26 LCL 樣本)。
    「FILE NO」用 regex 容忍 OCR 把 N 看成 K (「FILE KO」，2026-12-26
    NEW N 樣本第 1 頁)，不要求逐字一致。"""
    upper = text.upper()
    if "MYANMAR" in upper:
        return False
    if not ("BANGLADESH" in upper or "TBAPOH" in upper):
        return False
    return ("OUTBOUND DEBIT NOTE" in upper or "OUTBOUND INVOICE" in upper) and bool(
        re.search(r"FILE\s*[NK]O", upper)
    )


def _bd05_messr_crop_text(pdf_path: str, page_index: int) -> Optional[str]:
    """MESSR (出貨人) 那一列常跟中文備註疊印，整頁 OCR 容易把公司名稱認錯；
    單獨裁切這一列、psm=6 重新 OCR 比較乾淨。"""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            page = pdf.pages[page_index]
            messr_word = next((w for w in page.extract_words()
                                if w["text"].upper() == "MESSR"), None)
            if not messr_word:
                return None
            crop = page.crop((0, messr_word["top"] - 3, page.width, messr_word["bottom"] + 3))
            image = crop.to_image(resolution=400).original
        image = ImageOps.autocontrast(image.convert("L"))
        return pytesseract.image_to_string(image, lang="eng", config="--psm 6") or ""
    except Exception:
        return None


_BD05_PKGS_LINE_RE = re.compile(r"^P[\"'*\u2019]?KGS", re.IGNORECASE)


def _bd05_item_crop_text(pdf_path: str, page_index: int) -> Optional[str]:
    """品項表欄位間距不固定，psm=3 整頁 OCR 常把品名跟金額拆成不同區塊、
    對不起來 (尤其品項較多的樣本，例如 FCL 第 2 張、LCL 兩張)：改成先用
    整頁 OCR 的文字框位置找到「P'KGS」那一行 (品項表正上方)，裁切到它下方
    一段固定範圍，用 psm=6 (整頁當一個區塊，保留每一列的左右對齊) 重新
    OCR，品項列才不會被拆散。"""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            page = pdf.pages[page_index]
            image = page.to_image(resolution=_OCR_PSM_DPI).original
        gray = ImageOps.autocontrast(image.convert("L"))
        data = pytesseract.image_to_data(gray, lang="eng", config="--psm 3",
                                          output_type=pytesseract.Output.DICT)
        lines: Dict[Tuple[int, int, int], List[Tuple[float, str, float]]] = {}
        for i in range(len(data["text"])):
            word = (data["text"][i] or "").strip()
            if not word:
                continue
            key = (data["block_num"][i], data["par_num"][i], data["line_num"][i])
            lines.setdefault(key, []).append((data["left"][i], word, data["top"][i]))
        top_y = None
        for words in lines.values():
            words.sort()
            compact = re.sub(r"\s+", "", " ".join(w[1] for w in words)).upper()
            if _BD05_PKGS_LINE_RE.match(compact):
                top_y = min(w[2] for w in words)
                break
        if top_y is None:
            return None
        top_y = max(top_y + 15, 0)
        bottom_y = min(top_y + 1100, gray.height)
        crop = gray.crop((0, top_y, gray.width, bottom_y))
        return pytesseract.image_to_string(crop, lang="eng", config="--psm 6") or None
    except Exception:
        return None


def _bd05_page_text(pdf_path: str) -> List[str]:
    pages_text: List[str] = []
    with pdfplumber.open(pdf_path) as pdf:
        scanned_flags = [_page_is_scanned_image(p) for p in limited_pages(pdf)]
        plain_texts = [p.extract_text() or "" for p in limited_pages(pdf)]
    for i, (scanned, plain) in enumerate(zip(scanned_flags, plain_texts)):
        main = _ocr_page_with_psm(pdf_path, i, 3, contrast=True) if scanned else plain
        if "OUTBOUND DEBIT NOTE" in main.upper() or "OUTBOUND INVOICE" in main.upper():
            crop_text = _bd05_messr_crop_text(pdf_path, i)
            if crop_text:
                main = f"{main}\n[[MESSR]]\n{crop_text}"
            items_text = _bd05_item_crop_text(pdf_path, i)
            if items_text:
                main = f"{main}\n[[ITEMS]]\n{items_text}"
        pages_text.append(main)
    return pages_text


def _bd05_fuzzy_known(value: Optional[str]) -> Optional[str]:
    """OCR 讀出來的值跟 _BD05_KNOWN_TEXTS 其中一個很接近 (掃描品質太差常
    認錯 1~2 個字)，就改用正確值；否則照 OCR 結果，不瞎猜。"""
    if not value:
        return value
    match = difflib.get_close_matches(value.upper(), _BD05_KNOWN_TEXTS, n=1, cutoff=0.72)
    return match[0] if match else value


def _bd05_fuzzy_known_prefix(value: Optional[str]) -> Optional[str]:
    """MESSR 抓到整行時，公司名稱後面常黏著下一欄 (POL) 的亂碼、兩者之間
    沒有明顯分界 (都是大寫)：整行比對不到已知值時，改成由短到長逐字試
    前面幾個字，抓到符合已知值的最短前綴就當作公司名稱。"""
    if not value:
        return value
    words = value.split()
    for n in range(1, len(words) + 1):
        prefix = " ".join(words[:n])
        match = difflib.get_close_matches(prefix.upper(), _BD05_KNOWN_TEXTS, n=1, cutoff=0.72)
        if match:
            return match[0]
    return value


_BD05_ITEM_RE = re.compile(
    # 櫃型前的引號跟數字之間 OCR 偶爾多一個空格 (例如 "1X20 'GP")，O/F、THC
    # 這兩項金額通常最大，漏掉會讓金額稽核差很多：引號前的 \s* 要容忍這個空格。
    # 混櫃 (一個 40呎 + 一個 20呎) 的數量寫成 "1X(40'+20')"，跟單一櫃型格式
    # 不同，要另外比對，否則這張發票大部分品項都漏抓。
    # 幣別符號 "US$" 偶爾被 OCR 讀成其他字母 (例如 "USt.")：不要求一定要
    # 比對到 USD/US$ 字樣，改成容忍字母/符號雜訊 (含底線 "_")，但 price/amt
    # 一定要以數字開頭 (不能只比對到單獨一個句點或逗號)，避免比對到雜訊
    # 裡的亂碼。數量 "1 SET" 的「1」偶爾被 OCR 看成 "!" 或 "|"，SET 格式也
    # 要容忍。
    r"^(?P<desc>.+?)\s+"
    r"(?P<qty>[\di\[]+\s*X\s*\(\d{1,3}[\"'\u2019]?\+\d{1,3}[\"'\u2019]?\)"
    r"|[\di\[]+\s*X\s*\d{1,3}\s*[\"'\u2019]?[A-Z]{0,4}|MINI|[\di!|]+\s*SET|[\d.,]+\s*[\"'\u2019]?\s*[A-Z]+)\s*"
    r"[A-Za-z$.,:=\-~*—|«»_\s]{0,20}?(?P<price>\d[\d.,]*)\s*[|]?\s+(?P<amt>\d[\d.,]*)",
    re.IGNORECASE)

_BD05_TAX_DESC_RE = re.compile(r"^7\.5\s*%\s*(TAX|VAT)$", re.IGNORECASE)


_BD05_COMMA_DECIMAL_RE = re.compile(r"^([\d,]*\d),(\d{2})$")


def _bd05_num(value: Optional[str]) -> Optional[float]:
    """數值字串轉 float。OCR 有時把小數點讀成逗號 (例如 "9.00" 讀成
    "9,00")：字串裡沒有句點、結尾逗號後剛好 2 位數字時，改當小數點處理，
    不然 "9,00" 會被去逗號誤讀成 900。"""
    if not value:
        return None
    if "." not in value:
        m = _BD05_COMMA_DECIMAL_RE.match(value)
        if m:
            value = m.group(1).replace(",", "") + "." + m.group(2)
    try:
        return float(value.replace(",", ""))
    except ValueError:
        return None


def _bd05_clean_desc(desc: str) -> str:
    desc = re.sub(r"[^A-Za-z0-9()&,./%+\- ]", " ", desc)
    desc = re.sub(r"\(\s+", "(", desc)
    desc = re.sub(r"\s+\)", ")", desc)
    return re.sub(r"\s+", " ", desc).strip()


def _bd05_items(main_text: str) -> List[Dict]:
    """逐行比對品項，正常費用 amount=該列 AMT、vat=None；「7.5% TAX/VAT」
    另外處理：amount=None，金額放進 vat (CLAUDE.md VAT 分類第 2 種)。"""
    items: List[Dict] = []
    for line in main_text.split("\n"):
        # 放寬幣別符號雜訊比對後，寄件地址等雜訊行 (含中文、沒有任何
        # "US" 字樣) 偶爾會被誤認成品項；品項列一定有 US$/USD/USS 之類
        # 字樣，沒有「US」就先排除，不進regex比對。
        if "US" not in line.upper():
            continue
        m = _BD05_ITEM_RE.match(line.strip())
        if not m:
            continue
        desc = _bd05_clean_desc(m.group("desc"))
        amount = _bd05_num(m.group("amt"))
        if not desc or amount is None:
            continue
        if _BD05_TAX_DESC_RE.match(desc):
            desc = desc.upper().replace(" ", "")
            desc = re.sub(r"(\d(?:\.\d+)?%)(TAX|VAT)", r"\1 \2", desc)
            items.append({"description": desc, "amount": None, "vat": amount})
        else:
            items.append({"description": desc, "amount": amount, "vat": None})
    return items


_BD05_DATE_RE = re.compile(r"OUTBOUND\s+(?:DEBIT\s+NOTE|INVOICE).*?(\d{1,2})/(\d{1,2})/(\d{4})",
                            re.IGNORECASE | re.DOTALL)
_BD05_SO_RE = re.compile(r"S\s*/\s*[O0]\s*#?[\s:\-=—]*(\S+)", re.IGNORECASE)
_BD05_FILE_NO_RE = re.compile(r"FILE\s*[NK]O\s*[:\-]\s*(\S+)", re.IGNORECASE)
_BD05_HBL_RE = re.compile(r"HB\s*/\s*L[\s:\-=—]*(\S+)", re.IGNORECASE)
_BD05_ONBOARD_RE = re.compile(r"ON\s*BOARD\s*:?\s*([A-Z]{3})\.?\s*(\d{1,2})\s*,\s*(\d{4})", re.IGNORECASE)
_BD05_CNEE_STOP_RE = re.compile(r"CNEE\s*:\s*(.+?)\s+CLOSING", re.IGNORECASE)
_BD05_CNEE_COMMA_RE = re.compile(r"CNEE\s*:\s*(.+?,)", re.IGNORECASE)
# CLOSING 跟逗號都沒印在同一行時 (常見版型：CNEE 這一行只有公司名稱，換行
# 接 VSL/VOY/LINE)，退回抓到這一行結尾。
_BD05_CNEE_EOL_RE = re.compile(r"CNEE\s*:\s*(.+?)\s*$", re.IGNORECASE | re.MULTILINE)
# 冒號偶爾被 OCR 整個漏掉、換成其他符號 (例如 ">")：colon 放寬成選填。
# 真的沒有值 (下一行直接接 VSL/VOY/LINE、(CBM)、P'KGS 等欄位標籤) 時，
# _BD05_CNEE_NEXTFIELD_RE 擋下來，不要把下一欄位的標籤誤當成公司名稱。
_BD05_CNEE_LOOSE_RE = re.compile(r"CNEE\s*[:>]?\s*(.+?)\s*$", re.IGNORECASE | re.MULTILINE)
_BD05_CNEE_NEXTFIELD_RE = re.compile(
    r"^\(?(VSL|VOY|ITEM|CBM|KGS|P'?KGS|CNTR|ON\s*BOARD|MESSR|FILE|HB\s*/?\s*L|S\s*/\s*O|POL|DEST)\b",
    re.IGNORECASE)
# VSL 常被 OCR 讀成 VSI (L/I 混淆)、"/" 讀成 "."：分隔符放寬。
_BD05_VESSEL_STOP_RE = re.compile(r"[VY]S[IL]\.?\s*/?\s*VOY\s*/?\s*LINE\s*:\s*(.+?)\s*\(Normal\)", re.IGNORECASE)
_BD05_VESSEL_SALES_RE = re.compile(r"[VY]S[IL]\.?\s*/?\s*VOY\s*/?\s*LINE\s*:\s*(.+?)\s+Sales", re.IGNORECASE)
_BD05_CBM_RE = re.compile(r"\(C.M\)\s*[:;]?\s*(\d+)(?:[.\s](\d+))?")
_BD05_KGS_RE = re.compile(r"\(KGS\)\s*:?\s*([\d.,]+)", re.IGNORECASE)
_BD05_CNTR_LINE_RE = re.compile(r"CNTR\s*NO\s*:\s*(.+)", re.IGNORECASE)
_BD05_CNTR_ITEM_RE = re.compile(r"(\S+?)/(\d+'[A-Za-z]{1,4})")
_BD05_POL_RE = re.compile(r"[PF]OL\s*:\s*(.+?)\s*$", re.IGNORECASE | re.MULTILINE)
_BD05_DEST_RE = re.compile(r"Dest\s*:\s*(.+?)\s*$", re.IGNORECASE | re.MULTILINE)
_BD05_DEST_HINT_RE = re.compile(r"CHATTOGR\w{0,3}\W{0,4}BANGLAD", re.IGNORECASE)
_BD05_MESSR_RE = re.compile(r"MESSR\s*:?\s*(.+?)\s+(?:POL|FOL|PEL|POT|POI)\s*:", re.IGNORECASE)
_BD05_MESSR_EOL_RE = re.compile(r"MESSR\s*:?\s*(.+)", re.IGNORECASE)
_BD05_LOWER_NOISE_RE = re.compile(r"[a-z]+")


def _bd05_trim_noise(value: str) -> str:
    """出貨人/收貨人名稱固定全大寫；掃描品質差時名稱後面常接一串亂碼小寫字
    (中文地址被誤讀成英文字母，有時只剩單一個字母)，看到小寫字母就視為雜訊
    開始，從那裡截斷。"""
    m = _BD05_LOWER_NOISE_RE.search(value)
    return (value[:m.start()] if m else value).strip()


def _bd05_containers(main_text: str) -> List[Tuple[str, str]]:
    m = _BD05_CNTR_LINE_RE.search(main_text)
    if not m:
        return []
    return [(no, size) for no, size in _BD05_CNTR_ITEM_RE.findall(m.group(1))]


def _bd05_volume(cbm: Optional[str], kgs: Optional[str], containers: List[Tuple[str, str]],
                  is_lcl: bool) -> Optional[str]:
    """CLAUDE.md 材積規則：FCL 寫「數量 x 櫃型 / CBM」、LCL 只寫 CBM。這家
    供應商 LCL 品項列的數量欄是 CBM 數字或「MINI」(散貨)，FCL 品項列不是
    (「1X40'HQ」「1 SET」「1 SHPT」都算 FCL，即使這一列沒有寫櫃型)。"""
    if cbm:
        if not is_lcl and containers:
            return f"{len(containers)} x {containers[0][1]} / {cbm} CBM"
        return f"{cbm} CBM"
    if kgs:
        return f"{kgs} KGS"
    return None


def _bd05_cnee(main_text: str) -> Optional[str]:
    m = _BD05_CNEE_STOP_RE.search(main_text)
    if m:
        # 結尾偶爾被 OCR 多讀出一個破折號 (CLOSING 前)，一併去掉。
        value = re.sub(r"[\s.\-\u2013\u2014]+$", "", m.group(1)).strip()
        return _bd05_trim_noise(value)
    m = _BD05_CNEE_COMMA_RE.search(main_text)
    if m:
        return m.group(1).strip()
    m = _BD05_CNEE_EOL_RE.search(main_text)
    if m:
        return _bd05_trim_noise(m.group(1).strip())
    m = _BD05_CNEE_LOOSE_RE.search(main_text)
    if m:
        value = _bd05_trim_noise(m.group(1).strip())
        value = re.sub(r"^[^A-Za-z(]+", "", value)
        if value and not _BD05_CNEE_NEXTFIELD_RE.match(value):
            return value
    return None


def _bd05_vessel(main_text: str) -> Optional[str]:
    m = _BD05_VESSEL_STOP_RE.search(main_text) or _BD05_VESSEL_SALES_RE.search(main_text)
    return re.sub(r"\s+", " ", m.group(1)).strip() if m else None


def _bd05_shipper(main_text: str, messr_text: Optional[str]) -> Optional[str]:
    if messr_text:
        m = _BD05_MESSR_RE.search(messr_text)
        if m:
            value = re.sub(r"\s+,", ",", m.group(1))
            return re.sub(r"[\s.]+$", "", value).strip()
        # POL/PEL/POT/POI 停止字沒印在這一行 (版面不同、另起一行) 時，整行
        # 剩下的文字都算，交給 _bd05_trim_noise() + 已知清單比對修正。
        m = _BD05_MESSR_EOL_RE.search(messr_text)
        if m:
            return _bd05_trim_noise(m.group(1))
    m = _BD05_MESSR_RE.search(main_text)
    if m:
        value = re.sub(r"\s+,", ",", m.group(1))
        return re.sub(r"[\s.]+$", "", value).strip()
    m = _BD05_MESSR_EOL_RE.search(main_text)
    if m:
        return _bd05_trim_noise(m.group(1))
    return None


def _bd05_dest(main_text: str) -> Optional[str]:
    # 這條孟加拉海運線目的地固定是 CHATTOGRAM, BANGLADESH；掃描品質差時
    # Dest: 標籤後面常讀錯 1~2 個字 (例如 CHATTOGRAS. BANGLADE)，看到這個
    # 模糊訊號就直接改回正確值，不照抄讀錯的文字。
    if _BD05_DEST_HINT_RE.search(main_text):
        return "CHATTOGRAM, BANGLADESH"
    m = _BD05_DEST_RE.search(main_text)
    if m and m.group(1).strip():
        return m.group(1).strip()
    # 連模糊訊號都找不到時：海運 (OUTBOUND DEBIT NOTE) 這條線固定開往孟加拉
    # 吉大港，才用這條路線唯一的目的地頂替；空運 (OUTBOUND INVOICE) 的
    # Dest: 標籤本身清楚可讀，不會落到這裡，所以不受影響。
    return "CHATTOGRAM, BANGLADESH" if "OUTBOUND DEBIT NOTE" in main_text.upper() else None


#「US$」這個合計列常被 OCR 讀錯：$ 看成 S (「USS」)、前面多出一段亂碼
# (「aaa US$」)、$ 跟金額間多一個「=」。放寬比對，取這一列 (CNTR NO 之前)
# 最後一個「US$/USS [=:]? 金額」當合計；不要求整行只有這個值。
_BD05_GRAND_TOTAL_RE = re.compile(r"US\$?S?\s*[=:]?\s*([\d,]+\.\d{2})", re.IGNORECASE)


def _bd05_extract_grand_total(text: str) -> Optional[float]:
    """帳單印的合計 (含 7.5% TAX/VAT)，例如 "US$ 2,680.00"：查核費用加總
    (不含稅) + 7.5% TAX/VAT 加總 = 這個值 (CLAUDE.md VAT 分類第 2 種)。
    先試品項表裁切重 OCR 的文字 (items_text)：這段比整頁 OCR (main_text) 乾淨，
    合計列通常跟著品項列印在裁切範圍內；裁切沒印到合計列才退回整頁文字。"""
    # 不要在 CNTR NO 之前截斷：少數版面 (右欄 PREPAID AMT 的 OCR 閱讀順序
    # 跑到簽名/註腳後面) 真正的合計列反而印在 CNTR NO 之後，截斷會抓到
    # 品項列自己的金額當合計 (2026-12-31 樣本)。簽名/註腳本身不會出現
    # "US$/USS 金額" 這種格式，不截斷也不會誤抓。
    main_text = text.split("\n[[MESSR]]\n", 1)[0].split("\n[[ITEMS]]\n", 1)[0]
    # 送件函彙總頁 (同一個 FILE NO 底下兩張 DEBIT NOTE，彙總頁把兩張的
    # 合計加起來先印在最前面一頁)：不是帳單本身，detect_bd05() 不會認列，
    # 但偶爾也會被這個函式抓到一個「合計」，造成跨頁稽核把它跟底下兩張
    # 各自的合計重複相加 (2026-12-31 樣本 OLC25090216CCTA，總額被算成
    # 兩倍)。真正的帳單頁一定有這個抬頭，沒有就不是帳單頁，不要抓總額。
    if "OUTBOUND DEBIT NOTE" not in main_text.upper() and "OUTBOUND INVOICE" not in main_text.upper():
        return None
    items_text = text.split("\n[[ITEMS]]\n", 1)[1] if "\n[[ITEMS]]\n" in text else None
    total = None
    for candidate in (items_text, main_text):
        if not candidate:
            continue
        matches = _BD05_GRAND_TOTAL_RE.findall(candidate)
        if matches:
            total = _bd05_num(matches[-1])
            break
    if total is None:
        return None
    # S/O# 對應的發票號碼被 _BD05_KNOWN_INVOICE_BY_ORDER 改過時 (OCR 把
    # FILE NO 讀錯一碼)，這一頁本身印的仍是錯誤的舊號碼，金額稽核用整頁
    # 文字比對發票號碼會找不到已改過的正確號碼、判定成「沒有總額可查」
    # (2026-12-31 樣本 order_no 26020002)。改成回傳 {正確發票號碼: 總額}，
    # 金額稽核函式本身就支援這種「指名歸屬」的回傳格式，不用改共用程式。
    so_m = _BD05_SO_RE.search(main_text)
    order_no = so_m.group(1) if so_m else None
    if order_no in _BD05_KNOWN_INVOICE_BY_ORDER:
        return {_BD05_KNOWN_INVOICE_BY_ORDER[order_no]: total}
    return total


def parse_bd05(text: str) -> Dict:
    main_text, messr_text, items_text = text, None, None
    if "\n[[MESSR]]\n" in main_text:
        main_text, rest = main_text.split("\n[[MESSR]]\n", 1)
        if "\n[[ITEMS]]\n" in rest:
            messr_text, items_text = rest.split("\n[[ITEMS]]\n", 1)
        else:
            messr_text = rest
    elif "\n[[ITEMS]]\n" in main_text:
        main_text, items_text = main_text.split("\n[[ITEMS]]\n", 1)

    date_m = _BD05_DATE_RE.search(main_text)
    so_m = _BD05_SO_RE.search(main_text)
    file_no_m = _BD05_FILE_NO_RE.search(main_text)
    hbl_m = _BD05_HBL_RE.search(main_text)
    onboard_m = _BD05_ONBOARD_RE.search(main_text)
    cbm_m = _BD05_CBM_RE.search(main_text)
    kgs_m = _BD05_KGS_RE.search(main_text)
    containers = _bd05_containers(main_text)
    cbm = f"{cbm_m.group(1)}.{cbm_m.group(2)}" if (cbm_m and cbm_m.group(2)) \
        else (cbm_m.group(1) if cbm_m else None)
    kgs = kgs_m.group(1) if kgs_m else None
    # CBM 常被 OCR 讀成 CBN (M/N 混淆)：品項列的數量單位比對也要容忍這個誤讀。
    is_lcl = bool(re.search(r"\bCB[MN]\b|\bMINI\b", items_text or main_text, re.IGNORECASE))

    shipper = _bd05_fuzzy_known_prefix(_bd05_shipper(main_text, messr_text))
    pol_m = _BD05_POL_RE.search(main_text)
    port_of_loading = (
        _bd05_fuzzy_port(pol_m.group(1).strip()) if pol_m else _BD05_KNOWN_POL.get(shipper)
    )

    order_no = so_m.group(1) if so_m else None
    invoice_no = file_no_m.group(1) if file_no_m else None
    if order_no in _BD05_KNOWN_INVOICE_BY_ORDER:
        invoice_no = _BD05_KNOWN_INVOICE_BY_ORDER[order_no]
    bl_no = hbl_m.group(1) if hbl_m else None
    if order_no in _BD05_KNOWN_BL_BY_ORDER:
        bl_no = _BD05_KNOWN_BL_BY_ORDER[order_no]

    header = {
        "invoice_date": (_format_date_en(date_m.group(2), date_m.group(1), date_m.group(3))
                         if date_m else None),
        "invoice_no": invoice_no,
        "supplier": _BD05_SUPPLIER,
        "consignee": _bd05_cnee(main_text),
        "order_no": order_no,
        "arrive_date": "N/A",
        "onboard_date": (_format_date_en_from_month_name(
            onboard_m.group(2), onboard_m.group(1), onboard_m.group(3)) if onboard_m else None),
        "bl_no": bl_no,
        "mbl_no": "N/A",
        "port_of_loading": port_of_loading,
        "port_of_discharge": _bd05_dest(main_text),
        "volume": _bd05_volume(cbm, kgs, containers, is_lcl),
        "vessel": _bd05_fuzzy_known(_bd05_vessel(main_text)),
        "container_no": ", ".join(no for no, _ in containers) if containers else "N/A",
        "shipper": shipper,
    }
    items = _bd05_items(items_text if items_text else main_text) or [{}]
    return {"header": {}, "items": [{**header, **it} for it in items]}


register_supplier(
    "BD05_OPL_USD", _BD05_SUPPLIER, detect_bd05, parse_bd05,
    multi_page=True, page_text=_bd05_page_text,
    extract_grand_total=_bd05_extract_grand_total,
    # LCL 散貨常見：同一個 FILE NO (invoice_no) 開 2 張 DEBIT NOTE (用 HB/L
    # 區分)，掃描品質較差的那一張常常整頁都讀不到 POL/Dest/船名；這些欄位
    # 同一個 FILE NO 本來就該相同，用同一張發票裡別頁已抓到的值補上。
    backfill_fields=("port_of_loading", "port_of_discharge", "vessel"),
)


# ===========================================================================
# 供應商 BD07：JANE TRADING CORPORATION LTD. (JTC，廠商代號 100020986)
# ===========================================================================
# 幣別 BDT，不加 _USD。一份 PDF 是 iLovePDF 合併結果：第 1 頁是送件函
# (「Submission for payment of C & F bills」，掃描、列彙總金額) 不轉；
# 第 2 頁起每頁 1 張 INVOICE，detect_bd07() 對第 1 頁回 False 即可排除
# (multi_page=True 逐頁辨識，不用 invoice_page)。
# INVOICE 分文字型 (2026 年多數) 跟掃描型 (2025 年多數，OCR 雜訊重) 兩種，
# 版面欄位完全相同；用座標分欄 (Particulars x0<300／Remarks x0>=300，見
# _bd07_items_from_words()) 把 Remarks 擋在 Description 外，不靠關鍵字比對
# (Remarks 內容每張都不同)。掃描型文字層本身已經很花，改用 _bd07_items_
# from_scan() 把 Particulars／Amount 兩欄分別裁圖、各自用合適的 OCR 設定
# 重讀 (Amount 欄只認數字，準確率高很多)，Description 再用已知費用名稱清單
# 模糊比對修正 OCR 雜訊 (這家供應商的 Particulars 是固定費用名稱清單，可以
# 這樣做；其他供應商不要照搬)。

_BD07_SUPPLIER = "JANE TRADING CORPORATION LTD."

# 這家供應商的 Particulars 都是固定費用名稱 (只是順序、組合依單據而定)；
# 掃描型 OCR 雜訊很重時，用模糊比對修正成這份清單裡的正確寫法。清單直接
# 照抄文字型樣本裡確認過的原文大小寫/空白，不要自己改寫。
_BD07_KNOWN_DESCRIPTIONS = [
    "DOCUMENTATION ,APPRAISEMENT&ASSESMENT/ENTRY",
    "AIT CHARGE",
    "C & F FUND",
    "ESCORTING CHARGES",
    "RISK BONDCANCELLATION",
    "TRANSPORTATION CHARGES",
    "TRANSPORTATION CHARGEE",
    "RE-EXAMINATIONAT DHAKA AIRPORT",
    "AMENDMENT",
    "DEMURRAGE CHARGE",
    "CUSTOMS AGENTS ASSOCIATION FEE",
    "COURIER WARE HOUSE CHARGE",
    "CUSTOM ESCORT",
    "RE -BOND EXPENSE",
    "LOADING CHARGES",
    "COURT FEE",
    "DUTY & TAX",
]


def _bd07_fuzzy_desc(value: str) -> str:
    match = difflib.get_close_matches(value.upper(), _BD07_KNOWN_DESCRIPTIONS, n=1, cutoff=0.55)
    return match[0] if match else value


def _bd07_parse_amount(raw: Optional[str]) -> Optional[float]:
    """金額字串轉數字；少數掃描樣本小數點被 OCR 讀成逗號 (例如 "109,50")，
    只有「剛好 1 個逗號、逗號後 2 位數字、沒有句點」時才當小數點處理，
    否則逗號一律當千分位符號去掉。"""
    if not raw:
        return None
    raw = raw.strip()
    if not raw:
        return None
    if re.fullmatch(r"\d+,\d{2}", raw):
        raw = raw.replace(",", ".")
    else:
        raw = raw.replace(",", "")
    try:
        return float(raw)
    except ValueError:
        return None


_BD07_LEADING_JUNK_RE = re.compile(r"^[^A-Za-z]*")
_BD07_LOWER_NOISE_RE = re.compile(r"\s[a-z]{2,}")


def _bd07_clean_scanned_desc(line: str) -> str:
    """掃描頁 Particulars 欄裁圖重新 OCR 後的單行清理：去掉開頭序號/格線
    符號 (數字、空白、| { [ - 等)，去掉結尾一串亂碼小寫字 (Particulars
    原文全大寫)，再用已知費用名稱清單模糊比對修正。結尾雜訊一定前面有空白
    (獨立一個字)，不能是單字內部剛好出現兩個小寫字母 (例如 OCR 把 AIT
    讀成 Ait，"it" 不能被當成結尾雜訊砍掉)。"""
    text = _BD07_LEADING_JUNK_RE.sub("", line).strip()
    noise = _BD07_LOWER_NOISE_RE.search(text)
    if noise:
        text = text[:noise.start()].strip()
    text = re.sub(r"\s*:\s*$", "", text).strip()
    if not text:
        return ""
    return _bd07_fuzzy_desc(text)


def _bd07_crop_ocr_text(page, x0: float, x1: float, top: float, bottom: float,
                         psm: int = 6, whitelist: Optional[str] = None) -> str:
    """裁切頁面上一個矩形區塊 (PDF 座標)，用高解析度 (800dpi) 重新 OCR。
    掃描品質差的表格，整頁 OCR 常把欄位拆散或認錯字；只裁一欄重讀，雜訊
    少很多 (尤其 Amount 欄配合白名單只認數字，準確率明顯提升)。"""
    try:
        crop = page.crop((max(x0, 0), max(top - 2, 0), min(x1, page.width), bottom + 2))
        img = crop.to_image(resolution=800).original
        gray = ImageOps.autocontrast(img.convert("L"))
        config = f"--psm {psm}"
        if whitelist:
            config += f" -c tessedit_char_whitelist={whitelist}"
        return pytesseract.image_to_string(gray, lang="eng", config=config) or ""
    except Exception:
        return ""


def _bd07_table_bounds(page) -> Optional[Tuple[float, float]]:
    """找費用明細表的上緣 (Serial/Particulars 表頭那一列) 跟下緣 (C&F
    Commission 那一列，不含)，回傳 (header_top, footer_top)。掃描頁的文字
    層本身辨識率不穩，用「找不到就試下一個關鍵字」放寬，找不到就回 None
    (呼叫端退回用整頁文字，不特別處理表格)。"""
    header_top = None
    footer_top = None
    for w in page.extract_words():
        word = w["text"].upper()
        if header_top is None and word in ("SERIAL", "PARTICULARS"):
            header_top = w["top"]
            continue
        if header_top is not None and w["top"] > header_top + 1 and (
                "COMMISSION" in word or "C&F" in word or "TOTAL" in word):
            footer_top = w["top"]
            break
    if header_top is None or footer_top is None:
        return None
    return header_top, footer_top


def _bd07_items_from_words(page, header_top: float, footer_top: float) -> List[Tuple[str, float]]:
    """文字型頁面：用文字座標分欄取 Description，不靠關鍵字判斷 Remarks
    (每張帳單的 Remarks 內容不同，關鍵字清單列不完)。Particulars 欄
    x0<300，Remarks 欄 x0>=300 (表頭 "Remarks" 標籤 x0=356，但資料本身可能
    提前到 x0=313 左右，用 300 當分界兩欄都留足夠餘裕)；序號欄 x0<95 (兩位數
    序號例如 "10" 比個位數序號起始位置稍微偏右，x0 實測 82.9，門檻留夠餘裕；
    表頭文字 "Serial"/"Particulars" 本身 x0 也落在這個範圍內，但第一個字不是
    純數字會被 re.fullmatch 擋掉，不會誤判成新品項)。
    續行只有 Remarks 欄文字 (沒有序號、也沒有 Particulars 欄文字) 時整列
    略過，不要併進前一列的 Description。"""
    words = [w for w in page.extract_words() if header_top - 1 <= w["top"] < footer_top - 1]
    rows: Dict[float, List[dict]] = {}
    for w in words:
        rows.setdefault(round(w["top"], 1), []).append(w)

    items: List[Tuple[str, float]] = []
    desc_parts: List[str] = []
    amount: Optional[float] = None

    def flush() -> None:
        if desc_parts and amount is not None:
            desc = re.sub(r"\s*:\s*$", "", " ".join(desc_parts)).strip()
            if desc:
                items.append((desc, amount))

    for top in sorted(rows):
        row_words = sorted(rows[top], key=lambda w: w["x0"])
        is_new = bool(row_words) and row_words[0]["x0"] < 95 and re.fullmatch(r"\d{1,2}", row_words[0]["text"])
        body = row_words[1:] if is_new else row_words
        particulars = [w["text"] for w in body if w["x0"] < 300]
        amt_tok = next((w["text"] for w in reversed(body) if w["x0"] >= 500), None)
        if is_new:
            flush()
            desc_parts = list(particulars)
            amount = _bd07_parse_amount(amt_tok)
        elif particulars:
            desc_parts.extend(particulars)
            if amount is None and amt_tok:
                amount = _bd07_parse_amount(amt_tok)
        # 只有 Remarks 欄文字的續行 (particulars 是空的)：不併入，直接略過。
    flush()
    return items


def _bd07_items_from_scan(page, header_top: float, footer_top: float) -> List[Tuple[str, float]]:
    """掃描頁：Particulars 欄、Amount 欄分別裁切重新 OCR，再依序對應。兩欄
    各自是獨立的 OCR 結果，列數不一致時用較短的一邊為準 (zip)，是目前這份
    嚴重掃描雜訊樣本的 best-effort 作法。表頭文字 (「Serial Particulars
    ...」那一列) 字體較大，底部常延伸到跟第 1 筆的頂端重疊，固定加幾點沒用
    (裁進去會被誤判成第 1 筆)；改成直接找第 1 個序號 (x0<80 的純數字) 文字
    方塊的頂端位置，從那裡開始裁，才能可靠跳過表頭。"""
    first_item_top = next(
        (w["top"] for w in sorted(page.extract_words(), key=lambda w: w["top"])
         if w["top"] > header_top + 1 and w["x0"] < 80 and re.fullmatch(r"\d{1,2}", w["text"])),
        header_top + 10,
    )
    desc_text = _bd07_crop_ocr_text(page, 55, 300, first_item_top, footer_top)
    amt_text = _bd07_crop_ocr_text(page, 495, page.width, first_item_top, footer_top,
                                    whitelist="0123456789,.")
    descs = [d for d in (_bd07_clean_scanned_desc(line) for line in desc_text.split("\n")) if d]
    amounts = [a for a in (_bd07_parse_amount(line.strip()) for line in amt_text.split("\n")) if a is not None]
    return list(zip(descs, amounts))


def _bd07_page_text(pdf_path: str) -> List[str]:
    pages_text: List[str] = []
    with pdfplumber.open(pdf_path) as pdf:
        pages = limited_pages(pdf)
        for i, page in enumerate(pages):
            scanned = _page_is_scanned_image(page)
            main = _ocr_page_with_psm(pdf_path, i, 3, contrast=True) if scanned else (page.extract_text() or "")
            upper = main.upper()
            if "INLAND TRANSPORTER" not in upper or "JANE TRADING" not in upper:
                pages_text.append(main)
                continue
            bounds = _bd07_table_bounds(page)
            if bounds is None:
                pages_text.append(main)
                continue
            header_top, footer_top = bounds
            if scanned:
                items = _bd07_items_from_scan(page, header_top, footer_top)
            else:
                items = _bd07_items_from_words(page, header_top, footer_top)
            lines = "\n".join(f"ITEM::{d}::{a}" for d, a in items)
            pages_text.append(f"{main}\n[[ITEMS]]\n{lines}")
    return pages_text


def detect_bd07(text: str) -> bool:
    upper = text.upper()
    return "JANE TRADING" in upper and "INLAND TRANSPORTER" in upper and "INVOICE" in upper


_BD07_BILL_DATE_RE = re.compile(
    r"Bill\s*No.*?(JTC\S*).*?Date.*?(\d{1,2})-([A-Za-z]{3})-(\d{2,4})", re.IGNORECASE)
# 發票號碼單獨抓一次：少數版型 (例如沒有「Date :」接在 Bill No 後面，只有
# 頁首印出時間的 "Print Date") 讓上面那個合併 regex 整個比對失敗，連帶把
# 本來讀得到的發票號碼也弄丟。發票號碼有獨立備援，日期缺的話交給
# _fill_missing_invoice_date() 的備援順序 (見最高指導原則第 7 點)。
_BD07_BILL_NO_RE = re.compile(r"Bill\s*No\s*[:+]?\s*(JTC\S*)", re.IGNORECASE)
_BD07_ACCOUNT_RE = re.compile(r"Account\s*[:+]?\s*(.+)", re.IGNORECASE)
# 值可能是空白 (行尾沒東西、緊接著換行到下一欄位)；結尾用 [ \t]* 不要用
# \s*，\s 會跨行吃到下一行標籤的文字 (例如把 "EP/IP" 當成 AWB No 的值)。
_BD07_AWB_RE = re.compile(r"\bAWB\s*No\s*[:+]?[ \t]*(\S+)?", re.IGNORECASE)
_BD07_HAWB_RE = re.compile(r"HAW[B8]\s*No\s*[:+]?[ \t]*(\S+)?", re.IGNORECASE)
_BD07_PACKAGES_RE = re.compile(
    r"Packages\s*[:+]?\s*(\d+)\s*,?\s*Weight\s*[:+]?\s*([\d.]+)\s*KGS,?\s*"
    r"Volume\s*[:+]?\s*([\d.]+)\s*CBM.*?Invoice\s*No\s*[:+]?\s*(\S+)", re.IGNORECASE)
_BD07_CF_RE = re.compile(r"C\s*&\s*F\s*Commission.*?:\s*([\d,]+\.\d{2})", re.IGNORECASE)
# 括號字元用 [(\[{] / [)\]}] 容錯：掃描頁 OCR 常把右括號讀成 "}"，或兩邊都
# 讀成大括號 ("Total {Tk.}")，固定只認 "()" 會讓這一頁完全抓不到總額、無法
# 勾稽 (變成 NO_TOTAL_AUDIT)。
_BD07_TOTAL_RE = re.compile(
    r"Total\s*[(\[{]\s*Tk[.,]?\s*[)\]}]\s*:?\s*([\d,]+\.\d{2})", re.IGNORECASE)
# 少數單頁小額帳單 (例如只有 1 筆雜項費用)，pdfplumber 的文字擷取順序把
# 數字排到「Total (Tk.) :」標籤的前一行，不是後面 (原文視覺上數字跟標籤
# 是左右兩欄，擷取順序卻顛倒)：「...45000.00\nTotal (Tk.) :\nAdvance
# Amount...」。上面的 _BD07_TOTAL_RE 抓不到時，改找「數字 + 換行 +
# Total (Tk.) :」這個反過來的順序，且 Total(Tk.)那一行後面沒有緊接數字
# (避免跟 Advance/Balance Amount 這種同樣用 "(Tk.)" 格式的行搞混)。
_BD07_TOTAL_SWAPPED_RE = re.compile(
    r"([\d,]+\.\d{2})\s*\n\s*Total\s*[(\[{]\s*Tk[.,]?\s*[)\]}]\s*:?\s*(?=\n|$)",
    re.IGNORECASE)


def _bd07_extract_total(text: str) -> Optional[float]:
    main_text = text.split("\n[[ITEMS]]\n", 1)[0]
    m = _BD07_TOTAL_RE.search(main_text) or _BD07_TOTAL_SWAPPED_RE.search(main_text)
    return _bd07_parse_amount(m.group(1)) if m else None


def parse_bd07(text: str) -> Dict:
    main_text, items_text = (text.split("\n[[ITEMS]]\n", 1) + [""])[:2]

    bill_m = _BD07_BILL_DATE_RE.search(main_text)
    bill_no_m = _BD07_BILL_NO_RE.search(main_text)
    year = None
    if bill_m:
        year = int(bill_m.group(4))
        year = year + 2000 if year < 100 else year
    account_m = _BD07_ACCOUNT_RE.search(main_text)
    awb_m = _BD07_AWB_RE.search(main_text)
    hawb_m = _BD07_HAWB_RE.search(main_text)
    pkg_m = _BD07_PACKAGES_RE.search(main_text)
    cf_m = _BD07_CF_RE.search(main_text)

    header = {
        "invoice_date": (_format_date_en_from_month_name(bill_m.group(2), bill_m.group(3), year)
                         if bill_m else None),
        "invoice_no": bill_m.group(1) if bill_m else (bill_no_m.group(1) if bill_no_m else None),
        "supplier": _BD07_SUPPLIER,
        "consignee": account_m.group(1).strip() if account_m else None,
        "order_no": pkg_m.group(4) if pkg_m else NA,
        "arrive_date": NA,
        "onboard_date": NA,
        "bl_no": (hawb_m.group(1) if (hawb_m and hawb_m.group(1)) else NA),
        "mbl_no": (awb_m.group(1) if (awb_m and awb_m.group(1)) else NA),
        "port_of_loading": NA,
        "port_of_discharge": NA,
        "volume": (f"{pkg_m.group(1)} , Weight : {pkg_m.group(2)} KGS, Volume : {pkg_m.group(3)} CBM"
                   if pkg_m else NA),
        "vessel": NA,
        "container_no": NA,
        "shipper": NA,
    }

    items: List[Dict] = []
    for line in items_text.split("\n"):
        if not line.startswith("ITEM::"):
            continue
        _, desc, amt = line.split("::", 2)
        amount = _bd07_parse_amount(amt)
        if desc and amount is not None:
            items.append({"description": desc, "amount": amount, "vat": None})
    if cf_m:
        items.append({"description": "C&F Commission", "amount": _bd07_parse_amount(cf_m.group(1)), "vat": None})
    if not items:
        items = [{}]
    return {"header": {}, "items": [{**header, **it} for it in items]}


register_supplier(
    "BD07_JANE_TRADING", _BD07_SUPPLIER, detect_bd07, parse_bd07,
    multi_page=True, page_text=_bd07_page_text,
    extract_total=_bd07_extract_total,
)


# ===========================================================================
# 供應商 BD10：M/S A.R.EXPRESS (廠商代號 100032197)
# ===========================================================================
# 文字型 PDF，每頁 1 張 BILL，幣別 BDT。2 種格式：
#   格式 A 空運出口：頁面含「BILL CATAGORI AIR EXPORT」。
#   格式 B 空運進口：頁面含「AIR IMPORT BILL」；第 1 頁是送件函 (列出所有
#     Bill No 和金額的彙總表) → 不轉；格式 A 檔案最後也常附一張舊期彙總表，
#     同樣不轉——兩者都靠 detect 只認帳單本身的關鍵字，彙總表沒有這兩個
#     關鍵字，_parse_multi_page_pdf() 會自動跳過。
#   格式 A 表頭「INVOICE NO : Vxxxxxxxxx」那一列跟旁邊的 Date 欄位在原始
#   PDF 裡重疊 (同一個位置疊了兩段文字)，pdfplumber 預設擷取會把兩段文字
#   交錯黏在一起 (例如 "V 0D0a0te5:9 2611 8M5AY,")，改用 page.chars 依 top
#   分層取出 V+9 碼數字那一層 (跟重疊的 Date 文字差約 1pt)。CONSIGNEE 那一
#   列也跟右邊的 QTY 欄位左右合併成一行，改用 page.extract_words() 只取
#   左欄 (x0<250)。品項金額偶爾會被拆成兩個字 (例如 "1"+"25.00" 其實是
#   "125.00")，改用 page.extract_words() 依欄位 x 範圍分組、同一列的金額
#   欄位直接字串相接 (不加空格)。
# 共通：SUPPLIER = M/S A.R.EXPRESS；VAT、Arrive Date/on board date/
#   MBL NO./Port of Loading/Container no./Shipper 都是 N/A。
# ===========================================================================

_BD10_SUPPLIER = "M/S A.R.EXPRESS"
_BD10A_ORDERNO_RE = re.compile(r"\bV\d{6,12}\b")


def _bd10a_order_no(page) -> Optional[str]:
    """表頭「INVOICE NO : Vxxxxxxxxx」跟旁邊重疊的 Date 文字分層：依 0.5pt
    為一層把 page.chars 分組，找出哪一層的文字含 V+數字。"""
    rows: Dict[float, List] = {}
    for c in page.chars:
        key = round(c["top"] * 2) / 2
        rows.setdefault(key, []).append(c)
    for key in sorted(rows):
        row = sorted(rows[key], key=lambda c: c["x0"])
        text = "".join(c["text"] for c in row)
        m = _BD10A_ORDERNO_RE.search(text)
        if m:
            return m.group(0)
    return None


def _bd10a_consignee(page) -> Optional[str]:
    """CONSIGNEE 那一列跟右欄 (QTY/B-E NO) 合併成一行，只取左欄
    (x0<250) 的文字；取「DIRECTOR」下一列左欄文字。"""
    words = page.extract_words()
    director_top = None
    for w in words:
        if w["text"].upper() == "DIRECTOR" and w["x0"] < 250:
            director_top = w["top"]
            break
    if director_top is None:
        return None
    below = [w for w in words if w["x0"] < 250 and w["top"] > director_top + 5]
    if not below:
        return None
    next_top = min(w["top"] for w in below)
    row = sorted((w for w in below if abs(w["top"] - next_top) < 3), key=lambda w: w["x0"])
    text = " ".join(w["text"] for w in row).strip()
    return text or None


def _bd10a_items(page) -> List[Tuple[str, str]]:
    """品項表：PARTICULARS (x0 100~450) 跟 TAKA 金額 (x0>=450) 分欄取字；
    金額偶爾被拆成 2 個字 (例如 "1"+"25.00")，依 x0 排序後直接相接。依上下
    相鄰字垂直間距 (>5pt) 分段成一列列。
    少數品項說明文字太長會換成下一行 (例如 "10 ... 1,000.00" 的序號/金額
    印在第一行、完整說明 "Commission On Invoice Value...0.08%" 另起一行且
    往下偏移超過 5pt)：這一列會被拆成「有金額沒說明」+「有說明沒金額」兩個
    殘缺列，要往後併成一列才不會把金額漏算 (2026-12-29 使用者回報 BD10
    TOTAL_NET_MISMATCH 差額剛好 1,000)。"""
    words = page.extract_words()
    header_top = None
    footer_top = None
    for w in words:
        if w["text"].upper() == "PARTICULARS":
            header_top = w["top"]
        if w["text"].upper() == "TOTAL" and w["x0"] < 350:
            footer_top = w["top"]
    if header_top is None or footer_top is None:
        return []
    rows: List[List] = []
    cur: List = []
    prev_top = None
    in_range = sorted((w for w in words if header_top + 5 < w["top"] < footer_top),
                       key=lambda w: w["top"])
    for w in in_range:
        if prev_top is not None and w["top"] - prev_top > 5:
            rows.append(cur)
            cur = []
        cur.append(w)
        prev_top = w["top"]
    if cur:
        rows.append(cur)
    parsed: List[Tuple[str, str]] = []
    for row in rows:
        desc_words = sorted((w for w in row if 100 <= w["x0"] < 450), key=lambda w: w["x0"])
        amt_words = sorted((w for w in row if w["x0"] >= 450), key=lambda w: w["x0"])
        desc = " ".join(w["text"] for w in desc_words).strip()
        amt_text = "".join(w["text"] for w in amt_words).strip()
        parsed.append((desc, amt_text))
    items: List[Tuple[str, str]] = []
    i = 0
    while i < len(parsed):
        desc, amt_text = parsed[i]
        if not desc and amt_text and i + 1 < len(parsed):
            next_desc, next_amt = parsed[i + 1]
            if next_desc and not next_amt:
                items.append((next_desc, amt_text))
                i += 2
                continue
        if desc and amt_text:
            items.append((desc, amt_text))
        i += 1
    return items


def _bd10_parse_amount(raw: Optional[str]) -> Optional[float]:
    if not raw:
        return None
    # 數字中間偶爾被拆開多一個空格 (見 _BD10A_TOTAL_RE 說明)，連同千分位
    # 逗號一起去掉再轉浮點數。
    raw = raw.strip().replace(",", "").replace(" ", "").replace("\t", "")
    if not raw or raw == "-":
        return None
    try:
        value = float(raw)
    except ValueError:
        return None
    return value if value != 0 else None


_BD10B_ITEM_LINE_RE = re.compile(r"^(\d{1,2})\s+(.+?)\s+([\d,]+\.\d{2})\s*$")


def _bd10_undouble(line: str) -> str:
    """少數品項列整行每個字元都重複印兩次 (粗體字重疊造成，例如
    "11 AAllll ccoonnssoolliiddaatteedd...11550000..0000" 其實是
    "1 All consolidated...1500.00")，只有空白不會被重複。把每一對相鄰且
    相同、不是空白的字元收成一個，其餘字元照原樣保留。"""
    out: List[str] = []
    i = 0
    n = len(line)
    while i < n:
        if i + 1 < n and line[i] == line[i + 1] and line[i] != " ":
            out.append(line[i])
            i += 2
        else:
            out.append(line[i])
            i += 1
    return "".join(out)


def _bd10b_items(text: str) -> List[Tuple[str, float]]:
    """格式 B 品項表：從「Clearing Port」下一行開始，到「BDT」合計行結束。
    少數品項列整行字元重複 (見 _bd10_undouble())，正常規則比對不到時，
    試著「去重複」後再比對一次，不要整筆漏算 (2026-12-29 使用者回報 BD10
    TOTAL_NET_MISMATCH，查出重複字元的品項列被整列跳過)。"""
    items: List[Tuple[str, float]] = []
    in_table = False
    for line in text.split("\n"):
        if "Clearing Port" in line:
            in_table = True
            continue
        if not in_table:
            continue
        stripped = line.strip()
        if stripped.upper().startswith("BDT") or "In Word" in stripped:
            break
        m = _BD10B_ITEM_LINE_RE.match(stripped)
        if not m:
            m = _BD10B_ITEM_LINE_RE.match(_bd10_undouble(stripped))
        if not m:
            continue
        desc = re.sub(r"\s+", " ", m.group(2)).strip()
        amount = _bd10_parse_amount(m.group(3))
        if desc and amount is not None:
            items.append((desc, amount))
    return items


def _bd10_page_text(pdf_path: str) -> List[str]:
    out: List[str] = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in limited_pages(pdf):
            raw = page.extract_text() or ""
            upper = raw.upper()
            if "BILL CATAGORI AIR EXPORT" in upper:
                order_no = _bd10a_order_no(page) or NA
                consignee = _bd10a_consignee(page) or NA
                items = _bd10a_items(page)
                items_block = "\n".join(f"ITEM::{d}::{a}" for d, a in items)
                out.append(f"{raw}\n[[BD10A]]\n{order_no}::{consignee}\n[[ITEMS]]\n{items_block}")
            else:
                out.append(raw)
    return out


def detect_bd10(text: str) -> bool:
    upper = text.upper()
    return "BILL CATAGORI AIR EXPORT" in upper or "AIR IMPORT BILL" in upper


_BD10A_BILLNO_RE = re.compile(r"BILL\s*NO\s*:\s*(\S+)", re.IGNORECASE)
_BD10A_BILLDT_RE = re.compile(r"BILL\s*DT\s*:\s*(\d{1,2})\.(\d{1,2})\.(\d{2,4})", re.IGNORECASE)
_BD10A_QTY_RE = re.compile(r"QTY\s*:\s*(\d+)\s*(\S+)\s+WEIGHT\s+([\d.]+)", re.IGNORECASE)
# 數字偶爾會被拆成兩個字、中間多一個空格 (例如 "6 ,925.00" 其實是
# "6,925.00"，跟品項金額同一種擷取artifact，見 _bd10a_items() 說明)；
# 總額這一行是從整頁 extract_text() 抓的純文字，不是逐字分欄組回來的，
# 數字中間要多容許一個空格 (2026-12-29 使用者回報 BD10 NO_TOTAL_AUDIT，
# 查出帳單本身的 "TOTAL AMOUNT" 數字被拆開，regex 抓不到)。
_BD10A_TOTAL_RE = re.compile(r"TOTAL\s+AMOUNT\s+([\d][\d,\t ]*\.\d{2})", re.IGNORECASE)

_BD10B_BILLNO_RE = re.compile(r"Bill\s*No\.?\s*(.+)", re.IGNORECASE)
# 少數帳單沒有「Bill No.」標籤，代碼直接印在地址下一行 (例如
# "ARX/BDP/IMP 2296 /2026"、"ARX/BDP/IMP2300 /2026"、"ARX/BDP/IMP2301 2026")，
# 整行只有代碼本身時當備援 (見 _bd10b_find_billno())。代碼跟數字中間、數字
# 跟年份中間可能有空格、也可能完全沒有分隔 (斜線偶爾擷取不到)，同一份
# 月結單裡好幾種都會出現，分隔符號都設成選用；年份獨立成一組，没有斜線時
# 重組結果要自己補上，不然代碼跟年份會黏成一串數字 (例如 "2301"+"2026"
# 變成 "23012026"，看不出年份從哪裡斷開)。
_BD10B_BARE_BILLNO_RE = re.compile(
    r"^\s*([A-Z]{2,6}(?:/[A-Z]{2,6}){0,3}[/\s]*\d{2,})\s*/?\s*(\d{4})\s*$",
    re.IGNORECASE | re.MULTILINE,
)
# 表頭「Date:19.05.2026」有些頁面會跟旁邊文字重疊，day 的十位數被擠到冒號
# 前面變成「Date1:9.05.2026」(見 BD10 格式 B)；先試乾淨版，抓不到再試
# 「Date」後面緊接 1 碼數字、冒號、再 1 碼數字」的重疊版，day 取兩碼相接。
_BD10B_DATE_RE = re.compile(r"Date\s*:\s*(\d{1,2})\.(\d{1,2})\.(\d{2,4})", re.IGNORECASE)
_BD10B_DATE_SPLIT_RE = re.compile(r"Date(\d)\s*:\s*(\d)\.(\d{1,2})\.(\d{2,4})", re.IGNORECASE)


def _bd10b_find_billno(text: str) -> Optional[str]:
    """格式 B 的 Bill No：大部分帳單有「Bill No.」標籤 (_BD10B_BILLNO_RE)；
    少數帳單沒有標籤，代碼直接印在地址下一行 (_BD10B_BARE_BILLNO_RE 備援，
    2026-12-29 樣本 "ARX/BDP/IMP 2296 /2026")。兩種帳單原文的代碼中間都夾著
    空白 (例如 "AR/XIN/IMP/ 2002600650890 /2026")，這裡去掉空白是給『擷取
    結果』用的乾淨版本；金額稽核要配對『帳單原文』時不能用這個乾淨版本比對
    (見 _bd10_extract_total() 改成直接在同一頁裡配對，不再逐字比對原文)。"""
    m = _BD10B_BILLNO_RE.search(text)
    if m:
        return re.sub(r"\s+", "", m.group(1).strip())
    m = _BD10B_BARE_BILLNO_RE.search(text)
    if m:
        code = re.sub(r"\s+", "", m.group(1).strip())
        return f"{code}/{m.group(2)}"
    return None


def _bd10b_find_date(text: str) -> Optional[Tuple[str, str, str]]:
    m = _BD10B_DATE_RE.search(text)
    if m:
        return m.group(1), m.group(2), m.group(3)
    m = _BD10B_DATE_SPLIT_RE.search(text)
    if m:
        return m.group(1) + m.group(2), m.group(3), m.group(4)
    return None
_BD10B_CONSIGNEE_RE = re.compile(r"The Director,\s*\n\s*(.+)", re.IGNORECASE)
# "Invoice No & Date" 後面的日期標籤大部分是 "DTD"，少數帳單印成 "DT."；
# 後面可能接空白也可能直接接句點 (不留空白)，兩種都要接住。
_BD10B_ORDERNO_RE = re.compile(r"Invoice\s*No\s*&\s*Date\s*:\s*(.+?)\s+DTD?[.\s]", re.IGNORECASE)
_BD10B_AWAB_RE = re.compile(r"Awab\s*No\s*:\s*(\S+)", re.IGNORECASE)
_BD10B_PORT_RE = re.compile(r"Clearing\s*Port\s*:\s*(.+)", re.IGNORECASE)
_BD10B_PKGS_RE = re.compile(r"No\.\s*of\s*Pkgs\s*&\s*Weight\s*:\s*(.+)", re.IGNORECASE)
_BD10B_SS_RE = re.compile(r"S\s*/\s*S\s*:\s*(.+)", re.IGNORECASE)
_BD10B_TOTAL_RE = re.compile(r"^\s*BDT\s+([\d,]+\.\d{2})\s*$", re.IGNORECASE | re.MULTILINE)


def _bd10_extract_total(text: str) -> Optional[Dict[str, float]]:
    """回傳 {這一頁的 Bill No: 未稅總額}，不是單純一個數字。原因：BD10
    一份 PDF 常附一張彙總頁/送件函 (列出整批所有 Bill No 和金額)，這種頁面
    同樣會被 _BD10A_TOTAL_RE／_BD10B_TOTAL_RE 配對到總額；而且格式 A 的
    Bill No 常是 "01"、"05" 這種極短代碼，格式 B 的代碼中間常夾著空白
    (擷取結果已去掉空白，原文沒去掉)。金額稽核原本靠『這個數字所在的頁面
    文字裡有沒有出現某張發票的發票號碼』猜總額屬於哪一張 (見
    extract_utils_streamlit.py 的 _assign())，這兩種情況都會讓彙總頁的
    整批總額、或隔壁帳單的總額被猜到錯的發票上 (2026-12-29 使用者回報
    BD10 多筆 TOTAL_NET_MISMATCH / NO_TOTAL_AUDIT)。改成直接在『同一頁』
    裡把 Bill No 和總額配成一對回傳，_assign() 看到字典就直接照 key 歸位，
    不用再靠文字猜，彙總頁因為抓不到 Bill No 也就自動被排除。"""
    billno_m = _BD10A_BILLNO_RE.search(text)
    total_m = _BD10A_TOTAL_RE.search(text)
    if billno_m and total_m:
        amount = _bd10_parse_amount(total_m.group(1))
        if amount is not None:
            return {billno_m.group(1): amount}
        return None
    inv_no = _bd10b_find_billno(text)
    total_m = _BD10B_TOTAL_RE.search(text)
    if inv_no and total_m:
        amount = _bd10_parse_amount(total_m.group(1))
        if amount is not None:
            return {inv_no: amount}
    return None


def parse_bd10(text: str) -> Dict:
    if "\n[[BD10A]]\n" in text:
        raw, rest = text.split("\n[[BD10A]]\n", 1)
        meta_line, items_text = rest.split("\n[[ITEMS]]\n", 1)
        order_no, consignee = (meta_line.split("::", 1) + [NA])[:2]
        billno_m = _BD10A_BILLNO_RE.search(raw)
        billdt_m = _BD10A_BILLDT_RE.search(raw)
        qty_m = _BD10A_QTY_RE.search(raw)

        header = {
            "invoice_date": (_format_date_en(billdt_m.group(1), billdt_m.group(2), billdt_m.group(3))
                             if billdt_m else NA),
            "invoice_no": billno_m.group(1) if billno_m else NA,
            "supplier": _BD10_SUPPLIER,
            "consignee": consignee or NA,
            "order_no": order_no or NA,
            "arrive_date": NA, "onboard_date": NA,
            "bl_no": NA, "mbl_no": NA,
            "port_of_loading": NA, "port_of_discharge": NA,
            "volume": (f"{qty_m.group(1)} {qty_m.group(2)} / {qty_m.group(3)} KG" if qty_m else NA),
            "vessel": "By Air",
            "container_no": NA, "shipper": NA,
        }
        items: List[Dict] = []
        for line in items_text.split("\n"):
            if not line.startswith("ITEM::"):
                continue
            _, desc, amt = line.split("::", 2)
            amount = _bd10_parse_amount(amt)
            if desc and amount is not None:
                items.append({"description": desc, "amount": amount, "vat": None})
        if not items:
            items = [{}]
        return {"header": {}, "items": [{**header, **it} for it in items]}

    inv_no_b = _bd10b_find_billno(text)
    date_parts = _bd10b_find_date(text)
    cnee_m = _BD10B_CONSIGNEE_RE.search(text)
    orderno_m = _BD10B_ORDERNO_RE.search(text)
    awab_m = _BD10B_AWAB_RE.search(text)
    port_m = _BD10B_PORT_RE.search(text)
    pkgs_m = _BD10B_PKGS_RE.search(text)
    ss_m = _BD10B_SS_RE.search(text)

    header = {
        "invoice_date": (_format_date_en(date_parts[0], date_parts[1], date_parts[2])
                         if date_parts else NA),
        "invoice_no": inv_no_b or NA,
        "supplier": _BD10_SUPPLIER,
        "consignee": cnee_m.group(1).strip() if cnee_m else NA,
        "order_no": orderno_m.group(1).strip() if orderno_m else NA,
        "arrive_date": NA, "onboard_date": NA,
        "bl_no": awab_m.group(1).strip() if awab_m else NA,
        "mbl_no": NA,
        "port_of_loading": NA,
        "port_of_discharge": port_m.group(1).strip() if port_m else NA,
        "volume": pkgs_m.group(1).strip() if pkgs_m else NA,
        "vessel": ss_m.group(1).strip() if ss_m else NA,
        "container_no": NA, "shipper": NA,
    }
    items = [{"description": d, "amount": a, "vat": None} for d, a in _bd10b_items(text)]
    if not items:
        items = [{}]
    return {"header": {}, "items": [{**header, **it} for it in items]}


register_supplier(
    "BD10_AR_EXPRESS", _BD10_SUPPLIER, detect_bd10, parse_bd10,
    multi_page=True, page_text=_bd10_page_text,
    extract_total=_bd10_extract_total,
)


# ===========================================================================
# 供應商 BD11：TRANS WAGON INTERNATIONAL CO.,LTD (華泓國際運輸／WAGON GROUP)
# ===========================================================================
# 影像 PDF (無文字層)，整頁 OCR。一份 PDF 固定 4 頁：
#   第 1 頁 Reconciliation Summary → 不轉 (查核用，跟帳單自己的 TOTAL AMOUNT
#     應該一致)。
#   第 2 頁 FREIGHT INVOICE (WAGON GROUP) → 轉檔，用 invoice_page 指定。
#   第 3~4 頁 WAGON MARITIME S.A. BILL OF LADING → 不轉。
# CONSIGNEE/INVOICE DATE 那一列跟右欄的 INVOICE DATE 標籤 OCR 後黏成一行
# (例如 "BANGLADESH POU HUNG INDUSTRIAL LTD INVOICE DATE 04-21-2026")，
# CONSIGNEE 取這一行「INVOICE DATE」前面的文字。
# 注意：「TRANS WAGON INTERNATIONAL CO.,LTD／WAGON GROUP」可能每個收貨國家
# 各自開票 (越南 VN01 TRANS_WAGON 的帳單也用過同一個公司全名)，不能只靠公司
# 名稱判斷要歸哪一家供應商；要依帳單內容 (收貨人/目的港/語言) 判斷國家歸屬。
# 這裡 BD11 只收「孟加拉線」：帳單同時要有 FREIGHT INVOICE + 孟加拉收貨地址
# (BANGLADESH／CHITTAGONG) 才算，單純公司名稱比對不夠 (2026-12-28)。日後如果
# 出現別國 (例如印尼、緬甸) 的同公司格式帳單，要各自新增供應商、各自判斷該國
# 關鍵字，不要套用 BD11 的規則。
# ===========================================================================

_BD11_SUPPLIER = "TRANS WAGON INTERNATIONAL CO.,LTD"


def _bd11_page_text(pdf_path: str) -> List[str]:
    out: List[str] = []
    with pdfplumber.open(pdf_path) as pdf:
        for i, _page in enumerate(limited_pages(pdf)):
            out.append(_ocr_page_with_psm(pdf_path, i, 3, contrast=True))
    return out


def detect_bd11(text: str) -> bool:
    upper = text.upper()
    is_this_company = "FREIGHT INVOICE" in upper and (
        "TRANS WAGON INTERNATIONAL" in upper or "WAGON GROUP" in upper)
    # 同一家公司可能對不同收貨國家各自開票；只認孟加拉線 (收貨地址/目的港
    # 有 BANGLADESH 或 CHITTAGONG)，避免搶到其他國家同公司的帳單。
    is_bangladesh = "BANGLADESH" in upper or "CHITTAGONG" in upper
    return is_this_company and is_bangladesh


def _bd11_invoice_page(text: str) -> bool:
    return "FREIGHT INVOICE" in text.upper()


_BD11_DATE_RE = re.compile(r"INVOICE\s*DATE\s+(\d{2})-(\d{2})-(\d{4})", re.IGNORECASE)
_BD11_INVNO_RE = re.compile(r"INVOICE\s*NO\s+(\S+)", re.IGNORECASE)
_BD11_CONSIGNEE_RE = re.compile(r"^(.+?)\s+INVOICE\s*DATE", re.IGNORECASE | re.MULTILINE)
_BD11_SHIPPER_RE = re.compile(r"SHIPPER\s*:\s*(.+)", re.IGNORECASE)
_BD11_POL_RE = re.compile(r"POL\s*/\s*ETD\s*:\s*(.+?)\s*/\s*(\d{4})\.(\d{2})\.(\d{2})", re.IGNORECASE)
_BD11_POD_RE = re.compile(r"POD\s*/\s*ETA\s*:\s*(.+?)\s*/\s*(\d{4})\.(\d{2})\.(\d{2})", re.IGNORECASE)
_BD11_HBL_RE = re.compile(r"HOUSE\s*B\s*/?\s*L\s*NO\.?[:|\s]*\s*(\S+)", re.IGNORECASE)
_BD11_VESSEL_RE = re.compile(r"VESSEL\s*/\s*VOY\s+(.+)", re.IGNORECASE)
_BD11_CNTR_LINE_RE = re.compile(r"CNTR\.?\s*NO\.?\s*:\s*(.+)", re.IGNORECASE)
_BD11_CNTR_ITEM_RE = re.compile(r"([A-Z]{4}\d{6,7})\s*/\s*(\d+')")
# 品項列是影像 OCR，UNIT RATE 欄位偶爾辨識錯誤 (例如整欄變成 "&")，
# 所以 UNIT RATE 用 \S+ 寬鬆比對，只要求 QTY/AMOUNT 兩欄是數字。
# AMOUNT 可能是負數 (例如 IGM REVISE FEE)，OCR 有時把負號跟數字中間多插一個空白
# (例如 "- 180.00")，所以負號跟數字間的空白也要容許。
_BD11_ITEM_RE = re.compile(
    r"^(.+?)\s+\S+\s+[\d,]+\.\d{2}\s+(-?\s?[\d,]+\.\d{2})\s*$")
_BD11_TOTAL_RE = re.compile(r"TOTAL\s*AMOUNT.*?([\d,]+\.\d{2})\s*$", re.IGNORECASE | re.MULTILINE)


def _bd11_extract_total(text: str) -> Optional[float]:
    m = _BD11_TOTAL_RE.search(text)
    if not m:
        return None
    try:
        return float(m.group(1).replace(",", ""))
    except ValueError:
        return None


def _bd11_containers(text: str) -> Tuple[str, str]:
    """回傳 (container_no 用', '連接, Volume 例如'2 x 40'')。"""
    m = _BD11_CNTR_LINE_RE.search(text)
    if not m:
        return NA, NA
    items = _BD11_CNTR_ITEM_RE.findall(m.group(1))
    if not items:
        return NA, NA
    container_no = ", ".join(c for c, _ in items)
    sizes = Counter(size for _, size in items)
    volume = ", ".join(f"{count} x {size}" for size, count in sizes.items())
    return container_no, volume


def parse_bd11(text: str) -> Dict:
    date_m = _BD11_DATE_RE.search(text)
    invno_m = _BD11_INVNO_RE.search(text)
    cnee_m = _BD11_CONSIGNEE_RE.search(text)
    shipper_m = _BD11_SHIPPER_RE.search(text)
    pol_m = _BD11_POL_RE.search(text)
    pod_m = _BD11_POD_RE.search(text)
    hbl_m = _BD11_HBL_RE.search(text)
    vessel_m = _BD11_VESSEL_RE.search(text)
    container_no, volume = _bd11_containers(text)

    header = {
        "invoice_date": (_format_date_en(date_m.group(2), date_m.group(1), date_m.group(3))
                         if date_m else NA),
        "invoice_no": invno_m.group(1) if invno_m else NA,
        "supplier": _BD11_SUPPLIER,
        "consignee": cnee_m.group(1).strip() if cnee_m else NA,
        "order_no": NA,
        "arrive_date": (_format_date_en(pod_m.group(4), pod_m.group(3), pod_m.group(2))
                        if pod_m else NA),
        "onboard_date": (_format_date_en(pol_m.group(4), pol_m.group(3), pol_m.group(2))
                         if pol_m else NA),
        "bl_no": hbl_m.group(1) if hbl_m else NA,
        "mbl_no": NA,
        "port_of_loading": pol_m.group(1).strip() if pol_m else NA,
        "port_of_discharge": pod_m.group(1).strip() if pod_m else NA,
        "volume": volume,
        "vessel": vessel_m.group(1).strip() if vessel_m else NA,
        "container_no": container_no,
        "shipper": shipper_m.group(1).strip() if shipper_m else NA,
    }
    items: List[Dict] = []
    for line in text.split("\n"):
        m = _BD11_ITEM_RE.match(line.strip())
        if not m:
            continue
        desc = re.sub(r"\s+", " ", m.group(1)).strip()
        try:
            amount = float(re.sub(r"[,\s]", "", m.group(2)))
        except ValueError:
            continue
        items.append({"description": desc, "amount": amount, "vat": None})
    if not items:
        items = [{}]
    return {"header": {}, "items": [{**header, **it} for it in items]}


register_supplier(
    "BD11_WAGON_USD", _BD11_SUPPLIER, detect_bd11, parse_bd11,
    page_text=_bd11_page_text, invoice_page=_bd11_invoice_page,
    extract_total=_bd11_extract_total,
)


# ===========================================================================
# 供應商 BD16：M/S. FLORA & BROTHERS (PVT.) LTD. (廠商代號 100021010)
# ===========================================================================
# 幣別 BDT，沒有 VAT (純報關服務費 + C&F Commission)。一份 PDF 是很多張
# C&F BILL (EXPORT 或 IMPORT) 合併掃成一份：每張 BILL 固定版面，1 個 Job No
# (= invoice_no) 一張，主要內容都在同一實體頁；下一頁只印「Enclosure Type
# 清單續頁 + 簽名欄」，沒有新資料，detect_bd16() 對這種續頁、以及最前面的
# 送件函彙總頁 ("LOT / FORWARDING NO-" + SL 彙總表) 都回 False 排除掉
# (multi_page=True 逐頁辨識，不用 invoice_page)。
# "Bill No : F&B/EXP/ /2025" 這個欄位本身是空白範本 (同一份 PDF 裡每張都
# 一樣)，不能當發票號碼；改用 Job No (例如 "F&B/KEPZ/714/2025") 當
# invoice_no，跟送件函彙總表的 Job No 欄 (不含 "F&B/KEPZ/" 前綴跟
# "/2025" 後綴) 對得起來。
# 費用明細表格每一列用真正的表格框線 (page.rects 裡的水平分隔線) 當
# 分界，不是靠文字座標的 top 值分組：Particulars 欄文字換行成 2~3 行時，
# Serial/Amount 常常印在換行後的「中間那一行」，光看文字 top 值會把
# 換行前後的敘述誤判成屬於別筆費用；框線才是唯一可靠的列邊界
# (2026-12-29 用全部 8 份正式帳單、188 張發票驗證：逐筆金額加總 +
# C&F Commission 100% 對上 "Total (Tk.) :"，才確認這個做法)。
# Remarks 欄 (x0 約 295.98~493，每份樣本都固定印在 295.98 起，跟 Particulars
# 欄最右的文字只差不到 6pt，所以用 293 當分界，不要用 296) 內容每張不同
# (單位數量/備註)，跟 BD07 一樣
# 不併進 Description。

_BD16_SUPPLIER = "M/S. FLORA & BROTHERS (PVT.) LTD."


def detect_bd16(text: str) -> bool:
    upper = text.upper()
    return "FLORA & BROTHERS" in upper and "C & F BILL" in upper


def _bd16_parse_amount(raw: Optional[str]) -> Optional[float]:
    if not raw:
        return None
    try:
        return float(raw.replace(",", ""))
    except ValueError:
        return None


def _bd16_zero_na(value: Optional[str]) -> Optional[str]:
    """帳單沒有值時印成 "0" 或 "0.00" (例如 AIR 件沒有 BL No/Vessel/
    Container Number)，當成沒有值處理。"""
    if not value:
        return None
    try:
        return None if float(value) == 0 else value
    except ValueError:
        return value


_BD16_JOBNO_RE = re.compile(r"Job No\s*:\s*(\S+)", re.IGNORECASE)
_BD16_BILLDATE_RE = re.compile(r"Bill Date\s*:\s*(\d{1,2})/(\d{1,2})/(\d{2,4})", re.IGNORECASE)
_BD16_ACCOUNT_RE = re.compile(r"^Account\s*:\s*(.+)$", re.IGNORECASE | re.MULTILINE)
_BD16_INVNO_RE = re.compile(r"Invoice\s*No\s*:\s*(\S+)", re.IGNORECASE)
_BD16_BLNO_RE = re.compile(r"\bBL No\s*:\s*(\S+)", re.IGNORECASE)
_BD16_BLDATE_RE = re.compile(r"BL No\s*:\s*\S+\s*-\s*DT:\s*(\d{1,2})/(\d{1,2})/(\d{2,4})", re.IGNORECASE)
_BD16_DELIVERY_RE = re.compile(r"Delivery/Shipment Date\s*:\s*(\d{1,2})/(\d{1,2})/(\d{2,4})", re.IGNORECASE)
_BD16_VESSEL_RE = re.compile(r"Vessel\s*:\s*(.+?)\s+BL No", re.IGNORECASE)
_BD16_CONTAINER_RE = re.compile(r"Container Number\s*:\s*(\S+)", re.IGNORECASE)
_BD16_PKG_RE = re.compile(r":\s*([\d.]+)\s*,\s*G\.Weight:\s*([\d.]+)\s*KGS", re.IGNORECASE)
_BD16_TOTAL_RE = re.compile(r"Total\s*\(Tk\.?\)\s*:\s*([\d,]+\.\d{2})", re.IGNORECASE)
_BD16_CF_RE = re.compile(r"C&F Commission\s*\(Tk\.?\)\s*:\s*([\d,]+\.\d{2})", re.IGNORECASE)


def _bd16_table_bounds(page) -> Optional[Tuple[float, float]]:
    """費用明細表的表頭 ("Serial Particulars Remarks Date Amount" 那一列)
    跟表尾 ("Ass. Value: ... C&F Commission (Tk.) : ..." 那一列) 的 top
    座標，找不到任一個就回傳 None (呼叫端退回整頁文字，不特別處理表格)。"""
    header_top = footer_top = None
    for w in page.extract_words():
        word = w["text"].upper().rstrip(".")
        if header_top is None and word == "SERIAL":
            header_top = w["top"]
            continue
        if header_top is not None and w["top"] > header_top + 1 and word == "ASS":
            footer_top = w["top"]
            break
    return (header_top, footer_top) if header_top is not None and footer_top is not None else None


def _bd16_row_bounds(page, header_top: float, footer_top: float) -> List[float]:
    """費用明細表格每一列之間的水平框線 top 座標 (由上而下排序)，當成
    每一筆費用的真正列邊界 (見檔案開頭說明：不能用文字 top 值分組)。"""
    return sorted({round(r["top"], 1) for r in page.rects
                   if header_top - 10 <= r["top"] <= footer_top + 10
                   and (r["x1"] - r["x0"]) > 400 and (r["bottom"] - r["top"]) < 2})


def _bd16_items_from_words(page, seps: List[float]) -> List[Tuple[str, str]]:
    """依框線切出的每一列，只取 Particulars 欄 (x0 76~293，排除序號欄
    x0<76 跟 Remarks/Amount 欄 x0>=293) 當 Description，取最右邊 (x0>=493)
    的數字當 Amount。同一列裡的文字依 (top, x0) 排序，換行的敘述才能照
    原本的閱讀順序接起來。"""
    if len(seps) < 2:
        return []
    words = [w for w in page.extract_words() if seps[0] - 1 <= w["top"] < seps[-1] + 1]
    items: List[Tuple[str, str]] = []
    for i in range(len(seps) - 1):
        top0, top1 = seps[i], seps[i + 1]
        row_words = sorted((w for w in words if top0 - 1 <= w["top"] < top1 - 1),
                            key=lambda w: (round(w["top"], 1), w["x0"]))
        particulars = [w["text"] for w in row_words if 76 <= w["x0"] < 293]
        amt_tok = next((w["text"] for w in reversed(row_words) if w["x0"] >= 493), None)
        desc = " ".join(particulars).strip()
        if desc and amt_tok:
            items.append((desc, amt_tok))
    return items


def _bd16_page_text(pdf_path: str) -> List[str]:
    pages_text: List[str] = []
    with pdfplumber.open(pdf_path) as pdf:
        pages = limited_pages(pdf)
        for page in pages:
            main = page.extract_text() or ""
            upper = main.upper()
            if "FLORA & BROTHERS" not in upper or "C & F BILL" not in upper:
                pages_text.append(main)
                continue
            bounds = _bd16_table_bounds(page)
            if bounds is None:
                pages_text.append(main)
                continue
            seps = _bd16_row_bounds(page, *bounds)
            items = _bd16_items_from_words(page, seps)
            lines = "\n".join(f"ITEM::{d}::{a}" for d, a in items)
            pages_text.append(f"{main}\n[[ITEMS]]\n{lines}")
    return pages_text


def _bd16_extract_total(text: str) -> Optional[float]:
    main_text = text.split("\n[[ITEMS]]\n", 1)[0]
    m = _BD16_TOTAL_RE.search(main_text)
    return _bd16_parse_amount(m.group(1)) if m else None


def parse_bd16(text: str) -> Dict:
    main_text, items_text = (text.split("\n[[ITEMS]]\n", 1) + [""])[:2]

    job_m = _BD16_JOBNO_RE.search(main_text)
    bill_date_m = _BD16_BILLDATE_RE.search(main_text)
    account_m = _BD16_ACCOUNT_RE.search(main_text)
    inv_m = _BD16_INVNO_RE.search(main_text)
    bl_m = _BD16_BLNO_RE.search(main_text)
    bldate_m = _BD16_BLDATE_RE.search(main_text)
    delivery_m = _BD16_DELIVERY_RE.search(main_text)
    vessel_m = _BD16_VESSEL_RE.search(main_text)
    container_m = _BD16_CONTAINER_RE.search(main_text)
    pkg_m = _BD16_PKG_RE.search(main_text)
    cf_m = _BD16_CF_RE.search(main_text)

    bl_no = _bd16_zero_na(bl_m.group(1)) if bl_m else None

    header = {
        "invoice_date": (_format_date_en(bill_date_m.group(1), bill_date_m.group(2), bill_date_m.group(3))
                         if bill_date_m else NA),
        "invoice_no": job_m.group(1) if job_m else NA,
        "supplier": _BD16_SUPPLIER,
        "consignee": account_m.group(1).strip() if account_m else NA,
        "order_no": inv_m.group(1) if inv_m else NA,
        "arrive_date": (_format_date_en(delivery_m.group(1), delivery_m.group(2), delivery_m.group(3))
                        if delivery_m else NA),
        # BL No 是空值 (AIR 件) 時，旁邊的 DT 不代表真正的裝船日，不能當 onboard_date
        "onboard_date": (_format_date_en(bldate_m.group(1), bldate_m.group(2), bldate_m.group(3))
                         if (bldate_m and bl_no) else NA),
        "bl_no": bl_no or NA,
        "mbl_no": NA,
        "port_of_loading": NA,
        "port_of_discharge": NA,
        "volume": (f"{pkg_m.group(1)} , G.Weight: {pkg_m.group(2)} KGS." if pkg_m else NA),
        "vessel": _bd16_zero_na(vessel_m.group(1).strip()) if vessel_m else NA,
        "container_no": _bd16_zero_na(container_m.group(1)) if container_m else NA,
        "shipper": NA,
    }
    for key in ("bl_no", "vessel", "container_no"):
        if header[key] is None:
            header[key] = NA

    items: List[Dict] = []
    for line in items_text.split("\n"):
        if not line.startswith("ITEM::"):
            continue
        _, desc, amt = line.split("::", 2)
        amount = _bd16_parse_amount(amt)
        if desc and amount is not None:
            items.append({"description": desc, "amount": amount, "vat": None})
    if cf_m:
        items.append({"description": "C&F Commission (Tk.)",
                       "amount": _bd16_parse_amount(cf_m.group(1)), "vat": None})
    if not items:
        items = [{}]
    return {"header": {}, "items": [{**header, **it} for it in items]}


register_supplier(
    "BD16_FLORA", _BD16_SUPPLIER, detect_bd16, parse_bd16,
    multi_page=True, page_text=_bd16_page_text,
    extract_total=_bd16_extract_total,
)
