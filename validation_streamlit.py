# -*- coding: utf-8 -*-
"""
validation_streamlit.py
=======================
擷取結果的驗證層 (Validation)

問題背景：供應商 PDF 格式千變萬化，規則不可能 100% 抓對，而且不可能替
每一份帳單都人工做正確答案 Excel。所以這裡改用「帳單本身就該成立的規則」
自動檢查擷取結果合不合理，不需要正確答案：

  1. 必填欄位缺失 (ERROR)：INVOICE NO、SUPPLIER、CONSIGNEE、Description、AMOUNT。
     INVOICE DATE 缺值例外，只標 WARN，不算重大錯誤 (2026-11-12 使用者最高規則，
     所有供應商適用：原帳單本身常漏填發票日期，不該整張發票被打成低信心)。
  2. 格式檢查：金額/稅額不是數字、日期格式認不得、金額為負數 (帳單有
     CREDIT 字樣的折讓不計入)。
  3. 金額勾稽：沿用 audit_invoice_totals() 的三項稽核 (未稅加總=未稅總額、
     未稅+稅額=含稅總額、含稅-代扣稅=實付金額)，任何一項不一致就是錯誤。
     完全沒有勾稽 (NO_TOTAL_AUDIT，帳單找不到總額或供應商還沒有稽核規則)：
     金額沒有被查核過，信心等級直接降為「低」(2026-11-12 使用者規定，
     所有供應商適用)。

每個問題分三種嚴重度：
  ERROR  幾乎確定抓錯，一定要人工複查 (信心等級直接降為「低」)
  WARN   可疑，建議複查
  INFO   不是錯誤，但降低信心 (NO_TOTAL_AUDIT 例外：見上方第 3 點，直接降為「低」)

每張發票算出一個 0~1 的信心度與「高/中/低」信心等級，低信心的發票會觸發
fallback_streamlit.py 的備援擷取，並列入異常清單 (Exceptions)。

這支檔案只讀取擷取結果，不修改任何供應商規則或核心引擎的行為。
"""

import io
import re
from typing import Dict, List, Optional, Pattern, Tuple, Union

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

from extract_utils_streamlit import (
    NA,
    DATE_FIELD_CODES,
    SUPPLIER_REGISTRY,
    _coerce_to_date,
    _group_rows_by_invoice,
    _is_na,
    _mol_is_draft_series,
    normalize_value,
)
from logger_streamlit import get_logger

ERROR = "ERROR"
WARN = "WARN"
INFO = "INFO"

# 每個問題從信心度 1.0 扣掉的分數
_SEVERITY_PENALTY = {ERROR: 0.35, WARN: 0.1, INFO: 0.05}

# 使用者指定的必要欄位：抬頭 4 個 + 費用明細 2 個 (description/amount，見
# _check_items())。缺任何一個都是 ERROR。其餘 12 個欄位為選填，缺值不算
# 異常 (選填欄位不做格式檢查)。
REQUIRED_HEADER_FIELDS = ("invoice_date", "invoice_no", "supplier", "consignee")

# 個別供應商：必填欄位缺值只標 WARN (等級最多「中」)，不直接判定 ERROR/低。
# 使用者 2026-11-16 規定：VN02 VĨNH HƯNG LONG 的「DỤ ĐỨC CHI HỘ」工作表 (代墊吊
# 櫃費) 本身沒有發票字軌，程式故意填 N/A (suppliers_vietnam_streamlit.py 的
# doc_const="N/A")，不是抓錯，INVOICE NO 缺值降為 WARN。只適用這家供應商；其他
# 供應商的 INVOICE NO 缺值仍是 ERROR。
# 使用者 2026-11-16 規定：VN11 APL_VN 的 POUYUEN DN 系列工作表本身沒有 Inv# 欄
# (suppliers_vietnam_streamlit.py 的 inv_col 找不到該欄，填 N/A)，不是抓錯，
# INVOICE NO 缺值降為 WARN。只適用這家供應商。
# VN12 NGUYEN_HUONG 舊版 (T01-2025~T2-2026) 的整張 VAT 8% 彙總列故意把 INVOICE NO
# 填 N/A (suppliers_vietnam_streamlit.py 的 vat_na_fields，2026-11-10 答案)：這不是
# 一張真的發票，沒有字軌可填。每票本身 (日期當發票號碼) 不受影響，仍是 ERROR。
# VN14 ORIENTAL_MULTIMODAL 有幾種版面 (格式 C2/D2/D3，例如 BANGKE TRUCK/SEA (2) 系列)
# 帳單本身完全沒有 "TO:" 客戶欄，檔名也沒有集團公司名稱可以頂替：CONSIGNEE 填 N/A
# 是使用者 2026-11-19 在 VN14_Claude_Code_修改說明.md 確認過的行為 (不是抓錯)，
# 缺值降為 WARN。帳單上真的有 "TO:" 時仍正常擷取，不受影響。
# CH28 超捷 (原 CH03，2026-12-27 改代號)：空運请款明细/费用确认书本身沒有發票
# 字軌 (使用者 CH28_Claude_Code_修改說明.md 確認："INVOICE NO | N/A")，INVOICE
# NO 填 N/A 是帳單本來就沒有，不是抓錯，缺值降為 WARN (2026-12-02)。
# CH04 中資富華：格式 A (成品鞋運輸對帳單) 整份帳單本身沒有發票號碼欄位；
# 格式 C (上高出口請款明細) 只有檔案第 1 個車次可能有「運費請款發票號碼」，
# 其餘車次固定 N/A (suppliers_china_streamlit.py 的 _ch04_c_finish_block 說明)。
# 兩種都是帳單本來就沒有字軌，不是抓錯，缺值降為 WARN (2026-12-31)。
# CH12 深圳市中世通物流有限公司：「运费」「文件费THC费」兩張工作表本身都
# 沒有發票號碼欄位 (suppliers_china_streamlit.py 固定填 "N/A")，帳單本來就
# 沒有字軌，不是抓錯，缺值降為 WARN (2027-01-01)。
# CH14 華泓 (深圳分公司) 格式 A「费用确认书」：帳單本身沒有發票號碼欄位
# (suppliers_china_streamlit.py 的 _ch14a_default_header 固定填 "N/A")，帳單
# 本來就沒有字軌，不是抓錯，缺值降為 WARN (2027-01-01)。格式 B/C 都有真正
# 的發票號碼 (INVOICE NO:/Invoice NO.)，不受影響。
# CH10 廣東運通：Excel 對帳單/匯總表/派送單表頭的「工作编号/工作号/发票号码」
# 三種欄名其實是同一個內部工作批號 (同一批貨在不同工作表，欄名換成「发票
# 号码」但數值跟「工作号」一樣，例如 2025.08 廣東運通進口運輸&代墊賬單.xlsx
# 的 20264648)，不是真正的稅務發票號碼，固定填 "N/A" (suppliers_china_
# streamlit.py 的 _ch10_default_header)。帳單本來就沒有字軌，不是抓錯，
# 缺值降為 WARN (2027-01-01 使用者確認)。只有 PDF 電子發票版型 (parse_ch10)
# 有真正的發票號碼，不受影響。
# CH17 宜春市天祥报关有限公司：「報關費明細」工作表本身沒有發票號碼欄位
# (suppliers_china_streamlit.py 的 _ch17_default_header 固定填 "N/A")，帳單
# 本來就沒有字軌，不是抓錯，缺值降為 WARN (2027-01-01)。
# CH13 江西上高縣恒定物流有限公司：格式 A (進口)／格式 B (出口週結) 整份
# 帳單本身沒有發票號碼、也沒有 CONSIGNEE (集團公司名稱) 欄位；格式 C
# (上高xxxx 分頁) 只有第 1 筆車次有「運費請款發票號碼」，其餘固定 N/A，
# CONSIGNEE 三種格式都沒有 (suppliers_china_streamlit.py 的
# _ch13_default_header 固定填 "N/A")。帳單本來就沒有字軌/客戶名稱欄，
# 不是抓錯，兩個欄位缺值都降為 WARN (2027-01-01 使用者確認)。
# CH25 拓領 (格式 A/B，內貿「對帳單/內貿帳單」)：帳單本身沒有正式發票號碼
# 欄位 (只有格式 C 電子發票才有，suppliers_china_streamlit.py 的
# _ch25_default_header 固定填 "N/A")，帳單本來就沒有字軌，不是抓錯，缺值
# 降為 WARN (2027-01-02 使用者確認)。CONSIGNEE 已改抓固定值「东莞宝成鞋业
# 有限公司」(格式 A/B 帳單上的「生产商」欄)，不受影響。
# CH19 東莞市联康物流有限公司：4 種版型 (對帳單/請款明細) 全部都是聯康
# 自己的內部單據，沒有一種有正式發票號碼欄位 (suppliers_china_streamlit.py
# 的 _ch19_default_header 固定填 "N/A")，缺值降為 WARN (2027-01-01 使用者
# 回報低信心，6 個回歸樣本橫跨 4 種版型都驗證過)。CONSIGNEE 只有格式 B
# (成品鞋出口運輸費對賬單內銷/外銷) 和快遞費兩種版型本來就沒有集團公司
# 名稱欄，缺值才降為 WARN；格式 A2 (物流園明細) 已改抓「关联进口方」欄
# 逐列填入真正的集團公司名稱，格式 A1/C 本來就有值，都不受影響。
# CH26 广州市星珩物流有限公司：東莞寶成內貿陸運對帳單 (表頭只印制單人/
# 電話/開票公司/稅號/開戶行)，整份帳單本來就沒有發票號碼欄位
# (suppliers_china_streamlit.py 的 _ch26_default_header 固定填 "N/A")，
# 帳單本來就沒有字軌，不是抓錯，缺值降為 WARN (2027-01-02 使用者確認)。
# CONSIGNEE 已改抓「生产商」欄 (統一寫「东莞宝成鞋业有限公司」)，不受影響。
SUPPLIER_WARN_ONLY_HEADER_FIELDS = {"VINH_HUNG_LONG": {"invoice_no"}, "APL_VN": {"invoice_no"},
                                     "NGUYEN_HUONG": {"invoice_no"},
                                     "ORIENTAL_MULTIMODAL": {"consignee"},
                                     "CH28": {"invoice_no"},
                                     "CH04": {"invoice_no"},
                                     "CH12": {"invoice_no"},
                                     # CH10「中港賬」表部分月份 (2025.02、2025.04) 原帳單
                                     # 沒印「客户名称：」consignee 標籤，同系列其他月份都有，
                                     # 見 suppliers_china_streamlit.py CH10 區塊的說明。
                                     "CH10": {"invoice_no", "consignee"},
                                     "CH13": {"invoice_no", "consignee"},
                                     "CH14": {"invoice_no"},
                                     "CH17": {"invoice_no"},
                                     "CH19": {"invoice_no", "consignee"},
                                     "CH25": {"invoice_no"},
                                     "CH26": {"invoice_no"}}

# 個別供應商另外的必要欄位 (使用者在答案 Excel 提示列標「(必要)」的欄位)：
# {供應商: {欄位: 缺值時的等級}}。"container_no" 只在整櫃 (材積是「數量X櫃型」) 時才必要。
# - KUEHNE_NAGEL (使用者 2026-10-31，樣本 JKT1521476)：Volume 缺值先列 WARN；貨櫃號碼非必要 (2026-11-02 使用者規定：
#   沒抓到櫃號不計入 ERROR，有值仍檢查格式)；
#   沒有 VAT 的帳單只要通過金額稽核就可以，所以 VAT 不列入。
# - DHL / INDOPROSTIME_TRANSPORT / OPL (使用者 2026-10-31，KEY 值範例)：缺值列 WARN (等級最多「中」)。
#   VAT 一律不列入：這幾家都有含稅總額勾稽，帳單有印稅金卻漏抓會勾稽不符 (ERROR)，沒有稅金不扣分。
# 新的 KEY 值範例：用 invoice-answer-check skill 的 required_fields.py 讀出「(必要)」欄位。
_W = "WARN"
SUPPLIER_REQUIRED_FIELDS = {
    "KUEHNE_NAGEL": {
        "arrive_date": "ERROR", "onboard_date": "ERROR", "bl_no": "ERROR",
        "port_of_loading": "ERROR", "port_of_discharge": "ERROR", "vessel": "ERROR",
        "volume": "WARN",
    },
    "DHL": {"onboard_date": _W, "bl_no": _W, "port_of_loading": _W, "port_of_discharge": _W,
            "volume": _W},
    # 船名、材積改為非必要值 (使用者 2026-11-22 規定：只有 ID07 適用，缺值不扣分、不列異常)
    "INDOPROSTIME_TRANSPORT": {"order_no": _W, "bl_no": _W, "mbl_no": _W, "port_of_loading": _W,
                               "shipper": _W},
    "OPL": {"arrive_date": _W, "onboard_date": _W, "bl_no": _W, "mbl_no": _W,
            "port_of_loading": _W, "port_of_discharge": _W, "volume": _W, "vessel": _W,
            "container_no": _W, "shipper": _W},
}
_FCL_VOLUME_RE = re.compile(r"\d+\s*X\s*\d{2}", re.IGNORECASE)
# 必要欄位只檢查 KEY 值範例那種版型 (使用者 2026-10-31)：
# OPL 只檢查 NCLR 開頭的進口帳單；CT-/IP-/AT- 等其他版型本來就沒有主提單、出貨方。
SUPPLIER_REQUIRED_WHEN = {
    "OPL": lambda row: str(row.get("invoice_no") or "").upper().startswith("NCLR"),
}

# 正確答案裡常見的「不適用」佔位字元，視同空值 (不算缺漏)
_PLACEHOLDERS = {"-", "--", "/"}

# 解析器判定「原帳單無法判讀」時，把 description 設成這個標記，驗證層判 ERROR (原因：無法判讀)
UNREADABLE_DESC = "UNREADABLE"

# HANDAL 專用：費用名稱整段被 OCR 讀成無法辨識的亂碼、但金額還讀得到時的標記
# (見 suppliers_indonesia_streamlit._HANDAL_UNRECOGNIZED_DESC，值要一致)。
# 跟 UNREADABLE_DESC 不同：這裡金額是對的，只是名稱不確定，只標 WARN
# (信心等級最多「中」)，不是 ERROR (2026-11-23 樣本 NIKO-JAN 2025)。
_HANDAL_UNRECOGNIZED_DESC = "UNRECOGNIZED (OCR)"

# VN06 BINH_TAN 專用：整份帳單是「年度彙總重複報表」(例如 "List tổng truck
# fee-2025.xls"：PTT No. 是純批號、不是客戶代碼，資料跟已經轉檔過的每週檔案
# 重複，見 suppliers_vietnam_streamlit.py 的 rollup_marker)。這張表本身不是
# 一張發票，不該因為抓不到發票號碼/日期/客戶名稱被判 ERROR 打成「低」，改成
# 單純 INFO 說明，不扣分 (2026-11-23 使用者確認)。值要跟 suppliers_vietnam_
# streamlit.py 一致。
DUPLICATE_ROLLUP_DESC = "DUPLICATE_ROLLUP"

# 已知的「原帳單本身的問題」：使用者核對過原帳單，確認不是擷取錯誤。使用者
# 規定原帳單的問題不標示為 WARN、不反紅：改成 INFO (只當附註、不扣信心分數、
# 不影響信心等級)，說明後面註記屬原帳單問題。
#   供應商 key -> {(欄位代碼, 規則代碼): (說明, 只在這些原始值時才算；None=不限)}
#   原始值也可以是 re.Pattern (整個值符合才算)，給「每張不同、但格式固定」的值用
KNOWN_SOURCE_ISSUES: Dict[str, Dict[Tuple[str, str], Tuple[str, Optional[Union[set, Pattern]]]]] = {
    "MAERSK": {
        ("arrive_date", "DATE_FORMAT"): ("MAERSK 原帳單的 ETA 本身就是「--」", {"--"}),
    },
    # KUEHNE_NAGEL 原帳單的 ETD/ATD、ETA/ATA 欄本來就是空白 (使用者 2026-11-01 確認，
    # 例如 JKT1485198、JKT1517926)：只在值為空白時才算，有值但抓不到仍列 ERROR
    "KUEHNE_NAGEL": {
        ("onboard_date", "MISSING_REQUIRED"): ("KUEHNE NAGEL 原帳單的 ETD/ATD 欄本來就是空白", {"N/A", "None", ""}),
        ("arrive_date", "MISSING_REQUIRED"): ("KUEHNE NAGEL 原帳單的 ETA/ATA 欄本來就是空白", {"N/A", "None", ""}),
    },
    # DHL 印尼帳單：DUTIES & TAXES / INBOUND 版型原帳單沒有開船日、啟運港、目的港、材積、提單號碼
    # (使用者 2026-11-02 確認：列備註，不算錯誤)；只限擷取不到的空值，有值仍照常檢查
    "DHL": {
        ("onboard_date", "MISSING_REQUIRED"): ("DHL 原帳單沒有開船日", {"N/A", "None", ""}),
        ("port_of_loading", "MISSING_REQUIRED"): ("DHL 原帳單沒有啟運港", {"N/A", "None", ""}),
        ("port_of_discharge", "MISSING_REQUIRED"): ("DHL 原帳單沒有目的港", {"N/A", "None", ""}),
        ("volume", "MISSING_REQUIRED"): ("DHL 原帳單沒有材積", {"N/A", "None", ""}),
        ("bl_no", "MISSING_REQUIRED"): ("DHL 原帳單沒有提單號碼", {"N/A", "None", ""}),
    },
    "RONG_A_CHAU": {
        ("invoice_date", "MISSING_REQUIRED"): ("RỒNG Á CHÂU 的 Excel 對帳表本身沒有發票日期", None),
        # 擷取規則只在費用金額不為 0 時才轉成一列，金額空白的只會是使用者規定
        # 「進口每筆出貨都要列」的 VAT / VAT PASS THROUGH 列 (稅額 0 時金額、稅額都 N/A)
        ("amount", "MISSING_REQUIRED"): ("進口每筆出貨都列 VAT 列，VAT PASS THROUGH 為 0 時金額與稅額皆為 N/A", None),
    },
    # 曜捷 (OPL_USD) 某些費用列原帳單本身品名欄就是空白 (使用者 2026-11-17 確認，
    # 例如 SPOE2505038 的整櫃包乾費用，金額稽核本身是對的)：只在抓不到品名時才算
    "OPL_USD": {
        ("description", "MISSING_REQUIRED"): ("曜捷原帳單這筆費用的品名欄本身是空白", {"N/A", "None", ""}),
    },
    "INDOPROSTIME_TRANSPORT": {
        # 帳單印 "2026-JUN-31" (6 月沒有 31 日)；[POUCHEN]_IPE JUNI 的 FLIGHT 印
        # "CI761/287052025" (日期多一碼，得到 2025-MAY-87，使用者 2026-10-30 確認)
        ("arrive_date", "DATE_FORMAT"): ("INDOPROSTIME 原帳單的日期本身就不存在",
                                         {"2026-JUN-31", "2025-MAY-87"}),
        ("onboard_date", "DATE_FORMAT"): ("INDOPROSTIME 原帳單的日期本身就不存在",
                                          {"2026-JUN-31", "2025-MAY-87"}),
        # 原帳單本來就沒有 B/L NO. 值 (使用者 2026-11-01 確認，不計入)
        ("bl_no", "MISSING_REQUIRED"): ("INDOPROSTIME 原帳單本來就沒有 B/L NO. 值", None),
    },
    # VC/DV 對帳表 (parse_cong_thanh_sheets -> _ct_statement) 的「VAT」彙總列、
    # 或沒有 SO INV 的對帳單層級調整列 (_ct_statement 的 extra/調整分支)，兩種都
    # 沿用 header["invoice_no"]；原帳單抬頭本身沒有任何「No:」字軌可抓時，這兩種
    # 列就會是 None/N/A，不是擷取錯誤 (使用者 2026-11-21 確認，THANG/POUSUNG 對
    # 帳表皆適用)。只限這兩種列真的抓不到值時才算，一般明細列仍逐列檢查。
    # 荣庆 (CH03) 請款明細逐筆品項的「請款發票號碼」欄，只有在該筆貨已經
    # 開立正式發票時才會填號碼 (一長串數字)，大多數品項本身就是空白 (使用者
    # 2026-12-31 確認，比照 INDOPROSTIME 的 B/L NO. 前例)。只限抓不到值時才算。
    "CH03": {
        ("invoice_no", "MISSING_REQUIRED"): ("CH03 原帳單大多數品項尚未開立發票，發票號碼欄本身空白", None),
    },
    "CONG_THANH": {
        ("invoice_no", "MISSING_REQUIRED"): (
            "CONG THANH 對帳單的 VAT 彙總列或對帳單層級調整列，原帳單抬頭本身沒有發票號碼",
            {"None", "N/A", ""}),
    },
    # CH05_USD 格式 1「請款明細匯總表/發票明細表」PDF (parse_ch05_usd ->
    # _ch05u_f1_pdf_parse)：整份只是發票日期/BL#/發票號碼/金額的清單，
    # 連費用項目名稱欄都沒有 (description 固定填 "發票金額"，不是帳單原文)，
    # 不是逐筆明細的正式發票，原帳單本身沒有客戶/集團公司名稱欄位可抓
    # (使用者 2026-12-31 確認：先查證過這個版型真的沒有費用項目名稱欄，
    # 才能判定它跟一般發票不同)。Excel 版 (_ch05u_f1_excel_sheet) 用工作表
    # 名稱頂替 consignee，不受影響；只有 PDF 版才會缺這個值。
    "CH05_USD": {
        ("consignee", "MISSING_REQUIRED"): (
            "CH05 請款明細匯總表/發票明細表原帳單只是發票金額清單，沒有費用項目名稱欄，也沒有客戶名稱欄位",
            {"N/A", "None", ""}),
    },
    # CH23 裕元物流每份對帳單只印供應商自己的名字 (抬頭、匯款資訊)，沒有「集團
    # 公司名稱」欄位；只有內部成本「廠別」代碼 (2150/2151/2260…)，已經抓進
    # Order No. 欄 (見 suppliers_china_streamlit._ch23_parse_sheet)。使用者
    # 2027-01-02 確認原帳單本來就沒有這個欄位，不是擷取漏抓。
    "CH23": {
        ("consignee", "MISSING_REQUIRED"): (
            "裕元物流對帳單原文沒有集團公司名稱欄位，只有廠別代碼 (已存入 Order No.)",
            {"N/A", "None", ""}),
    },
}
# INDO PROSTIME EXPRESS (ID16) 與 TRANSPORT (ID07) 是兩個供應商 (使用者 2026-11-01 要求分開)。
# EXPRESS 先沿用 TRANSPORT 的原帳單問題清單當起點，之後依 EXPRESS 樣本各自調整，不再共用同一份。
KNOWN_SOURCE_ISSUES["INDOPROSTIME_EXPRESS"] = dict(KNOWN_SOURCE_ISSUES["INDOPROSTIME_TRANSPORT"])
# 上面 B/L NO. 缺值的原帳單規則只限 TRANSPORT，EXPRESS 不沿用 (使用者 2026-11-01)
KNOWN_SOURCE_ISSUES["INDOPROSTIME_EXPRESS"].pop(("bl_no", "MISSING_REQUIRED"), None)

# 供應商例外：這些 (欄位, 規則) 對該供應商不是問題，連附註都不列 (使用者規定)
SUPPLIER_EXEMPTIONS: Dict[str, set] = {
    # CONG THANH 是拖車行：CONT/XE 欄是車牌或簡寫櫃號、Số xe (車號) 可能只有
    # 數字、帳單上原本就是 0 (或空白視為 0) 的費用，都照抄原文；負數是對帳單
    # 層級的扣款 (例如貨損)，使用者確認正確
    "CONG_THANH": {("amount", "AMOUNT_ZERO"), ("amount", "AMOUNT_NEGATIVE")},
    # PSS Excel 帳單的 AMOUNT 為負數 = 折讓/扣款 (使用者 2026-10-31 確認：中 folder 的 -500,000)
    "PUTRA_SEJAHTERA_SENTOSA": {("amount", "AMOUNT_NEGATIVE")},
    # ECOMET 費用 DISCOUNT TERLAMBAT 為負數 = 折讓 (使用者確認，D26-03-0263 -500,000)
    "ECOMET": {("amount", "AMOUNT_NEGATIVE")},
    # VINH_HUNG_LONG 運費表 (CƯỚC VC POU YUEN) 的補差額調整列為負數 = 折讓/扣款
    # (使用者 2026-11-20 確認："THÁNG 2 (LẦN 1) - CƯỚC VC POU YUEN" 的「Bù trừ
    # chênh lệch giá cước của cont 40 và cont 20」調整列，CƯỚC VC TRONG TPHCM
    # 欄為 -446,040)
    "VINH_HUNG_LONG": {("amount", "AMOUNT_NEGATIVE")},
    # FEDEX 的 "Discounts Base Discount" 本來就是折讓，parse_fedex() 固定把它
    # 存成負數再跟 Freight/Other Charges 加總 (使用者 2026-12-29 確認)
    "FEDEX": {("amount", "AMOUNT_NEGATIVE")},
    # CH26 星珩「手续费2.5%（扣減）」是固定費率的手續費扣款，每份帳單都有
    # 這筆，不是臨時折讓/扣款，使用者 2027-01-02 確認不用再提醒
    "CH26": {("amount", "AMOUNT_NEGATIVE")},
    # CH14 华泓「其他/应收款」負數列是跟別筆發票的扣款/沖帳 (例如
    # 230510071782洗柜费)，使用者 2027-01-02 確認是帳單本來就有的折讓/扣款
    "CH14": {("amount", "AMOUNT_NEGATIVE")},
}

# 供應商例外：帳單本身完全沒有總額/合計欄位可以勾稽金額，不當作「未勾稽」
# 拖累成「低」(見下方 _level() 的 NO_TOTAL_AUDIT 規則)。CH28 超捷 (原 CH03，
# 2026-12-27 改代號) 的空運请款明细/费用确认书全系列樣本都沒有合計列，查核
# 方式是跟明細本身的加總比對 (見 CH28_Claude_Code_修改說明.md)，不是漏做稽核，
# 使用者 2026-12-02 確認這家供應商另做例外；其他供應商未勾稽仍一律列為「低」
# (2026-11-12 最高指導原則，所有供應商都適用，不要套用到新供應商上除非使用者
# 另外確認)。
SUPPLIER_NO_TOTAL_AUDIT_EXEMPT = {"CH28"}


LEVEL_HIGH = "高"
LEVEL_MEDIUM = "中"
LEVEL_LOW = "低"

FIELD_LABELS: Dict[str, str] = {
    "invoice_date": "INVOICE DATE 發票日期", "invoice_no": "INVOICE NO 發票號碼",
    "supplier": "SUPPLIER 供應商名稱", "consignee": "CONSIGNEE 集團公司名稱",
    "description": "Description 費用名稱", "amount": "AMOUNT 金額", "vat": "VAT 營業稅額",
    "order_no": "Order No. 訂單號碼", "arrive_date": "Arrive Date 到達日",
    "onboard_date": "on board date 開船日", "bl_no": "B/L NO. 提單號碼",
    "mbl_no": "MBL NO. 主提單號碼", "port_of_loading": "Port of Loading 啟運港",
    "port_of_discharge": "Port of discharge 目的港", "volume": "Volume 材積",
    "vessel": "Vessel 船名", "container_no": "Container no. 貨櫃號碼",
    "shipper": "Shipper 出貨方",
    "total": "金額總計", "supplier_key": "供應商辨識", "extraction": "擷取方式",
}


def _issue(severity: str, field: str, rule: str, message: str,
           row: Optional[int] = None) -> Dict:
    """row：問題出在這張發票的第幾筆費用 (0 起算)；抬頭/整張發票層級的問題
    不帶 row。本機轉檔工具用它把 Excel 裡對應的儲存格反紅。"""
    issue = {"severity": severity, "field": field, "rule": rule, "message": message}
    if row is not None:
        issue["row"] = row
    return issue


def _is_blank(value) -> bool:
    """N/A、空值，或「-」這類不適用佔位字元。"""
    return _is_na(value) or str(value).strip() in _PLACEHOLDERS


def _to_number(value) -> Optional[float]:
    """金額/稅額轉成數字；N/A 回傳 None；轉不出來 (不是數字) 回傳 NaN 標記。"""
    if _is_na(value):
        return None
    if isinstance(value, bool):
        return float("nan")
    if isinstance(value, (int, float)):
        return float(value)
    try:
        return float(str(value).replace(",", "").strip())
    except ValueError:
        return float("nan")


def _check_header(row: Dict, supplier_key: Optional[str] = None) -> List[Dict]:
    issues = []
    if row.get("_reopened_reason"):
        # 同一個發票號碼在帳單裡出現好幾次、內容卻不同 (見
        # extract_utils_streamlit._drop_duplicate_invoice_pages())：疑似供應商
        # 重開/更正過，強制列為 ERROR (信心等級「低」) 等人工核對，不管其他
        # 欄位是否正確 (使用者 2026-11-23 規定)。
        issues.append(_issue(ERROR, "invoice_no", "DUPLICATE_INVOICE_NO_REOPENED",
                             row["_reopened_reason"]))
    for code in REQUIRED_HEADER_FIELDS:
        if _is_blank(row.get(code)):
            # 缺發票日期不算重大錯誤，只標 WARN (信心等級最多「中」)，不直接判定「低」。
            # 2026-11-12 使用者最高規則：所有供應商都適用，原帳單本身常漏填發票日期，
            # 不該整張發票被打成低信心。其餘必填欄位 (INVOICE NO/SUPPLIER/CONSIGNEE)
            # 不受影響，仍是 ERROR。
            warn_only = code == "invoice_date" or code in SUPPLIER_WARN_ONLY_HEADER_FIELDS.get(supplier_key or "", ())
            severity = WARN if warn_only else ERROR
            issues.append(_issue(severity, code, "MISSING_REQUIRED",
                                 f"必填欄位「{FIELD_LABELS[code]}」抓不到值"))
    applies = SUPPLIER_REQUIRED_WHEN.get(supplier_key or "", lambda _row: True)(row)
    for code, level in (SUPPLIER_REQUIRED_FIELDS.get(supplier_key or "", {}) if applies else {}).items():
        if code == "container_no" and not _FCL_VOLUME_RE.search(str(row.get("volume") or "")):
            continue    # 散貨 (LCL)、空運沒有櫃號
        if _is_blank(row.get(code)):
            issues.append(_issue(ERROR if level == "ERROR" else WARN, code, "MISSING_REQUIRED",
                                 f"必要欄位「{FIELD_LABELS[code]}」抓不到值"))
    for code in DATE_FIELD_CODES:
        raw = row.get(code)
        if _is_na(raw):
            continue
        if _coerce_to_date(raw) is None:
            issues.append(_issue(WARN, code, "DATE_FORMAT",
                                 f"「{FIELD_LABELS[code]}」日期格式無法辨識：{raw}"))
    return issues


# Excel 帳單的合計列公式錯誤 (呼叫端檢查後放進 extra_issues，見
# extract_utils.excel_formula_issues())
RULE_EXCEL_FORMULA = "EXCEL_FORMULA_RANGE"


def _explain_by_formula_issue(issues: List[Dict], formula_unreadable: bool = False) -> List[Dict]:
    """Excel 帳單的查驗順序：先查 Excel 公式，再查每票，最後查整份帳單合計。
    已經查到合計列公式錯誤時，整份帳單合計對不上就是這個錯誤造成的：合計
    不一致註明原因。使用者原則：沒通過金額稽核一律是重大 ERROR，原因是原
    帳單也一樣，所以不降級。
    formula_unreadable：帳單是 .xls 舊格式 (或讀取例外)，excel_formula_issues()
    讀不到公式、回傳 None，沒辦法確認合計不一致的具體原因 (2026-11-20 使用者
    要求，VN18 SAIGON_TRANSPORT POUCHEN 08 - X 抽樣)。這種情況措辭保守，不
    聲稱知道原因，只說明「為什麼查不出原因」。"""
    has_formula_error = any(i["rule"] == RULE_EXCEL_FORMULA and i["severity"] != INFO for i in issues)
    if not has_formula_error and not formula_unreadable:
        return issues
    suffix = ("（原因：原帳單 Excel 合計列公式有誤，見公式錯誤）" if has_formula_error
              else "（原帳單為 .xls 舊格式，無法讀取公式確認原因）")
    explained = []
    for issue in issues:
        if issue["rule"] in ("TOTAL_NET_MISMATCH", "TOTAL_FINAL_MISMATCH", "TOTAL_VAT_MISMATCH",
                             "TOTAL_GRAND_MISMATCH"):
            issue = dict(issue, message=f"{issue['message']}{suffix}")
        explained.append(issue)
    return explained


# 只看每票勾稽的帳單：合計列公式錯誤只列成 INFO，不扣分 (使用者 2026-10-28：
# CONG THANH 代墊款清單「每票通過就 PASS」，例如 CHI HO 清單 E360 =D360*8% 把 8%
# 套在不課稅的費用上)。有整份合計勾稽的版面 (運費對帳單、POU CHEN 對帳表)，
# 公式錯誤仍是 ERROR (使用者 2026-10-28 確認)。
PER_TICKET_FORMULA_INFO_SUPPLIERS = {"CONG_THANH", "DWIHARTA"}


def _formula_issue_as_info(issues: List[Dict], supplier_key: Optional[str],
                           has_whole_audit: bool) -> List[Dict]:
    if supplier_key not in PER_TICKET_FORMULA_INFO_SUPPLIERS or has_whole_audit:
        return issues
    return [dict(i, severity=INFO, no_penalty=True,
                 message=f"{i['message']}（這家供應商只看每票勾稽，合計列公式錯誤屬原帳單問題）")
            if i["rule"] == RULE_EXCEL_FORMULA else i for i in issues]


def _mark_known_source_issues(issues: List[Dict], supplier_key: Optional[str],
                              row: Dict) -> List[Dict]:
    """符合 KNOWN_SOURCE_ISSUES 的問題改成 INFO，說明後面註記屬原帳單問題
    (另帶 known_source_issue=True，_confidence() 不扣分)。回傳新的 list，
    不改動原本的 dict。"""
    known = KNOWN_SOURCE_ISSUES.get(supplier_key or "", {})
    if not known:
        return issues
    marked = []
    for issue in issues:
        entry = known.get((issue["field"], issue["rule"]))
        if entry:
            note, only_values = entry
            value = str(row.get(issue["field"], "")).strip()
            if only_values is None or (only_values.fullmatch(value) if isinstance(only_values, re.Pattern)
                                       else value in only_values):
                issue = dict(issue, severity=INFO, known_source_issue=True,
                             message=f"{issue['message']}（{note}，屬原帳單問題，非擷取錯誤）")
        marked.append(issue)
    return marked


# 單號欄寫的是文字 (沒有數字) 代表「額外費用項目」的供應商：不報單號格式，
# 改成逐筆標示人工查核 (費用名稱就是那段文字，使用者規定)
EXTRA_CHARGE_ID_SUPPLIERS = {"CONG_THANH"}
RULE_EXTRA_CHARGE = "EXTRA_CHARGE_REVIEW"


def _check_extra_charges(group_rows: List[Dict], audit_passed: bool = False) -> List[Dict]:
    """額外費用項目：金額勾稽沒通過 (或無法勾稽) 時 WARN 請人工查核；
    已通過金額勾稽就只當附註 (使用者規定)。"""
    issues = []
    for idx, row in enumerate(group_rows, start=1):
        texts = [str(row.get(code)) for code in ("order_no", "bl_no")
                 if not _is_blank(row.get(code)) and not re.search(r"\d", str(row.get(code)))]
        if not texts:
            continue
        message = (f"第 {idx} 筆費用「{row.get('description')}」是額外費用項目"
                   f" (單號欄寫的是費用名稱：{texts[0]})")
        if audit_passed:
            # 已通過金額勾稽：只是附註，也不扣信心分數 (使用者規定)
            issues.append(dict(_issue(INFO, "description", RULE_EXTRA_CHARGE,
                                      message + "，已通過金額勾稽", idx - 1), no_penalty=True))
        else:
            issues.append(_issue(WARN, "description", RULE_EXTRA_CHARGE,
                                 message + "，請人工查核", idx - 1))
    return issues


def _has_credit_text(row: Dict) -> bool:
    """這一筆費用名稱是否有 CREDIT 字樣 (折讓)。只看費用名稱，不看公司名稱。"""
    return "CREDIT" in str(row.get("description") or "").upper()


def _check_items(group_rows: List[Dict]) -> List[Dict]:
    issues = []
    has_any_item = False
    for idx, row in enumerate(group_rows, start=1):
        desc, amount_raw, vat_raw = row.get("description"), row.get("amount"), row.get("vat")
        if _is_na(desc) and _is_na(amount_raw):
            continue
        has_any_item = True
        label = f"第 {idx} 筆費用「{desc if not _is_na(desc) else NA}」"
        row = idx - 1
        if desc == UNREADABLE_DESC:
            # 原帳單無法判讀 (解析器放入標記，例如海關文件誤當帳單)：直接判 ERROR，
            # 不再逐欄檢查 (使用者 2026-10-31 確認：BDOIR00051508)
            issues.append(_issue(ERROR, "description", "UNREADABLE", "無法判讀", row))
            continue
        if desc == DUPLICATE_ROLLUP_DESC:
            # 年度彙總重複報表 (VN06 BINH_TAN「List tổng…」，見上方常數說明)：
            # 單純 INFO 說明，不扣分，不再逐欄檢查 (2026-11-23 使用者確認)
            issues.append(dict(_issue(INFO, "description", "DUPLICATE_ROLLUP",
                                      "這是週結檔案的年度彙總重複報表，資料已在每週檔案擷取過，本檔不重複計入"),
                               no_penalty=True))
            continue
        if desc == _HANDAL_UNRECOGNIZED_DESC:
            # HANDAL 掃描檔費用名稱整段 OCR 不出來、但金額讀得到 (見
            # suppliers_indonesia_streamlit._handal_extract_items_core())：
            # 金額已經計入加總，只是名稱不確定，標 WARN 提醒人工核對，
            # 不是 ERROR (不能讓一筆名稱不確定就把整張發票判成「低」)。
            issues.append(_issue(WARN, "description", "UNRECOGNIZED_OCR",
                                 f"{label}的費用名稱 OCR 無法辨識，請核對正確名稱", row))
            continue
        if _is_blank(desc):
            issues.append(_issue(ERROR, "description", "MISSING_REQUIRED",
                                 f"第 {idx} 筆費用 (金額 {amount_raw}) 沒有「{FIELD_LABELS['description']}」",
                                 row))

        amount = _to_number(amount_raw)
        vat = _to_number(vat_raw)
        if amount is None:
            # 稅金列 (PPN/VAT/PPh) 的慣例是金額 N/A、稅額填在 VAT 欄，不算缺漏
            if vat is None:
                issues.append(_issue(ERROR, "amount", "MISSING_REQUIRED",
                                     f"{label}沒有「{FIELD_LABELS['amount']}」", row))
        elif amount != amount:  # NaN
            issues.append(_issue(ERROR, "amount", "AMOUNT_NOT_NUMERIC",
                                 f"{label}的金額不是數字：{amount_raw}", row))
        elif amount == 0:
            # 金額 0 是帳單原文 (例如 MATERAI 印花稅免收、ECOMET "CUSTOM Rp 0.00")：
            # 屬原帳單問題，不扣分 (使用者 2026-10-25 規定，所有供應商適用)
            issues.append(dict(_issue(INFO, "amount", "AMOUNT_ZERO",
                                      f"{label}金額為 0（帳單原文就是 0，屬原帳單問題，非擷取錯誤）", row),
                               known_source_issue=True))
        elif amount < 0 and not _has_credit_text(group_rows[idx - 1]):
            # 帳單有 CREDIT 字樣代表折讓，不計入 (使用者 2026-11-03)
            issues.append(_issue(WARN, "amount", "AMOUNT_NEGATIVE",
                                 f"{label}金額為負數 ({amount_raw})，請確認是否為折讓/扣款", row))

        if vat is not None and vat != vat:
            issues.append(_issue(WARN, "vat", "VAT_NOT_NUMERIC",
                                 f"{label}的稅額不是數字：{vat_raw}", row))
        elif vat is not None and amount and amount == amount and abs(vat) > abs(amount):
            issues.append(_issue(WARN, "vat", "VAT_EXCEEDS_AMOUNT",
                                 f"{label}稅額 ({vat_raw}) 大於金額 ({amount_raw})", row))

    if not has_any_item:
        # Description/AMOUNT 是必填欄位，整張發票沒有任何費用明細就是 ERROR
        issues.append(_issue(ERROR, "description", "NO_ITEMS",
                             "沒有抓到任何費用明細 (Description/AMOUNT 為必填)"))
    return issues


# 這份 row 只對應「整張對帳表 (整週/整批) 的稅額彙總列」，不是單張發票：
# suppliers_vietnam_streamlit.py 的 vat_row/vat_total 沒有 doc_key (抓不到整張
# 對帳表唯一的發票號碼) 時，把這類列的 invoice_no 填成「{工作表名稱} VAT」
# (固定以 " VAT" 結尾)，不對應任何一張原始發票。
# VN12 NGUYEN_HUONG 舊版 (vat_na_fields) 把這類列的 INVOICE NO 改填 "N/A"
# (2026-11-10 答案，跟上面的「{工作表名稱} VAT」慣例不同)，一樣不對應任何一張
# 原始發票，所以也算進來 (2026-11-18)。

def _is_batch_vat_summary_row(row: Dict) -> bool:
    amount = _to_number(row.get("amount"))
    vat = _to_number(row.get("vat"))
    if amount is not None or vat is None:
        return False
    invoice_no = row.get("invoice_no")
    return isinstance(invoice_no, str) and (invoice_no.endswith(" VAT") or invoice_no == "N/A")


def _check_audit(audit: Optional[Dict], supplier_key: Optional[str]) -> List[Dict]:
    """把 audit_invoice_totals() 的結果轉成問題清單。"""
    # audit 字典存在，但四項稽核 (match/vat_match/grand_match/final_match) 全部
    # 是 None：代表這張發票完全沒有東西可以勾稽 (例如 Excel 帳單每張工作表個別
    # 稽核後，這個發票號碼底下沒有自己合計欄的工作表，併進共用池卻找不到任何
    # 總額)，跟 audit 整個是 None 的意義一樣，都算「金額沒有被查核過」
    # (2026-11-16 使用者規定：未勾稽一律列為低，不管其他問題為何)。
    if audit is None or all(audit.get(k) is None for k in
                             ("match", "vat_match", "grand_match", "final_match")):
        entry = SUPPLIER_REGISTRY.get(supplier_key) if supplier_key else None
        has_audit_rule = bool(entry and (
            entry.get("extract_total") or entry.get("extract_grand_total")
            or entry.get("extract_final_total") or entry.get("sheet_totals")))
        if has_audit_rule:
            message = "帳單上找不到總額，無法做金額勾稽"
        else:
            message = "此供應商尚無總額稽核規則，無法做金額勾稽"
        # 每張工作表個別稽核時，點名是哪幾張工作表自己沒有合計欄 (2026-11-16
        # 使用者規定)，不用再逐張手動排查
        sheets = audit.get("unaudited_sheets") if audit else None
        if sheets:
            message += f"（工作表：{'、'.join(sheets)}）"
        return [_issue(INFO, "total", "NO_TOTAL_AUDIT", message)]

    issues = []
    if audit.get("dup_invoice_sheets"):
        # 原帳單自己把同一個發票號碼重複印在好幾張不同工作表 (見
        # extract_utils_streamlit.audit_invoice_totals() 的 "dup_invoice_sheets"
        # 說明)：每張工作表各自的合計都已經各自勾稽過，不是擷取錯誤，標 INFO
        # 提醒日後對帳時知道這不是程式抓錯，不扣信心分
        issues.append(dict(_issue(
            INFO, "total", "DUPLICATE_INVOICE_NO",
            f"帳單本身把同一個發票號碼重複印在另一張工作表（工作表："
            f"{'、'.join(audit['dup_invoice_sheets'])}），不是擷取錯誤"),
            no_penalty=True))
    checks = (
        ("match", "diff", "TOTAL_NET_MISMATCH", "費用加總 (未稅) 與帳單未稅總額不一致"),
        ("vat_match", "vat_diff", "TOTAL_VAT_MISMATCH", "VAT 加總與帳單 VAT 合計不一致"),
        ("grand_match", "grand_diff", "TOTAL_GRAND_MISMATCH", "未稅 + 稅額與帳單含稅總額不一致"),
        ("final_match", "final_diff", "TOTAL_FINAL_MISMATCH",
         "含稅 - 代扣稅與帳單實付金額 (Excel 帳單為表格合計列) 不一致"),
    )
    for match_key, diff_key, rule, message in checks:
        if audit.get(match_key) is False:
            diff = audit.get(diff_key)
            diff_text = f"{diff:,.2f}" if isinstance(diff, (int, float)) else diff
            # 原帳單問題備註 (例如發票重複列出)：仍是 ERROR，只附上原因
            note = f"（{audit['source_note']}）" if audit.get("source_note") else ""
            # 每張工作表個別稽核 (2026-11-16 使用者規定)：附上是哪張工作表的問題，
            # 不用再逐張手動排查 (見 extract_utils_streamlit.audit_invoice_totals()
            # 的 "blame_sheet")
            sheet_note = f"（工作表：{audit['blame_sheet']}）" if audit.get("blame_sheet") else ""
            issues.append(_issue(ERROR, "total", rule, f"{message} (差額 {diff_text}){note}{sheet_note}"))
    return issues


def _confidence(issues: List[Dict]) -> float:
    # 已知原帳單問題不是擷取錯誤，不扣分；no_penalty 的附註也不扣分
    score = 1.0 - sum(_SEVERITY_PENALTY[i["severity"]] for i in issues
                      if not (i.get("known_source_issue") or i.get("no_penalty")))
    return round(max(score, 0.0), 2)


def _level(issues: List[Dict], confidence: float, supplier_key: Optional[str] = None) -> str:
    if any(i["severity"] == ERROR for i in issues):
        return LEVEL_LOW
    # 未勾稽代表金額沒有被查核過，不管其他問題為何都列為「低」
    # (使用者 2026-11-12 規定，所有供應商適用；SUPPLIER_NO_TOTAL_AUDIT_EXEMPT
    # 列出的供應商帳單本身就沒有總額可以勾稽，不算這條)
    if supplier_key not in SUPPLIER_NO_TOTAL_AUDIT_EXEMPT and \
            any(i["rule"] == "NO_TOTAL_AUDIT" for i in issues):
        return LEVEL_LOW
    # 有任何 WARN (含 LLM 擷取的「需人工複查」) 就至少是「中」，才會列入異常清單
    if any(i["severity"] == WARN for i in issues):
        return LEVEL_MEDIUM
    return LEVEL_HIGH if confidence >= 0.9 else LEVEL_MEDIUM


def validate_extraction(
    rows: List[Dict],
    supplier_key: Optional[str],
    audit_results: Optional[List[Dict]] = None,
    extra_issues: Optional[List[Dict]] = None,
    formula_unreadable: bool = False,
) -> List[Dict]:
    """驗證一份 PDF 的擷取結果，回傳每張發票各一筆：
      invoice_no  發票號碼 (抓不到時為 N/A)
      issues      問題清單 (每筆含 severity/field/rule/message，費用明細的
                  問題另帶 row)
      confidence  信心度 0~1
      level       信心等級 高/中/低
      rows        這張發票的 rows (跟傳入的 rows 是同一批物件，供對回 Excel 列)

    rows 可能包含好幾張發票 (multi_page 供應商或 LLM 擷取)，依 invoice_no
    分組各自驗證。extra_issues 會附加到每張發票上 (例如「本次為 LLM 擷取」)。
    formula_unreadable：呼叫端的 excel_formula_issues() 讀不到公式 (.xls 舊
    格式或讀取例外)，見 _explain_by_formula_issue()。

    rows 是空列表時分兩種情況：supplier_key 是 None (完全辨識不出供應商)
    才補一筆全空的假發票讓必填欄位檢查跑出 ERROR；supplier_key 有值但
    rows 是空的，只有 Excel 帳單供應商 (register_supplier(sheet_parse=…)，
    例如 KH02-HMH_USD) 的 sheet_parse() 真的判斷整份帳單沒有費用可轉時
    才會發生 (例如整份都是 OFFICIAL RECEIPT 付款收據，金額已算在其他
    發票裡，使用者規定不轉任何費用列；見 parse_invoice_pdf() 的對應說明)
    ——一般 PDF 供應商的 parse()/multi_page 擷取完全辨識不到任何東西時，
    一律還是會補一筆全 N/A 的列，不可能是空列表。這種情況不跑必填欄位/
    費用明細檢查 (不然會把『正確答案是沒有費用』誤判成必填欄位缺漏的
    ERROR，硬是打成「低」，2026-12-29 使用者回報 KH02 全是 OFFICIAL
    RECEIPT 的檔案被誤判成低信心)，改標一筆 INFO 說明，方便日後抽查時
    一眼看出『這份本來就沒有費用可擷取』，不是擷取錯誤。"""
    is_no_items_known = bool(supplier_key) and not rows
    if not rows:
        groups = {"": [{}]}
    else:
        groups = _group_rows_by_invoice(rows, supplier_key)
    audit_by_invoice = {}
    for ar in audit_results or []:
        # 優先用 audit_invoice_totals() 回傳的 "_group_key" (已經是重開號後的
        # 真正分組 key，見該處說明)；沒有的稽核路徑 (例如 Excel sheet_totals)
        # 才退回用 invoice_no+order_no 重算 (VN09 MOL 的草稿發票要多帶 Order
        # No.，見 _build_result() 多回傳的 "order_no" 欄位)。
        group_key = ar.get("_group_key")
        if group_key and group_key in groups:
            audit_by_invoice[group_key] = ar
            continue
        key = normalize_value(ar.get("invoice_no"))
        if supplier_key == "CH03":
            # 跟 _group_rows_by_invoice() 的強制分組 key 保持一致 (見該處說明)
            key = "__CH03_ALL__"
        elif supplier_key == "MOL" and _mol_is_draft_series(key):
            order = normalize_value(ar.get("order_no"))
            if order not in ("N/A", "", None):
                key = f"{key}#{order}"
        target = key
        if target in audit_by_invoice:
            # VN09 MOL 重開號分組 (同一個 Order No. 其實是兩張各自獨立的草稿
            # 發票，見 _group_rows_by_invoice())：稽核結果本身不知道 "-2"、"-3"
            # 字尾，兩張各自的稽核結果 key 會一樣，直接覆蓋會讓其中一張變成
            # NO_TOTAL_AUDIT——改成找 groups 裡「同一個 key 加上 -2/-3...」還
            # 沒配過稽核結果的那一組 (使用者 2026-11-18 VN09 回報)。
            n = 2
            while f"{key}-{n}" in groups:
                alt = f"{key}-{n}"
                if alt not in audit_by_invoice:
                    target = alt
                    break
                n += 1
        audit_by_invoice[target] = ar
    # 整份帳單合計的勾稽 (invoice_no 為 None)
    has_whole_audit = any(ar.get("invoice_no") is None for ar in audit_results or [])

    base_issues = list(extra_issues or [])
    if not supplier_key:
        base_issues.append(_issue(ERROR, "supplier_key", "UNKNOWN_SUPPLIER",
                                  "無法辨識供應商，沒有對應的擷取規則"))

    results = []
    for inv_key, group_rows in groups.items():
        # 同一份對帳表好幾張工作表 (例如 VN06 BINH_TAN 的 IMP/EXP) 各自有一列
        # 孤兒稅額彙總列時，都用同一個 invoice_no="N/A" 分組，這裡會合成一組
        # 兩列以上——不能只看 len(group_rows)==1，要整組都是彙總列才算
        # (2026-11-23 使用者樣本 "POU HUNG 09-26…" IMP+EXP 各一列孤兒 VAT)
        is_vat_summary = (inv_key not in audit_by_invoice
                          and all(_is_batch_vat_summary_row(r) for r in group_rows))
        # 年度彙總重複報表 (見 DUPLICATE_ROLLUP_DESC 說明)：整組都是這個標記列，
        # 也不是一張發票，一樣要跳過表頭必填欄位檢查
        is_rollup = all(r.get("description") == DUPLICATE_ROLLUP_DESC for r in group_rows)
        # CH17 宜春市天祥報關：「產地證」工作表每列各自的發票號碼都不是這張
        # 帳單本身的發票號碼 (見 suppliers_china_streamlit._ch17_sheet2_items())，
        # 這裡會各自分成一組，帳單上也沒有對應這一筆的總額可以勾稽，不算
        # NO_TOTAL_AUDIT，不該拖累整份帳單的信心等級 (2027-01-02 使用者回報
        # CH17 重轉後仍全部「低」)。
        is_origin_cert = all(r.get("description") == "產地證" for r in group_rows)
        issues = list(base_issues)
        if not (is_vat_summary or is_rollup or is_no_items_known or is_origin_cert):
            # 整張對帳表的稅額彙總列本身不是一張發票 (見下)，不該因為
            # INVOICE NO/INVOICE DATE 這類必填欄位本來就是 N/A (已確認答案，
            # 見 suppliers_vietnam_streamlit.py 的 vat_no_date) 被判 ERROR 打成
            # 「低」(2026-11-23 使用者樣本 "PFP 20260223-20260228"/"POU HUNG
            # 09-26…" Miscellaneous Fee：孤兒 VAT 列把整份帳單拖累成低信心)
            issues.extend(_check_header(group_rows[0], supplier_key))
        if not is_no_items_known:
            issues.extend(_check_items(group_rows))
        audit_issues = _check_audit(audit_by_invoice.get(inv_key), supplier_key)
        if is_vat_summary:
            # 整張對帳表 (整週/整批) 的稅額彙總列 (越南 Excel 帳單常見，見
            # suppliers_vietnam_streamlit.py 的 vat_row/vat_total)：本身不是一張
            # 發票，帳單上沒有另一個「這一筆的總額」可以勾稽，不算 NO_TOTAL_AUDIT，
            # 不該拖累整份帳單的信心等級 (2026-11-16 使用者規定)
            audit_issues = [dict(_issue(INFO, "total", "BATCH_VAT_SUMMARY",
                                        "這是對帳表整批 (整週) 的稅額彙總列，不是單張發票，沒有對應總額可勾稽"),
                                 no_penalty=True)]
        elif is_rollup:
            # 年度彙總重複報表：原帳單上沒有自己的總額可以勾稽 (資料本身就是
            # 重複的)，不算 NO_TOTAL_AUDIT，不該拖累整份帳單的信心等級
            audit_issues = [dict(_issue(INFO, "total", "DUPLICATE_ROLLUP",
                                        "這是週結檔案的年度彙總重複報表，沒有自己的總額可以勾稽"),
                                 no_penalty=True)]
        elif is_no_items_known:
            # Excel 帳單供應商判斷整份帳單沒有費用可轉 (例如全部是 OFFICIAL
            # RECEIPT 付款收據，金額已算在其他發票裡)：這是正確答案，不是
            # 擷取錯誤，標 INFO 方便日後抽查辨認，不扣信心分
            audit_issues = [dict(_issue(INFO, "extraction", "NO_ITEMS_BY_DESIGN",
                                        "整份帳單沒有可擷取的費用列 (例如全部是已知不轉類型，如 OFFICIAL RECEIPT 付款收據)，不是擷取錯誤"),
                                 no_penalty=True)]
        elif is_origin_cert:
            audit_issues = [dict(_issue(INFO, "total", "ORIGIN_CERT_NO_AUDIT",
                                        "這是產地證清單，每筆各自的號碼不是帳單發票號碼，沒有對應總額可勾稽"),
                                 no_penalty=True)]
        if supplier_key in EXTRA_CHARGE_ID_SUPPLIERS:
            issues.extend(_check_extra_charges(group_rows, audit_passed=(
                inv_key in audit_by_invoice and not audit_issues)))
        issues.extend(audit_issues)
        exempt = SUPPLIER_EXEMPTIONS.get(supplier_key or "", set())
        issues = [i for i in issues if (i["field"], i["rule"]) not in exempt]
        issues = _explain_by_formula_issue(issues, formula_unreadable)
        issues = _formula_issue_as_info(issues, supplier_key, has_whole_audit)
        issues = _mark_known_source_issues(issues, supplier_key, group_rows[0])
        confidence = _confidence(issues)
        results.append({
            "invoice_no": group_rows[0].get("invoice_no", NA),
            "issues": issues,
            "confidence": confidence,
            "level": _level(issues, confidence, supplier_key),
            "rows": group_rows if rows else [],
        })
    return results


def worst_level(validations: List[Dict]) -> str:
    """一份 PDF 裡所有發票中最差的信心等級。"""
    levels = {v["level"] for v in validations}
    for level in (LEVEL_LOW, LEVEL_MEDIUM):
        if level in levels:
            return level
    return LEVEL_HIGH


def error_count(validations: List[Dict]) -> int:
    return sum(1 for v in validations for i in v["issues"] if i["severity"] == ERROR)


def log_issues(file_name: str, supplier_lbl: str, source: str, validations: List[Dict]) -> None:
    """把 ERROR/WARN 等級的異常欄位逐筆寫進 log 檔 (INFO 只是附註，不寫)。"""
    logger = get_logger()
    for v in validations:
        for i in v["issues"]:
            if i["severity"] == INFO:
                continue
            log = logger.error if i["severity"] == ERROR else logger.warning
            log("%s | %s | invoice=%s | 信心=%s | 來源=%s | 欄位=%s | %s | %s",
                file_name, supplier_lbl, v["invoice_no"], v["level"], source,
                FIELD_LABELS.get(i["field"], i["field"]), i["rule"], i["message"])


# ---------------------------------------------------------------------------
# 異常清單 (Exceptions) 輸出
# ---------------------------------------------------------------------------

EXCEPTION_COLUMNS = [
    "來源檔案", "供應商", "Invoice No", "信心等級", "信心度", "擷取來源",
    "嚴重度", "欄位", "檢查項目", "說明",
]


def build_exception_rows(file_name: str, supplier_lbl: str, source: str,
                         validations: List[Dict]) -> List[Dict]:
    """把信心等級不是「高」的發票攤平成異常清單 (每個問題一列)。
    INFO 等級的問題只是附註，不單獨成列，除非這張發票沒有其他問題。
    """
    rows = []
    for v in validations:
        if v["level"] == LEVEL_HIGH:
            continue
        issues = [i for i in v["issues"] if i["severity"] != INFO] or v["issues"]
        for i in issues:
            rows.append({
                "來源檔案": file_name,
                "供應商": supplier_lbl,
                "Invoice No": v["invoice_no"],
                "信心等級": v["level"],
                "信心度": f"{v['confidence'] * 100:.0f}%",
                "擷取來源": source,
                "嚴重度": i["severity"],
                "欄位": FIELD_LABELS.get(i["field"], i["field"]),
                "檢查項目": i["rule"],
                "說明": i["message"],
            })
    return rows


def add_exceptions_sheet(excel_bytes: bytes, exception_rows: List[Dict]) -> bytes:
    """在既有的轉檔結果 Excel 後面加一個「Exceptions」分頁，第一個分頁
    (工作表) 完全不動。沒有異常時也會加上分頁並註明「無異常」。
    """
    wb = load_workbook(io.BytesIO(excel_bytes))
    _write_exceptions_sheet(wb.create_sheet("Exceptions"), exception_rows)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_exceptions_excel(exception_rows: List[Dict]) -> bytes:
    """單獨輸出異常清單 Excel (只有 Exceptions 一個分頁)。"""
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "Exceptions"
    _write_exceptions_sheet(ws, exception_rows)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _write_exceptions_sheet(ws, exception_rows: List[Dict]) -> None:
    bold = Font(bold=True)
    header_fill = PatternFill("solid", fgColor="DDEBF7")
    fills = {
        ERROR: PatternFill("solid", fgColor="FFC7CE"),
        WARN: PatternFill("solid", fgColor="FFEB9C"),
        INFO: PatternFill("solid", fgColor="E7E6E6"),
    }

    ws.append(EXCEPTION_COLUMNS)
    for cell in ws[1]:
        cell.font = bold
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    if not exception_rows:
        ws.append(["(無異常：所有發票信心等級皆為「高」)"])
    for r in exception_rows:
        ws.append([r.get(c, NA) for c in EXCEPTION_COLUMNS])
        ws.cell(row=ws.max_row, column=EXCEPTION_COLUMNS.index("嚴重度") + 1).fill = \
            fills.get(r.get("嚴重度"), fills[INFO])

    for col_letter, width in zip("ABCDEFGHIJ", (24, 24, 16, 9, 8, 16, 8, 12, 22, 60)):
        ws.column_dimensions[col_letter].width = width
    ws.freeze_panes = "A2"
