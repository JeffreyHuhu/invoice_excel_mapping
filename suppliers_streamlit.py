# -*- coding: utf-8 -*-
"""
suppliers_streamlit.py
=======================
供應商規則的統一入口。實際的 detect_xxx()/parse_xxx() 依國家拆在：
  - suppliers_indonesia_streamlit.py：印尼供應商 (ID01~)
  - suppliers_vietnam_streamlit.py：越南供應商 (VN01~VN22)
  - suppliers_cambodia_streamlit.py：柬埔寨供應商 (KH01~)
  - suppliers_china_streamlit.py：中國供應商 (CH01~)
  - suppliers_myanmar_streamlit.py：緬甸供應商 (MM01~)
  - suppliers_bangladesh_streamlit.py：孟加拉供應商 (BD01~)
  - suppliers_common_streamlit.py：跨國共用小工具

日後新增國家時：
  1. 建一支新檔案 suppliers_<country>_streamlit.py (仿照印尼/越南的寫法，
     最後一樣用 register_supplier() 註冊)。
  2. 在這支檔案最上面加一行
       import suppliers_<country>_streamlit  # noqa: F401
  3. 同步到本機時，release_local.py 的 CORE/RENAMES 要各加一筆
     (仿照 suppliers_indonesia_streamlit.py 那一筆的寫法)。

其他程式 (app.py / verify_app.py / run_regression.py / fallback_streamlit.py)
只需要 `import suppliers_streamlit`，不用知道底下怎麼拆檔案。
"""

from extract_utils_streamlit import SUPPLIER_REGISTRY, set_supplier_number

import suppliers_indonesia_streamlit  # noqa: F401  (觸發印尼供應商 register_supplier())
import suppliers_vietnam_streamlit  # noqa: F401  (觸發越南供應商 register_supplier())
import suppliers_cambodia_streamlit  # noqa: F401  (觸發柬埔寨供應商 register_supplier())
import suppliers_china_streamlit  # noqa: F401  (觸發中國供應商 register_supplier())
import suppliers_myanmar_streamlit  # noqa: F401  (觸發緬甸供應商 register_supplier())
import suppliers_bangladesh_streamlit  # noqa: F401  (觸發孟加拉供應商 register_supplier())

# ===========================================================================
# 供應商編號 (依進度管控的 Top 供應商清單)
# ===========================================================================
# 印尼：Desktop\印尼進度管控 的「Indonesia Supplier Top 15, 2025-2026.xlsx」
# 與「印尼進度管控表」占比工作表 (2025-2026 請款金額排名 + 廠商代號)。
#   ID01~ID15 = 印尼 TOP15；TOP15 以外沿用同一份排名 (例如 FEMARIA 第 18 名
#   = ID18)。ID08 ORIENTAL POWER LOGISTICS 的 key 是 OPL (2026-10 建立)。
#   OPL 的美金帳單另立 key OPL_USD = ID17 (2026-11-14 建立，廠商代號跟 OPL 相同)。
# 越南：Desktop\越南進度管控 的「Vietnam Supplier Top 20.xlsx」(01~20，資料夾
#   名稱「編號-廠商代號 公司名」)，建好規則後一樣在這裡登記 VN01~VN20。
# 編號只是對照資料 (顯示在網頁清單、轉檔畫面與轉檔總表)，不影響辨識順序。

SUPPLIER_NUMBERS = {
    # 供應商 key: (編號, 廠商代號, 進度管控表上的公司名稱)
    "YJE_TATA": ("ID01", "100019748", "PT. TATA HARMONI SARANATAMA"),
    "MAERSK": ("ID02", "100019226", "PT. MAERSK LOGISTICS INDONESIA"),
    "HANDAL": ("ID03", "100019606", "PT.HANDAL MANDIRI TRANSINDO"),
    "DHL": ("ID04", "100019563", "PT. BIROTIKA SEMESTA"),
    "KUEHNE_NAGEL": ("ID05", "100019143", "PT. KUEHNE NAGEL INDONESIA"),
    "DSV": ("ID06", "100023151", "PT. DSV TRANSPORT INDONESIA"),
    "INDOPROSTIME_TRANSPORT": ("ID07", "100019300", "PT. INDOPROSTIME TRANSPORT"),
    # OPL 在印尼的代理 (開立印尼盾帳單)，公司名稱使用者 2026-12-17 確認
    "OPL": ("ID08", "100004377", "PT. NCL INTER LOGISTIK INDONESIA"),
    # 美金帳單，同一家公司，廠商代號跟 OPL 相同；2026-12-17 印尼區TOP20.xlsx 更新排名，
    # 第 17 名改列給 FEDEX EXPRESS INTERNATIONAL，OPL_USD 本身不在官方排名內，
    # 編號改成 ID08-USD (原 ID17，2026-11-14 建立) 避免跟官方排名編號衝突
    "OPL_USD": ("ID08-USD", "100004377", "ORIENTAL POWER LOGISTICS CO., LTD."),
    "DWIHARTA": ("ID09", "100019242", "PT. DWIHARTA LOGISTINDO"),
    "TRANS_DAYA_PRIMA": ("ID10", "100019488", "PT. TRANS DAYA PRIMA"),
    "GALUH": ("ID11", "100019600", "PT.GALUH INTI BAHARI"),
    "ECOMET": ("ID12", "100019489", "PT. TRANS ECOMET GLOBAL"),
    "PUTRA_SEJAHTERA_SENTOSA": ("ID13", "100030053", "PT. PUTRA SEJAHTERA SENTOSA"),
    "APL": ("ID14", "100019535", "PT. APL LOGISTICS"),
    "PANCARAN": ("ID15", "100019386", "PT. PANCARAN SRIKANDI LOGISTIK"),
    "INDOPROSTIME_EXPRESS": ("ID16", "100030991", "PT INDO PROSTIME EXPRESS"),
    # 2026-12-17 印尼區TOP20.xlsx 更新排名：FEMARIA 第 20 名 (原誤植 ID18，
    # 第 18 名其實是 DHL GLOBAL FORWARDING INDONESIA，併在 DHL 這個 key 裡面)
    "FEMARIA": ("ID20", "100019597", "PT. FEMARIA BUANA CARGO"),
    # 印尼區TOP20.xlsx 第 17 名，2026-12-17 新增，廠商代號待補 (目前沒有可靠來源，不要編造)
    "FEDEX": ("ID17", "", "PT. FEDEX EXPRESS INTERNATIONAL"),
    # 印尼區TOP20.xlsx 第 19 名，2026-12-17 新增，廠商代號待補 (目前沒有可靠來源，不要編造)
    "SINAR_JAYA": ("ID19", "", "PT. SINAR JAYA MAKMUR ABADI"),
    "EXPRESS_MAXIMUM": ("ID21", "100019046", "PT EXPRESS MAXIMUM"),
    "PAN_EKSPRES": ("ID28", "100030970", "PT PAN EKSPRES INTERNATIONAL"),
    "HYPER_MEGA": ("ID31", "100019295", "PT. HYPER MEGA SHIPPING"),
    "EVERGREEN_LOGISTICS": ("ID38", "100019246", "PT. EVERGREEN LOGISTICS INDONESIA"),
    "RONG_A_CHAU": ("VN03", "100008978", "CÔNG TY TNHH GIAO NHẬN THƯƠNG MẠI RỒNG Á CHÂU"),
    "CONG_THANH": ("VN05", "100008048", "CTY TNHHDV GN VT VA TM CONG THANH"),
    "TRANS_WAGON": ("VN01", "100009281", "CÔNG TY TNHH LIÊN VẬN QUỐC TẾ"),
    "DHL_EXPRESS_VN": ("VN04", "100008681", "CÔNG TY TNHH CHUYỂN PHÁT NHANH DHL-VNPT"),
    "MAERSK_VN": ("VN07", "100008773", "CÔNG TY TNHH MAERSK LOGISTICS & SERVICES VIỆT NAM"),
    "KN_VN": ("VN10", "100009241", "CÔNG TY TNHH KUEHNE+NAGEL"),
    "APL_VN": ("VN11", "100008592", "CÔNG TY TNHH APL LOGISTICS VIỆT NAM"),
    "VINH_HUNG_LONG": ("VN02", "100008024", "CÔNG TY TNHH VĨNH HƯNG LONG"),
    "BINH_TAN": ("VN06", "100012345", "HỢP TÁC XÃ VẬN TẢI DỊCH VỤ DU LỊCH BÌNH TÂN"),
    "NGUYEN_HUONG": ("VN12", "100009955", "CÔNG TY TNHH NGUYÊN HƯỞNG"),
    "ORIENTAL_MULTIMODAL": ("VN14", "100024393", "Công Ty TNHH Logistics Vận Tải Đa Phương Thức"),
    # 美金 DEBIT NOTE，獨立供應商 (同一家公司，廠商代號相同)：原本暫稱 VN14_USD，
    # 使用者 2026-11-18 指定正式編號為第 21 家越南供應商 VN21
    "ORIENTAL_USD": ("VN21", "100024393", "Công Ty TNHH Logistics Vận Tải Đa Phương Thức"),
    "SONG_TRIEU": ("VN16", "100010180", "CÔNG TY TNHH SONG TRIỀU"),
    "TIMES_CARGO": ("VN17", "100008880", "CÔNG TY TNHH DỊCH VỤ GIAO NHẬN HÀNG HÓA"),
    # 到貨通知 (Arrival Notice) 版面的美金帳單，獨立供應商 (同一家公司，廠商代號相同)，
    # 使用者 2026-11-21 指定正式編號為第 22 家越南供應商 VN22
    "TIMES_CARGO_USD": ("VN22", "100008880", "CÔNG TY TNHH DỊCH VỤ GIAO NHẬN HÀNG HÓA"),
    "SAIGON_TRANSPORT": ("VN18", "100007723", "CÔNG TY TNHH DỊCH VỤ VẬN CHUYỂN SÀI GÒN"),
    "IMX": ("VN19", "100025119", "CÔNG TY TNHH DỊCH VỤ CHUYỂN PHÁT NHANH IMX"),
    # 越南廠商代號：越南進度管控\By Vietnam supplier (Top 20) 的資料夾名稱
    "DSV_VN": ("VN08", "100007866", "CÔNG TY TNHH DSV AIR & SEA"),
    "MOL": ("VN09", "100009335", "CÔNG TY TNHH MOL LOGISTICS VIỆT NAM"),
    "DHL_VN": ("VN13", "100007618", "CTY CP GIAO NHẬN TOÀN CẦU DHL (VIỆTNAM)"),
    "EXPEDITORS": ("VN15", "100008945", "CÔNG TY TNHH EXPEDITORS VIỆT NAM"),
    "YUSEN": ("VN20", "100007349", "CHI NHÁNH CÔNG TY TNHH YUSEN LOGISTICS (VIỆTNAM) TẠI THÀNH PHỐ HỒ CHÍ MINH"),
    # 柬埔寨/中國/緬甸廠商代號來源：Desktop\辨識專案\
    # 「261216彙總各區物流費用 1.xlsx」各區分頁 (使用者 2026-12-24 提供)。
    # 柬埔寨排名第 1 家 (柬分頁序號 1)。KH01_OPL_USD 原本拆成 KH01/
    # REIMBURSEMENT 兩個供應商代號，2026-12-25 合併成一個 (兩種抬頭同一家公司)。
    "KH01_OPL_USD": ("KH01", "100020527", "ORIENTAL LOGISTICS & DISTRIBUTION (CAMBODIA) CO., LTD"),
    # 柬埔寨 1-9 月未稅合計排名第 4 家：DHL Express Cambodia ltd. (廠商代號
    # 100020228)。每月帳單是一整批發票裝訂成一份 PDF，一頁一張，混著代墊款單
    # (KHR) 跟 TAX INVOICE (USD) 兩種版面；2026-12-29 查出兩種版面會混在同一
    # 份檔案裡，不能分成兩個供應商代號 (會漏掉混在另一種版面裡的發票)，改成
    # 逐頁判斷、同一個代號 "KH04" (suppliers_cambodia_streamlit.py)。
    "KH04": ("KH04", "100020228", "DHL Express (Cambodia) Ltd."),
    # 柬埔寨 1-9 月未稅合計排名第 6 家：DOLPHIN INTERNATIONAL TRANSPORTATION
    # CO.,LTD (廠商代號 100032453)，只有美金帳單 (使用者 2026-12-25 指定代號加 _USD)。
    "KH05_USD": ("KH05", "100032453", "DOLPHIN INTERNATIONAL TRANSPORTATION CO.,LTD"),
    # 不在柬埔寨 TOP 名單，先編號 KH100 (使用者 2026-12-25 指定)；只有美金帳單。
    # 跟 KH04 DHL Express (Cambodia) 是不同公司，廠商代號待補 (目前沒有可靠
    # 來源，不要編造)。
    "KH100_USD": ("KH100", "", "DHL Logistics (Cambodia) Ltd"),
    # 中國 (中國分頁序號依該分頁「序號」欄)
    # 2026-12-27 使用者指定代號改掉 (原 CH01/CH02/CH03 跟新的中國 TOP 供應商
    # 編號重複，新的 CH01=均輝、CH02=萬碩、CH03=榮慶)：
    # CH01 OPL USD -> CH100-OPL_USD、CH02 Ningbo Sailing -> CH101-寧波揚帆_RMB、
    # CH03 超捷 -> CH28-超捷_CNY。辨識規則與欄位對應不變，只換代號。
    "CH100": ("CH100", "100026993", "SALEM LOGISTICS CO LTD"),
    "CH101": ("CH101", "100032588", "寧波市揚帆物流有限公司深圳分公司"),
    "CH28": ("CH28", "100031222", "東方超捷國際貨運代理（深圳）有限公司上海分公司"),
    # 緬甸供應商編號跟「261216彙總各區物流費用」緬分頁的序號一致
    # (使用者 2026-12-23 指定，不是依建立順序編號，所以號碼不連續)。
    # 工作表序號 2：曜捷運通 (OPL) 的緬甸 Dest 美金 OUTBOUND INVOICE，同一家公司
    # 廠商代號跟 OPL/OPL_USD 相同 (2026-12-10 建立)
    "MM02": ("MM02", "100004377", "OPL曜捷(緬甸)"),
    # 工作表序號 8：DSV Air & Sea (Myanmar) Limited，依幣別分 MM08_USD／
    # MM08_MMK (2026-12-18 建立)
    "MM08_USD": ("MM08", "100026210", "DSV Air & Sea (Myanmar) Limited"),
    "MM08_MMK": ("MM08", "100026210", "DSV Air & Sea (Myanmar) Limited"),
    # 工作表序號 3：Maersk Logistics & Services Myanmar Ltd 的
    # "INVOICE / TAX INVOICE" (2026-12-18 建立)；MM03_MMK 是同一家供應商的
    # 緬甸國內卡車運輸費版面 (2026-12-25 新增，依幣別分代號，比照 MM08)
    "MM03": ("MM03", "100020223", "Maersk Logistics & Services Myanmar Ltd"),
    "MM03_MMK": ("MM03", "100020223", "Maersk Logistics & Services Myanmar Ltd"),
    # 工作表序號 6：Kuehne + Nagel Limited Myanmar 的 "SALES INVOICE"
    # (2026-12-18 建立)
    "MM06": ("MM06", "100020410", "Kuehne + Nagel Limited Myanmar"),
    # 工作表序號 9：EVERGREEN LOGISTICS CORP. (長榮物流) 的 Excel .xls
    # INVOICE (2026-12-24 建立)
    "MM09": ("MM09", "100031454", "EVERGREEN LOGISTICS CORP."),
    # 工作表序號 10：Hutchison Logistics Myanmar Company Ltd. 的
    # INVOICE/DEBIT NOTE 掃描檔 (2026-12-24 建立)
    "MM10": ("MM10", "100023993", "Hutchison Logistics Myanmar Company Ltd."),
    # 工作表序號 11 (資料夾名稱「WAGON」)：TRANS WAGON INTENATIONAL(HK)
    # CO.,LTD 的 "FREIGHT INVOICE" Excel 帳單 (2026-12-29 建立)。廠商代號
    # 待補 (目前沒有可靠來源，不要編造)。
    "MM11": ("MM11", "", "TRANS WAGON INTENATIONAL(HK) CO.,LTD"),
    # 孟加拉 (代號依 1224 資料夾名稱「BDxx-廠商代號-公司名」，使用者 2026-12-26 指定)
    "BD01_RAZIA": ("BD01", "100021062", "Razia Trade International (Pvt) Ltd."),
    "BD04_LEOPARD_USD": ("BD04", "100029682", "Leopard Shipping & Logistics Limited"),
    "BD05_OPL_USD": ("BD05", "100029227", "Oriental Power Logistics Co., Ltd."),
    "BD07_JANE_TRADING": ("BD07", "100020986", "Jane Trading Corporation Ltd."),
    "BD10_AR_EXPRESS": ("BD10", "100032197", "M/S A.R.EXPRESS"),
    # 帳單印的公司名稱是 TRANS WAGON INTERNATIONAL CO.,LTD (見
    # suppliers_bangladesh_streamlit.py 的 _BD11_SUPPLIER，照抄不要改)，
    # 但使用者 2026-12-30 確認這家在彙總表「孟」分頁序號 11 登記的廠商代號
    # 是華泓國際運輸股份有限公司 (WAGON GROUP 旗下公司)。
    "BD11_WAGON_USD": ("BD11", "100005739", "華泓國際運輸股份有限公司"),
}

for _key, (_number, _vendor_code, _name) in SUPPLIER_NUMBERS.items():
    set_supplier_number(_key, _number, _vendor_code, _name)

# 越南 TOP20 的英文公司名稱 (使用者附件 "Vietnam company English name.xlsx"，2026-11-04)。
# 輸出 Excel 的「供應商」欄改用英文名稱 (見 extract_utils_streamlit.supplier_label())。
VN_ENGLISH_NAMES = {
    "TRANS_WAGON": "TRANS WAGON INTERNATIONAL CO., LTD",
    "VINH_HUNG_LONG": "VINH HUNG LONG CO., LTD",
    "RONG_A_CHAU": "Asia Dragon Forwarding Trading Company Limited",
    "DHL_EXPRESS_VN": "DHL - VNPT EXPRESS LTD.",
    "CONG_THANH": "CONG THANH COMPANY LTD.",
    "BINH_TAN": "HOP TAC XA VAN TAI DICH VU DU LICH BINH TAN",
    "MAERSK_VN": "MAERSK LOGISTICS & SERVICES VIETNAM COMPANY LIMITED",
    "DSV_VN": "DSV AIR & SEA COMPANY LIMITED",
    "MOL": "MOL LOGISTICS TRANSPORTATION VIETNAM INC",
    "KN_VN": "Kuehne + Nagel Co., Ltd",
    "APL_VN": "APL Logistics Vietnam Co., Ltd",
    "NGUYEN_HUONG": "NGUYEN HUONG COMPANY LTD.",
    "DHL_VN": "DHL GLOBAL FORWARDING (VIETNAM) CORPORATION",
    "ORIENTAL_MULTIMODAL": "ORIENTAL LOGISTICS MULTIMODAL TRANSPORT COMPANY LIMITED.",
    "ORIENTAL_USD": "ORIENTAL LOGISTICS MULTIMODAL TRANSPORT COMPANY LIMITED.",
    "EXPEDITORS": "EXPEDITORS VIETNAM COMPANY LIMITED",
    "SONG_TRIEU": "SONG TRIEU COMPANY LIMITED",
    "TIMES_CARGO": "Times Cargo Logistic Co., Ltd - TCL",
    "TIMES_CARGO_USD": "Times Cargo Logistic Co., Ltd - TCL",
    "SAIGON_TRANSPORT": "SAI GON AIR & OCEAN FREIGHT SCE.CO.LTD",
    "IMX": "IMX EXPRESS SERVICE COMPANY LIMITED",
    "YUSEN": "YUSEN LOGISTICS (VIETNAM) CO., LTD - HO CHI MINH BRANCH",
}
for _key, _english in VN_ENGLISH_NAMES.items():
    SUPPLIER_REGISTRY[_key]["english_name"] = _english
