from flask import Flask, request, render_template_string, jsonify
import openpyxl
import time
import uuid
import math
import re
import gc
import threading
import os
import tempfile

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024  # 允許上傳最大 100 MB 檔案

# 資料庫 (全域變數)
history_db = {}
tasks_db = {}  # 記錄背景運算進度的新資料庫

# ================= 【系統檢核設定區】 =================
# 需求 1：關閉前版預設的猜測式字體／底線檢查（如需重啟可改為 True）
ENABLE_STYLE_CHECK = False

# 需求 1：視覺化網格僅顯示 B~C 欄與 J~S 欄
DISPLAY_COLS = [2, 3, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19]

# 需求 3：自動跳過之工作表名稱關鍵字與完全比對名稱
SKIP_SHEET_KEYWORDS = ["照片", "附表", "範本", "持分金額", "持份金額", "地籍資料", "值"]
SKIP_SHEET_EXACT_NAMES = {"B"}

# 需求 4：各欄標準欄寬（Excel 畫面顯示值）
PRESET_COL_WIDTHS = {
    "B": 19.0,
    "C": 26.0,
    "J": 11.5,
    "K": 15.0,
    "L": 6.25,
    "M": 11.0,
    "N": 11.25,
    "O": 6.88,
    "P": 5.0,
    "Q": 6.38,
    "R": 13.0,
    "S": 13.5,
}
COL_WIDTH_XML_OFFSET = 0.63   # Excel 底層 XML 留白偏移量 (約 5px / 8px = 0.625)
COL_WIDTH_TOLERANCE = 0.25    # 欄寬容許誤差，避免不同 DPI 或進位誤報

# 需求 5：R10 之後備註完整性檢核規則 (不含第 9 項，第 9 項採防重疊獨立判讀)
REMARK_RULES_EXACT = [
    (["超植"], "超植部分，未予補償"),
    (["喬木"], "喬木類比照菩提樹"),
    (["木本"], "木本類比照甘桔及各種甜橙類"),
    (["草本"], "草本類比照木瓜"),
    (["蔓性類"], "蔓性類比照葡萄"),
    (["灌木"], "灌木類比照木槿"),
    (["椰子類"], "椰子類比照一般觀賞椰子"),
    (["蔓性植物"], "蔓性植物比照黃金葛"),
    (["邊緣", "界址"], "位工程用地邊緣界址線上，不計入面積計算"),
    (["可種植"], "實際可種植面積"),
]
# ======================================================

def custom_round(value, ndigits=0):
    multiplier = 10 ** ndigits
    rounded_val = math.floor(value * multiplier + 0.5) / multiplier
    if ndigits == 0:
        return int(rounded_val)
    return rounded_val

def get_cell_value_safe(ws, row, col, merged_ranges):
    """安全讀取儲存格內容（若位於合併儲存格內，自動抓取左上角主格的值）"""
    for mr in merged_ranges:
        min_col, min_row, max_mr_col, mr_max_row = mr.bounds
        if min_row <= row <= mr_max_row and min_col <= col <= max_mr_col:
            return ws.cell(row=min_row, column=min_col).value
    return ws.cell(row=row, column=col).value

def resolve_merged_anchor(row, col, merged_ranges):
    """若 (row, col) 位於合併儲存格內，回傳左上角主格座標"""
    for mr in merged_ranges:
        min_col, min_row, max_mr_col, mr_max_row = mr.bounds
        if min_row <= row <= mr_max_row and min_col <= col <= max_mr_col:
            return min_row, min_col
    return row, col

def is_vertical_merge_continuation(row, col, merged_ranges):
    """判斷 (row, col) 是否為直向合併儲存格的非首列（避免重複判讀同一合計列）"""
    for mr in merged_ranges:
        min_col, min_row, max_mr_col, mr_max_row = mr.bounds
        if min_row <= row <= mr_max_row and min_col <= col <= max_mr_col:
            return row > min_row
    return False

def has_valid_max_area_remark(text, s7_dec, max_area_dec):
    """
    檢核 R 欄是否包含「正常種植,最大種植面積」(全半形逗號皆可，可換行)
    及其後方之「S7*1.2=結果㎡」計算文字（結果以四捨五入至小數點第二位比對）。
    """
    if not text:
        return False
    pattern = re.compile(
        r'正常種植[,，]\s*最大種植面積[\s:：]*'
        r'([0-9,]+(?:\.[0-9]+)?)\s*[*×]\s*([0-9]+(?:\.[0-9]+)?)\s*=\s*([0-9,]+(?:\.[0-9]+)?)\s*㎡'
    )
    for m in pattern.finditer(text):
        left_dec = to_decimal(m.group(1))
        mul_dec = to_decimal(m.group(2))
        res_dec = to_decimal(m.group(3))
        if left_dec is None or mul_dec is None or res_dec is None:
            continue
        if (
            abs(left_dec - s7_dec) <= Decimal('0.0001')
            and mul_dec == Decimal('1.2')
            and res_dec == max_area_dec
        ):
            return True
    return False

def should_skip_sheet(sheet_name):
    """需求 3：判斷是否跳過該工作表"""
    stripped = sheet_name.strip()
    if stripped in SKIP_SHEET_EXACT_NAMES:
        return True
    if "bb" in sheet_name.lower():
        return True
    if any(kw in sheet_name for kw in SKIP_SHEET_KEYWORDS):
        return True
    return False

def get_column_widths_info(ws, cols):
    """需求 4：完整展開 Excel 欄寬群組區間，計算換算欄寬與檢核結果"""
    default_xml_w = ws.sheet_format.defaultColWidth if (ws.sheet_format and ws.sheet_format.defaultColWidth) else 8.38
    xml_widths = {openpyxl.utils.get_column_letter(c): round(float(default_xml_w), 2) for c in cols}

    for key, dim in ws.column_dimensions.items():
        if dim.width is None:
            continue
        try:
            start_c = dim.min or openpyxl.utils.column_index_from_string(key)
            end_c = dim.max or start_c
        except Exception:
            continue
        for c_idx in range(start_c, end_c + 1):
            if c_idx in cols:
                xml_widths[openpyxl.utils.get_column_letter(c_idx)] = round(float(dim.width), 2)

    width_report = []
    width_errors = {}  # {col_letter: err_msg}
    for c_idx in cols:
        letter = openpyxl.utils.get_column_letter(c_idx)
        xml_w = xml_widths[letter]
        excel_w = round(max(0.0, xml_w - COL_WIDTH_XML_OFFSET), 2)
        expected_w = PRESET_COL_WIDTHS.get(letter)
        is_ok = True
        err_msg = ""
        if expected_w is not None and abs(excel_w - expected_w) > COL_WIDTH_TOLERANCE:
            is_ok = False
            err_msg = f"{letter}欄寬度不符，標準應為{expected_w}"
            width_errors[letter] = err_msg
        width_report.append({
            "col": letter,
            "excel_w": excel_w,
            "xml_w": xml_w,
            "expected_w": expected_w,
            "is_ok": is_ok,
            "err_msg": err_msg,
        })
    return width_report, width_errors

def check_remark_completeness(col_R_val, skip_rule9=False):
    """檢核 R10 起備註欄位 11 項標準用語是否完整"""
    errors = []
    if not col_R_val:
        return errors

    # 檢核第 (1)~(8)、(10)、(11) 項
    for keywords, expected_phrase in REMARK_RULES_EXACT:
        if any(kw in col_R_val for kw in keywords):
            if expected_phrase not in col_R_val:
                errors.append(f"應包含完整文字「{expected_phrase}」")

    # 獨立檢核第 (9) 項（若本列已由小計/合計面積規則接管，則略過以免矛盾或重複）
    if not skip_rule9:
        rule9_phrases = ("正常種植,最大種植面積", "正常種植，最大種植面積")
        text_for_rule9 = col_R_val.replace("位工程用地邊緣界址線上，不計入面積計算", "").replace("實際可種植面積", "")
        has_rule10_or_11_kw = any(kw in text_for_rule9 for kw in ["邊緣", "界址", "可種植"])

        trigger_rule9 = False
        if "最大" in text_for_rule9:
            trigger_rule9 = True
        elif "面積" in text_for_rule9:
            if not has_rule10_or_11_kw or "正常種植" in text_for_rule9:
                trigger_rule9 = True

        if trigger_rule9 and not any(phrase in col_R_val for phrase in rule9_phrases):
            errors.append("應包含完整文字「正常種植,最大種植面積」或「正常種植，最大種植面積」")

    return errors
def get_error_priority(err_msg):
    """
    錯誤排序優先順序：
    0: 超植 (優先)
    1: 文字顯示錯誤
    2: 數字計算錯誤
    3: 其他錯誤
    """
    if "超植" in err_msg:
        return 0
    text_keywords = ("應包含完整文字", "應出現「", "不應出現「", "字眼", "應為「", "逕為查估")
    if any(kw in err_msg for kw in text_keywords):
        return 1
    calc_keywords = ("運算錯誤", "數值錯誤", "加總", "總計金額", "單價", "格式非數字", "S7 數值", "應顯示 0", "應為 ")
    if any(kw in err_msg for kw in calc_keywords):
        return 2
    return 3

def sort_and_format_errors(errors):
    """依「超植 > 文字顯示錯誤 > 數字計算錯誤」排序、去重，複數錯誤自動編號並逐列分行"""
    unique_errors = list(dict.fromkeys(errors))
    sorted_errors = sorted(unique_errors, key=get_error_priority)
    if len(sorted_errors) > 1:
        tooltip_text = "\n".join(f"{i}. {msg}" for i, msg in enumerate(sorted_errors, 1))
    else:
        tooltip_text = sorted_errors[0] if sorted_errors else ""
    log_text = "；".join(sorted_errors)
    return tooltip_text, log_text

# 內建農作物數據庫
CROP_DB = {
    ("檸檬", "特小(1-2cm)"): {"unit": "株", "unitArea": 10, "price": 110},
    ("檸檬", "小(2.1-3.5cm)"): {"unit": "株", "unitArea": 10, "price": 1210},
    ("檸檬", "中(3.6-5cm)"): {"unit": "株", "unitArea": 10, "price": 1329},
    ("檸檬", "大(5.1-7cm)"): {"unit": "株", "unitArea": 10, "price": 2658},
    ("檸檬", "特大(7.1cm以上)"): {"unit": "株", "unitArea": 10, "price": 3986},
    ("柚子", "特小(1-2.5cm)"): {"unit": "株", "unitArea": 12.5, "price": 200},
    ("柚子", "小(2.6-4cm)"): {"unit": "株", "unitArea": 12.5, "price": 797},
    ("柚子", "中(4.1-6cm)"): {"unit": "株", "unitArea": 12.5, "price": 1794},
    ("柚子", "大(6.1-8cm)"): {"unit": "株", "unitArea": 12.5, "price": 2990},
    ("柚子", "特大(8.1cm以上)"): {"unit": "株", "unitArea": 12.5, "price": 5980},
    ("甘桔及各種甜橙類", "特小(1-2cm)"): {"unit": "株", "unitArea": 10, "price": 110},
    ("甘桔及各種甜橙類", "小(2.1-3.5cm)"): {"unit": "株", "unitArea": 10, "price": 550},
    ("甘桔及各種甜橙類", "中(3.6-5cm)"): {"unit": "株", "unitArea": 10, "price": 1329},
    ("甘桔及各種甜橙類", "大(5.1-7cm)"): {"unit": "株", "unitArea": 10, "price": 2658},
    ("甘桔及各種甜橙類", "特大(7.1cm以上)"): {"unit": "株", "unitArea": 10, "price": 3986},
    ("荔枝", "特小(1.5-3cm)"): {"unit": "株", "unitArea": 14.29, "price": 220},
    ("荔枝", "小(3.1-5cm)"): {"unit": "株", "unitArea": 14.29, "price": 660},
    ("荔枝", "中(5.1-7cm)"): {"unit": "株", "unitArea": 14.29, "price": 1650},
    ("荔枝", "大(7.1-10cm)"): {"unit": "株", "unitArea": 14.29, "price": 2750},
    ("荔枝", "特大(10.1cm以上)"): {"unit": "株", "unitArea": 14.29, "price": 5315},
    ("玉荷包", "特小(1.5-3cm)"): {"unit": "株", "unitArea": 33.33, "price": 191},
    ("玉荷包", "小(3.1-5cm)"): {"unit": "株", "unitArea": 33.33, "price": 1220},
    ("玉荷包", "中(5.1-7cm)"): {"unit": "株", "unitArea": 33.33, "price": 3311},
    ("玉荷包", "大(7.1-10cm)"): {"unit": "株", "unitArea": 33.33, "price": 5699},
    ("玉荷包", "特大(10.1cm以上)"): {"unit": "株", "unitArea": 33.33, "price": 8320},
    ("龍眼", "特小(1.5-3cm)"): {"unit": "株", "unitArea": 14.29, "price": 220},
    ("龍眼", "小(3.1-5cm)"): {"unit": "株", "unitArea": 14.29, "price": 660},
    ("龍眼", "中(5.1-7cm)"): {"unit": "株", "unitArea": 14.29, "price": 1650},
    ("龍眼", "大(7.1-10cm)"): {"unit": "株", "unitArea": 14.29, "price": 2750},
    ("龍眼", "特大(10.1cm以上)"): {"unit": "株", "unitArea": 14.29, "price": 5315},
    ("本地種芒果", "特小(1.5-3cm)"): {"unit": "株", "unitArea": 12.5, "price": 94},
    ("本地種芒果", "小(3.1-5cm)"): {"unit": "株", "unitArea": 12.5, "price": 770},
    ("本地種芒果", "中(5.1-7cm)"): {"unit": "株", "unitArea": 12.5, "price": 2200},
    ("本地種芒果", "大(7.1-10cm)"): {"unit": "株", "unitArea": 12.5, "price": 3520},
    ("本地種芒果", "特大(10.1cm以上)"): {"unit": "株", "unitArea": 12.5, "price": 4651},
    ("改良種芒果", "特小(1.5-3cm)"): {"unit": "株", "unitArea": 10, "price": 94},
    ("改良種芒果", "小(3.1-5cm)"): {"unit": "株", "unitArea": 10, "price": 770},
    ("改良種芒果", "中(5.1-7cm)"): {"unit": "株", "unitArea": 10, "price": 2200},
    ("改良種芒果", "大(7.1-10cm)"): {"unit": "株", "unitArea": 10, "price": 3520},
    ("改良種芒果", "特大(10.1cm以上)"): {"unit": "株", "unitArea": 10, "price": 4651},
    ("蓮霧", "特小(2-5cm)"): {"unit": "株", "unitArea": 16.67, "price": 220},
    ("蓮霧", "小(5.1-9cm)"): {"unit": "株", "unitArea": 16.67, "price": 2200},
    ("蓮霧", "中(9.1-15cm)"): {"unit": "株", "unitArea": 16.67, "price": 4400},
    ("蓮霧", "大(15.1-25cm)"): {"unit": "株", "unitArea": 16.67, "price": 7150},
    ("蓮霧", "特大(25.1cm以上)"): {"unit": "株", "unitArea": 16.67, "price": 8800},
    ("楊桃", "特小(1-3cm)"): {"unit": "株", "unitArea": 14.29, "price": 200},
    ("楊桃", "小(3.1-7cm)"): {"unit": "株", "unitArea": 14.29, "price": 1100},
    ("楊桃", "中(7.1-12cm)"): {"unit": "株", "unitArea": 14.29, "price": 3300},
    ("楊桃", "大(12.1-17cm)"): {"unit": "株", "unitArea": 14.29, "price": 5500},
    ("楊桃", "特大(17.1cm以上)"): {"unit": "株", "unitArea": 14.29, "price": 7700},
    ("番石榴", "特小(1-2.5cm)"): {"unit": "株", "unitArea": 10, "price": 107},
    ("番石榴", "小(2.6-4cm)"): {"unit": "株", "unitArea": 10, "price": 1320},
    ("番石榴", "中(4.1-7cm)"): {"unit": "株", "unitArea": 10, "price": 2750},
    ("番石榴", "大(7.1-10cm)"): {"unit": "株", "unitArea": 10, "price": 2750},
    ("番石榴", "特大(10.1cm以上)"): {"unit": "株", "unitArea": 10, "price": 1100},
    ("桃本地種", "特小(2-4cm)"): {"unit": "株", "unitArea": 12.5, "price": 107},
    ("桃本地種", "小(4.1-7cm)"): {"unit": "株", "unitArea": 12.5, "price": 200},
    ("桃本地種", "中(7.1-10cm)"): {"unit": "株", "unitArea": 12.5, "price": 664},
    ("桃本地種", "大(10.1-13cm)"): {"unit": "株", "unitArea": 12.5, "price": 1329},
    ("桃本地種", "特大(13.1cm以上)"): {"unit": "株", "unitArea": 12.5, "price": 1993},
    ("李本地種", "特小(2-4cm)"): {"unit": "株", "unitArea": 12.5, "price": 107},
    ("李本地種", "小(4.1-7cm)"): {"unit": "株", "unitArea": 12.5, "price": 200},
    ("李本地種", "中(7.1-10cm)"): {"unit": "株", "unitArea": 12.5, "price": 664},
    ("李本地種", "大(10.1-13cm)"): {"unit": "株", "unitArea": 12.5, "price": 1329},
    ("李本地種", "特大(13.1cm以上)"): {"unit": "株", "unitArea": 12.5, "price": 1993},
    ("柿子", "特小(2-5cm)"): {"unit": "株", "unitArea": 12.5, "price": 107},
    ("柿子", "小(5.1-8cm)"): {"unit": "株", "unitArea": 12.5, "price": 399},
    ("柿子", "中(8.1-11cm)"): {"unit": "株", "unitArea": 12.5, "price": 741},
    ("柿子", "大(11.1-16cm)"): {"unit": "株", "unitArea": 12.5, "price": 1624},
    ("柿子", "特大(16.1cm以上)"): {"unit": "株", "unitArea": 12.5, "price": 2099},
    ("甜柿", "特小(2-5cm)"): {"unit": "株", "unitArea": 12.5, "price": 200},
    ("甜柿", "小(5.1-8cm)"): {"unit": "株", "unitArea": 12.5, "price": 797},
    ("甜柿", "中(8.1-11cm)"): {"unit": "株", "unitArea": 12.5, "price": 1993},
    ("甜柿", "大(11.1-16cm)"): {"unit": "株", "unitArea": 12.5, "price": 3986},
    ("甜柿", "特大(16.1cm以上)"): {"unit": "株", "unitArea": 12.5, "price": 6644},
    ("枇杷", "特小(1-3cm)"): {"unit": "株", "unitArea": 10, "price": 133},
    ("枇杷", "小(3.1-5cm)"): {"unit": "株", "unitArea": 10, "price": 399},
    ("枇杷", "中(5.1-7cm)"): {"unit": "株", "unitArea": 10, "price": 797},
    ("枇杷", "大(7.1-10cm)"): {"unit": "株", "unitArea": 10, "price": 1595},
    ("枇杷", "特大(10.1cm以上)"): {"unit": "株", "unitArea": 10, "price": 2658},
    ("棗子", "特小(1-3cm)"): {"unit": "株", "unitArea": 10, "price": 138},
    ("棗子", "小(3.1-5cm)"): {"unit": "株", "unitArea": 10, "price": 2200},
    ("棗子", "中(5.1-8cm)"): {"unit": "株", "unitArea": 10, "price": 5500},
    ("棗子", "大(8.1-12cm)"): {"unit": "株", "unitArea": 10, "price": 6600},
    ("棗子", "特大(12.1cm以上)"): {"unit": "株", "unitArea": 10, "price": 7700},
    ("梅子", "特小(1-3cm)"): {"unit": "株", "unitArea": 10, "price": 121},
    ("梅子", "小(3.1-6cm)"): {"unit": "株", "unitArea": 10, "price": 363},
    ("梅子", "中(6.1-10cm)"): {"unit": "株", "unitArea": 10, "price": 797},
    ("梅子", "大(10.1-14cm)"): {"unit": "株", "unitArea": 10, "price": 1595},
    ("梅子", "特大(14.1cm以上)"): {"unit": "株", "unitArea": 10, "price": 2658},
    ("番荔枝(釋迦)", "特小(1-2cm)"): {"unit": "株", "unitArea": 8.33, "price": 60},
    ("番荔枝(釋迦)", "小(2.1-4cm)"): {"unit": "株", "unitArea": 8.33, "price": 308},
    ("番荔枝(釋迦)", "中(4.1-6cm)"): {"unit": "株", "unitArea": 8.33, "price": 880},
    ("番荔枝(釋迦)", "大(6.1-8cm)"): {"unit": "株", "unitArea": 8.33, "price": 1993},
    ("番荔枝(釋迦)", "特大(8.1cm以上)"): {"unit": "株", "unitArea": 8.33, "price": 2658},
    ("檳榔", "特小(無節)"): {"unit": "株", "unitArea": 3.33, "price": 107},
    ("檳榔", "小(1-10節)"): {"unit": "株", "unitArea": 3.33, "price": 333},
    ("檳榔", "中(11-36節)"): {"unit": "株", "unitArea": 3.33, "price": 1100},
    ("檳榔", "大(37-75節)"): {"unit": "株", "unitArea": 3.33, "price": 2200},
    ("檳榔", "特大(76節以上)"): {"unit": "株", "unitArea": 3.33, "price": 1760},
    ("可可椰子", "特小(7節以下)"): {"unit": "株", "unitArea": 14.29, "price": 275},
    ("可可椰子", "小(8-22節)"): {"unit": "株", "unitArea": 14.29, "price": 1815},
    ("可可椰子", "中(23-52節)"): {"unit": "株", "unitArea": 14.29, "price": 3520},
    ("可可椰子", "大(53-100節)"): {"unit": "株", "unitArea": 14.29, "price": 6336},
    ("可可椰子", "特大(101節以上)"): {"unit": "株", "unitArea": 14.29, "price": 7040},
    ("波羅蜜", "特小(1-3cm)"): {"unit": "株", "unitArea": 10, "price": 200},
    ("波羅蜜", "小(3.1-6cm)"): {"unit": "株", "unitArea": 10, "price": 664},
    ("波羅蜜", "中(6.1-9cm)"): {"unit": "株", "unitArea": 10, "price": 1595},
    ("波羅蜜", "大(9.1-12cm)"): {"unit": "株", "unitArea": 10, "price": 2658},
    ("波羅蜜", "特大(12.1cm以上)"): {"unit": "株", "unitArea": 10, "price": 3322},
    ("牛心梨", "特小(1-3cm)"): {"unit": "株", "unitArea": 10, "price": 200},
    ("牛心梨", "小(3.1-6cm)"): {"unit": "株", "unitArea": 10, "price": 664},
    ("牛心梨", "中(6.1-9cm)"): {"unit": "株", "unitArea": 10, "price": 1595},
    ("牛心梨", "大(9.1-12cm)"): {"unit": "株", "unitArea": 10, "price": 2658},
    ("牛心梨", "特大(12.1cm以上)"): {"unit": "株", "unitArea": 10, "price": 3322},
    ("橄欖", "特小(2-5cm)"): {"unit": "株", "unitArea": 14.29, "price": 133},
    ("橄欖", "小(5.1-10cm)"): {"unit": "株", "unitArea": 14.29, "price": 333},
    ("橄欖", "中(10.1-15cm)"): {"unit": "株", "unitArea": 14.29, "price": 797},
    ("橄欖", "大(15.1-20cm)"): {"unit": "株", "unitArea": 14.29, "price": 1595},
    ("橄欖", "特大(20.1cm以上)"): {"unit": "株", "unitArea": 14.29, "price": 2658},
    ("人心果樹", "特小(1-3cm)"): {"unit": "株", "unitArea": 10, "price": 107},
    ("人心果樹", "小(3.1-6cm)"): {"unit": "株", "unitArea": 10, "price": 333},
    ("人心果樹", "中(6.1-9cm)"): {"unit": "株", "unitArea": 10, "price": 664},
    ("人心果樹", "大(9.1-12cm)"): {"unit": "株", "unitArea": 10, "price": 1329},
    ("人心果樹", "特大(12.1cm以上)"): {"unit": "株", "unitArea": 10, "price": 2392},
    ("葡萄柚", "特小(2-4cm)"): {"unit": "株", "unitArea": 10, "price": 133},
    ("葡萄柚", "小(4.1-7cm)"): {"unit": "株", "unitArea": 10, "price": 664},
    ("葡萄柚", "中(7.1-10cm)"): {"unit": "株", "unitArea": 10, "price": 1196},
    ("葡萄柚", "大(10.1-14cm)"): {"unit": "株", "unitArea": 10, "price": 2525},
    ("葡萄柚", "特大(14.1cm以上)"): {"unit": "株", "unitArea": 10, "price": 3322},
    ("仙桃(蛋黃果)", "特小(1-3cm)"): {"unit": "株", "unitArea": 12.5, "price": 133},
    ("仙桃(蛋黃果)", "小(3.1-6cm)"): {"unit": "株", "unitArea": 12.5, "price": 213},
    ("仙桃(蛋黃果)", "中(6.1-10cm)"): {"unit": "株", "unitArea": 12.5, "price": 664},
    ("仙桃(蛋黃果)", "大(10.1-15cm)"): {"unit": "株", "unitArea": 12.5, "price": 1196},
    ("仙桃(蛋黃果)", "特大(15.1cm以上)"): {"unit": "株", "unitArea": 12.5, "price": 1595},
    ("可可", "特小(1-2cm)"): {"unit": "株", "unitArea": 10, "price": 180},
    ("可可", "小(2.1-3.5cm)"): {"unit": "株", "unitArea": 10, "price": 1980},
    ("可可", "中(3.6-5cm)"): {"unit": "株", "unitArea": 10, "price": 2160},
    ("可可", "大(5.1-7cm)"): {"unit": "株", "unitArea": 10, "price": 3960},
    ("可可", "特大(7.1cm以上)"): {"unit": "株", "unitArea": 10, "price": 5940},
    ("桑樹(採果)", "特小(2-5cm)"): {"unit": "株", "unitArea": 10, "price": 67},
    ("桑樹(採果)", "小(5.1-9cm)"): {"unit": "株", "unitArea": 10, "price": 159},
    ("桑樹(採果)", "中(9.1-13cm)"): {"unit": "株", "unitArea": 10, "price": 266},
    ("桑樹(採果)", "大(13.1-18cm)"): {"unit": "株", "unitArea": 10, "price": 399},
    ("桑樹(採果)", "特大(18.1cm以上)"): {"unit": "株", "unitArea": 10, "price": 664},
    ("酪梨", "特小(1-3cm)"): {"unit": "株", "unitArea": 16.67, "price": 200},
    ("酪梨", "小(3.1-7cm)"): {"unit": "株", "unitArea": 16.67, "price": 664},
    ("酪梨", "中(7.1-12cm)"): {"unit": "株", "unitArea": 16.67, "price": 1329},
    ("酪梨", "大(12.1-16cm)"): {"unit": "株", "unitArea": 16.67, "price": 2200},
    ("酪梨", "特大(16.1cm以上)"): {"unit": "株", "unitArea": 16.67, "price": 3300},
    ("咖啡", "特小(2-5cm)"): {"unit": "株", "unitArea": 16.67, "price": 67},
    ("咖啡", "小(5.1-8cm)"): {"unit": "株", "unitArea": 16.67, "price": 266},
    ("咖啡", "中(8.1-11cm)"): {"unit": "株", "unitArea": 16.67, "price": 532},
    ("咖啡", "大(11.1-16cm)"): {"unit": "株", "unitArea": 16.67, "price": 797},
    ("咖啡", "特大(16.1cm以上)"): {"unit": "株", "unitArea": 16.67, "price": 1063},
    ("樹子(破布子)", "特小(2-4cm)"): {"unit": "株", "unitArea": 10, "price": 67},
    ("樹子(破布子)", "小(4.1-7cm)"): {"unit": "株", "unitArea": 10, "price": 330},
    ("樹子(破布子)", "中(7.1-13cm)"): {"unit": "株", "unitArea": 10, "price": 990},
    ("樹子(破布子)", "大(13.1-18cm)"): {"unit": "株", "unitArea": 10, "price": 1329},
    ("樹子(破布子)", "特大(18.1cm以上)"): {"unit": "株", "unitArea": 10, "price": 1595},
    ("油茶", "特小(0.5-1cm)"): {"unit": "株", "unitArea": 2.5, "price": 53},
    ("油茶", "小(1.1-1.5cm)"): {"unit": "株", "unitArea": 2.5, "price": 266},
    ("油茶", "中(1.6-2cm)"): {"unit": "株", "unitArea": 2.5, "price": 532},
    ("油茶", "大(2.1-2.5cm)"): {"unit": "株", "unitArea": 2.5, "price": 664},
    ("油茶", "特大(2.6cm以上)"): {"unit": "株", "unitArea": 2.5, "price": 700},
    ("香蕉", "大(已開花)"): {"unit": "欉", "unitArea": 5, "price": 466},
    ("香蕉", "大(高2公尺以上)"): {"unit": "欉", "unitArea": 5, "price": 466},
    ("香蕉", "中(高1-2公尺)"): {"unit": "欉", "unitArea": 5, "price": 330},
    ("香蕉", "小(高0.5-1公尺)"): {"unit": "欉", "unitArea": 5, "price": 165},
    ("香蕉", "特小(高未滿0.5公尺)"): {"unit": "欉", "unitArea": 5, "price": 77},
    ("香蕉", "特小(新植者)"): {"unit": "欉", "unitArea": 5, "price": 77},
    ("鳳梨", "已結果"): {"unit": "株", "unitArea": 0.25, "price": 66},
    ("鳳梨", "未結果"): {"unit": "株", "unitArea": 0.25, "price": 33},
    ("木瓜", "特大(2年生以上)"): {"unit": "株", "unitArea": 4.55, "price": 275},
    ("木瓜", "大(採收(盛)期)"): {"unit": "株", "unitArea": 4.55, "price": 797},
    ("木瓜", "中(採收(中)期)"): {"unit": "株", "unitArea": 4.55, "price": 550},
    ("木瓜", "小(已開花，收穫初期)"): {"unit": "株", "unitArea": 4.55, "price": 275},
    ("木瓜", "小(已著蕾且開花或結小果)"): {"unit": "株", "unitArea": 4.55, "price": 275},
    ("木瓜", "特小(未開花)"): {"unit": "株", "unitArea": 4.55, "price": 110},
    ("木瓜", "特小(未著花蕾)"): {"unit": "株", "unitArea": 4.55, "price": 110},
    ("木瓜", "採收後(含罹病、未管理者)"): {"unit": "株", "unitArea": 4.55, "price": 50},
    ("葡萄", "特小(未滿1年生)"): {"unit": "株", "unitArea": 7.69, "price": 66},
    ("葡萄", "小(滿1年-未滿3年生)"): {"unit": "株", "unitArea": 7.69, "price": 336},
    ("葡萄", "中(滿3年-未滿6年生)"): {"unit": "株", "unitArea": 7.69, "price": 385},
    ("葡萄", "大(滿6年-未滿10年生)"): {"unit": "株", "unitArea": 7.69, "price": 1624},
    ("葡萄", "特大(10年生以上)"): {"unit": "株", "unitArea": 7.69, "price": 999},
    ("愛玉子", "特小(未滿1年生)"): {"unit": "株", "unitArea": 6.67, "price": 354},
    ("愛玉子", "小(滿1年-未滿3年生)"): {"unit": "株", "unitArea": 6.67, "price": 709},
    ("愛玉子", "中(滿3年-未滿6年生)"): {"unit": "株", "unitArea": 6.67, "price": 1100},
    ("愛玉子", "大(滿6年-未滿10年生)"): {"unit": "株", "unitArea": 6.67, "price": 2200},
    ("愛玉子", "特大(10年生以上)"): {"unit": "株", "unitArea": 6.67, "price": 2650},
    ("諾麗果", "特小(未滿1年生)"): {"unit": "株", "unitArea": 16.67, "price": 165},
    ("諾麗果", "小(滿1年-未滿3年生)"): {"unit": "株", "unitArea": 16.67, "price": 550},
    ("諾麗果", "中(滿3年-未滿6年生)"): {"unit": "株", "unitArea": 16.67, "price": 1100},
    ("諾麗果", "大(滿6年-未滿10年生)"): {"unit": "株", "unitArea": 16.67, "price": 2200},
    ("諾麗果", "特大(10年生以上)"): {"unit": "株", "unitArea": 16.67, "price": 3300},
    ("茂谷柑", "特小(未滿1年生)"): {"unit": "株", "unitArea": 10, "price": 100},
    ("茂谷柑", "小(滿1年-未滿3年生)"): {"unit": "株", "unitArea": 10, "price": 480},
    ("茂谷柑", "中(滿3年-未滿6年生)"): {"unit": "株", "unitArea": 10, "price": 1350},
    ("茂谷柑", "大(滿6年-未滿10年生)"): {"unit": "株", "unitArea": 10, "price": 2700},
    ("茂谷柑", "特大(10年生以上)"): {"unit": "株", "unitArea": 10, "price": 4000},
    ("加州李", "特小(未滿1年生)"): {"unit": "株", "unitArea": 8.33, "price": 133},
    ("加州李", "小(滿1年-未滿3年生)"): {"unit": "株", "unitArea": 8.33, "price": 664},
    ("加州李", "中(滿3年-未滿6年生)"): {"unit": "株", "unitArea": 8.33, "price": 1329},
    ("加州李", "大(滿6年-未滿10年生)"): {"unit": "株", "unitArea": 8.33, "price": 1993},
    ("加州李", "特大(10年生以上)"): {"unit": "株", "unitArea": 8.33, "price": 2658},
    ("水蜜桃", "特小(未滿1年生)"): {"unit": "株", "unitArea": 8.33, "price": 133},
    ("水蜜桃", "小(滿1年-未滿3年生)"): {"unit": "株", "unitArea": 8.33, "price": 664},
    ("水蜜桃", "中(滿3年-未滿6年生)"): {"unit": "株", "unitArea": 8.33, "price": 1329},
    ("水蜜桃", "大(滿6年-未滿10年生)"): {"unit": "株", "unitArea": 8.33, "price": 1993},
    ("水蜜桃", "特大(10年生以上)"): {"unit": "株", "unitArea": 8.33, "price": 2658},
    ("蘋果", "特小(未滿1年生)"): {"unit": "株", "unitArea": 12.5, "price": 159},
    ("蘋果", "小(滿1年-未滿3年生)"): {"unit": "株", "unitArea": 12.5, "price": 664},
    ("蘋果", "中(滿3年-未滿6年生)"): {"unit": "株", "unitArea": 12.5, "price": 1993},
    ("蘋果", "大(滿6年-未滿10年生)"): {"unit": "株", "unitArea": 12.5, "price": 3322},
    ("蘋果", "特大(10年生以上)"): {"unit": "株", "unitArea": 12.5, "price": 4651},
    ("水梨", "特小(未滿1年生)"): {"unit": "株", "unitArea": 12.5, "price": 159},
    ("水梨", "小(滿1年-未滿3年生)"): {"unit": "株", "unitArea": 12.5, "price": 664},
    ("水梨", "中(滿3年-未滿6年生)"): {"unit": "株", "unitArea": 12.5, "price": 1993},
    ("水梨", "大(滿6年-未滿10年生)"): {"unit": "株", "unitArea": 12.5, "price": 3322},
    ("水梨", "特大(10年生以上)"): {"unit": "株", "unitArea": 12.5, "price": 4651},
    ("百香果", "中(滿3年-未滿6年生)"): {"unit": "㎡", "unitArea": 1, "price": 55},
    ("荖花", "特小(未滿1年生)"): {"unit": "柱", "unitArea": 4, "price": 797},
    ("荖花", "小(滿1年-未滿3年生)"): {"unit": "柱", "unitArea": 4, "price": 3322},
    ("荖花", "中(滿3年-未滿6年生)"): {"unit": "柱", "unitArea": 4, "price": 5315},
    ("荖花", "大(滿6年-未滿10年生)"): {"unit": "柱", "unitArea": 4, "price": 2658},
    ("荖花", "特大(10年生以上)"): {"unit": "柱", "unitArea": 4, "price": 1329},
    ("荖葉", "特小(未滿1年生)"): {"unit": "㎡", "unitArea": 1, "price": 42.5},
    ("荖葉", "小(滿1年-未滿3年生)"): {"unit": "㎡", "unitArea": 1, "price": 88.5},
    ("荖葉", "中(滿3年-未滿6年生)"): {"unit": "㎡", "unitArea": 1, "price": 64.68},
    ("紅龍果白肉種", "特小(未滿1年生)"): {"unit": "株", "unitArea": 5, "price": 170},
    ("紅龍果白肉種", "小(滿1年-未滿3年生)"): {"unit": "株", "unitArea": 5, "price": 300},
    ("紅龍果白肉種", "中(滿3年-未滿6年生)"): {"unit": "株", "unitArea": 5, "price": 538},
    ("紅龍果白肉種", "大(滿6年-未滿10年生)"): {"unit": "株", "unitArea": 5, "price": 607},
    ("紅龍果白肉種", "特大(10年生以上)"): {"unit": "株", "unitArea": 5, "price": 761},
    ("紅龍果紅肉種", "特小(未滿1年生)"): {"unit": "株", "unitArea": 5, "price": 217},
    ("紅龍果紅肉種", "小(滿1年-未滿3年生)"): {"unit": "株", "unitArea": 5, "price": 483},
    ("紅龍果紅肉種", "中(滿3年-未滿6年生)"): {"unit": "株", "unitArea": 5, "price": 906},
    ("紅龍果紅肉種", "大(滿6年-未滿10年生)"): {"unit": "株", "unitArea": 5, "price": 1148},
    ("紅龍果紅肉種", "特大(10年生以上)"): {"unit": "株", "unitArea": 5, "price": 1268},
    ("嘉寶果", "特小(未滿1年生)"): {"unit": "株", "unitArea": 10, "price": 140},
    ("嘉寶果", "小(滿1年-未滿3年生)"): {"unit": "株", "unitArea": 10, "price": 539},
    ("嘉寶果", "中(滿3年-未滿6年生)"): {"unit": "株", "unitArea": 10, "price": 1294},
    ("嘉寶果", "大(滿6年-未滿10年生)"): {"unit": "株", "unitArea": 10, "price": 2588},
    ("嘉寶果", "特大(10年生以上)"): {"unit": "株", "unitArea": 10, "price": 4098},
    ("神秘果", "特小(未滿1年生)"): {"unit": "株", "unitArea": 14.29, "price": 120},
    ("神秘果", "小(滿1年-未滿3年生)"): {"unit": "株", "unitArea": 14.29, "price": 299},
    ("神秘果", "中(滿3年-未滿6年生)"): {"unit": "株", "unitArea": 14.29, "price": 718},
    ("神秘果", "大(滿6年-未滿10年生)"): {"unit": "株", "unitArea": 14.29, "price": 1436},
    ("神秘果", "特大(10年生以上)"): {"unit": "株", "unitArea": 14.29, "price": 2393},
    ("果園樹苗密植", ""): {"unit": "㎡", "unitArea": 1, "price": 200},
    ("原料甘蔗", ""): {"unit": "㎡", "unitArea": 1, "price": 26.58},
    ("芥菜", ""): {"unit": "㎡", "unitArea": 1, "price": 33.22},
    ("茄子", ""): {"unit": "㎡", "unitArea": 1, "price": 44},
    ("空心菜", ""): {"unit": "㎡", "unitArea": 1, "price": 27.5},
    ("宿根原料甘蔗", ""): {"unit": "㎡", "unitArea": 1, "price": 19.8},
    ("大豆", ""): {"unit": "㎡", "unitArea": 1, "price": 16.5},
    ("冬瓜", ""): {"unit": "㎡", "unitArea": 1, "price": 22},
    ("芹菜", ""): {"unit": "㎡", "unitArea": 1, "price": 33.22},
    ("生食用甘蔗", ""): {"unit": "㎡", "unitArea": 1, "price": 106.3},
    ("洋蔥", ""): {"unit": "㎡", "unitArea": 1, "price": 44},
    ("花椰菜", ""): {"unit": "㎡", "unitArea": 1, "price": 35.88},
    ("青梗白菜", ""): {"unit": "㎡", "unitArea": 1, "price": 23.48},
    ("蘆筍", ""): {"unit": "㎡", "unitArea": 1, "price": 44},
    ("韭菜", ""): {"unit": "㎡", "unitArea": 1, "price": 43.85},
    ("蕃茄(食用)", ""): {"unit": "㎡", "unitArea": 1, "price": 93.02},
    ("辣椒", ""): {"unit": "㎡", "unitArea": 1, "price": 44},
    ("水稻", ""): {"unit": "㎡", "unitArea": 1, "price": 33},
    ("大蒜", ""): {"unit": "㎡", "unitArea": 1, "price": 39.6},
    ("蕃茄(加工)", ""): {"unit": "㎡", "unitArea": 1, "price": 30.2},
    ("黃秋葵", ""): {"unit": "㎡", "unitArea": 1, "price": 26.58},
    ("樹薯", ""): {"unit": "㎡", "unitArea": 1, "price": 10.63},
    ("土白菜", ""): {"unit": "㎡", "unitArea": 1, "price": 22},
    ("食用玉米", ""): {"unit": "㎡", "unitArea": 1, "price": 27.5},
    ("香菜", ""): {"unit": "㎡", "unitArea": 1, "price": 55.81},
    ("胡麻", ""): {"unit": "㎡", "unitArea": 1, "price": 10.63},
    ("菜豆", ""): {"unit": "㎡", "unitArea": 1, "price": 44},
    ("扁豆", ""): {"unit": "㎡", "unitArea": 1, "price": 44},
    ("高梁", ""): {"unit": "㎡", "unitArea": 1, "price": 16.5},
    ("狼尾草", ""): {"unit": "㎡", "unitArea": 1, "price": 39.86},
    ("瓊麻", ""): {"unit": "㎡", "unitArea": 1, "price": 29.35},
    ("甘藍", ""): {"unit": "㎡", "unitArea": 1, "price": 33},
    ("棉花", ""): {"unit": "㎡", "unitArea": 1, "price": 13.3},
    ("苦瓜", ""): {"unit": "㎡", "unitArea": 1, "price": 55},
    ("甘藷", ""): {"unit": "㎡", "unitArea": 1, "price": 22},
    ("南瓜", ""): {"unit": "㎡", "unitArea": 1, "price": 16.5},
    ("小麥", ""): {"unit": "㎡", "unitArea": 1, "price": 11.74},
    ("黃瓜", ""): {"unit": "㎡", "unitArea": 1, "price": 38.5},
    ("蔥", ""): {"unit": "㎡", "unitArea": 1, "price": 39.86},
    ("包心白菜", ""): {"unit": "㎡", "unitArea": 1, "price": 33},
    ("香茅草", ""): {"unit": "㎡", "unitArea": 1, "price": 9.39},
    ("花生", ""): {"unit": "㎡", "unitArea": 1, "price": 39.86},
    ("西瓜", ""): {"unit": "㎡", "unitArea": 1, "price": 38.5},
    ("越瓜", ""): {"unit": "㎡", "unitArea": 1, "price": 27.5},
    ("蘿蔔", ""): {"unit": "㎡", "unitArea": 1, "price": 22},
    ("荸薺", ""): {"unit": "㎡", "unitArea": 1, "price": 83.71},
    ("香瓜", ""): {"unit": "㎡", "unitArea": 1, "price": 38.5},
    ("西洋香瓜", ""): {"unit": "㎡", "unitArea": 1, "price": 38.5},
    ("萵苣", ""): {"unit": "㎡", "unitArea": 1, "price": 26.58},
    ("豌豆", ""): {"unit": "㎡", "unitArea": 1, "price": 44},
    ("菱角", ""): {"unit": "㎡", "unitArea": 1, "price": 33.22},
    ("芋頭", ""): {"unit": "㎡", "unitArea": 1, "price": 33},
    ("胡瓜", ""): {"unit": "㎡", "unitArea": 1, "price": 44},
    ("花豆", ""): {"unit": "㎡", "unitArea": 1, "price": 27.5},
    ("盤固拉草", ""): {"unit": "㎡", "unitArea": 1, "price": 23.48},
    ("油菜", ""): {"unit": "㎡", "unitArea": 1, "price": 22},
    ("絲瓜", ""): {"unit": "㎡", "unitArea": 1, "price": 44},
    ("藺草", ""): {"unit": "㎡", "unitArea": 1, "price": 13.2},
    ("綠肥", ""): {"unit": "㎡", "unitArea": 1, "price": 10.63},
    ("生薑", ""): {"unit": "㎡", "unitArea": 1, "price": 53.15},
    ("向日葵", ""): {"unit": "㎡", "unitArea": 1, "price": 22},
    ("草莓", ""): {"unit": "㎡", "unitArea": 1, "price": 106.3},
    ("甜椒", ""): {"unit": "㎡", "unitArea": 1, "price": 53.15},
    ("紅豆", ""): {"unit": "㎡", "unitArea": 1, "price": 36.3},
    ("蓮藕", ""): {"unit": "㎡", "unitArea": 1, "price": 39.86},
    ("胡蘿蔔", ""): {"unit": "㎡", "unitArea": 1, "price": 31.4},
    ("仙草", ""): {"unit": "㎡", "unitArea": 1, "price": 26.58},
    ("黃麻", ""): {"unit": "㎡", "unitArea": 1, "price": 11.74},
    ("牛蒡", ""): {"unit": "㎡", "unitArea": 1, "price": 77},
    ("馬鈴薯及其他根菜類", ""): {"unit": "㎡", "unitArea": 1, "price": 30.56},
    ("九層塔(羅勒)", ""): {"unit": "㎡", "unitArea": 1, "price": 33},
    ("敏豆", ""): {"unit": "㎡", "unitArea": 1, "price": 44},
    ("毛豆", ""): {"unit": "㎡", "unitArea": 1, "price": 27.5},
    ("小米", ""): {"unit": "㎡", "unitArea": 1, "price": 27.5},
    ("段木香菇", ""): {"unit": "公斤", "unitArea": 1, "price": 9.9},
    ("洋菇", ""): {"unit": "坪", "unitArea": 3.3, "price": 1993},
    ("太空包菇類", ""): {"unit": "包", "unitArea": 1, "price": 15},
    ("皇帝豆", ""): {"unit": "㎡", "unitArea": 1, "price": 55},
    ("其他葉菜", ""): {"unit": "㎡", "unitArea": 1, "price": 22},
    ("山藥", ""): {"unit": "㎡", "unitArea": 1, "price": 45},
    ("硬質玉米", ""): {"unit": "㎡", "unitArea": 1, "price": 16.5},
    ("菸草", ""): {"unit": "㎡", "unitArea": 1, "price": 45.65},
    ("其他果菜", ""): {"unit": "㎡", "unitArea": 1, "price": 27.5},
    ("菠菜", ""): {"unit": "㎡", "unitArea": 1, "price": 30.2},
    ("紫蘇", ""): {"unit": "㎡", "unitArea": 1, "price": 30.56},
    ("莧菜", ""): {"unit": "㎡", "unitArea": 1, "price": 22},
    ("青蒜", ""): {"unit": "㎡", "unitArea": 1, "price": 50.99},
    ("香椿", ""): {"unit": "㎡", "unitArea": 1, "price": 25},
    ("牧草", ""): {"unit": "㎡", "unitArea": 1, "price": 19.93},
    ("三角藺", ""): {"unit": "㎡", "unitArea": 1, "price": 19.93},
    ("薄荷", ""): {"unit": "㎡", "unitArea": 1, "price": 13.29},
    ("藿香", ""): {"unit": "㎡", "unitArea": 1, "price": 13.29},
    ("其他藥用作物", ""): {"unit": "㎡", "unitArea": 1, "price": 35.22},
    ("落神葵", ""): {"unit": "㎡", "unitArea": 1, "price": 26.58},
    ("杭菊", ""): {"unit": "㎡", "unitArea": 1, "price": 26.58},
    ("圓藺草", ""): {"unit": "㎡", "unitArea": 2, "price": 33.22},
    ("大甲藺", ""): {"unit": "㎡", "unitArea": 3, "price": 33.22},
    ("筊白筍", ""): {"unit": "㎡", "unitArea": 4, "price": 53.15},
    ("蠶豆", ""): {"unit": "㎡", "unitArea": 5, "price": 33.22},
    ("綠豆", ""): {"unit": "㎡", "unitArea": 6, "price": 9.66},
    ("山蘇", ""): {"unit": "㎡", "unitArea": 7, "price": 53.06},
    ("蔥頭", ""): {"unit": "㎡", "unitArea": 8, "price": 67.65},
    ("山葡萄", ""): {"unit": "㎡", "unitArea": 9, "price": 30},
    ("薏仁", ""): {"unit": "㎡", "unitArea": 10, "price": 10.87},
    ("黃水茄", ""): {"unit": "㎡", "unitArea": 11, "price": 200},
    ("金針花", ""): {"unit": "㎡", "unitArea": 12, "price": 25},
    ("藤川七", ""): {"unit": "㎡", "unitArea": 13, "price": 32.62},
    ("茶樹", "10年以上"): {"unit": "株", "unitArea": 0.83, "price": 433},
    ("茶樹", "5至10年"): {"unit": "株", "unitArea": 0.83, "price": 346},
    ("茶樹", "3至5年"): {"unit": "株", "unitArea": 0.83, "price": 220},
    ("茶樹", "1至3年"): {"unit": "株", "unitArea": 0.83, "price": 93},
    ("茶樹", "1年以下"): {"unit": "株", "unitArea": 0.83, "price": 40},
    ("麻竹", "3至5年"): {"unit": "欉", "unitArea": 12.5, "price": 2200},
    ("麻竹", "1至3年"): {"unit": "欉", "unitArea": 12.5, "price": 1750},
    ("麻竹", "1年以下"): {"unit": "欉", "unitArea": 12.5, "price": 186},
    ("綠竹", "3至5年"): {"unit": "欉", "unitArea": 6.67, "price": 2200},
    ("綠竹", "1至3年"): {"unit": "欉", "unitArea": 6.67, "price": 1100},
    ("綠竹", "1年以下"): {"unit": "欉", "unitArea": 6.67, "price": 186},
    ("烏腳竹", "3至5年"): {"unit": "欉", "unitArea": 6.67, "price": 2200},
    ("烏腳竹", "1至3年"): {"unit": "欉", "unitArea": 6.67, "price": 1100},
    ("烏腳竹", "1年以下"): {"unit": "欉", "unitArea": 6.67, "price": 186},
    ("刺竹", "3至5年"): {"unit": "欉", "unitArea": 6.67, "price": 1364},
    ("刺竹", "1至3年"): {"unit": "欉", "unitArea": 6.67, "price": 704},
    ("刺竹", "1年以下"): {"unit": "欉", "unitArea": 6.67, "price": 253},
    ("長枝竹", "3至5年"): {"unit": "欉", "unitArea": 6.67, "price": 1364},
    ("長枝竹", "1至3年"): {"unit": "欉", "unitArea": 6.67, "price": 704},
    ("長枝竹", "1年以下"): {"unit": "欉", "unitArea": 6.67, "price": 253},
    ("其他竹類", "3至5年"): {"unit": "欉", "unitArea": 6.67, "price": 1364},
    ("其他竹類", "1至3年"): {"unit": "欉", "unitArea": 6.67, "price": 704},
    ("其他竹類", "1年以下"): {"unit": "欉", "unitArea": 6.67, "price": 253},
    ("麻竹", "新植已成活但尚未成欉者"): {"unit": "株", "unitArea": 6.67, "price": 35},
    ("綠竹", "新植已成活但尚未成欉者"): {"unit": "株", "unitArea": 6.67, "price": 35},
    ("烏腳竹", "新植已成活但尚未成欉者"): {"unit": "株", "unitArea": 6.67, "price": 35},
    ("黃椰子", "10公尺以上"): {"unit": "欉", "unitArea": 5, "price": 12118},
    ("黃椰子", "9公尺以上未滿10公尺"): {"unit": "欉", "unitArea": 5, "price": 8079},
    ("黃椰子", "8公尺以上未滿9公尺"): {"unit": "欉", "unitArea": 5, "price": 5382},
    ("黃椰子", "7公尺以上未滿8公尺"): {"unit": "欉", "unitArea": 5, "price": 3588},
    ("黃椰子", "6公尺以上未滿7公尺"): {"unit": "欉", "unitArea": 5, "price": 2392},
    ("黃椰子", "5公尺以上未滿6公尺"): {"unit": "欉", "unitArea": 5, "price": 1595},
    ("黃椰子", "4公尺以上未滿5公尺"): {"unit": "欉", "unitArea": 5, "price": 1396},
    ("黃椰子", "3公尺以上未滿4公尺"): {"unit": "欉", "unitArea": 5, "price": 1196},
    ("黃椰子", "2公尺以上未滿3公尺"): {"unit": "欉", "unitArea": 5, "price": 704},
    ("黃椰子", "1公尺以上未滿2公尺"): {"unit": "欉", "unitArea": 2.5, "price": 305},
    ("黃椰子", "0.5公尺以上未滿1公尺"): {"unit": "欉", "unitArea": 2.5, "price": 107},
    ("黃椰子", "未滿0.5公尺"): {"unit": "欉", "unitArea": 2.5, "price": 40},
    ("孔雀椰子", "10公尺以上"): {"unit": "欉", "unitArea": 5, "price": 24224},
    ("孔雀椰子", "9公尺以上未滿10公尺"): {"unit": "欉", "unitArea": 5, "price": 16145},
    ("孔雀椰子", "8公尺以上未滿9公尺"): {"unit": "欉", "unitArea": 5, "price": 10630},
    ("孔雀椰子", "7公尺以上未滿8公尺"): {"unit": "欉", "unitArea": 5, "price": 7175},
    ("孔雀椰子", "6公尺以上未滿7公尺"): {"unit": "欉", "unitArea": 5, "price": 4784},
    ("孔雀椰子", "5公尺以上未滿6公尺"): {"unit": "欉", "unitArea": 5, "price": 3189},
    ("孔雀椰子", "4公尺以上未滿5公尺"): {"unit": "欉", "unitArea": 5, "price": 1993},
    ("孔雀椰子", "3公尺以上未滿4公尺"): {"unit": "欉", "unitArea": 5, "price": 1302},
    ("孔雀椰子", "2公尺以上未滿3公尺"): {"unit": "欉", "unitArea": 5, "price": 758},
    ("孔雀椰子", "1公尺以上未滿2公尺"): {"unit": "欉", "unitArea": 2.5, "price": 305},
    ("孔雀椰子", "0.5公尺以上未滿1公尺"): {"unit": "欉", "unitArea": 2.5, "price": 107},
    ("孔雀椰子", "未滿0.5公尺"): {"unit": "欉", "unitArea": 2.5, "price": 13},
    ("棍棒椰子", "10公尺以上"): {"unit": "株", "unitArea": 5, "price": 31852},
    ("棍棒椰子", "9公尺以上未滿10公尺"): {"unit": "株", "unitArea": 5, "price": 21234},
    ("棍棒椰子", "8公尺以上未滿9公尺"): {"unit": "株", "unitArea": 5, "price": 14152},
    ("棍棒椰子", "7公尺以上未滿8公尺"): {"unit": "株", "unitArea": 5, "price": 9434},
    ("棍棒椰子", "6公尺以上未滿7公尺"): {"unit": "株", "unitArea": 5, "price": 6272},
    ("棍棒椰子", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 5, "price": 4186},
    ("棍棒椰子", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 5, "price": 3588},
    ("棍棒椰子", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 5, "price": 2990},
    ("棍棒椰子", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 5, "price": 2392},
    ("棍棒椰子", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.5, "price": 1037},
    ("棍棒椰子", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.5, "price": 279},
    ("棍棒椰子", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 40},
    ("大王椰子", "10公尺以上"): {"unit": "株", "unitArea": 5, "price": 25034},
    ("大王椰子", "9公尺以上未滿10公尺"): {"unit": "株", "unitArea": 5, "price": 16690},
    ("大王椰子", "8公尺以上未滿9公尺"): {"unit": "株", "unitArea": 5, "price": 11122},
    ("大王椰子", "7公尺以上未滿8公尺"): {"unit": "株", "unitArea": 5, "price": 7415},
    ("大王椰子", "6公尺以上未滿7公尺"): {"unit": "株", "unitArea": 5, "price": 4943},
    ("大王椰子", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 5, "price": 3296},
    ("大王椰子", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 5, "price": 2392},
    ("大王椰子", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 5, "price": 1595},
    ("大王椰子", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 5, "price": 997},
    ("大王椰子", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.5, "price": 438},
    ("大王椰子", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.5, "price": 172},
    ("大王椰子", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 53},
    ("羅比親王海棗", "10公尺以上"): {"unit": "株", "unitArea": 5, "price": 25034},
    ("羅比親王海棗", "9公尺以上未滿10公尺"): {"unit": "株", "unitArea": 5, "price": 16690},
    ("羅比親王海棗", "8公尺以上未滿9公尺"): {"unit": "株", "unitArea": 5, "price": 11122},
    ("羅比親王海棗", "7公尺以上未滿8公尺"): {"unit": "株", "unitArea": 5, "price": 7415},
    ("羅比親王海棗", "6公尺以上未滿7公尺"): {"unit": "株", "unitArea": 5, "price": 4934},
    ("羅比親王海棗", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 5, "price": 3296},
    ("羅比親王海棗", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 5, "price": 2392},
    ("羅比親王海棗", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 5, "price": 1595},
    ("羅比親王海棗", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 5, "price": 997},
    ("羅比親王海棗", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.5, "price": 438},
    ("羅比親王海棗", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.5, "price": 172},
    ("羅比親王海棗", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 53},
    ("蒲葵", "10公尺以上"): {"unit": "株", "unitArea": 5, "price": 12118},
    ("蒲葵", "9公尺以上未滿10公尺"): {"unit": "株", "unitArea": 5, "price": 8212},
    ("蒲葵", "8公尺以上未滿9公尺"): {"unit": "株", "unitArea": 5, "price": 5382},
    ("蒲葵", "7公尺以上未滿8公尺"): {"unit": "株", "unitArea": 5, "price": 3588},
    ("蒲葵", "6公尺以上未滿7公尺"): {"unit": "株", "unitArea": 5, "price": 2392},
    ("蒲葵", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 5, "price": 1595},
    ("蒲葵", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 5, "price": 1396},
    ("蒲葵", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 5, "price": 1196},
    ("蒲葵", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 5, "price": 704},
    ("蒲葵", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.5, "price": 305},
    ("蒲葵", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.5, "price": 107},
    ("蒲葵", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 40},
    ("台灣海棗", "10公尺以上"): {"unit": "株", "unitArea": 5, "price": 28956},
    ("台灣海棗", "9公尺以上未滿10公尺"): {"unit": "株", "unitArea": 5, "price": 19304},
    ("台灣海棗", "8公尺以上未滿9公尺"): {"unit": "株", "unitArea": 5, "price": 12865},
    ("台灣海棗", "7公尺以上未滿8公尺"): {"unit": "株", "unitArea": 5, "price": 8577},
    ("台灣海棗", "6公尺以上未滿7公尺"): {"unit": "株", "unitArea": 5, "price": 5714},
    ("台灣海棗", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 5, "price": 3805},
    ("台灣海棗", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 5, "price": 3262},
    ("台灣海棗", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 5, "price": 2718},
    ("台灣海棗", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 5, "price": 2174},
    ("台灣海棗", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.5, "price": 942},
    ("台灣海棗", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.5, "price": 254},
    ("台灣海棗", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 36},
    ("紅椰子", "10公尺以上"): {"unit": "欉", "unitArea": 5, "price": 11777},
    ("紅椰子", "9公尺以上未滿10公尺"): {"unit": "欉", "unitArea": 5, "price": 7981},
    ("紅椰子", "8公尺以上未滿9公尺"): {"unit": "欉", "unitArea": 5, "price": 5231},
    ("紅椰子", "7公尺以上未滿8公尺"): {"unit": "欉", "unitArea": 5, "price": 3487},
    ("紅椰子", "6公尺以上未滿7公尺"): {"unit": "欉", "unitArea": 5, "price": 2324},
    ("紅椰子", "5公尺以上未滿6公尺"): {"unit": "欉", "unitArea": 5, "price": 1550},
    ("紅椰子", "4公尺以上未滿5公尺"): {"unit": "欉", "unitArea": 5, "price": 1356},
    ("紅椰子", "3公尺以上未滿4公尺"): {"unit": "欉", "unitArea": 5, "price": 1162},
    ("紅椰子", "2公尺以上未滿3公尺"): {"unit": "欉", "unitArea": 5, "price": 684},
    ("紅椰子", "1公尺以上未滿2公尺"): {"unit": "欉", "unitArea": 2.5, "price": 297},
    ("紅椰子", "0.5公尺以上未滿1公尺"): {"unit": "欉", "unitArea": 2.5, "price": 104},
    ("紅椰子", "未滿0.5公尺"): {"unit": "欉", "unitArea": 2.5, "price": 38},
    ("華盛頓椰子", "10公尺以上"): {"unit": "株", "unitArea": 5, "price": 22759},
    ("華盛頓椰子", "9公尺以上未滿10公尺"): {"unit": "株", "unitArea": 5, "price": 15172},
    ("華盛頓椰子", "8公尺以上未滿9公尺"): {"unit": "株", "unitArea": 5, "price": 10111},
    ("華盛頓椰子", "7公尺以上未滿8公尺"): {"unit": "株", "unitArea": 5, "price": 6741},
    ("華盛頓椰子", "6公尺以上未滿7公尺"): {"unit": "株", "unitArea": 5, "price": 4494},
    ("華盛頓椰子", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 5, "price": 2996},
    ("華盛頓椰子", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 5, "price": 2174},
    ("華盛頓椰子", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 5, "price": 1450},
    ("華盛頓椰子", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 5, "price": 906},
    ("華盛頓椰子", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.5, "price": 399},
    ("華盛頓椰子", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.5, "price": 157},
    ("華盛頓椰子", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 48},
    ("亞歷山大椰子", "10公尺以上"): {"unit": "株", "unitArea": 5, "price": 22759},
    ("亞歷山大椰子", "9公尺以上未滿10公尺"): {"unit": "株", "unitArea": 5, "price": 15172},
    ("亞歷山大椰子", "8公尺以上未滿9公尺"): {"unit": "株", "unitArea": 5, "price": 10111},
    ("亞歷山大椰子", "7公尺以上未滿8公尺"): {"unit": "株", "unitArea": 5, "price": 6741},
    ("亞歷山大椰子", "6公尺以上未滿7公尺"): {"unit": "株", "unitArea": 5, "price": 4494},
    ("亞歷山大椰子", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 5, "price": 2996},
    ("亞歷山大椰子", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 5, "price": 2174},
    ("亞歷山大椰子", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 5, "price": 1450},
    ("亞歷山大椰子", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 5, "price": 906},
    ("亞歷山大椰子", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.5, "price": 399},
    ("亞歷山大椰子", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.5, "price": 157},
    ("亞歷山大椰子", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 48},
    ("扁椰子", "10公尺以上"): {"unit": "欉", "unitArea": 5, "price": 28140},
    ("扁椰子", "9公尺以上未滿10公尺"): {"unit": "欉", "unitArea": 5, "price": 18760},
    ("扁椰子", "8公尺以上未滿9公尺"): {"unit": "欉", "unitArea": 5, "price": 12503},
    ("扁椰子", "7公尺以上未滿8公尺"): {"unit": "欉", "unitArea": 5, "price": 8335},
    ("扁椰子", "6公尺以上未滿7公尺"): {"unit": "欉", "unitArea": 5, "price": 5553},
    ("扁椰子", "5公尺以上未滿6公尺"): {"unit": "欉", "unitArea": 5, "price": 3099},
    ("扁椰子", "4公尺以上未滿5公尺"): {"unit": "欉", "unitArea": 5, "price": 2818},
    ("扁椰子", "3公尺以上未滿4公尺"): {"unit": "欉", "unitArea": 5, "price": 2641},
    ("扁椰子", "2公尺以上未滿3公尺"): {"unit": "欉", "unitArea": 5, "price": 2113},
    ("扁椰子", "1公尺以上未滿2公尺"): {"unit": "欉", "unitArea": 2.5, "price": 916},
    ("扁椰子", "0.5公尺以上未滿1公尺"): {"unit": "欉", "unitArea": 2.5, "price": 247},
    ("扁椰子", "未滿0.5公尺"): {"unit": "欉", "unitArea": 2.5, "price": 59},
    ("細射葉椰子", "10公尺以上"): {"unit": "株", "unitArea": 5, "price": 22118},
    ("細射葉椰子", "9公尺以上未滿10公尺"): {"unit": "株", "unitArea": 5, "price": 14745},
    ("細射葉椰子", "8公尺以上未滿9公尺"): {"unit": "株", "unitArea": 5, "price": 9826},
    ("細射葉椰子", "7公尺以上未滿8公尺"): {"unit": "株", "unitArea": 5, "price": 6551},
    ("細射葉椰子", "6公尺以上未滿7公尺"): {"unit": "株", "unitArea": 5, "price": 4367},
    ("細射葉椰子", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 5, "price": 3698},
    ("細射葉椰子", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 5, "price": 2113},
    ("細射葉椰子", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 5, "price": 1409},
    ("細射葉椰子", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 5, "price": 880},
    ("細射葉椰子", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.5, "price": 387},
    ("細射葉椰子", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.5, "price": 153},
    ("細射葉椰子", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 47},
    ("三角椰子", "10公尺以上"): {"unit": "株", "unitArea": 5, "price": 26006},
    ("三角椰子", "9公尺以上未滿10公尺"): {"unit": "株", "unitArea": 5, "price": 14745},
    ("三角椰子", "8公尺以上未滿9公尺"): {"unit": "株", "unitArea": 5, "price": 9826},
    ("三角椰子", "7公尺以上未滿8公尺"): {"unit": "株", "unitArea": 5, "price": 8335},
    ("三角椰子", "6公尺以上未滿7公尺"): {"unit": "株", "unitArea": 5, "price": 5541},
    ("三角椰子", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 5, "price": 3698},
    ("三角椰子", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 5, "price": 3170},
    ("三角椰子", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 5, "price": 2641},
    ("三角椰子", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 5, "price": 1948},
    ("三角椰子", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.5, "price": 916},
    ("三角椰子", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.5, "price": 153},
    ("三角椰子", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 47},
    ("一般觀賞椰子", "10公尺以上"): {"unit": "株", "unitArea": 5, "price": 11295},
    ("一般觀賞椰子", "9公尺以上未滿10公尺"): {"unit": "株", "unitArea": 5, "price": 9966},
    ("一般觀賞椰子", "8公尺以上未滿9公尺"): {"unit": "株", "unitArea": 5, "price": 8637},
    ("一般觀賞椰子", "7公尺以上未滿8公尺"): {"unit": "株", "unitArea": 5, "price": 7415},
    ("一般觀賞椰子", "6公尺以上未滿7公尺"): {"unit": "株", "unitArea": 5, "price": 4943},
    ("一般觀賞椰子", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 5, "price": 3296},
    ("一般觀賞椰子", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 5, "price": 2392},
    ("一般觀賞椰子", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 5, "price": 1595},
    ("一般觀賞椰子", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 5, "price": 997},
    ("一般觀賞椰子", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.5, "price": 438},
    ("一般觀賞椰子", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.5, "price": 172},
    ("一般觀賞椰子", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 53},
    ("黑松", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 30562},
    ("黑松", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 23587},
    ("黑松", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 18470},
    ("黑松", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 12092},
    ("黑松", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6644},
    ("黑松", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 3788},
    ("黑松", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 2259},
    ("黑松", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 1130},
    ("黑松", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 399},
    ("黑松", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 67},
    ("濕地松", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 24450},
    ("濕地松", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 18869},
    ("濕地松", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 14750},
    ("濕地松", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 9567},
    ("濕地松", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 5315},
    ("濕地松", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2923},
    ("濕地松", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1808},
    ("濕地松", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 904},
    ("濕地松", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 318},
    ("濕地松", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 67},
    ("玉蘭花", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 22589},
    ("玉蘭花", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 17407},
    ("玉蘭花", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 13819},
    ("玉蘭花", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 9036},
    ("玉蘭花", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4984},
    ("玉蘭花", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2219},
    ("玉蘭花", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 930},
    ("玉蘭花", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 532},
    ("玉蘭花", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 133},
    ("玉蘭花", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 67},
    ("洋玉蘭", "35公分以上"): {"unit": "株", "unitArea": 6.67, "price": 30562},
    ("洋玉蘭", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 6.67, "price": 23587},
    ("洋玉蘭", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 6.67, "price": 18470},
    ("洋玉蘭", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 6.67, "price": 12092},
    ("洋玉蘭", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 6.67, "price": 6644},
    ("洋玉蘭", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 6.67, "price": 3788},
    ("洋玉蘭", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 6.67, "price": 2259},
    ("洋玉蘭", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 1130},
    ("洋玉蘭", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 399},
    ("洋玉蘭", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 133},
    ("大葉桉油加利", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 19932},
    ("大葉桉油加利", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 13892},
    ("大葉桉油加利", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 10389},
    ("大葉桉油加利", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 6886},
    ("大葉桉油加利", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 3866},
    ("大葉桉油加利", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1752},
    ("大葉桉油加利", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 701},
    ("大葉桉油加利", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 193},
    ("大葉桉油加利", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 60},
    ("大葉桉油加利", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 24},
    ("印度橡膠樹", "35公分以上"): {"unit": "株", "unitArea": 6.67, "price": 19932},
    ("印度橡膠樹", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 6.67, "price": 13892},
    ("印度橡膠樹", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 6.67, "price": 10389},
    ("印度橡膠樹", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 6.67, "price": 6886},
    ("印度橡膠樹", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 6.67, "price": 3866},
    ("印度橡膠樹", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 6.67, "price": 1752},
    ("印度橡膠樹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 6.67, "price": 701},
    ("印度橡膠樹", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 181},
    ("印度橡膠樹", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 60},
    ("印度橡膠樹", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 24},
    ("羊蹄甲", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 21925},
    ("羊蹄甲", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 15281},
    ("羊蹄甲", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 11428},
    ("羊蹄甲", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 7574},
    ("羊蹄甲", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4252},
    ("羊蹄甲", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1927},
    ("羊蹄甲", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 771},
    ("羊蹄甲", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 53},
    ("羊蹄甲", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 26},
    ("羊蹄甲", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 13},
    ("鳳凰木", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 21925},
    ("鳳凰木", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 15281},
    ("鳳凰木", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 11428},
    ("鳳凰木", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 7574},
    ("鳳凰木", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4252},
    ("鳳凰木", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1794},
    ("鳳凰木", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 599},
    ("鳳凰木", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 213},
    ("鳳凰木", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 53},
    ("鳳凰木", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 13},
    ("茄冬", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 22589},
    ("茄冬", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 17407},
    ("茄冬", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 13819},
    ("茄冬", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 9036},
    ("茄冬", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4984},
    ("茄冬", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2219},
    ("茄冬", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 930},
    ("茄冬", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 120},
    ("茄冬", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 49},
    ("茄冬", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 13},
    ("印度素馨(緬梔)", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 27830},
    ("印度素馨(緬梔)", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 21478},
    ("印度素馨(緬梔)", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 16819},
    ("印度素馨(緬梔)", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 11011},
    ("印度素馨(緬梔)", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6050},
    ("印度素馨(緬梔)", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2602},
    ("印度素馨(緬梔)", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1089},
    ("印度素馨(緬梔)", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 484},
    ("印度素馨(緬梔)", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 121},
    ("印度素馨(緬梔)", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 36},
    ("白千層", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 21925},
    ("白千層", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 15281},
    ("白千層", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 11428},
    ("白千層", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 7574},
    ("白千層", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4252},
    ("白千層", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1927},
    ("白千層", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 771},
    ("白千層", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 67},
    ("白千層", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 40},
    ("白千層", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 13},
    ("肯氏南洋杉", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 30562},
    ("肯氏南洋杉", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 23587},
    ("肯氏南洋杉", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 18470},
    ("肯氏南洋杉", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 12092},
    ("肯氏南洋杉", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6644},
    ("肯氏南洋杉", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 3788},
    ("肯氏南洋杉", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 2259},
    ("肯氏南洋杉", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 1130},
    ("肯氏南洋杉", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 318},
    ("肯氏南洋杉", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 67},
    ("細葉南洋杉", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 24450},
    ("細葉南洋杉", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 18869},
    ("細葉南洋杉", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 14750},
    ("細葉南洋杉", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 9567},
    ("細葉南洋杉", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 5315},
    ("細葉南洋杉", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2923},
    ("細葉南洋杉", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1808},
    ("細葉南洋杉", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 904},
    ("細葉南洋杉", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 266},
    ("細葉南洋杉", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 67},
    ("榕樹", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 19932},
    ("榕樹", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 13892},
    ("榕樹", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 10389},
    ("榕樹", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 6886},
    ("榕樹", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 3866},
    ("榕樹", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1752},
    ("榕樹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 701},
    ("榕樹", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 181},
    ("榕樹", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 60},
    ("榕樹", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 24},
    ("鳥榕", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 19932},
    ("鳥榕", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 13892},
    ("鳥榕", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 10389},
    ("鳥榕", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 6886},
    ("鳥榕", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 3866},
    ("鳥榕", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1631},
    ("鳥榕", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 544},
    ("鳥榕", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 121},
    ("鳥榕", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 48},
    ("鳥榕", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 12},
    ("雀榕", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 19932},
    ("雀榕", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 13892},
    ("雀榕", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 10389},
    ("雀榕", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 6886},
    ("雀榕", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 3866},
    ("雀榕", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1631},
    ("雀榕", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 544},
    ("雀榕", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 121},
    ("雀榕", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 48},
    ("雀榕", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 12},
    ("紅千層", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 22589},
    ("紅千層", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 17407},
    ("紅千層", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 13819},
    ("紅千層", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 9036},
    ("紅千層", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4984},
    ("紅千層", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2219},
    ("紅千層", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 930},
    ("紅千層", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 266},
    ("紅千層", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 93},
    ("紅千層", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 40},
    ("菩提樹", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 19932},
    ("菩提樹", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 13892},
    ("菩提樹", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 10389},
    ("菩提樹", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 6886},
    ("菩提樹", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 3866},
    ("菩提樹", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1631},
    ("菩提樹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 544},
    ("菩提樹", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 193},
    ("菩提樹", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 60},
    ("菩提樹", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 24},
    ("山黃麻", "35公分以上"): {"unit": "株", "unitArea": 10, "price": 11150},
    ("山黃麻", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 10, "price": 9650},
    ("山黃麻", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 10, "price": 6460},
    ("山黃麻", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 10, "price": 4270},
    ("山黃麻", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 10, "price": 2520},
    ("山黃麻", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 10, "price": 1485},
    ("山黃麻", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 10, "price": 495},
    ("山黃麻", "1.5公尺以上"): {"unit": "株", "unitArea": 5, "price": 110},
    ("山黃麻", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 5, "price": 33},
    ("山黃麻", "未滿0.5公尺"): {"unit": "株", "unitArea": 5, "price": 22},
    ("血桐", "35公分以上"): {"unit": "株", "unitArea": 10, "price": 11150},
    ("血桐", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 10, "price": 9650},
    ("血桐", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 10, "price": 6460},
    ("血桐", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 10, "price": 4270},
    ("血桐", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 10, "price": 2520},
    ("血桐", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 10, "price": 1485},
    ("血桐", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 10, "price": 495},
    ("血桐", "1.5公尺以上"): {"unit": "株", "unitArea": 5, "price": 110},
    ("血桐", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 5, "price": 33},
    ("血桐", "未滿0.5公尺"): {"unit": "株", "unitArea": 5, "price": 22},
    ("構樹", "35公分以上"): {"unit": "株", "unitArea": 10, "price": 11150},
    ("構樹", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 10, "price": 9650},
    ("構樹", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 10, "price": 6460},
    ("構樹", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 10, "price": 4270},
    ("構樹", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 10, "price": 2520},
    ("構樹", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 10, "price": 1485},
    ("構樹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 10, "price": 495},
    ("構樹", "1.5公尺以上"): {"unit": "株", "unitArea": 5, "price": 110},
    ("構樹", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 5, "price": 33},
    ("構樹", "未滿0.5公尺"): {"unit": "株", "unitArea": 5, "price": 22},
    ("虫屎", "35公分以上"): {"unit": "株", "unitArea": 10, "price": 11150},
    ("虫屎", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 10, "price": 9650},
    ("虫屎", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 10, "price": 6460},
    ("虫屎", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 10, "price": 4270},
    ("虫屎", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 10, "price": 2520},
    ("虫屎", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 10, "price": 1485},
    ("虫屎", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 10, "price": 495},
    ("虫屎", "1.5公尺以上"): {"unit": "株", "unitArea": 5, "price": 110},
    ("虫屎", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 5, "price": 33},
    ("虫屎", "未滿0.5公尺"): {"unit": "株", "unitArea": 5, "price": 22},
    ("麵包樹", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 20536},
    ("麵包樹", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 15825},
    ("麵包樹", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 12563},
    ("麵包樹", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 8214},
    ("麵包樹", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4530},
    ("麵包樹", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2017},
    ("麵包樹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 846},
    ("麵包樹", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 471},
    ("麵包樹", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 157},
    ("麵包樹", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 60},
    ("黃槐", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 21925},
    ("黃槐", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 15281},
    ("黃槐", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 11428},
    ("黃槐", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 7574},
    ("黃槐", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4252},
    ("黃槐", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1794},
    ("黃槐", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 599},
    ("黃槐", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 438},
    ("黃槐", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 146},
    ("黃槐", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 53},
    ("樟樹", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 22859},
    ("樟樹", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 17407},
    ("樟樹", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 13819},
    ("樟樹", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 9036},
    ("樟樹", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4984},
    ("樟樹", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2219},
    ("樟樹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 930},
    ("樟樹", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 266},
    ("樟樹", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 67},
    ("樟樹", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 26},
    ("台灣欒樹", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 22589},
    ("台灣欒樹", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 17407},
    ("台灣欒樹", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 13819},
    ("台灣欒樹", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 9036},
    ("台灣欒樹", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4984},
    ("台灣欒樹", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2219},
    ("台灣欒樹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 930},
    ("台灣欒樹", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 266},
    ("台灣欒樹", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 67},
    ("台灣欒樹", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 26},
    ("櫻花", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 30562},
    ("櫻花", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 23587},
    ("櫻花", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 18470},
    ("櫻花", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 12092},
    ("櫻花", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6644},
    ("櫻花", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2857},
    ("櫻花", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1727},
    ("櫻花", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 612},
    ("櫻花", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 172},
    ("櫻花", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 67},
    ("梅花", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 30562},
    ("梅花", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 23587},
    ("梅花", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 18470},
    ("梅花", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 12092},
    ("梅花", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6644},
    ("梅花", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2857},
    ("梅花", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1727},
    ("梅花", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 512},
    ("梅花", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 172},
    ("梅花", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 67},
    ("杏花", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 30562},
    ("杏花", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 23587},
    ("杏花", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 18470},
    ("杏花", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 12092},
    ("杏花", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6644},
    ("杏花", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2857},
    ("杏花", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1727},
    ("杏花", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 612},
    ("杏花", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 172},
    ("杏花", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 67},
    ("木棉", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 11165},
    ("木棉", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 9515},
    ("木棉", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 7106},
    ("木棉", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 4697},
    ("木棉", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 2772},
    ("木棉", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1634},
    ("木棉", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 545},
    ("木棉", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 194},
    ("木棉", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 48},
    ("木棉", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 12},
    ("九芎", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 21925},
    ("九芎", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 15281},
    ("九芎", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 11428},
    ("九芎", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 7574},
    ("九芎", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4252},
    ("九芎", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1794},
    ("九芎", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 599},
    ("九芎", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 213},
    ("九芎", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 93},
    ("九芎", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 40},
    ("紫薇", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 21925},
    ("紫薇", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 15281},
    ("紫薇", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 11428},
    ("紫薇", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 7574},
    ("紫薇", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4252},
    ("紫薇", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1794},
    ("紫薇", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 599},
    ("紫薇", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 213},
    ("紫薇", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 93},
    ("紫薇", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 40},
    ("楓香", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 22589},
    ("楓香", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 17407},
    ("楓香", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 13819},
    ("楓香", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 9036},
    ("楓香", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4984},
    ("楓香", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2219},
    ("楓香", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 930},
    ("楓香", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 266},
    ("楓香", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 93},
    ("楓香", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 40},
    ("槭樹", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 22589},
    ("槭樹", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 17407},
    ("槭樹", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 13819},
    ("槭樹", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 9036},
    ("槭樹", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4984},
    ("槭樹", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2219},
    ("槭樹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 930},
    ("槭樹", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 266},
    ("槭樹", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 93},
    ("槭樹", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 40},
    ("瓶刷樹", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 22589},
    ("瓶刷樹", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 17407},
    ("瓶刷樹", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 13819},
    ("瓶刷樹", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 9036},
    ("瓶刷樹", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4984},
    ("瓶刷樹", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2219},
    ("瓶刷樹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 930},
    ("瓶刷樹", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 266},
    ("瓶刷樹", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 93},
    ("瓶刷樹", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 40},
    ("木麻黃", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 21925},
    ("木麻黃", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 15281},
    ("木麻黃", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 11428},
    ("木麻黃", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 7574},
    ("木麻黃", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4252},
    ("木麻黃", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1794},
    ("木麻黃", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 599},
    ("木麻黃", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 213},
    ("木麻黃", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 53},
    ("木麻黃", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 13},
    ("柳樹", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 19965},
    ("柳樹", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 13915},
    ("柳樹", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 10406},
    ("柳樹", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 6897},
    ("柳樹", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 3872},
    ("柳樹", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1634},
    ("柳樹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 545},
    ("柳樹", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 194},
    ("柳樹", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 48},
    ("柳樹", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 12},
    ("水黃皮", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 30562},
    ("水黃皮", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 23587},
    ("水黃皮", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 18470},
    ("水黃皮", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 12092},
    ("水黃皮", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6644},
    ("水黃皮", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2857},
    ("水黃皮", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1196},
    ("水黃皮", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 612},
    ("水黃皮", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 172},
    ("水黃皮", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 67},
    ("第倫桃", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 30562},
    ("第倫桃", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 23587},
    ("第倫桃", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 18470},
    ("第倫桃", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 12092},
    ("第倫桃", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6644},
    ("第倫桃", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2857},
    ("第倫桃", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1196},
    ("第倫桃", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 612},
    ("第倫桃", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 172},
    ("第倫桃", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 67},
    ("黑板樹", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 19965},
    ("黑板樹", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 13915},
    ("黑板樹", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 10406},
    ("黑板樹", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 6897},
    ("黑板樹", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 3872},
    ("黑板樹", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1634},
    ("黑板樹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 545},
    ("黑板樹", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 194},
    ("黑板樹", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 61},
    ("黑板樹", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 24},
    ("光蠟樹", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 27830},
    ("光蠟樹", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 21478},
    ("光蠟樹", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 16819},
    ("光蠟樹", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 11011},
    ("光蠟樹", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6050},
    ("光蠟樹", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2602},
    ("光蠟樹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1089},
    ("光蠟樹", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 242},
    ("光蠟樹", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 157},
    ("光蠟樹", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 61},
    ("阿勃勒", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 27830},
    ("阿勃勒", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 19525},
    ("阿勃勒", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 15290},
    ("阿勃勒", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 10010},
    ("阿勃勒", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6050},
    ("阿勃勒", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2602},
    ("阿勃勒", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1089},
    ("阿勃勒", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 557},
    ("阿勃勒", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 157},
    ("阿勃勒", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 61},
    ("桃花心木", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 27830},
    ("桃花心木", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 19525},
    ("桃花心木", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 15290},
    ("桃花心木", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 10010},
    ("桃花心木", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6050},
    ("桃花心木", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2602},
    ("桃花心木", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1089},
    ("桃花心木", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 557},
    ("桃花心木", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 157},
    ("桃花心木", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 61},
    ("泡桐", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 21925},
    ("泡桐", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 15281},
    ("泡桐", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 11428},
    ("泡桐", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 7574},
    ("泡桐", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4252},
    ("泡桐", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1794},
    ("泡桐", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 599},
    ("泡桐", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 213},
    ("泡桐", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 53},
    ("泡桐", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 13},
    ("油桐", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 21925},
    ("油桐", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 15281},
    ("油桐", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 11428},
    ("油桐", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 7574},
    ("油桐", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4252},
    ("油桐", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1794},
    ("油桐", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 599},
    ("油桐", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 213},
    ("油桐", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 53},
    ("油桐", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 13},
    ("珊瑚刺桐", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 21925},
    ("珊瑚刺桐", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 15281},
    ("珊瑚刺桐", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 11428},
    ("珊瑚刺桐", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 7574},
    ("珊瑚刺桐", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4252},
    ("珊瑚刺桐", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1794},
    ("珊瑚刺桐", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 599},
    ("珊瑚刺桐", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 213},
    ("珊瑚刺桐", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 53},
    ("珊瑚刺桐", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 13},
    ("福木", "35公分以上"): {"unit": "株", "unitArea": 3.33, "price": 27830},
    ("福木", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 3.33, "price": 21478},
    ("福木", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 3.33, "price": 16819},
    ("福木", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 3.33, "price": 11011},
    ("福木", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 3.33, "price": 6050},
    ("福木", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 3.33, "price": 3449},
    ("福木", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 3.33, "price": 2057},
    ("福木", "1.5公尺以上"): {"unit": "株", "unitArea": 1.67, "price": 809},
    ("福木", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 1.67, "price": 308},
    ("福木", "未滿0.5公尺"): {"unit": "株", "unitArea": 1.67, "price": 61},
    ("厚皮香", "35公分以上"): {"unit": "株", "unitArea": 2.5, "price": 27830},
    ("厚皮香", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 2.5, "price": 23587},
    ("厚皮香", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 2.5, "price": 18470},
    ("厚皮香", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 2.5, "price": 12092},
    ("厚皮香", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 2.5, "price": 6644},
    ("厚皮香", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 2.5, "price": 2857},
    ("厚皮香", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 2.5, "price": 1196},
    ("厚皮香", "1.5公尺以上"): {"unit": "株", "unitArea": 1.25, "price": 266},
    ("厚皮香", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 1.25, "price": 67},
    ("厚皮香", "未滿0.5公尺"): {"unit": "株", "unitArea": 1.25, "price": 26},
    ("雞蛋花", "35公分以上"): {"unit": "株", "unitArea": 2.22, "price": 27784},
    ("雞蛋花", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 2.22, "price": 21442},
    ("雞蛋花", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 2.22, "price": 16791},
    ("雞蛋花", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 2.22, "price": 10993},
    ("雞蛋花", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 2.22, "price": 6040},
    ("雞蛋花", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 2.22, "price": 2597},
    ("雞蛋花", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 2.22, "price": 1087},
    ("雞蛋花", "1.5公尺以上"): {"unit": "株", "unitArea": 1.11, "price": 628},
    ("雞蛋花", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 1.11, "price": 399},
    ("雞蛋花", "未滿0.5公尺"): {"unit": "株", "unitArea": 1.11, "price": 48},
    ("竹柏", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 26848},
    ("竹柏", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 20720},
    ("竹柏", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 16226},
    ("竹柏", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 10623},
    ("竹柏", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 5837},
    ("竹柏", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 3624},
    ("竹柏", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1450},
    ("竹柏", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 278},
    ("竹柏", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 157},
    ("竹柏", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 36},
    ("羅漢松", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 27784},
    ("羅漢松", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 21442},
    ("羅漢松", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 16791},
    ("羅漢松", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 10993},
    ("羅漢松", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6040},
    ("羅漢松", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 3443},
    ("羅漢松", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 2054},
    ("羅漢松", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 1027},
    ("羅漢松", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 290},
    ("羅漢松", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 60},
    ("大花紫薇", "35公分以上"): {"unit": "株", "unitArea": 6.67, "price": 21925},
    ("大花紫薇", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 6.67, "price": 15281},
    ("大花紫薇", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 6.67, "price": 11428},
    ("大花紫薇", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 6.67, "price": 7574},
    ("大花紫薇", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 6.67, "price": 4252},
    ("大花紫薇", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 6.67, "price": 1794},
    ("大花紫薇", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 6.67, "price": 599},
    ("大花紫薇", "1.5公尺以上"): {"unit": "株", "unitArea": 3.33, "price": 216},
    ("大花紫薇", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 93},
    ("大花紫薇", "未滿0.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 40},
    ("大葉山欖", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 29702},
    ("大葉山欖", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 22922},
    ("大葉山欖", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 17950},
    ("大葉山欖", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 11751},
    ("大葉山欖", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6457},
    ("大葉山欖", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2777},
    ("大葉山欖", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1162},
    ("大葉山欖", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 594},
    ("大葉山欖", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 168},
    ("大葉山欖", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 65},
    ("櫸木", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 29702},
    ("櫸木", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 22922},
    ("櫸木", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 17950},
    ("櫸木", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 11751},
    ("櫸木", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6457},
    ("櫸木", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2777},
    ("櫸木", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1162},
    ("櫸木", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 594},
    ("櫸木", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 168},
    ("櫸木", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 65},
    ("毛柿", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 29702},
    ("毛柿", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 22922},
    ("毛柿", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 17950},
    ("毛柿", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 11751},
    ("毛柿", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6457},
    ("毛柿", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2777},
    ("毛柿", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1162},
    ("毛柿", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 594},
    ("毛柿", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 168},
    ("毛柿", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 65},
    ("烏心石", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 29702},
    ("烏心石", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 22922},
    ("烏心石", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 17950},
    ("烏心石", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 11751},
    ("烏心石", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6457},
    ("烏心石", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2777},
    ("烏心石", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1162},
    ("烏心石", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 594},
    ("烏心石", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 168},
    ("烏心石", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 65},
    ("牛樟", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 29702},
    ("牛樟", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 22922},
    ("牛樟", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 17950},
    ("牛樟", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 11751},
    ("牛樟", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6457},
    ("牛樟", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2777},
    ("牛樟", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1162},
    ("牛樟", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 594},
    ("牛樟", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 168},
    ("牛樟", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 65},
    ("瓊崖海棠", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 29702},
    ("瓊崖海棠", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 22922},
    ("瓊崖海棠", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 17950},
    ("瓊崖海棠", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 11751},
    ("瓊崖海棠", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6457},
    ("瓊崖海棠", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2777},
    ("瓊崖海棠", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1162},
    ("瓊崖海棠", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 594},
    ("瓊崖海棠", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 168},
    ("瓊崖海棠", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 65},
    ("印度紫檀", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 29702},
    ("印度紫檀", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 22922},
    ("印度紫檀", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 17950},
    ("印度紫檀", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 11751},
    ("印度紫檀", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6457},
    ("印度紫檀", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2777},
    ("印度紫檀", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1162},
    ("印度紫檀", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 594},
    ("印度紫檀", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 168},
    ("印度紫檀", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 65},
    ("棋盤腳", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 29702},
    ("棋盤腳", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 22922},
    ("棋盤腳", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 17950},
    ("棋盤腳", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 11751},
    ("棋盤腳", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 6457},
    ("棋盤腳", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2777},
    ("棋盤腳", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1162},
    ("棋盤腳", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 594},
    ("棋盤腳", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 168},
    ("棋盤腳", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 65},
    ("欖仁", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 21953},
    ("欖仁", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 16917},
    ("欖仁", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 13430},
    ("欖仁", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 8781},
    ("欖仁", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4843},
    ("欖仁", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2157},
    ("欖仁", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 904},
    ("欖仁", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 116},
    ("欖仁", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 65},
    ("欖仁", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 28},
    ("苦楝", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 21953},
    ("苦楝", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 16917},
    ("苦楝", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 13430},
    ("苦楝", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 8781},
    ("苦楝", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4843},
    ("苦楝", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2157},
    ("苦楝", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 904},
    ("苦楝", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 504},
    ("苦楝", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 168},
    ("苦楝", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 65},
    ("無患子", "35公分以上"): {"unit": "株", "unitArea": 6.67, "price": 21953},
    ("無患子", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 6.67, "price": 16917},
    ("無患子", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 6.67, "price": 13430},
    ("無患子", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 6.67, "price": 8781},
    ("無患子", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 6.67, "price": 4843},
    ("無患子", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 6.67, "price": 2157},
    ("無患子", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 6.67, "price": 904},
    ("無患子", "1.5公尺以上"): {"unit": "株", "unitArea": 3.33, "price": 116},
    ("無患子", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 65},
    ("無患子", "未滿0.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 28},
    ("相思樹", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 21953},
    ("相思樹", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 16917},
    ("相思樹", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 13430},
    ("相思樹", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 8781},
    ("相思樹", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4843},
    ("相思樹", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2157},
    ("相思樹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 904},
    ("相思樹", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 504},
    ("相思樹", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 168},
    ("相思樹", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 65},
    ("台灣海桐", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 16612},
    ("台灣海桐", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 14851},
    ("台灣海桐", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 11106},
    ("台灣海桐", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 7361},
    ("台灣海桐", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4132},
    ("台灣海桐", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1744},
    ("台灣海桐", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 582},
    ("台灣海桐", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 207},
    ("台灣海桐", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 51},
    ("台灣海桐", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 18},
    ("黃槿", "35公分以上"): {"unit": "株", "unitArea": 6.67, "price": 15565},
    ("黃槿", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 6.67, "price": 13915},
    ("黃槿", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 6.67, "price": 10406},
    ("黃槿", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 6.67, "price": 6897},
    ("黃槿", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 6.67, "price": 3872},
    ("黃槿", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 6.67, "price": 1634},
    ("黃槿", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 6.67, "price": 545},
    ("黃槿", "1.5公尺以上"): {"unit": "株", "unitArea": 3.33, "price": 194},
    ("黃槿", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 48},
    ("黃槿", "未滿0.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 17},
    ("藍花盈", "35公分以上"): {"unit": "株", "unitArea": 6.67, "price": 21953},
    ("藍花盈", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 6.67, "price": 16917},
    ("藍花盈", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 6.67, "price": 13430},
    ("藍花盈", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 6.67, "price": 8781},
    ("藍花盈", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 6.67, "price": 4843},
    ("藍花盈", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 6.67, "price": 2157},
    ("藍花盈", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 6.67, "price": 904},
    ("藍花盈", "1.5公尺以上"): {"unit": "株", "unitArea": 3.33, "price": 504},
    ("藍花盈", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 168},
    ("藍花盈", "未滿0.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 65},
    ("鐵刀木", "35公分以上"): {"unit": "株", "unitArea": 6.67, "price": 16612},
    ("鐵刀木", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 6.67, "price": 14851},
    ("鐵刀木", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 6.67, "price": 11106},
    ("鐵刀木", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 6.67, "price": 7361},
    ("鐵刀木", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 6.67, "price": 4132},
    ("鐵刀木", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 6.67, "price": 1744},
    ("鐵刀木", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 6.67, "price": 582},
    ("鐵刀木", "1.5公尺以上"): {"unit": "株", "unitArea": 3.33, "price": 207},
    ("鐵刀木", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 51},
    ("鐵刀木", "未滿0.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 18},
    ("火焰木", "35公分以上"): {"unit": "株", "unitArea": 6.67, "price": 18150},
    ("火焰木", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 6.67, "price": 12650},
    ("火焰木", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 6.67, "price": 9460},
    ("火焰木", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 6.67, "price": 6270},
    ("火焰木", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 6.67, "price": 3520},
    ("火焰木", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 6.67, "price": 1485},
    ("火焰木", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 6.67, "price": 495},
    ("火焰木", "1.5公尺以上"): {"unit": "株", "unitArea": 3.33, "price": 176},
    ("火焰木", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 44},
    ("火焰木", "未滿0.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 15},
    ("小葉欖仁", "35公分以上"): {"unit": "株", "unitArea": 6.67, "price": 21953},
    ("小葉欖仁", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 6.67, "price": 19917},
    ("小葉欖仁", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 6.67, "price": 13430},
    ("小葉欖仁", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 6.67, "price": 8781},
    ("小葉欖仁", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 6.67, "price": 4843},
    ("小葉欖仁", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 6.67, "price": 2157},
    ("小葉欖仁", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 6.67, "price": 904},
    ("小葉欖仁", "1.5公尺以上"): {"unit": "株", "unitArea": 3.33, "price": 116},
    ("小葉欖仁", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 65},
    ("小葉欖仁", "未滿0.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 28},
    ("美人樹", "35公分以上"): {"unit": "株", "unitArea": 6.67, "price": 14909},
    ("美人樹", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 6.67, "price": 12209},
    ("美人樹", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 6.67, "price": 9908},
    ("美人樹", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 6.67, "price": 6433},
    ("美人樹", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 6.67, "price": 3757},
    ("美人樹", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 6.67, "price": 2157},
    ("美人樹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 6.67, "price": 904},
    ("美人樹", "1.5公尺以上"): {"unit": "株", "unitArea": 3.33, "price": 116},
    ("美人樹", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 65},
    ("美人樹", "未滿0.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 28},
    ("肉桂", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 21953},
    ("肉桂", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 16917},
    ("肉桂", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 13430},
    ("肉桂", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 8781},
    ("肉桂", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4843},
    ("肉桂", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2157},
    ("肉桂", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 904},
    ("肉桂", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 116},
    ("肉桂", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 65},
    ("肉桂", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 28},
    ("烏桕(白桕)", "35公分以上"): {"unit": "株", "unitArea": 6.67, "price": 10214},
    ("烏桕(白桕)", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 6.67, "price": 8699},
    ("烏桕(白桕)", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 6.67, "price": 6386},
    ("烏桕(白桕)", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 6.67, "price": 4085},
    ("烏桕(白桕)", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 6.67, "price": 2495},
    ("烏桕(白桕)", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 6.67, "price": 2157},
    ("烏桕(白桕)", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 6.67, "price": 904},
    ("烏桕(白桕)", "1.5公尺以上"): {"unit": "株", "unitArea": 3.33, "price": 504},
    ("烏桕(白桕)", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 168},
    ("烏桕(白桕)", "未滿0.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 65},
    ("杜英", "35公分以上"): {"unit": "株", "unitArea": 6.67, "price": 21308},
    ("杜英", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 6.67, "price": 14851},
    ("杜英", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 6.67, "price": 11106},
    ("杜英", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 6.67, "price": 7361},
    ("杜英", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 6.67, "price": 4132},
    ("杜英", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 6.67, "price": 1744},
    ("杜英", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 6.67, "price": 582},
    ("杜英", "1.5公尺以上"): {"unit": "株", "unitArea": 3.33, "price": 207},
    ("杜英", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 51},
    ("杜英", "未滿0.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 28},
    ("過山香", "35公分以上"): {"unit": "株", "unitArea": 6.67, "price": 21308},
    ("過山香", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 6.67, "price": 14851},
    ("過山香", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 6.67, "price": 11106},
    ("過山香", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 6.67, "price": 7361},
    ("過山香", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 6.67, "price": 4132},
    ("過山香", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 6.67, "price": 1744},
    ("過山香", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 6.67, "price": 582},
    ("過山香", "1.5公尺以上"): {"unit": "株", "unitArea": 3.33, "price": 207},
    ("過山香", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 51},
    ("過山香", "未滿0.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 28},
    ("臺灣赤楠", "35公分以上"): {"unit": "株", "unitArea": 6.67, "price": 19965},
    ("臺灣赤楠", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 6.67, "price": 13915},
    ("臺灣赤楠", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 6.67, "price": 10406},
    ("臺灣赤楠", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 6.67, "price": 6897},
    ("臺灣赤楠", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 6.67, "price": 3872},
    ("臺灣赤楠", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 6.67, "price": 1634},
    ("臺灣赤楠", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 6.67, "price": 545},
    ("臺灣赤楠", "1.5公尺以上"): {"unit": "株", "unitArea": 3.33, "price": 194},
    ("臺灣赤楠", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 61},
    ("臺灣赤楠", "未滿0.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 36},
    ("鐵冬青", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 21308},
    ("鐵冬青", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 14851},
    ("鐵冬青", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 11106},
    ("鐵冬青", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 7361},
    ("鐵冬青", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4132},
    ("鐵冬青", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1744},
    ("鐵冬青", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 582},
    ("鐵冬青", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 207},
    ("鐵冬青", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 65},
    ("鐵冬青", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 38},
    ("紅柴", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 21308},
    ("紅柴", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 14851},
    ("紅柴", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 11106},
    ("紅柴", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 7361},
    ("紅柴", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4132},
    ("紅柴", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1744},
    ("紅柴", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 582},
    ("紅柴", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 207},
    ("紅柴", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 51},
    ("紅柴", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 28},
    ("黃連木", "35公分以上"): {"unit": "株", "unitArea": 6.67, "price": 21953},
    ("黃連木", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 6.67, "price": 19917},
    ("黃連木", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 6.67, "price": 13430},
    ("黃連木", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 6.67, "price": 8781},
    ("黃連木", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 6.67, "price": 4843},
    ("黃連木", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 6.67, "price": 2157},
    ("黃連木", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 6.67, "price": 904},
    ("黃連木", "1.5公尺以上"): {"unit": "株", "unitArea": 3.33, "price": 116},
    ("黃連木", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 65},
    ("黃連木", "未滿0.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 28},
    ("銀樺", "35公分以上"): {"unit": "株", "unitArea": 6.67, "price": 21953},
    ("銀樺", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 6.67, "price": 19917},
    ("銀樺", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 6.67, "price": 13430},
    ("銀樺", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 6.67, "price": 8781},
    ("銀樺", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 6.67, "price": 4843},
    ("銀樺", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 6.67, "price": 2157},
    ("銀樺", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 6.67, "price": 904},
    ("銀樺", "1.5公尺以上"): {"unit": "株", "unitArea": 3.33, "price": 504},
    ("銀樺", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 168},
    ("銀樺", "未滿0.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 65},
    ("橄欖樹", "35公分以上"): {"unit": "株", "unitArea": 6.67, "price": 21953},
    ("橄欖樹", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 6.67, "price": 19917},
    ("橄欖樹", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 6.67, "price": 13430},
    ("橄欖樹", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 6.67, "price": 8781},
    ("橄欖樹", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 6.67, "price": 4843},
    ("橄欖樹", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 6.67, "price": 2157},
    ("橄欖樹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 6.67, "price": 904},
    ("橄欖樹", "1.5公尺以上"): {"unit": "株", "unitArea": 3.33, "price": 504},
    ("橄欖樹", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 168},
    ("橄欖樹", "未滿0.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 65},
    ("象牙樹", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 33693},
    ("象牙樹", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 20204},
    ("象牙樹", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 16952},
    ("象牙樹", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 11129},
    ("象牙樹", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 7191},
    ("象牙樹", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 3170},
    ("象牙樹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 1291},
    ("象牙樹", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 740},
    ("象牙樹", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 312},
    ("象牙樹", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 65},
    ("波羅蜜", "35公分以上"): {"unit": "株", "unitArea": 6.67, "price": 21953},
    ("波羅蜜", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 6.67, "price": 19917},
    ("波羅蜜", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 6.67, "price": 13430},
    ("波羅蜜", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 6.67, "price": 8781},
    ("波羅蜜", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 6.67, "price": 4843},
    ("波羅蜜", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 6.67, "price": 2157},
    ("波羅蜜", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 6.67, "price": 904},
    ("波羅蜜", "1.5公尺以上"): {"unit": "株", "unitArea": 3.33, "price": 504},
    ("波羅蜜", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 168},
    ("波羅蜜", "未滿0.5公尺"): {"unit": "株", "unitArea": 3.33, "price": 65},
    ("桂竹", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 8.33, "price": 811},
    ("桂竹", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 8.33, "price": 424},
    ("桂竹", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 8.33, "price": 230},
    ("桂竹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 8.33, "price": 176},
    ("桂竹", "1.5公尺以上"): {"unit": "株", "unitArea": 5, "price": 103},
    ("桂竹", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 5, "price": 73},
    ("桂竹", "未滿0.5公尺"): {"unit": "株", "unitArea": 5, "price": 36},
    ("刺竹", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 8.33, "price": 811},
    ("刺竹", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 8.33, "price": 424},
    ("刺竹", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 8.33, "price": 230},
    ("刺竹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 8.33, "price": 176},
    ("刺竹", "1.5公尺以上"): {"unit": "株", "unitArea": 5, "price": 103},
    ("刺竹", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 5, "price": 73},
    ("刺竹", "未滿0.5公尺"): {"unit": "株", "unitArea": 5, "price": 36},
    ("柳樹", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 19965},
    ("柳樹", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 13915},
    ("柳樹", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 10406},
    ("柳樹", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 6897},
    ("柳樹", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 3872},
    ("柳樹", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1634},
    ("柳樹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 545},
    ("柳樹", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 194},
    ("柳樹", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 48},
    ("柳樹", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 12},
    ("刺桐", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 21308},
    ("刺桐", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 14851},
    ("刺桐", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 11106},
    ("刺桐", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 7361},
    ("刺桐", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4132},
    ("刺桐", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 1744},
    ("刺桐", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 582},
    ("刺桐", "1.5公尺以上"): {"unit": "株", "unitArea": 2.5, "price": 207},
    ("刺桐", "0.5公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 51},
    ("刺桐", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 18},
    ("龍柏", "10公尺以上"): {"unit": "株", "unitArea": 4, "price": 14258},
    ("龍柏", "9公尺以上未滿10公尺"): {"unit": "株", "unitArea": 4, "price": 12956},
    ("龍柏", "8公尺以上未滿9公尺"): {"unit": "株", "unitArea": 4, "price": 11627},
    ("龍柏", "7公尺以上未滿8公尺"): {"unit": "株", "unitArea": 4, "price": 10299},
    ("龍柏", "6公尺以上未滿7公尺"): {"unit": "株", "unitArea": 4, "price": 8970},
    ("龍柏", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 4, "price": 5980},
    ("龍柏", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 4, "price": 4385},
    ("龍柏", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 4, "price": 2990},
    ("龍柏", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 4, "price": 1396},
    ("龍柏", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2, "price": 479},
    ("龍柏", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2, "price": 172},
    ("龍柏", "未滿0.5公尺"): {"unit": "株", "unitArea": 2, "price": 40},
    ("萬年柏", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 4, "price": 5980},
    ("萬年柏", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 4, "price": 4186},
    ("萬年柏", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 4, "price": 2790},
    ("萬年柏", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 4, "price": 1396},
    ("萬年柏", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2, "price": 784},
    ("萬年柏", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2, "price": 346},
    ("萬年柏", "未滿0.5公尺"): {"unit": "株", "unitArea": 2, "price": 67},
    ("倒地柏", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 4, "price": 4013},
    ("倒地柏", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 4, "price": 2671},
    ("倒地柏", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 4, "price": 1780},
    ("倒地柏", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 4, "price": 1183},
    ("倒地柏", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2, "price": 784},
    ("倒地柏", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2, "price": 385},
    ("倒地柏", "未滿0.5公尺"): {"unit": "株", "unitArea": 2, "price": 133},
    ("側柏", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 4, "price": 4292},
    ("側柏", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 4, "price": 2857},
    ("側柏", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 4, "price": 1900},
    ("側柏", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 4, "price": 797},
    ("側柏", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2, "price": 305},
    ("側柏", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2, "price": 172},
    ("側柏", "未滿0.5公尺"): {"unit": "株", "unitArea": 2, "price": 40},
    ("黃金扁柏", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 4, "price": 4292},
    ("黃金扁柏", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 4, "price": 2857},
    ("黃金扁柏", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 4, "price": 1900},
    ("黃金扁柏", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 4, "price": 797},
    ("黃金扁柏", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2, "price": 305},
    ("黃金扁柏", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2, "price": 172},
    ("黃金扁柏", "未滿0.5公尺"): {"unit": "株", "unitArea": 2, "price": 40},
    ("塔柏", "10公尺以上"): {"unit": "株", "unitArea": 5, "price": 11334},
    ("塔柏", "9公尺以上未滿10公尺"): {"unit": "株", "unitArea": 5, "price": 10005},
    ("塔柏", "8公尺以上未滿9公尺"): {"unit": "株", "unitArea": 5, "price": 8677},
    ("塔柏", "7公尺以上未滿8公尺"): {"unit": "株", "unitArea": 5, "price": 7348},
    ("塔柏", "6公尺以上未滿7公尺"): {"unit": "株", "unitArea": 5, "price": 6019},
    ("塔柏", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 5, "price": 4013},
    ("塔柏", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 5, "price": 2671},
    ("塔柏", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 5, "price": 1780},
    ("塔柏", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 5, "price": 1183},
    ("塔柏", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.5, "price": 479},
    ("塔柏", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.5, "price": 172},
    ("塔柏", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 40},
    ("圓柏", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 5, "price": 6578},
    ("圓柏", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 5, "price": 4385},
    ("圓柏", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 5, "price": 2990},
    ("圓柏", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 5, "price": 1396},
    ("圓柏", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.5, "price": 479},
    ("圓柏", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.5, "price": 172},
    ("圓柏", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 40},
    ("三光柏", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 5, "price": 19733},
    ("三光柏", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 5, "price": 13155},
    ("三光柏", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 5, "price": 8970},
    ("三光柏", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 5, "price": 4186},
    ("三光柏", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.5, "price": 1425},
    ("三光柏", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.5, "price": 518},
    ("三光柏", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 120},
    ("藍柏", "10公尺以上"): {"unit": "株", "unitArea": 5, "price": 14285},
    ("藍柏", "9公尺以上未滿10公尺"): {"unit": "株", "unitArea": 5, "price": 12956},
    ("藍柏", "8公尺以上未滿9公尺"): {"unit": "株", "unitArea": 5, "price": 11627},
    ("藍柏", "7公尺以上未滿8公尺"): {"unit": "株", "unitArea": 5, "price": 10299},
    ("藍柏", "6公尺以上未滿7公尺"): {"unit": "株", "unitArea": 5, "price": 8970},
    ("藍柏", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 5, "price": 5980},
    ("藍柏", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 5, "price": 4385},
    ("藍柏", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 5, "price": 2990},
    ("藍柏", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 5, "price": 1396},
    ("藍柏", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.5, "price": 479},
    ("藍柏", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.5, "price": 172},
    ("藍柏", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 40},
    ("肖楠", "10公尺以上"): {"unit": "株", "unitArea": 5, "price": 12620},
    ("肖楠", "9公尺以上未滿10公尺"): {"unit": "株", "unitArea": 5, "price": 11446},
    ("肖楠", "8公尺以上未滿9公尺"): {"unit": "株", "unitArea": 5, "price": 10272},
    ("肖楠", "7公尺以上未滿8公尺"): {"unit": "株", "unitArea": 5, "price": 9098},
    ("肖楠", "6公尺以上未滿7公尺"): {"unit": "株", "unitArea": 5, "price": 7924},
    ("肖楠", "5公尺以上未滿6公尺"): {"unit": "株", "unitArea": 5, "price": 5283},
    ("肖楠", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea": 5, "price": 3874},
    ("肖楠", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 5, "price": 2641},
    ("肖楠", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 5, "price": 1221},
    ("肖楠", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.5, "price": 491},
    ("肖楠", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.5, "price": 168},
    ("肖楠", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 38},
    ("銀柳", "4公尺以上"): {"unit": "株", "unitArea": 2, "price": 599},
    ("銀柳", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2, "price": 499},
    ("銀柳", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2, "price": 339},
    ("銀柳", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2, "price": 141},
    ("銀柳", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2, "price": 40},
    ("銀柳", "未滿0.5公尺"): {"unit": "株", "unitArea": 2, "price": 13},
    ("茶花", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 3296},
    ("茶花", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 2193},
    ("茶花", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 1595},
    ("茶花", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 704},
    ("茶花", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 279},
    ("茶花", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 53},
    ("馬茶花", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 1143},
    ("馬茶花", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 758},
    ("馬茶花", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 505},
    ("馬茶花", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 239},
    ("馬茶花", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 80},
    ("馬茶花", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 21},
    ("含笑", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 3296},
    ("含笑", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 2193},
    ("含笑", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 1196},
    ("含笑", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 599},
    ("含笑", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 120},
    ("含笑", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 53},
    ("桂花", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 2392},
    ("桂花", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 1595},
    ("桂花", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 797},
    ("桂花", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 505},
    ("桂花", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 200},
    ("桂花", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 53},
    ("變葉木", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 1143},
    ("變葉木", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 758},
    ("變葉木", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 505},
    ("變葉木", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 200},
    ("變葉木", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 120},
    ("變葉木", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 26},
    ("鐵莧", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 904},
    ("鐵莧", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 599},
    ("鐵莧", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 399},
    ("鐵莧", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 107},
    ("鐵莧", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 67},
    ("鐵莧", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 13},
    ("木槿", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 904},
    ("木槿", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 599},
    ("木槿", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 399},
    ("木槿", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 200},
    ("木槿", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 53},
    ("木槿", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 13},
    ("玫瑰", "4公尺以上"): {"unit": "株", "unitArea": 1.25, "price": 2033},
    ("玫瑰", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 1.25, "price": 1355},
    ("玫瑰", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 1.25, "price": 904},
    ("玫瑰", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 1.25, "price": 599},
    ("玫瑰", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 1.25, "price": 200},
    ("玫瑰", "未滿0.5公尺"): {"unit": "株", "unitArea": 1.25, "price": 40},
    ("龍舌蘭", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.5, "price": 466},
    ("龍舌蘭", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.5, "price": 306},
    ("龍舌蘭", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.5, "price": 107},
    ("龍舌蘭", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 26},
    ("夜合花", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 1714},
    ("夜合花", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 1143},
    ("夜合花", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 758},
    ("夜合花", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 505},
    ("夜合花", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 107},
    ("夜合花", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 21},
    ("黃蝴蝶", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 1196},
    ("黃蝴蝶", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 797},
    ("黃蝴蝶", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 505},
    ("黃蝴蝶", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 239},
    ("黃蝴蝶", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 107},
    ("黃蝴蝶", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 13},
    ("巴西鐵樹", "4公尺以上"): {"unit": "株", "unitArea": 2, "price": 1396},
    ("巴西鐵樹", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2, "price": 1103},
    ("巴西鐵樹", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2, "price": 599},
    ("巴西鐵樹", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2, "price": 399},
    ("巴西鐵樹", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2, "price": 146},
    ("巴西鐵樹", "未滿0.5公尺"): {"unit": "株", "unitArea": 2, "price": 21},
    ("軟枝黃蟬", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 680},
    ("軟枝黃蟬", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 450},
    ("軟枝黃蟬", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 230},
    ("軟枝黃蟬", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 80},
    ("軟枝黃蟬", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 40},
    ("軟枝黃蟬", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 10},
    ("金絲竹", "4公尺以上"): {"unit": "欉", "unitArea": 10, "price": 1396},
    ("金絲竹", "3公尺以上未滿4公尺"): {"unit": "欉", "unitArea": 10, "price": 1103},
    ("金絲竹", "2公尺以上未滿3公尺"): {"unit": "欉", "unitArea": 10, "price": 797},
    ("金絲竹", "1公尺以上未滿2公尺"): {"unit": "欉", "unitArea": 10, "price": 545},
    ("金絲竹", "0.5公尺以上未滿1公尺"): {"unit": "欉", "unitArea": 10, "price": 305},
    ("金絲竹", "未滿0.5公尺"): {"unit": "欉", "unitArea": 10, "price": 21},
    ("一般杜鵑", "4公尺以上"): {"unit": "株", "unitArea": 1, "price": 704},
    ("一般杜鵑", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 1, "price": 466},
    ("一般杜鵑", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 1, "price": 305},
    ("一般杜鵑", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 1, "price": 200},
    ("一般杜鵑", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 1, "price": 107},
    ("一般杜鵑", "未滿0.5公尺"): {"unit": "株", "unitArea": 1, "price": 13},
    ("矮仙丹", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 1, "price": 824},
    ("矮仙丹", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 1, "price": 545},
    ("矮仙丹", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 1, "price": 359},
    ("矮仙丹", "未滿0.5公尺"): {"unit": "株", "unitArea": 1, "price": 80},
    ("紅竹", "4公尺以上"): {"unit": "株", "unitArea": 1, "price": 824},
    ("紅竹", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 1, "price": 545},
    ("紅竹", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 1, "price": 359},
    ("紅竹", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 1, "price": 159},
    ("紅竹", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 1, "price": 107},
    ("紅竹", "未滿0.5公尺"): {"unit": "株", "unitArea": 1, "price": 13},
    ("觀音棕竹", "4公尺以上"): {"unit": "株", "unitArea": 1, "price": 359},
    ("觀音棕竹", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 1, "price": 239},
    ("觀音棕竹", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 1, "price": 159},
    ("觀音棕竹", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 1, "price": 107},
    ("觀音棕竹", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 1, "price": 67},
    ("觀音棕竹", "未滿0.5公尺"): {"unit": "株", "unitArea": 1, "price": 21},
    ("觀音竹", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 1, "price": 67},
    ("觀音竹", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 1, "price": 40},
    ("觀音竹", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 1, "price": 34},
    ("觀音竹", "未滿0.5公尺"): {"unit": "株", "unitArea": 1, "price": 13},
    ("玉蘭", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.5, "price": 466},
    ("玉蘭", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.5, "price": 305},
    ("玉蘭", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.5, "price": 159},
    ("玉蘭", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.5, "price": 40},
    ("七里香(月桔)", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 824},
    ("七里香(月桔)", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 545},
    ("七里香(月桔)", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 359},
    ("七里香(月桔)", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 200},
    ("七里香(月桔)", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 67},
    ("七里香(月桔)", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 13},
    ("樹蘭", "4公尺以上"): {"unit": "株", "unitArea": 5, "price": 2259},
    ("樹蘭", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 5, "price": 1501},
    ("樹蘭", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 5, "price": 904},
    ("樹蘭", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 5, "price": 305},
    ("樹蘭", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 5, "price": 53},
    ("樹蘭", "未滿0.5公尺"): {"unit": "株", "unitArea": 5, "price": 21},
    ("仙丹花", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 1235},
    ("仙丹花", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 824},
    ("仙丹花", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 545},
    ("仙丹花", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 305},
    ("仙丹花", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 53},
    ("仙丹花", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 21},
    ("仙人掌", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 1595},
    ("仙人掌", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 1063},
    ("仙人掌", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 704},
    ("仙人掌", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 200},
    ("仙人掌", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 80},
    ("仙人掌", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 26},
    ("石榴", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 904},
    ("石榴", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 599},
    ("石榴", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 239},
    ("石榴", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 107},
    ("石榴", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 34},
    ("黃槴花", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 904},
    ("黃槴花", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 599},
    ("黃槴花", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 399},
    ("黃槴花", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 239},
    ("黃槴花", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 107},
    ("黃槴花", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 34},
    ("木芙蓉", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 1012},
    ("木芙蓉", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 823},
    ("木芙蓉", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 545},
    ("木芙蓉", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 218},
    ("木芙蓉", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 48},
    ("木芙蓉", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 12},
    ("曼陀羅", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 904},
    ("曼陀羅", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 599},
    ("曼陀羅", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 399},
    ("曼陀羅", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 266},
    ("曼陀羅", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 107},
    ("曼陀羅", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 47},
    ("聖誕紅", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 904},
    ("聖誕紅", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 599},
    ("聖誕紅", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 305},
    ("聖誕紅", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 159},
    ("聖誕紅", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 67},
    ("聖誕紅", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 13},
    ("六月雪", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 1, "price": 387},
    ("六月雪", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 1, "price": 254},
    ("六月雪", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 1, "price": 169},
    ("六月雪", "未滿0.5公尺"): {"unit": "株", "unitArea": 1, "price": 24},
    ("麒麟花", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 1, "price": 169},
    ("麒麟花", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 1, "price": 109},
    ("麒麟花", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 1, "price": 73},
    ("麒麟花", "未滿0.5公尺"): {"unit": "株", "unitArea": 1, "price": 12},
    ("綠珊瑚", "4公尺以上"): {"unit": "株", "unitArea": 1, "price": 823},
    ("綠珊瑚", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 1, "price": 545},
    ("綠珊瑚", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 1, "price": 363},
    ("綠珊瑚", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 1, "price": 218},
    ("綠珊瑚", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 1, "price": 109},
    ("綠珊瑚", "未滿0.5公尺"): {"unit": "株", "unitArea": 1, "price": 12},
    ("雪茄花", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 1, "price": 218},
    ("雪茄花", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 1, "price": 182},
    ("雪茄花", "未滿0.5公尺"): {"unit": "株", "unitArea": 1, "price": 36},
    ("金露花", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 2324},
    ("金露花", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 1728},
    ("金露花", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 1007},
    ("金露花", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 491},
    ("金露花", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 194},
    ("金露花", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 51},
    ("沙漠玫瑰", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 1, "price": 775},
    ("沙漠玫瑰", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 1, "price": 529},
    ("沙漠玫瑰", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 1, "price": 297},
    ("沙漠玫瑰", "未滿0.5公尺"): {"unit": "株", "unitArea": 1, "price": 38},
    ("木本夜來香", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 2324},
    ("木本夜來香", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 1728},
    ("木本夜來香", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 1007},
    ("木本夜來香", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 491},
    ("木本夜來香", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 194},
    ("木本夜來香", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 51},
    ("春不老", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 2324},
    ("春不老", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 1728},
    ("春不老", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 1007},
    ("春不老", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 491},
    ("春不老", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 194},
    ("春不老", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 51},
    ("金邊黃槐", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 2324},
    ("金邊黃槐", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 1728},
    ("金邊黃槐", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 1007},
    ("金邊黃槐", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 491},
    ("金邊黃槐", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 194},
    ("金邊黃槐", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 51},
    ("金鐘花", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 2324},
    ("金鐘花", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 1728},
    ("金鐘花", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 1007},
    ("金鐘花", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 491},
    ("金鐘花", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 194},
    ("金鐘花", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 51},
    ("五彩茉莉", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 2324},
    ("五彩茉莉", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 1728},
    ("五彩茉莉", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 1007},
    ("五彩茉莉", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 491},
    ("五彩茉莉", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 194},
    ("五彩茉莉", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 51},
    ("朱槿", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 2324},
    ("朱槿", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 1728},
    ("朱槿", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 1007},
    ("朱槿", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 491},
    ("朱槿", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 194},
    ("朱槿", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 51},
    ("美洲大葉合歡", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 2324},
    ("美洲大葉合歡", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 1728},
    ("美洲大葉合歡", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 1007},
    ("美洲大葉合歡", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 491},
    ("美洲大葉合歡", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 194},
    ("美洲大葉合歡", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 51},
    ("山漆", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 2324},
    ("山漆", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 1728},
    ("山漆", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 1007},
    ("山漆", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 491},
    ("山漆", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 194},
    ("山漆", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 51},
    ("白葉榕", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 2324},
    ("白葉榕", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 1728},
    ("白葉榕", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 1007},
    ("白葉榕", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 491},
    ("白葉榕", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 194},
    ("白葉榕", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 51},
    ("黃葉榕", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 2324},
    ("黃葉榕", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 1728},
    ("黃葉榕", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 1007},
    ("黃葉榕", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 491},
    ("黃葉榕", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 194},
    ("黃葉榕", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 51},
    ("垂榕", "4公尺以上"): {"unit": "株", "unitArea": 2.22, "price": 2324},
    ("垂榕", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 2.22, "price": 1728},
    ("垂榕", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 2.22, "price": 1007},
    ("垂榕", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2.22, "price": 491},
    ("垂榕", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2.22, "price": 194},
    ("垂榕", "未滿0.5公尺"): {"unit": "株", "unitArea": 2.22, "price": 51},
    ("葫蘆竹", "4公尺以上"): {"unit": "欉", "unitArea": 10, "price": 1356},
    ("葫蘆竹", "3公尺以上未滿4公尺"): {"unit": "欉", "unitArea": 10, "price": 1072},
    ("葫蘆竹", "2公尺以上未滿3公尺"): {"unit": "欉", "unitArea": 10, "price": 775},
    ("葫蘆竹", "1公尺以上未滿2公尺"): {"unit": "欉", "unitArea": 10, "price": 529},
    ("葫蘆竹", "0.5公尺以上未滿1公尺"): {"unit": "欉", "unitArea": 10, "price": 297},
    ("葫蘆竹", "未滿0.5公尺"): {"unit": "欉", "unitArea": 10, "price": 26},
    ("萬年青", "4公尺以上"): {"unit": "株", "unitArea": 1, "price": 750},
    ("萬年青", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 1, "price": 496},
    ("萬年青", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 1, "price": 327},
    ("萬年青", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 1, "price": 145},
    ("萬年青", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 1, "price": 97},
    ("萬年青", "未滿0.5公尺"): {"unit": "株", "unitArea": 1, "price": 12},
    ("紫背萬年青", "4公尺以上"): {"unit": "株", "unitArea": 1, "price": 750},
    ("紫背萬年青", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 1, "price": 496},
    ("紫背萬年青", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 1, "price": 327},
    ("紫背萬年青", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 1, "price": 145},
    ("紫背萬年青", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 1, "price": 97},
    ("紫背萬年青", "未滿0.5公尺"): {"unit": "株", "unitArea": 1, "price": 12},
    ("鴨掌木", "4公尺以上"): {"unit": "株", "unitArea": 1, "price": 878},
    ("鴨掌木", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 1, "price": 582},
    ("鴨掌木", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 1, "price": 387},
    ("鴨掌木", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 1, "price": 233},
    ("鴨掌木", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 1, "price": 116},
    ("鴨掌木", "未滿0.5公尺"): {"unit": "株", "unitArea": 1, "price": 13},
    ("鵝掌藤", "4公尺以上"): {"unit": "株", "unitArea": 1, "price": 878},
    ("鵝掌藤", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 1, "price": 582},
    ("鵝掌藤", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 1, "price": 387},
    ("鵝掌藤", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 1, "price": 233},
    ("鵝掌藤", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 1, "price": 116},
    ("鵝掌藤", "未滿0.5公尺"): {"unit": "株", "unitArea": 1, "price": 13},
    ("林投", "4公尺以上"): {"unit": "株", "unitArea": 1, "price": 383},
    ("林投", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 1, "price": 330},
    ("林投", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 1, "price": 253},
    ("林投", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 1, "price": 163},
    ("林投", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 1, "price": 61},
    ("林投", "未滿0.5公尺"): {"unit": "株", "unitArea": 1, "price": 12},
    ("青紫木", "4公尺以上"): {"unit": "株", "unitArea": 1, "price": 878},
    ("青紫木", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea": 1, "price": 582},
    ("青紫木", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea": 1, "price": 387},
    ("青紫木", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea": 1, "price": 233},
    ("青紫木", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 1, "price": 116},
    ("青紫木", "未滿0.5公尺"): {"unit": "株", "unitArea": 1, "price": 13},
    ("九重葛", "5公尺以上"): {"unit": "株", "unitArea":0 , "price": 966},
    ("九重葛", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea":0 , "price": 930},
    ("九重葛", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea":0 , "price": 797},
    ("九重葛", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea":0 , "price": 333},
    ("九重葛", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea":0 , "price": 133},
    ("九重葛", "未滿1公尺"): {"unit": "株", "unitArea":0 , "price": 67},
    ("黃金葛", "5公尺以上"): {"unit": "株", "unitArea":0 , "price": 479},
    ("黃金葛", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea":0 , "price": 318},
    ("黃金葛", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea":0 , "price": 213},
    ("黃金葛", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea":0 , "price": 159},
    ("黃金葛", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea":0 , "price": 107},
    ("黃金葛", "未滿1公尺"): {"unit": "株", "unitArea":0 , "price": 67},
    ("蒜香藤", "5公尺以上"): {"unit": "株", "unitArea":0 , "price": 1063},
    ("蒜香藤", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea":0 , "price": 930},
    ("蒜香藤", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea":0 , "price": 797},
    ("蒜香藤", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea":0 , "price": 333},
    ("蒜香藤", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea":0 , "price": 133},
    ("蒜香藤", "未滿1公尺"): {"unit": "株", "unitArea":0 , "price": 67},
    ("龍吐珠", "5公尺以上"): {"unit": "株", "unitArea":0 , "price": 1063},
    ("龍吐珠", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea":0 , "price": 930},
    ("龍吐珠", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea":0 , "price": 797},
    ("龍吐珠", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea":0 , "price": 333},
    ("龍吐珠", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea":0 , "price": 133},
    ("龍吐珠", "未滿1公尺"): {"unit": "株", "unitArea":0 , "price": 67},
    ("紫藤", "5公尺以上"): {"unit": "株", "unitArea":0 , "price": 1063},
    ("紫藤", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea":0 , "price": 930},
    ("紫藤", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea":0 , "price": 797},
    ("紫藤", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea":0 , "price": 333},
    ("紫藤", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea":0 , "price": 133},
    ("紫藤", "未滿1公尺"): {"unit": "株", "unitArea":0 , "price": 67},
    ("炮仗花", "5公尺以上"): {"unit": "株", "unitArea":0 , "price": 1063},
    ("炮仗花", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea":0 , "price": 930},
    ("炮仗花", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea":0 , "price": 797},
    ("炮仗花", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea":0 , "price": 333},
    ("炮仗花", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea":0 , "price": 133},
    ("炮仗花", "未滿1公尺"): {"unit": "株", "unitArea":0 , "price": 67},
    ("紫鈴藤", "5公尺以上"): {"unit": "株", "unitArea":0 , "price": 1063},
    ("紫鈴藤", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea":0 , "price": 930},
    ("紫鈴藤", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea":0 , "price": 797},
    ("紫鈴藤", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea":0 , "price": 333},
    ("紫鈴藤", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea":0 , "price": 133},
    ("紫鈴藤", "未滿1公尺"): {"unit": "株", "unitArea":0 , "price": 67},
    ("使君子", "5公尺以上"): {"unit": "株", "unitArea":0 , "price": 880},
    ("使君子", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea":0 , "price": 847},
    ("使君子", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea":0 , "price": 726},
    ("使君子", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea":0 , "price": 303},
    ("使君子", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea":0 , "price": 121},
    ("使君子", "未滿1公尺"): {"unit": "株", "unitArea":0 , "price": 61},
    ("爬牆虎", "5公尺以上"): {"unit": "株", "unitArea":0 , "price": 479},
    ("爬牆虎", "4公尺以上未滿5公尺"): {"unit": "株", "unitArea":0 , "price": 318},
    ("爬牆虎", "3公尺以上未滿4公尺"): {"unit": "株", "unitArea":0 , "price": 213},
    ("爬牆虎", "2公尺以上未滿3公尺"): {"unit": "株", "unitArea":0 , "price": 159},
    ("爬牆虎", "1公尺以上未滿2公尺"): {"unit": "株", "unitArea":0 , "price": 107},
    ("爬牆虎", "未滿1公尺"): {"unit": "株", "unitArea":0 , "price": 67},
    ("榕樹層型", "35公分以上"): {"unit": "株", "unitArea": 5, "price": 27905},
    ("榕樹層型", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 21925},
    ("榕樹層型", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 11959},
    ("榕樹層型", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 8371},
    ("榕樹層型", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 5, "price": 4651},
    ("榕樹層型", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 5, "price": 2990},
    ("榕樹層型", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 5, "price": 997},
    ("榕樹層型", "未滿5公分"): {"unit": "株", "unitArea": 5, "price": 664},
    ("整形樹圓錐型", "4公尺以上"): {"unit": "株", "unitArea": 4, "price": 3322},
    ("整形樹圓錐型", "3.5公尺以上未滿4公尺"): {"unit": "株", "unitArea": 4, "price": 2392},
    ("整形樹圓錐型", "3公尺以上未滿3.5公尺"): {"unit": "株", "unitArea": 4, "price": 1993},
    ("整形樹圓錐型", "2.5公尺以上未滿3公尺"): {"unit": "株", "unitArea": 4, "price": 1595},
    ("整形樹圓錐型", "2公尺以上未滿2.5公尺"): {"unit": "株", "unitArea": 4, "price": 1063},
    ("整形樹圓錐型", "1.5公尺以上未滿2公尺"): {"unit": "株", "unitArea": 1.67, "price": 599},
    ("整形樹圓錐型", "1公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 1.67, "price": 333},
    ("整形樹圓錐型", "未滿1公尺"): {"unit": "株", "unitArea": 1.67, "price": 133},
    ("整形樹半球型", "2公尺以上"): {"unit": "株", "unitArea": 2, "price": 1329},
    ("整形樹半球型", "1.5公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2, "price": 997},
    ("整形樹半球型", "1公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2, "price": 505},
    ("整形樹半球型", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2, "price": 239},
    ("整形樹半球型", "未滿0.5公尺"): {"unit": "株", "unitArea": 2, "price": 133},
    ("整形樹球型", "2公尺以上"): {"unit": "株", "unitArea": 2, "price": 2392},
    ("整形樹球型", "1.5公尺以上未滿2公尺"): {"unit": "株", "unitArea": 2, "price": 1794},
    ("整形樹球型", "1公尺以上未滿1.5公尺"): {"unit": "株", "unitArea": 2, "price": 904},
    ("整形樹球型", "0.5公尺以上未滿1公尺"): {"unit": "株", "unitArea": 2, "price": 425},
    ("整形樹球型", "未滿0.5公尺"): {"unit": "株", "unitArea": 2, "price": 266},
    ("1年生草花", ""): {"unit": "㎡", "unitArea": 1, "price": 121},
    ("多年生草花", ""): {"unit": "㎡", "unitArea": 1, "price": 242},
    ("天堂鳥", "1年生以下"): {"unit": "㎡", "unitArea": 1, "price": 242},
    ("天堂鳥", "超過1年生至2年生以下"): {"unit": "㎡", "unitArea": 1, "price": 363},
    ("天堂鳥", "超過2年生"): {"unit": "㎡", "unitArea": 1, "price": 664},
    ("唐昌蒲", ""): {"unit": "㎡", "unitArea": 1, "price": 466},
    ("晚香玉", ""): {"unit": "㎡", "unitArea": 1, "price": 363},
    ("百合", ""): {"unit": "株", "unitArea": 0.2, "price": 69},
    ("赫蕉", ""): {"unit": "欉", "unitArea": 0.2, "price": 22},
    ("密植花木(綠籬)", "木本"): {"unit": "㎡", "unitArea": 1, "price": 362},
    ("密植花木(綠籬)", "草本"): {"unit": "㎡", "unitArea": 1, "price": 242},
    ("密植花木", "草坪"): {"unit": "㎡", "unitArea": 1, "price": 121},
    ("草本盆栽遷移", ""): {"unit": "盆", "unitArea": 0.1, "price": 25},
    ("木本盆栽遷移", ""): {"unit": "盆", "unitArea": 0.1, "price": 40},
    ("觀賞花木造型盆栽遷移", "30吋以上"): {"unit": "盆", "unitArea": 0.1, "price": 200},
    ("鐵樹", "100公分以上"): {"unit": "株", "unitArea": 5, "price": 5775},
    ("鐵樹", "80公分以上未滿100公分"): {"unit": "株", "unitArea": 5, "price": 4538},
    ("鐵樹", "60公分以上未滿80公分"): {"unit": "株", "unitArea": 5, "price": 2717},
    ("鐵樹", "40公分以上未滿60公分"): {"unit": "株", "unitArea": 5, "price": 2178},
    ("鐵樹", "20公分以上未滿40公分"): {"unit": "株", "unitArea": 5, "price": 1089},
    ("鐵樹", "10公分以上未滿20公分"): {"unit": "株", "unitArea": 1.25, "price": 545},
    ("鐵樹", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 1.25, "price": 182},
    ("鐵樹", "未滿5公分"): {"unit": "株", "unitArea": 1.25, "price": 97},
    ("鐵樹", "苗圃密植"): {"unit": "株", "unitArea": 1, "price": 145},
    ("酒瓶椰子", "40公分以上"): {"unit": "株", "unitArea": 5, "price": 4992},
    ("酒瓶椰子", "35公分以上未滿40公分"): {"unit": "株", "unitArea": 5, "price": 3993},
    ("酒瓶椰子", "30公分以上未滿35公分"): {"unit": "株", "unitArea": 5, "price": 2995},
    ("酒瓶椰子", "25公分以上未滿30公分"): {"unit": "株", "unitArea": 5, "price": 2396},
    ("酒瓶椰子", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 5, "price": 1396},
    ("酒瓶椰子", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 1.67, "price": 904},
    ("酒瓶椰子", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 1.67, "price": 599},
    ("酒瓶椰子", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 1.67, "price": 239},
    ("酒瓶椰子", "未滿5公分"): {"unit": "株", "unitArea": 1.67, "price": 120},
    ("酒瓶椰子", "苗圃密植"): {"unit": "株", "unitArea": 1, "price": 145},
    ("馬拉巴栗(觀賞用)", "25公分以上"): {"unit": "株", "unitArea": 4, "price": 1993},
    ("馬拉巴栗(觀賞用)", "20公分以上未滿25公分"): {"unit": "株", "unitArea": 4, "price": 1396},
    ("馬拉巴栗(觀賞用)", "15公分以上未滿20公分"): {"unit": "株", "unitArea": 1.67, "price": 799},
    ("馬拉巴栗(觀賞用)", "10公分以上未滿15公分"): {"unit": "株", "unitArea": 1.67, "price": 399},
    ("馬拉巴栗(觀賞用)", "5公分以上未滿10公分"): {"unit": "株", "unitArea": 1.67, "price": 200},
    ("馬拉巴栗(觀賞用)", "未滿5公分"): {"unit": "株", "unitArea": 1.67, "price": 67},
    ("西洋杜鵑", "45公分以上"): {"unit": "株", "unitArea": 0.2, "price": 399},
    ("西洋杜鵑", "35公分以上未滿45公分"): {"unit": "株", "unitArea": 0.14, "price": 253},
    ("西洋杜鵑", "25公分以上未滿35公分"): {"unit": "株", "unitArea": 0.1, "price": 146},
    ("西洋杜鵑", "15公分以上未滿25公分"): {"unit": "株", "unitArea": 0.07, "price": 107},
    ("西洋杜鵑", "7公分以上未滿15公分"): {"unit": "株", "unitArea": 0.05, "price": 67},
    ("西洋杜鵑", "未滿7公分"): {"unit": "株", "unitArea": 0.04, "price": 26},
    # 有三位小數
    ("百香果", "特小(未滿1年生)"): {"unit": "㎡", "unitArea": 1, "price": 31.891},
    ("百香果", "小(滿1年-未滿3年生)"): {"unit": "㎡", "unitArea": 1, "price": 191.346},
    ("黃槴子", "特小(未滿1年生)"): {"unit": "㎡", "unitArea": 1, "price": 4.784},
    ("黃槴子", "小(滿1年-未滿3年生)"): {"unit": "㎡", "unitArea": 1, "price": 8.504},
    ("黃槴子", "中(滿3年-未滿6年生)"): {"unit": "㎡", "unitArea": 1, "price": 21.261},
    ("黃槴子", "大(滿6年-未滿10年生)"): {"unit": "㎡", "unitArea": 1, "price": 26.576},
    ("黃槴子", "特大(10年生以上)"): {"unit": "㎡", "unitArea": 1, "price": 37.206}
}

HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="zh-TW">
<head>
    <meta charset="UTF-8">
    <title>農林作物調查估價表 - 智能視覺化校對系統 (非同步處理版)</title>
    <style>
        body { font-family: '微軟正黑體', sans-serif; background-color: #f4f7f6; margin: 0; padding: 15px 10px; color: #333; scroll-behavior: smooth; }
        .header-title { text-align: center; color: #2c3e50; margin: 0 0 15px 0; }
        /* 需求 1：放大外層容器至螢幕寬度 98% */
        .layout-container { display: flex; gap: 15px; width: 98%; max-width: 98%; margin: auto; align-items: flex-start; }
        .main-content { flex: 1; background: #fff; padding: 22px; border-radius: 10px; box-shadow: 0 4px 15px rgba(0,0,0,0.05); position: relative; min-width: 0; }
        .upload-box { border: 2px dashed #95a5a6; padding: 24px; text-align: center; border-radius: 10px; margin-bottom: 20px; background: #fafbfc; transition: 0.3s; }
        
        /* 載入動畫 */
        #loadingOverlay { display: none; text-align: center; padding: 40px 20px; }
        .spinner { border: 6px solid #f3f3f3; border-top: 6px solid #3498db; border-radius: 50%; width: 50px; height: 50px; animation: spin 1s linear infinite; margin: 0 auto 20px auto; }
        @keyframes spin { 0% { transform: rotate(0deg); } 100% { transform: rotate(360deg); } }
        .progress-bar-container { width: 80%; background-color: #e0e0e0; border-radius: 8px; margin: 15px auto; height: 20px; overflow: hidden; }
        .progress-bar { height: 100%; background-color: #2ecc71; width: 0%; transition: width 0.4s ease; }
        
        .success { color: #27ae60; font-weight: bold; background: #e9f7ef; padding: 10px; border-radius: 5px; }
        .skipped-info { background: #eef6fc; border-left: 5px solid #3498db; color: #2c3e50; padding: 10px 14px; border-radius: 5px; margin-bottom: 18px; font-size: 13px; }
        .special-warning { background-color: #f3e5f5 !important; color: #6a1b9a !important; border: 2px solid #9c27b0 !important; }
        .correction-panel { background: #fff3cd; border-left: 6px solid #ffc107; padding: 15px 20px; border-radius: 6px; margin-bottom: 18px; }
        .correction-panel h4 { margin-top: 0; margin-bottom: 10px; color: #856404; font-size: 15px; }
        .correction-table { width: 100%; border-collapse: collapse; background: #fff; border-radius: 4px; overflow: hidden; }
        .correction-table th, .correction-table td { padding: 8px 10px; border: 1px solid #ffeeba; text-align: center; font-size: 13px; }
        .correction-table th { background: #ffe8a1; color: #856404; }

        .width-error-panel { background: #fdecea; border-left: 6px solid #e74c3c; padding: 12px 18px; border-radius: 6px; margin-bottom: 16px; font-size: 13px; color: #922b21; }
        .width-error-panel h4 { margin: 0 0 8px 0; font-size: 14px; }
        .width-error-panel ul { margin: 0; padding-left: 20px; line-height: 1.7; }

        .width-inspector { margin-bottom: 14px; border: 1px solid #d5dbdb; border-radius: 6px; background: #fff; }
        .width-inspector summary { cursor: pointer; padding: 8px 12px; font-size: 13px; font-weight: bold; color: #34495e; background: #f2f4f4; border-radius: 6px; }
        .width-inspector-table { width: 100%; border-collapse: collapse; font-size: 12px; }
        .width-inspector-table th, .width-inspector-table td { border: 1px solid #e5e8e8; padding: 6px; text-align: center; }
        .width-inspector-table th { background: #f8f9f9; }
        
        /* 需求 1：右側瀏覽紀錄面板寬度縮減至 215px */
        .history-panel { width: 215px; flex-shrink: 0; background: #fff; border-radius: 10px; box-shadow: 0 4px 15px rgba(0,0,0,0.05); position: sticky; top: 15px; overflow: hidden; }
        .panel-actions { display: flex; gap: 6px; padding: 8px; background: #ecf0f1; border-bottom: 1px solid #dcdde1; }
        .action-btn { flex: 1; padding: 7px 4px; border: none; border-radius: 6px; font-size: 12px; font-weight: bold; cursor: pointer; transition: 0.2s; font-family: inherit; white-space: nowrap; }
        .btn-top { background: #2ecc71; color: #fff; }
        .btn-top:hover { background: #27ae60; }
        .btn-clear { background: #e74c3c; color: #fff; }
        .btn-clear:hover { background: #c0392b; }
        
        .history-header { background: #3498db; color: #fff; padding: 12px 10px; font-size: 14px; font-weight: bold; display: flex; justify-content: space-between; cursor: pointer; }
        .history-content { max-height: 75vh; overflow-y: auto; background: #fdfdfd; }
        .history-item { padding: 10px; border-bottom: 1px solid #eee; display: flex; flex-direction: column; transition: background 0.2s; font-size: 12px; word-break: break-all; }
        .history-item:hover { background: #f0f8ff; }
        .history-item.active { background: #e1f0fa; border-left: 4px solid #2980b9; }
        .history-time { font-size: 11px; color: #7f8c8d; }
        
        .map-container { overflow-x: auto; border-radius: 8px; border: 1px solid #ddd; margin-top: 12px; }
        .excel-map { border-collapse: collapse; width: 100%; background: #fff; table-layout: auto; }
        .excel-map th { background-color: #ecf0f1; border: 1px solid #bdc3c7; font-size: 12px; padding: 7px 6px; position: sticky; top: 0; z-index: 2; }
        .excel-map th.col-width-error { background-color: #fadbd8; color: #c0392b; border: 2px solid #e74c3c !important; cursor: help; }
        .excel-map td { border: 1px solid #ecf0f1; height: 30px; min-width: 68px; padding: 2px 5px; text-align: center; position: relative; font-size: 12px; }
        .cell-valid { background-color: #eafaf1; color: #27ae60; }
        .cell-empty { background-color: #f9f9f9; color: #ccc; }
        .cell-error { background-color: #fadbd8; color: #c0392b; border: 2px solid #e74c3c !important; font-weight: bold; cursor: help; }
        .tooltip {
            position: absolute;
            background-color: rgba(0,0,0,0.9);
            color: #fff;
            padding: 8px 12px;
            border-radius: 6px;
            font-size: 12px;
            font-weight: normal;
            line-height: 1.5;
            text-align: left;
            bottom: 115%;
            left: 50%;
            transform: translateX(-50%);
            width: max-content;
            max-width: 300px;
            white-space: pre-line;
            word-break: break-word;
            overflow-wrap: anywhere;
            opacity: 0;
            visibility: hidden;
            z-index: 9999;
            pointer-events: none;
            box-shadow: 0 4px 12px rgba(0,0,0,0.25);
        }
        .excel-map th .tooltip { bottom: auto; top: 110%; }
        /* 最右側 R、S 欄改由右往左展開，避免提示框被捲軸邊界裁切 */
        .excel-map td:nth-last-child(-n+2) .tooltip,
        .excel-map th:nth-last-child(-n+2) .tooltip {
            left: auto;
            right: 0;
            transform: none;
        }
        /* 最左側 B 欄改由左往右展開 */
        .excel-map td:nth-child(2) .tooltip,
        .excel-map th:nth-child(2) .tooltip {
            left: 0;
            transform: none;
        }
        .cell-error:hover .tooltip, .special-warning:hover .tooltip, th.col-width-error:hover .tooltip { opacity: 1; visibility: visible; }
        .sheet-container { border: 2px solid #e0e0e0; border-radius: 8px; padding: 18px; margin-bottom: 35px; background: #fafbfc; }
        .sheet-title { margin-top: 0; color: #34495e; border-bottom: 2px solid #bdc3c7; padding: 10px; border-radius: 4px; transition: 0.2s; scroll-margin-top: 20px; cursor: pointer; display: flex; justify-content: space-between; }
        .sheet-title:hover { background-color: #e2e8f0; }
    </style>
</head>
<body id="pageTop">
    <h2 class="header-title">📊 農林作物調查估價表 - 智能視覺化校對系統</h2>
    <div class="layout-container">
        <div class="main-content">
            
            <!-- 上傳區塊 -->
            <div class="upload-box" id="uploadBox">
                <form id="uploadForm">
                    <input type="file" name="excel_file" id="excelFile" accept=".xlsx, .xlsm" required>
                    <button type="submit" style="padding: 8px 20px; font-weight: bold; cursor: pointer;">上傳並開始背景批次校對</button>
                </form>
            </div>

            <!-- 載入動畫區塊 -->
            <div id="loadingOverlay">
                <div class="spinner"></div>
                <h3 style="color: #2980b9;">資料正在背景火速運算中，請稍候... (<span id="progressText">0%</span>)</h3>
                <div class="progress-bar-container"><div class="progress-bar" id="progressBar"></div></div>
                <p style="color: #e74c3c; font-weight: bold; font-size: 11pt;">⚠️ 若工作表數量龐大，可能需要數分鐘處理，請勿關閉或重新整理網頁！</p>
                <p id="currentSheetText" style="color: #7f8c8d; font-size: 13px;"></p>
            </div>

            <script>
                document.getElementById('uploadForm').onsubmit = async function(e) {
                    e.preventDefault();
                    let formData = new FormData(this);
                    
                    document.getElementById('uploadBox').style.display = 'none';
                    document.getElementById('loadingOverlay').style.display = 'block';
                    if(document.getElementById('reportContainer')) {
                        document.getElementById('reportContainer').style.display = 'none';
                    }

                    try {
                        let response = await fetch('/upload', { method: 'POST', body: formData });
                        let data = await response.json();
                        
                        if (data.task_id) {
                            checkTaskStatus(data.task_id);
                        } else {
                            alert("上傳失敗: " + (data.error || "未知錯誤"));
                            location.reload();
                        }
                    } catch (err) {
                        alert("網路連線錯誤，請重試。");
                        location.reload();
                    }
                };

                async function checkTaskStatus(taskId) {
                    try {
                        let response = await fetch('/status/' + taskId);
                        let data = await response.json();
                        
                        if (data.status === 'processing') {
                            document.getElementById('progressText').innerText = data.progress + "%";
                            document.getElementById('progressBar').style.width = data.progress + "%";
                            if (data.current_sheet) {
                                document.getElementById('currentSheetText').innerText = "目前正在處理: " + data.current_sheet;
                            }
                            setTimeout(() => checkTaskStatus(taskId), 2000);
                        } else if (data.status === 'completed') {
                            document.getElementById('progressText').innerText = "100%";
                            document.getElementById('progressBar').style.width = "100%";
                            window.location.href = '/?id=' + data.record_id;
                        } else if (data.status === 'error') {
                            alert("背景運算發生錯誤: " + data.message);
                            location.reload();
                        }
                    } catch (err) {
                        setTimeout(() => checkTaskStatus(taskId), 2000);
                    }
                }

                function toggleHistory() {
                    let content = document.getElementById('historyContent');
                    content.style.display = (content.style.display === 'none') ? 'block' : 'none';
                }

                function toggleSheet(sheetId) {
                    let content = document.getElementById('content-' + sheetId);
                    let icon = document.getElementById('icon-' + sheetId);
                    if (content.style.display === 'none') {
                        content.style.display = 'block';
                        icon.innerHTML = '▼';
                    } else {
                        content.style.display = 'none';
                        icon.innerHTML = '▲';
                    }
                }

                function scrollToTop() {
                    const uploadBox = document.getElementById('uploadBox');
                    if (uploadBox) {
                        uploadBox.style.display = 'block';
                    }
                    window.scrollTo({ top: 0, behavior: 'smooth' });
                }

                async function confirmClearHistory() {
                    if (confirm("⚠️ 確定要清除所有瀏覽紀錄與暫存資料嗎？\\n\\n清除後可釋放伺服器記憶體避免卡頓，但已校對的歷史紀錄將無法復原。")) {
                        try {
                            let response = await fetch('/clear_history', { method: 'POST' });
                            let data = await response.json();
                            if (data.status === 'cleared') {
                                window.location.href = '/';
                            }
                        } catch (err) {
                            alert("清除紀錄時發生錯誤，請重試。");
                        }
                    }
                }
            </script>

            <!-- 渲染報表區塊 -->
            {% if record %}
            <div id="reportContainer">
                <div class="file-info" style="font-size:18px; margin-bottom: 12px; font-weight: bold;">📄 本次校對完成：{{ record.filename }}</div>

                {% if record.skipped_sheets %}
                <div class="skipped-info">
                    ⏭️ 已自動跳過 {{ record.skipped_sheets|length }} 個非估價表工作表：{{ record.skipped_sheets|join('、') }}
                </div>
                {% endif %}

                {% if not record.sheets %}
                    <p style="color: #7f8c8d; padding: 15px; background: #f8f9f9; border-radius: 6px;">ℹ️ 此活頁簿中沒有符合校對條件的工作表（其餘工作表皆已依規則自動跳過）。</p>
                {% endif %}

                {% for sheet_name, s_data in record.sheets.items() %}
                {% set s_idx = loop.index %}
                <div class="sheet-container">
                    <h3 class="sheet-title" id="sheet-{{ s_idx }}" onclick="toggleSheet('{{ s_idx }}')">
                        <span>🏷️ 工作表：{{ sheet_name }}</span>
                        <span id="icon-{{ s_idx }}">▼</span>
                    </h3>
                    <div id="content-{{ s_idx }}">
                        {% if s_data.excess_rows %}
                            <p style="color: #c0392b; font-weight: bold; background: #fadbd8; padding: 10px; border-radius: 5px; font-size: 11pt;">⚠️ 注意事項：本工作表未設定列印範圍且資料超過 78 列，系統僅校對前 78 列。</p>
                        {% endif %}

                        <!-- 需求 2 & 合計列黃色警示面板 -->
                        {% if s_data.correction_list %}
                        <div class="correction-panel">
                            <h4>⚠️ 發現「合計／面積加總」與系統運算或比對不符：</h4>
                            <table class="correction-table">
                                <tr><th>位置 / 列數</th><th>檢核項目</th><th>檔案目前數值</th><th>系統校驗正確值</th></tr>
                                {% for c in s_data.correction_list %}
                                <tr>
                                    <td>{{ c.row }}</td>
                                    <td>{{ c.type }}</td>
                                    <td style="color:#c0392b; text-decoration: line-through;">{{ c.original }}</td>
                                    <td style="color:#27ae60; font-weight:bold; font-size:15px;">{{ c.correct }}</td>
                                </tr>
                                {% endfor %}
                            </table>
                        </div>
                        {% endif %}
                       
                        {% if s_data.error_list|length == 0 and not s_data.correction_list %}
                            <p class="success">✅ 完美！本工作表欄寬、備註用語、面積與所有運算皆完全符合規定。</p>
                        {% else %}
                            <p style="font-size: 13px; margin: 8px 0;">💡 僅顯示 B～C 與 J～S 欄（隱藏欄已於背景完成運算）；滑鼠移至<span style="color:#c0392b; font-weight:bold;">紅色/紫色格子或紅色欄名</span>可查看錯誤原因。</p>
                            <div class="map-container">
                                <table class="excel-map">
                                    <tr>
                                        <th style="min-width: 36px;">列</th>
                                        {% for c in s_data.display_cols %}
                                            {% set col_l = get_col_letter(c) %}
                                            {% set w_err = s_data.width_errors.get(col_l, '') %}
                                            <th class="{% if w_err %}col-width-error{% endif %}">
                                                {{ col_l }}{% if w_err %} ⚠️{% endif %}
                                                {% if w_err %}<div class="tooltip">{{ w_err }}</div>{% endif %}
                                            </th>
                                        {% endfor %}
                                    </tr>
                                    {% for r in range(1, s_data.max_row + 1) %}
                                    <tr>
                                        <th>{{ r }}</th>
                                        {% for c in s_data.display_cols %}
                                            {% set cell = s_data.map_data.get((r, c), {'status': 'empty', 'text': '', 'error': ''}) %}
                                            <td class="{% if cell.status == 'special' %}special-warning{% else %}cell-{{ cell.status }}{% endif %}">
                                                {{ cell.text }}
                                                {% if cell.status == 'error' or cell.status == 'special' %}
                                                    <div class="tooltip">{{ cell.error }}</div>
                                                {% endif %}
                                            </td>
                                        {% endfor %}
                                    </tr>
                                    {% endfor %}
                                </table>
                            </div>
                        {% endif %}
                    </div>
                </div>
                {% endfor %}
            </div>
            {% endif %}
        </div>

        <div class="history-panel">
            <div class="panel-actions">
                <button type="button" class="action-btn btn-top" onclick="scrollToTop()">⬆️ 置頂</button>
                <button type="button" class="action-btn btn-clear" onclick="confirmClearHistory()">🗑️ 清除紀錄</button>
            </div>
            <div class="history-header" onclick="toggleHistory()">
                <span>📂 瀏覽紀錄</span><span>▼</span>
            </div>
            <div class="history-content" id="historyContent">
                {% for uid, hist in history.items()|reverse %}
                    <div class="history-item {% if uid == current_id %}active{% endif %}">
                        <div onclick="window.location.href='/?id={{ uid }}'" style="cursor: pointer; font-weight:bold; color: #2980b9;">
                            {{ hist.filename }} <br>
                            <span class="history-time">{{ hist.time }}</span>
                        </div>
                        <ul style="margin: 6px 0 0 0; padding-left: 14px; font-size: 12px; color: #555;">
                            {% for s_name, s_data in hist.sheets.items() %}
                                <li onclick="window.location.href='/?id={{ uid }}#sheet-{{ loop.index }}'" style="cursor: pointer; padding: 2px 0; text-decoration: underline;">
                                    {{ s_name }} 
                                    {% if s_data.error_list|length == 0 and not s_data.correction_list %}
                                        <span style="color: #27ae60; font-weight: bold;">(✅)</span>
                                    {% else %}
                                        <span style="color: #c0392b; font-weight: bold;">(❌ {{ s_data.error_list|length }})</span>
                                    {% endif %}
                                </li>
                            {% endfor %}
                        </ul>
                    </div>
                {% else %}
                    <div style="padding: 15px; text-align: center; color: #999; font-size: 12px;">尚無紀錄</div>
                {% endfor %}
            </div>
        </div>
    </div>
</body>
</html>
"""

# 背景處理工作緒
def background_process_excel(task_id, filepath, original_filename):
    try:
        gc.enable()
        
        wb_data = openpyxl.load_workbook(filepath, data_only=True)
        wb_formula = openpyxl.load_workbook(filepath, data_only=False)
        
        sheets_data = {}
        skipped_sheets = []
        sheet_names = wb_data.sheetnames
        total_sheets = max(len(sheet_names), 1)
        
        for idx, sheet_name in enumerate(sheet_names):
            progress = int((idx / total_sheets) * 100)
            tasks_db[task_id]['progress'] = progress
            tasks_db[task_id]['current_sheet'] = sheet_name

            # 需求 3：自動跳過特定工作表
            if should_skip_sheet(sheet_name):
                skipped_sheets.append(sheet_name)
                continue

            ws_data = wb_data[sheet_name]
            ws_formula = wb_formula[sheet_name]
            
            error_list = []
            map_data = {}
            correction_list = []
            running_correct_p = 0
            max_col = 19
            
            # 解析列印範圍（支援多頁列印範圍取最大列數）
            excess_rows = False
            print_area = ws_data.print_area
            if print_area and isinstance(print_area, str):
                areas = print_area.split(',')
                found_rows = []
                for area in areas:
                    try:
                        end_coord = area.split(':')[1] if ':' in area else area
                        match = re.search(r'\d+', end_coord)
                        if match:
                            found_rows.append(int(match.group()))
                    except Exception:
                        pass
                if found_rows:
                    max_row = max(found_rows)
                else:
                    max_row = min(ws_data.max_row, 78)
                    excess_rows = ws_data.max_row > 78
            else:
                max_row = min(ws_data.max_row, 78)
                excess_rows = ws_data.max_row > 78
            
            merged_ranges = list(ws_data.merged_cells.ranges)

            # ---------------- 【需求 4：檢核 B、C、J~S 欄寬】 ----------------
            width_report, width_errors = get_column_widths_info(ws_formula, DISPLAY_COLS)
            for col_l, w_msg in width_errors.items():
                error_list.append(f"📏 {col_l}欄欄寬: {w_msg}")

            # ---------------- 【需求 2：T 欄「合計」之 V 欄加總驗算與 S7 面積比對】 ----------------
            s7_extra_errors = []
            t_total_row = None
            scan_max_row = min(ws_data.max_row, 500)
            for r_idx in range(2, scan_max_row + 1):
                t_val_str = str(ws_data.cell(row=r_idx, column=20).value or "").strip()
                if "合計" in t_val_str:
                    t_total_row = r_idx
                    break

            if t_total_row is not None:
                v_sum = 0.0
                for r_idx in range(2, t_total_row):
                    v_raw = ws_data.cell(row=r_idx, column=22).value
                    if v_raw is not None and str(v_raw).strip() != "":
                        try:
                            v_sum += float(v_raw)
                        except Exception:
                            pass
                v_sum = round(v_sum, 4)

                v_total_raw = ws_data.cell(row=t_total_row, column=22).value
                s7_raw = get_cell_value_safe(ws_data, 7, 19, merged_ranges)

                try:
                    v_total_float = float(v_total_raw) if (v_total_raw is not None and str(v_total_raw).strip() != "") else None
                except Exception:
                    v_total_float = None

                try:
                    s7_float = float(s7_raw) if (s7_raw is not None and str(s7_raw).strip() != "") else None
                except Exception:
                    s7_float = None

                v_sum_mismatch = (v_total_float is None) or (abs(v_total_float - v_sum) > 0.01)
                s7_mismatch = (
                    (s7_float is None)
                    or (abs(s7_float - v_sum) > 0.01)
                    or (v_total_float is not None and abs(s7_float - v_total_float) > 0.01)
                )

                if v_sum_mismatch:
                    correction_list.append({
                        "row": f"V{t_total_row} (T{t_total_row}合計)",
                        "type": f"V2～V{t_total_row - 1} 面積加總驗算",
                        "original": str(v_total_raw if v_total_raw is not None else "(空)"),
                        "correct": f"{v_sum:g}"
                    })
                    s7_extra_errors.append(
                        f"T{t_total_row}合計列之 V{t_total_row} ({v_total_raw if v_total_raw is not None else '空'}) 與 V2～V{t_total_row - 1} 加總 ({v_sum:g}) 不符"
                    )

                if s7_mismatch:
                    correction_list.append({
                        "row": "S7",
                        "type": f"S7 面積與 V2～V{t_total_row - 1} 加總比對",
                        "original": str(s7_raw if s7_raw is not None else "(空)"),
                        "correct": f"{v_sum:g}"
                    })
                    s7_extra_errors.append(
                        f"S7 數值 ({s7_raw if s7_raw is not None else '空'}) 與 V2～V{t_total_row - 1} 加總 ({v_sum:g}) 不符"
                    )

            # 確定 S7 在視覺化網格上的標紅目標位置（支援合併儲存格）
            s7_target_row, s7_target_col = 7, 19
            for mr in merged_ranges:
                min_col, min_row, max_mr_col, mr_max_row = mr.bounds
                if min_row <= 7 <= mr_max_row and min_col <= 19 <= max_mr_col:
                    if min_col in DISPLAY_COLS:
                        s7_target_row, s7_target_col = min_row, min_col
                    break

            # 讀取 M1 (公有地) 與 E7 (承租)
            m1_val = str(get_cell_value_safe(ws_data, 1, 13, merged_ranges) or "").strip()
            e7_val = str(get_cell_value_safe(ws_data, 7, 5, merged_ranges) or "").strip()
            is_public_land = ("公有地" in m1_val)
            is_leased = ("承租" in e7_val)
            is_direct_survey = ("逕為查估" in m1_val)

            # ---------------- 【預掃描「小計／合計」列：檢核 J欄面積合計 vs S7 與 M1「逕為查估」】 ----------------
            summary_r_errors = {}        # {(target_row, target_col): [err_msg, ...]}
            summary_r_skip_rule9 = set() # 由面積規則接管之列，避免重複觸發一般備註第 9 項

            def add_summary_r_err(r_idx, msg):
                anchor_r, anchor_c = resolve_merged_anchor(r_idx, 18, merged_ranges)
                if anchor_c not in DISPLAY_COLS:
                    anchor_r, anchor_c = r_idx, 18
                summary_r_errors.setdefault((anchor_r, anchor_c), []).append(msg)

            s7_area_dec = to_decimal(get_cell_value_safe(ws_data, 7, 19, merged_ranges))
            if s7_area_dec is not None:
                s7_area_dec = custom_round(s7_area_dec, 4)

            all_summary_rows = []
            pending_subtotals = []
            total_groups = []  # [(total_row, j_total_dec, [該組所有小計與合計列]), ...]

            for r_scan in range(10, max_row + 1):
                if is_vertical_merge_continuation(r_scan, 2, merged_ranges):
                    continue
                b_raw_scan = get_cell_value_safe(ws_data, r_scan, 2, merged_ranges)
                b_clean_scan = re.sub(r'\s+', '', str(b_raw_scan or ""))
                is_sub = ("小計" in b_clean_scan)
                is_tot = ("合計" in b_clean_scan)

                if is_sub or is_tot:
                    all_summary_rows.append(r_scan)
                if is_sub and not is_tot:
                    pending_subtotals.append(r_scan)
                elif is_tot:
                    j_tot_raw = get_cell_value_safe(ws_data, r_scan, 10, merged_ranges)
                    j_tot_dec = to_decimal(j_tot_raw)
                    total_groups.append((r_scan, j_tot_dec, pending_subtotals + [r_scan]))
                    pending_subtotals = []

            # 規則 1：J 欄面積合計與 S7 面積 / S7*1.2 比對，檢核對應「小計／合計」列之 R 欄
            if s7_area_dec is not None:
                s7_max_1_2 = custom_round(s7_area_dec * Decimal('1.2'), 2)
                s7_disp = format_dec(s7_area_dec)
                max_disp = format_dec(s7_max_1_2)
                forbidden_area_kws = ("正常種植,最大種植面積", "正常種植，最大種植面積", "正常種植", "最大種植面積")

                for tot_r, j_tot_dec, grp_rows in total_groups:
                    if j_tot_dec is None:
                        continue
                    j_tot_disp = format_dec(custom_round(j_tot_dec, 4))

                    if j_tot_dec <= s7_area_dec:
                        for target_r in grp_rows:
                            summary_r_skip_rule9.add(target_r)
                            r_val_str = str(get_cell_value_safe(ws_data, target_r, 18, merged_ranges) or "").strip()
                            if any(kw in r_val_str for kw in forbidden_area_kws):
                                add_summary_r_err(
                                    target_r,
                                    f"J{tot_r}面積合計({j_tot_disp})未超過S7({s7_disp})，R欄不應出現「正常種植／最大種植面積」字眼"
                                )
                    elif j_tot_dec <= s7_max_1_2:
                        for target_r in grp_rows:
                            summary_r_skip_rule9.add(target_r)
                            r_val_str = str(get_cell_value_safe(ws_data, target_r, 18, merged_ranges) or "").strip()
                            if not has_valid_max_area_remark(r_val_str, s7_area_dec, s7_max_1_2):
                                add_summary_r_err(
                                    target_r,
                                    f"J{tot_r}面積合計({j_tot_disp})超過S7({s7_disp})且未超過1.2倍({max_disp})，"
                                    f"R欄應出現「正常種植,最大種植面積 {s7_disp}*1.2={max_disp}㎡」"
                                )
                    else:
                        # 需求 2：J 欄面積合計超過 S7 的 1.2 倍 (四捨五入至小數點第二位)，所有小計/合計列之 R 欄應出現「超植」
                        for target_r in grp_rows:
                            r_val_str = str(get_cell_value_safe(ws_data, target_r, 18, merged_ranges) or "").strip()
                            if "超植" not in r_val_str:
                                add_summary_r_err(
                                    target_r,
                                    f"超植檢核：J{tot_r}面積合計({j_tot_disp})超過S7的1.2倍({max_disp})，R欄應出現「超植」"
                                )

            # 規則 2：若 M1 包含「逕為查估」，所有「小計／合計」列之 R 欄皆應出現「逕為查估」
            if is_direct_survey:
                for target_r in all_summary_rows:
                    r_val_str = str(get_cell_value_safe(ws_data, target_r, 18, merged_ranges) or "").strip()
                    if "逕為查估" not in r_val_str:
                        add_summary_r_err(target_r, "M1包含「逕為查估」，R欄應出現「逕為查估」")

            for row in range(1, max_row + 1):
                row_calc_errors = {c: [] for c in range(1, max_col + 1)}
                row_special_flags = {c: False for c in range(1, max_col + 1)}

                # 掛載 S7 面積異常錯誤
                if row == s7_target_row and s7_extra_errors:
                # 掛載「小計／合計」列之 R 欄面積與逕為查估檢核錯誤
                for (err_r, err_c), err_msgs in summary_r_errors.items():
                    if err_r == row:
                        row_calc_errors[err_c].extend(err_msgs)
                    row_calc_errors[s7_target_col].extend(s7_extra_errors)
                
                # 完整讀取包含隱藏欄 (A、E、F 等) 在內的數值
                col_A_val = str(ws_data.cell(row=row, column=1).value or "").strip()
                col_B_val = str(ws_data.cell(row=row, column=2).value or "").strip()
                col_E_val = str(ws_data.cell(row=row, column=5).value or "").strip()
                col_F_val = str(ws_data.cell(row=row, column=6).value or "").strip()
                col_R_val = str(ws_data.cell(row=row, column=18).value or "").strip()

                # ---------------- 【需求 5：R10 之後備註文字完整性檢核】 ----------------
                if row >= 10 and col_R_val:
                    remark_errs = check_remark_completeness(col_R_val, skip_rule9=(row in summary_r_skip_rule9))
                    if remark_errs:
                        row_calc_errors[18].extend(remark_errs)

                # R 欄含「超植」或「邊緣界址」時，J 欄應顯示 0
                has_overplant = ("超植" in col_R_val)
                has_border_issue = ("邊緣界址" in col_R_val)
                is_j_zero_required = (row >= 10) and (has_overplant or has_border_issue)

                has_col_A_id = (
                    row >= 10
                    and col_A_val != ""
                    and not any(kw in col_A_val for kw in ["編號", "合計", "小計", "總計", "備註", "說明", "複估"])
                )

                if is_j_zero_required:
                    j_val = ws_data.cell(row=row, column=10).value
                    if j_val is None or str(j_val).strip() == "":
                        row_calc_errors[10].append("R欄含超植或邊緣界址，J欄應顯示 0 (目前為空白)")
                    else:
                        try:
                            if abs(float(j_val) - 0) > 0.001:
                                row_calc_errors[10].append("R欄含超植或邊緣界址，J欄應顯示 0")
                        except Exception:
                            row_calc_errors[10].append("格式非數字，J欄應顯示 0")

                # M1 含「公有地」與 E7「承租」對 O 欄之檢核
                if is_public_land and has_col_A_id:
                    if has_overplant:
                        expected_o = 0.0
                        expected_o_str = "0"
                        o_err_reason = "R欄含超植，O欄應顯示 0"
                    elif not is_leased:
                        expected_o = 0.5
                        expected_o_str = "0.5"
                        o_err_reason = "M1含公有地且E7無承租，O欄應為 0.5"
                    else:
                        expected_o = 1.0
                        expected_o_str = "1.0"
                        o_err_reason = "M1含公有地且E7含承租，O欄應為 1.0"

                    o_cell_val = ws_data.cell(row=row, column=15).value
                    if o_cell_val is None or str(o_cell_val).strip() == "":
                        row_calc_errors[15].append(f"{o_err_reason} (目前為空白)")
                    else:
                        try:
                            if abs(float(o_cell_val) - expected_o) > 0.001:
                                row_calc_errors[15].append(f"數值錯誤 ({o_err_reason})")
                        except Exception:
                            row_calc_errors[15].append(f"格式非數字，應為 {expected_o_str}")

                # B 欄合計列檢核
                if any(kw in col_B_val for kw in ["合計", "複估增加", "複估新增"]):
                    p_val = ws_data.cell(row=row, column=16).value
                    try:
                        p_val_float = float(p_val) if p_val is not None else 0
                    except Exception:
                        p_val_float = 0
                    
                    if abs(p_val_float - running_correct_p) > 0.1:
                        correction_list.append({
                            "row": f"第 {row} 列 (P{row})",
                            "type": f"B欄：{col_B_val} 金額核對",
                            "original": f"{p_val_float:,.0f}",
                            "correct": f"{running_correct_p:,.0f}"
                        })
                        row_calc_errors[16].append("總計金額與系統加總不符")
                    running_correct_p = 0
                
                # 農作物資料庫與金額檢核
                crop_key = (col_E_val, col_F_val)
                if crop_key in CROP_DB:
                    db = CROP_DB[crop_key]
                    try:
                        k_qty = float(ws_data.cell(row=row, column=11).value or 0)
                    except Exception:
                        k_qty = 0
                    try:
                        o_rate = float(ws_data.cell(row=row, column=15).value or 0)
                    except Exception:
                        o_rate = 0
                        
                    l_val = str(ws_data.cell(row=row, column=12).value or "").strip()
                    m_val = ws_data.cell(row=row, column=13).value
                    try:
                        m_val = float(m_val) if m_val is not None else 0
                    except Exception:
                        m_val = 0

                    if l_val != db["unit"]:
                        row_calc_errors[12].append(f"應為「{db['unit']}」")
                    
                    db_price = db["price"]
                    db_price_str = str(db_price)
                    has_3_decimals = '.' in db_price_str and len(db_price_str.split('.')[1]) >= 3
                    
                    if abs(m_val - db_price) > 0.001:
                        if has_3_decimals:
                            row_calc_errors[13].append(f"此項目單價須至小數點第三位 (正確應為 {db_price})")
                            row_special_flags[13] = True
                        else:
                            row_calc_errors[13].append(f"應為 {db_price}")

                    if not is_j_zero_required:
                        correct_j = custom_round(db["unitArea"] * k_qty, ndigits=2)
                        j_val = ws_data.cell(row=row, column=10).value
                        try:
                            if abs(float(j_val or 0) - correct_j) > 0.01:
                                row_calc_errors[10].append(f"數值錯誤，應為 {correct_j}")
                        except Exception:
                            row_calc_errors[10].append("格式非數字")

                    correct_n = custom_round(k_qty * db["price"], ndigits=0)
                    correct_p = custom_round(correct_n * o_rate, ndigits=0)

                    n_val = ws_data.cell(row=row, column=14).value
                    try:
                        if abs(float(n_val or 0) - correct_n) > 0.1:
                            row_calc_errors[14].append(f"運算錯誤，應為 {correct_n}")
                    except Exception:
                        row_calc_errors[14].append("格式非數字")

                    p_val = ws_data.cell(row=row, column=16).value
                    try:
                        if abs(float(p_val or 0) - correct_p) > 0.1:
                            row_calc_errors[16].append(f"運算錯誤，應為 {correct_p}")
                    except Exception:
                        row_calc_errors[16].append("格式非數字")

                    running_correct_p += correct_p

                # ---------------- 【視覺化網格寫入（僅針對 DISPLAY_COLS 呈現）】 ----------------
                for col in DISPLAY_COLS:
                    cell_formula = ws_formula.cell(row=row, column=col)
                    cell_data = ws_data.cell(row=row, column=col)
                    coord = cell_formula.coordinate
                    
                    is_phantom = False
                    eff_bottom_row = row
                    
                    for mr in merged_ranges:
                        min_col, min_row, max_mr_col, mr_max_row = mr.bounds
                        if min_row <= row <= mr_max_row and min_col <= col <= max_mr_col:
                            if row == min_row and col == min_col:
                                eff_bottom_row = mr_max_row
                            else:
                                is_phantom = True
                            break

                    # 若為 S7 強制錯誤提示格，即使原屬合併副格仍顯示錯誤內容
                    is_forced_err = len(row_calc_errors[col]) > 0

                    if is_phantom and not is_forced_err:
                        map_data[(row, col)] = {'status': 'empty', 'text': ''}
                        continue

                    raw_val = get_cell_value_safe(ws_data, row, col, merged_ranges) if is_forced_err else cell_data.value

                    if raw_val is None or str(raw_val).strip() == "":
                        if row_calc_errors[col]:
                            tooltip_msg, log_msg = sort_and_format_errors(row_calc_errors[col])
                            map_data[(row, col)] = {'status': 'error', 'text': '(空)', 'error': tooltip_msg}
                            error_list.append(f"❌ {coord}: {log_msg}")
                        else:
                            map_data[(row, col)] = {'status': 'empty', 'text': ''}
                        continue
                            error_list.append(f"❌ {coord}: {err_msg}")
                        else:
                            map_data[(row, col)] = {'status': 'empty', 'text': ''}
                        continue

                    val_str = str(raw_val).strip()
                    errors = row_calc_errors[col].copy()
                    is_special = row_special_flags[col]

                    # 需求 1：預設關閉猜測式字體／底線檢查
                    if ENABLE_STYLE_CHECK:
                        font = cell_formula.font
                        border = cell_formula.border
                        font_size = font.size if font else None

                        ref_row = 10 + ((row - 10) % 17) if row >= 10 else row
                        eff_ref_row = 10 + ((eff_bottom_row - 10) % 17) if eff_bottom_row >= 10 else eff_bottom_row

                        if col == 1 and row <= 9:
                            pass
                        elif row <= 2 and col <= 17:
                            if font_size != 15: errors.append(f"應為 15pt (目前 {font_size}pt)")
                        elif row == 8 and col == 15:
                            if font_size != 10: errors.append(f"應為 10pt (目前 {font_size}pt)")
                        elif 21 <= ref_row <= 25 and 3 <= col <= 19:
                            if font_size != 10: errors.append(f"應為 10pt (目前 {font_size}pt)")
                        else:
                            if font_size != 12: errors.append(f"字體應為 12pt (目前 {font_size}pt)")

                        is_no_bottom_border = (21 <= eff_ref_row <= 24) or (eff_ref_row == 26)
                        if is_no_bottom_border:
                            if border and border.bottom and border.bottom.style: errors.append("不應有底線")
                        else:
                            if row >= 10:
                                if not border or not border.bottom or not border.bottom.style: errors.append("缺底線")

                    # 因欄位精簡後空間更寬敞，提高截斷字數讓數值與備註更清楚
                    max_len = 10 if col in (2, 3, 18) else 8
                    display_text = val_str[:max_len] + '..' if len(val_str) > max_len else val_str
                    
                    if errors:
                        tooltip_msg, log_msg = sort_and_format_errors(errors)
                        status = 'special' if is_special else 'error'
                        map_data[(row, col)] = {'status': status, 'text': display_text, 'error': tooltip_msg}
                        error_list.append(f"{'🟪' if is_special else '❌'} {coord}: {log_msg}")
                    else:
                        map_data[(row, col)] = {'status': 'valid', 'text': display_text}
            
            sheets_data[sheet_name] = {
                'map_data': map_data,
                'error_list': error_list,
                'correction_list': correction_list,
                'width_report': width_report,
                'width_errors': width_errors,
                'display_cols': DISPLAY_COLS,
                'max_row': max_row,
                'excess_rows': excess_rows
            }

            del ws_data
            del ws_formula
            gc.collect()

        wb_data.close()
        wb_formula.close()
        del wb_data
        del wb_formula
        gc.collect()

        record_id = str(uuid.uuid4())[:8]
        history_db[record_id] = {
            'filename': original_filename,
            'time': time.strftime("%H:%M:%S"),
            'sheets': sheets_data,
            'skipped_sheets': skipped_sheets
        }
        
        tasks_db[task_id]['status'] = 'completed'
        tasks_db[task_id]['record_id'] = record_id

    except Exception as e:
        tasks_db[task_id]['status'] = 'error'
        tasks_db[task_id]['message'] = str(e)
    finally:
        if os.path.exists(filepath):
            try:
                os.remove(filepath)
            except Exception:
                pass


# --- 路由設定 ---

@app.route("/", methods=["GET"])
def index():
    record_id = request.args.get('id')
    if record_id and record_id in history_db:
        return render_template_string(
            HTML_TEMPLATE,
            record=history_db[record_id],
            history=history_db,
            current_id=record_id,
            get_col_letter=openpyxl.utils.get_column_letter,
            width_offset=COL_WIDTH_XML_OFFSET,
            width_tol=COL_WIDTH_TOLERANCE
        )
    return render_template_string(
        HTML_TEMPLATE,
        record=None,
        history=history_db,
        current_id=None,
        width_offset=COL_WIDTH_XML_OFFSET,
        width_tol=COL_WIDTH_TOLERANCE
    )

@app.route("/upload", methods=["POST"])
def upload():
    file = request.files.get("excel_file")
    if file and (file.filename.endswith('.xlsx') or file.filename.endswith('.xlsm')):
        task_id = str(uuid.uuid4())
        
        temp_dir = tempfile.gettempdir()
        filepath = os.path.join(temp_dir, f"{task_id}_{file.filename}")
        file.save(filepath)
        
        tasks_db[task_id] = {'status': 'processing', 'progress': 0, 'current_sheet': ''}
        
        thread = threading.Thread(target=background_process_excel, args=(task_id, filepath, file.filename))
        thread.start()
        
        return jsonify({"task_id": task_id})
    return jsonify({"error": "不支援的檔案格式"})

@app.route("/status/<task_id>", methods=["GET"])
def task_status(task_id):
    task = tasks_db.get(task_id)
    if task:
        return jsonify(task)
    return jsonify({"status": "error", "message": "找不到該任務"})

@app.route("/clear_history", methods=["POST"])
def clear_history():
    """清除所有歷史紀錄與已完成的任務快取，並強制回收記憶體"""
    history_db.clear()
    finished_tasks = [tid for tid, t in tasks_db.items() if t.get('status') != 'processing']
    for tid in finished_tasks:
        del tasks_db[tid]
    gc.collect()
    return jsonify({"status": "cleared"})

if __name__ == "__main__":
    app.run(debug=True, port=5000)