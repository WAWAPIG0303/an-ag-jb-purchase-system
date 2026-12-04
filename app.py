import streamlit as st
import pandas as pd
import numpy as np
import re, io, json, zipfile, base64, requests
from copy import copy, deepcopy
from pathlib import Path
from PIL import Image
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break, RowBreak
import cv2
from rapidocr_onnxruntime import RapidOCR

st.set_page_config(page_title="四品牌採購系統", page_icon="🧾", layout="wide")

BRAND_OPTIONS = {
    "AN": "AN｜8碼主貨號",
    "AG": "AG｜13碼完整貨號",
    "JB": "JB｜8碼主貨號",
    "CLOUDY": "CLOUDY｜8碼主貨號",
}
brand = st.sidebar.radio(
    "選擇品牌",
    list(BRAND_OPTIONS),
    format_func=lambda x: BRAND_OPTIONS[x],
    key="selected_brand",
)

st.sidebar.caption("版本：2026-12-04｜CLOUDY內褲9、襪子配件7")

# 切換品牌時清除畫面暫存，避免把上一品牌的照片或輸出帶過來。
if st.session_state.get("active_brand") != brand:
    st.session_state["active_brand"] = brand
    st.session_state["ocr_df"] = None
    st.session_state["generated_zip"] = None
    st.session_state.pop("editor", None)
    st.session_state.pop("images", None)
    for state_key in list(st.session_state.keys()):
        if str(state_key).startswith(("AN_summary_","AG_summary_","JB_summary_","CLOUDY_summary_")):
            st.session_state.pop(state_key, None)
        if str(state_key).endswith("_summary_editor"):
            st.session_state.pop(state_key, None)
        if str(state_key).endswith("_note2_editor"):
            st.session_state.pop(state_key, None)

st.title(f"🧾 {brand} 採購系統")
if brand in ("AN", "CLOUDY"):
    st.caption("商品照片 OCR → 資料複查 → 8碼主貨號 → 採購單＋商品基本資料")
elif brand == "AG":
    st.caption("商品照片 OCR → 資料複查 → 13碼完整貨號 → 採購單＋商品基本資料")
else:
    st.caption("商品照片 OCR → 資料複查 → 8碼主貨號／10碼商品型號 → 採購單＋商品基本資料")

# -------------------------
# 基本函式
# -------------------------
def clean(v):
    if v is None:
        return ""
    return re.sub(r"\s+", "", str(v)).upper()

def lookup_vendor_code(name, vendor_map):
    """Match a saved supplier name without guessing similar suppliers."""
    normalized = clean(name)
    if not normalized:
        return ""
    codes = {str(code).strip() for saved_name, code in vendor_map.items()
             if clean(saved_name) == normalized and str(code).strip()}
    return next(iter(codes)) if len(codes) == 1 else ""


def sync_batch_vendor_code(brand, vendor_map):
    st.session_state[f"{brand}_batch_vendor_code"] = lookup_vendor_code(
        st.session_state.get(f"{brand}_batch_vendor", ""), vendor_map
    )


def normalize_color(v):
    x = str(v or "").strip()
    return x[:-1] if x.endswith("色") else x

def read_excel_bytes(uploaded_file):
    return uploaded_file.getvalue()

def read_lookup(data, kind):
    raw = pd.read_excel(io.BytesIO(data), header=None, dtype=str).fillna("")
    result = {}
    for _, row in raw.iterrows():
        vals = [str(x).strip() for x in row.tolist() if str(x).strip()]
        if len(vals) < 2:
            continue
        a, b = vals[0], vals[1]
        joined = clean(a + b)
        if kind == "vendor":
            if "廠商代碼" in joined or "廠商名稱" in joined:
                continue
            if re.fullmatch(r"(?:\d{3,}|[A-Z]+\d+)", clean(a)):
                result[clean(b)] = a
            elif re.fullmatch(r"(?:\d{3,}|[A-Z]+\d+)", clean(b)):
                result[clean(a)] = b
        else:
            if re.fullmatch(r"\d+", clean(a)):
                result[clean(a)] = b
            elif re.fullmatch(r"\d+", clean(b)):
                result[clean(b)] = a
    return result

def read_color_lookup(data):
    raw = pd.read_excel(io.BytesIO(data), header=None, dtype=str).fillna("")
    cmap = {}
    for _, r in raw.iterrows():
        vals = [str(x).strip() for x in r.tolist() if str(x).strip()]
        if len(vals) >= 2 and "代號" not in "".join(vals):
            a, b = vals[0], vals[1]
            if re.fullmatch(r"\d+", a):
                cmap[normalize_color(b)] = a.zfill(2)
            elif re.fullmatch(r"\d+", b):
                cmap[normalize_color(a)] = b.zfill(2)
    return cmap

CATEGORY_PRODUCT_CODE = {
    "上衣":"1","短洋":"2","長洋":"3","褲子":"4",
    "裙子":"5","外套":"6","配件":"7","套裝":"8"
}

# CLOUDY 的商品代碼獨立於其他品牌；襪子與配件共用7碼流水號。
CLOUDY_CATEGORY_PRODUCT_CODE = {**CATEGORY_PRODUCT_CODE, "襪子": "7", "內褲": "9"}
ACTIVE_CATEGORY_PRODUCT_CODE = CLOUDY_CATEGORY_PRODUCT_CODE if brand == "CLOUDY" else CATEGORY_PRODUCT_CODE

# CLOUDY 網店分類依官方後台名稱，畫面可校正完整路徑與符號。
CLOUDY_SHOP_ONLINE_CATEGORY = "Cloudy☁️ / 居家睡衣系列"
CLOUDY_SHOP_LEGACY_ONLINE_CATEGORIES = (
    "Cloudy☁ / 居家睡衣系列>全系列商品☁",
    "Cloudy☁️ / 居家睡衣系列>全系列商品☁️",
)
CLOUDY_SHOP_POS_CATEGORIES = ("CLOUDY睡衣", "CLOUDY上衣", "CLOUDY下身", "CLOUDY內褲", "CLOUDY襪子", "CLOUDY小物")

# AN SHOPLINE 匯入設定
SHOP_PUBLIC_IMAGE = "https://img.shoplineapp.com/media/image_clips/6a7d8e3b248714806e198141/original.jpg?1786613306=&owner_id=6303abd11e74450050ed2473"
SHOP_MEMBER_PRICES = {
    780:(741,718,702), 880:(836,810,792), 980:(931,902,882),
    1080:(1026,994,972), 1090:(1036,1003,981), 1180:(1121,1086,1062),
    1280:(1216,1178,1152), 1380:(1311,1270,1242), 1480:(1406,1362,1332),
    1580:(1501,1454,1422), 1680:(1596,1546,1512), 1780:(1691,1638,1602),
    1880:(1786,1730,1692), 1980:(1881,1822,1782), 2080:(1976,1914,1872),
    2180:(2071,2006,1962), 2280:(2166,2098,2052), 2380:(2261,2190,2142),
    2480:(2356,2282,2232), 2580:(2451,2374,2322),
}
AN_SHOP_ONLINE_CATEGORIES = (
    "All Products / 所有商品>Top / 上身",
    "All Products / 所有商品>Top / 上身>Two piece / 兩件式",
    "All Products / 所有商品>Top / 上身>Knit / Sweater / 針織 / 毛衣",
    "All Products / 所有商品>Top / 上身>Bra top / 胸墊背心",
    "All Products / 所有商品>Top / 上身>Tank / 背心",
    "All Products / 所有商品>Top / 上身>Shirt / 襯衫",
    "All Products / 所有商品>Top / 上身>Short sleeve / 短袖上衣",
    "All Products / 所有商品>Top / 上身>Long sleeve / 長袖上衣",
    "All Products / 所有商品>Bottom / 下身",
    "All Products / 所有商品>Bottom / 下身>Skirt / 裙裝",
    "All Products / 所有商品>Bottom / 下身>Shorts / 短褲",
    "All Products / 所有商品>Bottom / 下身>Pants / 長褲",
    "All Products / 所有商品>Outerwear / 外套",
    "All Products / 所有商品>One piece / 連身",
    "All Products / 所有商品>One piece / 連身>Set/套裝",
    "All Products / 所有商品>One piece / 連身>Jumpsuit / 連身褲",
    "All Products / 所有商品>One piece / 連身>Dress / 洋裝",
    "All Products / 所有商品>Acc / 配件",
    "All Products / 所有商品>Acc / 配件>Other / 帽子配件",
    "All Products / 所有商品>Acc / 配件>Shoes / 鞋子",
    "All Products / 所有商品>Bag / 包包",
)
AN_SHOP_POS_CATEGORIES = ("上衣", "短褲", "長褲", "短洋", "長洋", "短裙", "長裙", "外套", "套裝", "AN鞋", "袋", "配件")
SHOP_CLASSIFICATIONS = {
    "上衣": (AN_SHOP_ONLINE_CATEGORIES[0], "上衣"),
    "短洋": (AN_SHOP_ONLINE_CATEGORIES[16], "短洋"),
    "長洋": (AN_SHOP_ONLINE_CATEGORIES[16], "長洋"),
    "短褲": (AN_SHOP_ONLINE_CATEGORIES[10], "短褲"),
    "長褲": (AN_SHOP_ONLINE_CATEGORIES[11], "長褲"),
    "短裙": (AN_SHOP_ONLINE_CATEGORIES[9], "短裙"),
    "長裙": (AN_SHOP_ONLINE_CATEGORIES[9], "長裙"),
    "外套": (AN_SHOP_ONLINE_CATEGORIES[12], "外套"),
    "配件": (AN_SHOP_ONLINE_CATEGORIES[17], "配件"),
    "套裝": (AN_SHOP_ONLINE_CATEGORIES[14], "套裝"),
}


@st.cache_resource(show_spinner="第一次啟動 OCR 需要載入免費模型，請稍候…")
def get_reader():
    return RapidOCR()

def label_value(text, labels, pattern):
    for label in labels:
        m = re.search(re.escape(label) + r"\s*[:：]?\s*" + pattern, text, re.I)
        if m:
            return m.group(1).strip()
    return ""

def center(box):
    return (int(sum(p[0] for p in box)/4), int(sum(p[1] for p in box)/4))

def local_brightness(image, box):
    xs=[int(p[0]) for p in box]; ys=[int(p[1]) for p in box]
    pad=5
    x1=max(0,min(xs)-pad); x2=min(image.shape[1],max(xs)+pad)
    y1=max(0,min(ys)-pad); y2=min(image.shape[0],max(ys)+pad)
    crop=image[y1:y2,x1:x2]
    if not crop.size:
        return 0
    return float(np.median(cv2.cvtColor(crop,cv2.COLOR_BGR2GRAY)))

def normalize_ocr_text_for_variants(text):
    """
    顏色/尺碼/數量專用正規化。
    注意：這裡故意不使用類別/原編的簡繁正規化，避免互相影響。
    """
    s = str(text or "")
    s = s.replace("：", ":").replace("；", ";").replace("，", ",")
    s = s.replace("／", "/").replace("、", "/")
    s = re.sub(r"\s+", "", s)

    # 只處理顏色常見簡繁，不碰「類別」「原編」等欄位
    color_replacements = {
        "黑色": "黑", "黑": "黑",
        "白色": "白", "白": "白",
        "卡其色": "卡其", "卡其": "卡其",
        "咖啡色": "咖啡", "咖啡": "咖啡",
        "棕色": "棕", "棕": "棕",
        "灰色": "灰", "灰": "灰",
        "藍色": "藍", "蓝色": "藍", "蓝": "藍",
        "紅色": "紅", "红色": "紅", "红": "紅",
        "綠色": "綠", "绿色": "綠", "绿": "綠",
        "粉色": "粉", "粉": "粉",
        "米色": "米", "米": "米",
        "杏色": "杏", "杏": "杏",
        "駝色": "駝", "驼色": "駝", "驼": "駝",
        "紫色": "紫", "紫": "紫",
        "黃色": "黃", "黄色": "黃", "黄": "黃",
        "橘色": "橘", "橙色": "橘",
        "深灰色": "深灰", "深灰": "深灰",
        "淺灰色": "淺灰", "浅灰色": "淺灰", "浅灰": "淺灰",
        "深藍色": "深藍", "深蓝色": "深藍", "深蓝": "深藍",
        "淺藍色": "淺藍", "浅蓝色": "淺藍", "浅蓝": "淺藍",
        "米白色": "米白", "米白": "米白",
        "藏青色": "藏青", "藏青": "藏青",
    }
    for a, b in sorted(color_replacements.items(), key=lambda x: len(x[0]), reverse=True):
        s = s.replace(a, b)

    return s


def normalize_qty_token(token):
    """
    數量專用 OCR 修正：
    O/Q/D -> 0
    I/L/|/! -> 1
    Z -> 2
    S -> 5
    B -> 8
    只保留數字。
    """
    s = str(token or "").upper()
    trans = {
        "O":"0", "Q":"0", "D":"0",
        "I":"1", "L":"1", "|":"1", "!":"1",
        "Z":"2", "S":"5", "B":"8",
    }
    s = "".join(trans.get(ch, ch) for ch in s)
    s = re.sub(r"[^0-9]", "", s)
    return int(s) if s else None


def parse_size_qty_segment(segment):
    """
    尺寸+數量專用解析。
    尺寸固定接受 XS/S/M/L/XL/2XL/3XL/F，
    數量則只取尺寸後面緊鄰的 OCR 數字/常見誤判字元。
    """
    segment = str(segment or "").upper()
    results = []
    pos = 0

    size_tokens = ["XXXL", "3XL", "XXL", "2XL", "XL", "XS", "FREE", "S", "M", "L", "F"]

    while pos < len(segment):
        matched = False

        for token in size_tokens:
            if segment.startswith(token, pos):
                j = pos + len(token)

                # 容忍分隔符
                while j < len(segment) and segment[j] in ":xX*×-/":
                    j += 1

                # 數量最多抓 4 字元，避免吃到下一個尺寸
                k = j
                qty_chars = []
                while k < len(segment) and len(qty_chars) < 4:
                    ch = segment[k]
                    # 遇到下一個尺寸字母就停止
                    if ch in "SMLFX" and qty_chars:
                        break
                    if ch.isdigit() or ch in "OQDILZSB|!":
                        qty_chars.append(ch)
                        k += 1
                    else:
                        break

                qty = normalize_qty_token("".join(qty_chars))
                if qty is not None:
                    size = "F" if token == "FREE" else token
                    results.append((size, qty))
                    pos = k
                    matched = True
                    break

        if matched:
            continue

        pos += 1

    return results


def quantity_diagnostics(variants):
    """
    數量異常檢查（安全版）：
    - None / 空值：只提醒，不中斷 OCR
    - 0 或負數
    - > 999
    - 同一顏色下某尺寸數量與其他尺寸差異過大
    """
    warnings = []
    by_color = {}

    for item in variants:
        if len(item) < 3:
            continue

        color, size, qty = item[0], item[1], item[2]
        by_color.setdefault(color, []).append((size, qty))

        if qty is None or (isinstance(qty, str) and not qty.strip()):
            warnings.append(f"{color}-{size} 數量未辨識，請確認")
            continue

        try:
            q = int(float(qty))
        except (TypeError, ValueError):
            warnings.append(f"{color}-{size} 數量「{qty}」無法判讀，請確認")
            continue

        if q <= 0:
            warnings.append(f"{color}-{size} 數量異常：{q}")
        elif q > 999:
            warnings.append(f"{color}-{size} 數量疑似辨識錯誤：{q}")

    for color, rows in by_color.items():
        vals = []
        safe_rows = []

        for size, qty in rows:
            if qty is None or (isinstance(qty, str) and not qty.strip()):
                continue
            try:
                q = int(float(qty))
            except (TypeError, ValueError):
                continue
            if q > 0:
                vals.append(q)
                safe_rows.append((size, q))

        if len(vals) >= 3:
            sorted_vals = sorted(vals)
            med = sorted_vals[len(sorted_vals) // 2]

            if med > 0:
                for size, q in safe_rows:
                    if q >= med * 3 or q * 3 <= med:
                        warnings.append(
                            f"{color}-{size} 數量 {q} 與同色其他尺寸差異過大，請確認"
                        )

    return warnings


def parse_sizes_qty(text):
    """
    顏色 -> 尺寸 -> 數量 專用解析。
    支援：
      黑S40M40L40卡其S40M40L40
      黑 S40 M40 L40 / 卡其 S40 M40 L40
      黑:S40/M40/L40；卡其:S40/M40/L40
    """
    s = normalize_ocr_text_for_variants(text)

    color_names = [
        "深咖啡","淺咖啡","咖啡",
        "卡其",
        "深灰","淺灰","灰",
        "藏青","深藍","淺藍","藍",
        "米白","米",
        "粉","紅","綠","白","黑",
        "杏","駝","棕","紫","黃","橘"
    ]

    color_pat = "|".join(map(re.escape, sorted(color_names, key=len, reverse=True)))
    hits = list(re.finditer(color_pat, s))

    variants = []
    for i, hit in enumerate(hits):
        color = hit.group()
        seg_start = hit.end()
        seg_end = hits[i + 1].start() if i + 1 < len(hits) else len(s)
        segment = s[seg_start:seg_end]

        for size, qty in parse_size_qty_segment(segment):
            variants.append((color, size, qty))

    # 去除完全重複項目
    deduped = []
    seen = set()
    for item in variants:
        if item not in seen:
            seen.add(item)
            deduped.append(item)

    return deduped


def variant_parse_diagnostics(text, variants):
    """
    只檢查顏色/尺寸，不碰類別/原編正規化。
    """
    s = normalize_ocr_text_for_variants(text)

    known_colors = [
        "深咖啡","淺咖啡","咖啡","卡其",
        "深灰","淺灰","灰","藏青","深藍","淺藍","藍",
        "米白","米","粉","紅","綠","白","黑",
        "杏","駝","棕","紫","黃","橘"
    ]
    color_pat = "|".join(map(re.escape, sorted(known_colors, key=len, reverse=True)))
    hits = list(re.finditer(color_pat, s))

    parsed_by_color = {}
    for color, size, qty in variants:
        parsed_by_color.setdefault(color, set()).add(size)

    missing_colors = []
    missing_sizes = []

    for i, hit in enumerate(hits):
        color = hit.group()

        if color not in parsed_by_color:
            if color not in missing_colors:
                missing_colors.append(color)
            continue

        seg_end = hits[i + 1].start() if i + 1 < len(hits) else len(s)
        segment = s[hit.end():seg_end]
        expected_sizes = {size for size, qty in parse_size_qty_segment(segment)}

        for size in expected_sizes:
            if size not in parsed_by_color.get(color, set()):
                missing_sizes.append(f"{color}-{size}")

    return {
        "missing_colors": missing_colors,
        "missing_sizes": missing_sizes,
    }



def rapidocr_details(reader, image):
    """
    RapidOCR 結果轉成舊程式使用的 (box, text, confidence) 格式。
    """
    result, elapsed = reader(image)
    details = []
    if not result:
        return details

    for item in result:
        try:
            box, txt, score = item[0], item[1], item[2]
            details.append((box, str(txt), float(score)))
        except Exception:
            continue

    return details


def crop_text_region(image):
    """
    商品資訊通常集中在上半部，保留 65% 高度。
    """
    h, w = image.shape[:2]
    return image[:max(1, int(h * 0.65)), :]


def preprocess_text_region(region):
    """
    文字區適度放大 + 灰階對比強化。
    """
    h, w = region.shape[:2]
    max_width = 1500

    if w > max_width:
        scale = max_width / float(w)
        region = cv2.resize(
            region,
            (max_width, max(1, int(h * scale))),
            interpolation=cv2.INTER_AREA
        )
    else:
        scale = min(1.8, max_width / max(1, w))
        if scale > 1.10:
            region = cv2.resize(
                region,
                None,
                fx=scale,
                fy=scale,
                interpolation=cv2.INTER_CUBIC
            )

    gray = cv2.cvtColor(region, cv2.COLOR_BGR2GRAY)
    clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
    enhanced = clahe.apply(gray)

    return region, enhanced


def ocr_text_from_details(details):
    if not details:
        return ""

    ordered = sorted(
        details,
        key=lambda x: (center(x[0])[1], center(x[0])[0])
    )
    return " ".join(x[1] for x in ordered).replace("臺", "台")


def free_ocr_bundle(reader, image):
    """
    免費 RapidOCR 主流程：
    1. 原圖辨識一般欄位
    2. 上方文字區辨識顏色/尺碼/數量
    3. 對比強化文字區再辨識一次
    4. 選擇能拆出最多顏色/尺寸的結果
    """
    original_details = rapidocr_details(reader, image)
    original_text = ocr_text_from_details(original_details)

    region = crop_text_region(image)

    candidate_texts = []

    # 文字區原圖
    d1 = rapidocr_details(reader, region)
    t1 = ocr_text_from_details(d1)
    candidate_texts.append(t1)

    # 對比強化文字區
    _, enhanced = preprocess_text_region(region)
    d2 = rapidocr_details(reader, enhanced)
    t2 = ocr_text_from_details(d2)
    candidate_texts.append(t2)

    # 先用原圖做基準
    best_text = original_text
    best_variants = parse_sizes_qty(original_text)

    def _score(parsed):
        return (
            len(parsed),
            len({x[0] for x in parsed}) if parsed else 0,
            len({x[1] for x in parsed}) if parsed else 0,
        )

    best_score = _score(best_variants)

    for txt in candidate_texts:
        parsed = parse_sizes_qty(txt)
        score = _score(parsed)
        if score > best_score:
            best_text = txt
            best_variants = parsed
            best_score = score

    general_text = (original_text + " " + best_text).strip()

    return original_details, general_text, best_text, best_variants



def compact_ocr_text(text):
    s = str(text or "").replace("臺", "台").replace("：", ":")
    s = re.sub(r"\s+", "", s)

    replacements = {
        "类别": "類別",
        "类別": "類別",
        "分类": "分類",
        "品类": "品類",
        "类型": "類型",
        "原编": "原編",
        "原厂编号": "原廠編號",
        "原廠编号": "原廠編號",
        "原厂編號": "原廠編號",
        "款号": "款號",
        "型号": "型號",
        "货号": "貨號",
        "售价": "售價",
        "进价": "進價",
    }
    for a, b in replacements.items():
        s = s.replace(a, b)
    return s


def details_to_lines(details, y_tolerance=18):
    if not details:
        return []

    items = []
    for box, txt, conf in details:
        try:
            cx, cy = center(box)
            items.append((cy, cx, str(txt).strip()))
        except Exception:
            continue

    items.sort(key=lambda x: (x[0], x[1]))
    lines = []

    for cy, cx, txt in items:
        if not txt:
            continue
        if not lines or abs(cy - lines[-1]["y"]) > y_tolerance:
            lines.append({"y": cy, "items": [(cx, txt)]})
        else:
            lines[-1]["items"].append((cx, txt))
            lines[-1]["y"] = int((lines[-1]["y"] + cy) / 2)

    result = []
    for line in lines:
        line["items"].sort(key=lambda x: x[0])
        result.append(" ".join(t for _, t in line["items"]))
    return result


def normalize_category_candidate(value):
    digit_range = "1-9" if brand == "CLOUDY" else "1-8"
    x = clean(value)
    replacements = {"S":"5", "B":"8", "I":"1", "L":"1", "Z":"2"}
    x = replacements.get(x, x)
    m = re.search(rf"[{digit_range}]", x)
    return m.group(0) if m else ""


def extract_category_code_robust(all_text, details=None):
    digit_range = "1-9" if brand == "CLOUDY" else "1-8"
    zero_prefix = r"0?" if brand == "CLOUDY" else ""
    compact = compact_ocr_text(all_text)
    labels = ["類別", "分類", "品類", "類型"]
    label_alt = "|".join(map(re.escape, labels))

    # 標準數字
    m = re.search(rf"(?:{label_alt})(?:代碼)?[:#\-]?{zero_prefix}([{digit_range}])", compact, re.I)
    if m:
        return m.group(1)

    # OCR 常見誤判
    m = re.search(rf"(?:{label_alt})(?:代碼)?[:#\-]?([SBILZ])", compact, re.I)
    if m:
        fixed = normalize_category_candidate(m.group(1))
        if fixed:
            return fixed

    # 行級重組
    lines = details_to_lines(details or [])
    for i, line in enumerate(lines):
        cline = compact_ocr_text(line)
        if any(label in cline for label in labels):
            for label in labels:
                if label in cline:
                    tail = cline.split(label, 1)[1]
                    fixed = normalize_category_candidate(tail[:5])
                    if fixed:
                        return fixed
            if i + 1 < len(lines):
                fixed = normalize_category_candidate(compact_ocr_text(lines[i+1])[:3])
                if fixed:
                    return fixed

    # fuzzy fallback
    for pat in [
        rf"(?:別|别)([{digit_range}])",
        r"(?:別|别)([SBILZ])",
        rf"(?:類|类)[^\dSBILZ]{{0,2}}([{digit_range}SBILZ])",
    ]:
        m = re.search(pat, compact, re.I)
        if m:
            fixed = normalize_category_candidate(m.group(1))
            if fixed:
                return fixed

    return ""


def category_debug_snippet(all_text, details=None):
    compact = compact_ocr_text(all_text)
    keywords = ["類", "別", "别", "分", "品", "型"]
    lines = details_to_lines(details or [])
    hits = []
    for line in lines:
        c = compact_ocr_text(line)
        if any(k in c for k in keywords):
            hits.append(c)
    if hits:
        return "｜".join(hits[:4])
    return compact[:160]


def normalize_factory_no(value):
    x = str(value or "").strip().upper()
    x = re.sub(r"^[：:\-#]+", "", x)
    x = re.sub(r"[^A-Z0-9\-/]", "", x)
    return x


def extract_factory_no_robust(all_text, details=None, known_numbers=None):
    compact = compact_ocr_text(all_text)

    labels = ["原廠編號", "原廠編", "原編號", "原編", "款號", "款式號", "型號"]
    label_alt = "|".join(map(re.escape, labels))

    m = re.search(
        rf"(?:{label_alt})[:#\-]?([A-Z0-9][A-Z0-9\-/]{{2,19}})",
        compact,
        re.I
    )
    if m:
        value = normalize_factory_no(m.group(1))
        if 3 <= len(value) <= 20:
            return value

    lines = details_to_lines(details or [])
    for i, line in enumerate(lines):
        cline = compact_ocr_text(line)
        if any(label in cline for label in labels):
            for label in labels:
                if label in cline:
                    tail = cline.split(label, 1)[1]
                    val = normalize_factory_no(tail)
                    if len(val) >= 3:
                        return val
            if i + 1 < len(lines):
                nxt = normalize_factory_no(lines[i+1])
                if re.fullmatch(r"[A-Z0-9][A-Z0-9\-/]{2,19}", nxt):
                    return nxt

    excludes = {str(x) for x in (known_numbers or []) if str(x)}
    candidates = re.findall(r"(?<!\d)(\d{4,12})(?!\d)", compact)
    candidates = [x for x in candidates if x not in excludes]
    if candidates:
        candidates.sort(key=lambda x: (-len(x), compact.find(x)))
        return candidates[0]

    return ""

def parse_image(uploaded_image, vendor_map, category_map):
    raw = uploaded_image.getvalue()
    arr = np.frombuffer(raw, np.uint8)
    image = cv2.imdecode(arr, cv2.IMREAD_COLOR)
    reader=get_reader()
    details, all_text, color_size_text, color_size_variants = free_ocr_bundle(reader, image)
    ordered=sorted(details,key=lambda x:(center(x[0])[1],center(x[0])[0]))

    vendor=""
    for key in sorted(vendor_map,key=len,reverse=True):
        if key and key in clean(all_text):
            vendor=key
            break
    cost=label_value(all_text,["成本","進價"],r"([0-9,]+)")
    price=label_value(all_text,["售價","定價"],r"([0-9,]+)")

    category_code=extract_category_code_robust(all_text, details)

    factory_no=extract_factory_no_robust(
        all_text,
        details,
        known_numbers=[
            cost.replace(",","") if cost else "",
            price.replace(",","") if price else "",
            category_code,
        ]
    )
    pm=re.search(r"(\d+(?:\.\d+)?)\s*%",all_text)
    percent=(pm.group(1)+"%") if pm else ""

    exclusions=["廠商","成本","進價","售價","定價","原編","原编","原廠編號","原厂编号","類別","类别","分類","分类"]
    summary_parts=[]
    for box,text,conf in ordered:
        t=text.strip()
        if not t or any(k in t for k in exclusions) or re.fullmatch(r"\d+(?:\.\d+)?%",t):
            continue
        if local_brightness(image,box)>=165 and not re.fullmatch(r"[A-Z]?\d+",t,re.I):
            summary_parts.append(t)
    summary="、".join(dict.fromkeys(summary_parts))

    variants=color_size_variants if color_size_variants else parse_sizes_qty(all_text)
    diagnostics=variant_parse_diagnostics(color_size_text or all_text, variants)

    field_warning_parts=[]
    if not factory_no:
        field_warning_parts.append("原廠編號未辨識")
    if not category_code:
        debug_text = category_debug_snippet(all_text, details)
        field_warning_parts.append(f"類別代碼未辨識（OCR片段：{debug_text}）")

    if not variants:
        variants=[("","",None)]

    warning_parts=[]
    if diagnostics.get("missing_colors"):
        warning_parts.append("可能漏顏色："+"、".join(diagnostics["missing_colors"]))
    if diagnostics.get("missing_sizes"):
        warning_parts.append("可能漏尺寸："+"、".join(diagnostics["missing_sizes"]))

    qty_warnings = quantity_diagnostics(variants)
    if qty_warnings:
        warning_parts.extend(qty_warnings)
    warning_parts.extend(field_warning_parts)
    parse_warning="；".join(warning_parts)

    rows=[]
    for color,size,qty in variants:
        rows.append({
            "來源照片": uploaded_image.name,
            "廠商": vendor,
            "廠商代碼": vendor_map.get(vendor,""),
            "原廠編號": factory_no,
            "貨號":"",
            "類別代碼": category_code,
            "類別": category_map.get(clean(category_code),""),
            "顏色":color,
            "尺寸":size,
            "摘要":summary,
            "進價":int(cost.replace(",","")) if cost else None,
            "售價":int(price.replace(",","")) if price else None,
            "數量":qty,
            "到貨日":"",
            "備註1":"",
            "備註2":percent,
            "OCR文字":all_text,
            "辨識警示":parse_warning
        })
    return rows

def update_vendor_map_from_table(df, vendor_map):
    updated=dict(vendor_map)
    for _, r in df.iterrows():
        name=clean(r.get("廠商",""))
        code=str(r.get("廠商代碼","") or "").strip()
        if name and code:
            updated[name]=code
    return updated

def vendor_map_to_excel(vendor_map):
    rows=[{"廠商代碼":code,"廠商名稱":name} for name,code in vendor_map.items()]
    out=io.BytesIO()
    pd.DataFrame(rows).to_excel(out,index=False)
    return out.getvalue()

def build_category_next_sequences(ledger):
    """
    依既有 assignments 自動反推各類別的下一個流水號。
    8碼貨號第2碼為類別碼，最後3碼為流水號。
    舊版只有全域 next_sequence 也沒關係，會從既有貨號自動轉成分類紀錄。
    """
    seq_map = dict(ledger.get("next_sequence_by_category", {}) or {})

    for info in (ledger.get("assignments", {}) or {}).values():
        base = str(info.get("base8", "") or "").strip()
        seq = info.get("sequence", None)

        if re.fullmatch(r"\d{8}", base):
            catcode = base[1]
            try:
                used_seq = int(seq) if seq is not None else int(base[-3:])
            except Exception:
                used_seq = int(base[-3:])
            seq_map[catcode] = max(int(seq_map.get(catcode, 1)), used_seq + 1)

    # 每個已知類別至少從 001 開始
    for catcode in CATEGORY_PRODUCT_CODE.values():
        seq_map.setdefault(str(catcode), 1)

    return seq_map


def assign_an_codes(df, ledger, custom_code, seq_mode, manual_sequences=None):
    working = deepcopy(ledger)
    working.setdefault("assignments", {})
    working["next_sequence_by_category"] = build_category_next_sequences(working)

    base_by_key = {}
    statuses = []
    used_base8 = {
        str(v.get("base8", "")).strip()
        for v in working["assignments"].values()
        if str(v.get("base8", "")).strip()
    }

    manual_sequences = manual_sequences or {}

    for (vendor_code, original), g in df.groupby(["廠商代碼", "原廠編號"], sort=False):
        key = f"{vendor_code}|{original}"
        old = working["assignments"].get(key)

        # 系統接續模式沿用舊貨號；自行設定模式可逐款直接指定。
        if old and seq_mode != "manual":
            base = old["base8"]
            statuses.append(f"{original}：沿用 {base}")
        else:
            cat = str(g.iloc[0]["類別"]).strip()
            catcode = str(CATEGORY_PRODUCT_CODE.get(cat, ""))
            if not catcode:
                raise ValueError(f"類別「{cat}」沒有對應的貨號類別碼。")

            if seq_mode == "manual":
                seq = int(manual_sequences.get(key, working["next_sequence_by_category"].get(catcode, 1)))
            else:
                seq = int(working["next_sequence_by_category"].get(catcode, 1))

            if seq > 999:
                raise ValueError(f"類別「{cat}」流水號已超過 999。")

            base = f"6{catcode}{custom_code}{seq:03d}"
            if seq_mode != "manual" and base in used_base8:
                raise ValueError(
                    f"貨號 {base} 已存在。請調整「{cat}」的起始流水號。"
                )

            working["assignments"][key] = {
                "base8": base,
                "sequence": seq,
                "category": cat,
                "category_code": catcode,
                "vendor_code": str(vendor_code),
                "original": str(original)
            }
            used_base8.add(base)

            # 只推進「本類別」自己的流水號
            next_seq = seq + 1
            working["next_sequence_by_category"][catcode] = max(
                int(working["next_sequence_by_category"].get(catcode, 1)),
                next_seq
            )

            if seq_mode == "manual":
                statuses.append(f"{original}：新編 {base}（{cat}｜自行設定）")
            else:
                statuses.append(f"{original}：新編 {base}（{cat}｜系統接續）")

        base_by_key[key] = base

    # 保留舊欄位相容性，但不再用它決定新貨號
    all_next = list(working["next_sequence_by_category"].values())
    working["next_sequence"] = max(all_next) if all_next else 1

    result = df.copy()
    result["貨號"] = result.apply(
        lambda r: base_by_key[f'{r["廠商代碼"]}|{r["原廠編號"]}'],
        axis=1
    )
    return result, working, base_by_key, statuses


def build_cloudy_next_sequences(ledger):
    """CLOUDY: 7 + 類別 + 年份末碼 + 季別 + 四碼流水號。"""
    seq_map = dict(ledger.get("next_sequence_by_category", {}) or {})
    for info in (ledger.get("assignments", {}) or {}).values():
        code = str(info.get("base8", "") or "").strip()
        if re.fullmatch(r"7\d{7}", code):
            catcode = code[1]
            seq_map[catcode] = max(int(seq_map.get(catcode, 1)), int(code[4:8]) + 1)
    for catcode in CLOUDY_CATEGORY_PRODUCT_CODE.values():
        seq_map.setdefault(str(catcode), 1)
    return seq_map


def assign_cloudy_codes(df, ledger, year, season_digit, seq_mode, manual_sequences=None):
    if not re.fullmatch(r"\d{4}", str(year)):
        raise ValueError("CLOUDY 西元年份必須為4位數字。")
    if str(season_digit) not in ("1", "2"):
        raise ValueError("CLOUDY 季別必須為1（春夏）或2（秋冬）。")
    working = deepcopy(ledger)
    working.setdefault("assignments", {})
    working["next_sequence_by_category"] = build_cloudy_next_sequences(working)
    manual_sequences = manual_sequences or {}
    base_by_key, statuses = {}, []
    owners = {str(info.get("base8", "")): key for key, info in working["assignments"].items()}
    for (vendor_code, original), group in df.groupby(["廠商代碼", "原廠編號"], sort=False):
        key = f"{vendor_code}|{original}"
        old = working["assignments"].get(key)
        category = str(group.iloc[0]["類別"]).strip()
        catcode = str(CLOUDY_CATEGORY_PRODUCT_CODE.get(category, ""))
        if not re.fullmatch(r"\d", catcode):
            raise ValueError(f"類別「{category}」沒有對應的1碼商品代碼。")
        old_code = str(old.get("base8", "")) if old else ""
        if old and seq_mode != "manual" and old_code[1:2] != catcode:
            raise ValueError(f"款式 {original} 的舊貨號 {old_code} 與目前類別「{category}」（第2碼{catcode}）不同。請選「逐款自行設定流水號」重新編碼。")
        if old and seq_mode != "manual":
            base = str(old["base8"])
            statuses.append(f"{original}：沿用 {base}")
        else:
            category = str(group.iloc[0]["類別"]).strip()
            catcode = str(CLOUDY_CATEGORY_PRODUCT_CODE.get(category, ""))
            if not re.fullmatch(r"\d", catcode):
                raise ValueError(f"類別「{category}」沒有對應的1碼商品代碼。")
            seq = int(manual_sequences.get(key, working["next_sequence_by_category"].get(catcode, 1))) if seq_mode == "manual" else int(working["next_sequence_by_category"].get(catcode, 1))
            if not 1 <= seq <= 9999:
                raise ValueError(f"CLOUDY「{category}」流水號必須介於0001～9999。")
            base = f"7{catcode}{str(year)[-1]}{season_digit}{seq:04d}"
            if base in owners and owners[base] != key:
                raise ValueError(f"CLOUDY 貨號 {base} 已被其他款式使用，請調整流水號。")
            working["assignments"][key] = {
                "base8": base, "sequence": seq, "category": category,
                "category_code": catcode, "year": str(year), "season_digit": str(season_digit),
                "vendor_code": str(vendor_code), "original": str(original),
            }
            owners[base] = key
            working["next_sequence_by_category"][catcode] = max(int(working["next_sequence_by_category"].get(catcode, 1)), seq + 1)
            statuses.append(f"{original}：新編 {base}（{category}）")
        base_by_key[key] = base
    working["next_sequence"] = max(working["next_sequence_by_category"].values(), default=1)
    result = df.copy()
    result["貨號"] = result.apply(lambda row: base_by_key[f'{row["廠商代碼"]}|{row["原廠編號"]}'], axis=1)
    return result, working, base_by_key, statuses


def build_global_next_sequence(ledger, code_field, sequence_slice):
    """AG／JB 使用品牌各自獨立的4碼全域流水號。"""
    next_no = int(ledger.get("next_sequence", 1) or 1)
    for info in (ledger.get("assignments", {}) or {}).values():
        code = str(info.get(code_field, "") or "").strip()
        seq = info.get("sequence")
        try:
            used = int(seq) if seq is not None else int(code[sequence_slice])
            next_no = max(next_no, used + 1)
        except Exception:
            continue
    return next_no


def build_category_next_sequences_4(ledger, code_field):
    """由既有 AG／JB 貨號反推各類別自己的4碼下一號。"""
    seq_map = dict(ledger.get("next_sequence_by_category", {}) or {})
    for info in (ledger.get("assignments", {}) or {}).values():
        code = str(info.get(code_field, "") or "").strip()
        if not re.fullmatch(r"\d{8,11}", code):
            continue
        catcode = code[1]
        try:
            used_seq = int(info.get("sequence")) if info.get("sequence") is not None else int(code[2:6])
        except Exception:
            continue
        seq_map[catcode] = max(int(seq_map.get(catcode, 1)), used_seq + 1)
    for catcode in CATEGORY_PRODUCT_CODE.values():
        seq_map.setdefault(str(catcode), 1)
    return seq_map


def assign_ag_codes(df, ledger, season_digit, custom_code, seq_mode, manual_sequences, color_map):
    """
    AG 13碼：季別1＋類別1＋流水4＋自填2＋售價去個位3＋顏色2。
    同款不同顏色共用流水號，只更換最後2碼顏色。
    """
    working = deepcopy(ledger)
    working.setdefault("assignments", {})
    working["next_sequence_by_category"] = build_category_next_sequences_4(working, "prefix11")
    prefix_by_key = {}
    statuses = []
    used = {
        str(v.get("prefix11", "") or "").strip()
        for v in working["assignments"].values()
        if str(v.get("prefix11", "") or "").strip()
    }
    used_sequences = {
        (code[1], int(code[2:6]))
        for code in used
        if re.fullmatch(r"\d{11}", code)
    }
    manual_sequences = manual_sequences or {}

    for (vendor_code, original), g in df.groupby(["廠商代碼", "原廠編號"], sort=False):
        key = f"{vendor_code}|{original}"
        old = working["assignments"].get(key)
        if old and seq_mode != "manual" and re.fullmatch(r"\d{11}", str(old.get("prefix11", ""))):
            prefix11 = str(old["prefix11"])
            statuses.append(f"{original}：沿用前11碼 {prefix11}")
        else:
            cat = str(g.iloc[0]["類別"]).strip()
            catcode = str(CATEGORY_PRODUCT_CODE.get(cat, ""))
            if not catcode:
                raise ValueError(f"類別「{cat}」沒有對應的第2碼。")
            price = safe_int(g.iloc[0].get("售價"))
            if price is None or price < 0:
                raise ValueError(f"原廠編號 {original} 的售價不正確。")
            price_value = price // 10
            if price_value > 999:
                raise ValueError(f"售價 {price} 去掉個位數後超過3碼。")
            sequence = int(manual_sequences.get(key, working["next_sequence_by_category"].get(catcode, 1))) if seq_mode == "manual" else int(working["next_sequence_by_category"].get(catcode, 1))
            if sequence > 9999:
                raise ValueError("AG 流水號已超過9999。")
            if seq_mode != "manual" and (catcode, sequence) in used_sequences:
                raise ValueError(f"AG「{cat}」流水號 {sequence:04d} 已被其他款式使用，請改用不同號碼。")
            prefix11 = f"{season_digit}{catcode}{sequence:04d}{custom_code}{price_value:03d}"
            if seq_mode != "manual" and prefix11 in used:
                raise ValueError(f"AG 前11碼 {prefix11} 已存在，請調整起始流水號。")
            working["assignments"][key] = {
                "prefix11": prefix11,
                "sequence": sequence,
                "category": cat,
                "category_code": catcode,
                "vendor_code": str(vendor_code),
                "original": str(original),
                "price": price,
            }
            used.add(prefix11)
            used_sequences.add((catcode, sequence))
            next_seq = sequence + 1
            working["next_sequence_by_category"][catcode] = max(int(working["next_sequence_by_category"].get(catcode, 1)), next_seq)
            statuses.append(f"{original}：新編前11碼 {prefix11}（{cat}）")
        prefix_by_key[key] = prefix11

    result = df.copy()
    def full_ag_code(row):
        cname = normalize_color(row.get("顏色", ""))
        ccode = str(color_map.get(cname, "") or "")
        if not re.fullmatch(r"\d{2}", ccode):
            raise ValueError(f"顏色「{cname}」找不到2碼代號。")
        key = f'{row["廠商代碼"]}|{row["原廠編號"]}'
        return prefix_by_key[key] + ccode
    result["貨號"] = result.apply(full_ag_code, axis=1)
    working["next_sequence"] = max(working["next_sequence_by_category"].values())
    return result, working, prefix_by_key, statuses


def assign_jb_codes(df, ledger, brand_code, custom_code, seq_mode, manual_sequences=None):
    """JB 8碼：自填品牌1＋類別1＋流水4＋自填2。"""
    working = deepcopy(ledger)
    working.setdefault("assignments", {})
    working["next_sequence_by_category"] = build_category_next_sequences_4(working, "base8")
    base_by_key = {}
    statuses = []
    used = {
        str(v.get("base8", "") or "").strip()
        for v in working["assignments"].values()
        if str(v.get("base8", "") or "").strip()
    }
    used_sequences = {
        (code[1], int(code[2:6]))
        for code in used
        if re.fullmatch(r"\d{8}", code)
    }
    manual_sequences = manual_sequences or {}
    for (vendor_code, original), g in df.groupby(["廠商代碼", "原廠編號"], sort=False):
        key = f"{vendor_code}|{original}"
        old = working["assignments"].get(key)
        if old and seq_mode != "manual" and re.fullmatch(r"\d{8}", str(old.get("base8", ""))):
            base8 = str(old["base8"])
            statuses.append(f"{original}：沿用 {base8}")
        else:
            cat = str(g.iloc[0]["類別"]).strip()
            catcode = str(CATEGORY_PRODUCT_CODE.get(cat, ""))
            if not catcode:
                raise ValueError(f"類別「{cat}」沒有對應的第2碼。")
            sequence = int(manual_sequences.get(key, working["next_sequence_by_category"].get(catcode, 1))) if seq_mode == "manual" else int(working["next_sequence_by_category"].get(catcode, 1))
            if sequence > 9999:
                raise ValueError("JB 流水號已超過9999。")
            if seq_mode != "manual" and (catcode, sequence) in used_sequences:
                raise ValueError(f"JB「{cat}」流水號 {sequence:04d} 已被其他款式使用，請改用不同號碼。")
            base8 = f"{brand_code}{catcode}{sequence:04d}{custom_code}"
            if seq_mode != "manual" and base8 in used:
                raise ValueError(f"JB 貨號 {base8} 已存在，請調整起始流水號。")
            working["assignments"][key] = {
                "base8": base8,
                "sequence": sequence,
                "category": cat,
                "category_code": catcode,
                "brand_code": str(brand_code),
                "vendor_code": str(vendor_code),
                "original": str(original),
            }
            used.add(base8)
            used_sequences.add((catcode, sequence))
            statuses.append(f"{original}：新編 {base8}（{cat}）")
            working["next_sequence_by_category"][catcode] = max(int(working["next_sequence_by_category"].get(catcode, 1)), sequence + 1)
        base_by_key[key] = base8
    result = df.copy()
    result["貨號"] = result.apply(
        lambda r: base_by_key[f'{r["廠商代碼"]}|{r["原廠編號"]}'], axis=1
    )
    working["next_sequence"] = max(working["next_sequence_by_category"].values())
    return result, working, base_by_key, statuses

def safe_int(v, default=None):
    if v is None:
        return default
    try:
        if pd.isna(v):
            return default
    except Exception:
        pass
    s = str(v).strip()
    if not s:
        return default
    try:
        return int(float(s))
    except (TypeError, ValueError):
        return default


def material_four_value(v):
    """材質四保留照片／人工輸入的整數百分比，不轉成 Excel 小數。"""
    if v is None:
        return ""
    try:
        if pd.isna(v):
            return ""
    except Exception:
        pass
    s = str(v).strip()
    if not s or s.lower() == "nan":
        return ""
    if s.endswith("%"):
        s = s[:-1].strip()
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".", 1)[0]
    return s


def create_purchase_workbooks(df, template_bytes, brand_name, brand_code, optional_date, optional_page):
    outputs={}
    for vendor,group in df.groupby("廠商",sort=False):
        # 同一原廠編號的所有顏色／尺寸必須連在一起，才能整組分頁。
        original_groups=[g for _,g in group.groupby("原廠編號",sort=False)]
        group=pd.concat(original_groups) if original_groups else group
        wb=load_workbook(io.BytesIO(template_bytes))
        ws=wb["Sheet2"] if "Sheet2" in wb.sheetnames else wb.active
        headers={
            str(ws.cell(2,c).value).strip():c
            for c in range(1,ws.max_column+1) if ws.cell(2,c).value
        }
        ws["A1"]=f'廠商: {vendor}                                  廠代: {group.iloc[0]["廠商代碼"]}                                   品牌代碼: {brand_code}'
        # A4 橫向列印：寬度固定一頁，資料超出高度時自動延續至下一頁。
        # 每頁重複第1～2列表頭，並自動顯示目前頁碼／總頁數。
        ws.page_setup.orientation="landscape"
        ws.page_setup.paperSize=ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage=True
        ws.page_setup.fitToWidth=1
        ws.page_setup.fitToHeight=0
        ws.page_setup.pageOrder="downThenOver"
        # 開啟 Excel 時直接顯示分頁預覽；資料仍保留在同一個工作表。
        ws.sheet_view.view="pageBreakPreview"
        ws.print_title_rows="1:2"
        ws.oddHeader.right.text="第 &P / &N 頁"
        ws.oddHeader.right.size=10
        ws.evenHeader.right.text="第 &P / &N 頁"
        ws.evenHeader.right.size=10
        if str(optional_page or "").strip().isdigit():
            ws.page_setup.firstPageNumber=int(str(optional_page).strip())
            ws.page_setup.useFirstPageNumber=True

        # A4 橫向每頁保留 28 筆資料。若同一原廠編號會跨頁，
        # 就在該原廠編號開始前換頁，避免前半在上一頁、後半在下一頁。
        data_rows_per_page=28
        used_rows=0
        next_excel_row=3
        ws.row_breaks=RowBreak()
        for _,original_group in group.groupby("原廠編號",sort=False):
            original_row_count=len(original_group)
            if used_rows and used_rows+original_row_count>data_rows_per_page:
                ws.row_breaks.append(Break(id=next_excel_row-1))
                used_rows=0
            used_rows+=original_row_count
            next_excel_row+=original_row_count
        for n,(_,r) in enumerate(group.iterrows(),3):
            for col in range(1,ws.max_column+1):
                src,dst=ws.cell(2,col),ws.cell(n,col)
                dst._style=copy(src._style)
            vals={
                "日期":optional_date,
                "原廠編號":str(r["原廠編號"]),
                # AG 採購單只需要前8碼；完整13碼保留在商品基本資料。
                "貨號":str(r["貨號"])[:8] if brand_name == "AG" else r["貨號"],
                "類別":r["類別"],
                "顏色":r["顏色"],
                "尺寸":r["尺寸"],
                "摘要":r["摘要"],
                "進價":safe_int(r["進價"], ""),
                "售價":safe_int(r["售價"], ""),
                "數量":safe_int(r["數量"], ""),
                "到貨日":"",
                "備註1":"",
                "備註2":r["備註2"]
            }
            for h,v in vals.items():
                if h in headers:
                    ws.cell(n,headers[h],v)
        last_row=max(2,2+len(group))
        ws.print_area=f"A1:{get_column_letter(ws.max_column)}{last_row}"
        bio=io.BytesIO()
        wb.save(bio)
        outputs[f'{brand_name}採購單-{group.iloc[0]["廠商代碼"]}.xlsx']=bio.getvalue()
    return outputs

def create_master_workbook(df, template_bytes, code_by_key, color_map, brand_name, brand_code, season, optional_date):
    target=['商品型號','品名規格','供應廠商','品牌編號','建議售價','起始進價','最後進價',
            '特價','類別1','類別2','類別3','類別4','類別5','尺碼代號','季別','建檔日期',
            '備註1','原廠編號','材質四']
    records=[]
    missing_colors=[]
    for (vendor_code,original),g in df.groupby(["廠商代碼","原廠編號"],sort=False):
        base=code_by_key[f"{vendor_code}|{original}"]
        first=g.iloc[0]
        for color,cg in g.groupby("顏色",sort=False):
            cname=normalize_color(color)
            ccode=color_map.get(cname,"")
            if not re.fullmatch(r"\d{2}",str(ccode)):
                missing_colors.append(cname)
                continue
            sizes={str(x).strip().upper() for x in cg["尺寸"] if str(x).strip()}
            sizecode="4" if sizes=={"F"} else "5"
            if brand_name == "AG":
                product_code = base + str(ccode)
            else:
                product_code = base + str(ccode)
            # 摘要為自由文字備註，不拆入商品分類欄位。
            summary_parts = ["", "", ""]
            photo_price = safe_int(first.get("售價"), "")
            double_price_brand = brand_name == "AG"
            master_price = photo_price * 2 if double_price_brand and isinstance(photo_price, int) else photo_price
            special_price = photo_price if brand_name == "AG" and isinstance(photo_price, int) else (master_price if brand_name == "JB" else "")
            note1 = f"特價{photo_price}" if double_price_brand and isinstance(photo_price, int) else ""
            if brand_name in ("AN", "JB", "CLOUDY"):
                special_price = photo_price
                note1 = f"特價{photo_price}" if isinstance(photo_price, int) else ""
            records.append({
                "商品型號":product_code,
                # AG 品名規格使用前11碼（金額碼結尾）＋顏色名稱，不加入2碼顏色代碼。
                "品名規格":base+cname,
                "供應廠商":vendor_code,
                "品牌編號":brand_code,
                "建議售價":master_price,
                "起始進價":safe_int(first["進價"], ""),
                "最後進價":safe_int(first["進價"], ""),
                "特價":special_price,
                "類別1":"08",
                "類別2":summary_parts[0],
                "類別3":summary_parts[1],
                "類別4":summary_parts[2],
                "類別5":str(ccode),"尺碼代號":sizecode,
                "季別":season,"建檔日期":optional_date,
                "備註1":note1,"原廠編號":original,"材質四":material_four_value(first["備註2"]),
                "數量":sum(safe_int(v, 0) or 0 for v in cg["數量"])
            })
    if missing_colors:
        raise ValueError("以下顏色找不到 2 碼代號："+"、".join(sorted(set(missing_colors))))
    result=pd.DataFrame(records,columns=target)
    wb=load_workbook(io.BytesIO(template_bytes))
    ws=wb.active
    heads=[str(c.value or "").strip() for c in ws[1]]
    if ws.max_row>1:
        ws.delete_rows(2,ws.max_row-1)
    for rn,rec in enumerate(result.to_dict("records"),2):
        for cn,h in enumerate(heads,1):
            cell=ws.cell(rn,cn,rec.get(h,""))
            cell._style=copy(ws.cell(1,cn)._style)
            if h in ["商品型號","品名規格","供應廠商","品牌編號","類別1","類別2","類別3","類別4","類別5","尺碼代號","原廠編號","材質四"]:
                cell.number_format="@"
    bio=io.BytesIO()
    wb.save(bio)
    name=f'{brand_name}商品基本資料-{df.iloc[0]["廠商代碼"]}.xlsx'
    return name,bio.getvalue(),result


SHOP_HEADERS_EN = ['Product Handle*', 'Product Name(English)*', 'Product Name(Chinese)*', 'Product Summary(English)', 'Product Summary(Chinese)', 'Product Description(English)', 'Product Description(Chinese)', 'SEO Title(English)', 'SEO Title(Chinese)', 'SEO Description(English)', 'SEO Description(Chinese)', 'SEO Keywords', 'Preorder Feature', 'Preorder Note(English)', 'Preorder Note(Chinese)', 'Unlimited Preorder Supply', 'Preorder Limit', 'Online Store Status', 'Retail Store Status', 'Max.12 images for each product (If the Variant Image App is installed, up to 300 main images are supported. Please note that the total character count for all image links must not exceed the Excel cell limit.)*', 'Additional Images', 'Online Store Categories(English)', 'Online Store Categories(Chinese)', 'POS Categories(English)', 'POS Categories(Chinese)', 'Price', 'Sales Price', 'Product Retail Store Price', 'Cost', 'SKU', 'Member Price', '一般會員 Price', 'VIP Price', 'VVIP Price', 'SVIP Price', 'Quantity', 'Weight(KG)', 'Supplier', 'Product Tag', 'Custom Filters (This field contains all custom filters for the product. Leaving it blank will clear all applied filters.)', 'Hidden Product', 'Exclude Payment Options', 'Exclude Delivery Options', 'Specification Name A(English)', 'Specification Name A(Chinese)', 'Specification Name B(English)', 'Specification Name B(Chinese)', 'Variation Image', 'Variation name A(English)', 'Variation name A(Chinese)', 'Variation name B(English)', 'Variation name B(Chinese)', 'Variation quantity', 'Variation price', 'Variant Sale Price', 'Variant Retail Store Price', 'Variant Member Price', 'Variant 一般會員 Price', 'Variant VIP Price', 'Variant VVIP Price', 'Variant SVIP Price', 'Variant Cost', 'Variation SKU', 'Variant Weight(KG)', 'Barcode']
SHOP_HEADERS_ZH = ['商品編號*', '商品名稱(英文)*', '商品名稱(繁體中文)*', '商品摘要(英文)', '商品摘要(繁體中文)', '商品描述(英文)', '商品描述(繁體中文)', 'SEO標題(英文)', 'SEO標題(繁體中文)', 'SEO簡介(英文)', 'SEO簡介(繁體中文)', 'SEO關鍵字', '預購功能', '預購提示(英文)', '預購提示(繁體中文)', '預購商品可無限供貨', '預購上限', '網店上架狀態', '實體店上架狀態', '每件商品最多 12 張主要圖片（若有多款式商品圖片擴充功能，則最多 300 張主要圖片。請注意，所有圖片連結的總字數不可超過 Excel 儲存格限制）*', '更多相片 (每件產品最多20張主要圖片， Max.20 images for each product)', '網店分類(英文)', '網店分類(繁體中文)', 'POS分類(英文)', 'POS分類(繁體中文)', '原價格', '特價', '實體店價格', '成本價', '商品貨號', '商品會員價', '一般會員價', 'VIP價', 'VVIP價', 'SVIP價', '數量', '重量(KG)', '供應商', '商品管理標籤', '自訂篩選條件（此欄位代表商品所有自訂篩選條件，若留空則清空）', '隱藏商品', '排除的付款方式', '排除的送貨方式', '規格名稱1(英文)', '規格名稱1(繁體中文)', '規格名稱2(英文)', '規格名稱2(繁體中文)', '款式圖片 (每個款式最多 1 張款式圖片， Max.1 image for each variant)', '選項名稱A(英文)', '選項名稱A(繁體中文)', '選項名稱B(英文)', '選項名稱B(繁體中文)', '選項數量', '選項價格', '款式特價', '款式實體店價格', '款式會員價', '款式一般會員價', '款式VIP價', '款式VVIP價', '款式SVIP價', '款式成本', '選項商品貨號', '款式重量(KG)', '商品條碼編號']

SHOP_OFFICIAL_TEMPLATE_B64 = '0M8R4KGxGuEAAAAAAAAAAAAAAAAAAAAAPgADAP7/CQAGAAAAAAAAAAAAAAABAAAAAQAAAAAAAAAAEAAAKQAAAAEAAAD+////AAAAAAAAAAD////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////9////KwAAAAMAAAAEAAAABQAAAAYAAAAHAAAACAAAAAkAAAAKAAAACwAAAAwAAAANAAAADgAAAA8AAAAQAAAAEQAAABIAAAATAAAAFAAAABUAAAAWAAAAFwAAABgAAAAZAAAAGgAAABsAAAAcAAAAHQAAAB4AAAAfAAAAIAAAACEAAAAiAAAAIwAAACQAAAAlAAAAJgAAACcAAAAoAAAA/v////7////+/////v///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////1IAbwBvAHQAIABFAG4AdAByAHkAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAWAAUA//////////8CAAAAIAgCAAAAAADAAAAAAAAARgAAAADvE4ytyG3dAUA0GEnJbd0BKgAAAAACAAAAAAAAVwBvAHIAawBiAG8AbwBrAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABIAAgEEAAAA//////////8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACAAAAhEwAAAAAAAAFAFMAdQBtAG0AYQByAHkASQBuAGYAbwByAG0AYQB0AGkAbwBuAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAKAACAQEAAAADAAAA/////wAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACAAAAAAAAAAAUARABvAGMAdQBtAGUAbgB0AFMAdQBtAG0AYQByAHkASQBuAGYAbwByAG0AYQB0AGkAbwBuAAAAAAAAAAAAAAA4AAIB////////////////AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAgAAAOgAAAAAAAAACQgQAAAGBQCrH80H0QABAAYEAADhAAIAsATBAAIAAADiAAAAXABwAAMAAG9wNyAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICAgICBCAAIAsARhAQIAAADAAQAAPQECAAEAnAACABAAGQACAAAAEgACAAAAEwACAAAArwECAAAAvAECAAAAPQASAAAAAAD8PwQgOAAAAAAAAQDlAEAAAgAAAI0AAgAAACIAAgAAAA4AAgABALcBAgAAANoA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CEEAfQgAAAAAAAAAAAAAAAARAAAAAwANABQAAwAAAAEAAAAiIywjIzAuMA4ABQACBAAUAAMAZWYFAAAALUBfCAAUAAJ9CEEAfQgAAAAAAAAAAAAAAAAXAAAAAwANABQAAwAAAAEAAAAiIywjIzAuMA4ABQACBAAUAAMAzEwFAAAALUBfCAAUAAJ9CEEAfQgAAAAAAAAAAAAAAAAdAAAAAwANABQAAwAAAAAAAAAiIywjIzAuMA4ABQACBAAUAAMAMjMFAAAALUBfCAAUAAJ9CEEAfQgAAAAAAAAAAAAAAAArAAAAAwANABQAAwAAAAAAAAAiIywjIzAuMA4ABQACBAAUAAMAAAAGAAAALUBfCAAUAAJ9CEEAfQgAAAAAAAAAAAAAAAASAAAAAwANABQAAwAAAAEAAAAiIywjIzAuMA4ABQACBAAUAAMAZWYGAAAALUBfCAAUAAJ9CEEAfQgAAAAAAAAAAAAAAAAYAAAAAwANABQAAwAAAAEAAAAiIywjIzAuMA4ABQACBAAUAAMAzEwGAAAALUBfCAAUAAJ9CEEAfQgAAAAAAAAAAAAAAAAeAAAAAwANABQAAwAAAAAAAAAiIywjIzAuMA4ABQACBAAUAAMAMjMGAAAALUBfCAAUAAJ9CEEAfQgAAAAAAAAAAAAAAAAsAAAAAwANABQAAwAAAAAAAAAiIywjIzAuMA4ABQACBAAUAAMAAAAHAAAALUBfCAAUAAJ9CEEAfQgAAAAAAAAAAAAAAAATAAAAAwANABQAAwAAAAEAAAAiIywjIzAuMA4ABQACBAAUAAMAZWYHAAAALUBfCAAUAAJ9CEEAfQgAAAAAAAAAAAAAAAAZAAAAAwANABQAAwAAAAEAAAAiIywjIzAuMA4ABQACBAAUAAMAzEwHAAAALUBfCAAUAAJ9CEEAfQgAAAAAAAAAAAAAAAAfAAAAAwANABQAAwAAAAAAAAAiIywjIzAuMA4ABQACBAAUAAMAMjMHAAAALUBfCAAUAAJ9CEEAfQgAAAAAAAAAAAAAAAAtAAAAAwANABQAAwAAAAAAAAAiIywjIzAuMA4ABQACBAAUAAMAAAAIAAAALUBfCAAUAAJ9CEEAfQgAAAAAAAAAAAAAAAAUAAAAAwANABQAAwAAAAEAAAAiIywjIzAuMA4ABQACBAAUAAMAZWYIAAAALUBfCAAUAAJ9CEEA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ADNm/wAzzMwAmcwAAP/MAAD/mQAA/2YAAGZmmQCWlpYAADNmADOZZgAAMwAAMzMAAJkzAACZM2YAMzOZADMzMwBcEA4AAwAAAAAA////AAAAAABgAQIAAACFABwAFjcAAAAAFABCdWxrIEltcG9ydCBQcm9kdWN0c5oIGACaCAAAAAAAAAAAAAABAAAAAAAAAAEAAACjCBAAowgAAAAAAAAAAAAAAAAAAIwABAB2A3YDwQEIAMEBAAAd6wEA/ACxDZsAAACQAAAADwAAUHJvZHVjdCBIYW5kbGUqFgAAUHJvZHVjdCBOYW1lKEVuZ2xpc2gpKhYAAFByb2R1Y3QgTmFtZShDaGluZXNlKSoYAABQcm9kdWN0IFN1bW1hcnkoRW5nbGlzaCkYAABQcm9kdWN0IFN1bW1hcnkoQ2hpbmVzZSkcAABQcm9kdWN0IERlc2NyaXB0aW9uKEVuZ2xpc2gpHAAAUHJvZHVjdCBEZXNjcmlwdGlvbihDaGluZXNlKRIAAFNFTyBUaXRsZShFbmdsaXNoKRIAAFNFTyBUaXRsZShDaGluZXNlKRgAAFNFTyBEZXNjcmlwdGlvbihFbmdsaXNoKRgAAFNFTyBEZXNjcmlwdGlvbihDaGluZXNlKQwAAFNFTyBLZXl3b3JkcxAAAFByZW9yZGVyIEZlYXR1cmUWAABQcmVvcmRlciBOb3RlKEVuZ2xpc2gpFgAAUHJlb3JkZXIgTm90ZShDaGluZXNlKRkAAFVubGltaXRlZCBQcmVvcmRlciBTdXBwbHkOAABQcmVvcmRlciBMaW1pdBMAAE9ubGluZSBTdG9yZSBTdGF0dXMTAABSZXRhaWwgU3RvcmUgU3RhdHVz0gAATWF4LjEyIGltYWdlcyBmb3IgZWFjaCBwcm9kdWN0IChJZiB0aGUgVmFyaWFudCBJbWFnZSBBcHAgaXMgaW5zdGFsbGVkLCB1cCB0byAzMDAgbWFpbiBpbWFnZXMgYXJlIHN1cHBvcnRlZC4gUGxlYXNlIG5vdGUgdGhhdCB0aGUgdG90YWwgY2hhcmFjdGVyIGNvdW50IGZvciBhbGwgaW1hZ2UgbGlua3MgbXVzdCBub3QgZXhjZWVkIHRoZSBFeGNlbCBjZWxsIGxpbWl0LikqEQAAQWRkaXRpb25hbCBJbWFnZXMgAABPbmxpbmUgU3RvcmUgQ2F0ZWdvcmllcyhFbmdsaXNoKSAAAE9ubGluZSBTdG9yZSBDYXRlZ29yaWVzKENoaW5lc2UpFwAAUE9TIENhdGVnb3JpZXMoRW5nbGlzaCkXAABQT1MgQ2F0ZWdvcmllcyhDaGluZXNlKQUAAFByaWNlCwAAU2FsZXMgUHJpY2UaAABQcm9kdWN0IFJldGFpbCBTdG9yZSBQcmljZQQAAENvc3QDAABTS1UMAABNZW1iZXIgUHJpY2UKAAEATiyCA2fhVCAAUAByAGkAYwBlAAkAAFZJUCBQcmljZQoAAFZWSVAgUHJpY2UKAABTVklQIFByaWNlCAAAUXVhbnRpdHkKAABXZWlnaHQoS0cpCAAAU3VwcGxpZXILAABQcm9kdWN0IFRhZ3kAAEN1c3RvbSBGaWx0ZXJzIChUaGlzIGZpZWxkIGNvbnRhaW5zIGFsbCBjdXN0b20gZmlsdGVycyBmb3IgdGhlIHByb2R1Y3QuIExlYXZpbmcgaXQgYmxhbmsgd2lsbCBjbGVhciBhbGwgYXBwbGllZCBmaWx0ZXJzLikOAABIaWRkZW4gUHJvZHVjdBcAAEV4Y2x1ZGUgUGF5bWVudCBPcHRpb25zGAAARXhjbHVkZSBEZWxpdmVyeSBPcHRpb25zHQAAU3BlY2lmaWNhdGlvbiBOYW1lIEEoRW5nbGlzaCkdAABTcGVjaWZpY2F0aW9uIE5hbWUgQShDaGluZXNlKR0AAFNwZWNpZmljYXRpb24gTmFtZSBCKEVuZ2xpc2gpHQAAU3BlY2lmaWNhdGlvbiBOYW1lIEIoQ2hpbmVzZSkPAABWYXJpYXRpb24gSW1hZ2UZAABWYXJpYXRpb24gbmFtZSBBKEVuZ2xpc2gpGQAAVmFyaWF0aW9uIG5hbWUgQShDaGluZXNlKRkAAFZhcmlhdGlvbiBuYW1lIEIoRW5nbGlzaCkZAABWYXJpYXRpb24gbmFtZSBCKENoaW5lc2UpEgAAVmFyaWF0aW9uIHF1YW50aXR5DwAAVmFyaWF0aW9uIHByaWNlEgAAVmFyaWFudCBTYWxlIFByaWNlGgAAVmFyaWFudCBSZXRhaWwgU3RvcmUgUHJpY2UUAABWYXJpYW50IE1lbWJlciBQcmljZRIAAVYAYQByAGkAYQBuAHQAIAAATiyCA2fhVCAAUAByAGkAYwBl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AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAEgBAABTTVRKAAAAABAAOAEAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABYAgAARlBYRgAAAG1YAgAARlBYRgAAAG1CHAAAAAAAAP9/AAAAAAAAAAAAAAAAAQAAAAAAAAABAQAAAQMBAAAAAAAAAAAAAAAAAAACAAAAAAABADQImgsAAAAAAAAAAAIAAAAAAgAAAAEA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j0A8AABgjkA8AAAgbkA8AP0ACgACAD0AOwCCAAAA/QAKAAIAPwA7AI0AAAD9AAoAAwAAADsAggAAAP0ACgADAAIAOwCCAAAAfgIKAAMAEAA8AAAAAEB+AgoAAwAZADwAAOCQQL0AEgADABsAPAAA4JBAPAAAIG5AHAABAgYAAwAdADsAvQAYAAMAIAA8AAAIkEA8AAAQj0A8AABgjkAiAP0ACgADACsAPACJAAAA/QAKAAMALQA8AIoAAAD9AAoAAwAwADwAjgAAAP0ACgADADIAPACMAAAAfgIKAAMANAA8AADgkEB+AgoAAwA2ADwAAOCQQL0AHgADADkAPAAACJBAPAAAEI9APAAAYI5APAAAIG5APAD9AAoAAwA9ADsAggAAAP0ACgADAD8AOwCPAAAA1wAMAOwJAAA8AI4DjgN6AT4CEgC+BwAAAABAAAAAAAAAADwAAACLCBAAiwgAAAAAAAAAAAAAAAA6AB0ADwADCgAAAAAAAQAKAAoAAADvAAYAFgA3AAAAZwgXAGcIAAAAAAAAAAAAAAIAAf////8DRAAACgAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAQAAAP7///8DAAAABAAAAAUAAAD+////BwAAAP7////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////+/wAABgICAAAAAAAAAAAAAAAAAAAAAAABAAAA4IWf8vlPaBCrkQgAKyez2TAAAABQAAAABAAAAAEAAAAoAAAACAAAADAAAAANAAAAPAAAABMAAABIAAAAAgAAALYDAAAeAAAABAAAAG9wNwBAAAAAgPznSMlt3QEDAAAAAAAAAP7/AAAGAgIAAAAAAAAAAAAAAAAAAAAAAAEAAAAC1c3VnC4bEJOXCAArLPmuMAAAALgAAAAIAAAAAQAAAEgAAAAXAAAAUAAAAAsAAABYAAAAEAAAAGAAAAATAAAAaAAAABYAAABwAAAADQAAAHgAAAAMAAAAmQAAAAIAAAC2AwAAAwAAAAAADAALAAAAAAAAAAsAAAAAAAAACwAAAAAAAAALAAAAAAAAAB4QAAABAAAAFQAAAEJ1bGsgSW1wb3J0IFByb2R1Y3RzAAwQAAACAAAAHgAAAAcAAACkdadAqu0AAwAAAAEAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABAP7/AwoAAP////8gCAIAAAAAAMAAAAAAAABGIwAAAE1pY3Jvc29mdCBPZmZpY2UgRXhjZWwgMjAwMyCkdadAqu0ABgAAAEJpZmY4AA4AAABFeGNlbC5TaGVldC44APQ5snEAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAEAQwBvAG0AcABPAGIAagAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAASAAIA////////////////AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABgAAAG8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAD///////////////8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAP///////////////wAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA////////////////AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA'

def normalize_cloudy_shop_supplier(value):
    """校正 CLOUDY 季別供應商的大小寫與品牌前空格，其他名稱原樣保留。"""
    value = str(value or "").strip()
    match = re.fullmatch(r"(\d{4}(?:春夏|秋冬))\s*cloudy", value, re.IGNORECASE)
    return match.group(1) + "Cloudy" if match else value


def create_shopline_workbook(df, code_by_key, color_map, classifications, supplier, product_tag, price_overrides, brand_name="AN", online_category_override=None):
    """以官方範本建立 AN／CLOUDY SHOPLINE 商品大量匯入檔。"""
    import base64
    import xlrd
    import xlwt
    from xlutils.copy import copy as copy_xls
    if brand_name == "CLOUDY":
        supplier = normalize_cloudy_shop_supplier(supplier)

    # 原樣載入官方 XLS 範本，不重新建立標題、篩選或欄寬。
    template_bytes = base64.b64decode(SHOP_OFFICIAL_TEMPLATE_B64)
    source_book = xlrd.open_workbook(file_contents=template_bytes, formatting_info=True)
    source_sheet = source_book.sheet_by_index(0)
    if source_sheet.row_values(0) != SHOP_HEADERS_EN or source_sheet.row_values(1) != SHOP_HEADERS_ZH:
        raise ValueError("SHOP 官方範本欄位不符，請更新程式中的官方範本。")
    wb = copy_xls(source_book)
    ws = wb.get_sheet(0)
    ws._cell_overwrite_ok = True
    # 官方範本附有示例商品，必須先清除，避免混入本批資料。
    for row_index in range(2, source_sheet.nrows):
        for col_index in range(source_sheet.ncols):
            ws.write(row_index, col_index, "")

    out_rows=[]
    for (vendor_code, original), group in df.groupby(["廠商代碼","原廠編號"], sort=False):
        key=f"{vendor_code}|{original}"
        base=str(code_by_key[key])
        first=group.iloc[0]
        category_choice=classifications.get(key, str(first.get("類別","")).strip())
        if brand_name == "CLOUDY":
            if category_choice not in CLOUDY_SHOP_POS_CATEGORIES:
                raise ValueError(f"款式 {original} 尚未選擇 CLOUDY POS 分類。")
            online_category = str(online_category_override if online_category_override is not None else CLOUDY_SHOP_ONLINE_CATEGORY).strip()
            if not online_category:
                raise ValueError("請輸入 CLOUDY 網店分類完整路徑。")
            pos_category = category_choice
        else:
            if isinstance(category_choice, dict):
                online_category = category_choice.get("online")
                pos_category = category_choice.get("pos")
            elif category_choice in SHOP_CLASSIFICATIONS:
                online_category,pos_category=SHOP_CLASSIFICATIONS[category_choice]
            else:
                raise ValueError(f"款式 {original} 尚未選擇 ANANAS SHOP 分類。")
            if online_category not in AN_SHOP_ONLINE_CATEGORIES:
                raise ValueError(f"款式 {original} 請選擇 ANANAS 網店分類。")
            if pos_category not in AN_SHOP_POS_CATEGORIES:
                raise ValueError(f"款式 {original} 請選擇 ANANAS POS 分類。")
        price=safe_int(first.get("售價"), None)
        cost=safe_int(first.get("進價"), None)
        if price is None:
            raise ValueError(f"款式 {original} 沒有售價。")
        # 已有對照表自動帶入；查無資料才使用選填值，未填不補零。
        supplied_prices = SHOP_MEMBER_PRICES.get(price) or price_overrides.get(price) or (None, None, None)
        member_prices = []
        for label, value in zip(("VIP", "VVIP", "SVIP"), supplied_prices):
            if value is None or pd.isna(value) or str(value).strip() == "":
                member_prices.append(None)
                continue
            member_price = safe_int(value, None)
            if member_price is None or member_price <= 0:
                raise ValueError(f"售價 {price} 的 {label} 價格請填正整數，或留白。")
            member_prices.append(member_price)
        vip, vvip, svip = member_prices
        first_variant=True
        for _,r in group.iterrows():
            color=normalize_color(r.get("顏色",""))
            size=str(r.get("尺寸","") or "").strip().upper()
            color_code=str(color_map.get(color,"")).zfill(2)
            if not re.fullmatch(r"\d{2}",color_code):
                raise ValueError(f"顏色「{color}」沒有2碼顏色代號。")
            barcode=f"{base}{color_code}{size}"
            row=[None]*len(SHOP_HEADERS_ZH)
            row[SHOP_HEADERS_ZH.index("數量")] = 0
            row[SHOP_HEADERS_ZH.index("預購功能")] = "Y"
            row[SHOP_HEADERS_ZH.index("預購商品可無限供貨")] = "N"
            row[SHOP_HEADERS_ZH.index("預購上限")] = 2
            row[SHOP_HEADERS_ZH.index('商品編號*')]=base; row[SHOP_HEADERS_ZH.index('商品名稱(繁體中文)*')]=base
            row[SHOP_HEADERS_ZH.index('實體店上架狀態')]="Y" if first_variant else None
            row[SHOP_HEADERS_ZH.index('每件商品最多 12 張主要圖片（若有多款式商品圖片擴充功能，則最多 300 張主要圖片。請注意，所有圖片連結的總字數不可超過 Excel 儲存格限制）*')]=SHOP_PUBLIC_IMAGE if first_variant else None
            row[SHOP_HEADERS_ZH.index('網店分類(繁體中文)')]=online_category if first_variant else None
            row[SHOP_HEADERS_ZH.index('POS分類(繁體中文)')]=pos_category if first_variant else None
            row[SHOP_HEADERS_ZH.index('原價格')]=price; row[SHOP_HEADERS_ZH.index('實體店價格')]=price; row[SHOP_HEADERS_ZH.index('成本價')]=cost
            row[SHOP_HEADERS_ZH.index('商品貨號')]=base if first_variant else None
            row[SHOP_HEADERS_ZH.index('VIP價')]=vip; row[SHOP_HEADERS_ZH.index('VVIP價')]=vvip; row[SHOP_HEADERS_ZH.index('SVIP價')]=svip
            row[SHOP_HEADERS_ZH.index('供應商')]=supplier if first_variant else None
            row[SHOP_HEADERS_ZH.index('商品管理標籤')]=product_tag if first_variant else None
            row[SHOP_HEADERS_ZH.index('規格名稱1(繁體中文)')]="顏色"; row[SHOP_HEADERS_ZH.index('規格名稱2(繁體中文)')]="尺寸"
            row[SHOP_HEADERS_ZH.index('選項名稱A(繁體中文)')]=color; row[SHOP_HEADERS_ZH.index('選項名稱B(繁體中文)')]=size
            row[SHOP_HEADERS_ZH.index('選項數量')]=0  # SHOP 選項數量固定為0
            row[SHOP_HEADERS_ZH.index('選項價格')]=price; row[SHOP_HEADERS_ZH.index('款式實體店價格')]=price
            row[SHOP_HEADERS_ZH.index('款式VIP價')]=vip; row[SHOP_HEADERS_ZH.index('款式VVIP價')]=vvip; row[SHOP_HEADERS_ZH.index('款式SVIP價')]=svip
            row[SHOP_HEADERS_ZH.index('款式成本')]=cost; row[SHOP_HEADERS_ZH.index('選項商品貨號')]=base; row[SHOP_HEADERS_ZH.index('商品條碼編號')]=barcode
            out_rows.append(row)
            first_variant=False
    if len(out_rows) > 65534:
        raise ValueError("官方 XLS 範本每批最多支援 65534 筆資料，請分批產生。")
    text_style = xlwt.easyxf(num_format_str="@")
    text_columns = {SHOP_HEADERS_ZH.index(name) for name in
                    ("商品編號*", "商品名稱(繁體中文)*", "商品貨號", "選項商品貨號", "商品條碼編號")}
    for row_index, row in enumerate(out_rows, start=2):
        for col_index, value in enumerate(row):
            if value is None:
                value = ""
            style = text_style if col_index in text_columns else xlwt.Style.default_style
            ws.write(row_index, col_index, value, style)
    bio = io.BytesIO()
    wb.save(bio)
    return f"{brand_name}-SHOPLINE商品匯入.xls", bio.getvalue(), pd.DataFrame(out_rows, columns=SHOP_HEADERS_ZH)


# -------------------------
# GitHub 永久保存（data 分支）
# -------------------------
GITHUB_OWNER = "WAWAPIG0303"
GITHUB_REPO = "an-ag-jb-purchase-system"
DATA_BRANCH = "data"
AN_CONFIG_PATHS = {
    "vendor": "data/廠商代碼.xlsx",
    "category": "data/類別.xlsx",
    "color": "data/類別5.xlsx",
    "purchase_template": "data/採購單空白範本.xlsx",
    "master_template": "data/商品基本資料空白範本.xlsx",
    "ledger": "data/貨號流水記錄_三碼001.json",
}
BRAND_CONFIG_PATHS = {
    "AN": AN_CONFIG_PATHS,
    "CLOUDY": {
        "vendor": "data/CLOUDY/廠商代碼.xlsx",
        "category": "data/CLOUDY/類別.xlsx",
        "color": "data/CLOUDY/類別5.xlsx",
        "purchase_template": "data/CLOUDY/採購單空白範本.xlsx",
        "master_template": "data/CLOUDY/商品基本資料空白範本.xlsx",
        "ledger": "data/CLOUDY/貨號流水記錄_四碼0001.json",
    },
    "AG": {
        "vendor": "data/AG/廠商代碼.xlsx",
        "category": "data/類別.xlsx",
        "color": "data/AG/類別5.xlsx",
        "purchase_template": "data/AG/採購單空白範本.xlsx",
        "master_template": "data/AG/商品基本資料空白範本.xlsx",
        "ledger": "data/AG/貨號流水記錄_四碼0001.json",
    },
    "JB": {
        "vendor": "data/JB/廠商代碼.xlsx",
        "category": "data/類別.xlsx",
        "color": "data/JB/類別5.xlsx",
        "purchase_template": "data/JB/採購單空白範本.xlsx",
        "master_template": "data/JB/商品基本資料空白範本.xlsx",
        "ledger": "data/JB/貨號流水記錄_四碼0001.json",
    },
}
CONFIG_PATHS = BRAND_CONFIG_PATHS[brand]

def get_token():
    try:
        return st.secrets["GITHUB_TOKEN"]
    except Exception:
        return ""

def gh_headers():
    return {
        "Authorization": f"Bearer {get_token()}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
    }

def gh_api(path, method="GET", payload=None):
    url=f"https://api.github.com/repos/{GITHUB_OWNER}/{GITHUB_REPO}{path}"
    return requests.request(method,url,headers=gh_headers(),json=payload,timeout=30)

def ensure_data_branch():
    r=gh_api(f"/git/ref/heads/{DATA_BRANCH}")
    if r.status_code==200:
        return
    main=gh_api("/git/ref/heads/main")
    if main.status_code!=200:
        raise RuntimeError("無法讀取 main 分支，請檢查 GITHUB_TOKEN 權限。")
    sha=main.json()["object"]["sha"]
    new=gh_api("/git/refs",method="POST",payload={"ref":f"refs/heads/{DATA_BRANCH}","sha":sha})
    if new.status_code not in (200,201,422):
        raise RuntimeError(f"無法建立 data 分支：{new.status_code}")

def gh_read_bytes(path):
    r=gh_api(f"/contents/{path}?ref={DATA_BRANCH}")
    if r.status_code==404:
        return None
    if r.status_code!=200:
        raise RuntimeError(f"讀取 {path} 失敗：{r.status_code}")
    return base64.b64decode(r.json()["content"])

def gh_write_bytes(path, content, message):
    cur=gh_api(f"/contents/{path}?ref={DATA_BRANCH}")
    payload={"message":message,"content":base64.b64encode(content).decode("ascii"),"branch":DATA_BRANCH}
    if cur.status_code==200:
        payload["sha"]=cur.json()["sha"]
    elif cur.status_code!=404:
        raise RuntimeError(f"檢查 {path} 失敗：{cur.status_code}")
    r=gh_api(f"/contents/{path}",method="PUT",payload=payload)
    if r.status_code not in (200,201):
        raise RuntimeError(f"儲存 {path} 失敗：{r.status_code} {r.text[:160]}")

def github_ready():
    if not get_token():
        return False,"尚未設定 GITHUB_TOKEN"
    r=gh_api("")
    if r.status_code!=200:
        return False,"GITHUB_TOKEN 無法讀取此儲存庫"
    try:
        ensure_data_branch()
    except Exception as e:
        return False,str(e)
    return True,""

# -------------------------
# Session state
# -------------------------
for k,v in {"ocr_df":None,"generated_zip":None}.items():
    if k not in st.session_state:
        st.session_state[k]=v

# -------------------------
# 永久保存連線與初始化
# -------------------------
ready, ready_msg = github_ready()
if not ready:
    st.error("尚未完成永久保存設定")
    st.code(ready_msg)
    st.info("請先到 Streamlit → Manage app → Settings → Secrets，加入 GITHUB_TOKEN。")
    st.stop()

config_bytes={}
missing=[]
for k,p in CONFIG_PATHS.items():
    b=gh_read_bytes(p)
    if b is None:
        missing.append(k)
    else:
        config_bytes[k]=b

fixed_keys=["vendor","category","color","purchase_template","master_template"]

# AG／JB／CLOUDY 第一次使用時，先複製 AN 現有固定資料到各自目錄。
# 複製後是獨立檔案，之後更新任一品牌不會影響其他品牌。
if brand != "AN" and any(k in missing for k in fixed_keys):
    for k in fixed_keys:
        if k not in missing:
            continue
        source = gh_read_bytes(AN_CONFIG_PATHS[k])
        if source is not None:
            gh_write_bytes(CONFIG_PATHS[k], source, f"初始化 {brand} {k}")
            config_bytes[k] = source
            missing.remove(k)

if any(k in missing for k in fixed_keys):
    st.header("🔧 第一次初始化")
    st.info("只做這一次。完成後，以後開啟網頁只需要上傳商品照片。")
    c1,c2,c3=st.columns(3)
    with c1:
        f_vendor=st.file_uploader("廠商代碼.xlsx",type=["xlsx"])
        f_category=st.file_uploader("類別.xlsx",type=["xlsx"])
    with c2:
        f_color=st.file_uploader("類別5.xlsx（顏色代號）",type=["xlsx"])
        f_purchase=st.file_uploader("採購單空白範本",type=["xlsx"])
    with c3:
        f_master=st.file_uploader("商品基本資料空白範本",type=["xlsx"])
    if st.button("💾 儲存固定設定",type="primary"):
        if not all([f_vendor,f_category,f_color,f_purchase,f_master]):
            st.error("請先上傳全部 5 個固定檔案。")
        else:
            with st.spinner("正在永久保存…"):
                gh_write_bytes(CONFIG_PATHS["vendor"],f_vendor.getvalue(),f"初始化 {brand} 廠商代碼")
                gh_write_bytes(CONFIG_PATHS["category"],f_category.getvalue(),f"初始化 {brand} 類別")
                gh_write_bytes(CONFIG_PATHS["color"],f_color.getvalue(),f"初始化 {brand} 顏色代號")
                gh_write_bytes(CONFIG_PATHS["purchase_template"],f_purchase.getvalue(),f"初始化 {brand} 採購單範本")
                gh_write_bytes(CONFIG_PATHS["master_template"],f_master.getvalue(),f"初始化 {brand} 商品基本資料範本")
                if gh_read_bytes(CONFIG_PATHS["ledger"]) is None:
                    default=json.dumps({"next_sequence":1,"assignments":{}},ensure_ascii=False,indent=2).encode("utf-8")
                    gh_write_bytes(CONFIG_PATHS["ledger"],default,"初始化貨號流水")
            st.success("固定設定已永久保存。請重新整理頁面。")
    st.stop()

if "ledger" not in config_bytes:
    default=json.dumps({"next_sequence":1,"assignments":{}},ensure_ascii=False,indent=2).encode("utf-8")
    gh_write_bytes(CONFIG_PATHS["ledger"],default,"初始化貨號流水")
    config_bytes["ledger"]=default

vendor_map=read_lookup(config_bytes["vendor"],"vendor")
category_map=read_lookup(config_bytes["category"],"category")
if brand == "CLOUDY":
    # 不需另外上傳類別對照表；同時接受9與09、7與07。
    category_map.update({"9": "內褲", "09": "內褲", "7": "配件", "07": "配件"})
color_map=read_color_lookup(config_bytes["color"])
ledger=json.loads(config_bytes["ledger"].decode("utf-8"))
ledger.setdefault("next_sequence",1)
ledger.setdefault("assignments",{})
if brand == "AN":
    ledger["next_sequence_by_category"] = build_category_next_sequences(ledger)
elif brand == "CLOUDY":
    ledger["next_sequence_by_category"] = build_cloudy_next_sequences(ledger)
else:
    code_field = "prefix11" if brand == "AG" else "base8"
    ledger["next_sequence_by_category"] = build_category_next_sequences_4(ledger, code_field)
if brand in ("AN", "AG", "JB", "CLOUDY"):
    width = 3 if brand == "AN" else 4
    seq_summary = "｜".join(
        f'{cat} {int(ledger["next_sequence_by_category"].get(str(code),1)):0{width}d}'
        for cat, code in ACTIVE_CATEGORY_PRODUCT_CODE.items()
    )
    st.success(f"{brand} 設定已自動載入｜各類別下一號：{seq_summary}")

with st.expander("⚙️ 管理固定設定（平常不用開）"):
    replace_kind=st.selectbox("要更新的資料",[
        "廠商代碼.xlsx","類別.xlsx","類別5.xlsx","採購單空白範本.xlsx","商品基本資料空白範本.xlsx"
    ],key=f"{brand}_replace_kind")
    replace_file=st.file_uploader("選擇新版檔案",type=["xlsx"],key=f"{brand}_replace_config")
    replace_map={"廠商代碼.xlsx":"vendor","類別.xlsx":"category","類別5.xlsx":"color",
                 "採購單空白範本.xlsx":"purchase_template","商品基本資料空白範本.xlsx":"master_template"}
    if st.button("更新固定設定",disabled=replace_file is None,key=f"{brand}_replace_button"):
        key=replace_map[replace_kind]
        gh_write_bytes(CONFIG_PATHS[key],replace_file.getvalue(),f"更新 {replace_kind}")
        st.success("更新完成，重新整理後生效。")


def rebuild_rows_from_variant_text(edited_df):
    """
    依每張照片的「顏色尺寸原文」重新建立顏色/尺寸/數量。
    不重新跑 OCR，因此穩定、低資源。
    """
    rebuilt = []
    errors = []

    for source, group in edited_df.groupby("來源照片", sort=False):
        base = group.iloc[0].to_dict()
        raw = str(base.get("顏色尺寸原文", "") or "").strip()

        if not raw:
            errors.append(f"{source}：顏色尺寸原文是空白")
            rebuilt.extend(group.to_dict("records"))
            continue

        parsed = parse_sizes_qty(raw)
        if not parsed:
            errors.append(f"{source}：無法從「{raw}」拆出顏色尺寸")
            rebuilt.extend(group.to_dict("records"))
            continue

        for color, size, qty in parsed:
            row = dict(base)
            row["顏色"] = color
            row["尺寸"] = size
            row["數量"] = qty
            row["辨識警示"] = ""
            rebuilt.append(row)

    return pd.DataFrame(rebuilt), errors



def append_manual_variant(df, source_value, color, size, qty):
    """
    人工新增顏色/尺寸/數量：
    複製同商品既有完整資料，只覆蓋顏色、尺寸、數量。
    避免 data_editor 新增空白列後因廠商/原編/類別為空而在輸出 groupby 時被忽略。
    """
    if df is None or df.empty:
        raise ValueError("目前沒有可新增的商品資料。")

    work = df.copy()

    # source_value 格式：來源照片｜原廠編號
    source_photo = source_value.split("｜", 1)[0].strip()
    original = source_value.split("｜", 1)[1].strip() if "｜" in source_value else ""

    mask = work["來源照片"].astype(str).eq(source_photo)
    if original and "原廠編號" in work.columns:
        mask &= work["原廠編號"].astype(str).eq(original)

    candidates = work[mask]
    if candidates.empty:
        raise ValueError("找不到要新增資料的商品。")

    base = candidates.iloc[0].to_dict()
    base["顏色"] = str(color or "").strip()
    base["尺寸"] = str(size or "").strip().upper()
    base["數量"] = safe_int(qty, None)
    base["辨識警示"] = ""
    base["資料來源"] = "人工新增"

    # 顏色尺寸原文不再拿來覆蓋人工新增內容
    if "顏色尺寸原文" in base:
        base["顏色尺寸原文"] = str(base.get("顏色尺寸原文", "") or "")

    return pd.concat([work, pd.DataFrame([base])], ignore_index=True)


def mark_manual_edits_as_final(df):
    """
    將目前 data_editor 畫面視為最終確認資料。
    後續產生 Excel 一律使用這份，不再重新 OCR / 重新拆分。
    """
    out = df.copy()
    if "資料來源" not in out.columns:
        out["資料來源"] = ""
    out["資料來源"] = out["資料來源"].replace("", "人工確認")
    return out

# -------------------------
# 日常操作：只上傳照片
# -------------------------
def start_new_batch():
    """Clear batch widgets before rerendering; keep persistent configuration."""
    st.session_state["ocr_df"] = None
    st.session_state["generated_zip"] = None
    for state_key in list(st.session_state.keys()):
        key = str(state_key)
        if key in ("editor", "images") or key.startswith("batch_images_"):
            st.session_state.pop(state_key, None)
        elif key.startswith(("AN_", "AG_", "JB_", "CLOUDY_")) and any(
            token in key for token in ("_batch_vendor", "_summary_", "_note2_", "_manual_variant_", "_manual_seq_", "_color_", "_shop_class_")
        ):
            st.session_state.pop(state_key, None)
        elif key.startswith(("shop_vip_", "shop_vvip_", "shop_svip_")):
            st.session_state.pop(state_key, None)
    st.session_state["batch_upload_version"] = st.session_state.get("batch_upload_version", 0) + 1

st.button("🔄 開始新一批", on_click=start_new_batch, key="start_new_batch")
st.caption("先下載本批檔案再開始新一批；按下後會清除照片與本批資料。季別、貨號共用設定及已儲存的流水號紀錄會保留。")

st.header("① 上傳商品照片")
images=st.file_uploader("可一次選多張 JPG / PNG / WEBP",type=["jpg","jpeg","png","webp"],accept_multiple_files=True,key=f"batch_images_{brand}_{st.session_state.get('batch_upload_version', 0)}")

if st.button("🔍 開始 OCR 辨識",type="primary",disabled=not images):
    try:
        for state_key in list(st.session_state.keys()):
            if str(state_key).startswith(("AN_summary_","AG_summary_","JB_summary_","CLOUDY_summary_")):
                st.session_state.pop(state_key, None)
            if str(state_key).endswith("_summary_editor"):
                st.session_state.pop(state_key, None)
            if str(state_key).endswith("_note2_editor"):
                st.session_state.pop(state_key, None)
        rows=[]; progress=st.progress(0)
        for i,img in enumerate(images):
            rows.extend(parse_image(img,vendor_map,category_map))
            progress.progress((i+1)/len(images))
        st.session_state.ocr_df=pd.DataFrame(rows)
        st.session_state.pop(f"{brand}_batch_vendor",None)
        st.session_state.pop(f"{brand}_batch_vendor_code",None)
        st.session_state.pop("editor",None)
        st.success(f"完成，共辨識 {len(images)} 張照片。")
    except Exception as e:
        st.error(f"OCR 失敗：{e}")

if st.session_state.ocr_df is not None:
    st.header("② 確認／修改資料")
    st.info("可以直接點表格修改。新廠商請填入『廠商名稱＋廠商代碼』，產生後會自動永久保存。")
    first_row=st.session_state.ocr_df.iloc[0] if not st.session_state.ocr_df.empty else {}
    first_vendor=first_row.get("廠商","")
    first_vendor_code=first_row.get("廠商代碼","")
    batch_vendor_default="" if pd.isna(first_vendor) else str(first_vendor).strip()
    batch_code_default="" if pd.isna(first_vendor_code) else str(first_vendor_code).strip()
    bv1,bv2,bv3=st.columns([2,1,1])
    with bv1:
        batch_vendor=st.text_input(
            "本批廠商名稱",value=batch_vendor_default,key=f"{brand}_batch_vendor",
            on_change=sync_batch_vendor_code,args=(brand,vendor_map)
        )
    known_vendor_code=lookup_vendor_code(batch_vendor,vendor_map)
    if known_vendor_code:
        st.session_state[f"{brand}_batch_vendor_code"]=known_vendor_code
    with bv2:
        batch_vendor_code=st.text_input(
            "本批廠商代碼",value=batch_code_default,key=f"{brand}_batch_vendor_code",
            disabled=bool(known_vendor_code)
        )
    with bv3:
        st.write("")
        apply_batch_vendor=st.button("套用本批全部資料",key=f"{brand}_apply_batch_vendor")
    if known_vendor_code:
        st.caption(f"已找到廠商代碼：{known_vendor_code}；按「套用本批全部資料」即可帶入。")
    elif batch_vendor.strip():
        st.caption("查無唯一對應廠商，請確認名稱；新廠商請手動輸入代碼。")
    if apply_batch_vendor:
        if not batch_vendor.strip() or not batch_vendor_code.strip():
            st.error("請同時輸入本批廠商名稱與廠商代碼。")
        else:
            batch_df=st.session_state.ocr_df.copy()
            batch_df["廠商"]=batch_vendor.strip()
            batch_df["廠商代碼"]=batch_vendor_code.strip()
            st.session_state.ocr_df=batch_df
            st.session_state.pop("editor",None)
            st.success(f"已將廠商「{batch_vendor.strip()}」／代碼「{batch_vendor_code.strip()}」套用到本批全部資料。")
    editor_df=st.session_state.ocr_df.drop(columns=["OCR文字"],errors="ignore").copy()
    if "數量" in editor_df.columns:
        # OCR 未辨識時可能留下 None／文字，會讓 Streamlit 將整欄判定為混合格式並鎖住。
        # 統一轉成可留白的整數欄，讓使用者可直接補填或修改。
        editor_df["數量"]=pd.to_numeric(editor_df["數量"],errors="coerce").astype("Int64")
    locked_review_columns=["摘要"]
    if brand in ("AN","AG","JB","CLOUDY"):
        locked_review_columns.append("備註2")
    edited=st.data_editor(
        editor_df,
        num_rows="dynamic",
        use_container_width=True,
        disabled=locked_review_columns,
        column_config={
            "數量":st.column_config.NumberColumn(
                "數量",min_value=0,step=1,format="%d"
            )
        },
        key="editor"
    )
    edited=edited.copy()

    # 目前畫面上的人工修改就是最終資料來源
    edited = mark_manual_edits_as_final(edited)

    # 照片辨識後立即顯示逐款摘要表：同一原廠編號只需填寫一次。
    summary_records=[]
    for (vendor_code,original),indexes in edited.groupby(
        ["廠商代碼","原廠編號"],sort=False
    ).groups.items():
        idx_list=list(indexes)
        existing=[
            str(v).strip() for v in edited.loc[idx_list,"摘要"].tolist()
            if str(v).strip() and str(v).strip().lower()!="nan"
        ] if "摘要" in edited.columns else []
        summary_records.append({
            "廠商代碼":vendor_code,
            "原廠編號":original,
            "摘要":existing[0] if existing else "",
        })

    st.subheader(f"{brand} 每款摘要表（照片上傳後填寫）")
    st.caption("每個原廠編號只需填一次，系統會自動套用該款全部顏色與尺寸。")
    summary_table=st.data_editor(
        pd.DataFrame(summary_records,columns=["廠商代碼","原廠編號","摘要"]),
        hide_index=True,
        num_rows="fixed",
        use_container_width=True,
        disabled=["廠商代碼","原廠編號"],
        column_config={
            "摘要":st.column_config.TextColumn(
                "摘要／中文備註" if brand=="AG" else "摘要",
            )
        },
        key=f"{brand}_summary_editor",
    )
    for _,summary_row in summary_table.iterrows():
        summary_value=summary_row["摘要"]
        if pd.isna(summary_value):
            summary_value=""
        same_product=(
            edited["廠商代碼"].astype(str).eq(str(summary_row["廠商代碼"]))
            & edited["原廠編號"].astype(str).eq(str(summary_row["原廠編號"]))
        )
        edited.loc[same_product,"摘要"]=str(summary_value).strip()

    # 各品牌備註2選填：同款所有顏色／尺寸共用。
    if brand in ("AN","AG","JB","CLOUDY"):
        note2_records=[]
        for (vendor_code,original),indexes in edited.groupby(
            ["廠商代碼","原廠編號"],sort=False
        ).groups.items():
            idx_list=list(indexes)
            existing=[
                str(v).strip() for v in edited.loc[idx_list,"備註2"].tolist()
                if str(v).strip() and str(v).strip().lower()!="nan"
            ] if "備註2" in edited.columns else []
            note2_records.append({
                "廠商代碼":vendor_code,
                "原廠編號":original,
                "備註2":existing[0] if existing else "",
            })

        st.subheader(f"{brand} 每款備註2（選填）")
        st.caption("每個原廠編號只需填一次，系統會自動套用該款全部顏色與尺寸；沒有內容可以留白。")
        note2_table=st.data_editor(
            pd.DataFrame(note2_records,columns=["廠商代碼","原廠編號","備註2"]),
            hide_index=True,
            num_rows="fixed",
            use_container_width=True,
            disabled=["廠商代碼","原廠編號"],
            key=f"{brand}_note2_editor",
        )
        for _,note2_row in note2_table.iterrows():
            note2_value=note2_row["備註2"]
            if pd.isna(note2_value):
                note2_value=""
            same_product=(
                edited["廠商代碼"].astype(str).eq(str(note2_row["廠商代碼"]))
                & edited["原廠編號"].astype(str).eq(str(note2_row["原廠編號"]))
            )
            edited.loc[same_product,"備註2"]=str(note2_value).strip()

    st.info(
        "人工修改優先：你在這個表格修改的顏色、尺寸、數量，"
        "以及下方「新增顏色／尺寸／數量」加入的資料，"
        "都會直接用於最後 Excel，不會再被 OCR 覆蓋。"
    )

    with st.expander("➕ 新增顏色／尺寸／數量", expanded=False):
        product_options = []
        if not edited.empty and all(c in edited.columns for c in ["來源照片","原廠編號"]):
            seen = set()
            for _, r in edited.iterrows():
                label = f'{str(r.get("來源照片","")).strip()}｜{str(r.get("原廠編號","")).strip()}'
                if label not in seen:
                    seen.add(label)
                    product_options.append(label)

        manual_product = st.selectbox(
            "選擇要新增的商品",
            product_options,
            key=f"{brand}_manual_variant_product"
        ) if product_options else None

        mc1, mc2, mc3 = st.columns(3)
        with mc1:
            manual_color = st.text_input("顏色", key=f"{brand}_manual_variant_color", placeholder="例如：卡其")
        with mc2:
            manual_size = st.text_input("尺寸", key=f"{brand}_manual_variant_size", placeholder="例如：M")
        with mc3:
            manual_qty = st.number_input(
                "數量",
                min_value=0,
                max_value=9999,
                value=0,
                step=1,
                key=f"{brand}_manual_variant_qty"
            )

        if st.button("➕ 加入這筆資料", type="primary", key=f"{brand}_add_manual_variant"):
            try:
                if not manual_product:
                    raise ValueError("請先選擇商品。")
                if not str(manual_color).strip():
                    raise ValueError("請填顏色。")
                if not str(manual_size).strip():
                    raise ValueError("請填尺寸。")
                if int(manual_qty) <= 0:
                    raise ValueError("數量必須大於 0。")

                base_df = edited.copy()
                new_df = append_manual_variant(
                    base_df,
                    manual_product,
                    manual_color,
                    manual_size,
                    int(manual_qty)
                )
                st.session_state.ocr_df = new_df
                # 清掉 data_editor widget 狀態，讓新列完整顯示
                if "editor" in st.session_state:
                    del st.session_state["editor"]
                st.success("已加入人工資料，這筆會帶入最後 Excel。")
                st.rerun()
            except Exception as e:
                st.error(str(e))

    st.caption(
        "「依顏色尺寸原文重新拆分」只在你想整批重建 OCR 顏色資料時使用。"
        "若你已經人工修改／新增完成，就不要再按重新拆分，以免重新建立列。"
    )

    if st.button("🔄 依顏色尺寸原文重新拆分"):
        rebuilt_df, rebuild_errors = rebuild_rows_from_variant_text(edited)
        st.session_state.ocr_df = rebuilt_df
        if rebuild_errors:
            st.warning("；".join(rebuild_errors))
        else:
            st.success("顏色、尺碼、數量已重新拆分。")
        st.rerun()

    if "辨識警示" in edited.columns:
        warnings=[
            str(x).strip()
            for x in edited["辨識警示"].fillna("").tolist()
            if str(x).strip()
        ]
        if warnings:
            st.warning(
                "⚠️ 系統偵測到顏色／尺寸可能漏辨識，請先確認表格後再產生採購單。\n\n"
                + "\n".join("• "+w for w in sorted(set(warnings)))
            )
    for idx,row in edited.iterrows():
        vname=clean(row.get("廠商",""))
        matched_vendor_code=lookup_vendor_code(vname,vendor_map)
        if matched_vendor_code:
            edited.at[idx,"廠商代碼"]=matched_vendor_code
        ccode=clean(row.get("類別代碼",""))
        if ccode in category_map:
            edited.at[idx,"類別"]=category_map[ccode]

    a,b,c,d=st.columns(4)
    if brand == "AN":
        brand_code="006"
        with a: st.text_input("品牌代碼",value=brand_code,disabled=True,key="AN_brand_code")
        with b: season=st.text_input("季別",key="AN_season")
        with c: custom_code=st.text_input("8碼貨號第3～5碼",max_chars=3,placeholder="例如 813",key="AN_custom")
    elif brand == "CLOUDY":
        from datetime import datetime
        from zoneinfo import ZoneInfo
        brand_code = "012"
        with a: st.text_input("品牌代碼", value=brand_code, disabled=True, key="CLOUDY_brand_code")
        with b: cloudy_year = st.number_input("西元年份", min_value=2000, max_value=2099, value=datetime.now(ZoneInfo("Asia/Taipei")).year, step=1, key="CLOUDY_year")
        with c: cloudy_period = st.radio("季別分類", ["春夏｜1", "秋冬｜2"], index=1, horizontal=True, key="CLOUDY_period")
        cloudy_season_digit = "1" if cloudy_period.startswith("春夏") else "2"
        season = f"{cloudy_year}{cloudy_season_digit}"
        with d: st.text_input("商品基本資料季別（自動帶入）", value=season, disabled=True)
        st.caption(f"CLOUDY 貨號：7＋商品代碼＋{str(cloudy_year)[-1]}＋{cloudy_season_digit}＋4碼流水號；各類別獨立接續，季別變更時可逐款自行設定起號。")
        st.info("CLOUDY 類別代碼：內褲填9（貨號第2碼9）；襪子／配件填7（貨號第2碼7）。襪子與配件共用同一組流水號。")
    elif brand == "AG":
        with a: ag_period=st.radio("貨號第1碼",["春夏｜5","秋冬｜9"],horizontal=True,key="AG_period")
        ag_code_digit="5" if ag_period.startswith("春夏") else "9"
        brand_code="008"
        with b: st.text_input("品牌代碼",value=brand_code,disabled=True,key="AG_brand_code")
        with c: custom_code=st.text_input("13碼第7～8碼（整批共用）",max_chars=2,placeholder="例如 23",key="AG_custom")
        with d: season=st.text_input("季別（自行輸入）",key="AG_season")
    else:
        with a: jb_code_digit=st.text_input("8碼貨號第1碼",value="3",max_chars=1,key="JB_brand_digit")
        brand_code="011"
        with b: st.text_input("品牌代碼",value=brand_code,disabled=True,key="JB_brand_code")
        with c: season=st.text_input("季別",key="JB_season")
        with d: custom_code=st.text_input("8碼第7～8碼（整批共用）",max_chars=2,placeholder="例如 23",key="JB_custom")
    purchase_date=st.text_input(
        "採購日期（選填）",placeholder="例如 8/27",key=f"{brand}_purchase_date"
    )
    build_date=st.text_input(
        "建檔日期（選填）",placeholder="例如 20260827",key=f"{brand}_build_date"
    )
    optional_page=st.text_input(
        "起始頁碼（選填）",placeholder="空白時自動從第1頁開始",key=f"{brand}_page"
    )

    shop_classifications = {}
    shop_price_overrides = {}
    shop_supplier = ""
    shop_product_tag = ""
    shop_online_category = None
    if brand in ("AN", "CLOUDY"):
        st.subheader("SHOPLINE 匯入設定")
        st.caption("SHOP 範本版本：2026-11-06 官方 XLS｜65 欄至 BM｜數量、選項數量每筆為 0")
        sc1,sc2=st.columns(2)
        with sc1:
            if brand == "CLOUDY":
                default_supplier = f"{cloudy_year}{'春夏' if cloudy_season_digit == '1' else '秋冬'}Cloudy"
                supplier_key = "CLOUDY_shop_supplier"
                if supplier_key in st.session_state:
                    st.session_state[supplier_key] = normalize_cloudy_shop_supplier(st.session_state[supplier_key])
                shop_supplier=st.text_input("供應商（本批輸入一次）",value=default_supplier,key=supplier_key)
                st.caption("名稱需與 SHOPLINE 完全一致，例如：2026秋冬Cloudy（不加空格）。")
            else:
                shop_supplier=st.text_input("供應商（本批輸入一次）",key=f"{brand}_shop_supplier")
        with sc2:
            shop_product_tag=st.text_input("商品管理標籤（本批輸入一次）",key=f"{brand}_shop_tag")

        if brand == "CLOUDY":
            # 只遷移已知錯誤的舊預設值；保留使用者另填的其他分類路徑。
            if st.session_state.get("CLOUDY_shop_online_category") in CLOUDY_SHOP_LEGACY_ONLINE_CATEGORIES:
                st.session_state["CLOUDY_shop_online_category"] = CLOUDY_SHOP_ONLINE_CATEGORY
            shop_online_category = st.text_input(
                "CLOUDY 網店分類名稱（本批共用）", value=CLOUDY_SHOP_ONLINE_CATEGORY,
                key="CLOUDY_shop_online_category",
                help="預設只帶入已確認可匯入的父分類，不接全系列商品子分類；請保留原始大小寫、空格及雲朵符號。"
            )
            st.caption("每款請選擇一個 CLOUDY POS 分類；同款所有顏色及尺寸共用。不影響貨號第2碼的商品類別。")
            for n, ((vendor_code, original), group) in enumerate(edited.groupby(["廠商代碼", "原廠編號"], sort=False), 1):
                key = f"{vendor_code}|{original}"
                shop_classifications[key] = st.selectbox(
                    f"款式 {original}｜CLOUDY POS 分類", CLOUDY_SHOP_POS_CATEGORIES,
                    index=None, placeholder="請選擇 POS 分類",
                    key=f"CLOUDY_shop_class_{n}_{vendor_code}_{original}"
                )
        else:
            st.caption("每款可分別選擇網店分類與 POS 分類；同款所有顏色及尺寸共用，不影響貨號編碼。")
            for n, ((vendor_code, original), group) in enumerate(edited.groupby(["廠商代碼", "原廠編號"], sort=False), 1):
                key = f"{vendor_code}|{original}"
                system_category = str(group.iloc[0].get("類別", "")).strip()
                default_online, default_pos = SHOP_CLASSIFICATIONS.get(system_category, (None, None))
                online_col, pos_col = st.columns([2, 1])
                with online_col:
                    online_choice = st.selectbox(
                        f"款式 {original}｜ANANAS 網店分類", AN_SHOP_ONLINE_CATEGORIES,
                        index=AN_SHOP_ONLINE_CATEGORIES.index(default_online) if default_online in AN_SHOP_ONLINE_CATEGORIES else None,
                        placeholder="請選擇網店分類",
                        key=f"AN_shop_class_online_{n}_{vendor_code}_{original}",
                        format_func=lambda path: path.split(">", 1)[-1].replace(">", " › ")
                    )
                with pos_col:
                    pos_choice = st.selectbox(
                        f"款式 {original}｜ANANAS POS 分類", AN_SHOP_POS_CATEGORIES,
                        index=AN_SHOP_POS_CATEGORIES.index(default_pos) if default_pos in AN_SHOP_POS_CATEGORIES else None,
                        placeholder="請選擇 POS 分類",
                        key=f"AN_shop_class_pos_{n}_{vendor_code}_{original}"
                    )
                shop_classifications[key] = {"online": online_choice, "pos": pos_choice}
        shop_prices=[]
        for value in edited.get("售價",pd.Series(dtype=object)).tolist():
            price=safe_int(value,None)
            if price is not None and price not in SHOP_MEMBER_PRICES and price not in shop_prices:
                shop_prices.append(price)
        st.caption("VIP／VVIP／SVIP 售價：對照表有資料時自動帶入；以下查無資料的售價可手動選填，未填的欄位留白。")
        if shop_prices:
            for price in shop_prices:
                pc1,pc2,pc3=st.columns(3)
                with pc1: vip=st.number_input(f"售價 {price}｜VIP（選填）",min_value=1,value=None,step=1,placeholder="留白不帶入",key=f"{brand}_shop_vip_{price}")
                with pc2: vvip=st.number_input(f"售價 {price}｜VVIP（選填）",min_value=1,value=None,step=1,placeholder="留白不帶入",key=f"{brand}_shop_vvip_{price}")
                with pc3: svip=st.number_input(f"售價 {price}｜SVIP（選填）",min_value=1,value=None,step=1,placeholder="留白不帶入",key=f"{brand}_shop_svip_{price}")
                shop_price_overrides[price]=(vip,vvip,svip)

    batch_categories = []
    manual_sequences = {}

    if "類別" in edited.columns:
        for cat in edited["類別"].dropna().astype(str):
            cat = cat.strip()
            if cat in ACTIVE_CATEGORY_PRODUCT_CODE and cat not in batch_categories:
                batch_categories.append(cat)

    width = 3 if brand == "AN" else 4
    st.subheader(f"{brand} 款式流水號（依類別分開計算）")
    if batch_categories:
        cols=st.columns(min(4,len(batch_categories)))
        for i,cat in enumerate(batch_categories):
            catcode=str(ACTIVE_CATEGORY_PRODUCT_CODE[cat])
            next_no=int(ledger["next_sequence_by_category"].get(catcode,1))
            with cols[i % len(cols)]:
                st.metric(f"{cat} 下一號",f"{next_no:0{width}d}")
    else:
        st.caption("完成類別確認後，這裡會顯示各類別下一個流水號。")

    seq_label=st.radio(
        "編號方式",["按照各類別系統紀錄接續","逐款自行設定流水號"],
        horizontal=True,key=f"{brand}_seq_mode"
    )
    seq_mode="system" if seq_label=="按照各類別系統紀錄接續" else "manual"
    if seq_mode=="manual":
        if brand == "CLOUDY":
            st.info("CLOUDY 自行設定範圍0001～9999；不同款式不可使用相同貨號。")
        st.caption(f"每個不同款式可自行輸入{width}碼流水號；舊款也可改號。同款不同顏色共用。" if brand == "CLOUDY" else f"每個不同款式可自行輸入{width}碼流水號；舊款也可改號，且不檢查重複號碼。同款不同顏色共用。")
        style_keys=[f"{vendor_code}|{original}" for (vendor_code,original),_ in edited.groupby(["廠商代碼","原廠編號"],sort=False)]
        cols=st.columns(min(3,max(1,len(style_keys))))
        category_offsets={}
        for i,key in enumerate(style_keys):
            vendor_code,original=key.split("|",1)
            style_group=edited[(edited["廠商代碼"].astype(str)==vendor_code)&(edited["原廠編號"].astype(str)==original)]
            cat=str(style_group.iloc[0]["類別"]).strip()
            catcode=str(ACTIVE_CATEGORY_PRODUCT_CODE.get(cat,""))
            old=ledger.get("assignments",{}).get(key,{})
            old_code=str(old.get("prefix11" if brand=="AG" else "base8","") or "")
            old_valid=re.fullmatch(r"\d{11}",old_code) if brand=="AG" else re.fullmatch(r"\d{8}",old_code)
            if old_valid:
                default_seq=int(old_code[5:8] if brand=="AN" else (old_code[4:8] if brand=="CLOUDY" else old_code[2:6]))
            else:
                offset=category_offsets.get(catcode,0)
                default_seq=min((10**width)-1,int(ledger["next_sequence_by_category"].get(catcode,1))+offset)
                category_offsets[catcode]=offset+1
            with cols[i % len(cols)]:
                manual_sequences[key]=st.number_input(
                    f"{cat}｜款式 {original} 流水號",min_value=1,max_value=(10**width)-1,
                    value=default_seq,step=1,key=f"{brand}_manual_seq_{vendor_code}_{original}"
                )

    live_color_map=dict(color_map)
    missing_colors=[]
    if "顏色" in edited.columns:
        for x in edited["顏色"].dropna().astype(str):
            cname=normalize_color(x)
            if cname and cname not in live_color_map:
                missing_colors.append(cname)
    if missing_colors:
        st.warning("以下顏色尚無代號，請補上 2 碼：")
        for cname in sorted(set(missing_colors)):
            val=st.text_input(f"{cname} 的2碼顏色代號",max_chars=2,key=f"{brand}_color_{cname}")
            if re.fullmatch(r"\d{2}",val or ""):
                live_color_map[cname]=val

    if all(col in edited.columns for col in ["顏色","尺寸","數量"]):
        st.subheader("數量快速檢查")
        try:
            qty_check = (
                edited.groupby("顏色", dropna=False)["數量"]
                .sum()
                .reset_index()
                .rename(columns={"數量":"顏色總數量"})
            )
            st.dataframe(qty_check, use_container_width=True, hide_index=True)
        except Exception:
            pass

    st.header("③ 產生採購單")
    generate_label="✅ 產生採購單＋商品基本資料＋SHOPLINE匯入檔" if brand in ("AN", "CLOUDY") else "✅ 產生採購單＋商品基本資料"
    if st.button(generate_label,type="primary"):
        try:
            required=["廠商","廠商代碼","原廠編號","類別代碼","類別","顏色","尺寸","進價","售價","數量"]
            problems=[]
            for i,row in edited.iterrows():
                miss=[col for col in required if pd.isna(row.get(col)) or str(row.get(col)).strip()==""]
                if miss: problems.append(f'第 {i+1} 列缺少：{"、".join(miss)}')
            if problems: raise ValueError("；".join(problems[:8]))
            if brand == "AN" and not re.fullmatch(r"\d{3}",custom_code or ""):
                raise ValueError("AN 8碼貨號第3～5碼必須輸入3位數字。")
            if brand in ("AG", "JB") and not re.fullmatch(r"\d{2}",custom_code or ""):
                raise ValueError(f"{brand} 第7～8碼必須輸入2位數字。")
            if brand == "JB" and not re.fullmatch(r"\d",jb_code_digit or ""):
                raise ValueError("JB 8碼貨號第1碼必須輸入1位數字。")
            if purchase_date.strip() and not re.fullmatch(r"\d{1,2}/\d{1,2}", purchase_date.strip()):
                raise ValueError("採購日期請使用 8/27 格式。")
            if build_date.strip() and not re.fullmatch(r"\d{8}", build_date.strip()):
                raise ValueError("建檔日期請使用 20260827 格式（8位數字）。")
            # 人工確認資料優先：產生前固定使用目前畫面 edited
            confirmed_df = mark_manual_edits_as_final(edited)
            st.session_state.ocr_df = confirmed_df.copy()

            if brand == "AG":
                if not str(season or "").strip():
                    raise ValueError("請輸入 AG 商品基本資料的季別。")

            if brand == "AN":
                final_df,working,code_by_key,statuses=assign_an_codes(
                    confirmed_df,ledger,custom_code,seq_mode,manual_sequences
                )
            elif brand == "CLOUDY":
                final_df,working,code_by_key,statuses=assign_cloudy_codes(
                    confirmed_df,ledger,cloudy_year,cloudy_season_digit,seq_mode,manual_sequences
                )
            elif brand == "AG":
                final_df,working,code_by_key,statuses=assign_ag_codes(
                    confirmed_df,ledger,ag_code_digit,custom_code,seq_mode,manual_sequences,live_color_map
                )
            else:
                final_df,working,code_by_key,statuses=assign_jb_codes(
                    confirmed_df,ledger,jb_code_digit,custom_code,seq_mode,manual_sequences
                )

            purchase_outputs=create_purchase_workbooks(
                final_df,config_bytes["purchase_template"],brand,brand_code,purchase_date.strip(),optional_page
            )
            master_name,master_bytes,master_df=create_master_workbook(
                final_df,config_bytes["master_template"],code_by_key,live_color_map,
                brand,brand_code,season,build_date.strip()
            )

            shop_name=shop_bytes=shop_df=None
            if brand in ("AN", "CLOUDY"):
                if not shop_supplier.strip():
                    raise ValueError("請輸入 SHOPLINE 供應商。")
                if not shop_product_tag.strip():
                    raise ValueError("請輸入 SHOPLINE 商品管理標籤。")
                shop_name,shop_bytes,shop_df=create_shopline_workbook(
                    final_df,code_by_key,live_color_map,shop_classifications,
                    shop_supplier.strip(),shop_product_tag.strip(),shop_price_overrides,brand_name=brand,online_category_override=shop_online_category
                )

            zbio=io.BytesIO()
            with zipfile.ZipFile(zbio,"w",zipfile.ZIP_DEFLATED) as z:
                for name,data in purchase_outputs.items(): z.writestr(name,data)
                z.writestr(master_name,master_bytes)
                if shop_name and shop_bytes:
                    z.writestr(shop_name,shop_bytes)
            st.session_state.generated_zip=zbio.getvalue()

            # 永久保存流水號
            ledger_bytes=json.dumps(working,ensure_ascii=False,indent=2).encode("utf-8")
            gh_write_bytes(CONFIG_PATHS["ledger"],ledger_bytes,f"更新 {brand} 採購貨號流水")

            # 永久保存新增/更正廠商
            updated_vendor=dict(vendor_map); vendor_changed=False
            for _,r in final_df.iterrows():
                name=clean(r["廠商"]); code=str(r["廠商代碼"]).strip()
                if name and code and updated_vendor.get(name)!=code:
                    updated_vendor[name]=code; vendor_changed=True
            if vendor_changed:
                gh_write_bytes(CONFIG_PATHS["vendor"],vendor_map_to_excel(updated_vendor),f"更新 {brand} 廠商代碼")

            if brand in ("AN", "AG", "JB", "CLOUDY"):
                width = 3 if brand == "AN" else 4
                next_summary = "｜".join(
                    f'{cat} {int(working["next_sequence_by_category"].get(str(code),1)):0{width}d}'
                    for cat, code in ACTIVE_CATEGORY_PRODUCT_CODE.items()
                    if cat in batch_categories
                )
                st.success(f"完成！{brand} 各類別流水號已永久保存｜{next_summary}")
            for s in statuses: st.write("•",s)

            st.subheader("本次採購單實際輸出資料")
            preview_cols = [
                c for c in ["廠商","原廠編號","貨號","類別","顏色","尺寸","數量","資料來源"]
                if c in final_df.columns
            ]
            st.dataframe(final_df[preview_cols], use_container_width=True, hide_index=True)

            st.subheader("商品基本資料預覽")
            st.dataframe(master_df,use_container_width=True)
            if brand in ("AN", "CLOUDY") and shop_df is not None:
                st.subheader("SHOPLINE 匯入資料預覽")
                shop_preview=["商品編號*","商品名稱(繁體中文)*","網店分類(繁體中文)","POS分類(繁體中文)","選項名稱A(繁體中文)","選項名稱B(繁體中文)","選項數量","商品條碼編號"]
                st.dataframe(shop_df[shop_preview],use_container_width=True,hide_index=True)
        except Exception as e:
            st.error(f"無法產生：{e}")

    if st.session_state.generated_zip:
        st.download_button("📦 下載完整 ZIP",st.session_state.generated_zip,file_name=f"{brand}採購-完整輸出.zip",mime="application/zip",type="primary")

st.divider()
st.caption("三品牌永久保存版｜AN、AG、JB 固定設定與貨號流水分開保存。")