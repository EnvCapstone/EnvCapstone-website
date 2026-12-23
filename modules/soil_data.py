"""
soil_data.py
土壤重金屬資料標準化、品質檢查、附近樣點與歷年紀錄整理。

輸入為 modules/soil_sources.py 回傳的 records（list[dict]）。
本模組不做法規合格判定；附近樣點僅為區域背景參考，不是目標農地實測。
"""

from __future__ import annotations

import math
import re
from collections import defaultdict
from datetime import datetime
from typing import Any, Dict, Iterable, List, Optional, Sequence

try:
    from .soil_sources import HEAVY_METALS, search_nearby_soil_records
except ImportError:
    from soil_sources import HEAVY_METALS, search_nearby_soil_records

METAL_CODES = tuple(HEAVY_METALS.keys())


def _clean_text(value: Any) -> Optional[str]:
    if value is None:
        return None
    text = str(value).strip()
    return text if text and text.lower() not in {"nan", "none", "null"} else None


def _number(value: Any) -> Optional[float]:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        result = float(value)
        return result if math.isfinite(result) else None
    text = str(value).strip().replace(",", "")
    if not text or text.upper() in {"ND", "N.D.", "未檢出", "未測定", "-", "--", "—"}:
        return None
    match = re.search(r"[-+]?\d*\.?\d+(?:[eE][-+]?\d+)?", text)
    if not match:
        return None
    try:
        result = float(match.group(0))
        return result if math.isfinite(result) else None
    except ValueError:
        return None


def normalize_date(value: Any) -> Optional[str]:
    """將常見西元/民國日期轉成 YYYY-MM-DD。"""
    text = _clean_text(value)
    if not text:
        return None
    digits = re.sub(r"\D", "", text)
    if len(digits) == 7:  # 民國年月日，例如 1140305
        try:
            return datetime(int(digits[:3]) + 1911, int(digits[3:5]), int(digits[5:7])).strftime("%Y-%m-%d")
        except ValueError:
            return None
    if len(digits) == 8:
        try:
            return datetime(int(digits[:4]), int(digits[4:6]), int(digits[6:8])).strftime("%Y-%m-%d")
        except ValueError:
            pass
    roc = re.match(r"^(\d{2,3})[年/.-](\d{1,2})[月/.-](\d{1,2})", text)
    if roc:
        try:
            return datetime(int(roc.group(1)) + 1911, int(roc.group(2)), int(roc.group(3))).strftime("%Y-%m-%d")
        except ValueError:
            return None
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y年%m月%d日"):
        try:
            return datetime.strptime(text[:10], fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return text[:10] if re.match(r"^\d{4}-\d{2}-\d{2}", text) else None


def normalize_record(record: Dict[str, Any]) -> Dict[str, Any]:
    """整理單筆紀錄的型態；保留原始欄位 raw。"""
    item = dict(record)
    for key in (
        "source_key", "source_name", "county", "district", "site_name",
        "land_number", "sample_id", "unit", "method", "depth", "record_type",
    ):
        item[key] = _clean_text(item.get(key))
    item["sample_date"] = normalize_date(item.get("sample_date"))
    for key in ("latitude", "longitude", "distance_km"):
        item[key] = _number(item.get(key))
    for code in METAL_CODES:
        item[code] = _number(item.get(code))
    lat, lon = item.get("latitude"), item.get("longitude")
    item["has_wgs84"] = (
        lat is not None and lon is not None
        and -90 <= lat <= 90 and -180 <= lon <= 180
    )
    item["data_quality_notes"] = assess_record_quality(item)
    return item


def assess_record_quality(record: Dict[str, Any]) -> List[str]:
    """回傳資料品質提醒，不代表資料必然錯誤。"""
    notes = []
    if not record.get("sample_date"):
        notes.append("缺少或無法辨識採樣日期")
    if not record.get("unit"):
        notes.append("缺少濃度單位，跨來源數值比較前須確認")
    if not record.get("method"):
        notes.append("缺少檢測方法，跨來源數值比較前須確認")
    if not record.get("depth"):
        notes.append("缺少採樣深度，歷年比較時須留意採樣層位")
    if not record.get("has_wgs84"):
        notes.append("缺少有效 WGS84 座標，無法進行座標半徑搜尋")
    if not any(record.get(code) is not None for code in METAL_CODES):
        notes.append("未辨識到八種重金屬的有效數值")
    return notes


def prepare_soil_records(records: Optional[Iterable[Dict[str, Any]]]) -> Dict[str, Any]:
    """標準化資料並回傳摘要。"""
    normalized = [normalize_record(row) for row in (records or []) if isinstance(row, dict)]
    with_coordinates = sum(1 for row in normalized if row["has_wgs84"])
    return {
        "records": normalized,
        "total_records": len(normalized),
        "records_with_coordinates": with_coordinates,
        "records_without_coordinates": len(normalized) - with_coordinates,
        "metal_value_counts": {
            code: sum(1 for row in normalized if row.get(code) is not None)
            for code in METAL_CODES
        },
        "notice": "附近樣點僅供區域背景參考，不能代替目標農地實測；不同單位、方法及深度不可未經確認直接比較。",
    }


def filter_records(
    records: Iterable[Dict[str, Any]],
    county: Optional[str] = None,
    source_keys: Optional[Sequence[str]] = None,
    start_date: Optional[str] = None,
    end_date: Optional[str] = None,
    metal_codes: Optional[Sequence[str]] = None,
) -> List[Dict[str, Any]]:
    """依縣市、來源、日期區間及重金屬欄位篩選。"""
    sources = set(source_keys or [])
    metals = [code for code in (metal_codes or []) if code in METAL_CODES]
    start = normalize_date(start_date) if start_date else None
    end = normalize_date(end_date) if end_date else None
    output = []
    for raw in records:
        row = normalize_record(raw)
        if county and row.get("county") != county:
            continue
        if sources and row.get("source_key") not in sources:
            continue
        date = row.get("sample_date")
        if start and (not date or date < start):
            continue
        if end and (not date or date > end):
            continue
        if metals and not any(row.get(code) is not None for code in metals):
            continue
        output.append(row)
    return output


def get_nearby_soil_records(
    records: Iterable[Dict[str, Any]],
    latitude: float,
    longitude: float,
    radius_km: float = 5.0,
) -> Dict[str, Any]:
    """以 WGS84 座標搜尋附近採樣紀錄；無座標資料不會被假設為附近資料。"""
    result = search_nearby_soil_records(records, latitude, longitude, radius_km)
    result["records"] = [normalize_record(row) for row in result.get("records", [])]
    result["notice"] = (
        "搜尋結果是附近採樣點的區域背景參考，不代表目標農地本身的土壤檢測結果。"
    )
    return result


def build_metal_long_records(records: Iterable[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """轉為長格式，每筆樣本的每種金屬各占一列，適合繪圖。"""
    output = []
    for raw in records:
        row = normalize_record(raw)
        for code, (zh_name, en_name) in HEAVY_METALS.items():
            value = row.get(code)
            if value is None:
                continue
            output.append({
                "sample_date": row.get("sample_date"),
                "source_key": row.get("source_key"),
                "source_name": row.get("source_name"),
                "county": row.get("county"),
                "district": row.get("district"),
                "site_name": row.get("site_name"),
                "land_number": row.get("land_number"),
                "sample_id": row.get("sample_id"),
                "latitude": row.get("latitude"),
                "longitude": row.get("longitude"),
                "distance_km": row.get("distance_km"),
                "metal_code": code,
                "metal_name": zh_name,
                "metal_name_en": en_name,
                "concentration": value,
                "unit": row.get("unit"),
                "method": row.get("method"),
                "depth": row.get("depth"),
            })
    return output


def build_history(
    records: Iterable[Dict[str, Any]],
    land_number: Optional[str] = None,
    sample_id: Optional[str] = None,
    site_name: Optional[str] = None,
) -> Dict[str, Any]:
    """依樣品編號、地號或樣點名稱整理歷年資料（優先順序如參數順序）。"""
    criteria = (
        ("sample_id", sample_id),
        ("land_number", land_number),
        ("site_name", site_name),
    )
    match_field, match_value = next(
        ((key, str(value).strip()) for key, value in criteria if value and str(value).strip()),
        (None, None),
    )
    if not match_field:
        return {"records": [], "message": "請提供樣品編號、地號或樣點名稱。"}
    matched = [
        normalize_record(row) for row in records
        if str(row.get(match_field) or "").strip() == match_value
    ]
    matched.sort(key=lambda row: row.get("sample_date") or "")
    return {
        "records": matched,
        "match_field": match_field,
        "match_value": match_value,
        "count": len(matched),
        "message": f"找到 {len(matched)} 筆紀錄。" if matched else "目前載入資料中沒有符合條件的紀錄。",
        "notice": "同一地號可能包含不同採樣點、深度或檢測方法，不能直接視為同一點位的連續趨勢。",
    }


def summarize_metals(records: Iterable[Dict[str, Any]]) -> Dict[str, Any]:
    """計算各金屬的筆數、最小值、最大值、平均值；不作法規合格判定。"""
    rows = build_metal_long_records(records)
    summary = []
    for code, (zh_name, _) in HEAVY_METALS.items():
        values = [row["concentration"] for row in rows if row["metal_code"] == code]
        summary.append({
            "metal_code": code,
            "metal_name": zh_name,
            "count": len(values),
            "min": min(values) if values else None,
            "max": max(values) if values else None,
            "mean": sum(values) / len(values) if values else None,
        })
    return {
        "summary": summary,
        "notice": "統計值僅描述目前載入的資料；不同單位、方法或採樣深度不可未經確認合併判讀。",
    }


def group_comparable_records(records: Iterable[Dict[str, Any]]) -> Dict[str, Any]:
    """依金屬、單位、分析方法及採樣深度分組，避免混合不同方法的濃度。"""
    groups = defaultdict(list)
    for row in build_metal_long_records(records):
        key = (
            row["metal_code"], row.get("unit") or "單位未提供",
            row.get("method") or "方法未提供", row.get("depth") or "深度未提供",
        )
        groups[key].append(row)
    output = []
    for (code, unit, method, depth), values in groups.items():
        output.append({
            "metal_code": code,
            "metal_name": HEAVY_METALS[code][0],
            "unit": unit,
            "method": method,
            "depth": depth,
            "records": values,
            "count": len(values),
        })
    return {
        "groups": output,
        "notice": "僅建議在相同金屬、單位、方法及採樣深度的組別內比較趨勢。",
    }


__all__ = [
    "METAL_CODES", "normalize_date", "normalize_record",
    "assess_record_quality", "prepare_soil_records", "filter_records",
    "get_nearby_soil_records", "build_metal_long_records",
    "build_history", "summarize_metals", "group_comparable_records",
]
