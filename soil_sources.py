"""
soil_sources.py
智慧肥分管理平台：政府土壤重金屬資料來源擷取與初步標準化

設計原則
--------
1. 不假設全台存在單一、統一格式的農地土壤重金屬 API。
2. 各縣市資料來源以環境變數設定「官方 CSV/JSON/XLSX 資源網址」。
3. 不將污染場址資料當成農地土壤採樣濃度；EMS_S_07 僅提供場址背景資訊。
4. 只有具有 WGS84 經緯度的採樣紀錄才會進行半徑搜尋。只有地號的資料會保留，
   但不會自行猜測座標或誤當成附近樣點。
5. 此模組只負責取得、整理、篩選資料；法規判定與施灌建議應交由 soil_analysis.py。

環境變數（在 Render -> Environment 設定）：
    SOIL_TAINAN_URL       臺南市土壤監測官方 CSV/JSON/XLSX 資源網址
    SOIL_TAICHUNG_URL     臺中市土壤監測官方 CSV/JSON/XLSX 資源網址
    SOIL_HSINCHU_URL      新竹市土壤監測官方 CSV/JSON/XLSX 資源網址
    MOENV_API_KEY         環境部 API Key（查詢污染場址背景資料時使用）
    MOENV_SOIL_SITE_URL   EMS_S_07 官方 API 完整網址（依官方 API 文件填入）

注意：
- URL 請使用資料集頁面實際提供的「資源下載/API 連結」，不要只填資料集介紹頁網址。
- 若官方資源網址需要查詢參數或 Token，請先確認該資源的 API 文件，再調整本檔案
  的 SOURCE_CONFIG 或 _request_source()。
"""

from __future__ import annotations

import csv
import io
import json
import logging
import math
import os
import re
from datetime import datetime
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple
from urllib.parse import urlparse

import requests

logger = logging.getLogger(__name__)

REQUEST_TIMEOUT = 25
USER_AGENT = "EnvCapstone-SoilMonitoring/1.0"

# 八種農地重金屬。保留英文代碼，方便後續與法規/分析模組對接。
HEAVY_METALS = {
    "As": ("砷", "arsenic"),
    "Cd": ("鎘", "cadmium"),
    "Cr": ("鉻", "chromium"),
    "Hg": ("汞", "mercury"),
    "Ni": ("鎳", "nickel"),
    "Pb": ("鉛", "lead"),
    "Zn": ("鋅", "zinc"),
    "Cu": ("銅", "copper"),
}

# 這些網址由部署環境設定。未設定時不發出請求，避免呼叫錯誤或非官方端點。
SOURCE_CONFIG = {
    "tainan": {
        "name": "臺南市土壤定期監測資料",
        "env": "SOIL_TAINAN_URL",
        "default_format": "auto",
        "description": "臺南市政府/政府資料開放平台公布之土壤監測資源",
    },
    "taichung": {
        "name": "臺中市農地土壤監測資料",
        "env": "SOIL_TAICHUNG_URL",
        "default_format": "auto",
        "description": "臺中市政府/政府資料開放平台公布之農地土壤檢測資源",
    },
    "hsinchu": {
        "name": "新竹市農地土壤監測資料",
        "env": "SOIL_HSINCHU_URL",
        "default_format": "auto",
        "description": "新竹市政府/政府資料開放平台公布之農地土壤監測資源",
    },
}

# 常見中文欄位別名。資料來源新增欄位時，可在此擴充。
FIELD_ALIASES = {
    "sample_date": [
        "採樣日期", "採樣時間", "檢測日期", "監測日期", "採樣日", "日期",
        "sample_date", "sampling_date", "date", "sampletime",
    ],
    "county": ["縣市", "縣市別", "縣市名稱", "縣市別名稱", "county", "city"],
    "district": ["行政區", "鄉鎮市區", "鄉鎮", "區域", "township", "district"],
    "site_name": ["測點名稱", "採樣點", "採樣地點", "場址", "地點", "site_name", "location"],
    "land_number": ["地號", "地段地號", "土地標示", "地籍", "land_number", "parcel"],
    "latitude": ["緯度", "緯度(wgs84)", "wgs84緯度", "latitude", "lat", "y_wgs84"],
    "longitude": ["經度", "經度(wgs84)", "wgs84經度", "longitude", "lon", "lng", "long", "x_wgs84"],
    "unit": ["單位", "濃度單位", "檢測單位", "unit", "units"],
    "method": ["檢測方法", "分析方法", "分析法", "方法", "method", "analysis_method"],
    "depth": ["採樣深度", "土層深度", "深度", "depth", "sampling_depth"],
    "sample_id": ["樣品編號", "採樣編號", "檢體編號", "sample_id", "sample_no"],
}

METAL_ALIASES = {
    "As": ["砷", "砷濃度", "arsenic", "as"],
    "Cd": ["鎘", "鎘濃度", "cadmium", "cd"],
    "Cr": ["鉻", "鉻濃度", "chromium", "cr"],
    "Hg": ["汞", "汞濃度", "mercury", "hg"],
    "Ni": ["鎳", "鎳濃度", "nickel", "ni"],
    "Pb": ["鉛", "鉛濃度", "lead", "pb"],
    "Zn": ["鋅", "鋅濃度", "zinc", "zn"],
    "Cu": ["銅", "銅濃度", "copper", "cu"],
}


class SoilSourceError(RuntimeError):
    """土壤資料來源讀取或解析失敗。"""


def _clean_key(value: Any) -> str:
    """將欄位名稱正規化，方便比對中英文別名。"""
    text = str(value or "").strip().lower()
    return re.sub(r"[\s_\-（）()：:／/\[\]【】]+", "", text)


def _find_value(row: Dict[str, Any], aliases: Sequence[str]) -> Any:
    lookup = {_clean_key(k): v for k, v in row.items()}
    # 先精確比對，再容許官方欄位附帶單位、統計註記或括號說明，
    # 例如「砷[統計]」、「砷mg每Kg」、「採樣日期[民國年月日]」。
    for alias in aliases:
        key = _clean_key(alias)
        if key in lookup:
            value = lookup[key]
            if value is not None and str(value).strip() not in ("", "-", "--", "—"):
                return value
    for alias in aliases:
        key = _clean_key(alias)
        for column, value in lookup.items():
            if key and column.startswith(key):
                if value is not None and str(value).strip() not in ("", "-", "--", "—"):
                    return value
    return None


def _to_float(value: Any) -> Optional[float]:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "")
    if not text or text in {"-", "--", "—", "未檢出", "未測定", "ND", "N.D."}:
        return None
    match = re.search(r"[-+]?\d*\.?\d+(?:[eE][-+]?\d+)?", text)
    if not match:
        return None
    try:
        return float(match.group(0))
    except ValueError:
        return None


def _normalize_date(value: Any) -> Optional[str]:
    """回傳 YYYY-MM-DD；支援常見西元與民國日期字串。"""
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None

    # 先處理 YYYYMMDD / 民國 YYYMMDD。
    digits = re.sub(r"\D", "", text)
    if len(digits) == 7:  # 民國年，例如 1140305
        year = int(digits[:3]) + 1911
        month, day = int(digits[3:5]), int(digits[5:7])
        try:
            return datetime(year, month, day).strftime("%Y-%m-%d")
        except ValueError:
            return None
    if len(digits) == 8:  # 西元 YYYYMMDD
        try:
            return datetime(int(digits[:4]), int(digits[4:6]), int(digits[6:8])).strftime("%Y-%m-%d")
        except ValueError:
            pass

    # 民國年含分隔符，例如 114/03/05。
    roc = re.match(r"^\s*(\d{2,3})[年/\-.](\d{1,2})[月/\-.](\d{1,2})", text)
    if roc:
        try:
            return datetime(int(roc.group(1)) + 1911, int(roc.group(2)), int(roc.group(3))).strftime("%Y-%m-%d")
        except ValueError:
            return None

    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y年%m月%d日", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(text[:19], fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return text[:10] if re.match(r"^\d{4}-\d{2}-\d{2}", text) else None


def _rows_from_json(payload: Any) -> List[Dict[str, Any]]:
    if isinstance(payload, list):
        return [x for x in payload if isinstance(x, dict)]
    if isinstance(payload, dict):
        # 常見開放資料 API 包裝格式。
        for key in ("records", "data", "result", "results", "items", "資料"):
            value = payload.get(key)
            if isinstance(value, list):
                return [x for x in value if isinstance(x, dict)]
            if isinstance(value, dict):
                nested = _rows_from_json(value)
                if nested:
                    return nested
        # 單筆物件
        if payload and all(not isinstance(v, (list, dict)) for v in payload.values()):
            return [payload]
    return []


def _decode_response(response: requests.Response, source_name: str) -> List[Dict[str, Any]]:
    content_type = (response.headers.get("Content-Type") or "").lower()
    body = response.content
    if not body:
        return []

    # 依回應標頭及副檔名判斷格式；JSON 優先。
    path = urlparse(response.url).path.lower()
    if "json" in content_type or path.endswith(".json"):
        try:
            return _rows_from_json(response.json())
        except (ValueError, json.JSONDecodeError) as exc:
            raise SoilSourceError(f"{source_name} 回傳內容不是有效 JSON：{exc}") from exc

    if "excel" in content_type or path.endswith((".xlsx", ".xls")):
        try:
            import pandas as pd
            frame = pd.read_excel(io.BytesIO(body))
            return frame.where(frame.notna(), None).to_dict(orient="records")
        except Exception as exc:
            raise SoilSourceError(
                f"{source_name} 為 Excel 格式，但讀取失敗；請確認部署環境有 pandas/openpyxl：{exc}"
            ) from exc

    # CSV：依 BOM、UTF-8、Big5 嘗試解碼。
    decoded = None
    for encoding in ("utf-8-sig", "utf-8", "cp950", "big5"):
        try:
            decoded = body.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    if decoded is None:
        raise SoilSourceError(f"{source_name} 無法辨識文字編碼。")

    try:
        sample = decoded[:4096]
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        reader = csv.DictReader(io.StringIO(decoded), dialect=dialect)
        return [dict(row) for row in reader]
    except csv.Error:
        # fallback：逗號分隔
        reader = csv.DictReader(io.StringIO(decoded))
        return [dict(row) for row in reader]


def _request_source(url: str, source_name: str, api_key: Optional[str] = None) -> List[Dict[str, Any]]:
    headers = {"User-Agent": USER_AGENT, "Accept": "application/json,text/csv,*/*"}
    if api_key:
        # 此 header 僅適用於明確要求 Bearer Token 的來源；環境部端點如規定不同，
        # 請依該資料集 API 文件調整，避免假設所有 API Key 格式相同。
        headers["Authorization"] = f"Bearer {api_key}"

    try:
        response = requests.get(url, headers=headers, timeout=REQUEST_TIMEOUT)
        response.raise_for_status()
    except requests.RequestException as exc:
        raise SoilSourceError(f"{source_name} 連線失敗：{exc}") from exc
    return _decode_response(response, source_name)


def normalize_soil_record(
    row: Dict[str, Any],
    source_key: str,
    source_name: Optional[str] = None,
) -> Dict[str, Any]:
    """將單筆不同格式的來源資料整理成平台共用欄位。"""
    result: Dict[str, Any] = {
        "source_key": source_key,
        "source_name": source_name or SOURCE_CONFIG.get(source_key, {}).get("name", source_key),
        "sample_date": _normalize_date(_find_value(row, FIELD_ALIASES["sample_date"])),
        "county": _find_value(row, FIELD_ALIASES["county"]),
        "district": _find_value(row, FIELD_ALIASES["district"]),
        "site_name": _find_value(row, FIELD_ALIASES["site_name"]),
        "land_number": _find_value(row, FIELD_ALIASES["land_number"]),
        "latitude": _to_float(_find_value(row, FIELD_ALIASES["latitude"])),
        "longitude": _to_float(_find_value(row, FIELD_ALIASES["longitude"])),
        "unit": _find_value(row, FIELD_ALIASES["unit"]),
        "method": _find_value(row, FIELD_ALIASES["method"]),
        "depth": _find_value(row, FIELD_ALIASES["depth"]),
        "sample_id": _find_value(row, FIELD_ALIASES["sample_id"]),
        "raw": row,
    }

    for code, aliases in METAL_ALIASES.items():
        result[code] = _to_float(_find_value(row, aliases))

    # 有些資料只有地號或行政區，保留資料但標記不可作座標距離比對。
    result["has_wgs84"] = (
        result["latitude"] is not None
        and result["longitude"] is not None
        and -90 <= result["latitude"] <= 90
        and -180 <= result["longitude"] <= 180
    )
    return result


def fetch_soil_source(source_key: str, url: Optional[str] = None) -> Dict[str, Any]:
    """讀取單一縣市來源，回傳標準化紀錄與來源狀態。"""
    if source_key not in SOURCE_CONFIG:
        raise ValueError(f"不支援的土壤資料來源：{source_key}")

    config = SOURCE_CONFIG[source_key]
    source_url = url or os.getenv(config["env"])
    if not source_url:
        return {
            "source_key": source_key,
            "source_name": config["name"],
            "status": "not_configured",
            "message": f"尚未設定 {config['env']}，請在 Render 環境變數填入官方資源下載/API 網址。",
            "records": [],
            "raw_count": 0,
        }

    raw_rows = _request_source(source_url, config["name"])
    records = [normalize_soil_record(row, source_key, config["name"]) for row in raw_rows]
    return {
        "source_key": source_key,
        "source_name": config["name"],
        "status": "success",
        "message": f"成功取得 {len(records)} 筆資料。",
        "records": records,
        "raw_count": len(raw_rows),
        "url": source_url,
        "retrieved_at": datetime.now().isoformat(timespec="seconds"),
    }


def load_configured_soil_sources(
    source_keys: Optional[Sequence[str]] = None,
) -> Dict[str, Any]:
    """
    載入所有已設定的縣市土壤資料來源。
    單一來源失敗不會中斷其他來源。
    """
    keys = list(source_keys or SOURCE_CONFIG.keys())
    results = {}
    all_records: List[Dict[str, Any]] = []

    for key in keys:
        try:
            result = fetch_soil_source(key)
        except Exception as exc:
            logger.exception("讀取土壤來源 %s 失敗", key)
            result = {
                "source_key": key,
                "source_name": SOURCE_CONFIG.get(key, {}).get("name", key),
                "status": "error",
                "message": str(exc),
                "records": [],
                "raw_count": 0,
            }
        results[key] = result
        all_records.extend(result.get("records", []))

    return {
        "sources": results,
        "records": all_records,
        "total_records": len(all_records),
        "retrieved_at": datetime.now().isoformat(timespec="seconds"),
    }


def haversine_km(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    """計算兩個 WGS84 座標之間的大圓距離（公里）。"""
    radius = 6371.0088
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dlat = math.radians(lat2 - lat1)
    dlon = math.radians(lon2 - lon1)
    a = math.sin(dlat / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dlon / 2) ** 2
    return 2 * radius * math.asin(math.sqrt(a))


def search_nearby_soil_records(
    records: Iterable[Dict[str, Any]],
    latitude: float,
    longitude: float,
    radius_km: float = 5.0,
) -> Dict[str, Any]:
    """
    依農地 WGS84 座標搜尋附近土壤採樣紀錄。
    無座標紀錄不會被納入距離結果，並另列 no_coordinate_records。
    """
    latitude, longitude, radius_km = float(latitude), float(longitude), float(radius_km)
    if not -90 <= latitude <= 90:
        raise ValueError("緯度必須介於 -90 至 90。")
    if not -180 <= longitude <= 180:
        raise ValueError("經度必須介於 -180 至 180。")
    if radius_km <= 0:
        raise ValueError("搜尋半徑必須大於 0 公里。")

    nearby = []
    no_coordinates = []
    for record in records:
        if not record.get("has_wgs84"):
            no_coordinates.append(record)
            continue
        distance = haversine_km(
            latitude, longitude, float(record["latitude"]), float(record["longitude"])
        )
        if distance <= radius_km:
            item = dict(record)
            item["distance_km"] = round(distance, 3)
            item["record_type"] = "nearby_reference"
            nearby.append(item)

    nearby.sort(key=lambda item: item["distance_km"])
    return {
        "records": nearby,
        "count": len(nearby),
        "no_coordinate_records": no_coordinates,
        "no_coordinate_count": len(no_coordinates),
        "radius_km": radius_km,
        "notice": (
            "附近採樣紀錄僅供區域背景參考，不能直接視為目標農地實測值。"
            "未提供 WGS84 座標的資料不納入距離搜尋。"
        ),
    }


def fetch_moenv_contaminated_sites(
    url: Optional[str] = None,
    api_key: Optional[str] = None,
) -> Dict[str, Any]:
    """
    可選：取得環境部 EMS_S_07 土壤及地下水污染場址基本資料。

    重要：此資料是「污染場址基本資料」，不是一般農地土壤重金屬採樣濃度。
    必須先依環境部該資料集當前 API 文件設定 MOENV_SOIL_SITE_URL。
    """
    endpoint = url or os.getenv("MOENV_SOIL_SITE_URL")
    key = api_key or os.getenv("MOENV_API_KEY")
    if not endpoint:
        return {
            "status": "not_configured",
            "message": "尚未設定 MOENV_SOIL_SITE_URL；請先確認 EMS_S_07 的官方 API 端點與認證格式。",
            "records": [],
            "data_role": "contaminated_site_context",
        }

    rows = _request_source(endpoint, "環境部土壤及地下水污染場址基本資料", key)
    return {
        "status": "success",
        "message": f"成功取得 {len(rows)} 筆污染場址基本資料。",
        "records": rows,
        "count": len(rows),
        "data_role": "contaminated_site_context",
        "notice": "此資料僅用於附近污染場址背景提示，不可當作農地土壤重金屬濃度。",
    }


def get_source_status() -> List[Dict[str, str]]:
    """供 Gradio 介面顯示目前已設定的資料來源。"""
    status = []
    for key, config in SOURCE_CONFIG.items():
        configured = bool(os.getenv(config["env"]))
        status.append({
            "source_key": key,
            "source_name": config["name"],
            "environment_variable": config["env"],
            "configured": "是" if configured else "否",
            "status": "已設定網址" if configured else "尚未設定",
        })
    return status


__all__ = [
    "HEAVY_METALS",
    "SOURCE_CONFIG",
    "SoilSourceError",
    "normalize_soil_record",
    "fetch_soil_source",
    "load_configured_soil_sources",
    "search_nearby_soil_records",
    "haversine_km",
    "fetch_moenv_contaminated_sites",
    "get_source_status",
]
