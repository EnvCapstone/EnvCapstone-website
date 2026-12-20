# -*- coding: utf-8 -*-
"""政府公開地下水監測資料整合與農地附近測站分析。

第一版功能：
1. 可讀取環境部區域性地下水水質監測資料 CSV / XLSX。
2. 可嘗試呼叫環境部 Data.MOENV API（不填 API Key 時先以匿名方式嘗試）。
3. 支援 WGS84 農地座標與 TWD97 測站座標。
4. 依距離篩選附近測站，整理監測資料並繪製趨勢圖。

注意：附近監測井資料僅供環境背景參考，不可直接取代法定農地背景檢測。
"""
from __future__ import annotations

import os
import math
import io
import requests
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

MOENV_DATASET_ID = os.getenv("MOENV_GROUNDWATER_DATASET_ID", "wqx_p_02")
MOENV_API_URL = "https://data.moenv.gov.tw/api/v2/{dataset_id}"
MOENV_API_KEY = os.getenv("MOENV_API_KEY", "").strip()
REQUEST_TIMEOUT = 25

ALIASES = {
    "station_id": ["siteid", "測站代碼", "站號", "測站編號"],
    "station_name": ["sitename", "測站名稱", "測站"],
    "county": ["county", "縣市", "縣市別"],
    "township": ["township", "鄉鎮市區", "鄉鎮"],
    "sample_date": ["sampledate", "採樣日期", "監測日期", "日期"],
    "item_name": ["itemname", "測項名稱", "檢測項目", "項目"],
    "item_abbr": ["itemengabbreviation", "測項英文簡稱", "英文簡稱"],
    "value": ["itemvalue", "監測值", "檢測值", "數值"],
    "unit": ["itemunit", "測項單位", "單位"],
    "lat": ["latitude", "lat", "緯度", "wgs84lat"],
    "lon": ["longitude", "lon", "lng", "經度", "wgs84lon"],
    "twd97_lon": ["twd97lon"],
    "twd97_lat": ["twd97lat"],
    "twd97_x": ["twd97tm2x", "twd97x", "二度分帶x"],
    "twd97_y": ["twd97tm2y", "twd97y", "二度分帶y"],
}


def _clean_col(value):
    return str(value).strip().lower().replace(" ", "").replace("_", "")


def _find_column(columns, aliases):
    normalized = {_clean_col(c): c for c in columns}
    for alias in aliases:
        key = _clean_col(alias)
        if key in normalized:
            return normalized[key]
    return None


def _read_tabular_file(path):
    if not path:
        raise ValueError("請上傳環境部地下水監測資料 CSV 或 Excel。")
    ext = os.path.splitext(str(path))[1].lower()
    if ext in (".xlsx", ".xls"):
        return pd.read_excel(path)
    if ext == ".csv":
        # 政府資料可能使用 UTF-8 或 Big5 編碼
        for encoding in ("utf-8-sig", "utf-8", "cp950", "big5"):
            try:
                return pd.read_csv(path, encoding=encoding)
            except UnicodeDecodeError:
                continue
        return pd.read_csv(path)
    raise ValueError("目前支援 CSV、XLSX、XLS 格式。")


def fetch_moenv_groundwater():
    """嘗試取得環境部區域性地下水資料；API Key 從環境變數讀取。"""
    params = {"format": "json", "limit": 1000, "offset": 0}
    if MOENV_API_KEY:
        params["api_key"] = MOENV_API_KEY
    url = MOENV_API_URL.format(dataset_id=MOENV_DATASET_ID)
    response = requests.get(url, params=params, timeout=REQUEST_TIMEOUT)
    response.raise_for_status()
    payload = response.json()

    # Data.MOENV API 常見回傳格式為 records；兼容不同外層結構
    if isinstance(payload, list):
        records = payload
    elif isinstance(payload, dict):
        records = payload.get("records")
        if records is None and isinstance(payload.get("result"), dict):
            records = payload["result"].get("records")
        if records is None and isinstance(payload.get("data"), list):
            records = payload["data"]
        if records is None:
            raise ValueError("API 已回應，但找不到 records 資料欄位；請確認資料集 API 格式。")
    else:
        raise ValueError("環境部 API 回傳格式無法辨識。")

    if not records:
        raise ValueError("環境部 API 沒有回傳監測紀錄。")
    return pd.DataFrame(records)


def _normalize_dataframe(raw):
    if raw is None or raw.empty:
        raise ValueError("資料表沒有資料。")
    df = raw.copy()
    mapping = {}
    for standard, aliases in ALIASES.items():
        found = _find_column(df.columns, aliases)
        if found is not None:
            mapping[found] = standard
    df = df.rename(columns=mapping)

    required = ["station_name", "sample_date", "item_name", "value"]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(
            "資料缺少必要欄位：" + "、".join(missing) +
            "。請使用環境部「區域性地下水水質監測資料」原始 CSV/Excel。"
        )

    for col in ("station_id", "county", "township", "item_abbr", "unit",
                "lat", "lon", "twd97_lon", "twd97_lat", "twd97_x", "twd97_y"):
        if col not in df.columns:
            df[col] = None

    df["sample_date"] = pd.to_datetime(df["sample_date"], errors="coerce")
    df["value"] = pd.to_numeric(
        df["value"].astype(str).str.replace(",", "", regex=False), errors="coerce"
    )
    for col in ("lat", "lon", "twd97_lon", "twd97_lat", "twd97_x", "twd97_y"):
        df[col] = pd.to_numeric(df[col], errors="coerce")

    # 優先採用明確落在臺灣經緯度範圍的經緯度欄位
    df["latitude"] = df["lat"]
    df["longitude"] = df["lon"]
    if "twd97_lat" in df and "twd97_lon" in df:
        valid_geo = df["twd97_lat"].between(20, 27) & df["twd97_lon"].between(118, 123)
        df.loc[valid_geo, "latitude"] = df.loc[valid_geo, "twd97_lat"]
        df.loc[valid_geo, "longitude"] = df.loc[valid_geo, "twd97_lon"]

    # 若只有 TWD97 TM2 公尺座標，嘗試用 pyproj 轉換；無套件時不猜測座標
    projected = df["latitude"].isna() | df["longitude"].isna()
    has_xy = projected & df["twd97_x"].notna() & df["twd97_y"].notna()
    if has_xy.any():
        try:
            from pyproj import Transformer
            # 臺灣西部常用 EPSG:3826；東部可由座標範圍判斷改用 3828
            west = Transformer.from_crs("EPSG:3826", "EPSG:4326", always_xy=True)
            east = Transformer.from_crs("EPSG:3828", "EPSG:4326", always_xy=True)
            for idx in df.index[has_xy]:
                x, y = float(df.at[idx, "twd97_x"]), float(df.at[idx, "twd97_y"])
                transformer = east if x < 250000 else west
                lon, lat = transformer.transform(x, y)
                if 20 <= lat <= 27 and 118 <= lon <= 123:
                    df.at[idx, "latitude"] = lat
                    df.at[idx, "longitude"] = lon
        except Exception:
            pass

    df["station_name"] = df["station_name"].astype(str).str.strip()
    df["item_name"] = df["item_name"].astype(str).str.strip()
    df = df.dropna(subset=["sample_date", "value"])
    return df


def _haversine_km(lat1, lon1, lat2, lon2):
    radius = 6371.0088
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dlat = math.radians(lat2 - lat1)
    dlon = math.radians(lon2 - lon1)
    a = math.sin(dlat / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dlon / 2) ** 2
    return 2 * radius * math.asin(math.sqrt(a))


def analyze_nearby_groundwater(raw_df, farm_lat, farm_lon, radius_km=10, item_keyword=""):
    lat, lon = float(farm_lat), float(farm_lon)
    if not (20 <= lat <= 27 and 118 <= lon <= 123):
        raise ValueError("農地座標不在臺灣常見經緯度範圍，請確認是否為 WGS84 十進位經緯度。")
    radius_km = float(radius_km)
    if radius_km <= 0:
        raise ValueError("搜尋半徑必須大於 0 公里。")

    df = _normalize_dataframe(raw_df)
    df = df.dropna(subset=["latitude", "longitude"])
    if df.empty:
        raise ValueError("資料中沒有可用的測站座標。若原始資料只有 TWD97 平面座標，請安裝 pyproj。")

    station_rows = []
    for (sid, name), group in df.groupby(["station_id", "station_name"], dropna=False):
        valid = group.dropna(subset=["latitude", "longitude"])
        if valid.empty:
            continue
        slat, slon = float(valid.iloc[0]["latitude"]), float(valid.iloc[0]["longitude"])
        distance = _haversine_km(lat, lon, slat, slon)
        if distance <= radius_km:
            station_rows.append({
                "測站代碼": "" if pd.isna(sid) else str(sid),
                "測站名稱": str(name),
                "縣市": str(valid.iloc[0]["county"] or "") if pd.notna(valid.iloc[0]["county"]) else "",
                "鄉鎮": str(valid.iloc[0]["township"] or "") if pd.notna(valid.iloc[0]["township"]) else "",
                "距農地(km)": round(distance, 2),
                "_station_id": sid,
                "_station_name": name,
            })
    if not station_rows:
        raise ValueError(f"搜尋半徑 {radius_km:g} 公里內沒有找到具座標的測站。可嘗試擴大搜尋半徑或匯入其他資料。")

    stations = pd.DataFrame(station_rows).sort_values("距農地(km)")
    nearby_keys = set((r["_station_id"], r["_station_name"]) for r in station_rows)
    nearby = df[df.apply(lambda r: (r["station_id"], r["station_name"]) in nearby_keys, axis=1)].copy()
    if item_keyword.strip():
        key = item_keyword.strip().lower()
        nearby = nearby[
            nearby["item_name"].str.lower().str.contains(key, na=False) |
            nearby["item_abbr"].astype(str).str.lower().str.contains(key, na=False)
        ]
    if nearby.empty:
        raise ValueError("附近測站有資料，但沒有符合測項關鍵字的紀錄。請清空測項篩選或更換關鍵字。")

    distance_lookup = {
        (r["_station_id"], r["_station_name"]): r["距農地(km)"]
        for r in station_rows
    }
    nearby["距農地(km)"] = nearby.apply(
        lambda r: distance_lookup.get((r["station_id"], r["station_name"])), axis=1
    )
    table_cols = ["station_name", "county", "township", "距農地(km)",
                  "sample_date", "item_name", "item_abbr", "value", "unit"]
    display_df = nearby[table_cols].copy()
    display_df.columns = ["測站名稱", "縣市", "鄉鎮", "距農地(km)",
                           "採樣日期", "測項", "英文簡稱", "監測值", "單位"]
    display_df["採樣日期"] = display_df["採樣日期"].dt.strftime("%Y-%m-%d")
    display_df = display_df.sort_values(["測站名稱", "測項", "採樣日期"], ascending=[True, True, False])
    return stations.drop(columns=["_station_id", "_station_name"]), display_df, nearby


def make_groundwater_chart(nearby_df):
    if nearby_df is None or nearby_df.empty:
        return None
    fig, ax = plt.subplots(figsize=(10, 4.5))
    plot_df = nearby_df.copy()
    plot_df = plot_df.sort_values("sample_date")
    groups = plot_df.groupby(["station_name", "item_name"], dropna=False)
    for (station, item), group in groups:
        if len(group) < 1:
            continue
        label = f"{station}｜{item}"
        ax.plot(group["sample_date"], group["value"], marker="o", linewidth=1.5, label=label)
    ax.set_title("附近地下水監測趨勢（依測站及測項分組）")
    ax.set_xlabel("採樣日期")
    ax.set_ylabel("監測值")
    ax.grid(True, alpha=0.25)
    ax.legend(loc="best", fontsize=8)
    fig.autofmt_xdate()
    fig.tight_layout()
    return fig


def run_groundwater_query(uploaded_file, farm_lat, farm_lon, radius_km, item_keyword):
    """Gradio callback：優先讀取上傳檔案，否則嘗試呼叫環境部 API。"""
    try:
        if uploaded_file:
            raw = _read_tabular_file(uploaded_file)
            source_msg = f"資料來源：使用者上傳檔案（{os.path.basename(uploaded_file)}）"
        else:
            raw = fetch_moenv_groundwater()
            source_msg = f"資料來源：環境部區域性地下水水質監測資料（{MOENV_DATASET_ID}）"
        stations, records, nearby = analyze_nearby_groundwater(
            raw, farm_lat, farm_lon, radius_km, item_keyword or ""
        )
        chart = make_groundwater_chart(nearby)
        latest = records["採樣日期"].max() if not records.empty else "無"
        status = (
            f"查詢完成。{source_msg}\n"
            f"附近測站：{len(stations)} 個；符合測項紀錄：{len(records)} 筆。\n"
            f"資料最新採樣日期：{latest}。\n"
            "注意：附近測站資料僅供環境背景參考，不能直接取代農地法定背景檢測。"
        )
        return status, stations, records, chart
    except requests.HTTPError as exc:
        code = getattr(exc.response, "status_code", "未知")
        return (
            f"政府 API 查詢失敗（HTTP {code}）。可先下載環境部「區域性地下水水質監測資料」CSV 後上傳；"
            "若 API 要求金鑰，可日後設定 MOENV_API_KEY，不必修改程式碼。",
            pd.DataFrame(), pd.DataFrame(), None
        )
    except Exception as exc:
        return (
            f"查詢未完成：{exc}\n"
            "若尚未設定 API Key，請先下載環境部公開資料 CSV/XLSX 並上傳測試。",
            pd.DataFrame(), pd.DataFrame(), None
        )
