# 智慧沼液沼渣肥分管理平台｜整合版

本專案以 `Copy_of_智慧肥分管理平台1217.ipynb` 的程式碼為基礎整理成可部署的 Python 專案，並新增政府地下水監測資料查詢模組。

## 功能分頁

1. 肥分計畫書生成（單筆／批次）
2. 環境監測分析
3. 施灌決策輔助
4. 資源化經濟與減碳效益分析
5. 政府環境資料查詢（新增）

## 本次整合方式

- `app.py`：以 1217 最新 Notebook 的程式碼為主，只增加新模組匯入及第 05 分頁。
- `modules/environmental_data.py`：獨立處理政府地下水資料讀取、欄位整理、測站距離篩選及趨勢圖。
- `requirements.txt`：保留原有主要依賴，並加入 `requests`、`pyproj`。
- `Dockerfile`：使用 Python 3.11、安裝 Noto CJK 字型，啟動 `app.py`。

## 本機執行

建議使用 Python 3.11：

```bash
pip install -r requirements.txt
python app.py
```

啟動後可依終端機顯示的網址開啟 Gradio 網頁。

## 政府資料查詢

第 05 分頁可上傳環境部地下水監測資料 CSV／Excel，並輸入農地 WGS84 緯度、經度及搜尋半徑。

也可設定環境變數：

- `MOENV_API_KEY`：環境部資料平台 API Key（如有）
- `MOENV_GROUNDWATER_DATASET_ID`：資料集 ID，預設 `wqx_p_02`

若 API 無法取得資料，可改用上傳 CSV／Excel 的方式。API 即時連線尚需在實際部署環境驗證。

## 注意事項

- 附近政府監測井資料僅供區域環境背景參考，不可直接取代個別農地依法應辦理的土壤或地下水背景檢測。
- 本次已完成 Python 語法檢查，以及新增地下水模組的合成資料測試；尚未在實際部署環境完成整站啟動與政府 API 即時連線測試。
- `requirements.txt` 固定 Gradio 5.49.1；部署時請依此安裝，避免使用不同主版本造成介面 API 差異。
