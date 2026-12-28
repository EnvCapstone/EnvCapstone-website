# 部署備忘：智慧沼液沼渣肥分管理平台

## 本次修正
- 在 `requirements.txt` 加入 `requests`，修正政府地下水 API 查詢時 `No module named 'requests'` 的錯誤。
- 加入 `pyproj`，供地下水資料若只有 TWD97 平面座標（TWD97 TM2 X/Y）時轉換為 WGS84。
- API 查詢前檢查 `MOENV_API_KEY`；未設定時顯示明確提示。
- 將 API 的 401/403、429 錯誤轉成可讀訊息，避免顯示含金鑰的請求網址。
- 調整頁面說明，改為提醒在實際網站主機設定環境變數。

## 部署人員必做事項（Render / Docker）
1. 將此資料夾內容推送到 GitHub Repository。
2. 在 Render 建立 **Web Service**，連接該 GitHub Repository。
3. Runtime 選 Docker（此專案根目錄已有 `Dockerfile`），部署完成後確認服務正常啟動。
4. 在 Render 的 **Environment** 設定：
   - `MOENV_API_KEY` = 環境部環境資料開放平台會員取得的 API Key
   - `MOENV_GROUNDWATER_DATASET_ID` = `wqx_p_02`（選填；程式預設即為此值）
5. 儲存環境變數並重新部署。不要將 API Key 寫進 `app.py`、GitHub、README 或公開 issue。

## 重要說明
- GitHub 是程式碼版本庫；**只上傳 GitHub 不會讓這個 Python/Gradio 網站自動運作**。必須部署到 Render、Railway、Cloud Run 等可執行 Python/Docker 的主機。GitHub Pages 是靜態網站服務，不能直接執行本專案的 Gradio/Python 後端。
- 如果網站已由其他人架設，請對方確認使用這份最新程式碼重新 build/redeploy，且環境變數設在「實際執行後端的主機」，不是只設在 GitHub Repository。
- 環境部 API Key 必須由環境部平台會員取得。官方 API 使用說明：https://data.moenv.gov.tw/paradigm
- 環境部對非會員單一 API 有每日 300 次限制；會員 API 為每日 5,000 次。請避免每次頁面載入都呼叫 API；目前程式是在使用者按查詢後才呼叫。
- 若 API Key 未完成設定或 API 暫時不可用，可先從 WQX_P_02 資料集下載官方 CSV/Excel，使用頁面左側上傳功能。這條路徑不需要 API Key。
- 程式只會在 API 模式讀取環境變數；上傳 CSV/Excel 模式不需要 API Key。

## 驗證建議
部署後先用一組已知位於台灣的 WGS84 座標測試，例如台南市區附近座標，半徑先設 30–50 公里、測項關鍵字留空。若仍無測站，請確認 API 是否回傳資料、資料集代碼是否正確，以及 WQX_P_02 當期 API 是否有可用紀錄；附近測站結果也取決於資料本身的座標欄位是否完整。
