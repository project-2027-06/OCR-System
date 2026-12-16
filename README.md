# OCR-System｜智慧物品管理系統

本專案使用 Flask、PaddleOCR、SQLite 與 Excel，提供物品拍照辨識、商品資料確認、物品紀錄查詢、編輯與刪除功能。

## 專案檔案

- `app.py`：Flask 主程式
- `templates/`：七個 HTML 操作頁面
- `requirements.txt`：Python 套件清單
- `Dockerfile`：容器部署設定
- `Procfile`：支援 Gunicorn 的啟動設定

## 本機啟動

建議使用 Python 3.12。

```bash
python -m venv .venv
# Windows：.venv\Scripts\activate
# macOS / Linux：source .venv/bin/activate
python -m pip install -r requirements.txt
python app.py
```

啟動後開啟 `http://127.0.0.1:5000`。第一次啟動會自動建立空白 `inventory.db`、`inventory.xlsx` 與 `uploads/`。

## 資料與安全注意事項

`inventory.db`、`inventory.xlsx`、`uploads/` 是執行時資料，不應提交至公開 GitHub。`.gitignore` 已排除這些檔案。請勿在 Repository 放置真實個人資料、照片、密碼或 API 金鑰。

雲端主機若支援永久磁碟，請將環境變數 `OCR_DATA_DIR` 指向永久磁碟掛載路徑；若沒有永久儲存，SQLite、Excel 與上傳圖片可能在服務重啟或重新部署後遺失。

部署時請設定高強度隨機的 `SECRET_KEY` 環境變數。

## 目前限制

- OCR 模型首次啟動需要下載模型檔，部署時間及記憶體需求需依雲端主機規格實測。
- 本程式使用記憶體暫存尚未確認的掃描結果，因此 Gunicorn 啟動設定維持單一 worker。
- 本 Repository 不包含使用者的 SQLite、Excel 或圖片資料。
