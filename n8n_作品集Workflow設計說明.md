# AI 智慧盤點與食材成本分析平台｜一鍵啟動版

## 收件資料夾

專用收件點使用既有資料夾 `C:\InventorySystem\Input`。把一份完整的盤點 Excel（`.xlsx`）放入此資料夾，再到 n8n 按「開始計算盤點結果」。每次啟動處理修改時間最早的一份正式 Excel；無檔案時流程走「略過其他檔案」結束。暫存檔 `~$*.xlsx` 不處理。成功後來源檔移至 Archive，報表移至 Report；失敗的來源檔保留在 Input，修正後可再按一次重跑。

## 主機與容器路徑

| 主機 | Python worker | n8n | 用途 |
|---|---|---|---|
| `C:\InventorySystem\Input` | `/inventory/Input` | 不直接掛載；經 worker API 取得檔案清單 | 盤點 Excel 收件點 |
| `C:\InventorySystem\Report` | `/inventory/Report` | 不直接掛載；經 worker API 下載報表 | Python 分析報表 |
| `C:\InventorySystem\Archive` | `/inventory/Archive` | 不直接掛載 | 已處理來源檔 |
| 專案 `inventory_cost_analyzer.py` | `/app/inventory_cost_analyzer.py` | 不掛載 | 唯一分析引擎 |

n8n 與 worker 透過 Docker 網路 `n8n-local_default` 通訊。n8n 不需要掛載 `C:\InventorySystem`，也不需要使用本機檔案節點；盤點清單、分析、歸檔、報表下載都透過 worker API 完成。worker Compose 已設定 `C:/InventorySystem:/inventory`，並使用 `INVENTORY_DATA_DIR=/inventory`。

## 一鍵工作流節點順序

1. **開始計算盤點結果**：手動觸發，一鍵啟動。
2. **掃描盤點資料接收點**：呼叫 `GET /inputs`，列出 Input 內非暫存 `.xlsx`。
3. **展開待處理 Excel**：選修改時間最早的一份，避免同秒產生相同報表檔名；清單為空時送到略過分支。
4. **只處理正式 Excel／略過其他檔案**：檢查副檔名及暫存檔。
5. **驗證路徑與檔名**：確認檔案路徑在 `/inventory/Input`，不執行任何盤點或成本計算。
6. **執行 Python 分析（Docker Worker）**：呼叫 `POST /run?input_file=Input/<檔名>.xlsx`。
7. **驗證報表與摘要契約**：驗證 Python 成功回應、報表名稱與摘要欄位。
8. **歸檔報表與來源檔**：呼叫 `POST /archive`，將報表搬至 Report，來源 Excel 搬至 Archive。
9. **確認歸檔結果**：確認路徑後保留摘要。
10. **OpenAI 主管摘要**：僅傳報表數值、Top 5；使用 JSON 回應格式、temperature 0.2，Prompt 禁止模型重算或虛構數據。
11. **組成主管 Email**：產生期間、短少/溢餘、差異成本、Top 5、AI 改善建議的 HTML。
12. **下載 Report 報表附件**：呼叫 `GET /download/<報表檔名>`，以 binary 欄位 `data` 傳給寄信節點。
13. **寄送盤點報表與摘要**：SMTP Email 附加 `data`。

## Python 引擎與命令

`inventory_cost_analyzer.py` 是唯一分析引擎。它接收來源 Excel 作為第一個位置參數，輸出報表至來源檔所在資料夾，名稱 `庫存差異分析報表_YYYYMMDD_HHMMSS.xlsx`；報表包含「分析摘要」、「品項差異明細」、「待修正資料」。Python 例外會以非零退出碼結束。分析期間、短少/溢餘數、淨差異成本、絕對差異成本皆由 Python 報表提供。worker 只讀取這些既有欄位，Top 5 依報表已算出的 `差異成本` 欄位排序，不重算理論庫存、差異量或差異成本。

手動在 worker 容器執行時：

```sh
docker exec -w /app inventory-cost-worker python "/app/inventory_cost_analyzer.py" "/inventory/Input/<來源檔名>.xlsx"
```

工作目錄 `/app`；成功 exit code `0`，腳本例外為 `1`。n8n 主流程不使用 Execute Command；它呼叫 worker API，避免命令在 n8n 容器而不是 Python 容器執行。

## Worker API

- `GET /health`：查看服務狀態、資料根目錄與分析腳本路徑。
- `GET /inputs`：列出 Input 中可處理的 Excel，按修改時間由早到晚排序。
- `POST /run?input_file=Input/<檔名>.xlsx`：呼叫 `inventory_cost_analyzer.run(source)`，回傳報表路徑及從報表讀取的摘要/明細。
- `POST /archive`：依 n8n 傳入的來源檔和報表名稱，將來源及報表分別移至 Archive/Report；驗證路徑並避免覆寫。
- `GET /download/<報表檔名>`：只提供 Report 資料夾內符合命名規則的 xlsx 附件。

## Docker 啟動與測試

1. 確認 `C:\InventorySystem\Input`、`Report`、`Archive` 存在；Input 是唯一收件資料夾。
2. 專案資料夾執行：

   ```powershell
   docker compose -f docker-compose.inventory-worker.yml up --build -d
   ```

3. 確認 worker：

   ```powershell
   Invoke-RestMethod http://127.0.0.1:8765/health
   ```

   預期 `status=ok`、`data_root=/inventory`、`script=/app/inventory_cost_analyzer.py`。
4. 在桌面匯入 `AI智慧盤點｜Docker檔案監控與成本分析.json`。確認 n8n 位於 `n8n-local_default` 網路，並設定 OpenAI Header Auth、SMTP Credential 及收件人。
5. 把一份符合 Python 腳本格式的測試 Excel 放入 `C:\InventorySystem\Input`，按「開始計算盤點結果」。驗收報表進入 Report、原始檔進入 Archive、Email 有摘要與 xlsx 附件。
6. 再以缺少必要工作表的測試檔按一次，確認執行失敗資訊出現在 n8n Execution。手動執行失敗不一定會觸發 Error Trigger workflow；Error Trigger 主要處理自動執行錯誤。

## 最新測試狀態

2026-11-25 已重建 worker 並確認 `/health` 載入 `/app/inventory_cost_analyzer.py`。n8n 容器透過 `n8n-local_default` 成功呼叫 `/inputs`，讀到接收資料夾清單；測試副本 `workflow_receiving_test.xlsx` 經 `/run` 成功分析，摘要為 2026-02-28 至 2026-03-31、27 個品項、短少 4、溢餘 0、差異成本淨額 -1274、絕對差異成本 1274。報表 `庫存差異分析報表_20261124_161414.xlsx` 成功移至 Report，測試來源移至 Archive；原有 `貨品表_2_完整測試版-v2.xlsx` 仍留在 Input 等待一鍵流程處理。n8n 容器也成功從 `/download` 取得 8,335 bytes 的 xlsx 報表。主流程 JSON 已完成結構與 Code 節點語法檢查；尚未在 n8n UI 匯入/執行該 workflow，OpenAI 呼叫與 Email 寄送也未做實際測試。

## 作品集展示亮點

- **自動化能力**：手動一鍵觸發、接收資料夾掃描、格式防呆、來源/報表歸檔、Email 附件寄送與錯誤記錄。
- **AI 應用能力**：AI 將 Python 結果轉成主管摘要與可驗證建議；Prompt 限定可用數字、JSON 格式與低 temperature。
- **資料工程能力**：Input → Report/Archive 生命週期、時間戳檔名、worker API 契約、分析與流程編排分離、API 路徑安全驗證。
- **面試展示順序**：說明人工盤點痛點 → 點擊一鍵啟動 → 展示報表與歸檔 → 檢視 AI 摘要/Email → 演示無輸入與壞檔情境 → 說明 Docker API、門市與通知通道擴充。

