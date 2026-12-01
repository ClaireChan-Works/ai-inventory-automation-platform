# AI 智慧盤點與食材成本分析自動化工作流

針對餐飲與門市營運場景打造的自動化盤點分析系統，整合 **n8n 工作流編排**、**Python 差異與成本分析 Worker（Docker）** 與 **OpenAI API（`gpt-4o-mini`）**，建立從檔案掃描、格式與路徑防呆、差異計算、歸檔確認、主管摘要生成到報表與摘要寄送的完整自動化閉環。

## 專案架構圖
<img width="1665" height="397" alt="image" src="https://github.com/user-attachments/assets/52e504a0-a5c2-42bf-ae1f-dd75ff7f022e" />


## 專案背景
餐飲業工作時，經常需要進行庫存盤點與成本差異分析。
盤點完成後需要另外整理進貨資料、POS 銷售資料及實際盤點結果，再透過 Excel 比對理論庫存與實際庫存差異。
這個流程除了耗時之外，也容易因為人工整理造成錯誤。
當門市品項增加，或需要定期追蹤耗損與成本時，資料整理與分析的工作量常常占用很多時間成本。
因此我嘗試利用 Python 建立盤點分析引擎，自動計算理論庫存、差異量與差異成本；再透過 n8n 串接 OpenAI 與 Email 通知，將原本需要人工整理與彙整的流程自動化。
最終目標是讓使用者只需要放入盤點資料，系統便能自動完成分析、產生主管摘要並寄送報表，提高盤點效率與資料追蹤能力。

## 系統架構與設計亮點

- **檔案掃描與格式防呆**：檢查 `/inventory/Input/` 檔案位置與命名規範，自動排除 Excel 暫存檔（`~$` 開頭），區分正式盤點 Excel 與非正式／錯放檔案。
- **確定性數值分析（Python Worker）**：由獨立容器化 Python 服務（`inventory-cost-worker`）負責盤點差異、短少／溢餘品項與差異成本計算，確保數值運算精準可重現，不依賴 LLM 算數。
- **結構化主管摘要與行動建議（LLM）**：將 Python 產出的統計結果交由 `gpt-4o-mini` 產生繁體中文主管摘要與改善建議，並透過提示詞限制僅依據報表數值輸出、避免模型自行推估。
- **歸檔確認與報表寄送**：完成來源檔與分析報表歸檔及狀態確認後，讀取報表附件並寄出通知信，確保每次分析皆留存可追溯紀錄。若 OneDrive 暫時拒絕移除來源檔，Worker 會驗證歸檔副本並以雜湊去重，避免再次分析或重複寄信。

## 使用前資料規範（Input Data Requirements）

為確保 Python 差異計算與成本分析能準確對應，套用本工作流時請確認盤點表符合以下規範：

1. **品項主檔一致性**：各期盤點表、進耗存與單位成本對照表中的「品項名稱／料號」須保持完全一致（避免同物異名、前後多餘空白或全半形混用），否則會造成品項無法對齊或差異計算失真。
2. **固定欄位與計量單位**：核心數值欄位（如期初、進貨、理論消耗、實盤數量、單價）需維持一致欄位名稱，且同一品項的計量單位（如公斤、包、瓶）須統一。
3. **路徑與檔名限制**：
   - 檔案須為 `.xlsx` 格式，直接放置於 `/inventory/Input/` 第一層目錄（不支援子資料夾掃描）。
   - 檔名僅允許中文、英文、數字、空白、`_`、`-`、`.`，並自動排除 `~$` 開頭的 Excel 暫存檔。

## Input 自動偵測與檔案分流

- **唯一入口**：專案根目錄 `Input/` 是使用者放檔案的入口；`.env` 的 `INVENTORY_HOST_DIR=.` 會讓 Docker Worker 從專案根目錄掛載各個資料作業資料夾。Worker 只會看到 `Input/`、`Report/`、`Archive/`、`Quarantine/`、`Demo/`、`Logs/`，不會掛載 `.env` 或整個原始碼目錄。重新建立 Worker 後，n8n 與 Worker 便會讀取同一個 `Input/`。
- **自動啟動**：主工作流保留手動觸發，並新增每分鐘一次的 Schedule Trigger。匯入更新後需啟用工作流，排程才會開始執行。
- **自動辨識**：`DEMO_`、`示意_`、`範例_` 開頭的 `.xlsx` 會移到 `Demo/` 並記錄為 `skipped_demo`；不符合盤點工作表／欄位契約的 Excel，以及非 Excel 檔會移到 `Quarantine/`；通過契約的盤點檔才交給 Python。
- **資料品質阻斷**：重複 SKU 等阻斷型檢核會將來源檔移到 `Quarantine/`，記錄 `dq_blocked`，不產生成本報表，也不讓排程每分鐘重複處理同一檔案。
- **測試資料**：案例檔與操作方式見 `測試資料/工作流分流測試/測試案例說明.md`。請一次只將一個案例複製到 `Input/`，測試環境維持 `APP_MODE=test`。

## 技術棧

- **Workflow Orchestration**: n8n
- **Data Analysis & Backend**: Python, Docker (`inventory-cost-worker`)
- **AI / LLM**: OpenAI API (`gpt-4o-mini`)
- **Security & Config**: Environment Variables, `.gitignore`

## 環境設定與資安說明

- **敏感資訊抽離**：本專案上傳前已完成去敏處理，移除所有真實信箱、API Key 與本機個人路徑；寄信節點與 API 驗證皆改採範例地址或環境變數注入。
- **檔案追蹤排除**：已透過 `.gitignore` 排除 `.env`、憑證與金鑰檔、SQLite 資料庫、Python 快取，以及實際產出的盤點報表與歸檔資料夾。
- **快速套用步驟**：
  1. 複製 `.env.example` 為本機 `.env`，維持 `APP_MODE=test`，並設定 `INVENTORY_HOST_DIR=.`。
  2. 第一次從舊版 Worker 升級時，先用 `docker inspect inventory-cost-worker` 確認舊容器掛載的是主機資料夾，再執行 `docker rm -f inventory-cost-worker` 移除舊容器（不要加 `-v`；主機掛載資料會保留）。之後在專案目錄執行 `docker compose -f docker-compose.inventory-worker.yml up -d --build`。
  3. 將 `n8n_InventorySystem_Main1201102.json` 與 `n8n_InventorySystem_ErrorHandler12011.json` 匯入 n8n，設定 Error Workflow、OpenAI 與寄信 Credentials、測試收件者，再啟用主工作流的每分鐘排程。
  4. 依上述欄位契約將 `.xlsx` 放入專案根目錄 `Input/`。測試案例與預期結果見 `測試資料/工作流分流測試/測試案例說明.md`。

## 測試驗證

在已安裝 `requirements-inventory-worker.txt` 套件的 Python 環境執行：

```powershell
python validate_input_routing.py
python validate_dq_test_workbooks.py
```

兩個驗證程式只會在系統暫存目錄建立隔離測試副本，不會搬動專案 `Input/` 內的使用者檔案，也不會將測試結果寫入正式日誌或測試資料夾。

## 後續擴充方向

- 擴充 Worker 掃描範圍，將 `.pdf`、`.csv` 等非正式檔案一併納入異常分流提醒。
- 結合 OCR / 視覺辨識自動轉換紙本或掃描盤點單。
