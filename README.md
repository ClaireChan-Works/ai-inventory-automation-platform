# ai-inventory-automation-platform
Automated inventory discrepancy analysis and management reporting system using Python, n8n, OpenAI, and Excel.
# AI 智慧盤點與食材成本分析自動化工作流

針對餐飲與門市營運場景打造的自動化盤點分析系統，整合 **n8n 工作流編排**、**Python 差異與成本分析 Worker（Docker）** 與 **OpenAI API（`gpt-4o-mini`）**，建立從檔案掃描、格式與路徑防呆、差異計算、歸檔確認、主管摘要生成到報表與摘要寄送的完整自動化閉環。

## 系統架構與設計亮點

- **檔案掃描與格式防呆**：檢查 `/inventory/Input/` 檔案位置與命名規範，自動排除 Excel 暫存檔（`~$` 開頭），區分正式盤點 Excel 與非正式／錯放檔案。
- **確定性數值分析（Python Worker）**：由獨立容器化 Python 服務（`inventory-cost-worker`）負責盤點差異、短少／溢餘品項與差異成本計算，確保數值運算精準可重現，不依賴 LLM 算數。
- **結構化主管摘要與行動建議（LLM）**：將 Python 產出的統計結果交由 `gpt-4o-mini` 產生繁體中文主管摘要與改善建議，並透過提示詞限制僅依據報表數值輸出、避免模型自行推估。
- **歸檔確認與報表寄送**：完成來源檔與分析報表歸檔及狀態確認後，讀取報表附件並寄出通知信，確保每次分析皆留存可追溯紀錄。

## 使用前資料規範（Input Data Requirements）

為確保 Python 差異計算與成本分析能準確對應，套用本工作流時請確認盤點表符合以下規範：

1. **品項主檔一致性**：各期盤點表、進耗存與單位成本對照表中的「品項名稱／料號」須保持完全一致（避免同物異名、前後多餘空白或全半形混用），否則會造成品項無法對齊或差異計算失真。
2. **固定欄位與計量單位**：核心數值欄位（如期初、進貨、理論消耗、實盤數量、單價）需維持一致欄位名稱，且同一品項的計量單位（如公斤、包、瓶）須統一。
3. **路徑與檔名限制**：
   - 檔案須為 `.xlsx` 格式，直接放置於 `/inventory/Input/` 第一層目錄（不支援子資料夾掃描）。
   - 檔名僅允許中文、英文、數字、空白、`_`、`-`、`.`，並自動排除 `~$` 開頭的 Excel 暫存檔。

## 技術棧

- **Workflow Orchestration**: n8n
- **Data Analysis & Backend**: Python, Docker (`inventory-cost-worker`)
- **AI / LLM**: OpenAI API (`gpt-4o-mini`)
- **Security & Config**: Environment Variables, `.gitignore`

## 環境設定與資安說明

- **敏感資訊抽離**：本專案上傳前已完成去敏處理，移除所有真實信箱、API Key 與本機個人路徑；寄信節點與 API 驗證皆改採範例地址或環境變數注入。
- **檔案追蹤排除**：已透過 `.gitignore` 排除 `.env`、憑證與金鑰檔、SQLite 資料庫、Python 快取，以及實際產出的盤點報表與歸檔資料夾。
- **快速套用步驟**：
  1. 啟動 Docker 環境並確認 `inventory-cost-worker` 服務正常運作。
  2. 將工作流 JSON（如 `n8n_InventorySystem_Main.json`）匯入 n8n。
  3. 在 n8n 設定 OpenAI API 與寄信（SMTP / Gmail）Credentials，並將寄信節點的收件人替換為實際測試信箱。
  4. 依上述資料規範將盤點 `.xlsx` 放入 `/inventory/Input/` 即可執行測試。

## 後續擴充方向

- 擴充 Worker 掃描範圍，將 `.pdf`、`.csv` 等非正式檔案一併納入異常分流提醒。
- 結合 OCR / 視覺辨識自動轉換紙本或掃描盤點單。
