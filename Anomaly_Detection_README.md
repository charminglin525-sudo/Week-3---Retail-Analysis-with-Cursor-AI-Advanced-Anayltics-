# Week 3 Anomaly Detection (Single-File Version)

整個分析流程整合成 `run_week3_anomaly.py` 一支檔案，滿足 `prompt - anomaly.txt` 的要求（只取 2011/01~2011/11 資料，輸出 Excel、列出 summary、並繪製 6 張圖）。

## 1. 環境需求

- Python 3.9+
- 已安裝 pandas、numpy、matplotlib、seaborn
- 若缺少 `xlsxwriter`，程式會自動安裝

## 2. 快速執行

```powershell
cd "Week 3 - Retail Analysis with Cursor AI (Advanced Analytics)\Anomaly detection"
python run_week3_anomaly.py --data-path "..\..\online_retail_II.xlsx"
```

主要參數：
- `--data-path`: Excel 檔路徑（預設為專案根目錄的 `online_retail_II.xlsx`）
- `--top-customers`: 熱圖顯示的客戶數（預設 50 位）
- `--bubble-sample-size`: 泡泡圖使用的 top rows（預設 200 筆）
- `--histogram-bins`: 異常分數直方圖的 bin 數（預設 40）

## 3. 流程說明

1. 讀取 `Year 2010-2011` 分頁並篩選 2011/01–2011/11 的訂單。
2. 按 (`customer_id`, `year_week`) 彙總週資料（訂單數、營收、退貨、net revenue、return ratio）。
3. 以 Z-Score 計算 `anomaly_score` 與 `anomaly_flag`。
4. 匯出 `outputs/customer_weekly_anomaly.xlsx`（含原週資料、anomaly 表、summary）。
5. 產出六張圖並輸出為 PNG：
   - weekly net revenue trend
   - anomaly heatmap (Top N customers)
   - anomaly score histogram
   - top positive & negative anomalies
   - bubble chart
   - weekly return ratio trend
6. Console 印出 `head(customer_weekly_anomaly)`、各類 anomaly counts、以及 10 週 anomaly summary table。

## 4. 產出結果

- `outputs/customer_weekly_anomaly.xlsx`
- `outputs/*.png`（六張圖）
- Console summary（包含 anomaly 計數與 10 週表）

