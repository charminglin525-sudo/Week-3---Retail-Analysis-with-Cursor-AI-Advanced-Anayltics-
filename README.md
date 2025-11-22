# Time Series Forecast - 月度收入時間序列預測

## 專案概述

本專案執行月度收入的時間序列預測分析，使用 Prophet 和 ARIMA 模型預測下個月的總收入，並提供 95% 置信區間。

## 功能特點

- **數據預處理**:
  - 處理空 CustomerID（標記為 Guest001, Guest002...）
  - 包含退款數據（負數 Quantity）
  - 按月聚合客戶收入

- **時間序列預測**:
  - Prophet 模型（Facebook 開源預測工具）
  - ARIMA 模型（自動選擇最佳參數）
  - 95% 置信區間

- **視覺化**:
  - 歷史收入趨勢圖
  - 預測結果圖（含置信區間）
  - 組合圖表（歷史 + 預測）

- **輸出文件**:
  - 客戶月度收入表
  - 月度總收入表
  - 預測結果表
  - 視覺化圖表
  - 摘要報告

## 數據要求

- **數據文件**: `online_retail_II.xlsx`
- **必要欄位**:
  - 日期欄位（InvoiceDate/Date）
  - 客戶ID（CustomerID）
  - 價格（Price）
  - 數量（Quantity）

## 安裝依賴

### 基本依賴

```bash
pip install pandas numpy matplotlib seaborn openpyxl
```

### 預測模型依賴

**Prophet** (推薦):
```bash
pip install prophet
```

**ARIMA** (statsmodels):
```bash
pip install statsmodels
```

### 完整安裝

```bash
pip install pandas numpy matplotlib seaborn openpyxl prophet statsmodels
```

或使用 requirements.txt:
```bash
pip install -r requirements.txt
```

## 執行方式

### 方法 1: 直接執行 Python 腳本

```bash
python time_series_forecast.py
```

### 方法 2: 使用批次檔（Windows）

雙擊執行 `執行時間序列預測.bat`

## 輸出文件

### 1. Excel 文件 (`time_series_forecast_results.xlsx`)

包含以下工作表：
- **Customer Monthly Revenue**: 每個客戶每個月的收入
- **Monthly Total Revenue**: 每個月的總收入
- **Forecast Results**: 預測結果（各模型的預測值和置信區間）

### 2. CSV 文件

- **`customer_monthly_revenue.csv`**: 客戶月度收入明細
- **`monthly_total_revenue.csv`**: 月度總收入時間序列
- **`forecast_results.csv`**: 預測結果摘要

### 3. 視覺化圖表

- **`forecast_combined.png`**: 組合圖表（歷史數據 + 所有模型的預測）
- **`forecast_prophet.png`**: Prophet 模型預測圖（如果可用）
- **`forecast_arima.png`**: ARIMA 模型預測圖（如果可用）

### 4. 報告文件

- **`forecast_summary_report.txt`**: 摘要報告（包含統計信息和預測結果）

## 預測模型說明

### Prophet 模型

- **特點**: Facebook 開發的時間序列預測工具
- **優勢**: 
  - 自動處理季節性
  - 對缺失值和異常值較為穩健
  - 提供不確定性區間
- **適用場景**: 具有明顯季節性模式的數據

### ARIMA 模型

- **特點**: 經典的時間序列預測模型
- **優勢**:
  - 自動選擇最佳參數 (p, d, q)
  - 基於 AIC 準則優化
  - 提供統計置信區間
- **適用場景**: 平穩或可差分平穩的時間序列

## 數據處理說明

### CustomerID 處理

- **空值處理**: 空的 CustomerID 會按訂單順序標記為 Guest001, Guest002, Guest003...
- **原因**: 確保所有訂單都有有效的客戶識別

### 退款處理

- **包含退款**: 數量 < 0 的訂單會被保留並計入收入
- **計算方式**: Revenue = Quantity × Price（退款為負值）
- **影響**: 退款會降低當月的總收入

### 月度聚合

- **客戶級別**: 每個客戶每個月的總收入
- **總體級別**: 所有客戶每個月的總收入
- **時間格式**: YYYY-MM（例如：2011-01）

## 預測結果解讀

### 預測值

- **Forecasted Revenue**: 模型預測的下個月收入
- **單位**: 與原始數據相同（通常是貨幣單位）

### 置信區間

- **95% Confidence Interval**: 有 95% 的信心認為實際收入會落在這個區間內
- **Lower 95% CI**: 置信區間下限
- **Upper 95% CI**: 置信區間上限
- **Range**: 置信區間寬度（不確定性指標）

### 多模型比較

如果同時使用 Prophet 和 ARIMA：
- 可以比較兩個模型的預測結果
- 計算平均預測值作為綜合預測
- 觀察模型間的一致性

## 常見問題

### Q: 為什麼需要安裝 Prophet 或 statsmodels？

A: 這兩個庫提供了時間序列預測功能。至少需要安裝其中一個才能進行預測。建議兩個都安裝以獲得更好的預測結果。

### Q: 預測結果不準確怎麼辦？

A: 
- 檢查歷史數據是否有異常值
- 嘗試調整模型參數
- 考慮使用更多歷史數據
- 檢查數據是否具有明顯的趨勢或季節性

### Q: 置信區間很寬表示什麼？

A: 寬的置信區間表示預測的不確定性較高，可能因為：
- 歷史數據波動較大
- 數據量不足
- 存在異常值或結構性變化

### Q: 如何解讀預測的變化百分比？

A: 
- 正值：預測收入增加
- 負值：預測收入減少
- 百分比越大，變化越明顯

### Q: 可以預測多個月嗎？

A: 目前腳本預測下一個月。如需預測多個月，可以修改 `make_future_dataframe(periods=1)` 中的 `periods` 參數。

## 技術細節

- **Python 版本**: 3.7+
- **主要套件**: pandas, numpy, matplotlib, seaborn, openpyxl
- **預測庫**: prophet, statsmodels
- **編碼處理**: 支援 Windows 中文路徑和終端編碼問題

## 聯絡與支援

如有問題或建議，請檢查：
1. 數據文件路徑是否正確
2. 必要欄位是否存在
3. Python 環境和依賴是否正確安裝
4. 預測庫（Prophet/statsmodels）是否已安裝




