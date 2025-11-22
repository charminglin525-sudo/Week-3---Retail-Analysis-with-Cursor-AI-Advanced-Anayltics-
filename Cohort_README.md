# Cohort Analysis - 月度客戶群組分析

## 專案概述

本專案執行完整的月度客戶群組（Cohort）分析，用於評估客戶留存率、收入趨勢和不同群組的表現。

## 功能特點

- **月度 Cohort 構建**: 根據客戶首次購買月份建立群組
- **多維度指標計算**:
  - 活躍客戶數
  - 留存率（Retention Rate）
  - 收入（Revenue）
  - 平均客戶收入（ARPC）
- **視覺化圖表**:
  - 留存率熱力圖
  - ARPC 熱力圖
  - Cohort 大小柱狀圖
  - 收入趨勢折線圖
  - 留存率趨勢折線圖
- **業務洞察**: 自動生成分析報告和業務建議

## 數據要求

- **數據文件**: `online_retail_II.xlsx`
- **Sheet**: `Year 2010-2011`（或包含 2010-2011 數據的 sheet）
- **數據範圍**: 2011年1月至11月
- **必要欄位**:
  - 日期欄位（InvoiceDate/Date）
  - 客戶ID（CustomerID）
  - 價格（Price）
  - 數量（Quantity）

## 安裝依賴

### 方法 1: 使用 pip 安裝

```bash
pip install pandas numpy matplotlib seaborn openpyxl
```

### 方法 2: 使用 requirements.txt

```bash
pip install -r requirements.txt
```

### 方法 3: 使用快速安裝腳本（Windows）

雙擊執行 `快速安裝.bat`

## 執行方式

### 方法 1: 直接執行 Python 腳本

```bash
python cohort_analysis.py
```

### 方法 2: 使用批次檔（Windows）

雙擊執行 `執行Cohort分析.bat`

## 輸出文件

### 1. Excel 表格 (`cohort_analysis_tables.xlsx`)

包含以下工作表：
- **Customer Count Matrix**: 每個 cohort 每個月的活躍客戶數
- **Retention Rate Matrix (%)**: 每個 cohort 每個月的留存率（百分比）
- **Revenue Matrix**: 每個 cohort 每個月的總收入
- **ARPC Matrix**: 每個 cohort 每個月的平均客戶收入
- **Detailed Metrics**: 詳細的指標數據

### 2. 視覺化圖表

- **`cohort_retention_heatmap.png`**: 留存率熱力圖
- **`cohort_arpc_heatmap.png`**: ARPC 熱力圖
- **`cohort_size_bar_chart.png`**: 初始 cohort 大小柱狀圖
- **`cohort_revenue_trend.png`**: 各 cohort 收入趨勢折線圖
- **`cohort_retention_trend.png`**: 各 cohort 留存率趨勢折線圖

### 3. 分析報告

- **`cohort_insights_report.txt`**: 包含業務洞察和建議的文字報告

## 分析指標說明

### Cohort Index（群組索引）

- **定義**: 距離客戶首次購買的月數
- **Month 0**: 客戶首次購買的月份
- **Month 1**: 首次購買後的第一個月
- 以此類推...

### Retention Rate（留存率）

- **計算公式**: `留存率 = 當月活躍客戶數 / 初始客戶數（Month 0）`
- **範圍**: 0% - 100%
- **意義**: 表示有多少比例的初始客戶在後續月份仍然活躍

### ARPC (Average Revenue Per Customer)

- **計算公式**: `ARPC = 當月總收入 / 當月活躍客戶數`
- **意義**: 每個活躍客戶的平均貢獻收入

## 數據處理說明

### 退款處理

- **保留退款數據**: 數量 < 0 的訂單會被保留
- **按月聚合**: 退款金額會與正常訂單一起按月聚合
- **影響**: 退款會降低當月的總收入和 ARPC

### 客戶ID處理

- **移除空值**: 沒有 CustomerID 的記錄會被移除
- **原因**: Cohort 分析需要有效的客戶識別

### 時間篩選

- **保留期間**: 2011年1月至11月
- **原因**: 確保有足夠的後續月份來觀察留存率

## 業務洞察

分析報告會自動識別：

1. **最佳表現 Cohort**: 收入最高和留存率最高的群組
2. **留存率下降點**: 在哪個月份留存率大幅下降
3. **收入模式**: 是否存在季節性趨勢
4. **退款影響**: 退款對整體收入的影響程度
5. **業務建議**: 基於分析結果的 3-5 條可執行建議

## 常見問題

### Q: 為什麼某些 cohort 的數據不完整？

A: 這是正常的。較晚的 cohort（如 2011年10月）只有較少的後續月份數據，因為數據只到 2011年11月。

### Q: 留存率為什麼會超過 100%？

A: 理論上不應該。如果出現這種情況，可能是數據處理問題。請檢查是否有重複計算。

### Q: 如何解讀熱力圖？

A: 
- **顏色深淺**: 表示數值大小（深色 = 高值，淺色 = 低值）
- **行（Y軸）**: 不同的 cohort（首次購買月份）
- **列（X軸）**: Cohort Index（距離首次購買的月數）

### Q: 退款如何影響分析？

A: 退款會降低當月的總收入和 ARPC。如果退款率很高，建議單獨分析退款原因。

## 技術細節

- **Python 版本**: 3.7+
- **主要套件**: pandas, numpy, matplotlib, seaborn, openpyxl
- **編碼處理**: 支援 Windows 中文路徑和終端編碼問題

## 聯絡與支援

如有問題或建議，請檢查：
1. 數據文件路徑是否正確
2. 必要欄位是否存在
3. Python 環境和依賴是否正確安裝

