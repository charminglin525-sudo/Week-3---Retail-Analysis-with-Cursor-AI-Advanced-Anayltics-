#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Cohort Analysis - 月度客戶群組分析
分析客戶留存率、收入趨勢和 cohort 表現
"""

import sys
import os
import io

# 設置編碼環境變量（處理 Windows 終端編碼問題）
if sys.platform == 'win32':
    os.environ['PYTHONIOENCODING'] = 'utf-8'
    try:
        if hasattr(sys.stdout, 'buffer'):
            if sys.stdout.encoding != 'utf-8':
                sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace', line_buffering=True)
        if hasattr(sys.stderr, 'buffer'):
            if sys.stderr.encoding != 'utf-8':
                sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace', line_buffering=True)
    except (AttributeError, ValueError):
        pass

_original_print = print

def safe_print(*args, **kwargs):
    """安全地打印，處理編碼錯誤"""
    try:
        _original_print(*args, **kwargs)
    except UnicodeEncodeError:
        safe_args = []
        for arg in args:
            if isinstance(arg, str):
                try:
                    arg.encode('ascii')
                    safe_args.append(arg)
                except UnicodeEncodeError:
                    safe_args.append(arg.encode('ascii', 'replace').decode('ascii'))
            else:
                safe_args.append(arg)
        _original_print(*safe_args, **kwargs)

if sys.platform == 'win32':
    def print(*args, **kwargs):
        try:
            _original_print(*args, **kwargs)
        except UnicodeEncodeError:
            safe_print(*args, **kwargs)

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
from datetime import datetime
import warnings
warnings.filterwarnings('ignore')

# 設置中文字體
plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei', 'Arial Unicode MS']
plt.rcParams['axes.unicode_minus'] = False

print("=" * 80)
print("Cohort Analysis - Monthly Customer Cohort Analysis")
print("=" * 80)
print()

# ===========================
# PART 1 — DATA PREPROCESSING
# ===========================
print("PART 1: Data Preprocessing")
print("-" * 80)

# 1. Load the dataset
print("1. Reading data file...")
possible_paths = [
    os.path.join('..', 'online_retail_II.xlsx'),
    'online_retail_II.xlsx',
    os.path.join('..', '..', 'online_retail_II.xlsx'),
]

try:
    script_dir = os.path.dirname(os.path.abspath(__file__))
    parent_dir = os.path.dirname(script_dir)
    possible_paths.append(os.path.join(parent_dir, 'online_retail_II.xlsx'))
    possible_paths.append(os.path.join(parent_dir, '..', 'online_retail_II.xlsx'))
except:
    pass

data_path = None
for path in possible_paths:
    if os.path.exists(path):
        data_path = path
        print(f"   Found data file: {data_path}")
        break

if data_path is None:
    raise FileNotFoundError("Cannot find online_retail_II.xlsx file")

# 讀取 'Year 2010-2011' tab
print("\n2. Reading 'Year 2010-2011' sheet...")
try:
    excel_file = pd.ExcelFile(data_path)
    sheet_names = excel_file.sheet_names
    print(f"   Available sheets: {sheet_names}")
    
    # 尋找包含 '2010' 或 '2011' 的 sheet
    target_sheet = None
    for sheet in sheet_names:
        if '2011' in sheet:
            target_sheet = sheet
            break
    
    if target_sheet:
        df = pd.read_excel(data_path, sheet_name=target_sheet)
        print(f"   Using sheet: {target_sheet}")
    else:
        # 如果找不到，使用第一個 sheet
        df = pd.read_excel(data_path, sheet_name=0)
        print(f"   Using first sheet: {sheet_names[0]}")
    
    print(f"   Total rows: {len(df)}")
except Exception as e:
    print(f"   Error reading specific sheet: {e}")
    print("   Trying to read first sheet...")
    df = pd.read_excel(data_path, sheet_name=0)
    print(f"   Total rows: {len(df)}")

# Standardize column names
df.columns = df.columns.str.strip()

# Find columns
def find_column(df, keywords):
    keywords_lower = [k.lower() for k in keywords]
    for col in df.columns:
        col_lower = col.lower()
        for keyword in keywords_lower:
            if keyword in col_lower:
                return col
    return None

quantity_col = find_column(df, ['Quantity', 'quantity', '數量'])
customerid_col = find_column(df, ['Customer ID', 'CustomerID', 'Customer', 'customer'])
price_col = find_column(df, ['Price', 'price', '價格', '單價'])
date_col = find_column(df, ['InvoiceDate', 'Invoice Date', 'Date', 'date', '日期', '交易日期', 'OrderDate'])
invoice_col = find_column(df, ['InvoiceNo', 'Invoice No', 'Invoice', 'InvoiceNumber', '發票號碼', '發票'])

print(f"\n   Identified columns:")
print(f"   - Quantity: {quantity_col}")
print(f"   - CustomerID: {customerid_col}")
print(f"   - Price: {price_col}")
print(f"   - Date: {date_col}")
print(f"   - Invoice: {invoice_col}")

# Check required columns
if not date_col:
    raise ValueError("Cannot find Date column")
if not customerid_col:
    raise ValueError("Cannot find CustomerID column")
if not price_col:
    raise ValueError("Cannot find Price column")
if not quantity_col:
    raise ValueError("Cannot find Quantity column")

# 2. Convert order_date to datetime
print("\n3. Converting date format...")
df[date_col] = pd.to_datetime(df[date_col], errors='coerce')
df = df.dropna(subset=[date_col])
print(f"   Rows after date conversion: {len(df)}")

# 3. Remove rows with missing customer_id (但保留空值，稍後處理)
print("\n4. Processing CustomerID...")
# 先標記空值
df[customerid_col] = df[customerid_col].astype(str)
empty_mask = (df[customerid_col].str.strip() == '') | (df[customerid_col] == 'nan')
empty_count = empty_mask.sum()

# 對於 cohort 分析，我們需要有效的 CustomerID，所以移除空值
df = df[~empty_mask].copy()
print(f"   Removed {empty_count} rows with missing CustomerID")
print(f"   Rows after CustomerID processing: {len(df)}")

# 4. Ensure revenue is numeric
print("\n5. Calculating revenue...")
df['Revenue'] = df[quantity_col] * df[price_col]
# 確保 Revenue 是數值型
df['Revenue'] = pd.to_numeric(df['Revenue'], errors='coerce')
df = df.dropna(subset=['Revenue'])
print(f"   Rows after revenue calculation: {len(df)}")

# 5. Filter 2011/01-2011/11 data
print("\n6. Filtering 2011/01-2011/11 data...")
df['Year'] = df[date_col].dt.year
df['Month'] = df[date_col].dt.month
df = df[(df['Year'] == 2011) & (df['Month'] <= 11)].copy()
print(f"   Rows after filtering: {len(df)}")
print(f"   Date range: {df[date_col].min().date()} to {df[date_col].max().date()}")

# 6. Handle refunds (quantity < 0) - 保留但按月聚合
print("\n7. Processing refunds (quantity < 0)...")
refund_count = (df[quantity_col] < 0).sum()
normal_count = (df[quantity_col] >= 0).sum()
print(f"   Normal orders: {normal_count}")
print(f"   Refund orders: {refund_count}")
print(f"   Note: Refunds are kept and aggregated by month for cohort analysis")

# 創建月度聚合數據（按客戶和月份聚合）
print("\n8. Aggregating data by customer and month...")
df['OrderMonth'] = df[date_col].dt.to_period('M')
df['OrderMonth'] = df['OrderMonth'].astype(str)

# 保存聚合前的統計信息
df_rows_before_agg = len(df)
df_customers_before_agg = df[customerid_col].nunique()

# 按客戶、月份聚合（包含退款）
cohort_data = df.groupby([customerid_col, 'OrderMonth']).agg({
    'Revenue': 'sum',  # 收入（包含退款，退款為負值）
    invoice_col: 'nunique' if invoice_col else 'count'  # 訂單數
}).reset_index()
cohort_data.columns = ['CustomerID', 'OrderMonth', 'Revenue', 'OrderCount']

print(f"   Before aggregation: {df_rows_before_agg} rows, {df_customers_before_agg} unique customers")
print(f"   Aggregated records: {len(cohort_data)}")
if len(cohort_data) == 0:
    raise ValueError(
        f"No data after aggregation! This suggests:\n"
        f"  1. All data was filtered out during preprocessing\n"
        f"  2. Data file may not contain 2011/01-2011/11 data\n"
        f"  3. All CustomerIDs were removed\n"
        f"  - Original rows: {df_rows_before_agg}\n"
        f"  - Original customers: {df_customers_before_agg}\n"
        f"  - Check if date filtering removed all records"
    )
print(f"   Unique customers: {cohort_data['CustomerID'].nunique()}")
print(f"   Month range: {cohort_data['OrderMonth'].min()} to {cohort_data['OrderMonth'].max()}")

# ===========================
# PART 2 — BUILD MONTHLY COHORTS
# ===========================
print("\n" + "=" * 80)
print("PART 2: Build Monthly Cohorts")
print("-" * 80)

# Define cohort_month = customer's first order month
print("\n1. Identifying cohort month (first order month) for each customer...")
first_order = df.groupby(customerid_col)[date_col].min().reset_index()
first_order.columns = ['CustomerID', 'FirstOrderDate']
first_order['CohortMonth'] = first_order['FirstOrderDate'].dt.to_period('M').astype(str)

# Merge cohort month to cohort_data
print(f"   Before merge: {len(cohort_data)} records")
cohort_data = cohort_data.merge(first_order[['CustomerID', 'CohortMonth']], on='CustomerID', how='left')
print(f"   After merge: {len(cohort_data)} records")

# 檢查是否有合併失敗的記錄
missing_cohort = cohort_data['CohortMonth'].isna().sum()
if missing_cohort > 0:
    print(f"   Warning: {missing_cohort} records have missing CohortMonth after merge")
    # 移除沒有 CohortMonth 的記錄
    cohort_data = cohort_data.dropna(subset=['CohortMonth']).copy()
    print(f"   After removing missing CohortMonth: {len(cohort_data)} records")

if len(cohort_data) == 0:
    raise ValueError(
        "No cohort data found after merge. Possible issues:\n"
        "  - No matching customers between aggregated data and first order data\n"
        "  - All CohortMonth values are missing\n"
        f"  - Original data rows: {df_rows_before_agg}\n"
        f"  - Original unique customers: {df_customers_before_agg}\n"
        f"  - Aggregated records: {len(cohort_data) if 'cohort_data' in locals() else 'N/A'}\n"
        f"  - First order records: {len(first_order)}"
    )

print(f"   Cohorts identified: {cohort_data['CohortMonth'].nunique()}")
print(f"   Cohort months: {sorted(cohort_data['CohortMonth'].unique())}")

# Calculate cohort index = number of months since the cohort_month
print("\n2. Calculating cohort index (months since cohort start)...")
cohort_data['OrderMonthDate'] = pd.to_datetime(cohort_data['OrderMonth'], errors='coerce')
cohort_data['CohortMonthDate'] = pd.to_datetime(cohort_data['CohortMonth'], errors='coerce')

# 檢查日期轉換是否成功
invalid_order_dates = cohort_data['OrderMonthDate'].isna().sum()
invalid_cohort_dates = cohort_data['CohortMonthDate'].isna().sum()
if invalid_order_dates > 0 or invalid_cohort_dates > 0:
    print(f"   Warning: {invalid_order_dates} invalid OrderMonth dates, {invalid_cohort_dates} invalid CohortMonth dates")
    # 移除無效日期的記錄
    cohort_data = cohort_data.dropna(subset=['OrderMonthDate', 'CohortMonthDate']).copy()
    print(f"   After removing invalid dates: {len(cohort_data)} records")

if len(cohort_data) == 0:
    raise ValueError(
        "No cohort data found after date conversion. Possible issues:\n"
        "  - OrderMonth or CohortMonth format is incorrect\n"
        "  - Date conversion failed for all records"
    )

cohort_data['CohortIndex'] = (
    (cohort_data['OrderMonthDate'].dt.year - cohort_data['CohortMonthDate'].dt.year) * 12 +
    (cohort_data['OrderMonthDate'].dt.month - cohort_data['CohortMonthDate'].dt.month)
)

# 檢查 CohortIndex 是否有效
invalid_index = cohort_data['CohortIndex'].isna().sum()
if invalid_index > 0:
    print(f"   Warning: {invalid_index} records have invalid CohortIndex")
    cohort_data = cohort_data.dropna(subset=['CohortIndex']).copy()
    print(f"   After removing invalid CohortIndex: {len(cohort_data)} records")

if len(cohort_data) > 0:
    print(f"   Cohort index range: {cohort_data['CohortIndex'].min()} to {cohort_data['CohortIndex'].max()}")
    print(f"   Final cohort data records: {len(cohort_data)}")
else:
    raise ValueError(
        "No cohort data found after processing. Please check:\n"
        "  1. Data file contains valid dates in 2011/01-2011/11 range\n"
        "  2. CustomerID column is valid and not empty\n"
        "  3. Date format is correct (should be parseable by pandas)\n"
        f"  4. Original data rows: {df_rows_before_agg}\n"
        f"  5. Original unique customers: {df_customers_before_agg}\n"
        f"  6. After aggregation: {len(cohort_data) if 'cohort_data' in locals() else 'N/A'} records"
    )

# ===========================
# PART 3 — COMPUTE METRICS FOR EACH COHORT
# ===========================
print("\n" + "=" * 80)
print("PART 3: Compute Metrics for Each Cohort")
print("-" * 80)

# 1. Number of active customers per month per cohort
print("\n1. Calculating active customers per month per cohort...")
active_customers = cohort_data.groupby(['CohortMonth', 'CohortIndex'])['CustomerID'].nunique().reset_index()
active_customers.columns = ['CohortMonth', 'CohortIndex', 'ActiveCustomers']

# 2. Revenue per cohort per month
print("2. Calculating revenue per cohort per month...")
cohort_revenue = cohort_data.groupby(['CohortMonth', 'CohortIndex'])['Revenue'].sum().reset_index()
cohort_revenue.columns = ['CohortMonth', 'CohortIndex', 'TotalRevenue']

# 3. Average revenue per customer (ARPC)
print("3. Calculating average revenue per customer (ARPC)...")
cohort_metrics = active_customers.merge(cohort_revenue, on=['CohortMonth', 'CohortIndex'], how='outer')
cohort_metrics['ARPC'] = cohort_metrics['TotalRevenue'] / cohort_metrics['ActiveCustomers'].replace(0, np.nan)
cohort_metrics['ARPC'] = cohort_metrics['ARPC'].fillna(0)

# 4. Retention rate = active_customers_month_n / active_customers_month_0
print("4. Calculating retention rate...")
# 獲取每個 cohort 的初始客戶數（CohortIndex = 0）
initial_customers = cohort_metrics[cohort_metrics['CohortIndex'] == 0][['CohortMonth', 'ActiveCustomers']]
initial_customers.columns = ['CohortMonth', 'InitialCustomers']

cohort_metrics = cohort_metrics.merge(initial_customers, on='CohortMonth', how='left')
cohort_metrics['RetentionRate'] = cohort_metrics['ActiveCustomers'] / cohort_metrics['InitialCustomers'].replace(0, np.nan)
cohort_metrics['RetentionRate'] = cohort_metrics['RetentionRate'].fillna(0)

print(f"\n   Metrics calculated for {len(cohort_metrics)} cohort-month combinations")

# ===========================
# PART 4 — PRODUCE TABLES
# ===========================
print("\n" + "=" * 80)
print("PART 4: Produce Cohort Tables")
print("-" * 80)

# 1. Cohort customer count matrix
print("\n1. Creating cohort customer count matrix...")
customer_matrix = cohort_metrics.pivot_table(
    index='CohortMonth',
    columns='CohortIndex',
    values='ActiveCustomers',
    fill_value=0
)
customer_matrix = customer_matrix.sort_index()

# 2. Cohort retention matrix
print("2. Creating cohort retention matrix...")
retention_matrix = cohort_metrics.pivot_table(
    index='CohortMonth',
    columns='CohortIndex',
    values='RetentionRate',
    fill_value=0
)
retention_matrix = retention_matrix.sort_index()
# 轉換為百分比
retention_matrix_pct = retention_matrix * 100

# 3. Cohort revenue matrix
print("3. Creating cohort revenue matrix...")
revenue_matrix = cohort_metrics.pivot_table(
    index='CohortMonth',
    columns='CohortIndex',
    values='TotalRevenue',
    fill_value=0
)
revenue_matrix = revenue_matrix.sort_index()

# 4. Cohort ARPC matrix
print("4. Creating cohort ARPC matrix...")
arpc_matrix = cohort_metrics.pivot_table(
    index='CohortMonth',
    columns='CohortIndex',
    values='ARPC',
    fill_value=0
)
arpc_matrix = arpc_matrix.sort_index()

# 保存表格到 Excel
print("\n5. Saving tables to Excel...")
output_dir = '.'
os.makedirs(output_dir, exist_ok=True)

excel_path = os.path.join(output_dir, 'cohort_analysis_tables.xlsx')
with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
    customer_matrix.to_excel(writer, sheet_name='Customer Count Matrix')
    retention_matrix_pct.to_excel(writer, sheet_name='Retention Rate Matrix (%)')
    revenue_matrix.to_excel(writer, sheet_name='Revenue Matrix')
    arpc_matrix.to_excel(writer, sheet_name='ARPC Matrix')
    cohort_metrics.to_excel(writer, sheet_name='Detailed Metrics', index=False)

print(f"   Saved: {excel_path}")

# 顯示摘要統計
print("\n6. Cohort Summary Statistics:")
if len(customer_matrix) == 0 or len(customer_matrix.columns) == 0:
    raise ValueError("Cohort matrices are empty. No data available for analysis.")
print(f"   Total cohorts: {len(customer_matrix)}")
if len(customer_matrix.columns) > 0:
    print(f"   Max cohort index: {customer_matrix.columns.max()}")
    print(f"\n   Customer Count Matrix (first 5 rows, first 5 columns):")
    print(customer_matrix.iloc[:min(5, len(customer_matrix)), :min(5, len(customer_matrix.columns))])
    print(f"\n   Retention Rate Matrix (first 5 rows, first 5 columns, %):")
    print(retention_matrix_pct.iloc[:min(5, len(retention_matrix_pct)), :min(5, len(retention_matrix_pct.columns))].round(2))
else:
    raise ValueError("Cohort matrices have no columns. Check data processing.")

# ===========================
# PART 5 — VISUALIZATIONS
# ===========================
print("\n" + "=" * 80)
print("PART 5: Create Visualizations")
print("-" * 80)

# 1. Heatmap of retention rate
print("\n1. Creating retention rate heatmap...")
if len(retention_matrix_pct) > 0 and len(retention_matrix_pct.columns) > 0:
    plt.figure(figsize=(14, 8))
    sns.heatmap(
        retention_matrix_pct,
        annot=True,
        fmt='.1f',
        cmap='YlGnBu',
        cbar_kws={'label': 'Retention Rate (%)'},
        linewidths=0.5
    )
    plt.title('Cohort Retention Rate Heatmap (%)', fontsize=16, fontweight='bold', pad=20)
    plt.xlabel('Cohort Index (Months Since First Purchase)', fontsize=12)
    plt.ylabel('Cohort Month', fontsize=12)
    plt.tight_layout()
    retention_heatmap_path = os.path.join(output_dir, 'cohort_retention_heatmap.png')
    plt.savefig(retention_heatmap_path, dpi=300, bbox_inches='tight')
    plt.close()
    print(f"   Saved: {retention_heatmap_path}")
else:
    print("   Warning: No retention data available, skipping heatmap")
    retention_heatmap_path = None

# 2. Heatmap of average revenue per customer
print("2. Creating ARPC heatmap...")
if len(arpc_matrix) > 0 and len(arpc_matrix.columns) > 0:
    plt.figure(figsize=(14, 8))
    sns.heatmap(
        arpc_matrix,
        annot=True,
        fmt='.0f',
        cmap='RdYlGn',
        cbar_kws={'label': 'Average Revenue Per Customer'},
        linewidths=0.5
    )
    plt.title('Cohort Average Revenue Per Customer (ARPC) Heatmap', fontsize=16, fontweight='bold', pad=20)
    plt.xlabel('Cohort Index (Months Since First Purchase)', fontsize=12)
    plt.ylabel('Cohort Month', fontsize=12)
    plt.tight_layout()
    arpc_heatmap_path = os.path.join(output_dir, 'cohort_arpc_heatmap.png')
    plt.savefig(arpc_heatmap_path, dpi=300, bbox_inches='tight')
    plt.close()
    print(f"   Saved: {arpc_heatmap_path}")
else:
    print("   Warning: No ARPC data available, skipping heatmap")
    arpc_heatmap_path = None

# 3. Cohort size bar chart (initial monthly cohort sizes)
print("3. Creating cohort size bar chart...")
cohort_size_path = None
if len(customer_matrix.columns) > 0:
    initial_sizes = customer_matrix.iloc[:, 0]  # 第一列是 CohortIndex = 0
    if len(initial_sizes) > 0:
        plt.figure(figsize=(12, 6))
        bars = plt.bar(range(len(initial_sizes)), initial_sizes.values, color='steelblue', alpha=0.7)
        plt.xticks(range(len(initial_sizes)), initial_sizes.index, rotation=45, ha='right')
        plt.title('Initial Cohort Sizes (Month 0)', fontsize=16, fontweight='bold', pad=20)
        plt.xlabel('Cohort Month', fontsize=12)
        plt.ylabel('Number of Customers', fontsize=12)
        plt.grid(axis='y', alpha=0.3)
        # 添加數值標籤
        for i, (idx, val) in enumerate(initial_sizes.items()):
            plt.text(i, val, f'{int(val)}', ha='center', va='bottom', fontsize=9)
        plt.tight_layout()
        cohort_size_path = os.path.join(output_dir, 'cohort_size_bar_chart.png')
        plt.savefig(cohort_size_path, dpi=300, bbox_inches='tight')
        plt.close()
        print(f"   Saved: {cohort_size_path}")
    else:
        print("   Warning: No initial cohort sizes found, skipping chart")
else:
    print("   Warning: No cohort data available, skipping chart")

# 4. Revenue trend per cohort (line chart)
print("4. Creating revenue trend per cohort (line chart)...")
if len(revenue_matrix) > 0 and len(revenue_matrix.columns) > 0:
    plt.figure(figsize=(14, 8))
    plot_count = 0
    for cohort in revenue_matrix.index:
        revenue_trend = revenue_matrix.loc[cohort]
        # 只繪製有數據的點
        valid_data = revenue_trend[revenue_trend > 0]
        if len(valid_data) > 0:
            plt.plot(valid_data.index, valid_data.values, marker='o', label=cohort, linewidth=2, markersize=6)
            plot_count += 1
    
    if plot_count > 0:
        plt.title('Revenue Trend per Cohort', fontsize=16, fontweight='bold', pad=20)
        plt.xlabel('Cohort Index (Months Since First Purchase)', fontsize=12)
        plt.ylabel('Total Revenue', fontsize=12)
        plt.legend(bbox_to_anchor=(1.05, 1), loc='upper left', ncol=1, fontsize=8)
        plt.grid(True, alpha=0.3)
        plt.tight_layout()
        revenue_trend_path = os.path.join(output_dir, 'cohort_revenue_trend.png')
        plt.savefig(revenue_trend_path, dpi=300, bbox_inches='tight')
        plt.close()
        print(f"   Saved: {revenue_trend_path}")
    else:
        print("   Warning: No revenue trend data to plot, skipping chart")
        revenue_trend_path = None
else:
    print("   Warning: No revenue matrix available, skipping chart")
    revenue_trend_path = None

# 5. Retention rate trend per cohort (line chart)
print("5. Creating retention rate trend per cohort (line chart)...")
if len(retention_matrix_pct) > 0 and len(retention_matrix_pct.columns) > 0:
    plt.figure(figsize=(14, 8))
    plot_count = 0
    for cohort in retention_matrix_pct.index:
        retention_trend = retention_matrix_pct.loc[cohort]
        # 只繪製有數據的點
        valid_data = retention_trend[retention_trend > 0]
        if len(valid_data) > 0:
            plt.plot(valid_data.index, valid_data.values, marker='o', label=cohort, linewidth=2, markersize=6)
            plot_count += 1
    
    if plot_count > 0:
        plt.title('Retention Rate Trend per Cohort (%)', fontsize=16, fontweight='bold', pad=20)
        plt.xlabel('Cohort Index (Months Since First Purchase)', fontsize=12)
        plt.ylabel('Retention Rate (%)', fontsize=12)
        plt.legend(bbox_to_anchor=(1.05, 1), loc='upper left', ncol=1, fontsize=8)
        plt.grid(True, alpha=0.3)
        plt.tight_layout()
        retention_trend_path = os.path.join(output_dir, 'cohort_retention_trend.png')
        plt.savefig(retention_trend_path, dpi=300, bbox_inches='tight')
        plt.close()
        print(f"   Saved: {retention_trend_path}")
    else:
        print("   Warning: No retention trend data to plot, skipping chart")
        retention_trend_path = None
else:
    print("   Warning: No retention matrix available, skipping chart")
    retention_trend_path = None

# ===========================
# PART 6 — INSIGHTS & RECOMMENDATIONS
# ===========================
print("\n" + "=" * 80)
print("PART 6: Insights & Business Recommendations")
print("-" * 80)

# 分析最佳表現的 cohort
print("\n1. Identifying best performing cohort...")
# 計算每個 cohort 的總收入
cohort_total_revenue = revenue_matrix.sum(axis=1)
best_cohort_revenue = cohort_total_revenue.idxmax()
print(f"   Best revenue cohort: {best_cohort_revenue} (Total Revenue: {cohort_total_revenue[best_cohort_revenue]:,.0f})")

# 計算每個 cohort 的平均留存率（排除 Month 0）
if len(retention_matrix_pct.columns) > 1:
    avg_retention = retention_matrix_pct.iloc[:, 1:].mean(axis=1)
    if len(avg_retention) > 0:
        best_cohort_retention = avg_retention.idxmax()
        print(f"   Best retention cohort: {best_cohort_retention} (Avg Retention: {avg_retention[best_cohort_retention]:.1f}%)")
    else:
        print("   Warning: No retention data available")
        avg_retention = pd.Series(dtype=float)
        best_cohort_retention = None
else:
    print("   Warning: Insufficient data for retention analysis (need at least 2 months)")
    avg_retention = pd.Series(dtype=float)
    best_cohort_retention = None

# 分析留存率下降點
print("\n2. Analyzing retention drop points...")
# 計算每個 cohort index 的平均留存率
if len(retention_matrix_pct) > 0 and len(retention_matrix_pct.columns) > 0:
    avg_retention_by_index = retention_matrix_pct.mean(axis=0)
    retention_drops = []
    if len(avg_retention_by_index) > 1:
        for i in range(1, len(avg_retention_by_index)):
            if avg_retention_by_index.iloc[i] < avg_retention_by_index.iloc[i-1] * 0.7:  # 下降超過 30%
                retention_drops.append(i)
                print(f"   Significant retention drop at Month {i}: {avg_retention_by_index.iloc[i-1]:.1f}% → {avg_retention_by_index.iloc[i]:.1f}%")
    
    if not retention_drops:
        print("   No significant retention drops detected (>30% decrease)")
else:
    print("   Warning: Insufficient data for retention drop analysis")
    avg_retention_by_index = pd.Series(dtype=float)
    retention_drops = []

# 分析收入模式
print("\n3. Analyzing revenue patterns...")
# 檢查季節性
monthly_revenue = df.groupby(df[date_col].dt.month)['Revenue'].sum()
if len(monthly_revenue) > 0 and monthly_revenue.mean() > 0:
    if monthly_revenue.std() / monthly_revenue.mean() > 0.2:
        print(f"   Seasonality detected: Revenue varies significantly across months")
        peak_month = monthly_revenue.idxmax()
        print(f"   Peak revenue month: {peak_month}")
    else:
        print(f"   No strong seasonality detected in revenue")
else:
    print(f"   Warning: Insufficient revenue data for seasonality analysis")

# 檢查退款影響
total_revenue = df['Revenue'].sum()
refund_amount = df[df[quantity_col] < 0]['Revenue'].sum()
refund_pct = abs(refund_amount) / (total_revenue - refund_amount) * 100 if (total_revenue - refund_amount) > 0 else 0
print(f"\n4. Refund impact analysis:")
print(f"   Total revenue (including refunds): {total_revenue:,.0f}")
print(f"   Refund amount: {refund_amount:,.0f}")
print(f"   Refund rate: {refund_pct:.2f}%")

# 生成業務建議
print("\n5. Business Recommendations:")
recommendations = []

# 建議 1: 基於留存率下降
if retention_drops:
    first_drop = retention_drops[0]
    recommendations.append(
        f"   • Focus on Month {first_drop} retention: Implement re-engagement campaigns "
        f"targeting customers at {first_drop} months since first purchase to prevent churn."
    )

# 建議 2: 基於最佳 cohort
recommendations.append(
    f"   • Learn from best cohort ({best_cohort_revenue}): Analyze what made this cohort "
    f"successful and replicate those strategies for new customer acquisition."
)

# 建議 3: 基於留存率
if len(avg_retention) > 0 and avg_retention.max() < 50:
    recommendations.append(
        f"   • Improve overall retention: Current average retention is {avg_retention.mean():.1f}%. "
        f"Consider implementing loyalty programs, personalized marketing, or subscription models."
    )

# 建議 4: 基於退款
if refund_pct > 5:
    recommendations.append(
        f"   • Address high refund rate ({refund_pct:.2f}%): Investigate reasons for refunds "
        f"and improve product quality, descriptions, or customer service to reduce returns."
    )

# 建議 5: 基於 cohort 大小
if len(customer_matrix.columns) > 0:
    initial_sizes = customer_matrix.iloc[:, 0]
    if len(initial_sizes) > 0 and initial_sizes.mean() > 0:
        if initial_sizes.std() / initial_sizes.mean() > 0.3:
            recommendations.append(
                f"   • Stabilize customer acquisition: Cohort sizes vary significantly. "
                f"Develop consistent marketing strategies to maintain steady new customer growth."
            )

# 如果建議不足 5 條，添加通用建議
if len(recommendations) < 5:
    recommendations.append(
        "   • Implement cohort-specific marketing: Tailor campaigns based on each cohort's "
        "behavior patterns and preferences."
    )
    recommendations.append(
        "   • Monitor cohort health metrics: Set up regular reporting on retention, ARPC, "
        "and revenue trends for each cohort."
    )

for i, rec in enumerate(recommendations[:5], 1):
    print(rec)

# 保存洞察報告
print("\n6. Saving insights report...")
# 準備報告變量
best_revenue_cohort_str = best_cohort_revenue if 'best_cohort_revenue' in locals() else 'N/A'
best_revenue_value = f"{cohort_total_revenue[best_cohort_revenue]:,.0f}" if 'best_cohort_revenue' in locals() and best_cohort_revenue in cohort_total_revenue.index else 'N/A'
best_retention_cohort_str = best_cohort_retention if best_cohort_retention else 'N/A'
best_retention_value = f"{avg_retention[best_cohort_retention]:.1f}%" if best_cohort_retention and len(avg_retention) > 0 and best_cohort_retention in avg_retention.index else 'N/A'
retention_by_index_str = chr(10).join([f'     Month {idx}: {val:.1f}%' for idx, val in avg_retention_by_index.items()]) if len(avg_retention_by_index) > 0 else '     No data available'
retention_drops_str = retention_drops if retention_drops else 'None detected'
seasonality_str = 'Detected' if len(monthly_revenue) > 0 and monthly_revenue.mean() > 0 and (monthly_revenue.std() / monthly_revenue.mean() > 0.2) else 'Not significant'

insights_report = f"""
COHORT ANALYSIS INSIGHTS REPORT
{'=' * 80}

1. BEST PERFORMING COHORT
   - Best Revenue Cohort: {best_revenue_cohort_str} (Total Revenue: {best_revenue_value})
   - Best Retention Cohort: {best_retention_cohort_str} (Avg Retention: {best_retention_value})

2. RETENTION ANALYSIS
   - Average Retention by Cohort Index:
{retention_by_index_str}
   - Significant Retention Drops: {retention_drops_str}

3. REVENUE PATTERNS
   - Total Revenue: {total_revenue:,.0f}
   - Refund Amount: {refund_amount:,.0f}
   - Refund Rate: {refund_pct:.2f}%
   - Seasonality: {seasonality_str}

4. BUSINESS RECOMMENDATIONS
{chr(10).join(recommendations[:5])}

{'=' * 80}
Generated on: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
"""

report_path = os.path.join(output_dir, 'cohort_insights_report.txt')
with open(report_path, 'w', encoding='utf-8') as f:
    f.write(insights_report)
print(f"   Saved: {report_path}")

print("\n" + "=" * 80)
print("Cohort Analysis Completed!")
print("=" * 80)
print(f"\nOutput files:")
print(f"   - {excel_path}")
if retention_heatmap_path:
    print(f"   - {retention_heatmap_path}")
if arpc_heatmap_path:
    print(f"   - {arpc_heatmap_path}")
if cohort_size_path:
    print(f"   - {cohort_size_path}")
if revenue_trend_path:
    print(f"   - {revenue_trend_path}")
if retention_trend_path:
    print(f"   - {retention_trend_path}")
print(f"   - {report_path}")

