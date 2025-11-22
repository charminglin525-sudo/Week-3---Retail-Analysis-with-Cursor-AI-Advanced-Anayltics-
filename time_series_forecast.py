#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Time Series Forecast - 月度收入時間序列預測
使用 Prophet 和 ARIMA 模型預測下個月的總收入
"""

import sys
import os
import io

# 設置編碼環境變量（處理 Windows 終端編碼問題）
if sys.platform == 'win32':
    os.environ['PYTHONIOENCODING'] = 'utf-8'
    
    # 為 Prophet/Stan 設置 ASCII-only 臨時目錄（避免中文路徑問題）
    # 嘗試使用當前工作目錄下的 temp 文件夾，避免使用包含中文的用戶目錄
    try:
        # 獲取當前腳本所在目錄
        script_dir = os.path.dirname(os.path.abspath(__file__))
        # 創建一個 ASCII-only 的臨時目錄
        prophet_temp_base = os.path.join(script_dir, 'prophet_temp')
        os.makedirs(prophet_temp_base, exist_ok=True)
        
        # 設置所有相關的環境變量
        os.environ['TMPDIR'] = prophet_temp_base
        os.environ['TMP'] = prophet_temp_base
        os.environ['TEMP'] = prophet_temp_base
        os.environ['TMPDIR'] = prophet_temp_base  # 某些系統可能需要這個
    except Exception:
        # 如果失敗，嘗試使用 C:\temp
        try:
            c_temp = 'C:\\temp'
            os.makedirs(c_temp, exist_ok=True)
            os.environ['TMPDIR'] = c_temp
            os.environ['TMP'] = c_temp
            os.environ['TEMP'] = c_temp
        except Exception:
            pass  # 如果都失敗，就使用系統默認值
    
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
from datetime import datetime, timedelta
import warnings
warnings.filterwarnings('ignore')

# 嘗試導入預測庫
PROPHET_AVAILABLE = False
ARIMA_AVAILABLE = False

try:
    from prophet import Prophet
    PROPHET_AVAILABLE = True
except ImportError:
    print("Warning: Prophet not available. Install with: pip install prophet")

try:
    from statsmodels.tsa.arima.model import ARIMA
    ARIMA_AVAILABLE = True
except ImportError:
    print("Warning: statsmodels not available. Install with: pip install statsmodels")

# 設置中文字體
plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei', 'Arial Unicode MS']
plt.rcParams['axes.unicode_minus'] = False

print("=" * 80)
print("Time Series Forecast - Monthly Revenue Forecasting")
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
    os.path.join('..', '..', 'online_retail_II.xlsx'),
    os.path.join('..', 'online_retail_II.xlsx'),
    'online_retail_II.xlsx',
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

try:
    excel_file = pd.ExcelFile(data_path)
    sheet_names = excel_file.sheet_names
    print(f"   Found {len(sheet_names)} sheets: {sheet_names}")
    
    # 尋找 'Year 2010-2011' tab
    target_sheet = None
    for sheet in sheet_names:
        if '2010' in sheet or '2011' in sheet or 'Year' in sheet:
            # 優先選擇包含 'Year 2010-2011' 的 sheet
            if '2010' in sheet and '2011' in sheet:
                target_sheet = sheet
                break
            elif target_sheet is None:
                target_sheet = sheet
    
    if target_sheet:
        print(f"   Reading sheet: {target_sheet}")
        df = pd.read_excel(data_path, sheet_name=target_sheet)
        print(f"   Total rows: {len(df)}")
    else:
        print("   Warning: 'Year 2010-2011' sheet not found, trying first sheet...")
        df = pd.read_excel(data_path, sheet_name=0)
        print(f"   Total rows: {len(df)}")
except Exception as e:
    print(f"   Error reading sheet: {e}")
    print("   Trying to read first sheet only...")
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

print(f"\n   Identified columns:")
print(f"   - Quantity: {quantity_col}")
print(f"   - CustomerID: {customerid_col}")
print(f"   - Price: {price_col}")
print(f"   - Date: {date_col}")

# Check required columns
if not date_col:
    raise ValueError("Cannot find Date column")
if not customerid_col:
    raise ValueError("Cannot find CustomerID column")
if not price_col:
    raise ValueError("Cannot find Price column")
if not quantity_col:
    raise ValueError("Cannot find Quantity column")

# 2. Convert InvoiceDate to datetime
print("\n2. Converting date format...")
df[date_col] = pd.to_datetime(df[date_col], errors='coerce')
df = df.dropna(subset=[date_col])
print(f"   Rows after date conversion: {len(df)}")

# 2.5. Filter data to 2011/01-2011/11
print("\n2.5. Filtering data to 2011/01-2011/11...")
df['Year'] = df[date_col].dt.year
df['Month'] = df[date_col].dt.month
df = df[(df['Year'] == 2011) & (df['Month'] <= 11)].copy()
print(f"   Rows after filtering: {len(df)}")
if len(df) > 0:
    print(f"   Date range: {df[date_col].min().date()} to {df[date_col].max().date()}")
else:
    raise ValueError("No data found in 2011/01-2011/11 range. Please check your data file.")

# 3. Process CustomerID - tag blank as Guest001, Guest002, etc.
print("\n3. Processing CustomerID...")
# 先按日期排序，確保訂單順序
df = df.sort_values(date_col).reset_index(drop=True)

# 找出所有空的 CustomerID
df[customerid_col] = df[customerid_col].astype(str)
empty_mask = (df[customerid_col].str.strip() == '') | (df[customerid_col] == 'nan')
empty_count = empty_mask.sum()

# 按訂單順序編號為 Guest001, Guest002, Guest003...
if empty_count > 0:
    guest_indices = df[empty_mask].index
    guest_ids = [f"Guest{i+1:03d}" for i in range(empty_count)]
    df.loc[guest_indices, customerid_col] = guest_ids
    print(f"   Set {empty_count} empty CustomerIDs to Guest001, Guest002, ... (in order)")
else:
    print(f"   No empty CustomerIDs found")

# 4. Calculate Revenue (Quantity * Price, including returns)
print("\n4. Calculating revenue...")
df['Revenue'] = df[quantity_col] * df[price_col]
df['Revenue'] = pd.to_numeric(df['Revenue'], errors='coerce')
df = df.dropna(subset=['Revenue'])
print(f"   Rows after revenue calculation: {len(df)}")
print(f"   Note: Returns (negative quantity) are included in revenue calculation")

# ===========================
# PART 2 — AGGREGATE MONTHLY REVENUE
# ===========================
print("\n" + "=" * 80)
print("PART 2: Aggregate Monthly Revenue")
print("-" * 80)

# 1. Aggregate monthly revenue per customer
print("\n1. Aggregating monthly revenue per customer...")
df['YearMonth'] = df[date_col].dt.to_period('M')
df['YearMonth'] = df['YearMonth'].astype(str)

# 按客戶和月份聚合（包含退款）
customer_monthly_revenue = df.groupby([customerid_col, 'YearMonth'])['Revenue'].sum().reset_index()
customer_monthly_revenue.columns = ['CustomerID', 'YearMonth', 'MonthlyRevenue']

print(f"   Customer-month combinations: {len(customer_monthly_revenue)}")
print(f"   Unique customers: {customer_monthly_revenue['CustomerID'].nunique()}")
print(f"   Month range: {customer_monthly_revenue['YearMonth'].min()} to {customer_monthly_revenue['YearMonth'].max()}")

# 2. Compute total monthly revenue
print("\n2. Computing total monthly revenue...")
monthly_total_revenue = df.groupby('YearMonth')['Revenue'].sum().reset_index()
monthly_total_revenue.columns = ['Month', 'Total_Revenue']
monthly_total_revenue = monthly_total_revenue.sort_values('Month').reset_index(drop=True)

print(f"   Total months: {len(monthly_total_revenue)}")
print(f"   Month range: {monthly_total_revenue['Month'].min()} to {monthly_total_revenue['Month'].max()}")
print(f"\n   Monthly Revenue Summary:")
print(monthly_total_revenue.describe())

# ===========================
# PART 3 — TIME SERIES FORECASTING
# ===========================
print("\n" + "=" * 80)
print("PART 3: Time Series Forecasting")
print("-" * 80)

# Prepare time series data
print("\n1. Preparing time series data...")
# Convert Month string to datetime
monthly_total_revenue['Date'] = pd.to_datetime(monthly_total_revenue['Month'])
monthly_total_revenue = monthly_total_revenue.sort_values('Date').reset_index(drop=True)

forecast_results = {}

# 2. Prophet Forecast
if PROPHET_AVAILABLE:
    print("\n2. Forecasting with Prophet...")
    try:
        # Environment variables should already be set at script start
        # But we'll verify and use the script directory temp folder
        import tempfile
        import shutil
        
        # Use the temp directory that was set at script start (ASCII-only path)
        # If not set, try to use current script directory
        prophet_temp_dir = os.environ.get('TMPDIR', os.path.join(os.path.dirname(os.path.abspath(__file__)), 'prophet_temp'))
        os.makedirs(prophet_temp_dir, exist_ok=True)
        
        # Ensure environment variables are set (in case they weren't set earlier)
        os.environ['TMPDIR'] = prophet_temp_dir
        os.environ['TMP'] = prophet_temp_dir
        os.environ['TEMP'] = prophet_temp_dir
        
        # Prepare data for Prophet (requires 'ds' and 'y' columns)
        prophet_data = monthly_total_revenue[['Date', 'Total_Revenue']].copy()
        prophet_data.columns = ['ds', 'y']
        
        # Initialize and fit Prophet model
        # Use minimal configuration to avoid Stan issues
        model_prophet = Prophet(
            yearly_seasonality=True,
            weekly_seasonality=False,  # Monthly data, no weekly seasonality
            daily_seasonality=False,
            interval_width=0.95,  # 95% confidence interval
            mcmc_samples=0,  # Disable MCMC to avoid Stan CSV parsing issues
            uncertainty_samples=0  # Disable uncertainty sampling to avoid Stan issues
        )
        
        # Try to fit with error handling
        try:
            model_prophet.fit(prophet_data)
        except Exception as fit_error:
            error_str = str(fit_error)
            # If fit fails, try with even more minimal settings
            print(f"   Warning: Initial fit failed ({error_str[:100]}...), trying alternative configuration...")
            try:
                model_prophet = Prophet(
                    yearly_seasonality=False,  # Disable yearly seasonality
                    weekly_seasonality=False,
                    daily_seasonality=False,
                    interval_width=0.95,
                    mcmc_samples=0,
                    uncertainty_samples=0
                )
                model_prophet.fit(prophet_data)
            except Exception as fit_error2:
                # If still fails, raise the original error
                raise fit_error
        
        # Create future dataframe (next 1 month)
        future = model_prophet.make_future_dataframe(periods=1, freq='M')
        
        # Forecast
        forecast_prophet = model_prophet.predict(future)
        
        # Extract forecast for next month
        next_month_forecast = forecast_prophet.iloc[-1]
        forecast_results['Prophet'] = {
            'forecast': next_month_forecast['yhat'],
            'lower': next_month_forecast['yhat_lower'],
            'upper': next_month_forecast['yhat_upper'],
            'model': model_prophet,
            'forecast_df': forecast_prophet
        }
        
        print(f"   Next month forecast: {next_month_forecast['yhat']:,.2f}")
        print(f"   95% Confidence Interval: [{next_month_forecast['yhat_lower']:,.2f}, {next_month_forecast['yhat_upper']:,.2f}]")
        
        # Clean up temp directory if possible
        try:
            if os.path.exists(prophet_temp_dir):
                # Don't delete, just leave it for now to avoid issues
                pass
        except:
            pass
            
    except Exception as e:
        print(f"   Error with Prophet: {e}")
        print(f"   Note: Prophet failed due to Stan/encoding issues, but ARIMA and Simple methods will still work.")
        print(f"   This is a known issue with Prophet on Windows when paths contain non-ASCII characters.")
        PROPHET_AVAILABLE = False

# 3. ARIMA Forecast
if ARIMA_AVAILABLE:
    print("\n3. Forecasting with ARIMA...")
    try:
        # Prepare data for ARIMA
        ts_data = monthly_total_revenue['Total_Revenue'].values
        
        # Auto-select ARIMA parameters (p, d, q)
        # Try different combinations
        best_aic = np.inf
        best_order = None
        best_model = None
        
        print("   Trying ARIMA parameter combinations...")
        for p in range(0, 3):
            for d in range(0, 2):
                for q in range(0, 3):
                    try:
                        model = ARIMA(ts_data, order=(p, d, q))
                        fitted_model = model.fit()
                        if fitted_model.aic < best_aic:
                            best_aic = fitted_model.aic
                            best_order = (p, d, q)
                            best_model = fitted_model
                    except:
                        continue
        
        if best_model is None:
            # Fallback to simple ARIMA(1,1,1)
            print("   Using default ARIMA(1,1,1)...")
            best_model = ARIMA(ts_data, order=(1, 1, 1)).fit()
            best_order = (1, 1, 1)
        
        print(f"   Best ARIMA order: {best_order}")
        print(f"   AIC: {best_model.aic:.2f}")
        
        # Forecast next month with confidence interval
        forecast_arima = best_model.get_forecast(steps=1)
        forecast_mean = forecast_arima.predicted_mean[0]
        
        # Handle conf_int - it might be a DataFrame or numpy array
        conf_int_data = forecast_arima.conf_int(alpha=0.05)
        if hasattr(conf_int_data, 'iloc'):
            # It's a DataFrame
            conf_int = conf_int_data.iloc[0]
            lower_bound = conf_int[0]
            upper_bound = conf_int[1]
        else:
            # It's a numpy array
            conf_int = conf_int_data
            if conf_int.ndim == 2:
                lower_bound = conf_int[0, 0]
                upper_bound = conf_int[0, 1]
            else:
                lower_bound = conf_int[0]
                upper_bound = conf_int[1]
        
        forecast_results['ARIMA'] = {
            'forecast': forecast_mean,
            'lower': lower_bound,
            'upper': upper_bound,
            'model': best_model,
            'order': best_order
        }
        
        print(f"   Next month forecast: {forecast_mean:,.2f}")
        print(f"   95% Confidence Interval: [{lower_bound:,.2f}, {upper_bound:,.2f}]")
    except Exception as e:
        print(f"   Error with ARIMA: {e}")
        ARIMA_AVAILABLE = False

# 4. Simple Forecast (Always calculate for comparison, even if advanced models are available)
# Calculate simple forecast for comparison with advanced models
print("\n4. Calculating simple forecast for comparison...")
print("   Using simple forecasting methods (Moving Average + Linear Trend)...")

# Simple moving average forecast
window_size = min(3, len(monthly_total_revenue))
if window_size > 0:
    ma_forecast = monthly_total_revenue['Total_Revenue'].tail(window_size).mean()
    
    # Simple linear trend (last 3 months)
    if len(monthly_total_revenue) >= 3:
        recent_data = monthly_total_revenue['Total_Revenue'].tail(3).values
        trend = (recent_data[-1] - recent_data[0]) / 2
        linear_forecast = recent_data[-1] + trend
    else:
        linear_forecast = ma_forecast
    
    # Average of both methods
    simple_forecast = (ma_forecast + linear_forecast) / 2
    
    # Estimate confidence interval (based on historical std)
    historical_std = monthly_total_revenue['Total_Revenue'].std()
    lower_bound = simple_forecast - 1.96 * historical_std  # 95% CI
    upper_bound = simple_forecast + 1.96 * historical_std
    
    forecast_results['Simple'] = {
        'forecast': simple_forecast,
        'lower': max(0, lower_bound),  # Revenue can't be negative
        'upper': upper_bound,
        'method': 'Moving Average + Linear Trend'
    }
    
    print(f"   Next month forecast: {simple_forecast:,.2f}")
    print(f"   95% Confidence Interval: [{max(0, lower_bound):,.2f}, {upper_bound:,.2f}]")
    
    if not PROPHET_AVAILABLE or not ARIMA_AVAILABLE:
        print(f"   Note: For better accuracy, install Prophet or statsmodels:")
        if not PROPHET_AVAILABLE:
            print(f"        pip install prophet")
        if not ARIMA_AVAILABLE:
            print(f"        pip install statsmodels")
else:
    if not forecast_results:
        raise ValueError(
            "No forecasting models available and insufficient data for simple forecast.\n"
            "Please install at least one of the following:\n"
            "  - Prophet: pip install prophet\n"
            "  - statsmodels (for ARIMA): pip install statsmodels"
        )

# ===========================
# PART 4 — VISUALIZATION
# ===========================
print("\n" + "=" * 80)
print("PART 4: Visualization")
print("-" * 80)

output_dir = '.'
os.makedirs(output_dir, exist_ok=True)

# 1. Prophet Forecast Plot
if 'Prophet' in forecast_results:
    print("\n1. Creating Prophet forecast plot...")
    try:
        fig = forecast_results['Prophet']['model'].plot(
            forecast_results['Prophet']['forecast_df'],
            figsize=(14, 8)
        )
        ax = fig.gca()
        ax.set_title('Monthly Revenue Forecast - Prophet Model', fontsize=16, fontweight='bold', pad=20)
        ax.set_xlabel('Date', fontsize=12)
        ax.set_ylabel('Total Revenue', fontsize=12)
        ax.grid(True, alpha=0.3)
        plt.tight_layout()
        prophet_plot_path = os.path.join(output_dir, 'forecast_prophet.png')
        plt.savefig(prophet_plot_path, dpi=300, bbox_inches='tight')
        plt.close()
        print(f"   Saved: {prophet_plot_path}")
    except Exception as e:
        print(f"   Error creating Prophet plot: {e}")

# 2. Combined Forecast Plot (Historical + Forecast)
print("\n2. Creating combined forecast plot...")
fig, ax = plt.subplots(figsize=(14, 8))

# Plot historical data
ax.plot(monthly_total_revenue['Date'], monthly_total_revenue['Total_Revenue'], 
        marker='o', linewidth=2, markersize=6, label='Historical Revenue', color='steelblue')

# Get next month date
last_date = monthly_total_revenue['Date'].max()
if last_date.month == 12:
    next_month = last_date.replace(year=last_date.year + 1, month=1)
else:
    next_month = last_date.replace(month=last_date.month + 1)

# Plot forecasts
colors = {'Prophet': 'green', 'ARIMA': 'red', 'Simple': 'orange'}
for model_name, result in forecast_results.items():
    forecast_val = result['forecast']
    lower = result['lower']
    upper = result['upper']
    
    # Plot forecast point
    ax.scatter(next_month, forecast_val, s=200, color=colors.get(model_name, 'black'), 
               marker='*', zorder=5, label=f'{model_name} Forecast')
    
    # Plot confidence interval
    ax.fill_between([next_month, next_month], lower, upper, 
                     alpha=0.3, color=colors.get(model_name, 'gray'),
                     label=f'{model_name} 95% CI')

# Highlight forecasted month
ax.axvline(x=next_month, color='red', linestyle='--', alpha=0.5, linewidth=2, label='Forecast Month')

ax.set_title('Monthly Revenue Forecast with 95% Confidence Interval', fontsize=16, fontweight='bold', pad=20)
ax.set_xlabel('Date', fontsize=12)
ax.set_ylabel('Total Revenue', fontsize=12)
ax.legend(loc='best', fontsize=10)
ax.grid(True, alpha=0.3)
plt.xticks(rotation=45)
plt.tight_layout()
combined_plot_path = os.path.join(output_dir, 'forecast_combined.png')
plt.savefig(combined_plot_path, dpi=300, bbox_inches='tight')
plt.close()
print(f"   Saved: {combined_plot_path}")

# 3. ARIMA Forecast Plot (if available)
if 'ARIMA' in forecast_results:
    print("\n3. Creating ARIMA forecast plot...")
    try:
        fig, ax = plt.subplots(figsize=(14, 8))
        
        # Plot historical data
        ax.plot(monthly_total_revenue['Date'], monthly_total_revenue['Total_Revenue'], 
                marker='o', linewidth=2, markersize=6, label='Historical Revenue', color='steelblue')
        
        # Plot forecast
        result = forecast_results['ARIMA']
        ax.scatter(next_month, result['forecast'], s=200, color='red', 
                  marker='*', zorder=5, label='ARIMA Forecast')
        ax.fill_between([next_month, next_month], result['lower'], result['upper'], 
                        alpha=0.3, color='red', label='ARIMA 95% CI')
        ax.axvline(x=next_month, color='red', linestyle='--', alpha=0.5, linewidth=2)
        
        ax.set_title('Monthly Revenue Forecast - ARIMA Model', fontsize=16, fontweight='bold', pad=20)
        ax.set_xlabel('Date', fontsize=12)
        ax.set_ylabel('Total Revenue', fontsize=12)
        ax.legend(loc='best', fontsize=10)
        ax.grid(True, alpha=0.3)
        plt.xticks(rotation=45)
        plt.tight_layout()
        arima_plot_path = os.path.join(output_dir, 'forecast_arima.png')
        plt.savefig(arima_plot_path, dpi=300, bbox_inches='tight')
        plt.close()
        print(f"   Saved: {arima_plot_path}")
    except Exception as e:
        print(f"   Error creating ARIMA plot: {e}")

# ===========================
# PART 5 — OUTPUT TABLES
# ===========================
print("\n" + "=" * 80)
print("PART 5: Output Tables")
print("-" * 80)

# 1. Save customer-month revenue table
print("\n1. Saving customer-month revenue table...")
customer_revenue_path = os.path.join(output_dir, 'customer_monthly_revenue.csv')
customer_monthly_revenue.to_csv(customer_revenue_path, index=False, encoding='utf-8-sig')
print(f"   Saved: {customer_revenue_path}")

# 2. Save monthly total revenue table
print("2. Saving monthly total revenue table...")
monthly_revenue_path = os.path.join(output_dir, 'monthly_total_revenue.csv')
monthly_total_revenue[['Month', 'Total_Revenue']].to_csv(monthly_revenue_path, index=False, encoding='utf-8-sig')
print(f"   Saved: {monthly_revenue_path}")

# 3. Save forecast results
print("3. Saving forecast results...")
forecast_summary = []
for model_name, result in forecast_results.items():
    forecast_summary.append({
        'Model': model_name,
        'Forecasted_Revenue': result['forecast'],
        'Lower_95%_CI': result['lower'],
        'Upper_95%_CI': result['upper'],
        'Next_Month': next_month.strftime('%Y-%m')
    })

forecast_df = pd.DataFrame(forecast_summary)
forecast_path = os.path.join(output_dir, 'forecast_results.csv')
forecast_df.to_csv(forecast_path, index=False, encoding='utf-8-sig')
print(f"   Saved: {forecast_path}")

# 4. Save to Excel
print("4. Saving all results to Excel...")
excel_path = os.path.join(output_dir, 'time_series_forecast_results.xlsx')
with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
    customer_monthly_revenue.to_excel(writer, sheet_name='Customer Monthly Revenue', index=False)
    monthly_total_revenue[['Month', 'Total_Revenue']].to_excel(writer, sheet_name='Monthly Total Revenue', index=False)
    forecast_df.to_excel(writer, sheet_name='Forecast Results', index=False)
print(f"   Saved: {excel_path}")

# ===========================
# PART 6 — SUMMARY REPORT
# ===========================
print("\n" + "=" * 80)
print("PART 6: Summary Report")
print("-" * 80)

print("\nForecast Summary:")
print(f"   Next Month: {next_month.strftime('%Y-%m')}")
print(f"\n   Forecast Results:")
for model_name, result in forecast_results.items():
    print(f"   {model_name}:")
    print(f"     Forecasted Revenue: {result['forecast']:,.2f}")
    print(f"     95% Confidence Interval: [{result['lower']:,.2f}, {result['upper']:,.2f}]")
    print(f"     Range: {result['upper'] - result['lower']:,.2f}")

# Calculate average forecast if multiple models
if len(forecast_results) > 1:
    avg_forecast = np.mean([r['forecast'] for r in forecast_results.values()])
    avg_lower = np.mean([r['lower'] for r in forecast_results.values()])
    avg_upper = np.mean([r['upper'] for r in forecast_results.values()])
    print(f"\n   Average Forecast (across all models):")
    print(f"     Forecasted Revenue: {avg_forecast:,.2f}")
    print(f"     95% Confidence Interval: [{avg_lower:,.2f}, {avg_upper:,.2f}]")

# Historical statistics
last_month_revenue = monthly_total_revenue['Total_Revenue'].iloc[-1]
avg_revenue = monthly_total_revenue['Total_Revenue'].mean()
print(f"\n   Historical Statistics:")
print(f"     Last Month Revenue: {last_month_revenue:,.2f}")
print(f"     Average Monthly Revenue: {avg_revenue:,.2f}")
if len(forecast_results) > 0:
    first_forecast = list(forecast_results.values())[0]['forecast']
    change_pct = ((first_forecast - last_month_revenue) / last_month_revenue) * 100
    print(f"     Forecasted Change: {change_pct:+.2f}%")

# Save summary report
print("\n5. Saving summary report...")
# 準備報告變量
avg_forecast_str = ""
if len(forecast_results) > 1:
    avg_forecast_val = np.mean([r['forecast'] for r in forecast_results.values()])
    avg_lower_val = np.mean([r['lower'] for r in forecast_results.values()])
    avg_upper_val = np.mean([r['upper'] for r in forecast_results.values()])
    avg_forecast_str = f"\n\nAverage Forecast (across all models):\n  Forecasted Revenue: {avg_forecast_val:,.2f}\n  95% CI: [{avg_lower_val:,.2f}, {avg_upper_val:,.2f}]"

forecast_details = "\n".join([
    f'{model_name}:\n  Forecasted Revenue: {result["forecast"]:,.2f}\n  95% CI: [{result["lower"]:,.2f}, {result["upper"]:,.2f}]\n  Range: {result["upper"] - result["lower"]:,.2f}'
    for model_name, result in forecast_results.items()
])

forecast_changes = "\n".join([
    f'{model_name}: {((result["forecast"] - last_month_revenue) / last_month_revenue * 100):+.2f}%'
    for model_name, result in forecast_results.items()
])

summary_report = f"""
TIME SERIES FORECAST SUMMARY REPORT
{'=' * 80}

DATA OVERVIEW
- Total Months Analyzed: {len(monthly_total_revenue)}
- Month Range: {monthly_total_revenue['Month'].min()} to {monthly_total_revenue['Month'].max()}
- Unique Customers: {customer_monthly_revenue['CustomerID'].nunique()}
- Total Customer-Month Records: {len(customer_monthly_revenue)}

HISTORICAL STATISTICS
- Last Month Revenue: {last_month_revenue:,.2f}
- Average Monthly Revenue: {avg_revenue:,.2f}
- Min Monthly Revenue: {monthly_total_revenue['Total_Revenue'].min():,.2f}
- Max Monthly Revenue: {monthly_total_revenue['Total_Revenue'].max():,.2f}
- Std Dev: {monthly_total_revenue['Total_Revenue'].std():,.2f}

FORECAST RESULTS
Next Month: {next_month.strftime('%Y-%m')}

{forecast_details}{avg_forecast_str}

FORECASTED CHANGE
{forecast_changes}

{'=' * 80}
Generated on: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
"""

report_path = os.path.join(output_dir, 'forecast_summary_report.txt')
with open(report_path, 'w', encoding='utf-8') as f:
    f.write(summary_report)
print(f"   Saved: {report_path}")

print("\n" + "=" * 80)
print("Time Series Forecast Analysis Completed!")
print("=" * 80)
print(f"\nOutput files:")
print(f"   - {excel_path}")
print(f"   - {customer_revenue_path}")
print(f"   - {monthly_revenue_path}")
print(f"   - {forecast_path}")
print(f"   - {combined_plot_path}")
if 'Prophet' in forecast_results:
    print(f"   - forecast_prophet.png")
if 'ARIMA' in forecast_results:
    print(f"   - forecast_arima.png")
print(f"   - {report_path}")
