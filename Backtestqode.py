"""
Qode Advisors LLP - BANKNIFTY Short Strangle Backtest
09:20 AM Short Strangle | 1 Lot = 15 | Stop Loss = 50% on each leg
Strike Selection: CE & PE closest to Rs. 50 premium at 09:20
Entry: 09:20 close | Exit: 15:20 close | Expiry: Wednesday (Week 1 of month)
"""

import os
import time
import warnings
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from openpyxl import Workbook
from openpyxl.styles import (Font, PatternFill, Alignment, Border, Side,
                              GradientFill)
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.series import DataPoint

warnings.filterwarnings('ignore')

# ─────────────────────────────────────────────
# TIMING
# ─────────────────────────────────────────────
t_start = time.time()
steps = {}

def tick(label):
    steps[label] = round(time.time() - t_start, 3)
    print(f"  [{steps[label]:6.2f}s] {label}")

print("\n" + "="*60)
print("  BANKNIFTY SHORT STRANGLE BACKTEST - QODE ADVISORS LLP")
print("="*60)

# ─────────────────────────────────────────────
# PARAMETERS
# ─────────────────────────────────────────────
LOT_SIZE     = 15
NUM_LOTS     = 1
QUANTITY     = LOT_SIZE * NUM_LOTS          # 15
TARGET_PREM  = 50.0
SL_PCT       = 0.50                         # 50% stop loss
ENTRY_TIME   = '09:20:59'
EXIT_TIME    = '15:20:59'
INIT_CAPITAL = 1_000_000.0                  # Starting capital Rs. 10 lakh

# ─────────────────────────────────────────────
# 1. LOAD DATA
# ─────────────────────────────────────────────
print("\n[1] Loading data...")
opt  = pd.read_csv(r'Options_data_2023.csv')
spot = pd.read_csv(r'BANKNIFTY_SPOT.csv')
tick("Data loaded")

# ─────────────────────────────────────────────
# 2. CLEAN & PARSE OPTIONS DATA
# ─────────────────────────────────────────────
print("\n[2] Preprocessing options data...")

opt['Date']     = pd.to_datetime(opt['Date'],format='mixed', dayfirst=True)
opt['DateTime'] = pd.to_datetime(opt['Date'].dt.strftime('%Y-%m-%d') + ' ' + opt['Time'])

# Extract strike and option type from ticker (vectorized)
opt['Strike']     = opt['Ticker'].str.extract(r'BANKNIFTY(\d+)[CP]E').astype(float)
opt['OptionType'] = opt['Call/Put'].str.strip()

# Week-of-month helper (1-indexed)
opt['WeekOfMonth'] = (opt['Date'].dt.day - 1) // 7 + 1
opt['IsWeek1']     = opt['WeekOfMonth'] == 1
opt['IsExpiry']    = opt['Date'].dt.dayofweek == 2   # 0=Mon, 2=Wed

tick("Options preprocessed")

# ─────────────────────────────────────────────
# 3. CLEAN & PARSE SPOT DATA
# ─────────────────────────────────────────────
print("\n[3] Preprocessing spot data...")
spot['DateTime'] = pd.to_datetime(spot['ts'])
spot['Date']     = spot['DateTime'].dt.date
spot.set_index('DateTime', inplace=True)
tick("Spot preprocessed")

# ─────────────────────────────────────────────
# 4. STRIKE SELECTION MODULE
# ─────────────────────────────────────────────
print("\n[4] Running strike selection module...")

entry_snap            = opt[opt['Time'] == ENTRY_TIME].copy()
entry_snap['AbsDiff'] = (entry_snap['Close'] - TARGET_PREM).abs()

entry_snap_sorted = entry_snap.sort_values(['Date', 'OptionType', 'AbsDiff'])
selected          = entry_snap_sorted.groupby(['Date', 'OptionType'], as_index=False).first()
selected          = selected[['Date', 'Ticker', 'Strike', 'OptionType', 'Close', 'IsWeek1', 'IsExpiry']]
selected.rename(columns={'Close': 'EntryPrice'}, inplace=True)

both_legs = selected.groupby('Date').filter(lambda x: set(x['OptionType']) == {'CE', 'PE'})
tick("Strike selection done")

# ─────────────────────────────────────────────
# 5. FETCH EXIT PRICES (15:20 candle)
# ─────────────────────────────────────────────
print("\n[5] Fetching exit prices...")

exit_snap = opt[opt['Time'] == EXIT_TIME][['Date', 'Ticker', 'Close']].copy()
exit_snap.rename(columns={'Close': 'ExitPrice_Raw'}, inplace=True)

# ─────────────────────────────────────────────
# 6. BUILD INTRADAY SL DATA
# ─────────────────────────────────────────────
print("\n[6] Computing stop-loss triggers (vectorized)...")

intraday     = opt[(opt['Time'] > ENTRY_TIME) & (opt['Time'] <= EXIT_TIME)].copy()
intraday_max = intraday.groupby(['Date', 'Ticker'])['High'].max().reset_index()
intraday_max.rename(columns={'High': 'MaxHigh'}, inplace=True)

tick("SL data computed")

# ─────────────────────────────────────────────
# 7. ASSEMBLE TRADE SHEET
# ─────────────────────────────────────────────
print("\n[7] Assembling trade sheet...")

trades = both_legs.merge(exit_snap,     on=['Date', 'Ticker'], how='left')
trades = trades.merge(intraday_max,     on=['Date', 'Ticker'], how='left')

# SL logic
trades['SL_Price'] = trades['EntryPrice'] * (1 + SL_PCT)
trades['SL_Hit']   = trades['MaxHigh'] >= trades['SL_Price']
trades['ExitPrice'] = np.where(trades['SL_Hit'], trades['SL_Price'], trades['ExitPrice_Raw'])
trades['ExitPrice'] = trades['ExitPrice'].fillna(0.0)

trades['EntryTime'] = '09:20'
trades['ExitTime']  = np.where(trades['SL_Hit'], 'SL Hit', '15:20')
trades['LotSize']   = LOT_SIZE
trades['Quantity']  = QUANTITY
trades['EntryValue'] = trades['EntryPrice'] * trades['Quantity']
trades['ExitValue']  = trades['ExitPrice']  * trades['Quantity']
trades['GrossPnL']   = (trades['EntryPrice'] - trades['ExitPrice']) * trades['Quantity']


close_col = next(
    (c for c in spot.columns if c.lower() in ['close', 'c', 'ltp']),
    spot.columns[0]
)
#print(f"  Spot close column detected: '{close_col}'")

spot_entry = spot[spot.index.strftime('%H:%M') == '09:20'][[close_col]].copy()
spot_entry.index = pd.to_datetime(spot_entry.index.date)   # convert to date
spot_entry.index = pd.to_datetime(spot_entry.index)        # back to Timestamp for merge
spot_entry.index.name = 'Date'
spot_entry.rename(columns={close_col: 'BankNifty_Close'}, inplace=True)
spot_entry = spot_entry[~spot_entry.index.duplicated(keep='last')]

#print(f"  Spot rows found : {len(spot_entry)}")
#print(f"  Spot date range : {spot_entry.index.min().date()} → {spot_entry.index.max().date()}")

# Step 2: Fallback — approximate spot from avg of CE+PE ATM strikes in options data
#         (CE strike + PE strike) / 2 at 09:20 gives a close approximation of spot
atm_approx = (
    entry_snap.groupby('Date')['Strike']
    .mean()
    .reset_index()
    .rename(columns={'Strike': 'BankNifty_Close_Approx'})
)
atm_approx['Date'] = pd.to_datetime(atm_approx['Date'])

# Step 3: Merge spot into trades
trades['Date'] = pd.to_datetime(trades['Date'])
trades = trades.merge(spot_entry, left_on='Date', right_index=True, how='left')

# Step 4: Fill missing spot values with ATM approximation
trades = trades.merge(atm_approx, on='Date', how='left')
missing_mask = trades['BankNifty_Close'].isna()
trades.loc[missing_mask, 'BankNifty_Close'] = trades.loc[missing_mask, 'BankNifty_Close_Approx']
trades.drop(columns=['BankNifty_Close_Approx'], inplace=True)

#print(f"  BankNifty_Close nulls after fix : {trades['BankNifty_Close'].isna().sum()} / {len(trades)}")
# ─────────────────────────────────────────────────────────────────────────────

trades = trades.sort_values(['Date', 'OptionType'], ascending=[True, True])
trades = trades.reset_index(drop=True)

# ─────────────────────────────────────────────
# 8. CUMULATIVE P&L & CAPITAL
# ─────────────────────────────────────────────
print("\n[8] Computing cumulative P&L and equity curve...")

daily_pnl = trades.groupby('Date')['GrossPnL'].sum().reset_index()
daily_pnl.rename(columns={'GrossPnL': 'DailyPnL'}, inplace=True)
daily_pnl['CumPnL']           = daily_pnl['DailyPnL'].cumsum()
daily_pnl['AvailableCapital'] = INIT_CAPITAL + daily_pnl['CumPnL']
daily_pnl['NAV']              = 100.0 * (1 + daily_pnl['CumPnL'] / INIT_CAPITAL)

trades = trades.merge(daily_pnl[['Date', 'CumPnL', 'AvailableCapital']], on='Date', how='left')

tick("Trade sheet assembled")

# ─────────────────────────────────────────────
# 9. STATISTICAL ANALYSIS
# ─────────────────────────────────────────────
print("\n[9] Running statistical analysis...")

# 9a. CAGR
n_days       = (trades['Date'].max() - trades['Date'].min()).days
n_years      = n_days / 365.0
final_capital = INIT_CAPITAL + trades.groupby('Date')['GrossPnL'].sum().sum()
cagr         = ((final_capital / INIT_CAPITAL) ** (1 / n_years) - 1) * 100 if n_years > 0 else 0

# 9b. Max Drawdown
nav_series      = daily_pnl['NAV'].values
rolling_max     = np.maximum.accumulate(nav_series)
drawdown_series = (nav_series - rolling_max) / rolling_max * 100
max_drawdown    = drawdown_series.min()

# 9c. P&L %
trades['PnL_Pct'] = (trades['GrossPnL'] / trades['EntryValue'] * 100).replace([np.inf, -np.inf], 0)

# 9d. Win / Loss
def win_loss(df):
    winners = (df['GrossPnL'] > 0).sum()
    losers  = (df['GrossPnL'] <= 0).sum()
    total   = len(df)
    return winners, losers, total, (winners/total*100 if total else 0), (losers/total*100 if total else 0)

ce_trades = trades[trades['OptionType'] == 'CE']
pe_trades = trades[trades['OptionType'] == 'PE']

ce_w, ce_l, ce_t, ce_wp, ce_lp = win_loss(ce_trades)
pe_w, pe_l, pe_t, pe_wp, pe_lp = win_loss(pe_trades)
tot_w, tot_l, tot_t, tot_wp, tot_lp = win_loss(trades)

# 9e. Avg % P&L expiry vs non-expiry
def avg_pnl(df, is_expiry):
    sub = df[df['IsExpiry'] == is_expiry]
    return sub['PnL_Pct'].mean() if len(sub) else 0

avg_ce_exp   = avg_pnl(ce_trades, True);  avg_ce_nexp  = avg_pnl(ce_trades, False)
avg_pe_exp   = avg_pnl(pe_trades, True);  avg_pe_nexp  = avg_pnl(pe_trades, False)
avg_all_exp  = avg_pnl(trades,    True);  avg_all_nexp = avg_pnl(trades,    False)

# 9f. Monthly P&L
daily_pnl['YearMonth']  = pd.to_datetime(daily_pnl['Date']).dt.to_period('M')
monthly_nav             = daily_pnl.groupby('YearMonth')['NAV'].last()
monthly_pnl_pct         = monthly_nav.pct_change() * 100
monthly_pnl_pct.iloc[0] = (monthly_nav.iloc[0] - 100) / 100 * 100

tick("Statistics computed")

# ─────────────────────────────────────────────
# 10. PRINT SUMMARY
# ─────────────────────────────────────────────
print("\n" + "─"*60)
print("  BACKTEST SUMMARY")
print("─"*60)
print(f"  Period          : {trades['Date'].min().date()} → {trades['Date'].max().date()}")
print(f"  Total Trades    : {len(trades)} ({len(trades)//2} days × 2 legs)")
print(f"  Initial Capital : ₹{INIT_CAPITAL:,.0f}")
print(f"  Final Capital   : ₹{final_capital:,.2f}")
print(f"  Net P&L         : ₹{final_capital - INIT_CAPITAL:,.2f}")
print(f"  CAGR            : {cagr:.2f}%")
print(f"  Max Drawdown    : {max_drawdown:.2f}%")
print(f"  Win% (Overall)  : {tot_wp:.1f}%  |  Loss%: {tot_lp:.1f}%")
print(f"  CE Win/Loss     : {ce_w}/{ce_l}  ({ce_wp:.1f}% / {ce_lp:.1f}%)")
print(f"  PE Win/Loss     : {pe_w}/{pe_l}  ({pe_wp:.1f}% / {pe_lp:.1f}%)")
print("─"*60)

# ─────────────────────────────────────────────
# 11. PLOTS
# ─────────────────────────────────────────────
print("\n[10] Generating plots...")

dates_plot = pd.to_datetime(daily_pnl['Date'])

fig, axes = plt.subplots(2, 1, figsize=(14, 8), facecolor='#0d1117')
fig.suptitle('BANKNIFTY Short Strangle Backtest 2023 – Qode Advisors LLP',
             color='white', fontsize=14, fontweight='bold', y=0.98)

# Equity Curve
ax1 = axes[0]
ax1.set_facecolor('#161b22')
ax1.plot(dates_plot, daily_pnl['NAV'], color='#58a6ff', linewidth=1.5, label='NAV')
ax1.fill_between(dates_plot, 100, daily_pnl['NAV'],
                 where=daily_pnl['NAV'] >= 100, alpha=0.25, color='#3fb950')
ax1.fill_between(dates_plot, 100, daily_pnl['NAV'],
                 where=daily_pnl['NAV'] < 100, alpha=0.25, color='#f85149')
ax1.axhline(100, color='#8b949e', linewidth=0.8, linestyle='--')
ax1.set_ylabel('NAV (Base = 100)', color='white')
ax1.set_title('Equity Curve', color='#8b949e', fontsize=11)
ax1.tick_params(colors='#8b949e')
ax1.spines['bottom'].set_color('#30363d');  ax1.spines['left'].set_color('#30363d')
ax1.spines['top'].set_visible(False);       ax1.spines['right'].set_visible(False)
ax1.xaxis.set_major_formatter(mdates.DateFormatter('%b %Y'))
ax1.legend(facecolor='#161b22', edgecolor='#30363d', labelcolor='white')

# Drawdown
ax2 = axes[1]
ax2.set_facecolor('#161b22')
ax2.fill_between(dates_plot, 0, drawdown_series, color='#f85149', alpha=0.7)
ax2.plot(dates_plot, drawdown_series, color='#f85149', linewidth=0.8)
ax2.axhline(max_drawdown, color='#ffa657', linewidth=1, linestyle='--',
            label=f'Max DD: {max_drawdown:.2f}%')
ax2.set_ylabel('Drawdown (%)', color='white')
ax2.set_title('Drawdown from Peak', color='#8b949e', fontsize=11)
ax2.tick_params(colors='#8b949e')
ax2.spines['bottom'].set_color('#30363d');  ax2.spines['left'].set_color('#30363d')
ax2.spines['top'].set_visible(False);       ax2.spines['right'].set_visible(False)
ax2.xaxis.set_major_formatter(mdates.DateFormatter('%b %Y'))
ax2.legend(facecolor='#161b22', edgecolor='#30363d', labelcolor='white')

plt.tight_layout()
os.makedirs('Output', exist_ok=True)
plt.savefig('Output/backtest_charts.png', dpi=150, bbox_inches='tight', facecolor='#0d1117')
plt.close()
tick("Charts saved")

# ─────────────────────────────────────────────
# 12. BUILD EXCEL OUTPUT
# ─────────────────────────────────────────────
print("\n[11] Building Excel workbook...")

wb = Workbook()

# Colour palette
HDR_FILL  = PatternFill('solid', start_color='1F3864')
ALT_FILL  = PatternFill('solid', start_color='EBF3FB')
GRN_FILL  = PatternFill('solid', start_color='C6EFCE')
RED_FILL  = PatternFill('solid', start_color='FFC7CE')
YLW_FILL  = PatternFill('solid', start_color='FFEB9C')
WHT_FILL  = PatternFill('solid', start_color='FFFFFF')
HDR_FONT  = Font(name='Arial', bold=True, color='FFFFFF', size=10)
BODY_FONT = Font(name='Arial', size=9)
BOLD_FONT = Font(name='Arial', bold=True, size=9)
TITLE_FONT= Font(name='Arial', bold=True, size=13, color='1F3864')
thin      = Side(style='thin', color='BDD7EE')
BORDER    = Border(left=thin, right=thin, top=thin, bottom=thin)

def style_header_row(ws, row, cols):
    for col in range(1, cols + 1):
        c = ws.cell(row=row, column=col)
        c.fill      = HDR_FILL
        c.font      = HDR_FONT
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border    = BORDER

def auto_col_width(ws, min_w=8, max_w=30):
    for col in ws.columns:
        w = max(len(str(c.value)) if c.value else 0 for c in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(w + 2, min_w), max_w)

# ════════════════════════════════════════════
# SHEET 1 – GUIDE
# ════════════════════════════════════════════
ws_guide = wb.active
ws_guide.title = 'Guide'
ws_guide.sheet_view.showGridLines = False

guide_content = [
    ("BANKNIFTY SHORT STRANGLE BACKTEST", "title"),
    ("Qode Advisors LLP – Quant Research Analyst Assignment", "subtitle"),
    ("", "blank"),
    ("STRATEGY PARAMETERS", "section"),
    ("Underlying Index",  "key", "BANKNIFTY"),
    ("Strategy",          "key", "Short Strangle (Sell CE + Sell PE)"),
    ("Strike Selection",  "key", "09:20 close price closest to ₹50 for both CE and PE"),
    ("Entry Time",        "key", "09:20 (1-min candle close)"),
    ("Exit Time",         "key", "15:20 (1-min candle close)"),
    ("Stop Loss",         "key", "50% on each leg (checked via High column)"),
    ("Lot Size",          "key", "15"),
    ("Lots per Day",      "key", "1 (no compounding)"),
    ("Expiry Day",        "key", "Wednesday (Week 1 of each month)"),
    ("", "blank"),
    ("WORKSHEET GUIDE", "section"),
    ("Guide (this sheet)", "key", "Assignment documentation and parameter reference"),
    ("Trade Sheet",        "key", "Each row = one leg traded. Contains entry/exit details, P&L, capital"),
    ("Statistics",         "key", "CAGR, Drawdown, Win rates, Monthly P&L, Equity Curve"),
    ("", "blank"),
    ("NOTES ON METHODOLOGY", "section"),
    ("1. The time column in options data ends with ':59' (e.g. 09:20:59). This represents the 1-minute candle closing at 09:20.", "text"),
    ("2. Stop-loss is triggered if the option's intraday High exceeds Entry Price × 1.50 at any point between entry and exit.", "text"),
    ("3. 'Week 1' is defined as days 1–7 of each calendar month.", "text"),
    ("4. All trades are taken every day; Wednesday of Week 1 is treated as expiry day.", "text"),
    ("5. Gross P&L = (Entry Price – Exit Price) × 15 (short sell, so profit when price falls).", "text"),
    ("6. Equity curve uses base NAV = 100 starting with ₹10,00,000 initial capital.", "text"),
    ("7. CAGR is calculated from start date to end date of backtest period.", "text"),
    ("8. BankNifty Close: uses spot CSV where available; approximated from avg ATM strike otherwise.", "text"),
]

ws_guide.column_dimensions['A'].width = 30
ws_guide.column_dimensions['B'].width = 70

r = 1
for item in guide_content:
    if item[1] == "title":
        ws_guide.merge_cells(f'A{r}:C{r}')
        c = ws_guide.cell(r, 1, item[0])
        c.font      = TITLE_FONT
        c.alignment = Alignment(horizontal='left', vertical='center')
        ws_guide.row_dimensions[r].height = 28
    elif item[1] == "subtitle":
        ws_guide.merge_cells(f'A{r}:C{r}')
        c = ws_guide.cell(r, 1, item[0])
        c.font = Font(name='Arial', size=10, color='4472C4', italic=True)
    elif item[1] == "section":
        ws_guide.merge_cells(f'A{r}:C{r}')
        c = ws_guide.cell(r, 1, item[0])
        c.font      = Font(name='Arial', bold=True, size=10, color='1F3864')
        c.fill      = PatternFill('solid', start_color='D9E1F2')
        c.alignment = Alignment(horizontal='left', indent=1)
        ws_guide.row_dimensions[r].height = 18
    elif item[1] == "key":
        c1 = ws_guide.cell(r, 1, item[0])
        c1.font      = BOLD_FONT
        c1.alignment = Alignment(horizontal='left', indent=2)
        c2 = ws_guide.cell(r, 2, item[2] if len(item) > 2 else "")
        c2.font = BODY_FONT
    elif item[1] == "text":
        ws_guide.merge_cells(f'A{r}:C{r}')
        c = ws_guide.cell(r, 1, item[0])
        c.font      = BODY_FONT
        c.alignment = Alignment(wrap_text=True, indent=2)
        ws_guide.row_dimensions[r].height = 30
    r += 1

# ════════════════════════════════════════════
# SHEET 2 – TRADE SHEET
# ════════════════════════════════════════════
ws_ts = wb.create_sheet('Trade Sheet')
ws_ts.sheet_view.showGridLines = False
ws_ts.freeze_panes = 'A2'

ts_cols = [
    'Ticker', 'Option_Type', 'Entry_Date', 'Entry_Time', 'Entry_Price',
    'Exit_Date', 'Exit_Time', 'Exit_Price', 'BankNifty_Close',
    'LotSize', 'Quantity', 'Entry_Value', 'Exit_Value',
    'Gross_PnL', 'PnL%', 'Cumulative_PnL', 'Available_Capital',
    'SL_Hit', 'Is_Expiry'
]

ts_data = pd.DataFrame({
    'Ticker':            trades['Ticker'],
    'Option_Type':       trades['OptionType'],
    'Entry_Date':        trades['Date'].dt.strftime('%d-%b-%Y'),
    'Entry_Time':        trades['EntryTime'],
    'Entry_Price':       trades['EntryPrice'].round(2),
    'Exit_Date':         trades['Date'].dt.strftime('%d-%b-%Y'),
    'Exit_Time':         trades['ExitTime'],
    'Exit_Price':        trades['ExitPrice'].round(2),
    'BankNifty_Close':   trades['BankNifty_Close'].round(2),
    'LotSize':           trades['LotSize'],
    'Quantity':          trades['Quantity'],
    'Entry_Value':       trades['EntryValue'].round(2),
    'Exit_Value':        trades['ExitValue'].round(2),
    'Gross_PnL':         trades['GrossPnL'].round(2),
    'PnL%':              trades['PnL_Pct'].round(2),
    'Cumulative_PnL':    trades['CumPnL'].round(2),
    'Available_Capital': trades['AvailableCapital'].round(2),
    'SL_Hit':            trades['SL_Hit'].map({True: 'YES', False: 'NO'}),
    'Is_Expiry':         trades['IsExpiry'].map({True: 'YES', False: 'NO'}),
})

for ci, col in enumerate(ts_cols, 1):
    ws_ts.cell(1, ci, col.replace('_', ' '))
style_header_row(ws_ts, 1, len(ts_cols))
ws_ts.row_dimensions[1].height = 30

for ri, row in ts_data.iterrows():
    excel_row = ri + 2
    for ci, col in enumerate(ts_cols, 1):
        c           = ws_ts.cell(excel_row, ci, row[col])
        c.font      = BODY_FONT
        c.border    = BORDER
        c.alignment = Alignment(horizontal='center', vertical='center')
        if ri % 2 == 0:
            c.fill = ALT_FILL

    pnl_col  = ts_cols.index('Gross_PnL') + 1
    pnl_cell = ws_ts.cell(excel_row, pnl_col)
    if row['Gross_PnL'] > 0:
        pnl_cell.fill = GRN_FILL
    elif row['Gross_PnL'] < 0:
        pnl_cell.fill = RED_FILL

    sl_col  = ts_cols.index('SL_Hit') + 1
    sl_cell = ws_ts.cell(excel_row, sl_col)
    if row['SL_Hit'] == 'YES':
        sl_cell.fill = RED_FILL

money_cols = ['Entry_Price', 'Exit_Price', 'BankNifty_Close', 'Entry_Value',
              'Exit_Value', 'Gross_PnL', 'Cumulative_PnL', 'Available_Capital']
pct_cols = ['PnL%']
for ri in range(2, len(ts_data) + 2):
    for col_name in money_cols:
        ci = ts_cols.index(col_name) + 1
        ws_ts.cell(ri, ci).number_format = '₹#,##0.00'
    for col_name in pct_cols:
        ci = ts_cols.index(col_name) + 1
        ws_ts.cell(ri, ci).number_format = '0.00"%"'

auto_col_width(ws_ts)

# ════════════════════════════════════════════
# SHEET 3 – STATISTICS
# ════════════════════════════════════════════
ws_stat = wb.create_sheet('Statistics')
ws_stat.sheet_view.showGridLines = False
ws_stat.column_dimensions['A'].width = 36
ws_stat.column_dimensions['B'].width = 20
ws_stat.column_dimensions['C'].width = 20
ws_stat.column_dimensions['D'].width = 20

def stat_section_header(ws, row, text):
    ws.merge_cells(f'A{row}:D{row}')
    c           = ws.cell(row, 1, text)
    c.font      = Font(name='Arial', bold=True, size=10, color='FFFFFF')
    c.fill      = PatternFill('solid', start_color='2E4057')
    c.alignment = Alignment(horizontal='left', indent=1, vertical='center')
    ws.row_dimensions[row].height = 20
    return row + 1

def stat_row(ws, row, label, *vals, bold=False, green=False, red=False):
    c        = ws.cell(row, 1, label)
    c.font   = BOLD_FONT if bold else BODY_FONT
    c.border = BORDER
    for ci, v in enumerate(vals, 2):
        cell           = ws.cell(row, ci, v)
        cell.font      = BOLD_FONT if bold else BODY_FONT
        cell.border    = BORDER
        cell.alignment = Alignment(horizontal='center')
        if green: cell.fill = GRN_FILL
        if red:   cell.fill = RED_FILL
    return row + 1

r = 1
ws_stat.merge_cells('A1:D1')
c           = ws_stat.cell(1, 1, 'BANKNIFTY Short Strangle – Statistical Summary')
c.font      = TITLE_FONT
c.alignment = Alignment(horizontal='left', vertical='center')
ws_stat.row_dimensions[1].height = 28
r = 2

ws_stat.cell(r, 1, f'Period: {trades["Date"].min().date()} to {trades["Date"].max().date()}')
ws_stat.cell(r, 1).font = Font(name='Arial', size=9, italic=True, color='595959')
r += 2

r = stat_section_header(ws_stat, r, '📊 Overall Performance')
r = stat_row(ws_stat, r, 'Initial Capital',      f'₹{INIT_CAPITAL:,.0f}')
r = stat_row(ws_stat, r, 'Final Capital',         f'₹{final_capital:,.2f}',
             bold=True, green=(final_capital >= INIT_CAPITAL))
r = stat_row(ws_stat, r, 'Net P&L',
             f'₹{final_capital - INIT_CAPITAL:,.2f}', bold=True,
             green=(final_capital >= INIT_CAPITAL), red=(final_capital < INIT_CAPITAL))
r = stat_row(ws_stat, r, 'CAGR (%)',             f'{cagr:.2f}%',
             bold=True, green=(cagr >= 0), red=(cagr < 0))
r = stat_row(ws_stat, r, 'Max Drawdown (%)',     f'{max_drawdown:.2f}%', bold=True, red=True)
r = stat_row(ws_stat, r, 'Total Trading Days',   len(daily_pnl))
r = stat_row(ws_stat, r, 'Total Trades (Legs)',  len(trades))
r += 1

r = stat_section_header(ws_stat, r, '🏆 Win / Loss Analysis')
for ci, lbl in enumerate(['CE', 'PE', 'Combined'], 2):
    ws_stat.cell(r, ci).value     = lbl
    ws_stat.cell(r, ci).font      = BOLD_FONT
    ws_stat.cell(r, ci).alignment = Alignment(horizontal='center')
    ws_stat.cell(r, ci).fill      = PatternFill('solid', start_color='D9E1F2')
    ws_stat.cell(r, ci).border    = BORDER
r += 1
r = stat_row(ws_stat, r, 'Total Trades',  ce_t, pe_t, tot_t)
r = stat_row(ws_stat, r, 'Winners',       ce_w, pe_w, tot_w, green=True)
r = stat_row(ws_stat, r, 'Losers',        ce_l, pe_l, tot_l, red=True)
r = stat_row(ws_stat, r, 'Win Rate (%)',  f'{ce_wp:.1f}%', f'{pe_wp:.1f}%', f'{tot_wp:.1f}%', green=True)
r = stat_row(ws_stat, r, 'Loss Rate (%)', f'{ce_lp:.1f}%', f'{pe_lp:.1f}%', f'{tot_lp:.1f}%', red=True)
r += 1

r = stat_section_header(ws_stat, r, '📈 Average % P&L (Expiry vs Non-Expiry)')
for ci, lbl in enumerate(['CE', 'PE', 'Combined'], 2):
    ws_stat.cell(r, ci).value     = lbl
    ws_stat.cell(r, ci).font      = BOLD_FONT
    ws_stat.cell(r, ci).alignment = Alignment(horizontal='center')
    ws_stat.cell(r, ci).fill      = PatternFill('solid', start_color='D9E1F2')
    ws_stat.cell(r, ci).border    = BORDER
r += 1
r = stat_row(ws_stat, r, 'Avg % P&L – Expiry Days',
             f'{avg_ce_exp:.2f}%', f'{avg_pe_exp:.2f}%', f'{avg_all_exp:.2f}%')
r = stat_row(ws_stat, r, 'Avg % P&L – Non-Expiry Days',
             f'{avg_ce_nexp:.2f}%', f'{avg_pe_nexp:.2f}%', f'{avg_all_nexp:.2f}%')
r += 1

r = stat_section_header(ws_stat, r, '📅 Monthly P&L (% from NAV)')
for ci, lbl in enumerate(['Month', 'NAV End', 'Monthly P&L %'], 1):
    ws_stat.cell(r, ci).value     = lbl
    ws_stat.cell(r, ci).font      = BOLD_FONT
    ws_stat.cell(r, ci).fill      = PatternFill('solid', start_color='D9E1F2')
    ws_stat.cell(r, ci).border    = BORDER
    ws_stat.cell(r, ci).alignment = Alignment(horizontal='center')
r += 1
for period, nav_end in monthly_nav.items():
    mpct = monthly_pnl_pct.get(period, 0)
    ws_stat.cell(r, 1, str(period)).font  = BODY_FONT
    ws_stat.cell(r, 2, round(nav_end, 2)).font = BODY_FONT
    ws_stat.cell(r, 3, f'{mpct:.2f}%').font   = BODY_FONT
    for ci in range(1, 4):
        ws_stat.cell(r, ci).border    = BORDER
        ws_stat.cell(r, ci).alignment = Alignment(horizontal='center')
    ws_stat.cell(r, 3).fill = GRN_FILL if mpct >= 0 else RED_FILL
    r += 1
r += 1

r = stat_section_header(ws_stat, r, '📉 Equity Curve (Daily NAV)')
for ci, lbl in enumerate(['Date', 'NAV', 'Daily P&L (₹)', 'Drawdown (%)'], 1):
    ws_stat.cell(r, ci).value     = lbl
    ws_stat.cell(r, ci).font      = BOLD_FONT
    ws_stat.cell(r, ci).fill      = PatternFill('solid', start_color='D9E1F2')
    ws_stat.cell(r, ci).border    = BORDER
    ws_stat.cell(r, ci).alignment = Alignment(horizontal='center')
r += 1
nav_start_row = r
for i, row_dp in daily_pnl.iterrows():
    ws_stat.cell(r, 1, str(row_dp['Date'])).font       = BODY_FONT
    ws_stat.cell(r, 2, round(row_dp['NAV'], 4)).font   = BODY_FONT
    ws_stat.cell(r, 3, round(row_dp['DailyPnL'], 2)).font = BODY_FONT
    ws_stat.cell(r, 4, round(drawdown_series[i], 4)).font = BODY_FONT
    for ci in range(1, 5):
        ws_stat.cell(r, ci).border    = BORDER
        ws_stat.cell(r, ci).alignment = Alignment(horizontal='center')
    ws_stat.cell(r, 3).fill = GRN_FILL if row_dp['DailyPnL'] >= 0 else RED_FILL
    r += 1

# Embed chart image
from openpyxl.drawing.image import Image as XLImage
img        = XLImage('Output/backtest_charts.png')
img.width  = 840
img.height = 480
ws_stat.add_image(img, f'F{nav_start_row}')

tick("Excel workbook built")

# ─────────────────────────────────────────────
# 13. SAVE FILES
# ─────────────────────────────────────────────
print("\n[12] Saving files...")
excel_path = 'Output/BANKNIFTY_Strangle_Backtest.xlsx'
wb.save(excel_path)
tick("Excel saved")

# ─────────────────────────────────────────────
# 14. FINAL TIMING REPORT
# ─────────────────────────────────────────────
total_time = time.time() - t_start
print("\n" + "="*60)
print("  TIMING BREAKDOWN")
print("="*60)
for step, t in steps.items():
    print(f"  {step:<35} {t:>6.2f}s")
print(f"  {'TOTAL':<35} {total_time:>6.2f}s")
print("="*60)
print(f"\n  ✅ Output saved to: {excel_path}\n")