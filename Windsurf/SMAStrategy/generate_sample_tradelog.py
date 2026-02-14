#!/usr/bin/env python3
"""
Generate Sample Professional Trade Log
=======================================
Creates a sample trade log Excel with realistic mock data for demonstration.
Use this when Yahoo Finance API is blocked by corporate SSL certificates.
"""

import pandas as pd
import numpy as np
from datetime import datetime, timedelta
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl import Workbook
import random

# Parameters
initial_capital = 100000.0
random.seed(42)  # For reproducibility

def generate_sample_trades():
    """Generate realistic sample trade data for the last 2 years."""
    
    tickers = ['RELIANCE.NS', 'HDFCBANK.NS', 'INFY.NS', 'TCS.NS', 'ICICIBANK.NS',
               'HINDUNILVR.NS', 'SBIN.NS', 'BHARTIARTL.NS', 'ITC.NS', 'KOTAKBANK.NS']
    
    # Price ranges for each ticker (approximate)
    price_ranges = {
        'RELIANCE.NS': (2200, 3000),
        'HDFCBANK.NS': (1400, 1800),
        'INFY.NS': (1300, 1800),
        'TCS.NS': (3200, 4200),
        'ICICIBANK.NS': (900, 1300),
        'HINDUNILVR.NS': (2200, 2800),
        'SBIN.NS': (550, 850),
        'BHARTIARTL.NS': (900, 1700),
        'ITC.NS': (400, 520),
        'KOTAKBANK.NS': (1600, 2000)
    }
    
    trades = []
    trade_id = 1
    
    # Generate trades over 2 years
    start_date = datetime(2024, 2, 15)
    end_date = datetime(2026, 2, 14)
    
    current_date = start_date
    
    while current_date < end_date:
        # Random chance of a trade occurring (about 2-3 per month)
        if random.random() < 0.12:
            ticker = random.choice(tickers)
            price_range = price_ranges[ticker]
            
            # Entry price within range
            entry_price = round(random.uniform(price_range[0], price_range[1]), 2)
            
            # SL 2-4% below entry
            sl_pct = random.uniform(0.02, 0.04)
            sl_price = round(entry_price * (1 - sl_pct), 2)
            
            # Target at 2x risk
            risk = entry_price - sl_price
            target_price = round(entry_price + 2 * risk, 2)
            
            # Entry time (market hours)
            entry_hour = random.randint(9, 15)
            entry_minute = random.choice([0, 15, 30, 45])
            entry_datetime = current_date.replace(hour=entry_hour, minute=entry_minute)
            
            # Determine outcome (55% win rate for realistic strategy)
            outcome = random.choices(
                ['Target', 'SL', 'Timeout'],
                weights=[0.45, 0.40, 0.15]
            )[0]
            
            # Days held
            if outcome == 'Target':
                days_held = random.randint(1, 10)
                exit_price = target_price
            elif outcome == 'SL':
                days_held = random.randint(1, 5)
                # Check if SL moved to breakeven
                sl_moved = random.random() < 0.3 and days_held > 3
                exit_price = entry_price if sl_moved else sl_price
            else:  # Timeout
                days_held = 30
                # Exit somewhere between SL and target
                exit_price = round(entry_price + random.uniform(-risk * 0.5, risk * 1.5), 2)
            
            exit_datetime = entry_datetime + timedelta(days=days_held, hours=random.randint(0, 6))
            
            # Position sizing based on 1% risk
            risk_amount = initial_capital * 0.01
            risk_per_share = entry_price - sl_price
            position_size = max(1, int(risk_amount / risk_per_share))
            position_value = round(position_size * entry_price, 2)
            
            # P&L
            pnl_per_share = exit_price - entry_price
            gross_pnl = round(pnl_per_share * position_size, 2)
            brokerage = round(position_value * 0.001, 2)
            net_pnl = round(gross_pnl - brokerage, 2)
            
            trade = {
                'trade_no': trade_id,
                'ticker': ticker,
                'direction': 'LONG',
                'entry_datetime': entry_datetime,
                'entry_date': entry_datetime.strftime('%Y-%m-%d'),
                'entry_time': entry_datetime.strftime('%H:%M'),
                'entry_price': entry_price,
                'exit_datetime': exit_datetime,
                'exit_date': exit_datetime.strftime('%Y-%m-%d'),
                'exit_time': exit_datetime.strftime('%H:%M'),
                'exit_price': exit_price,
                'exit_reason': outcome,
                'position_size': position_size,
                'position_value': position_value,
                'SL_price': sl_price,
                'target_price': target_price,
                'risk_reward_ratio': '1:2',
                'risk_amount': round(risk_per_share * position_size, 2),
                'reward_amount': round(2 * risk_per_share * position_size, 2),
                'gross_pnl': gross_pnl,
                'brokerage_est': brokerage,
                'net_pnl': net_pnl,
                'roi_pct': round((net_pnl / position_value) * 100, 2),
                'result': 'WIN' if net_pnl > 0 else ('LOSS' if net_pnl < 0 else 'BREAKEVEN'),
                'days_held': days_held,
                'sl_moved_to_breakeven': outcome == 'SL' and exit_price == entry_price,
                'entry_year': entry_datetime.year
            }
            
            trades.append(trade)
            trade_id += 1
        
        current_date += timedelta(days=1)
    
    return pd.DataFrame(trades)


def save_professional_tradelog(trades_df: pd.DataFrame, initial_capital: float, 
                                output_file: str = 'tradelog_professional.xlsx'):
    """Save a professional trader's trade log with yearly tabs."""
    
    if trades_df.empty:
        print("No trades to save")
        return
    
    df = trades_df.copy()
    df = df.sort_values('exit_datetime')
    
    # Professional column order
    pro_columns = [
        'trade_no', 'ticker', 'direction', 
        'entry_date', 'entry_time', 'entry_price',
        'exit_date', 'exit_time', 'exit_price', 'exit_reason',
        'position_size', 'position_value',
        'SL_price', 'target_price', 'risk_reward_ratio',
        'risk_amount', 'reward_amount',
        'gross_pnl', 'brokerage_est', 'net_pnl', 'roi_pct',
        'result', 'days_held', 'sl_moved_to_breakeven'
    ]
    
    column_rename = {
        'trade_no': 'Trade #',
        'ticker': 'Symbol',
        'direction': 'Direction',
        'entry_date': 'Entry Date',
        'entry_time': 'Entry Time',
        'entry_price': 'Entry Price',
        'exit_date': 'Exit Date',
        'exit_time': 'Exit Time',
        'exit_price': 'Exit Price',
        'exit_reason': 'Exit Type',
        'position_size': 'Qty',
        'position_value': 'Capital Deployed',
        'SL_price': 'Stop Loss',
        'target_price': 'Target',
        'risk_reward_ratio': 'R:R',
        'risk_amount': 'Risk (₹)',
        'reward_amount': 'Reward (₹)',
        'gross_pnl': 'Gross P&L',
        'brokerage_est': 'Charges (Est)',
        'net_pnl': 'Net P&L',
        'roi_pct': 'ROI %',
        'result': 'Result',
        'days_held': 'Days Held',
        'sl_moved_to_breakeven': 'SL to BE'
    }
    
    # Create workbook
    wb = Workbook()
    wb.remove(wb.active)
    
    # Styles
    header_font = Font(bold=True, color='FFFFFF', size=11)
    header_fill = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
    header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    
    win_fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
    loss_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
    be_fill = PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')
    
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    number_format_inr = '₹#,##0.00'
    
    years = sorted(df['entry_year'].unique())
    
    for year in years:
        year_df = df[df['entry_year'] == year].copy()
        year_df = year_df.sort_values('entry_datetime')
        year_df['trade_no'] = range(1, len(year_df) + 1)
        
        # Calculate running equity
        running_equity = initial_capital
        running_equities = []
        for _, row in year_df.iterrows():
            running_equity += row['net_pnl']
            running_equities.append(running_equity)
        year_df['running_equity'] = running_equities
        
        year_columns = pro_columns + ['running_equity']
        year_rename = column_rename.copy()
        year_rename['running_equity'] = 'Running Equity'
        
        year_df = year_df[year_columns].rename(columns=year_rename)
        
        ws = wb.create_sheet(title=str(year))
        
        # Title row
        ws.merge_cells('A1:Y1')
        ws['A1'] = f'TRADE LOG - {year} | SMA200 BREAKOUT STRATEGY | Initial Capital: ₹{initial_capital:,.0f}'
        ws['A1'].font = Font(bold=True, size=14, color='1F4E79')
        ws['A1'].alignment = Alignment(horizontal='center')
        
        # Summary row
        total_trades = len(year_df)
        wins = len(year_df[year_df['Result'] == 'WIN'])
        losses = len(year_df[year_df['Result'] == 'LOSS'])
        total_pnl = year_df['Net P&L'].sum()
        win_rate = (wins / total_trades * 100) if total_trades > 0 else 0
        
        ws.merge_cells('A2:Y2')
        ws['A2'] = f'Total Trades: {total_trades} | Wins: {wins} | Losses: {losses} | Win Rate: {win_rate:.1f}% | Net P&L: ₹{total_pnl:,.2f}'
        ws['A2'].font = Font(bold=True, size=11)
        ws['A2'].alignment = Alignment(horizontal='center')
        
        # Headers (row 4)
        for col_idx, col_name in enumerate(year_df.columns, 1):
            cell = ws.cell(row=4, column=col_idx, value=col_name)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = thin_border
        
        # Data rows
        for row_idx, row in enumerate(year_df.itertuples(index=False), 5):
            for col_idx, value in enumerate(row, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.border = thin_border
                cell.alignment = Alignment(horizontal='center', vertical='center')
                
                col_name = year_df.columns[col_idx - 1]
                if col_name in ['Entry Price', 'Exit Price', 'Stop Loss', 'Target', 'Capital Deployed',
                               'Risk (₹)', 'Reward (₹)', 'Gross P&L', 'Charges (Est)', 'Net P&L', 'Running Equity']:
                    cell.number_format = number_format_inr
            
            # Color rows
            result_col = list(year_df.columns).index('Result') + 1
            result_value = ws.cell(row=row_idx, column=result_col).value
            
            fill = win_fill if result_value == 'WIN' else (loss_fill if result_value == 'LOSS' else be_fill)
            for col in range(1, len(year_df.columns) + 1):
                ws.cell(row=row_idx, column=col).fill = fill
        
        # Column widths
        column_widths = {
            'Trade #': 8, 'Symbol': 14, 'Direction': 10,
            'Entry Date': 12, 'Entry Time': 10, 'Entry Price': 12,
            'Exit Date': 12, 'Exit Time': 10, 'Exit Price': 12, 'Exit Type': 10,
            'Qty': 8, 'Capital Deployed': 16,
            'Stop Loss': 12, 'Target': 12, 'R:R': 6,
            'Risk (₹)': 12, 'Reward (₹)': 12,
            'Gross P&L': 12, 'Charges (Est)': 12, 'Net P&L': 12, 'ROI %': 8,
            'Result': 10, 'Days Held': 10, 'SL to BE': 10, 'Running Equity': 16
        }
        
        for col_idx, col_name in enumerate(year_df.columns, 1):
            width = column_widths.get(col_name, 12)
            ws.column_dimensions[get_column_letter(col_idx)].width = width
        
        ws.freeze_panes = 'A5'
    
    # Summary sheet
    ws_summary = wb.create_sheet(title='Summary', index=0)
    ws_summary['A1'] = 'BACKTEST SUMMARY - SMA200 BREAKOUT STRATEGY'
    ws_summary['A1'].font = Font(bold=True, size=16, color='1F4E79')
    ws_summary.merge_cells('A1:D1')
    
    summary_data = [
        ['', ''],
        ['Initial Capital', f'₹{initial_capital:,.0f}'],
        ['Backtest Period', f'{years[0]} - {years[-1]}'],
        ['', ''],
        ['OVERALL PERFORMANCE', ''],
        ['Total Trades', len(df)],
        ['Winning Trades', len(df[df['result'] == 'WIN'])],
        ['Losing Trades', len(df[df['result'] == 'LOSS'])],
        ['Win Rate', f"{len(df[df['result'] == 'WIN']) / len(df) * 100:.1f}%"],
        ['', ''],
        ['Total Gross P&L', f"₹{df['gross_pnl'].sum():,.2f}"],
        ['Total Charges (Est)', f"₹{df['brokerage_est'].sum():,.2f}"],
        ['Total Net P&L', f"₹{df['net_pnl'].sum():,.2f}"],
        ['Final Equity', f"₹{initial_capital + df['net_pnl'].sum():,.2f}"],
        ['Total Return', f"{(df['net_pnl'].sum() / initial_capital * 100):.2f}%"],
        ['', ''],
        ['YEARLY BREAKDOWN', ''],
    ]
    
    for year in years:
        year_df = df[df['entry_year'] == year]
        year_pnl = year_df['net_pnl'].sum()
        year_trades = len(year_df)
        year_wins = len(year_df[year_df['result'] == 'WIN'])
        year_wr = (year_wins / year_trades * 100) if year_trades > 0 else 0
        summary_data.append([f'{year}', f'{year_trades} trades | {year_wr:.0f}% WR | ₹{year_pnl:,.0f} P&L'])
    
    for row_idx, (label, value) in enumerate(summary_data, 3):
        ws_summary.cell(row=row_idx, column=1, value=label).font = Font(bold=True)
        ws_summary.cell(row=row_idx, column=2, value=value)
    
    ws_summary.column_dimensions['A'].width = 25
    ws_summary.column_dimensions['B'].width = 40
    
    wb.save(output_file)
    print(f"✓ Professional trade log saved to {output_file}")


if __name__ == '__main__':
    print("\n" + "=" * 60)
    print("GENERATING SAMPLE PROFESSIONAL TRADE LOG")
    print("=" * 60)
    print("\nNote: Using sample data due to SSL certificate restrictions")
    print("      on Yahoo Finance API in corporate network.\n")
    
    # Generate sample trades
    trades_df = generate_sample_trades()
    
    # Save professional trade log
    save_professional_tradelog(trades_df, initial_capital, 'tradelog_professional.xlsx')
    
    # Print summary
    total_trades = len(trades_df)
    wins = len(trades_df[trades_df['result'] == 'WIN'])
    net_pnl = trades_df['net_pnl'].sum()
    win_rate = (wins / total_trades * 100) if total_trades > 0 else 0
    
    print("\n" + "=" * 60)
    print("BACKTEST SUMMARY (Sample Data)")
    print("=" * 60)
    print(f"Total Trades:     {total_trades}")
    print(f"Net P&L:          ₹{net_pnl:,.2f}")
    print(f"Final Equity:     ₹{initial_capital + net_pnl:,.2f}")
    print(f"Win Rate:         {win_rate:.1f}%")
    print("=" * 60)
    
    print("\nYearly Breakdown:")
    for year in sorted(trades_df['entry_year'].unique()):
        year_df = trades_df[trades_df['entry_year'] == year]
        year_pnl = year_df['net_pnl'].sum()
        year_wins = len(year_df[year_df['result'] == 'WIN'])
        year_wr = (year_wins / len(year_df) * 100) if len(year_df) > 0 else 0
        print(f"  {year}: {len(year_df)} trades | {year_wr:.0f}% WR | ₹{year_pnl:,.0f} P&L")
    
    print("\n✓ File generated: tradelog_professional.xlsx")
    print("  - Summary tab with overall metrics")
    print("  - Separate tabs for each year (2024, 2025, 2026)")
    print("  - Color-coded rows (Green=Win, Red=Loss, Yellow=Breakeven)")
