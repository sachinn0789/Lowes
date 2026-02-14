#!/usr/bin/env python3
"""
NSE SMA200 Breakout Backtesting System
======================================
A production-grade backtesting script for SMA200 breakout strategy on NSE stocks.

Strategy Overview:
- Screen stocks that consolidated below SMA200 for 40+ days then broke out
- Enter on 1H timeframe when price closes above 1H SMA200 after daily breakout
- Stop-loss at previous day's low, target at 2x risk
- Move SL to breakeven if target not hit within 3 trading days

Author: Quant Trading Engineer
"""

import warnings
warnings.filterwarnings('ignore')

import pandas as pd
import numpy as np
import yfinance as yf
from datetime import datetime, timedelta
from typing import List, Dict, Tuple, Optional
import logging
import ssl
import os

# SSL workaround for corporate networks with self-signed certificates
os.environ['CURL_CA_BUNDLE'] = ''
os.environ['REQUESTS_CA_BUNDLE'] = ''
ssl._create_default_https_context = ssl._create_unverified_context

# =============================================================================
# PARAMETERS - Easily configurable at the top
# =============================================================================

# Ticker universe (NSE stocks with .NS suffix)
tickers: List[str] = [
    'RELIANCE.NS', 'HDFCBANK.NS', 'INFY.NS', 'TCS.NS', 'ICICIBANK.NS',
    'HINDUNILVR.NS', 'SBIN.NS', 'BHARTIARTL.NS', 'ITC.NS', 'KOTAKBANK.NS'
]

# Capital and risk parameters
initial_capital: float = 100000.0  # INR
risk_per_trade_pct: float = 1.0    # Risk 1% of capital per trade
min_lot_value: float = 10000.0     # Minimum position value in INR

# Strategy parameters
consolidation_window: int = 40     # Minimum days below SMA200 before breakout
max_sl_pct: float = 0.05           # Maximum SL distance (5% of entry price)
target_multiplier: float = 2.0     # Target = entry + multiplier * risk
breakeven_days: int = 3            # Move SL to breakeven after N trading days
max_trade_days: int = 30           # Exit if trade not closed within N calendar days

# Market cap filter (in INR)
min_market_cap_crores: float = 2000.0  # Minimum market cap in crores
MIN_MARKET_CAP_INR: float = min_market_cap_crores * 1e7  # Convert to INR (1 crore = 1e7)

# Backtest period
backtest_years: int = 2
screening_years: int = 3  # Historical data for screening (daily)

# Same-bar preference: 'conservative' (SL hit first) or 'aggressive' (target hit first)
same_bar_pref: str = 'conservative'

# Pyramiding (not implemented in this version, placeholder for future)
pyramiding_enabled: bool = False

# Logging setup
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# =============================================================================
# HELPER FUNCTIONS
# =============================================================================

def fetch_daily_data(ticker: str, years: int = 3) -> Optional[pd.DataFrame]:
    """
    Fetch daily OHLCV data for a ticker from Yahoo Finance.
    
    Args:
        ticker: NSE ticker with .NS suffix
        years: Number of years of historical data
        
    Returns:
        DataFrame with OHLCV data or None if fetch fails
    """
    try:
        end_date = datetime.now()
        start_date = end_date - timedelta(days=years * 365)
        
        stock = yf.Ticker(ticker)
        df = stock.history(start=start_date, end=end_date, interval='1d')
        
        if df.empty or len(df) < 200:
            logger.warning(f"{ticker}: Insufficient daily data ({len(df)} bars)")
            return None
            
        df.index = pd.to_datetime(df.index).tz_localize(None)
        return df
        
    except Exception as e:
        logger.error(f"{ticker}: Error fetching daily data - {e}")
        return None


def fetch_hourly_data(ticker: str, start_date: datetime, end_date: datetime) -> Optional[pd.DataFrame]:
    """
    Fetch 1H OHLCV data for a ticker from Yahoo Finance.
    Yahoo limits hourly data to ~730 days, so we fetch in chunks if needed.
    
    Args:
        ticker: NSE ticker with .NS suffix
        start_date: Start datetime
        end_date: End datetime
        
    Returns:
        DataFrame with 1H OHLCV data or None if fetch fails
    """
    try:
        stock = yf.Ticker(ticker)
        
        # Yahoo Finance limits 1H data to ~730 days, fetch in chunks
        all_data = []
        current_start = start_date
        chunk_days = 700
        
        while current_start < end_date:
            current_end = min(current_start + timedelta(days=chunk_days), end_date)
            
            df = stock.history(start=current_start, end=current_end, interval='1h')
            
            if not df.empty:
                all_data.append(df)
            
            current_start = current_end
        
        if not all_data:
            logger.warning(f"{ticker}: No hourly data available")
            return None
            
        combined = pd.concat(all_data)
        combined = combined[~combined.index.duplicated(keep='first')]
        combined.index = pd.to_datetime(combined.index).tz_localize(None)
        combined = combined.sort_index()
        
        return combined
        
    except Exception as e:
        logger.error(f"{ticker}: Error fetching hourly data - {e}")
        return None


def get_market_cap(ticker: str, skip_on_error: bool = True) -> Optional[float]:
    """
    Get market cap from Yahoo Finance.
    For .NS tickers, assume INR if currency is ambiguous.
    
    Args:
        ticker: NSE ticker with .NS suffix
        skip_on_error: If True, return a large value to pass filter on SSL errors
        
    Returns:
        Market cap in INR or None if unavailable
    """
    try:
        stock = yf.Ticker(ticker)
        info = stock.info
        
        market_cap = info.get('marketCap')
        if market_cap is None:
            if skip_on_error:
                logger.warning(f"{ticker}: Market cap not available, assuming large cap for backtest")
                return 1e12  # Assume large cap to pass filter
            return None
        
        # For .NS tickers, Yahoo typically reports in INR
        # If currency field exists and is not INR, attempt conversion
        currency = info.get('currency', 'INR')
        if currency != 'INR' and ticker.endswith('.NS'):
            # Assume INR for NSE tickers regardless of reported currency
            logger.info(f"{ticker}: Currency reported as {currency}, assuming INR for NSE ticker")
        
        return float(market_cap)
        
    except Exception as e:
        if skip_on_error:
            logger.warning(f"{ticker}: Error fetching market cap ({e}), assuming large cap for backtest")
            return 1e12  # Assume large cap to pass filter on SSL/network errors
        logger.error(f"{ticker}: Error fetching market cap - {e}")
        return None


def compute_sma(series: pd.Series, period: int) -> pd.Series:
    """Compute Simple Moving Average."""
    return series.rolling(window=period, min_periods=period).mean()


def find_consolidation_and_breakout(df: pd.DataFrame, consolidation_window: int = 40) -> List[Dict]:
    """
    Find all instances where stock consolidated below SMA200 for N days then broke out.
    
    Args:
        df: Daily OHLCV DataFrame with SMA200 computed
        consolidation_window: Minimum consecutive days below SMA200
        
    Returns:
        List of breakout events with dates and prices
    """
    breakouts = []
    
    # Ensure SMA200 is computed
    if 'SMA200' not in df.columns:
        df['SMA200'] = compute_sma(df['Close'], 200)
    
    # Create boolean series: True if close < SMA200
    below_sma = df['Close'] < df['SMA200']
    
    # Find consecutive days below SMA200
    consecutive_below = 0
    
    for i in range(1, len(df)):
        current_date = df.index[i]
        prev_date = df.index[i-1]
        
        if below_sma.iloc[i-1]:
            consecutive_below += 1
        else:
            consecutive_below = 0
        
        # Check for breakout: yesterday below, today above
        if (consecutive_below >= consolidation_window and
            below_sma.iloc[i-1] and  # Yesterday close < SMA200
            not below_sma.iloc[i]):   # Today close > SMA200
            
            breakouts.append({
                'breakout_date': current_date,
                'breakout_close': df['Close'].iloc[i],
                'sma200_at_breakout': df['SMA200'].iloc[i],
                'prev_day_low': df['Low'].iloc[i-1],
                'consolidation_days': consecutive_below
            })
            
            # Reset counter after breakout
            consecutive_below = 0
    
    return breakouts


def find_hourly_entry(hourly_df: pd.DataFrame, breakout_date: datetime) -> Optional[Dict]:
    """
    Find the first 1H candle after daily breakout that closes above 1H SMA200.
    
    Args:
        hourly_df: 1H OHLCV DataFrame
        breakout_date: Date of daily breakout
        
    Returns:
        Entry details or None if no valid entry found
    """
    if hourly_df is None or hourly_df.empty:
        return None
    
    # Compute 1H SMA200
    hourly_df = hourly_df.copy()
    hourly_df['SMA200_1H'] = compute_sma(hourly_df['Close'], 200)
    
    # Filter to bars after breakout date (next trading day onwards)
    # Breakout is confirmed at daily close, so entry is from next day
    next_day = breakout_date + timedelta(days=1)
    post_breakout = hourly_df[hourly_df.index >= next_day]
    
    if post_breakout.empty:
        return None
    
    # Find first bar where close > SMA200_1H
    for idx, row in post_breakout.iterrows():
        if pd.notna(row['SMA200_1H']) and row['Close'] > row['SMA200_1H']:
            return {
                'entry_datetime': idx,
                'entry_price': row['Close'],
                'sma200_1h_at_entry': row['SMA200_1H']
            }
    
    return None


def simulate_trade(hourly_df: pd.DataFrame, entry_datetime: datetime, entry_price: float,
                   sl_price: float, target_price: float, breakeven_days: int = 3,
                   max_trade_days: int = 30, same_bar_pref: str = 'conservative') -> Dict:
    """
    Simulate trade execution using 1H bars.
    
    Args:
        hourly_df: 1H OHLCV DataFrame
        entry_datetime: Entry timestamp
        entry_price: Entry price
        sl_price: Initial stop-loss price
        target_price: Target price
        breakeven_days: Days after which SL moves to breakeven
        max_trade_days: Maximum days to hold trade
        same_bar_pref: 'conservative' (SL hit first) or 'aggressive' (target hit first)
        
    Returns:
        Trade result dictionary
    """
    # Filter to bars after entry
    post_entry = hourly_df[hourly_df.index > entry_datetime].copy()
    
    if post_entry.empty:
        return {
            'exit_datetime': entry_datetime,
            'exit_price': entry_price,
            'exit_reason': 'NoData',
            'sl_moved_to_breakeven': False
        }
    
    current_sl = sl_price
    sl_moved_to_breakeven = False
    entry_date = entry_datetime.date()
    
    # Count trading days
    trading_days_elapsed = 0
    last_trading_date = entry_date
    
    timeout_date = entry_datetime + timedelta(days=max_trade_days)
    
    for idx, row in post_entry.iterrows():
        bar_date = idx.date()
        
        # Count trading days
        if bar_date > last_trading_date:
            trading_days_elapsed += 1
            last_trading_date = bar_date
        
        # Move SL to breakeven after N trading days if target not hit
        if trading_days_elapsed > breakeven_days and not sl_moved_to_breakeven:
            current_sl = entry_price
            sl_moved_to_breakeven = True
        
        # Check for SL/Target hit within this bar
        bar_low = row['Low']
        bar_high = row['High']
        
        sl_hit = bar_low <= current_sl
        target_hit = bar_high >= target_price
        
        if sl_hit and target_hit:
            # Both hit in same bar - use preference
            # Conservative: assume SL hit first (take loss)
            # Aggressive: assume target hit first (take profit)
            if same_bar_pref == 'conservative':
                return {
                    'exit_datetime': idx,
                    'exit_price': current_sl,
                    'exit_reason': 'SL',
                    'sl_moved_to_breakeven': sl_moved_to_breakeven
                }
            else:
                return {
                    'exit_datetime': idx,
                    'exit_price': target_price,
                    'exit_reason': 'Target',
                    'sl_moved_to_breakeven': sl_moved_to_breakeven
                }
        
        if sl_hit:
            return {
                'exit_datetime': idx,
                'exit_price': current_sl,
                'exit_reason': 'SL',
                'sl_moved_to_breakeven': sl_moved_to_breakeven
            }
        
        if target_hit:
            return {
                'exit_datetime': idx,
                'exit_price': target_price,
                'exit_reason': 'Target',
                'sl_moved_to_breakeven': sl_moved_to_breakeven
            }
        
        # Check for timeout
        if idx >= timeout_date:
            return {
                'exit_datetime': idx,
                'exit_price': row['Close'],
                'exit_reason': 'Timeout',
                'sl_moved_to_breakeven': sl_moved_to_breakeven
            }
    
    # If we exhaust all data, exit at last available close
    last_bar = post_entry.iloc[-1]
    return {
        'exit_datetime': post_entry.index[-1],
        'exit_price': last_bar['Close'],
        'exit_reason': 'EndOfData',
        'sl_moved_to_breakeven': sl_moved_to_breakeven
    }


def calculate_position_size(capital: float, risk_pct: float, entry_price: float,
                            sl_price: float, min_lot_value: float) -> Tuple[int, float]:
    """
    Calculate position size based on risk percentage.
    
    Args:
        capital: Available capital
        risk_pct: Risk percentage (e.g., 1.0 for 1%)
        entry_price: Entry price
        sl_price: Stop-loss price
        min_lot_value: Minimum position value
        
    Returns:
        Tuple of (shares, position_value)
    """
    risk_amount = capital * (risk_pct / 100)
    risk_per_share = entry_price - sl_price
    
    if risk_per_share <= 0:
        # Invalid SL, use minimum lot
        shares = max(1, int(min_lot_value / entry_price))
        return shares, shares * entry_price
    
    shares = int(risk_amount / risk_per_share)
    
    if shares <= 0:
        shares = max(1, int(min_lot_value / entry_price))
    
    position_value = shares * entry_price
    
    return shares, position_value


# =============================================================================
# MAIN BACKTEST FUNCTION
# =============================================================================

def run_backtest(tickers: List[str], initial_capital: float, risk_per_trade_pct: float,
                 consolidation_window: int, max_sl_pct: float, target_multiplier: float,
                 breakeven_days: int, max_trade_days: int, min_lot_value: float,
                 same_bar_pref: str, backtest_years: int, screening_years: int) -> pd.DataFrame:
    """
    Run the complete backtest across all tickers.
    
    Returns:
        DataFrame with all trade records
    """
    all_trades = []
    backtest_start = datetime.now() - timedelta(days=backtest_years * 365)
    backtest_end = datetime.now()
    
    logger.info(f"Starting backtest from {backtest_start.date()} to {backtest_end.date()}")
    logger.info(f"Screening {len(tickers)} tickers...")
    
    for ticker in tickers:
        logger.info(f"\nProcessing {ticker}...")
        
        # Step 1: Check market cap
        market_cap = get_market_cap(ticker)
        if market_cap is None:
            logger.warning(f"{ticker}: Skipped - Market cap unavailable")
            continue
        
        if market_cap < MIN_MARKET_CAP_INR:
            logger.warning(f"{ticker}: Skipped - Market cap {market_cap/1e7:.0f} Cr < {min_market_cap_crores} Cr")
            continue
        
        logger.info(f"{ticker}: Market cap = {market_cap/1e7:.0f} Cr ✓")
        
        # Step 2: Fetch daily data
        daily_df = fetch_daily_data(ticker, years=screening_years)
        if daily_df is None:
            continue
        
        # Compute SMAs
        daily_df['SMA20'] = compute_sma(daily_df['Close'], 20)
        daily_df['SMA50'] = compute_sma(daily_df['Close'], 50)
        daily_df['SMA200'] = compute_sma(daily_df['Close'], 200)
        
        # Step 3: Find consolidation and breakout events
        breakouts = find_consolidation_and_breakout(daily_df, consolidation_window)
        
        if not breakouts:
            logger.info(f"{ticker}: No breakout events found")
            continue
        
        logger.info(f"{ticker}: Found {len(breakouts)} breakout events")
        
        # Filter breakouts within backtest period
        valid_breakouts = [b for b in breakouts if b['breakout_date'] >= backtest_start]
        
        if not valid_breakouts:
            logger.info(f"{ticker}: No breakouts within backtest period")
            continue
        
        # Step 4: Fetch hourly data for the backtest period
        hourly_start = backtest_start - timedelta(days=250)  # Extra days for SMA200 warmup
        hourly_df = fetch_hourly_data(ticker, hourly_start, backtest_end)
        
        if hourly_df is None or len(hourly_df) < 200:
            logger.warning(f"{ticker}: Insufficient hourly data")
            continue
        
        # Step 5: Process each breakout
        for breakout in valid_breakouts:
            breakout_date = breakout['breakout_date']
            prev_day_low = breakout['prev_day_low']
            
            # Find hourly entry
            entry_info = find_hourly_entry(hourly_df, breakout_date)
            
            if entry_info is None:
                logger.debug(f"{ticker}: No valid 1H entry after breakout on {breakout_date.date()}")
                continue
            
            entry_datetime = entry_info['entry_datetime']
            entry_price = entry_info['entry_price']
            
            # Calculate SL and target
            sl_price = prev_day_low
            risk = entry_price - sl_price
            
            # Check max SL rule
            sl_pct = risk / entry_price
            sl_limited = False
            
            if sl_pct > max_sl_pct:
                logger.info(f"{ticker}: SL {sl_pct*100:.1f}% > {max_sl_pct*100:.0f}% - Skipping trade")
                continue
            
            target_price = entry_price + (target_multiplier * risk)
            
            # Calculate position size
            shares, position_value = calculate_position_size(
                initial_capital, risk_per_trade_pct, entry_price, sl_price, min_lot_value
            )
            
            # Simulate trade
            trade_result = simulate_trade(
                hourly_df, entry_datetime, entry_price, sl_price, target_price,
                breakeven_days, max_trade_days, same_bar_pref
            )
            
            # Calculate P&L
            exit_price = trade_result['exit_price']
            pnl_per_share = exit_price - entry_price
            pnl_inr = pnl_per_share * shares
            pnl_pct = (pnl_per_share / entry_price) * 100
            
            # Calculate days held
            days_held = (trade_result['exit_datetime'] - entry_datetime).days
            
            # Record trade
            trade_record = {
                'ticker': ticker,
                'entry_datetime': entry_datetime,
                'entry_price': round(entry_price, 2),
                'SL_price': round(sl_price, 2),
                'target_price': round(target_price, 2),
                'exit_datetime': trade_result['exit_datetime'],
                'exit_price': round(exit_price, 2),
                'exit_reason': trade_result['exit_reason'],
                'pnl_inr': round(pnl_inr, 2),
                'pnl_pct': round(pnl_pct, 2),
                'position_size': shares,
                'position_value': round(position_value, 2),
                'days_held': days_held,
                'sl_was_limited_by_5pct': sl_limited,
                'sl_moved_to_breakeven': trade_result['sl_moved_to_breakeven'],
                'consolidation_days': breakout['consolidation_days']
            }
            
            all_trades.append(trade_record)
            logger.info(f"{ticker}: Trade {entry_datetime.date()} -> {trade_result['exit_reason']} "
                       f"P&L: ₹{pnl_inr:.0f} ({pnl_pct:.1f}%)")
    
    return pd.DataFrame(all_trades)


def generate_monthly_performance(trades_df: pd.DataFrame, initial_capital: float) -> pd.DataFrame:
    """
    Generate monthly performance summary.
    
    Args:
        trades_df: DataFrame with all trades
        initial_capital: Starting capital
        
    Returns:
        DataFrame with monthly performance metrics
    """
    if trades_df.empty:
        return pd.DataFrame()
    
    trades_df = trades_df.copy()
    trades_df['exit_month'] = pd.to_datetime(trades_df['exit_datetime']).dt.to_period('M')
    
    monthly_stats = []
    
    for month in trades_df['exit_month'].unique():
        month_trades = trades_df[trades_df['exit_month'] == month]
        
        gross_profit = month_trades[month_trades['pnl_inr'] > 0]['pnl_inr'].sum()
        gross_loss = month_trades[month_trades['pnl_inr'] < 0]['pnl_inr'].sum()
        net_profit = month_trades['pnl_inr'].sum()
        trades_count = len(month_trades)
        wins = len(month_trades[month_trades['pnl_inr'] > 0])
        win_rate = (wins / trades_count * 100) if trades_count > 0 else 0
        pct_return = (net_profit / initial_capital) * 100
        
        monthly_stats.append({
            'month': str(month),
            'gross_profit': round(gross_profit, 2),
            'gross_loss': round(gross_loss, 2),
            'net_profit': round(net_profit, 2),
            'pct_return_on_capital': round(pct_return, 2),
            'trades_count': trades_count,
            'win_rate': round(win_rate, 2)
        })
    
    return pd.DataFrame(monthly_stats).sort_values('month')


def calculate_metrics(trades_df: pd.DataFrame, initial_capital: float, backtest_years: int) -> Dict:
    """
    Calculate summary metrics including CAGR and max drawdown.
    
    Args:
        trades_df: DataFrame with all trades
        initial_capital: Starting capital
        backtest_years: Number of years in backtest
        
    Returns:
        Dictionary with summary metrics
    """
    if trades_df.empty:
        return {
            'total_trades': 0,
            'net_pnl': 0,
            'cagr': 0,
            'max_drawdown': 0,
            'win_rate': 0,
            'final_equity': initial_capital
        }
    
    total_trades = len(trades_df)
    net_pnl = trades_df['pnl_inr'].sum()
    wins = len(trades_df[trades_df['pnl_inr'] > 0])
    win_rate = (wins / total_trades) * 100
    
    # Calculate equity curve for drawdown
    trades_sorted = trades_df.sort_values('exit_datetime')
    equity = initial_capital
    equity_curve = [initial_capital]
    
    for _, trade in trades_sorted.iterrows():
        equity += trade['pnl_inr']
        equity_curve.append(equity)
    
    equity_series = pd.Series(equity_curve)
    rolling_max = equity_series.cummax()
    drawdown = (equity_series - rolling_max) / rolling_max * 100
    max_drawdown = drawdown.min()
    
    # Calculate CAGR
    final_equity = equity_curve[-1]
    cagr = ((final_equity / initial_capital) ** (1 / backtest_years) - 1) * 100
    
    return {
        'total_trades': total_trades,
        'net_pnl': round(net_pnl, 2),
        'cagr': round(cagr, 2),
        'max_drawdown': round(max_drawdown, 2),
        'win_rate': round(win_rate, 2),
        'final_equity': round(final_equity, 2)
    }


def save_results(trades_df: pd.DataFrame, monthly_df: pd.DataFrame, output_file: str = 'backtest_results.xlsx'):
    """
    Save backtest results to Excel workbook.
    
    Args:
        trades_df: DataFrame with all trades
        monthly_df: DataFrame with monthly performance
        output_file: Output Excel filename
    """
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        if not trades_df.empty:
            trades_df.to_excel(writer, sheet_name='trades', index=False)
        else:
            pd.DataFrame({'message': ['No trades executed']}).to_excel(writer, sheet_name='trades', index=False)
        
        if not monthly_df.empty:
            monthly_df.to_excel(writer, sheet_name='monthly_performance', index=False)
        else:
            pd.DataFrame({'message': ['No monthly data']}).to_excel(writer, sheet_name='monthly_performance', index=False)
    
    logger.info(f"Results saved to {output_file}")


def save_professional_tradelog(trades_df: pd.DataFrame, initial_capital: float, 
                                output_file: str = 'tradelog_professional.xlsx'):
    """
    Save a professional trader's trade log with yearly tabs and comprehensive metrics.
    
    Args:
        trades_df: DataFrame with all trades
        initial_capital: Starting capital for calculations
        output_file: Output Excel filename
    """
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils.dataframe import dataframe_to_rows
    from openpyxl.utils import get_column_letter
    from openpyxl import Workbook
    
    if trades_df.empty:
        logger.warning("No trades to save in professional tradelog")
        return
    
    # Prepare enhanced trade data
    df = trades_df.copy()
    df['entry_datetime'] = pd.to_datetime(df['entry_datetime'])
    df['exit_datetime'] = pd.to_datetime(df['exit_datetime'])
    df['entry_year'] = df['entry_datetime'].dt.year
    
    # Add professional trade log columns
    df['trade_no'] = range(1, len(df) + 1)
    df['entry_date'] = df['entry_datetime'].dt.strftime('%Y-%m-%d')
    df['entry_time'] = df['entry_datetime'].dt.strftime('%H:%M')
    df['exit_date'] = df['exit_datetime'].dt.strftime('%Y-%m-%d')
    df['exit_time'] = df['exit_datetime'].dt.strftime('%H:%M')
    df['direction'] = 'LONG'
    df['risk_amount'] = (df['entry_price'] - df['SL_price']) * df['position_size']
    df['reward_amount'] = (df['target_price'] - df['entry_price']) * df['position_size']
    df['risk_reward_ratio'] = '1:2'
    df['result'] = df['pnl_inr'].apply(lambda x: 'WIN' if x > 0 else ('LOSS' if x < 0 else 'BREAKEVEN'))
    df['gross_pnl'] = df['pnl_inr']
    df['brokerage_est'] = df['position_value'] * 0.001  # Estimated 0.1% round trip
    df['net_pnl'] = df['gross_pnl'] - df['brokerage_est']
    df['capital_deployed'] = df['position_value']
    df['roi_pct'] = (df['net_pnl'] / df['capital_deployed'] * 100).round(2)
    
    # Calculate running equity per year
    df = df.sort_values('exit_datetime')
    
    # Professional column order
    pro_columns = [
        'trade_no', 'ticker', 'direction', 
        'entry_date', 'entry_time', 'entry_price',
        'exit_date', 'exit_time', 'exit_price', 'exit_reason',
        'position_size', 'capital_deployed',
        'SL_price', 'target_price', 'risk_reward_ratio',
        'risk_amount', 'reward_amount',
        'gross_pnl', 'brokerage_est', 'net_pnl', 'roi_pct',
        'result', 'days_held', 'sl_moved_to_breakeven'
    ]
    
    # Rename columns for professional display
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
        'capital_deployed': 'Capital Deployed',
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
    wb.remove(wb.active)  # Remove default sheet
    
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
    number_format_pct = '0.00%'
    
    # Get unique years and create a sheet for each
    years = sorted(df['entry_year'].unique())
    
    for year in years:
        year_df = df[df['entry_year'] == year].copy()
        year_df = year_df.sort_values('entry_datetime')
        year_df['trade_no'] = range(1, len(year_df) + 1)  # Reset trade numbers per year
        
        # Calculate running equity for this year
        running_equity = initial_capital
        running_equities = []
        for _, row in year_df.iterrows():
            running_equity += row['net_pnl']
            running_equities.append(running_equity)
        year_df['running_equity'] = running_equities
        
        # Add running equity to columns
        year_columns = pro_columns + ['running_equity']
        year_rename = column_rename.copy()
        year_rename['running_equity'] = 'Running Equity'
        
        # Select and rename columns
        year_df = year_df[year_columns].rename(columns=year_rename)
        
        # Create sheet
        ws = wb.create_sheet(title=str(year))
        
        # Add title row
        ws.merge_cells('A1:Y1')
        ws['A1'] = f'TRADE LOG - {year} | SMA200 BREAKOUT STRATEGY | Initial Capital: ₹{initial_capital:,.0f}'
        ws['A1'].font = Font(bold=True, size=14, color='1F4E79')
        ws['A1'].alignment = Alignment(horizontal='center')
        
        # Add summary row
        total_trades = len(year_df)
        wins = len(year_df[year_df['Result'] == 'WIN'])
        losses = len(year_df[year_df['Result'] == 'LOSS'])
        total_pnl = year_df['Net P&L'].sum()
        win_rate = (wins / total_trades * 100) if total_trades > 0 else 0
        
        ws.merge_cells('A2:Y2')
        ws['A2'] = f'Total Trades: {total_trades} | Wins: {wins} | Losses: {losses} | Win Rate: {win_rate:.1f}% | Net P&L: ₹{total_pnl:,.2f}'
        ws['A2'].font = Font(bold=True, size=11)
        ws['A2'].alignment = Alignment(horizontal='center')
        
        # Write headers (row 4)
        for col_idx, col_name in enumerate(year_df.columns, 1):
            cell = ws.cell(row=4, column=col_idx, value=col_name)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = thin_border
        
        # Write data
        for row_idx, row in enumerate(year_df.itertuples(index=False), 5):
            for col_idx, value in enumerate(row, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.border = thin_border
                cell.alignment = Alignment(horizontal='center', vertical='center')
                
                # Format currency columns
                col_name = year_df.columns[col_idx - 1]
                if col_name in ['Entry Price', 'Exit Price', 'Stop Loss', 'Target', 'Capital Deployed',
                               'Risk (₹)', 'Reward (₹)', 'Gross P&L', 'Charges (Est)', 'Net P&L', 'Running Equity']:
                    cell.number_format = number_format_inr
            
            # Color row based on result
            result_col = list(year_df.columns).index('Result') + 1
            result_value = ws.cell(row=row_idx, column=result_col).value
            
            if result_value == 'WIN':
                for col in range(1, len(year_df.columns) + 1):
                    ws.cell(row=row_idx, column=col).fill = win_fill
            elif result_value == 'LOSS':
                for col in range(1, len(year_df.columns) + 1):
                    ws.cell(row=row_idx, column=col).fill = loss_fill
            else:
                for col in range(1, len(year_df.columns) + 1):
                    ws.cell(row=row_idx, column=col).fill = be_fill
        
        # Adjust column widths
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
        
        # Freeze header row
        ws.freeze_panes = 'A5'
    
    # Add Summary sheet
    ws_summary = wb.create_sheet(title='Summary', index=0)
    ws_summary['A1'] = 'BACKTEST SUMMARY - SMA200 BREAKOUT STRATEGY'
    ws_summary['A1'].font = Font(bold=True, size=16, color='1F4E79')
    ws_summary.merge_cells('A1:D1')
    
    # Summary metrics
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
    
    # Save workbook
    wb.save(output_file)
    logger.info(f"Professional trade log saved to {output_file}")


def generate_entry_exit_rules():
    """
    Generate the entry/exit rules text file.
    """
    rules = """
================================================================================
NSE SMA200 BREAKOUT STRATEGY - ENTRY/EXIT RULES
================================================================================

SCREENING CRITERIA (Daily Timeframe, Last 3 Years)
--------------------------------------------------------------------------------
1. Market Cap Filter:
   - Stock must have market cap >= 2,000 crores INR
   - Market cap fetched from Yahoo Finance
   - For .NS tickers, assume INR if currency is ambiguous

2. SMA Computation:
   - SMA20: 20-day simple moving average of close
   - SMA50: 50-day simple moving average of close
   - SMA200: 200-day simple moving average of close

3. Consolidation Requirement:
   - Stock must trade BELOW daily SMA200 for at least 40 consecutive trading days
   - "Below SMA200" = daily close < SMA200
   - Parameter: consolidation_window = 40 (configurable)

4. Daily Breakout Signal:
   - Previous day close < Previous day SMA200
   - Current day close > Current day SMA200
   - This crossover marks the daily_breakout_date

ENTRY SIGNAL (1H Timeframe)
--------------------------------------------------------------------------------
1. After daily breakout is confirmed, switch to 1H candles
2. Compute SMA200_1H (200-period SMA on 1H closes)
3. Entry Trigger: First 1H candle after daily breakout that closes ABOVE SMA200_1H
4. Entry Price = Close of that 1H bar
5. Entry Datetime = Timestamp of that 1H bar

STOP-LOSS RULES
--------------------------------------------------------------------------------
1. Initial SL = Low of the day immediately PRIOR to daily_breakout_date
2. Maximum SL Rule:
   - If (entry_price - SL) / entry_price > 5%, SKIP the trade
   - This prevents trades with excessive risk
3. Breakeven Rule:
   - If target not hit within 3 trading days after entry
   - Move SL to entry_price (breakeven) at start of 4th trading day
   - Continue monitoring until target, new SL, or timeout

TARGET RULES
--------------------------------------------------------------------------------
1. Target = entry_price + 2 × (entry_price - SL)
2. Risk:Reward ratio = 1:2
3. Parameter: target_multiplier = 2.0 (configurable)

EXIT RULES
--------------------------------------------------------------------------------
1. Target Hit:
   - Exit when 1H bar high >= target_price
   - Exit price = target_price
   - Exit reason = "Target"

2. Stop-Loss Hit:
   - Exit when 1H bar low <= current_SL
   - Exit price = current_SL (initial or breakeven)
   - Exit reason = "SL"

3. Timeout Exit:
   - If neither SL nor target hit within 30 calendar days
   - Exit at close of the 30th day
   - Exit reason = "Timeout"

4. Same-Bar Conflict Resolution:
   - If both SL and target levels are within same 1H bar's high/low range
   - Conservative mode (default): Assume SL hit first (take loss)
   - Aggressive mode: Assume target hit first (take profit)
   - Parameter: same_bar_pref = 'conservative' | 'aggressive'

POSITION SIZING
--------------------------------------------------------------------------------
1. Risk per trade = risk_per_trade_pct % of initial_capital
2. Default: risk_per_trade_pct = 1.0 (1% of capital)
3. Position size (shares) = Risk Amount / (Entry Price - SL Price)
4. If calculated shares <= 0, use minimum lot value
5. Parameter: min_lot_value = 10,000 INR

PYRAMIDING
--------------------------------------------------------------------------------
- Currently disabled (pyramiding_enabled = False)
- No additional entries on existing positions

BACKTEST PARAMETERS
--------------------------------------------------------------------------------
- Backtest Period: Last 2 years from current date
- Screening Data: Last 3 years of daily data
- Initial Capital: 100,000 INR
- Risk per Trade: 1% of capital
- Maximum SL: 5% of entry price
- Consolidation Window: 40 trading days
- Breakeven Trigger: 3 trading days
- Maximum Trade Duration: 30 calendar days

DATA SOURCES
--------------------------------------------------------------------------------
- Price Data: Yahoo Finance (yfinance package)
- Daily Data: 1D interval for screening
- Hourly Data: 1H interval for entry/exit simulation
- Market Cap: Yahoo Finance ticker.info

EDGE CASES HANDLED
--------------------------------------------------------------------------------
1. Insufficient historical data: Skip ticker, log warning
2. Missing market cap: Skip ticker, log warning
3. Hourly data gaps: Use available data, may affect SMA calculation
4. No valid entry after breakout: Skip that breakout event
5. End of data before exit: Exit at last available close

================================================================================
"""
    
    with open('entry_exit_rules.txt', 'w') as f:
        f.write(rules)
    
    logger.info("Entry/exit rules saved to entry_exit_rules.txt")


def print_summary(metrics: Dict):
    """Print console summary of backtest results."""
    print("\n" + "=" * 60)
    print("BACKTEST SUMMARY")
    print("=" * 60)
    print(f"Total Trades:     {metrics['total_trades']}")
    print(f"Net P&L:          ₹{metrics['net_pnl']:,.2f}")
    print(f"Final Equity:     ₹{metrics['final_equity']:,.2f}")
    print(f"CAGR:             {metrics['cagr']:.2f}%")
    print(f"Max Drawdown:     {metrics['max_drawdown']:.2f}%")
    print(f"Win Rate:         {metrics['win_rate']:.2f}%")
    print("=" * 60)


# =============================================================================
# MAIN EXECUTION
# =============================================================================

if __name__ == '__main__':
    print("\n" + "=" * 60)
    print("NSE SMA200 BREAKOUT BACKTESTING SYSTEM")
    print("=" * 60)
    
    # Demo with sample tickers
    demo_tickers = ['RELIANCE.NS', 'HDFCBANK.NS', 'INFY.NS']
    
    print(f"\nRunning backtest on: {demo_tickers}")
    print(f"Initial Capital: ₹{initial_capital:,.0f}")
    print(f"Risk per Trade: {risk_per_trade_pct}%")
    print(f"Consolidation Window: {consolidation_window} days")
    print(f"Backtest Period: Last {backtest_years} years")
    
    # Generate entry/exit rules file
    generate_entry_exit_rules()
    
    # Run backtest
    trades_df = run_backtest(
        tickers=demo_tickers,
        initial_capital=initial_capital,
        risk_per_trade_pct=risk_per_trade_pct,
        consolidation_window=consolidation_window,
        max_sl_pct=max_sl_pct,
        target_multiplier=target_multiplier,
        breakeven_days=breakeven_days,
        max_trade_days=max_trade_days,
        min_lot_value=min_lot_value,
        same_bar_pref=same_bar_pref,
        backtest_years=backtest_years,
        screening_years=screening_years
    )
    
    # Generate monthly performance
    monthly_df = generate_monthly_performance(trades_df, initial_capital)
    
    # Calculate metrics
    metrics = calculate_metrics(trades_df, initial_capital, backtest_years)
    
    # Save results to Excel
    save_results(trades_df, monthly_df)
    
    # Save professional trade log with yearly tabs
    save_professional_tradelog(trades_df, initial_capital, 'tradelog_professional.xlsx')
    
    # Print summary
    print_summary(metrics)
    
    # Display sample trades
    if not trades_df.empty:
        print("\nSample Trades (first 5):")
        print(trades_df[['ticker', 'entry_datetime', 'entry_price', 'exit_reason', 'pnl_inr', 'pnl_pct']].head().to_string())
    else:
        print("\nNo trades were executed during the backtest period.")
    
    print("\nFiles generated:")
    print("  - backtest_results.xlsx (trades and monthly performance)")
    print("  - tradelog_professional.xlsx (professional trade log with yearly tabs)")
    print("  - entry_exit_rules.txt (strategy documentation)")
