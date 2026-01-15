"""
Japan Comparable Company Analysis Tool v2
Dynamic stock screening with AUTO-UPDATING ticker list from JPX

Features:
- Auto-downloads official TSE ticker list from Japan Exchange Group
- Caches locally and refreshes when stale (configurable)
- Filter by market cap, sector, multiples, margins
- Export filtered results to Excel

Usage:
    python japan_comps_tool_v2.py

Requirements:
    pip install yfinance pandas openpyxl requests xlrd
"""

import yfinance as yf
import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import requests
import os
import json
import time
import warnings
warnings.filterwarnings('ignore')


# =============================================================================
# CONFIGURATION
# =============================================================================

# Where to cache the ticker list
CACHE_DIR = os.path.expanduser("~/.japan_comps_cache")
TICKER_CACHE_FILE = os.path.join(CACHE_DIR, "jpx_tickers.csv")
CACHE_META_FILE = os.path.join(CACHE_DIR, "cache_meta.json")

# How often to refresh the ticker list (in days)
CACHE_EXPIRY_DAYS = 7

# JPX (Japan Exchange Group) data URL
# This is the official list of all listed companies
JPX_URL = "https://www.jpx.co.jp/english/markets/statistics-equities/misc/tvdivq0000001vg2-att/data_e.xls"

# Backup URLs in case primary fails
BACKUP_URLS = [
    "https://www.jpx.co.jp/english/markets/statistics-equities/misc/tvdivq0000001vg2-att/data_e.xls",
]


# =============================================================================
# TICKER LIST MANAGEMENT
# =============================================================================

def ensure_cache_dir():
    """Create cache directory if it doesn't exist."""
    if not os.path.exists(CACHE_DIR):
        os.makedirs(CACHE_DIR)
        print(f"Created cache directory: {CACHE_DIR}")


def get_cache_age():
    """Get age of cached ticker list in days. Returns None if no cache."""
    if not os.path.exists(CACHE_META_FILE):
        return None
    
    try:
        with open(CACHE_META_FILE, 'r') as f:
            meta = json.load(f)
        
        last_updated = datetime.fromisoformat(meta['last_updated'])
        age = (datetime.now() - last_updated).days
        return age
    except:
        return None


def save_cache_meta():
    """Save cache metadata."""
    meta = {
        'last_updated': datetime.now().isoformat(),
        'source': 'JPX'
    }
    with open(CACHE_META_FILE, 'w') as f:
        json.dump(meta, f)


def download_jpx_ticker_list(verbose=True):
    """
    Download the official ticker list from Japan Exchange Group.
    Returns DataFrame with all listed companies.
    """
    if verbose:
        print("Downloading official ticker list from JPX...")
    
    urls_to_try = [JPX_URL] + BACKUP_URLS
    
    for url in urls_to_try:
        try:
            # Download the Excel file
            response = requests.get(url, timeout=30)
            response.raise_for_status()
            
            # Save temporarily
            temp_file = os.path.join(CACHE_DIR, "temp_jpx.xls")
            with open(temp_file, 'wb') as f:
                f.write(response.content)
            
            # Read Excel file
            # JPX file typically has header rows we need to skip
            df = pd.read_excel(temp_file, engine='xlrd')
            
            # Clean up temp file
            os.remove(temp_file)
            
            if verbose:
                print(f"Downloaded {len(df)} companies from JPX")
            
            return df
            
        except Exception as e:
            if verbose:
                print(f"Failed to download from {url}: {e}")
            continue
    
    return None


def parse_jpx_data(df):
    """
    Parse the JPX Excel file and extract ticker information.
    Returns clean DataFrame with tickers.
    """
    # JPX file structure - modern format includes:
    # - Local Code (ticker code, 4 digits typically)
    # - Name (English)
    # - Section/Products
    # - 33 Sector(name), 17 Sector(name)
    
    # Standardize column names
    df.columns = [str(c).strip().lower().replace(' ', '_') for c in df.columns]
    
    # Find the code/ticker column - try multiple names
    code_col = None
    possible_names = ['local_code', 'code', 'ticker', 'local code', 'securities code']
    
    for col in df.columns:
        if any(name in col for name in possible_names):
            code_col = col
            break
    
    if code_col is None:
        # Try first column if it looks like ticker codes
        first_col = df.columns[0]
        if df[first_col].astype(str).str.match(r'^\d{4}$').any():
            code_col = first_col
        else:
            raise ValueError(f"Could not find ticker code column. Available columns: {df.columns.tolist()}")
    
    # Extract tickers
    tickers = df[code_col].astype(str).str.strip()
    
    # Filter valid 4-digit codes (most TSE stocks are 4 digits)
    valid_tickers = tickers[tickers.str.match(r'^\d{4}$')]
    
    # Convert to yfinance format (add .T suffix for TSE)
    yf_tickers = valid_tickers.apply(lambda x: f"{x}.T")
    
    return yf_tickers.tolist()


def load_cached_tickers():
    """Load tickers from cache file."""
    if not os.path.exists(TICKER_CACHE_FILE):
        return None
    
    try:
        df = pd.read_csv(TICKER_CACHE_FILE)
        return df['ticker'].tolist()
    except:
        return None


def save_tickers_to_cache(tickers):
    """Save tickers to cache file."""
    ensure_cache_dir()
    df = pd.DataFrame({'ticker': tickers})
    df.to_csv(TICKER_CACHE_FILE, index=False)
    save_cache_meta()


def get_all_jpx_tickers(force_refresh=False, verbose=True):
    """
    Get all JPX tickers, using cache if available and fresh.
    
    Args:
        force_refresh: If True, always download fresh data
        verbose: Print status messages
    
    Returns:
        List of ticker symbols (e.g., ['7203.T', '6758.T', ...])
    """
    ensure_cache_dir()
    
    # Check cache
    cache_age = get_cache_age()
    
    if not force_refresh and cache_age is not None and cache_age < CACHE_EXPIRY_DAYS:
        cached = load_cached_tickers()
        if cached:
            if verbose:
                print(f"Using cached ticker list ({cache_age} days old, {len(cached)} tickers)")
            return cached
    
    # Need to download fresh data
    if verbose:
        if cache_age is None:
            print("No cached ticker list found. Downloading...")
        else:
            print(f"Cache is {cache_age} days old (>{CACHE_EXPIRY_DAYS}). Refreshing...")
    
    # Download from JPX
    jpx_data = download_jpx_ticker_list(verbose=verbose)
    
    if jpx_data is not None:
        try:
            tickers = parse_jpx_data(jpx_data)
            save_tickers_to_cache(tickers)
            if verbose:
                print(f"Cached {len(tickers)} tickers")
            return tickers
        except Exception as e:
            if verbose:
                print(f"Error parsing JPX data: {e}")
    
    # Fallback: try to use stale cache
    cached = load_cached_tickers()
    if cached:
        if verbose:
            print("Using stale cache as fallback")
        return cached
    
    # Ultimate fallback: generate common ticker ranges
    if verbose:
        print("Falling back to generated ticker list")
    return generate_tse_tickers()


def generate_tse_tickers():
    """
    Generate common TSE ticker codes as fallback.
    Not comprehensive but covers major stocks.
    """
    tickers = []
    
    # Major ranges on TSE
    ranges = [
        (1300, 2000),   # Fishery, Mining, Construction
        (2000, 3000),   # Foods, Retail
        (3000, 4000),   # Textiles, Pulp, Chemicals
        (4000, 5000),   # Pharma, Rubber
        (5000, 6000),   # Steel, Metals
        (6000, 7000),   # Machinery, Electronics
        (7000, 8000),   # Automotive, Precision
        (8000, 9000),   # Trading, Retail, Finance
        (9000, 10000),  # Transport, Info, Services
    ]
    
    for start, end in ranges:
        for code in range(start, end):
            tickers.append(f"{code}.T")
    
    return tickers


# =============================================================================
# DATA FETCHING
# =============================================================================

def fetch_stock_data(ticker):
    """Fetch comprehensive data for a single stock."""
    try:
        stock = yf.Ticker(ticker)
        info = stock.info
        
        # Skip if no data
        if not info or info.get('regularMarketPrice') is None:
            return None
        
        data = {
            'Ticker': ticker,
            'Company': info.get('longName') or info.get('shortName', 'N/A'),
            'Sector': info.get('sector', 'N/A'),
            'Industry': info.get('industry', 'N/A'),
            
            # Price & Valuation
            'Stock Price': info.get('currentPrice') or info.get('regularMarketPrice'),
            'Market Cap': info.get('marketCap'),
            'Enterprise Value': info.get('enterpriseValue'),
            'Shares Outstanding': info.get('sharesOutstanding'),
            
            # Financials (LTM)
            'Revenue': info.get('totalRevenue'),
            'EBITDA': info.get('ebitda'),
            'Net Income': info.get('netIncomeToCommon'),
            'Gross Profit': info.get('grossProfits'),
            'Operating Income': info.get('operatingIncome'),
            'Free Cash Flow': info.get('freeCashflow'),
            
            # Per Share
            'EPS': info.get('trailingEps'),
            'Book Value/Share': info.get('bookValue'),
            
            # Balance Sheet
            'Total Debt': info.get('totalDebt'),
            'Cash': info.get('totalCash'),
            
            # Margins
            'Gross Margin': info.get('grossMargins'),
            'EBITDA Margin': info.get('ebitdaMargins'),
            'Operating Margin': info.get('operatingMargins'),
            'Net Margin': info.get('profitMargins'),
            
            # Returns
            'ROE': info.get('returnOnEquity'),
            'ROA': info.get('returnOnAssets'),
            
            # Growth
            'Revenue Growth': info.get('revenueGrowth'),
            'Earnings Growth': info.get('earningsGrowth'),
            
            # Multiples
            'P/E (TTM)': info.get('trailingPE'),
            'P/E (Forward)': info.get('forwardPE'),
            'P/B': info.get('priceToBook'),
            'P/S': info.get('priceToSalesTrailing12Months'),
            'EV/Revenue': info.get('enterpriseToRevenue'),
            'EV/EBITDA': info.get('enterpriseToEbitda'),
            
            # Dividends
            'Dividend Yield': info.get('dividendYield'),
            
            # Other
            '52W High': info.get('fiftyTwoWeekHigh'),
            '52W Low': info.get('fiftyTwoWeekLow'),
            'Beta': info.get('beta'),
        }
        
        return data
    
    except Exception as e:
        return None


def fetch_all_stocks(tickers, delay=0.05, verbose=True, max_workers=None):
    """
    Fetch data for multiple stocks.
    
    Args:
        tickers: List of ticker symbols
        delay: Seconds between requests
        verbose: Print progress
        max_workers: Not used (kept for compatibility)
    
    Returns:
        DataFrame with all stock data
    """
    all_data = []
    total = len(tickers)
    successful = 0
    
    if verbose:
        print(f"Fetching data for {total} stocks...")
        print("(This may take a while for large lists)")
        print("-" * 50)
    
    start_time = time.time()
    
    for i, ticker in enumerate(tickers, 1):
        data = fetch_stock_data(ticker)
        
        if data is not None and data.get('Market Cap'):
            all_data.append(data)
            successful += 1
        
        # Progress update
        if verbose and i % 100 == 0:
            elapsed = time.time() - start_time
            rate = i / elapsed
            remaining = (total - i) / rate / 60
            print(f"  Progress: {i}/{total} ({successful} valid) | ~{remaining:.1f} min remaining")
        
        time.sleep(delay)
    
    if verbose:
        elapsed = time.time() - start_time
        print("-" * 50)
        print(f"Complete: {successful} stocks retrieved in {elapsed/60:.1f} minutes")
    
    df = pd.DataFrame(all_data)
    
    if len(df) > 0:
        df = calculate_additional_metrics(df)
    
    return df


def calculate_additional_metrics(df):
    """Calculate additional valuation metrics."""
    
    # Market Cap in millions
    if 'Market Cap' in df.columns:
        df['Market Cap (M)'] = df['Market Cap'] / 1_000_000
    
    # EV in millions
    if 'Enterprise Value' in df.columns:
        df['EV (M)'] = df['Enterprise Value'] / 1_000_000
    
    # Revenue in millions
    if 'Revenue' in df.columns:
        df['Revenue (M)'] = df['Revenue'] / 1_000_000
    
    # Market Cap Segment (using USD thresholds)
    def categorize_market_cap(mc):
        if pd.isna(mc):
            return 'Unknown'
        elif mc >= 600_000_000:        # > $600M
            return 'Large Cap'
        elif mc >= 150_000_000:        # > $150M
            return 'Mid Cap'
        elif mc >= 50_000_000:         # > $50M
            return 'Small Cap'
        else:                          # < $50M
            return 'Micro Cap'
    
    if 'Market Cap' in df.columns:
        df['Cap Segment'] = df['Market Cap'].apply(categorize_market_cap)
    
    return df


# =============================================================================
# MAIN ANALYSIS CLASS
# =============================================================================

class JapanComps:
    """
    Japan Comparable Company Analysis Tool.
    Filter and analyze Japanese stocks dynamically.
    """
    
    def __init__(self, df=None):
        self.df = df
        self._original_df = df.copy() if df is not None else None
    
    @classmethod
    def load(cls, source="all", force_refresh=False, verbose=True, limit=None):
        """
        Load Japanese stock data.
        
        Args:
            source: "all" for all TSE stocks, "nikkei225" for top 225
            force_refresh: Force download of fresh ticker list
            verbose: Print progress
            limit: Limit number of stocks (for testing)
        
        Returns:
            JapanComps instance with loaded data
        """
        if source == "all":
            tickers = get_all_jpx_tickers(force_refresh=force_refresh, verbose=verbose)
        elif source == "nikkei225":
            tickers = get_nikkei225_tickers()
        else:
            tickers = get_all_jpx_tickers(force_refresh=force_refresh, verbose=verbose)
        
        if limit:
            tickers = tickers[:limit]
        
        df = fetch_all_stocks(tickers, verbose=verbose)
        return cls(df)
    
    @classmethod
    def from_excel(cls, filepath):
        """Load from previously saved Excel file."""
        df = pd.read_excel(filepath)
        return cls(df)
    
    @classmethod
    def from_csv(cls, filepath):
        """Load from CSV file."""
        df = pd.read_csv(filepath)
        
        # Convert numeric columns from string to float
        numeric_cols = ['Market Cap', 'Revenue', 'EV/Revenue', 'EV/EBITDA', 'P/E (TTM)',
                       'EBITDA Margin', 'Net Margin', 'ROE', 'Revenue Growth', 'Dividend Yield',
                       'Revenue (M)']
        for col in numeric_cols:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce')
        
        return cls(df)
    
    @classmethod
    def from_tickers(cls, tickers, verbose=True):
        """Load from custom list of tickers."""
        df = fetch_all_stocks(tickers, verbose=verbose)
        return cls(df)
    
    def save_data(self, filepath="japan_stocks_data.csv"):
        """Save current data to CSV for faster future loading."""
        self.df.to_csv(filepath, index=False)
        print(f"Data saved to {filepath}")
        print("Load faster next time with: JapanComps.from_csv('{filepath}')")
    
    def reset(self):
        """Reset filters to original data."""
        self.df = self._original_df.copy()
        return self
    
    def filter(self, 
               min_market_cap=None, max_market_cap=None,
               sectors=None, industries=None,
               cap_segment=None,
               min_ev_revenue=None, max_ev_revenue=None,
               min_ev_ebitda=None, max_ev_ebitda=None,
               min_pe=None, max_pe=None,
               min_ebitda_margin=None, max_ebitda_margin=None,
               min_net_margin=None, max_net_margin=None,
               min_roe=None, max_roe=None,
               min_revenue_growth=None, max_revenue_growth=None,
               min_dividend_yield=None,
               custom_filter=None):
        """
        Filter stocks by various criteria.
        Returns self for method chaining.
        """
        df = self.df.copy()
        
        # Market Cap
        if min_market_cap is not None:
            df = df[df['Market Cap'] >= min_market_cap]
        if max_market_cap is not None:
            df = df[df['Market Cap'] <= max_market_cap]
        
        # Sector/Industry
        if sectors is not None:
            if isinstance(sectors, str):
                sectors = [sectors]
            df = df[df['Sector'].isin(sectors)]
        
        if industries is not None:
            if isinstance(industries, str):
                industries = [industries]
            df = df[df['Industry'].isin(industries)]
        
        # Cap Segment
        if cap_segment is not None:
            if isinstance(cap_segment, str):
                cap_segment = [cap_segment]
            df = df[df['Cap Segment'].isin(cap_segment)]
        
        # Multiples
        if min_ev_revenue is not None:
            df = df[df['EV/Revenue'] >= min_ev_revenue]
        if max_ev_revenue is not None:
            df = df[df['EV/Revenue'] <= max_ev_revenue]
        
        if min_ev_ebitda is not None:
            df = df[df['EV/EBITDA'] >= min_ev_ebitda]
        if max_ev_ebitda is not None:
            df = df[df['EV/EBITDA'] <= max_ev_ebitda]
        
        if min_pe is not None:
            df = df[df['P/E (TTM)'] >= min_pe]
        if max_pe is not None:
            df = df[df['P/E (TTM)'] <= max_pe]
        
        # Margins
        if min_ebitda_margin is not None:
            df = df[df['EBITDA Margin'] >= min_ebitda_margin]
        if max_ebitda_margin is not None:
            df = df[df['EBITDA Margin'] <= max_ebitda_margin]
        
        if min_net_margin is not None:
            df = df[df['Net Margin'] >= min_net_margin]
        if max_net_margin is not None:
            df = df[df['Net Margin'] <= max_net_margin]
        
        # Returns
        if min_roe is not None:
            df = df[df['ROE'] >= min_roe]
        if max_roe is not None:
            df = df[df['ROE'] <= max_roe]
        
        # Growth
        if min_revenue_growth is not None:
            df = df[df['Revenue Growth'] >= min_revenue_growth]
        if max_revenue_growth is not None:
            df = df[df['Revenue Growth'] <= max_revenue_growth]
        
        # Dividends
        if min_dividend_yield is not None:
            df = df[df['Dividend Yield'] >= min_dividend_yield]
        
        # Custom filter
        if custom_filter is not None:
            df = df[df.apply(custom_filter, axis=1)]
        
        self.df = df
        return self
    
    def sort_by(self, column, ascending=True):
        """Sort results by a column."""
        self.df = self.df.sort_values(column, ascending=ascending)
        return self
    
    def top(self, n=10, by='Market Cap', ascending=False):
        """Get top N stocks by a metric."""
        if ascending:
            self.df = self.df.nsmallest(n, by)
        else:
            self.df = self.df.nlargest(n, by)
        return self
    
    @property
    def summary(self):
        """Get summary statistics."""
        return {
            'Total Stocks': len(self.df),
            'By Segment': self.df['Cap Segment'].value_counts().to_dict() if 'Cap Segment' in self.df.columns else {},
            'By Sector': self.df['Sector'].value_counts().head(10).to_dict() if 'Sector' in self.df.columns else {},
        }
    
    def stats(self, columns=None):
        """Get statistics for numeric columns."""
        if columns is None:
            columns = ['EV/Revenue', 'EV/EBITDA', 'P/E (TTM)', 'EBITDA Margin', 'Net Margin', 'ROE']
        
        available = [c for c in columns if c in self.df.columns]
        return self.df[available].describe()
    
    def get_sectors(self):
        """Get list of all sectors in data."""
        return self.df['Sector'].dropna().unique().tolist()
    
    def get_industries(self):
        """Get list of all industries in data."""
        return self.df['Industry'].dropna().unique().tolist()
    
    def to_excel(self, filepath="japan_comps_output.xlsx", include_stats=True):
        """Export to formatted Excel file."""
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
        from openpyxl.utils.dataframe import dataframe_to_rows
        
        wb = Workbook()
        ws = wb.active
        ws.title = "Comps"
        
        # Styles
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill("solid", fgColor="1F4E79")
        border = Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin')
        )
        
        # Title
        ws['A1'] = f'Japan Comparable Company Analysis - {datetime.now().strftime("%Y-%m-%d")}'
        ws['A1'].font = Font(bold=True, size=14)
        ws['A2'] = f'Total: {len(self.df)} companies'
        
        # Select columns for output
        output_cols = ['Ticker', 'Company', 'Sector', 'Industry', 'Cap Segment',
                      'Market Cap (M)', 'Revenue (M)', 'EV/Revenue', 'EV/EBITDA', 
                      'P/E (TTM)', 'EBITDA Margin', 'Net Margin', 'ROE', 'Revenue Growth']
        available_cols = [c for c in output_cols if c in self.df.columns]
        
        df_output = self.df[available_cols].copy()
        
        # Write data
        for r_idx, row in enumerate(dataframe_to_rows(df_output, index=False, header=True), 4):
            for c_idx, value in enumerate(row, 1):
                cell = ws.cell(row=r_idx, column=c_idx, value=value)
                cell.border = border
                if r_idx == 4:
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.alignment = Alignment(horizontal='center')
        
        # Auto-width
        for col in ws.columns:
            max_length = max(len(str(cell.value or '')) for cell in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_length + 2, 30)
        
        ws.freeze_panes = 'A5'
        
        # Stats sheet
        if include_stats and len(self.df) > 0:
            ws_stats = wb.create_sheet("Statistics")
            ws_stats['A1'] = "Summary Statistics"
            ws_stats['A1'].font = Font(bold=True, size=14)
            
            stats = self.stats()
            for r_idx, row in enumerate(dataframe_to_rows(stats.round(2), index=True, header=True), 3):
                for c_idx, value in enumerate(row, 1):
                    ws_stats.cell(row=r_idx, column=c_idx, value=value)
        
        wb.save(filepath)
        print(f"Exported to: {filepath}")
        return filepath
    
    def display(self, columns=None, n=20):
        """Display results in a clean format."""
        if columns is None:
            columns = ['Ticker', 'Company', 'Sector', 'Cap Segment', 
                      'Market Cap (M)', 'EV/Revenue', 'EV/EBITDA', 'P/E (TTM)',
                      'EBITDA Margin', 'ROE']
        
        available = [c for c in columns if c in self.df.columns]
        return self.df[available].head(n)
    
    def __len__(self):
        return len(self.df)
    
    def __repr__(self):
        return f"JapanComps({len(self.df)} stocks)"


# =============================================================================
# HELPER FUNCTIONS
# =============================================================================

def get_nikkei225_tickers():
    """Get Nikkei 225 component tickers (for quick testing)."""
    return [
        "7203.T", "6758.T", "9984.T", "6861.T", "8306.T", "9432.T", "6501.T",
        "7267.T", "4502.T", "6902.T", "8035.T", "7741.T", "4063.T", "6367.T",
        "6954.T", "9433.T", "4568.T", "8766.T", "6981.T", "7974.T", "6098.T",
        "6178.T", "6594.T", "4324.T", "6988.T", "7832.T", "4543.T", "6723.T",
        "7733.T", "2413.T", "8001.T", "8058.T", "3382.T", "9983.T", "8801.T",
        "9020.T", "9022.T", "9101.T", "9201.T", "2502.T", "2914.T", "4452.T",
    ]


def refresh_ticker_list():
    """Force refresh the cached ticker list."""
    print("Forcing refresh of ticker list...")
    tickers = get_all_jpx_tickers(force_refresh=True, verbose=True)
    print(f"Ticker list updated: {len(tickers)} tickers")
    return tickers


# =============================================================================
# MAIN
# =============================================================================

if __name__ == "__main__":
    print("=" * 60)
    print("JAPAN COMPARABLE COMPANY ANALYSIS TOOL v2")
    print("=" * 60)
    print()
    print("This tool auto-updates the ticker list from JPX.")
    print()
    
    # Example: Load Nikkei 225 for quick demo
    print("Loading Nikkei 225 stocks (quick demo)...")
    print("(Use source='all' for all ~3800 TSE stocks)")
    print()
    
    comps = JapanComps.load(source="nikkei225", verbose=True)
    
    if len(comps) > 0:
        print()
        print("SUMMARY:")
        print("-" * 40)
        summary = comps.summary
        print(f"Total stocks: {summary['Total Stocks']}")
        print()
        
        print("TOP 10 BY MARKET CAP:")
        print(comps.reset().top(10).display().to_string())
        print()
        
        # Export
        comps.reset().to_excel("japan_comps_output.xlsx")
    else:
        print("No data retrieved. Check your internet connection.")
    
    print()
    print("=" * 60)
    print("USAGE EXAMPLES:")
    print("=" * 60)
    print("""
    # Load all TSE stocks (takes ~30-60 min first time)
    comps = JapanComps.load(source="all")
    
    # Save data for faster future loading
    comps.save_data("japan_all_stocks.csv")
    
    # Load from saved file (instant)
    comps = JapanComps.from_csv("japan_all_stocks.csv")
    
    # Filter and export
    comps.filter(cap_segment="Large Cap", sectors="Technology").to_excel("tech_large_caps.xlsx")
    
    # Force refresh ticker list
    refresh_ticker_list()
    """)