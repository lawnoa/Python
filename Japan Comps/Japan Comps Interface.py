# %%
# Cell 0: Import
import sys
sys.path.insert(0, r'c:\Users\noa.law\Desktop\Python\Japan Comps')

# Force reload
if 'japan_comps_tool_v2' in sys.modules:
    del sys.modules['japan_comps_tool_v2']

from japan_comps_tool_v2 import JapanComps, refresh_ticker_list
print("✓ Import successful!")

# %%
from ipywidgets import Dropdown, FloatSlider, IntSlider, SelectMultiple, Button, VBox, HBox, Label, Output, Checkbox, HTML
from IPython.display import display, HTML as DisplayHTML

# Filter toggle - turn all filters on/off
use_filters_widget = Checkbox(
    value=True,
    description='Use Filters:',
    style={'description_width': '150px'}
)

# Data source selector
data_source_widget = Dropdown(
    options=['nikkei225', 'all'],
    value='all',
    description='Data Source:',
    style={'description_width': '150px'}
)

# Cap segment selector - with USD thresholds
cap_segment_widget = Dropdown(
    options=[('None', None), ('Large Cap ($600M+)', 'Large Cap'), ('Mid Cap ($150M-$600M)', 'Mid Cap'), ('Small Cap ($50M-$150M)', 'Small Cap')],
    value='Large Cap',
    description='Cap Segment:',
    style={'description_width': '150px'}
)

# EV/EBITDA toggle and slider
use_ev_ebitda_widget = Checkbox(
    value=True,
    description='Use EV/EBITDA Filter:',
    indent=False
)

ev_ebitda_widget = FloatSlider(
    value=15,
    min=5,
    max=50,
    step=1,
    description='Max EV/EBITDA:',
    style={'description_width': '150px'}
)

# P/E toggle and slider
use_max_pe_widget = Checkbox(
    value=True,
    description='Use P/E Filter:',
    indent=False
)

max_pe_widget = FloatSlider(
    value=30,
    min=5,
    max=100,
    step=1,
    description='Max P/E:',
    style={'description_width': '150px'}
)

# ROE minimum slider
min_roe_widget = FloatSlider(
    value=0,
    min=0,
    max=0.5,
    step=0.05,
    description='Min ROE:',
    style={'description_width': '150px'}
)

# Sector selector
sector_input = Dropdown(
    options=[('None', None), ('Technology', 'Technology'), ('Financials', 'Financials'), 
             ('Healthcare', 'Healthcare'), ('Industrials', 'Industrials')],
    value=None,
    description='Sector Filter:',
    style={'description_width': '150px'}
)

# Sort metric
sort_metric_widget = Dropdown(
    options=['Market Cap', 'EV/EBITDA', 'P/E (TTM)', 'ROE', 'Revenue Growth'],
    value='Market Cap',
    description='Sort By:',
    style={'description_width': '150px'}
)

# Number of results - now with 500 and unlimited options
num_results_widget = Dropdown(
    options=[('20', 20), ('50', 50), ('100', 100), ('500', 500), ('Unlimited', 999999)],
    value=20,
    description='# Results:',
    style={'description_width': '150px'}
)

# Export filename
export_filename_input = Dropdown(
    options=['my_comps.xlsx', 'tech_comps.xlsx', 'value_stocks.xlsx'],
    value='my_comps.xlsx',
    description='Export File:',
    style={'description_width': '150px'}
)

# Create styled HTML sections
title_html = DisplayHTML("""
<div style="background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); 
            padding: 20px; border-radius: 8px; margin-bottom: 20px;
            box-shadow: 0 4px 6px rgba(0,0,0,0.1);">
    <h2 style="color: white; margin: 0; font-size: 24px; font-weight: 600;">
        📊 Stock Screener - Interactive Parameters
    </h2>
    <p style="color: rgba(255,255,255,0.9); margin: 8px 0 0 0; font-size: 14px;">
        Adjust settings below to customize your analysis
    </p>
</div>
""")

section_style = "background: linear-gradient(135deg, {color1} 0%, {color2} 100%); padding: 12px 16px; border-radius: 6px; color: white; font-weight: 600; margin-top: 16px; margin-bottom: 8px; font-size: 13px; letter-spacing: 0.5px;"

# Define sections with different colors
sections = {
    "Filter Control": {
        "color": "background: linear-gradient(135deg, #f093fb 0%, #f5576c 100%);",
        "widgets": [use_filters_widget]
    },
    "Data & Sorting": {
        "color": "background: linear-gradient(135deg, #4facfe 0%, #00f2fe 100%);",
        "widgets": [data_source_widget, sort_metric_widget]
    },
    "Valuation Filters": {
        "color": "background: linear-gradient(135deg, #43e97b 0%, #38f9d7 100%);",
        "widgets": [use_ev_ebitda_widget, ev_ebitda_widget, use_max_pe_widget, max_pe_widget]
    },
    "Quality Filters": {
        "color": "background: linear-gradient(135deg, #fa709a 0%, #fee140 100%);",
        "widgets": [min_roe_widget, cap_segment_widget, sector_input]
    },
    "Display & Export": {
        "color": "background: linear-gradient(135deg, #30cfd0 0%, #330867 100%);",
        "widgets": [num_results_widget, export_filename_input]
    }
}

# Display title
display(title_html)

# Display each section with styling
for section_name, section_data in sections.items():
    # Section header
    header = DisplayHTML(f'<div style="{section_data["color"]} padding: 10px 16px; border-radius: 6px; color: white; font-weight: 600; margin-top: 12px; margin-bottom: 8px;">→ {section_name}</div>')
    display(header)
    
    # Section widgets in a styled box
    widget_box = VBox(
        section_data["widgets"],
        layout=dict(
            border='1px solid #e0e0e0',
            border_radius='6px',
            padding='16px',
            margin_bottom='12px',
            background_color='#f8f9fa'
        )
    )
    display(widget_box)

# Footer message
footer_html = DisplayHTML("""
<div style="background: #f0f4f8; border-left: 4px solid #667eea; padding: 12px 16px; 
            border-radius: 4px; margin-top: 20px; font-size: 13px; color: #333;">
    <strong>✓ Ready to use!</strong> Adjust any settings above, then run the workflow cells to see results update.
</div>
""")


# %%
# DATA LOADING OPTIONS
# Set refresh=True to fetch fresh data from yfinance (takes 20-40 minutes)
# Otherwise, always uses cached data for instant loading
refresh_data = False

if refresh_data:
    print("🔄 REFRESH MODE - Fetching fresh data from yfinance...")
    print("⏳ This takes 20-40 minutes (will auto-cache for future use)")
else:
    print("⚡ USING CACHED DATA - Instant loading")
    print("   (Set refresh_data=True to fetch fresh data)")

# %%
# Cell 2: Load data - reads from widgets above
import os
import pandas as pd

cache_file = "comps_cache.csv"

if not refresh_data:
    # Always use cache by default (instant loading)
    if os.path.exists(cache_file):
        print(f"Loading cached data from {cache_file}...")
        comps = JapanComps.from_csv(cache_file)
        print(f"✓ Loaded {len(comps)} stocks from cache (instant!)")
    else:
        print("⚠ No cache file found. Set refresh_data=True to fetch and cache data first.")
else:
    # Refresh mode - fetch fresh data
    source = data_source_widget.value
    print(f"Loading {source} stocks from yfinance...")
    print("⏳ This takes 20-40 minutes...")
    comps = JapanComps.load(source=source)
    # Auto-save for next time
    comps.save_data(cache_file)
    print(f"✓ Loaded {len(comps)} stocks and saved to cache")

# %%
# Cell 3: Filter and display - reads from widgets above
# Only use these filters if their toggles are ON
max_pe = max_pe_widget.value if (use_max_pe_widget.value and max_pe_widget.value > 0) else None
ev_ebitda = ev_ebitda_widget.value if use_ev_ebitda_widget.value else None
min_roe = min_roe_widget.value if min_roe_widget.value > 0 else None

if use_filters_widget.value:
    # Apply filters
    print(f"Filtering: Cap={cap_segment_widget.value}, Max EV/EBITDA={ev_ebitda}, Max P/E={max_pe}, Sector={sector_input.value}")
    comps.filter(
        cap_segment=cap_segment_widget.value,
        max_ev_ebitda=ev_ebitda,
        sectors=sector_input.value,
        min_roe=min_roe,
        max_pe=max_pe
    ).sort_by(sort_metric_widget.value, ascending=False).display(n=num_results_widget.value)
else:
    # No filters - show all data
    print(f"Showing all data (filters disabled), sorted by {sort_metric_widget.value}")
    comps.reset().sort_by(sort_metric_widget.value, ascending=False).display(n=num_results_widget.value)

# %%
# Cell 4: Export - reads from widgets above
filename = export_filename_input.value
print(f"Exporting to {filename}...")
comps.to_excel(filename)
print("✓ Export complete!")

# %% [markdown]
# ## Dynamic Parameters - Edit these to customize your analysis

# %%



