import pandas as pd
import numpy as np
import os
import sys

# File paths
script_dir = os.path.dirname(os.path.abspath(__file__))

# Configuration - modify these paths as needed
# Option 1: Look for ARKK transformed data in current directory
transformed_file = os.path.join(script_dir, 'ARKK_Transformed_Data_Updated_20250903.xlsx')
# Option 2: Use historical data from parent directory
historical_file = os.path.join(script_dir, '../1 percent v3/ARKK_historical data_20250807.xlsx')

# Determine which input file to use
if os.path.exists(transformed_file) and os.path.getsize(transformed_file) > 10000:  # Check if file exists and is not corrupted
    INPUT_FILE = transformed_file
    print(f"Using transformed data file: {transformed_file}")
elif os.path.exists(historical_file):
    INPUT_FILE = historical_file
    print(f"Using historical data file: {historical_file}")
else:
    print("Error: No valid input file found!")
    print(f"Looked for: {transformed_file}")
    print(f"Also tried: {historical_file}")
    sys.exit(1)

SHARES_FILE = os.path.join(script_dir, 'CRSP output/filtered_shares_outstanding.csv')
OUTPUT_FILE = os.path.join(script_dir, 'ARKK_with_shares_outstanding.xlsx')

print("\nLoading data files...")

# Read ARKK data with flexible column detection
try:
    arkk_data = pd.read_excel(INPUT_FILE)
    print(f"ARKK data loaded: {len(arkk_data):,} rows")
    print(f"ARKK columns: {arkk_data.columns.tolist()}")
except Exception as e:
    print(f"Error reading input file: {e}")
    sys.exit(1)

# Check for required columns
required_columns = ['Date', 'Ticker', 'Position', 'Company_Name']
missing_columns = [col for col in required_columns if col not in arkk_data.columns]
if missing_columns:
    print(f"Error: Missing required columns in input file: {missing_columns}")
    print(f"Available columns: {arkk_data.columns.tolist()}")
    sys.exit(1)

# Read shares outstanding data
try:
    shares_data = pd.read_csv(SHARES_FILE, dtype={'cusip': str})
    print(f"Shares outstanding data loaded: {len(shares_data):,} rows")
    print(f"Shares data columns: {shares_data.columns.tolist()}")
except Exception as e:
    print(f"Error reading shares file: {e}")
    sys.exit(1)

# Convert dates to datetime
arkk_data['Date'] = pd.to_datetime(arkk_data['Date'])
shares_data['date'] = pd.to_datetime(shares_data['date'])

print("\nPreparing data for matching...")

# Check if CUSIP column exists in ARKK data
has_cusip = 'CUSIP' in arkk_data.columns
has_cusip_in_shares = 'cusip' in shares_data.columns

# Determine matching strategy
if has_cusip and has_cusip_in_shares:
    print("Using CUSIP-based matching strategy...")
    
    # Prepare CUSIP columns
    arkk_data['CUSIP_8'] = arkk_data['CUSIP'].astype(str).str[:8]
    shares_data['CUSIP_8'] = shares_data['cusip'].astype(str).str.zfill(8)
    
    # Rename columns for merge
    shares_data = shares_data.rename(columns={'date': 'Date', 'shares_outstanding': 'Shares_Outstanding'})
    
    # Remove duplicates
    shares_data = shares_data.drop_duplicates(subset=['Date', 'CUSIP_8'], keep='last')
    
    # Merge on Date and CUSIP
    print("Merging on Date and CUSIP...")
    merged = pd.merge(
        arkk_data,
        shares_data[['Date', 'CUSIP_8', 'Shares_Outstanding']],
        on=['Date', 'CUSIP_8'],
        how='left'
    )
    
    # Clean up temporary column
    if 'CUSIP_8' in merged.columns:
        merged = merged.drop('CUSIP_8', axis=1)
    
else:
    print("Using Ticker-based matching strategy...")
    
    # Rename columns for merge
    shares_data = shares_data.rename(columns={'date': 'Date', 'shares_outstanding': 'Shares_Outstanding', 'ticker': 'Ticker'})
    
    # Convert ticker to uppercase for consistent matching
    arkk_data['Ticker'] = arkk_data['Ticker'].astype(str).str.upper()
    shares_data['Ticker'] = shares_data['Ticker'].astype(str).str.upper()
    
    # Remove duplicates
    shares_data = shares_data.drop_duplicates(subset=['Date', 'Ticker'], keep='last')
    
    # Merge on Date and Ticker
    print("Merging on Date and Ticker...")
    merged = pd.merge(
        arkk_data,
        shares_data[['Date', 'Ticker', 'Shares_Outstanding']],
        on=['Date', 'Ticker'],
        how='left'
    )

# Handle potential column name conflicts
if 'Shares_Outstanding_x' in merged.columns and 'Shares_Outstanding_y' in merged.columns:
    print("Resolving column name conflicts...")
    merged = merged.drop('Shares_Outstanding_x', axis=1)
    merged = merged.rename(columns={'Shares_Outstanding_y': 'Shares_Outstanding'})
elif 'Shares_Outstanding_y' in merged.columns:
    merged = merged.rename(columns={'Shares_Outstanding_y': 'Shares_Outstanding'})

# Drop old Ownership_Percentage if it exists
if 'Ownership_Percentage' in merged.columns:
    merged = merged.drop('Ownership_Percentage', axis=1)

# Calculate match statistics
total_rows = len(merged)
matched_rows = merged['Shares_Outstanding'].notna().sum()
unmatched_rows = merged['Shares_Outstanding'].isna().sum()
match_rate = (matched_rows / total_rows) * 100 if total_rows > 0 else 0

print(f"\nMatching Results:")
print(f"  Total rows: {total_rows:,}")
print(f"  Matched: {matched_rows:,} ({match_rate:.1f}%)")
print(f"  Unmatched: {unmatched_rows:,} ({100-match_rate:.1f}%)")

# Show sample of unmatched records
if unmatched_rows > 0:
    print(f"\nSample of unmatched records (first 10):")
    display_cols = ['Date', 'Ticker', 'Company_Name']
    if has_cusip:
        display_cols.insert(2, 'CUSIP')
    
    unmatched_sample = merged[merged['Shares_Outstanding'].isna()][display_cols].head(10)
    for idx, row in unmatched_sample.iterrows():
        if has_cusip:
            print(f"  {row['Date'].date()} | {row['Ticker']:6} | {row['CUSIP']} | {row['Company_Name'][:30]}")
        else:
            print(f"  {row['Date'].date()} | {row['Ticker']:6} | {row['Company_Name'][:30]}")

# Calculate ownership percentage where we have shares outstanding
print("\nCalculating ownership percentages...")
merged['Ownership_Percentage'] = np.where(
    merged['Shares_Outstanding'].notna(),
    (merged['Position'] / merged['Shares_Outstanding']) * 100,
    np.nan
)

# Save to Excel
print(f"\nSaving to {OUTPUT_FILE}...")
with pd.ExcelWriter(OUTPUT_FILE, engine='openpyxl', mode='w') as writer:
    # Main data sheet
    merged.to_excel(writer, sheet_name='Data', index=False)
    
    # Summary statistics sheet
    summary_stats = pd.DataFrame({
        'Metric': ['Total Records', 'Matched Records', 'Unmatched Records', 'Match Rate (%)',
                   'Date Range', 'Unique Tickers', 'Unique Companies', 'Matching Strategy'],
        'Value': [
            f'{total_rows:,}',
            f'{matched_rows:,}',
            f'{unmatched_rows:,}',
            f'{match_rate:.2f}%',
            f"{merged['Date'].min().date()} to {merged['Date'].max().date()}" if total_rows > 0 else 'N/A',
            merged['Ticker'].nunique() if 'Ticker' in merged.columns else 0,
            len(merged['Company_Name'].unique()) if 'Company_Name' in merged.columns else 0,
            'CUSIP-based' if has_cusip and has_cusip_in_shares else 'Ticker-based'
        ]
    })
    summary_stats.to_excel(writer, sheet_name='Summary', index=False)
    
    # Unmatched records sheet (for debugging)
    if unmatched_rows > 0:
        unmatched_cols = ['Date', 'Ticker', 'Company_Name']
        if has_cusip:
            unmatched_cols.insert(2, 'CUSIP')
        unmatched = merged[merged['Shares_Outstanding'].isna()][unmatched_cols]
        unmatched.to_excel(writer, sheet_name='Unmatched', index=False)

print(f"✅ File saved: {OUTPUT_FILE}")

# Display sample of results with new columns
print("\nSample of merged data with shares outstanding:")
sample = merged[merged['Shares_Outstanding'].notna()].head(5)
if len(sample) > 0:
    for idx, row in sample.iterrows():
        print(f"{row['Date'].date()} | {row['Ticker']:6} | Position: {row['Position']:,.0f} | "
              f"Shares Out: {row['Shares_Outstanding']:,.0f} | Ownership: {row['Ownership_Percentage']:.4f}%")
else:
    print("  No matched records to display")

# Display summary
print("\n" + "="*60)
print("SUMMARY")
print("="*60)
print(f"Input file: {os.path.basename(INPUT_FILE)}")
print(f"Matching strategy: {'CUSIP-based' if has_cusip and has_cusip_in_shares else 'Ticker-based'}")
print(f"Match rate: {match_rate:.1f}%")
print(f"Output saved to: {OUTPUT_FILE}")