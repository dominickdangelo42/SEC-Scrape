# SEC Filing Vendor Detection Tool

This tool analyzes SEC filings to identify which document preparation vendors (Workiva, Toppan Merrill, Broadridge, Donnelley Financial) were used by companies for their IPO and annual filings.

## Features

- **Flexible Analysis Modes**: IPO-only, annual-only, or full analysis
- **Parallel Processing**: Process multiple companies simultaneously for faster results
- **Intelligent Caching**: Avoid re-fetching the same company data
- **Command-Line Interface**: Easy configuration via command-line arguments
- **Multiple Output Formats**: Excel (.xlsx) and CSV output

## Installation

```bash
pip install requests pandas openpyxl
```

## Usage

### Basic Usage
```bash
# Full analysis (IPO + annual filings since 2019)
python edgar_10k_vendors_2024_IPO.py

# IPO analysis only
python edgar_10k_vendors_2024_IPO.py --ipo-only

# Annual filings only
python edgar_10k_vendors_2024_IPO.py --annual-only

# Start annual analysis from 2020
python edgar_10k_vendors_2024_IPO.py --start-year 2020

# Use 4 parallel workers for faster processing
python edgar_10k_vendors_2024_IPO.py --max-workers 4

# Disable caching (useful for fresh data)
python edgar_10k_vendors_2024_IPO.py --no-cache

# Custom input file and output prefix
python edgar_10k_vendors_2024_IPO.py --input-file my_tickers.txt --output-prefix my_results
```

### Command-Line Options

- `--ipo-only`: Analyze IPO filings only
- `--annual-only`: Analyze annual filings only  
- `--start-year YEAR`: Start year for annual analysis (default: 2019)
- `--max-workers N`: Number of parallel workers (default: 3)
- `--no-cache`: Disable caching of filing data
- `--input-file FILE`: Input ticker file (default: Cursor_IPO_Tickers.txt)
- `--output-prefix PREFIX`: Output file prefix (default: vendor_scan_results)

## Input Format

Create a text file (default: `Cursor_IPO_Tickers.txt`) with one ticker symbol per line:
```
AAPL
MSFT
GOOGL
TSLA
```

## Output

The tool generates two files:
- `vendor_scan_results_[suffix].xlsx` - Excel spreadsheet
- `vendor_scan_results_[suffix].csv` - CSV file

Where `[suffix]` is:
- `_ipo` for IPO-only analysis
- `_annual` for annual-only analysis  
- `_full` for full analysis

## Configuration

**Important**: Update the `USER_AGENT` variable in the script with your real name and email address as required by SEC guidelines.

## Performance

- **Caching**: Filing data is cached for 24 hours to avoid re-fetching
- **Parallel Processing**: Default 3 workers, adjustable via `--max-workers`
- **Rate Limiting**: Respects SEC's rate limits (0.22 seconds between requests)

## Vendor Detection

The tool detects these major SEC filing vendors:
- **Workiva** (Wdesk platform)
- **Toppan Merrill** (Merrill Bridge)
- **Broadridge** (PROfile system)
- **Donnelley Financial** (DFIN/ActiveDisclosure)

Detection methods include:
- Content analysis of filing text
- Filename pattern recognition
- PDF metadata extraction
- Agent submitter CIK mapping
