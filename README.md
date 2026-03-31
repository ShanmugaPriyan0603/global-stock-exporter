# Global Stock Data Exporter

A Python tool that fetches comprehensive financial data for global stocks and exports them to Excel with **multi-currency support**.

## Features

- **Multi-Currency Support**: Automatically detects currency based on stock exchange
- **Currency-Aware Formatting**: Indian (lakhs/crores) for INR, International (millions/billions) for USD/EUR/GBP
- **Comprehensive Data**: Income statements, balance sheets, cash flow, and price history
- **Excel Export**: Multi-sheet workbooks ready for analysis
- **Configurable**: JSON config file for customization
- **Global Coverage**: Supports 30+ currencies and major stock exchanges worldwide

## Supported Exchanges

| Exchange | Suffix | Currency | Example |
|----------|--------|----------|---------|
| NSE (India) | `.NS` | INR | `RELIANCE.NS` |
| BSE (India) | `.BO` | INR | `500325.BO` |
| NYSE/NASDAQ (US) | *(none)* | USD | `AAPL`, `MSFT` |
| LSE (UK) | `.L` | GBP | `BP.L`, `HSBA.L` |
| XETRA (Germany) | `.DE` | EUR | `SAP.DE` |
| Euronext (Paris) | `.PA` | EUR | `MC.PA` |
| TSX (Canada) | `.T` or `.TO` | CAD | `RY.TO` |
| ASX (Australia) | `.AX` | AUD | `BHP.AX` |
| TSE (Japan) | `.JP` | JPY | `7203.JP` |
| HKEX (Hong Kong) | `.HK` | HKD | `0005.HK` |
| SGX (Singapore) | `.SI` | SGD | `D05.SI` |

## Quick Start

### 1. Install Dependencies

Run the setup script:

```bash
setup-environment.bat
```

This will:
- Install Python packages (pandas, yfinance, openpyxl)
- Create a virtual environment (optional)
- Generate `config.json` with your currency preference
- Create a sample `companies.txt` file

### 2. Add Your Stocks

Edit `input_data/companies.txt` and add stock symbols:

```
# US Stocks
AAPL
MSFT
GOOGL

# Indian Stocks
RELIANCE.NS
INFY.NS

# UK Stocks
BP.L
HSBA.L
```

### 3. Run

```bash
run_global.bat
```

Output files will be saved to `output_data/` folder.

## Configuration

Edit `config.json` to customize:

```json
{
  "default_currency": "USD",           // Default currency if exchange not recognized
  "auto_detect_currency": true,        // Auto-detect currency from exchange suffix
  "output_directory": "output_data",   // Where to save Excel files
  "input_file": "input_data/companies.txt",  // Input file path
  "date_range": "1y",                  // Price history: 1d, 5d, 1mo, 1y, etc.
  "include_sheets": {                  // Choose which sheets to include
    "basic": true,
    "income_annual": true,
    "income_quarterly": true,
    "balance_annual": true,
    "balance_quarterly": true,
    "cashflow_annual": true,
    "price_data": true
  }
}
```

## Output Format

Each Excel file contains multiple sheets:

| Sheet | Description |
|-------|-------------|
| **Basic** | Company info, market cap, P/E ratio, price metrics |
| **Income statement annual** | Annual revenue, expenses, profit |
| **Income statement quarterly** | Quarterly income data |
| **Balance sheet annual** | Annual assets, liabilities, equity |
| **Balance sheet quarterly** | Quarterly balance sheet |
| **Cashflow annual** | Annual operating, investing, financing cash flow |
| **Price data 1y** | Daily OHLCV prices for the selected period |

## Currency Formatting

The tool automatically formats numbers based on currency:

### INR (Indian Rupee)
- Uses **Indian numbering system** (lakhs, crores)
- Format: `₹1,23,456.78`
- Large numbers: `15.50 Cr` (crores), `25.00 Lakh`

### USD, EUR, GBP (International)
- Uses **International numbering system** (millions, billions)
- Format: `$1,234,567.89` or `€1,234,567.89`
- Large numbers: `1.50 B` (billions), `25.00 M` (millions)

### JPY (Japanese Yen)
- No decimal places
- Format: `¥123`

## Manual Installation

If you prefer to install manually:

```bash
# Install Python 3.8+
# Install dependencies
pip install -r requirements.txt

# Run the script
python get_global_data.py
```

## Requirements

- Python 3.8 or higher
- pandas
- yfinance
- openpyxl

## Troubleshooting

### Python not found
Install Python from [python.org](https://www.python.org/downloads/) or Microsoft Store.

### Package installation fails
Try upgrading pip first:
```bash
python -m pip install --upgrade pip
pip install pandas yfinance openpyxl
```

### Stock symbol not found
- Verify the symbol is correct for the exchange
- Add the correct suffix (e.g., `.NS` for NSE, `.L` for London)
- Check if the stock is listed and actively traded

### No data in Excel sheets
Some stocks may not have complete financial data available. Check the "Basic" sheet for error messages.

## Project Structure

```
Global/
├── get_global_data.py      # Main script
├── config.json             # Configuration file
├── requirements.txt        # Python dependencies
├── setup-environment.bat   # Setup script
├── run_global.bat          # Runner script
├── README.md               # This file
├── .gitignore              # Git ignore rules
├── input_data/
│   ├── .gitkeep
│   ├── companies.txt       # Your stock symbols
│   └── sample_companies.txt # Example with global stocks
└── output_data/            # Generated Excel files (gitignored)
```

## License

MIT License - Feel free to use, modify, and distribute.

## Credits

- Data provided by [yfinance](https://github.com/ranaroussi/yfinance)
- Inspired by the original `get_data.py` with INR-only support

## Contributing

Contributions are welcome! Feel free to:
- Add support for more exchanges
- Improve formatting for specific currencies
- Add new features or fix bugs
