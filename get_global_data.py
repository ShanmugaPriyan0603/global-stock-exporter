"""
Global Stock Data Exporter - Multi-Currency Support
Fetches financial data for global stocks and exports to Excel with appropriate currency formatting.

Features:
- Auto-detects currency based on stock exchange suffix
- Supports INR (Indian), USD, EUR, GBP, JPY, CAD, AUD and more
- Currency-aware number formatting (Indian lakhs/crores vs International millions/billions)
- Configurable via config.json
"""

import json
import re
from pathlib import Path
from datetime import datetime

import pandas as pd
import yfinance as yf
from openpyxl.styles import Alignment


# =============================================================================
# Configuration
# =============================================================================

CONFIG_FILE = Path("config.json")
DEFAULT_CONFIG = {
    "default_currency": "USD",
    "auto_detect_currency": True,
    "output_directory": "output_data",
    "input_file": "input_data/companies.txt",
    "date_range": "1y",
    "include_sheets": {
        "basic": True,
        "income_annual": True,
        "income_quarterly": True,
        "balance_annual": True,
        "balance_quarterly": True,
        "cashflow_annual": True,
        "price_data": True,
    },
}

SEPARATOR = "=" * 70


# =============================================================================
# Currency Detection
# =============================================================================

# Map exchange suffixes to currencies
EXCHANGE_CURRENCY_MAP = {
    ".NS": "INR",  # NSE India
    ".BO": "INR",  # BSE India
    ".L": "GBP",  # London Stock Exchange
    ".DE": "EUR",  # Germany
    ".BE": "EUR",  # Belgium
    ".PA": "EUR",  # Paris
    ".AM": "EUR",  # Amsterdam
    ".BR": "EUR",  # Brussels
    ".MI": "EUR",  # Milan
    ".MC": "EUR",  # Madrid
    ".HE": "EUR",  # Helsinki
    ".CO": "EUR",  # Copenhagen
    ".ST": "SEK",  # Stockholm
    ".OS": "NOK",  # Oslo
    ".T": "CAD",  # Toronto
    ".V": "CAD",  # TSX Venture
    ".AX": "AUD",  # Australia
    ".NZ": "NZD",  # New Zealand
    ".JP": "JPY",  # Japan
    ".TWO": "TWD",  # Taiwan
    ".HK": "HKD",  # Hong Kong
    ".SI": "SGD",  # Singapore
    ".KL": "MYR",  # Malaysia
    ".BK": "THB",  # Thailand
    ".JK": "IDR",  # Indonesia
    ".PS": "PHP",  # Philippines
    ".SA": "SAR",  # Saudi Arabia
    ".QE": "QAR",  # Qatar
    ".DU": "AED",  # Dubai
    ".TR": "TRY",  # Turkey
    ".RU": "RUB",  # Russia
    ".WA": "PLN",  # Warsaw
    ".PR": "CZK",  # Prague
    ".VI": "HUF",  # Vienna
    # US exchanges (no suffix needed)
    "": "USD",
}

# Currency symbols and formatting rules
CURRENCY_INFO = {
    "INR": {"symbol": "₹", "decimals": 2, "format": "indian"},
    "USD": {"symbol": "$", "decimals": 2, "format": "international"},
    "EUR": {"symbol": "€", "decimals": 2, "format": "international"},
    "GBP": {"symbol": "£", "decimals": 2, "format": "international"},
    "JPY": {"symbol": "¥", "decimals": 0, "format": "international"},
    "CAD": {"symbol": "C$", "decimals": 2, "format": "international"},
    "AUD": {"symbol": "A$", "decimals": 2, "format": "international"},
    "NZD": {"symbol": "NZ$", "decimals": 2, "format": "international"},
    "SEK": {"symbol": "kr", "decimals": 2, "format": "international"},
    "NOK": {"symbol": "kr", "decimals": 2, "format": "international"},
    "CHF": {"symbol": "CHF", "decimals": 2, "format": "international"},
    "CNY": {"symbol": "¥", "decimals": 2, "format": "international"},
    "HKD": {"symbol": "HK$", "decimals": 2, "format": "international"},
    "SGD": {"symbol": "S$", "decimals": 2, "format": "international"},
    "KRW": {"symbol": "₩", "decimals": 0, "format": "international"},
    "TWD": {"symbol": "NT$", "decimals": 2, "format": "international"},
    "MYR": {"symbol": "RM", "decimals": 2, "format": "international"},
    "THB": {"symbol": "฿", "decimals": 2, "format": "international"},
    "IDR": {"symbol": "Rp", "decimals": 0, "format": "international"},
    "PHP": {"symbol": "₱", "decimals": 2, "format": "international"},
    "SAR": {"symbol": "﷼", "decimals": 2, "format": "international"},
    "AED": {"symbol": "د.إ", "decimals": 2, "format": "international"},
    "QAR": {"symbol": "﷼", "decimals": 2, "format": "international"},
    "TRY": {"symbol": "₺", "decimals": 2, "format": "international"},
    "RUB": {"symbol": "₽", "decimals": 2, "format": "international"},
    "PLN": {"symbol": "zł", "decimals": 2, "format": "international"},
    "CZK": {"symbol": "Kč", "decimals": 2, "format": "international"},
    "HUF": {"symbol": "Ft", "decimals": 0, "format": "international"},
}


def get_currency_for_symbol(symbol: str, default_currency: str = "USD") -> str:
    """
    Detect currency based on stock exchange suffix.

    Args:
        symbol: Stock symbol (e.g., "RELIANCE.NS", "AAPL", "BP.L")
        default_currency: Fallback currency if exchange not recognized

    Returns:
        Currency code (e.g., "INR", "USD", "GBP")
    """
    symbol_upper = symbol.upper()

    # Check for known exchange suffixes
    for suffix, currency in EXCHANGE_CURRENCY_MAP.items():
        if suffix and symbol_upper.endswith(suffix):
            return currency

    # Default to USD for US stocks (no suffix)
    return default_currency


# =============================================================================
# Number Formatting
# =============================================================================


def safe_get(mapping: dict, *keys):
    """Return first non-empty value found in mapping for the provided keys."""
    for key in keys:
        try:
            if mapping and key in mapping:
                value = mapping.get(key)
                if value is not None and value != "":
                    return value
        except Exception:
            continue
    return None


def is_missing(value) -> bool:
    """Check if a value is None, NaN, or empty."""
    return value is None or (isinstance(value, float) and pd.isna(value))


def format_indian_commas(number_text: str) -> str:
    """
    Add Indian-style comma grouping to a numeric string.
    Example: 1234567.89 → 12,34,567.89
    """
    if not number_text:
        return number_text

    is_negative = number_text.startswith("-")
    if is_negative:
        number_text = number_text[1:]

    if "." in number_text:
        integer_part, decimal_part = number_text.split(".", 1)
    else:
        integer_part, decimal_part = number_text, None

    if len(integer_part) <= 3:
        grouped = integer_part
    else:
        last_three = integer_part[-3:]
        remaining = integer_part[:-3]
        chunks = []
        while len(remaining) > 2:
            chunks.insert(0, remaining[-2:])
            remaining = remaining[:-2]
        if remaining:
            chunks.insert(0, remaining)
        grouped = ",".join(chunks + [last_three])

    if decimal_part is not None:
        grouped = f"{grouped}.{decimal_part}"

    if is_negative:
        grouped = f"-{grouped}"

    return grouped


def format_international_commas(number_text: str) -> str:
    """
    Add international-style comma grouping to a numeric string.
    Example: 1234567.89 → 1,234,567.89
    """
    if not number_text:
        return number_text

    is_negative = number_text.startswith("-")
    if is_negative:
        number_text = number_text[1:]

    if "." in number_text:
        integer_part, decimal_part = number_text.split(".", 1)
    else:
        integer_part, decimal_part = number_text, None

    # International: groups of 3 from right
    grouped = ""
    for i, digit in enumerate(reversed(integer_part)):
        if i > 0 and i % 3 == 0:
            grouped = "," + grouped
        grouped = digit + grouped

    if decimal_part is not None:
        grouped = f"{grouped}.{decimal_part}"

    if is_negative:
        grouped = f"-{grouped}"

    return grouped


def format_number_indian(value) -> str:
    """
    Format numeric values using Indian numbering system.
    Uses lakhs (1,00,000) and crores (1,00,00,000).
    """
    if is_missing(value):
        return "Not Available"

    try:
        num = float(value)
    except (TypeError, ValueError):
        return str(value)

    abs_num = abs(num)
    if abs_num >= 1_00_00_000:
        crores = num / 1_00_00_000
        return f"{format_indian_commas(f'{crores:.2f}')} Cr"
    if abs_num >= 1_00_000:
        lakhs = num / 1_00_000
        return f"{format_indian_commas(f'{lakhs:.2f}')} Lakh"
    return format_indian_commas(f"{num:.2f}")


def format_number_international(value) -> str:
    """
    Format numeric values using international numbering system.
    Uses millions (1,000,000) and billions (1,000,000,000).
    """
    if is_missing(value):
        return "Not Available"

    try:
        num = float(value)
    except (TypeError, ValueError):
        return str(value)

    abs_num = abs(num)
    if abs_num >= 1_000_000_000:
        billions = num / 1_000_000_000
        return f"{format_international_commas(f'{billions:.2f}')} B"
    if abs_num >= 1_000_000:
        millions = num / 1_000_000
        return f"{format_international_commas(f'{millions:.2f}')} M"
    if abs_num >= 1_000:
        thousands = num / 1_000
        return f"{format_international_commas(f'{thousands:.2f}')} K"
    return format_international_commas(f"{num:.2f}")


def format_currency_value(value, currency: str) -> str:
    """
    Format a numeric value with currency symbol and appropriate number format.

    Args:
        value: Numeric value to format
        currency: Currency code (e.g., "USD", "INR", "JPY")

    Returns:
        Formatted string with currency symbol
    """
    if is_missing(value):
        return "Not Available"

    currency_info = CURRENCY_INFO.get(currency.upper(), CURRENCY_INFO["USD"])
    decimals = currency_info["decimals"]
    fmt_type = currency_info["format"]
    symbol = currency_info["symbol"]

    try:
        num = float(value)
    except (TypeError, ValueError):
        return str(value)

    # Format the number based on format type
    if fmt_type == "indian":
        formatted = f"{num:,.{decimals}f}"
        # Convert to Indian comma format
        formatted = format_indian_commas(f"{num:.{decimals}f}")
    else:
        formatted = format_international_commas(f"{num:.{decimals}f}")

    return f"{symbol}{formatted}"


def format_market_cap(value, currency: str) -> str:
    """
    Format market capitalization with currency-appropriate units.

    Args:
        value: Market cap value
        currency: Currency code

    Returns:
        Formatted string with appropriate units
    """
    if is_missing(value):
        return "Not Available"

    try:
        num = float(value)
    except (TypeError, ValueError):
        return str(value)

    currency_info = CURRENCY_INFO.get(currency.upper(), CURRENCY_INFO["USD"])
    fmt_type = currency_info["format"]

    if fmt_type == "indian":
        # Indian format: lakhs and crores
        abs_num = abs(num)
        if abs_num >= 1_00_00_000:
            crores = num / 1_00_00_000
            return f"{format_indian_commas(f'{crores:.2f}')} Cr"
        if abs_num >= 1_00_000:
            lakhs = num / 1_00_000
            return f"{format_indian_commas(f'{lakhs:.2f}')} Lakh"
        return format_indian_commas(f"{num:.2f}")
    else:
        # International format: K, M, B
        abs_num = abs(num)
        if abs_num >= 1_000_000_000:
            billions = num / 1_000_000_000
            return f"{format_international_commas(f'{billions:.2f}')} B"
        if abs_num >= 1_000_000:
            millions = num / 1_000_000
            return f"{format_international_commas(f'{millions:.2f}')} M"
        if abs_num >= 1_000:
            thousands = num / 1_000
            return f"{format_international_commas(f'{thousands:.2f}')} K"
        return format_international_commas(f"{num:.2f}")


def format_price(value, currency: str) -> str:
    """Format price value with currency symbol."""
    if is_missing(value):
        return "Not Available"

    currency_info = CURRENCY_INFO.get(currency.upper(), CURRENCY_INFO["USD"])
    decimals = currency_info["decimals"]
    symbol = currency_info["symbol"]

    try:
        num = float(value)
        formatted = format_international_commas(f"{num:.{decimals}f}")
        return f"{symbol}{formatted}"
    except (TypeError, ValueError):
        return "Not Available"


def format_ratio(value, percentage: bool = False) -> str:
    """Format ratio or percentage value."""
    if is_missing(value):
        return "Not Available"

    try:
        num = float(value)
        if percentage:
            return f"{num * 100:.2f}%"
        return f"{num:.2f}"
    except (TypeError, ValueError):
        return "Not Available"


# =============================================================================
# Data Processing
# =============================================================================


def load_config() -> dict:
    """Load configuration from config.json or return defaults."""
    if CONFIG_FILE.exists():
        try:
            with CONFIG_FILE.open("r", encoding="utf-8") as f:
                config = json.load(f)
                # Merge with defaults
                return {**DEFAULT_CONFIG, **config}
        except (json.JSONDecodeError, IOError) as e:
            print(f"Warning: Could not load config.json: {e}")
            print("Using default configuration.")
    return DEFAULT_CONFIG.copy()


def make_sheet_ready(df, currency: str):
    """Prepare DataFrame for export with currency-aware formatting."""
    if df is None or df.empty:
        return pd.DataFrame()

    prepared = df.copy()
    prepared.columns = [
        col.strftime("%Y-%m-%d") if hasattr(col, "strftime") else str(col)
        for col in prepared.columns
    ]

    # Apply currency-aware formatting
    if currency == "INR":
        prepared = prepared.apply(lambda col: col.map(format_number_indian))
    else:
        prepared = prepared.apply(lambda col: col.map(format_number_international))

    return prepared


def build_price_sheet(price_data, currency: str):
    """Build price data sheet with currency-appropriate formatting."""
    if price_data is None or price_data.empty:
        return pd.DataFrame()

    price_sheet = price_data[["Open", "High", "Low", "Close", "Volume"]].copy()
    price_sheet.index = price_sheet.index.strftime("%Y-%m-%d")
    price_sheet.index.name = "Date"

    # Format OHLCV with currency
    for col in ["Open", "High", "Low", "Close"]:
        if currency == "INR":
            price_sheet[col] = price_sheet[col].map(
                lambda x: format_indian_commas(f"{x:.2f}")
            )
        else:
            price_sheet[col] = price_sheet[col].map(
                lambda x: format_international_commas(f"{x:.2f}")
            )

    # Volume uses number formatting (no currency symbol)
    if currency == "INR":
        price_sheet["Volume"] = price_sheet["Volume"].map(format_number_indian)
    else:
        price_sheet["Volume"] = price_sheet["Volume"].map(format_number_international)

    return price_sheet


def read_company_symbols(file_path: Path) -> list:
    """Read stock symbols from input file."""
    if not file_path.exists():
        return []

    with file_path.open("r", encoding="utf-8") as file:
        lines = [line.strip().upper() for line in file.readlines()]

    # Ignore empty lines and comment lines
    return [line for line in lines if line and not line.startswith("#")]


def sanitize_filename(symbol: str) -> str:
    """Remove invalid filename characters from symbol."""
    return re.sub(r'[\\/:*?"<>|]+', "_", symbol)


def left_align_sheet(worksheet):
    """Apply left alignment to all cells in a worksheet."""
    for row in worksheet.iter_rows(
        min_row=1,
        max_row=worksheet.max_row,
        min_col=1,
        max_col=worksheet.max_column,
    ):
        for cell in row:
            cell.alignment = Alignment(horizontal="left", vertical="center")


def fetch_company_data(symbol: str, config: dict) -> dict:
    """
    Fetch comprehensive financial data for a company.

    Args:
        symbol: Stock symbol
        config: Configuration dictionary

    Returns:
        Dictionary with company data or error information
    """
    currency = (
        get_currency_for_symbol(symbol, config.get("default_currency", "USD"))
        if config.get("auto_detect_currency", True)
        else config.get("default_currency", "USD")
    )

    try:
        ticker = yf.Ticker(symbol)
        info = ticker.info or {}
        fast_info = ticker.fast_info or {}
        date_range = config.get("date_range", "1y")
        price_data = ticker.history(period=date_range, interval="1d")
        income_annual = ticker.income_stmt
        income_quarterly = ticker.quarterly_income_stmt
        balance_annual = ticker.balance_sheet
        balance_quarterly = ticker.quarterly_balance_sheet
        cashflow_annual = ticker.cashflow
        cashflow_quarterly = ticker.quarterly_cashflow
    except Exception as exc:
        return {
            "success": False,
            "symbol": symbol,
            "currency": currency,
            "reason": f"Unable to fetch data: {exc}",
        }

    if price_data.empty and not info:
        return {
            "success": False,
            "symbol": symbol,
            "currency": currency,
            "reason": "Invalid symbol or no data available",
        }

    try:
        company_name = safe_get(info, "longName", "shortName")
        sector = safe_get(info, "sector")
        industry = safe_get(info, "industry")
        country = safe_get(info, "country")
        market_cap = safe_get(info, "marketCap")
        pe_ratio = safe_get(info, "trailingPE", "forwardPE")
        eps = safe_get(info, "trailingEps", "epsTrailingTwelveMonths")

        current_price = safe_get(info, "currentPrice", "regularMarketPrice")
        if is_missing(current_price):
            current_price = safe_get(fast_info, "lastPrice")

        previous_close = safe_get(info, "previousClose", "regularMarketPreviousClose")
        if is_missing(previous_close):
            previous_close = safe_get(fast_info, "previousClose")

        day_high = safe_get(info, "dayHigh", "regularMarketDayHigh")
        if is_missing(day_high):
            day_high = safe_get(fast_info, "dayHigh")

        day_low = safe_get(info, "dayLow", "regularMarketDayLow")
        if is_missing(day_low):
            day_low = safe_get(fast_info, "dayLow")

        high_52w = safe_get(info, "fiftyTwoWeekHigh")
        if is_missing(high_52w):
            high_52w = safe_get(fast_info, "yearHigh")

        low_52w = safe_get(info, "fiftyTwoWeekLow")
        if is_missing(low_52w):
            low_52w = safe_get(fast_info, "yearLow")

        # Build basic info sheet with currency-aware formatting
        basic_sheet = pd.DataFrame(
            {
                "Metric": [
                    "Symbol",
                    "Company Name",
                    "Sector",
                    "Industry",
                    "Country",
                    "Currency",
                    "Market Capitalization",
                    "P/E Ratio",
                    "Earnings per Share",
                    "Current Price",
                    "Previous Close",
                    "Day High",
                    "Day Low",
                    "52 Week High",
                    "52 Week Low",
                ],
                "Value": [
                    symbol,
                    company_name or "Not Available",
                    sector or "Not Available",
                    industry or "Not Available",
                    country or "Not Available",
                    currency,
                    format_market_cap(market_cap, currency),
                    format_ratio(pe_ratio),
                    format_ratio(eps),
                    format_price(current_price, currency),
                    format_price(previous_close, currency),
                    format_price(day_high, currency),
                    format_price(day_low, currency),
                    format_price(high_52w, currency),
                    format_price(low_52w, currency),
                ],
            }
        )

        return {
            "success": True,
            "symbol": symbol,
            "currency": currency,
            "basic": basic_sheet,
            "balance_annual": make_sheet_ready(balance_annual, currency),
            "balance_quarterly": make_sheet_ready(balance_quarterly, currency),
            "cashflow_annual": make_sheet_ready(cashflow_annual, currency),
            "income_annual": make_sheet_ready(income_annual, currency),
            "income_quarterly": make_sheet_ready(income_quarterly, currency),
            "price_1y": build_price_sheet(price_data, currency),
        }
    except Exception as exc:
        return {
            "success": False,
            "symbol": symbol,
            "currency": currency,
            "reason": f"Unable to parse data: {exc}",
        }


def write_single_company_workbook(symbol: str, timestamp_tag: str, config: dict):
    """
    Create Excel workbook for a single company.

    Args:
        symbol: Stock symbol
        timestamp_tag: Timestamp for filename
        config: Configuration dictionary

    Returns:
        Tuple of (output_path, success, reason)
    """
    company_data = fetch_company_data(symbol, config)

    output_dir = Path(config.get("output_directory", "output_data"))
    file_name = f"{sanitize_filename(symbol)}_{timestamp_tag}.xlsx"
    output_path = output_dir / file_name

    include_sheets = config.get("include_sheets", DEFAULT_CONFIG["include_sheets"])

    if not company_data["success"]:
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            error_df = pd.DataFrame(
                {
                    "Metric": ["Symbol", "Status", "Reason"],
                    "Value": [
                        symbol,
                        "Failed",
                        company_data["reason"],
                    ],
                }
            )
            error_df.to_excel(writer, sheet_name="Basic", index=False)
            left_align_sheet(writer.sheets["Basic"])
        return output_path, False, company_data["reason"]

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        # Basic info sheet
        if include_sheets.get("basic", True):
            company_data["basic"].to_excel(writer, sheet_name="Basic", index=False)
            left_align_sheet(writer.sheets["Basic"])

        # Balance sheets
        if include_sheets.get("balance_annual", True):
            balance_annual_df = company_data["balance_annual"]
            if balance_annual_df.empty:
                pd.DataFrame({"Message": ["Not Available"]}).to_excel(
                    writer, sheet_name="Balance sheet annual", index=False
                )
            else:
                balance_annual_df.to_excel(writer, sheet_name="Balance sheet annual")
            left_align_sheet(writer.sheets["Balance sheet annual"])

        if include_sheets.get("balance_quarterly", True):
            balance_quarterly_df = company_data["balance_quarterly"]
            if balance_quarterly_df.empty:
                pd.DataFrame({"Message": ["Not Available"]}).to_excel(
                    writer, sheet_name="Balance sheet quarterly", index=False
                )
            else:
                balance_quarterly_df.to_excel(
                    writer, sheet_name="Balance sheet quarterly"
                )
            left_align_sheet(writer.sheets["Balance sheet quarterly"])

        # Cashflow
        if include_sheets.get("cashflow_annual", True):
            cashflow_annual_df = company_data["cashflow_annual"]
            if cashflow_annual_df.empty:
                pd.DataFrame({"Message": ["Not Available"]}).to_excel(
                    writer, sheet_name="Cashflow annual", index=False
                )
            else:
                cashflow_annual_df.to_excel(writer, sheet_name="Cashflow annual")
            left_align_sheet(writer.sheets["Cashflow annual"])

        # Income statements
        if include_sheets.get("income_annual", True):
            income_annual_df = company_data["income_annual"]
            if income_annual_df.empty:
                pd.DataFrame({"Message": ["Not Available"]}).to_excel(
                    writer, sheet_name="Income statement annual", index=False
                )
            else:
                income_annual_df.to_excel(writer, sheet_name="Income statement annual")
            left_align_sheet(writer.sheets["Income statement annual"])

        if include_sheets.get("income_quarterly", True):
            income_quarterly_df = company_data["income_quarterly"]
            if income_quarterly_df.empty:
                pd.DataFrame({"Message": ["Not Available"]}).to_excel(
                    writer, sheet_name="Income statement quarterly", index=False
                )
            else:
                income_quarterly_df.to_excel(
                    writer, sheet_name="Income statement quarterly"
                )
            left_align_sheet(writer.sheets["Income statement quarterly"])

        # Price data
        if include_sheets.get("price_data", True):
            price_1y_df = company_data["price_1y"]
            if price_1y_df.empty:
                pd.DataFrame({"Message": ["Not Available"]}).to_excel(
                    writer, sheet_name="Price data 1y", index=False
                )
            else:
                price_1y_df.to_excel(writer, sheet_name="Price data 1y")
            left_align_sheet(writer.sheets["Price data 1y"])

    return output_path, True, None


def write_company_workbooks(symbols: list, config: dict) -> list:
    """
    Process multiple companies and write Excel workbooks.

    Args:
        symbols: List of stock symbols
        config: Configuration dictionary

    Returns:
        List of (output_path, success, reason) tuples
    """
    output_dir = Path(config.get("output_directory", "output_data"))
    output_dir.mkdir(parents=True, exist_ok=True)

    timestamp_tag = datetime.now().strftime("%Y%m%d_%H%M%S")
    results = []

    for symbol in symbols:
        result = write_single_company_workbook(symbol, timestamp_tag, config)
        results.append(result)

    return results


def main():
    """Main entry point."""
    print("\n" + SEPARATOR)
    print("GLOBAL STOCK DATA EXPORTER")
    print("Multi-Currency Financial Data Export")
    print(SEPARATOR)

    # Load configuration
    config = load_config()

    print(f"Configuration File        : {CONFIG_FILE}")
    print(f"Input File                : {config['input_file']}")
    print(f"Output Folder             : {config['output_directory']}")
    print(f"Default Currency          : {config['default_currency']}")
    print(f"Auto-Detect Currency      : {config['auto_detect_currency']}")
    print(f"Date Range                : {config['date_range']}")

    # Read company symbols
    input_file = Path(config["input_file"])
    company_symbols = read_company_symbols(input_file)

    if not company_symbols:
        print(f"\nNo company symbols found in {input_file}")
        print("Add stock symbols to the input file and run again.")
        print(SEPARATOR)
        return

    print(f"\nCompanies Found           : {len(company_symbols)}")

    # Show detected currencies
    print("\nCurrency Detection:")
    for symbol in company_symbols:
        currency = (
            get_currency_for_symbol(symbol, config["default_currency"])
            if config["auto_detect_currency"]
            else config["default_currency"]
        )
        print(f"  {symbol:<20} → {currency}")

    print("\n" + SEPARATOR)
    print("Fetching data...")

    try:
        results = write_company_workbooks(company_symbols, config)
        print("\nExport Status: Success")
        for output_path, is_success, reason in results:
            if is_success:
                print(f"  ✓ {output_path}")
            else:
                print(f"  ⚠ {output_path} (with errors)")
                print(f"    Reason: {reason}")
    except Exception as exc:
        print("\nExport Status: Failed")
        print(f"Reason: {exc}")

    print("\n" + SEPARATOR)
    print("Done!")
    print(SEPARATOR + "\n")


if __name__ == "__main__":
    main()
