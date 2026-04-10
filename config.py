"""
Configuration file for SFA Data Extraction
Contains header mappings and file paths
"""

from pathlib import Path
from datetime import datetime

# File paths
BASE_DIR = Path(__file__).parent
DOWNLOADS_DIR = BASE_DIR / "downloads"
_YEAR = datetime.now().year
SOURCE_FILE_NEW_SAVINGS = DOWNLOADS_DIR / f"new-savings-and-net-assets-{_YEAR}.xlsx"
SOURCE_FILE_EQUITY_FUNDS = DOWNLOADS_DIR / f"equity-funds-{_YEAR}.xlsx"
TARGET_FILE_TEMPLATE = BASE_DIR / "SFA_DATA_20251110.xlsx"

# Target headers (columns A to CG) - 85 columns
# These are the output column headers for the processed data
TARGET_HEADERS = [
    "Unnamed: 0",  # A - Date column
    "SFA.NEWSAVE.EQUITY.SALES.M",  # B
    "SFA.NEWSAVE.EQUITY.REDEM.M",  # C
    "SFA.NEWSAVE.EQUITY.NETSALES.M",  # D
    "SFA.NEWSAVE.EQUITY.NETASSETS.M",  # E
    "SFA.NEWSAVE.BALANCE.SALES.M",  # F
    "SFA.NEWSAVE.BALANCE.REDEM.M",  # G
    "SFA.NEWSAVE.BALANCE.NETSALES.M",  # H
    "SFA.NEWSAVE.BALANCE.NETASSETS.M",  # I
    "SFA.NEWSAVE.LONGTERM.SALES.M",  # J
    "SFA.NEWSAVE.LONGTERM.REDEM.M",  # K
    "SFA.NEWSAVE.LONGTERM.NETSALES.M",  # L
    "SFA.NEWSAVE.LONGTERM.NETASSETS.M",  # M
    "SFA.NEWSAVE.SHORTTERM.SALES.M",  # N
    "SFA.NEWSAVE.SHORTTERM.REDEM.M",  # O
    "SFA.NEWSAVE.SHORTTERM.NETSALES.M",  # P
    "SFA.NEWSAVE.SHORTTERM.NETASSETS.M",  # Q
    "SFA.NEWSAVE.HEDGE.SALES.M",  # R
    "SFA.NEWSAVE.HEDGE.REDEM.M",  # S
    "SFA.NEWSAVE.HEDGE.NETSALES.M",  # T
    "SFA.NEWSAVE.HEDGE.NETASSETS.M",  # U
    "SFA.NEWSAVE.OTHER.SALES.M",  # V
    "SFA.NEWSAVE.OTHER.REDEM.M",  # W
    "SFA.NEWSAVE.OTHER.NETSALES.M",  # X
    "SFA.NEWSAVE.OTHER.NETASSETS.M",  # Y
    "SFA.NEWSAVE.TOTAL.SALES.M",  # Z
    "SFA.NEWSAVE.TOTAL.REDEM.M",  # AA
    "SFA.NEWSAVE.TOTAL.NETSALES.M",  # AB
    "SFA.NEWSAVE.TOTAL.NETASSETS.M",  # AC
    "SFA.NETSALE.SWE.SALES.M",  # AD
    "SFA.NETSALE.SWE.REDEM.M",  # AE
    "SFA.NETSALE.SWE.NETSALES.M",  # AF
    "SFA.NETSALE.SWE.NETASSETS.M",  # AG
    "SFA.NETSALE.NORDIC.SALES.M",  # AH
    "SFA.NETSALE.NORDIC.REDEM.M",  # AI
    "SFA.NETSALE.NORDIC.NETSALES.M",  # AJ
    "SFA.NETSALE.NORDIC.NETASSETS.M",  # AK
    "SFA.NETSALE.EASTEURP.SALES.M",  # AL
    "SFA.NETSALE.EASTEURP.REDEM.M",  # AM
    "SFA.NETSALE.EASTEURP.NETSALES.M",  # AN
    "SFA.NETSALE.EASTEURP.NETASSETS.M",  # AO
    "SFA.NETSALE.EURP.SALES.M",  # AP
    "SFA.NETSALE.EURP.REDEM.M",  # AQ
    "SFA.NETSALE.EURP.NETSALES.M",  # AR
    "SFA.NETSALE.EURP.NETASSETS.M",  # AS
    "SFA.NETSALE.GLOBAL.SALES.M",  # AT
    "SFA.NETSALE.GLOBAL.REDEM.M",  # AU
    "SFA.NETSALE.GLOBAL.NETSALES.M",  # AV
    "SFA.NETSALE.GLOBAL.NETASSETS.M",  # AW
    "SFA.NETSALE.SWEGLOBAL.SALES.M",  # AX
    "SFA.NETSALE.SWEGLOBAL.REDEM.M",  # AY
    "SFA.NETSALE.SWEGLOBAL.NETSALES.M",  # AZ
    "SFA.NETSALE.SWEGLOBAL.NETASSETS.M",  # BA
    "SFA.NETSALE.NRAM.SALES.M",  # BB
    "SFA.NETSALE.NRAM.REDEM.M",  # BC
    "SFA.NETSALE.NRAM.NETSALES.M",  # BD
    "SFA.NETSALE.NRAM.NETASSETS.M",  # BE
    "SFA.NETSALE.IND.SALES.M",  # BF
    "SFA.NETSALE.IND.REDEM.M",  # BG
    "SFA.NETSALE.IND.NETSALES.M",  # BH
    "SFA.NETSALE.IND.NETASSETS.M",  # BI
    "SFA.NETSALE.CHN.SALES.M",  # BJ
    "SFA.NETSALE.CHN.REDEM.M",  # BK
    "SFA.NETSALE.CHN.NETSALES.M",  # BL
    "SFA.NETSALE.CHN.NETASSETS.M",  # BM
    "SFA.NETSALE.JPN.SALES.M",  # BN
    "SFA.NETSALE.JPN.REDEM.M",  # BO
    "SFA.NETSALE.JPN.NETSALES.M",  # BP
    "SFA.NETSALE.JPN.NETASSETS.M",  # BQ
    "SFA.NETSALE.AIS.SALES.M",  # BR
    "SFA.NETSALE.AIS.REDEM.M",  # BS
    "SFA.NETSALE.AIS.NETSALES.M",  # BT
    "SFA.NETSALE.AIS.NETASSETS.M",  # BU
    "SFA.NETSALE.OTHER.SALES.M",  # BV
    "SFA.NETSALE.OTHER.REDEM.M",  # BW
    "SFA.NETSALE.OTHER.NETSALES.M",  # BX
    "SFA.NETSALE.OTHER.NETASSETS.M",  # BY
    "SFA.NETSALE.SECTOR.SALES.M",  # BZ
    "SFA.NETSALE.SECTOR.REDEM.M",  # CA
    "SFA.NETSALE.SECTOR.NETSALES.M",  # CB
    "SFA.NETSALE.SECTOR.NETASSETS.M",  # CC
    "SFA.NETSALE.EQUITYTOTAL.SALES.M",  # CD
    "SFA.NETSALE.EQUITYTOTAL.REDEM.M",  # CE
    "SFA.NETSALE.EQUITYTOTAL.NETSALES.M",  # CF
    "SFA.NETSALE.EQUITYTOTAL.NETASSETS.M",  # CG
]

# Column letter mapping for reference
COLUMN_LETTERS = [
    'A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M',
    'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z',
    'AA', 'AB', 'AC', 'AD', 'AE', 'AF', 'AG', 'AH', 'AI', 'AJ', 'AK',
    'AL', 'AM', 'AN', 'AO', 'AP', 'AQ', 'AR', 'AS', 'AT', 'AU', 'AV', 'AW',
    'AX', 'AY', 'AZ', 'BA', 'BB', 'BC', 'BD', 'BE', 'BF', 'BG', 'BH', 'BI',
    'BJ', 'BK', 'BL', 'BM', 'BN', 'BO', 'BP', 'BQ', 'BR', 'BS', 'BT', 'BU',
    'BV', 'BW', 'BX', 'BY', 'BZ', 'CA', 'CB', 'CC', 'CD', 'CE', 'CF', 'CG'
]

# Source data description texts from the downloaded files
# These will be used to map source data to target headers
SOURCE_DATA_MAPPING = {
    # From new-savings-and-net-assets-2025.xlsx
    "new_savings": {
        "SFA.NEWSAVE.EQUITY.SALES.M": "New savings and net assets: Equity funds: Sales",
        "SFA.NEWSAVE.EQUITY.REDEM.M": "New savings and net assets: Equity funds: Redemption",
        "SFA.NEWSAVE.EQUITY.NETSALES.M": "New savings and net assets: Equity funds: Net sales",
        "SFA.NEWSAVE.EQUITY.NETASSETS.M": "New savings and net assets: Equity funds: Net assets",
        "SFA.NEWSAVE.BALANCE.SALES.M": "New savings and net assets: Balanced funds: Sales",
        "SFA.NEWSAVE.BALANCE.REDEM.M": "New savings and net assets: Balanced funds: Redemption",
        "SFA.NEWSAVE.BALANCE.NETSALES.M": "New savings and net assets: Balanced funds: Net sales",
        "SFA.NEWSAVE.BALANCE.NETASSETS.M": "New savings and net assets: Balanced funds: Net assets",
        "SFA.NEWSAVE.LONGTERM.SALES.M": "New savings and net assets: Long term fixed income funds: Sales",
        "SFA.NEWSAVE.LONGTERM.REDEM.M": "New savings and net assets: Long term fixed income funds: Redemption",
        "SFA.NEWSAVE.LONGTERM.NETSALES.M": "New savings and net assets: Long term fixed income funds: Net sales",
        "SFA.NEWSAVE.LONGTERM.NETASSETS.M": "New savings and net assets: Long term fixed income funds: Net assets",
        "SFA.NEWSAVE.SHORTTERM.SALES.M": "New savings and net assets: Short term fixed income funds: Sales",
        "SFA.NEWSAVE.SHORTTERM.REDEM.M": "New savings and net assets: Short term fixed income funds: Redemption",
        "SFA.NEWSAVE.SHORTTERM.NETSALES.M": "New savings and net assets: Short term fixed income funds: Net sales",
        "SFA.NEWSAVE.SHORTTERM.NETASSETS.M": "New savings and net assets: Short term fixed income funds: Net assets",
        "SFA.NEWSAVE.HEDGE.SALES.M": "New savings and net assets: Hedge funds: Sales",
        "SFA.NEWSAVE.HEDGE.REDEM.M": "New savings and net assets: Hedge funds: Redemption",
        "SFA.NEWSAVE.HEDGE.NETSALES.M": "New savings and net assets: Hedge funds: Net sales",
        "SFA.NEWSAVE.HEDGE.NETASSETS.M": "New savings and net assets: Hedge funds: Net assets",
        "SFA.NEWSAVE.OTHER.SALES.M": "New savings and net assets: Other funds: Sales",
        "SFA.NEWSAVE.OTHER.REDEM.M": "New savings and net assets: Other funds: Redemption",
        "SFA.NEWSAVE.OTHER.NETSALES.M": "New savings and net assets: Other funds: Net sales",
        "SFA.NEWSAVE.OTHER.NETASSETS.M": "New savings and net assets: Other funds: Net assets",
        "SFA.NEWSAVE.TOTAL.SALES.M": "New savings and net assets: TOTAL: Sales",
        "SFA.NEWSAVE.TOTAL.REDEM.M": "New savings and net assets: TOTAL: Redemption",
        "SFA.NEWSAVE.TOTAL.NETSALES.M": "New savings and net assets: TOTAL: Net sales",
        "SFA.NEWSAVE.TOTAL.NETASSETS.M": "New savings and net assets: TOTAL: Net assets",
    },
    # From equity-funds-2025.xlsx
    "equity_funds": {
        "SFA.NETSALE.SWE.SALES.M": "Net sales and net assets of equity funds: Sweden: Sales",
        "SFA.NETSALE.SWE.REDEM.M": "Net sales and net assets of equity funds: Sweden: Redemption",
        "SFA.NETSALE.SWE.NETSALES.M": "Net sales and net assets of equity funds: Sweden: Net sales",
        "SFA.NETSALE.SWE.NETASSETS.M": "Net sales and net assets of equity funds: Sweden: Net assets",
        "SFA.NETSALE.NORDIC.SALES.M": "Net sales and net assets of equity funds: Nordic: Sales",
        "SFA.NETSALE.NORDIC.REDEM.M": "Net sales and net assets of equity funds: Nordic: Redemption",
        "SFA.NETSALE.NORDIC.NETSALES.M": "Net sales and net assets of equity funds: Nordic: Net sales",
        "SFA.NETSALE.NORDIC.NETASSETS.M": "Net sales and net assets of equity funds: Nordic: Net assets",
        "SFA.NETSALE.EASTEURP.SALES.M": "Net sales and net assets of equity funds: Eastern Europe: Sales",
        "SFA.NETSALE.EASTEURP.REDEM.M": "Net sales and net assets of equity funds: Eastern Europe: Redemption",
        "SFA.NETSALE.EASTEURP.NETSALES.M": "Net sales and net assets of equity funds: Eastern Europe: Net sales",
        "SFA.NETSALE.EASTEURP.NETASSETS.M": "Net sales and net assets of equity funds: Eastern Europe: Net assets",
        "SFA.NETSALE.EURP.SALES.M": "Net sales and net assets of equity funds: Europe: Sales",
        "SFA.NETSALE.EURP.REDEM.M": "Net sales and net assets of equity funds: Europe: Redemption",
        "SFA.NETSALE.EURP.NETSALES.M": "Net sales and net assets of equity funds: Europe: Net sales",
        "SFA.NETSALE.EURP.NETASSETS.M": "Net sales and net assets of equity funds: Europe: Net assets",
        "SFA.NETSALE.GLOBAL.SALES.M": "Net sales and net assets of equity funds: Global: Sales",
        "SFA.NETSALE.GLOBAL.REDEM.M": "Net sales and net assets of equity funds: Global: Redemption",
        "SFA.NETSALE.GLOBAL.NETSALES.M": "Net sales and net assets of equity funds: Global: Net sales",
        "SFA.NETSALE.GLOBAL.NETASSETS.M": "Net sales and net assets of equity funds: Global: Net assets",
        "SFA.NETSALE.SWEGLOBAL.SALES.M": "Net sales and net assets of equity funds: Sweden & Global: Sales",
        "SFA.NETSALE.SWEGLOBAL.REDEM.M": "Net sales and net assets of equity funds: Sweden & Global: Redemption",
        "SFA.NETSALE.SWEGLOBAL.NETSALES.M": "Net sales and net assets of equity funds: Sweden & Global: Net sales",
        "SFA.NETSALE.SWEGLOBAL.NETASSETS.M": "Net sales and net assets of equity funds: Sweden & Global: Net assets",
        "SFA.NETSALE.NRAM.SALES.M": "Net sales and net assets of equity funds: North America: Sales",
        "SFA.NETSALE.NRAM.REDEM.M": "Net sales and net assets of equity funds: North America: Redemption",
        "SFA.NETSALE.NRAM.NETSALES.M": "Net sales and net assets of equity funds: North America: Net sales",
        "SFA.NETSALE.NRAM.NETASSETS.M": "Net sales and net assets of equity funds: North America: Net assets",
        "SFA.NETSALE.IND.SALES.M": "Net sales and net assets of equity funds: India: Sales",
        "SFA.NETSALE.IND.REDEM.M": "Net sales and net assets of equity funds: India: Redemption",
        "SFA.NETSALE.IND.NETSALES.M": "Net sales and net assets of equity funds: India: Net sales",
        "SFA.NETSALE.IND.NETASSETS.M": "Net sales and net assets of equity funds: India: Net assets",
        "SFA.NETSALE.CHN.SALES.M": "Net sales and net assets of equity funds: China: Sales",
        "SFA.NETSALE.CHN.REDEM.M": "Net sales and net assets of equity funds: China: Redemption",
        "SFA.NETSALE.CHN.NETSALES.M": "Net sales and net assets of equity funds: China: Net sales",
        "SFA.NETSALE.CHN.NETASSETS.M": "Net sales and net assets of equity funds: China: Net assets",
        "SFA.NETSALE.JPN.SALES.M": "Net sales and net assets of equity funds: Japan: Sales",
        "SFA.NETSALE.JPN.REDEM.M": "Net sales and net assets of equity funds: Japan: Redemption",
        "SFA.NETSALE.JPN.NETSALES.M": "Net sales and net assets of equity funds: Japan: Net sales",
        "SFA.NETSALE.JPN.NETASSETS.M": "Net sales and net assets of equity funds: Japan: Net assets",
        "SFA.NETSALE.AIS.SALES.M": "Net sales and net assets of equity funds: Asia: Sales",
        "SFA.NETSALE.AIS.REDEM.M": "Net sales and net assets of equity funds: Asia: Redemption",
        "SFA.NETSALE.AIS.NETSALES.M": "Net sales and net assets of equity funds: Asia: Net sales",
        "SFA.NETSALE.AIS.NETASSETS.M": "Net sales and net assets of equity funds: Asia: Net assets",
        "SFA.NETSALE.OTHER.SALES.M": "Net sales and net assets of equity funds: Other markets: Sales",
        "SFA.NETSALE.OTHER.REDEM.M": "Net sales and net assets of equity funds: Other markets: Redemption",
        "SFA.NETSALE.OTHER.NETSALES.M": "Net sales and net assets of equity funds: Other markets: Net sales",
        "SFA.NETSALE.OTHER.NETASSETS.M": "Net sales and net assets of equity funds: Other markets: Net assets",
        "SFA.NETSALE.SECTOR.SALES.M": "Net sales and net assets of equity funds: Sector: Sales",
        "SFA.NETSALE.SECTOR.REDEM.M": "Net sales and net assets of equity funds: Sector: Redemption",
        "SFA.NETSALE.SECTOR.NETSALES.M": "Net sales and net assets of equity funds: Sector: Net sales",
        "SFA.NETSALE.SECTOR.NETASSETS.M": "Net sales and net assets of equity funds: Sector: Net assets",
        "SFA.NETSALE.EQUITYTOTAL.SALES.M": "Net sales and net assets of equity funds: EQUITY FUNDS TOTAL: Sales",
        "SFA.NETSALE.EQUITYTOTAL.REDEM.M": "Net sales and net assets of equity funds: EQUITY FUNDS TOTAL: Redemption",
        "SFA.NETSALE.EQUITYTOTAL.NETSALES.M": "Net sales and net assets of equity funds: EQUITY FUNDS TOTAL: Net sales",
        "SFA.NETSALE.EQUITYTOTAL.NETASSETS.M": "Net sales and net assets of equity funds: EQUITY FUNDS TOTAL: Net assets",
    }
}

# Excel parsing configuration
EXCEL_CONFIG = {
    "skip_rows": 0,  # Number of rows to skip at the beginning
    "header_row": 0,  # Which row contains headers (0-indexed)
    "date_column": "Unnamed: 0",  # Column containing dates
    "date_format": "%Y-%m",  # Expected date format (e.g., "2025-07")
}
