# Fund Statistics Downloader

Python script to automatically download fund statistics Excel files from fondbolagen.se

## Setup

1. Install Python dependencies:
```bash
pip install -r requirements.txt
```

2. Install Playwright browsers:
```bash
playwright install chromium
```

## Usage

### Basic Usage

Run the script to download all files for the current year (2025):
```bash
python download_fund_statistics.py
```

### Advanced Usage

```python
from download_fund_statistics import FundStatisticsDownloader

# Create downloader
downloader = FundStatisticsDownloader(download_dir="my_downloads")

# Download all files for a specific year
downloads = downloader.download_all(year=2025, headless=True)

# Download specific files
specific_files = [
    "New Savings and Net Assets 2025",
    "Equity funds 2025"
]
downloads = downloader.download_specific_files(specific_files, headless=False)
```

## Features

- Downloads fund statistics Excel files automatically
- Validates successful downloads with file size verification
- Saves files to a custom directory
- Can run in headless or visible browser mode
- Provides detailed download progress and summary
- Returns download metadata (filename, path, size, timestamp)

## Output

Files are downloaded to the `downloads/` directory by default.

Example output:
```
Fund Statistics Downloader
============================================================

Navigating to https://fondbolagen.se/...
✓ Page loaded successfully

Starting download: New Savings and Net Assets 2025
✓ Downloaded: new-savings-and-net-assets-2025.xlsx (88,006 bytes)
Starting download: Equity funds 2025
✓ Downloaded: equity-funds-2025.xlsx (98,519 bytes)

============================================================
Download Summary: 2/2 files successful
============================================================
```
