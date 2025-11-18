"""
Fund Statistics Downloader
Downloads Excel files from fondbolagen.se using Playwright
Automatically finds and downloads the latest files without hardcoding years
"""

from playwright.sync_api import sync_playwright, Page
import re
from datetime import datetime
from pathlib import Path


class FundStatisticsDownloader:
    def __init__(self, download_dir: str = "downloads"):
        """
        Initialize the downloader

        Args:
            download_dir: Directory to save downloaded files
        """
        self.base_url = "https://fondbolagen.se/en/Facts_Indices/new-savings-and-assets-under-management-monthly-statistics/"
        self.download_dir = Path(download_dir)
        self.download_dir.mkdir(exist_ok=True)
        self.section_heading = "New savings and net assets of funds statistics"

    def find_latest_links(self, page: Page) -> dict:
        """
        Find the latest download links for New Savings and Equity Funds

        Args:
            page: Playwright page object

        Returns:
            Dictionary with link texts for latest files
        """
        print("Searching for latest files...")

        # Verify the section exists
        page.get_by_role("heading", name=self.section_heading).wait_for(state="visible", timeout=5000)

        # Get all links on the page
        all_links = page.get_by_role("link").all()

        # Pattern to match file names with years
        new_savings_pattern = re.compile(r"New Savings and Net Assets (\d{4})", re.IGNORECASE)
        equity_funds_pattern = re.compile(r"Equity funds (\d{4})", re.IGNORECASE)

        # Find all matching links and extract years
        new_savings_links = []
        equity_funds_links = []

        for link in all_links:
            try:
                link_text = link.inner_text()

                # Check for New Savings links
                match = new_savings_pattern.search(link_text)
                if match:
                    year = int(match.group(1))
                    new_savings_links.append((year, link_text))

                # Check for Equity Funds links
                match = equity_funds_pattern.search(link_text)
                if match:
                    year = int(match.group(1))
                    equity_funds_links.append((year, link_text))
            except:
                continue

        # Sort by year and get the latest
        latest_files = {}

        if new_savings_links:
            new_savings_links.sort(reverse=True)
            latest_year, latest_link = new_savings_links[0]
            latest_files['new_savings'] = {
                'link_text': latest_link,
                'year': latest_year
            }
            print(f"[OK] Found latest New Savings file: {latest_link}")
        else:
            print("[FAIL] No New Savings files found")

        if equity_funds_links:
            equity_funds_links.sort(reverse=True)
            latest_year, latest_link = equity_funds_links[0]
            latest_files['equity_funds'] = {
                'link_text': latest_link,
                'year': latest_year
            }
            print(f"[OK] Found latest Equity Funds file: {latest_link}")
        else:
            print("[FAIL] No Equity Funds files found")

        return latest_files

    def download_file(self, page: Page, link_text: str) -> dict:
        """
        Download a single file from the page

        Args:
            page: Playwright page object
            link_text: Text of the link to click

        Returns:
            Dictionary with download information
        """
        print(f"Starting download: {link_text}")

        # Wait for download to start
        with page.expect_download() as download_info:
            page.get_by_role("link", name=link_text).click()

        download = download_info.value
        filename = download.suggested_filename

        # Save to our downloads directory
        save_path = self.download_dir / filename
        download.save_as(save_path)

        file_size = save_path.stat().st_size
        print(f"[OK] Downloaded: {filename} ({file_size:,} bytes)")

        return {
            "filename": filename,
            "path": str(save_path),
            "size": file_size,
            "timestamp": datetime.now().isoformat()
        }

    def download_latest(self, headless: bool = True) -> list:
        """
        Download the latest fund statistics files automatically

        Args:
            headless: Run browser in headless mode

        Returns:
            List of downloaded files information
        """
        downloads = []

        with sync_playwright() as playwright:
            # Launch browser
            browser = playwright.chromium.launch(headless=headless)
            context = browser.new_context()
            page = context.new_page()

            try:
                # Navigate to the page
                print(f"Navigating to {self.base_url}")
                page.goto(self.base_url, wait_until="domcontentloaded")

                # Verify page loaded
                heading = page.get_by_role("heading", name=self.section_heading)
                heading.wait_for(state="visible", timeout=10000)
                print("[OK] Page loaded successfully\n")

                # Find latest files dynamically
                latest_files = self.find_latest_links(page)

                if not latest_files:
                    print("[FAIL] No files found to download")
                    return downloads

                print()  # Add spacing

                # Download each found file
                for file_type, file_info in latest_files.items():
                    try:
                        download_info = self.download_file(page, file_info['link_text'])
                        download_info['file_type'] = file_type
                        download_info['year'] = file_info['year']
                        downloads.append(download_info)
                    except Exception as e:
                        print(f"[FAIL] Failed to download '{file_info['link_text']}': {e}")

                print(f"\n{'='*60}")
                print(f"Download Summary: {len(downloads)} file(s) downloaded successfully")
                print(f"{'='*60}")

            finally:
                browser.close()

        return downloads

    def download_specific_files(self, file_names: list, headless: bool = True) -> list:
        """
        Download specific files by name

        Args:
            file_names: List of file link names to download
            headless: Run browser in headless mode

        Returns:
            List of downloaded files information
        """
        downloads = []

        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(headless=headless)
            context = browser.new_context()
            page = context.new_page()

            try:
                print(f"Navigating to {self.base_url}")
                page.goto(self.base_url, wait_until="domcontentloaded")

                heading = page.get_by_role("heading", name="New savings and net assets of funds statistics")
                heading.wait_for(state="visible", timeout=10000)
                print("[OK] Page loaded successfully\n")

                for link_text in file_names:
                    try:
                        download_info = self.download_file(page, link_text)
                        downloads.append(download_info)
                    except Exception as e:
                        print(f"[FAIL] Failed to download '{link_text}': {e}")

            finally:
                browser.close()

        return downloads


def main():
    """Main function"""
    print("="*60)
    print("Fund Statistics Downloader - Latest Files")
    print("="*60 + "\n")

    # Create downloader instance
    downloader = FundStatisticsDownloader(download_dir="downloads")

    # Download the latest files automatically
    downloads = downloader.download_latest(headless=True)

    # Print results
    if downloads:
        print("\nDownloaded Files:")
        for idx, file_info in enumerate(downloads, 1):
            print(f"{idx}. {file_info['filename']}")
            print(f"   Type: {file_info['file_type']}")
            print(f"   Year: {file_info['year']}")
            print(f"   Path: {file_info['path']}")
            print(f"   Size: {file_info['size']:,} bytes")
            print(f"   Time: {file_info['timestamp']}")
            print()
    else:
        print("\n[FAIL] No files were downloaded")


if __name__ == "__main__":
    main()
