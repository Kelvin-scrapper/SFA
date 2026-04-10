"""
SFA Data Pipeline Orchestrator
Runs the complete data extraction pipeline:
1. Downloads latest Excel files from fondbolagen.se
2. Extracts and transforms data
3. Outputs to Excel file with standardized format
"""

import sys
from pathlib import Path
from datetime import datetime


def print_header(title):
    """Print formatted section header"""
    print("\n" + "=" * 80)
    print(f"  {title}")
    print("=" * 80 + "\n")


def run_pipeline():
    """Execute the complete SFA data extraction pipeline"""

    print("\n" + "=" * 80)
    print("  SFA DATA EXTRACTION PIPELINE")
    print("  Swedish Investment Fund Association - Automated Data Extraction")
    print("=" * 80)
    print(f"  Started: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 80)

    # Step 1: Download latest files
    print_header("STEP 1/2: Downloading Latest Files")
    try:
        from download_fund_statistics import FundStatisticsDownloader

        downloader = FundStatisticsDownloader()
        downloads = downloader.download_latest()

        if not downloads:
            print("[FAIL] No files were downloaded. Pipeline aborted.")
            return False

        print(f"\n[OK] Downloaded {len(downloads)} file(s) successfully")

    except Exception as e:
        print(f"[FAIL] Download failed: {e}")
        return False

    # Step 2: Extract and transform data
    print_header("STEP 2/2: Extracting and Transforming Data")
    try:
        from data_extractor import DataExtractor

        extractor = DataExtractor(output_dir="output")
        df = extractor.extract_and_save()

        if df is None or len(df) == 0:
            print("[FAIL] No data was extracted. Pipeline aborted.")
            return False

        print(f"\n[OK] Data extraction completed successfully")

    except Exception as e:
        print(f"[FAIL] Extraction failed: {e}")
        import traceback
        traceback.print_exc()
        return False

    # Pipeline completed
    print("\n" + "=" * 80)
    print("  PIPELINE COMPLETED SUCCESSFULLY")
    print("=" * 80)
    print(f"  Finished: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"  Total rows: {len(df)}")
    print(f"  Total columns: {len(df.columns)}")
    print("=" * 80 + "\n")

    return True


def main():
    """Main entry point"""
    success = run_pipeline()

    if not success:
        print("\n[FAIL] Pipeline failed. Please check the errors above.")
        sys.exit(1)
    else:
        print("[OK] Pipeline completed successfully!")
        sys.exit(0)


if __name__ == "__main__":
    main()
