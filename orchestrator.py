"""
SARFPIS Data Processing Orchestrator

This script coordinates the entire data pipeline:
1. Downloads the latest quarterly bulletin PDF from SARB
2. Extracts and maps retirement fund data to SAFPIS format
3. Outputs formatted Excel file

Usage:
    python orchestrator.py

Output:
    - downloads/: Contains downloaded PDF files
    - output/: Contains mapped SAFPIS Excel files
"""

import os
import sys
import subprocess
from datetime import datetime


def print_banner(message):
    """Print a formatted banner"""
    print("\n" + "=" * 80)
    print(message.center(80))
    print("=" * 80 + "\n")


def run_script(script_name, description):
    """
    Run a Python script and handle errors

    Args:
        script_name: Name of the Python script to run
        description: Description of what the script does

    Returns:
        bool: True if successful, False otherwise
    """
    print(f"[STEP] {description}")
    print(f"  Running: {script_name}")

    try:
        # Run the script as a subprocess
        result = subprocess.run(
            [sys.executable, script_name],
            capture_output=True,
            text=True,
            check=True
        )

        # Print output
        if result.stdout:
            print(result.stdout)

        print(f"[OK] {description} completed successfully\n")
        return True

    except subprocess.CalledProcessError as e:
        print(f"\n[ERROR] {description} failed!")
        print(f"Error message: {e.stderr}")
        return False
    except Exception as e:
        print(f"\n[ERROR] Unexpected error: {e}")
        return False


def main():
    """Main orchestration function"""
    start_time = datetime.now()

    print_banner("SARFPIS DATA PROCESSING PIPELINE")

    print(f"Started at: {start_time.strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"Working directory: {os.getcwd()}\n")

    # Step 1: Download PDF
    print_banner("STEP 1: DOWNLOAD QUARTERLY BULLETIN")
    if not run_script("main.py", "Download latest SARB quarterly bulletin PDF"):
        print("\n[ABORT] Pipeline stopped due to download failure")
        return 1

    # Step 2: Extract and map data
    print_banner("STEP 2: EXTRACT AND MAP DATA")
    if not run_script("map.py", "Extract data from PDF and map to SAFPIS format"):
        print("\n[ABORT] Pipeline stopped due to mapping failure")
        return 1

    # Success summary
    end_time = datetime.now()
    duration = (end_time - start_time).total_seconds()

    print_banner("PIPELINE COMPLETED SUCCESSFULLY")

    print(f"Finished at: {end_time.strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"Total duration: {duration:.2f} seconds")
    print(f"\nOutput files:")
    print(f"  - PDF: downloads/")
    print(f"  - Excel: output/")

    return 0


if __name__ == "__main__":
    exit_code = main()
    sys.exit(exit_code)
