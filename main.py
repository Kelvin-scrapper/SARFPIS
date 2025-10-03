import requests
from bs4 import BeautifulSoup
import os
from urllib.parse import urljoin
from datetime import datetime

# ===== CONFIGURATION =====
HEADLESS = False  # Not applicable for requests-based approach
TARGET_URL = "https://www.resbank.co.za/en/home/publications/quarterly-bulletin1/Quarterly-Bulletin-Publication"
BASE_DETAIL_URL = "https://www.resbank.co.za/en/home/publications/publication-detail-pages/quarterly-bulletins/quarterly-bulletin-publications"
DOWNLOAD_FOLDER = "downloads"

# Search configuration - customize what to download
# We need the Statistical tables Capital Market PDF specifically
SEARCH_KEYWORDS = [
    "Statistical tables Capital Market",
    "Statistical%20tables%20Capital%20Market",
    "Capital Market",
]

# Quarterly months to check (in reverse chronological order)
QUARTERLY_MONTHS = [
    (12, 'december'),
    (9, 'september'),
    (6, 'june'),
    (3, 'march')
]

# How many years back to search
YEARS_TO_CHECK = 2

# Request timeout and retries
REQUEST_TIMEOUT = 10
MAX_RETRIES = 3
# =========================

def get_latest_report():
    """
    Navigate to SARB quarterly bulletin page and download the Statistical tables Capital Market PDF
    """
    try:
        # Create downloads folder if it doesn't exist
        download_path = os.path.abspath(DOWNLOAD_FOLDER)
        if not os.path.exists(download_path):
            os.makedirs(download_path)
            print(f"Created {download_path} folder")

        # Try to find the latest bulletin by checking recent months
        current_year = datetime.now().year
        current_month = datetime.now().month

        latest_report_url = None
        latest_report_title = None

        print(f"Searching for latest Quarterly Bulletin (Current: {datetime.now().strftime('%B %Y')})...")

        # Check current year and previous years based on configuration
        years_to_check = [current_year - i for i in range(YEARS_TO_CHECK)]

        for year in years_to_check:
            for month_num, month_name in QUARTERLY_MONTHS:
                # Skip future months in current year
                if year == current_year and month_num > current_month:
                    continue

                test_url = f"{BASE_DETAIL_URL}/{year}/{month_name}"
                print(f"Checking: {test_url}")

                # Retry logic for network resilience
                found = False
                for attempt in range(MAX_RETRIES):
                    try:
                        response = requests.head(test_url, timeout=REQUEST_TIMEOUT, allow_redirects=True)
                        if response.status_code == 200:
                            latest_report_url = test_url
                            latest_report_title = f"Quarterly Bulletin – {month_name.capitalize()} {year}"
                            print(f"[OK] Found: {latest_report_title}")
                            found = True
                            break
                        else:
                            if attempt == 0:  # Only print once
                                print(f"  Not available (Status: {response.status_code})")
                            break
                    except Exception as e:
                        if attempt < MAX_RETRIES - 1:
                            print(f"  Retry {attempt + 1}/{MAX_RETRIES}...")
                            continue
                        else:
                            print(f"  Failed after {MAX_RETRIES} attempts")
                            break

                if found:
                    break

            if latest_report_url:
                break

        if not latest_report_url:
            raise Exception("Could not find any recent Quarterly Bulletin")

        print(f"\nLatest Report Found:")
        print(f"Title: {latest_report_title}")
        print(f"URL: {latest_report_url}")

        # Fetch the report page
        print(f"\nFetching report page...")
        report_response = requests.get(latest_report_url)
        report_response.raise_for_status()

        # Parse the report page
        report_soup = BeautifulSoup(report_response.text, 'html.parser')

        # Find the download link using configured search keywords
        print(f"\nLooking for download matching keywords: {SEARCH_KEYWORDS}...")
        download_link = None
        for link in report_soup.find_all('a', href=True):
            link_text = link.get_text(strip=True)
            href = link.get('href')

            # Check if any keyword matches the link text or href
            for keyword in SEARCH_KEYWORDS:
                if keyword.lower() in link_text.lower() or keyword.lower() in href.lower():
                    download_link = link
                    print(f"  Matched keyword: '{keyword}'")
                    break

            if download_link:
                break

        if not download_link:
            # List all available PDF links for debugging
            print("\nAvailable PDF downloads on this page:")
            pdf_links = [link for link in report_soup.find_all('a', href=True) if '.pdf' in link.get('href', '').lower()]
            for idx, link in enumerate(pdf_links[:10], 1):  # Show first 10
                print(f"  {idx}. {link.get_text(strip=True)[:80]}")

            raise Exception(f"Download link not found. Searched for keywords: {SEARCH_KEYWORDS}")

        download_title = download_link.text.strip()
        download_url = urljoin(latest_report_url, download_link.get('href'))

        print(f"\nDownload Found:")
        print(f"Title: {download_title}")
        print(f"URL: {download_url}")

        # Download the PDF with retry logic
        print(f"\nDownloading PDF...")
        pdf_response = None
        for attempt in range(MAX_RETRIES):
            try:
                pdf_response = requests.get(download_url, timeout=REQUEST_TIMEOUT)
                pdf_response.raise_for_status()
                break
            except Exception as e:
                if attempt < MAX_RETRIES - 1:
                    print(f"  Download failed, retrying ({attempt + 1}/{MAX_RETRIES})...")
                    continue
                else:
                    raise Exception(f"Failed to download PDF after {MAX_RETRIES} attempts: {str(e)}")

        # Extract filename from URL
        filename = download_url.split('/')[-1].replace('%20', '_')
        filepath = os.path.join(download_path, filename)

        # Save the PDF
        with open(filepath, 'wb') as f:
            f.write(pdf_response.content)

        print(f"\nPDF successfully downloaded to: {filepath}")
        print(f"File size: {len(pdf_response.content) / 1024:.2f} KB")

        return {
            "success": True,
            "title": latest_report_title,
            "url": latest_report_url,
            "download_title": download_title,
            "download_url": download_url,
            "filepath": filepath
        }

    except Exception as e:
        print(f"Error occurred: {str(e)}")
        import traceback
        traceback.print_exc()
        return {
            "success": False,
            "error": str(e)
        }

if __name__ == "__main__":
    print("="*60)
    print("SARB Quarterly Bulletin - Latest Report Downloader")
    print("="*60)
    print(f"\nConfiguration:")
    print(f"Target URL: {TARGET_URL}")
    print(f"Download Folder: {os.path.abspath(DOWNLOAD_FOLDER)}")
    print("="*60 + "\n")

    result = get_latest_report()

    print("\n" + "="*60)
    if result["success"]:
        print("SUCCESS!")
        print(f"Report Title: {result['title']}")
        print(f"Download Title: {result['download_title']}")
        print(f"Downloaded to: {result['filepath']}")
    else:
        print("FAILED!")
        print(f"Error: {result['error']}")
    print("="*60)
