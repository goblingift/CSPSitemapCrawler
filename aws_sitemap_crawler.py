import re
import time
import random
import requests
from urllib.parse import urlparse
from xml.etree import ElementTree as ET
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from datetime import datetime

# Configuration
MAX_PAGES = 20000  # Maximum number of pages to crawl
BASE_URL = "https://docs.aws.amazon.com/sitemap_index.xml"

# Language/country code patterns to exclude
LANGUAGE_PATTERN = re.compile(r'/[a-z]{2}_[a-z]{2}/', re.IGNORECASE)

# Data storage
crawled_pages = []
found_urls = set()
ignored_urls = set()
crawl_results = {}  # Maps sitemap URL to list of found URLs
sitemap_queue = []  # Queue of sitemaps to crawl


def wait_random():
    """Wait a random time between 0.4 and 3 seconds"""
    time.sleep(random.uniform(0.4, 3.0))


def has_language_code(url):
    """Check if URL contains language/country code pattern like /fr_fr/ or /ja_jp/"""
    return LANGUAGE_PATTERN.search(url) is not None


def parse_sitemap_xml(xml_content):
    """Parse sitemap XML and extract URLs"""
    urls = []
    try:
        root = ET.fromstring(xml_content)
        # Handle namespace
        ns = {'ns': 'http://www.sitemaps.org/schemas/sitemap/0.9'}

        # Check if it's a sitemap index or regular sitemap
        for sitemap in root.findall('ns:sitemap/ns:loc', ns):
            urls.append(sitemap.text)

        for url in root.findall('ns:url/ns:loc', ns):
            urls.append(url.text)

    except Exception as e:
        print(f"Error parsing XML: {e}")

    return urls


def fetch_sitemap(url):
    """Fetch sitemap XML content using requests"""
    try:
        response = requests.get(url, timeout=30)
        response.raise_for_status()
        return response.content
    except Exception as e:
        print(f"  Error fetching {url}: {e}")
        return None


def process_single_sitemap(url, pages_crawled):
    """Process a single sitemap URL (non-recursive)"""
    print(f"\nCrawling [{pages_crawled + 1}/{MAX_PAGES}]: {url}")

    # Fetch the sitemap content
    xml_content = fetch_sitemap(url)
    if xml_content is None:
        return 0  # Return 0 new sitemaps found

    wait_random()
    crawled_pages.append(url)

    # Parse the sitemap
    urls = parse_sitemap_xml(xml_content)
    current_sitemap_results = []
    new_sitemaps = []

    print(f"  Found {len(urls)} URLs in sitemap")

    for found_url in urls:
        if not found_url:
            continue

        # Check for language/country code
        if has_language_code(found_url):
            ignored_urls.add(found_url)
            continue

        # Check if it's another sitemap (recursive check)
        if found_url.endswith('/sitemap.xml') or 'sitemap' in found_url.lower():
            # Only add if not already in queue or crawled
            if found_url not in sitemap_queue and found_url not in crawled_pages:
                new_sitemaps.append(found_url)

        # Check if it's an HTML page
        elif found_url.endswith('.html'):
            found_urls.add(found_url)
            current_sitemap_results.append(found_url)

    # Store results for this sitemap
    if current_sitemap_results:
        crawl_results[url] = current_sitemap_results
        print(f"  Collected {len(current_sitemap_results)} valid HTML URLs")
    else:
        print(f"  Collected 0 valid HTML URLs")

    # Log how many sitemap references were found in THIS sitemap
    print(f"  Found {len(new_sitemaps)} reference(s) to other sitemaps in this sitemap.xml")

    return new_sitemaps


def crawl_all_sitemaps():
    """Main crawling loop - iterative approach to avoid recursion issues"""
    pages_crawled = 0

    # Start with base URL
    sitemap_queue.append(BASE_URL)

    while sitemap_queue and pages_crawled < MAX_PAGES:
        # Get next sitemap from queue
        current_url = sitemap_queue.pop(0)

        # Process this sitemap
        new_sitemaps = process_single_sitemap(current_url, pages_crawled)
        pages_crawled += 1

        # Add newly discovered sitemaps to the queue
        sitemap_queue.extend(new_sitemaps)

        # Log remaining sitemaps
        print(f"  📋 Remaining sitemap.xml files to crawl: {len(sitemap_queue)}")


def export_to_excel(filename="aws_sitemap_results.xlsx"):
    """Export results to Excel file with multiple sheets"""
    print(f"\nExporting results to {filename}...")

    wb = Workbook()

    # Remove default sheet
    if 'Sheet' in wb.sheetnames:
        wb.remove(wb['Sheet'])

    # Create Overview sheet
    ws_overview = wb.create_sheet("Overview", 0)

    # Style for headers
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")

    # Overview data
    overview_data = [
        ["Metric", "Value"],
        ["Number of crawled pages", len(crawled_pages)],
        ["Number of found unique URLs", len(found_urls)],
        ["Number of ignored URLs (with language codes)", len(ignored_urls)],
        ["Crawl timestamp", datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
        ["Max pages limit", MAX_PAGES]
    ]

    for row_idx, row_data in enumerate(overview_data, start=1):
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws_overview.cell(row=row_idx, column=col_idx, value=value)
            if row_idx == 1:
                cell.fill = header_fill
                cell.font = header_font
            if col_idx == 1:
                cell.font = Font(bold=True)

    # Adjust column widths
    ws_overview.column_dimensions['A'].width = 45
    ws_overview.column_dimensions['B'].width = 20

    # Create Crawler Results sheet
    ws_results = wb.create_sheet("Crawler Results", 1)

    # Headers
    ws_results['A1'] = "Sitemap URL"
    ws_results['B1'] = "Found HTML URLs"
    ws_results['A1'].fill = header_fill
    ws_results['A1'].font = header_font
    ws_results['B1'].fill = header_fill
    ws_results['B1'].font = header_font

    # Populate results
    current_row = 2
    for sitemap_url, html_urls in crawl_results.items():
        # Write sitemap URL in first row
        cell = ws_results.cell(row=current_row, column=1, value=sitemap_url)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(vertical='top')

        # Write all HTML URLs
        for idx, html_url in enumerate(html_urls):
            ws_results.cell(row=current_row + idx, column=2, value=html_url)

        current_row += len(html_urls) + 1  # Add spacing between sitemaps

    # Adjust column widths
    ws_results.column_dimensions['A'].width = 80
    ws_results.column_dimensions['B'].width = 80

    # Create All Found URLs sheet
    ws_all_urls = wb.create_sheet("All Found URLs", 2)
    ws_all_urls['A1'] = "URL"
    ws_all_urls['A1'].fill = header_fill
    ws_all_urls['A1'].font = header_font

    for idx, url in enumerate(sorted(found_urls), start=2):
        ws_all_urls.cell(row=idx, column=1, value=url)

    ws_all_urls.column_dimensions['A'].width = 100

    # Create Ignored URLs sheet
    ws_ignored = wb.create_sheet("Ignored URLs", 3)
    ws_ignored['A1'] = "URL (with language/country code)"
    ws_ignored['A1'].fill = header_fill
    ws_ignored['A1'].font = header_font

    for idx, url in enumerate(sorted(ignored_urls), start=2):
        ws_ignored.cell(row=idx, column=1, value=url)

    ws_ignored.column_dimensions['A'].width = 100

    # Save workbook
    wb.save(filename)
    print(f"Results exported successfully to {filename}")


def main():
    """Main function to run the crawler"""
    print("=" * 80)
    print("AWS Documentation Sitemap Crawler")
    print("=" * 80)
    print(f"Base URL: {BASE_URL}")
    print(f"Max pages to crawl: {MAX_PAGES}")
    print(f"Random wait time: 0.4 - 3.0 seconds")
    print("=" * 80)

    try:
        # Start crawling with iterative approach
        crawl_all_sitemaps()

    except Exception as e:
        print(f"\nError during crawling: {e}")
        import traceback
        traceback.print_exc()

    # Print summary
    print("\n" + "=" * 80)
    print("CRAWL SUMMARY")
    print("=" * 80)
    print(f"Pages crawled: {len(crawled_pages)}")
    print(f"Unique HTML URLs found: {len(found_urls)}")
    print(f"URLs ignored (language codes): {len(ignored_urls)}")
    print(f"Uncrawled sitemaps remaining: {len(sitemap_queue)}")
    print("=" * 80)

    # Export to Excel
    if crawled_pages:
        export_to_excel()
    else:
        print("\nNo data to export - no pages were crawled successfully.")

    print("\nCrawling completed!")


if __name__ == "__main__":
    main()
