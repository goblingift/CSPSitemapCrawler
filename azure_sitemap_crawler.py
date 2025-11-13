import re
import time
import random
import requests
from urllib.parse import urlparse, urlunparse
from xml.etree import ElementTree as ET
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from datetime import datetime

# Configuration
MAX_PAGES = 20000  # Maximum number of pages to crawl
BASE_URL = "https://learn.microsoft.com/_sitemaps/sitemapindex.xml"

# Data storage
crawled_pages = []
found_urls = set()         # All documentation URLs （cleaned, deduped）
ignored_urls = set()       # URLs filtered out (apply clean_url here too)
crawl_results = {}         # Maps sitemap URL to list of found URLs (cleaned)
sitemap_queue = []         # Queue of sitemap URLs to crawl

def wait_random():
    """Wait a random time between 0.4 and 3 seconds."""
    time.sleep(random.uniform(0.4, 3.0))

def clean_url(url):
    """Strip query parameters and fragments from a URL."""
    parsed = urlparse(url)
    return urlunparse((parsed.scheme, parsed.netloc, parsed.path, '', '', ''))

def parse_sitemap_xml(xml_content):
    """Parse sitemap XML and extract URLs."""
    urls = []
    try:
        root = ET.fromstring(xml_content)
        ns = {'ns': 'http://www.sitemaps.org/schemas/sitemap/0.9'}
        for sitemap in root.findall('ns:sitemap/ns:loc', ns):
            urls.append(sitemap.text)
        for url in root.findall('ns:url/ns:loc', ns):
            urls.append(url.text)
    except Exception as e:
        print(f"Error parsing XML: {e}")
    return urls

def fetch_sitemap(url):
    """Fetch sitemap XML content using requests."""
    try:
        response = requests.get(url, timeout=30)
        response.raise_for_status()
        return response.content
    except Exception as e:
        print(f"  Error fetching {url}: {e}")
        return None

def process_single_sitemap(url, pages_crawled):
    """Process a single sitemap URL (non-recursive)."""
    print(f"\nCrawling [{pages_crawled + 1}/{MAX_PAGES}]: {url}")
    xml_content = fetch_sitemap(url)
    if xml_content is None:
        return []
    wait_random()
    crawled_pages.append(url)
    urls = parse_sitemap_xml(xml_content)
    current_sitemap_results = []
    new_sitemaps = []
    print(f"  Found {len(urls)} URLs in sitemap")
    for found_url in urls:
        if not found_url:
            continue
        cleaned = clean_url(found_url)
        # Only treat as sitemap if it ends with .xml and contains both "azure" and "en-us"
        name = cleaned.split('/')[-1].lower()
        if cleaned.lower().endswith(".xml") and "sitemap" in cleaned.lower() \
           and "azure" in name and "en-us" in name:
            if cleaned not in sitemap_queue and cleaned not in crawled_pages:
                new_sitemaps.append(cleaned)
            continue
        # Otherwise treat as a unique/documentation URL
        if cleaned not in found_urls:
            found_urls.add(cleaned)
            current_sitemap_results.append(cleaned)
    # Store results for this sitemap
    if current_sitemap_results:
        crawl_results[url] = current_sitemap_results
        print(f"  Collected {len(current_sitemap_results)} valid doc URLs (deduped/cleaned)")
    else:
        print(f"  Collected 0 valid doc URLs")
    print(f"  Found {len(new_sitemaps)} reference(s) to other sitemaps in this sitemap.xml")
    return new_sitemaps

def crawl_all_sitemaps():
    """Main crawling loop - iterative approach to avoid recursion issues."""
    pages_crawled = 0
    sitemap_queue.append(BASE_URL)
    while sitemap_queue and pages_crawled < MAX_PAGES:
        current_url = sitemap_queue.pop(0)
        new_sitemaps = process_single_sitemap(current_url, pages_crawled)
        pages_crawled += 1
        sitemap_queue.extend(new_sitemaps)
        print(f"  📋 Remaining sitemap.xml files to crawl: {len(sitemap_queue)}")

def export_to_excel(filename="azure_sitemap_results.xlsx"):
    """Export results to Excel file with multiple sheets and chunk splitting."""
    print(f"\nExporting results to {filename}...")

    wb = Workbook()
    if "Sheet" in wb.sheetnames:
        wb.remove(wb["Sheet"])

    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")

    # Overview sheet
    ws_overview = wb.create_sheet("Overview", 0)
    overview_data = [
        ["Metric", "Value"],
        ["Number of crawled pages", len(crawled_pages)],
        ["Number of found unique URLs (no params)", len(found_urls)],
        ["Number of ignored URLs (filtered out)", len(ignored_urls)],
        ["Crawl timestamp", datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
        ["Max pages limit", MAX_PAGES],
    ]
    for row_idx, row_data in enumerate(overview_data, start=1):
        for col_idx, value in enumerate(row_data, start=1):
            cell = ws_overview.cell(row=row_idx, column=col_idx, value=value)
            if row_idx == 1:
                cell.fill = header_fill
                cell.font = header_font
            if col_idx == 1:
                cell.font = Font(bold=True)
    ws_overview.column_dimensions["A"].width = 45
    ws_overview.column_dimensions["B"].width = 40

    # Helper function to create chunked sheets
    def create_chunked_sheets(sheet_base_name, row_list, is_crawler_results=False):
        MAX_ROWS = 1000000
        num_sheets = (len(row_list) + MAX_ROWS - 1) // MAX_ROWS
        for i in range(num_sheets):
            sheet_name = f"{sheet_base_name} {i+1}" if num_sheets > 1 else sheet_base_name
            ws = wb.create_sheet(sheet_name)
            ws['A1'] = "Sitemap URL" if is_crawler_results else "URL"
            if is_crawler_results:
                ws['B1'] = "Number of Unique Doc URLs"
                ws.column_dimensions['B'].width = 30
                ws['A1'].fill = header_fill
                ws['A1'].font = header_font
                ws['B1'].fill = header_fill
                ws['B1'].font = header_font
            else:
                ws['A1'].fill = header_fill
                ws['A1'].font = header_font
            ws.column_dimensions['A'].width = 100
            start = i * MAX_ROWS
            end = min((i+1) * MAX_ROWS, len(row_list))
            if is_crawler_results:
                for row_idx, (sitemap_url, doc_urls) in enumerate(row_list[start:end], start=2):
                    ws.cell(row=row_idx, column=1, value=sitemap_url)
                    ws.cell(row=row_idx, column=2, value=len(doc_urls))
            else:
                for row_idx, url in enumerate(row_list[start:end], start=2):
                    ws.cell(row=row_idx, column=1, value=url)

    # Chunked Crawler Results
    crawl_results_list = list(crawl_results.items())
    create_chunked_sheets("Crawler Results", crawl_results_list, is_crawler_results=True)
    # Chunked All Found URLs
    sorted_found_urls = sorted(found_urls)
    create_chunked_sheets("All Found URLs", sorted_found_urls)
    # Chunked Ignored URLs
    sorted_ignored_urls = sorted(set(clean_url(x) for x in ignored_urls))
    create_chunked_sheets("Ignored URLs", sorted_ignored_urls)

    wb.save(filename)
    print(f"Results exported successfully to {filename}")

def main():
    print("=" * 80)
    print("Universal Documentation Sitemap Crawler")
    print("=" * 80)
    print(f"Base URL: {BASE_URL}")
    print(f"Max pages to crawl: {MAX_PAGES}")
    print(f"Random wait time: 0.4 - 3.0 seconds")
    print("=" * 80)
    try:
        crawl_all_sitemaps()
    except Exception as e:
        print(f"\nError during crawling: {e}")
        import traceback
        traceback.print_exc()
    print("\n" + "=" * 80)
    print("CRAWL SUMMARY")
    print("=" * 80)
    print(f"Pages crawled: {len(crawled_pages)}")
    print(f"Unique documentation URLs found: {len(found_urls)}")
    print(f"URLs ignored (filtered out): {len(ignored_urls)}")
    print(f"Uncrawled sitemaps remaining: {len(sitemap_queue)}")
    print("=" * 80)
    if crawled_pages:
        export_to_excel()
    else:
        print("\nNo data to export - no pages were crawled successfully.")
    print("\nCrawling completed!")

if __name__ == "__main__":
    main()
