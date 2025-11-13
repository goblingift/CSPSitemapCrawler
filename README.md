# CSPSitemapCrawler
Python crawler to count pages for different cloud service providers

Setup & Execution:
-Adjust the variable MAX_PAGES and lower the value (e.g. to 10), to restrict the logic to crawl only 10 pages (useful for debugging)
-Adjust the BASE_URL, if you get faulty results (Could happen if these urls gets changed from time to time)
-After executing, the script will create an excel sheet (suffix _sitemap_results.xlsx) with the results