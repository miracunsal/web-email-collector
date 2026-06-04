# Fair Participant Email Scraper 🕷️📩

This project is an advanced Python script designed to automatically crawl exhibitor and participant lists on fair or event websites, visit company detail pages, locate their official websites, and extract corporate contact email addresses. The tool outputs a clean Excel file containing only the company names and their extracted emails.

## 🚀 Features
* **Automated Pagination Handling:** Automatically follows pagination links (e.g., "next", "page", ">") on participant lists to sequentially crawl all pages (up to 40 pages by default).
* **Smart Email Filtering:** Uses Regular Expressions (Regex) to detect and extract only corporate communication emails (e.g., `info@`, `support@`, `sales@`) based on a predefined set of prefixes.
* **Social Media & Junk Domain Blocking:** Skips crawling invalid URLs and directory domains such as Facebook, Instagram, LinkedIn, YouTube, Yellowpages, or Yelp.
* **Search Engine API Integration:** If a company's website is missing from the fair's detail page, the script can optionally use SerpAPI or Brave Search API to find the official website.
* **Excel Export:** Exports the collected data cleanly into a `.xlsx` format under "company" and "emails" columns.

## 🛠️ Tech Stack & Libraries
This tool utilizes standard and external Python libraries for efficient data scraping and processing:
* **Network Requests:** `requests`.
* **HTML Parsing:** `BeautifulSoup` (`bs4`).
* **Excel Operations:** `openpyxl`.
* **Data Processing & Validation:** `re` (Regex), `urllib.parse`, `argparse`[cite: 1].

## 📦 Installation

After cloning the repository, install the required external dependencies:
```bash
pip install requests beautifulsoup4 openpyxl
