import argparse
import csv
import html
import re
import time
from pathlib import Path
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook

EMAIL_REGEX = re.compile(r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}")
ALLOWED_PREFIXES = ("bilgi@", "destek@", "support@", "info@", "sales@", "export@", "marketing@", "contact@", "iletisim@")
CONTACT_PATHS = [
    "/contact",
    "/contact-us",
    "/iletisim",
    "/iletişim",
    "/hakkimizda",
    "/about",
    "/kurumsal",
]
CONTACT_KEYWORDS = (
    "contact", "iletisim", "iletişim", "hakkimizda", "hakkımızda", "about", "kurumsal",
    "bize ulaş", "bize-ulas", "bizeulas", "support", "export", "sales"
)
BAD_DOMAINS = (
    "facebook.com", "instagram.com", "linkedin.com", "youtube.com", "twitter.com", "x.com",
    "tiktok.com", "whatsapp.com", "wa.me", "foodistexpo.com", "google.com", "maps.google",
    "foursquare.com", "yelp.com", "yellowpages", "firma", "rehber", "sikayetvar.com",
)
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120 Safari/537.36",
    "Accept-Language": "tr-TR,tr;q=0.9,en-US;q=0.8,en;q=0.7",
}


def clean_text(value: str) -> str:
    if not value:
        return ""
    return " ".join(html.unescape(value).split()).strip()


def normalize_url(url: str) -> str:
    if not url:
        return ""
    url = url.strip()
    if url.startswith("//"):
        url = "https:" + url
    if not url.startswith(("http://", "https://")):
        url = "https://" + url
    return url.rstrip("/")


def domain_of(url: str) -> str:
    try:
        return urlparse(url).netloc.lower().replace("www.", "")
    except Exception:
        return ""


def is_bad_url(url: str) -> bool:
    d = domain_of(url)
    if not d:
        return True
    return any(bad in d for bad in BAD_DOMAINS)


def safe_get(url: str, timeout: int = 15):
    try:
        return requests.get(url, headers=HEADERS, timeout=timeout, allow_redirects=True)
    except Exception:
        return None


def get_soup(url: str):
    resp = safe_get(url)
    if not resp or resp.status_code >= 400:
        return None, resp
    return BeautifulSoup(resp.text, "html.parser"), resp


def extract_allowed_emails(text: str):
    found = set()
    for email in EMAIL_REGEX.findall(text or ""):
        email = email.strip().lower().strip(".,;:()[]{}<>\"'")
        if any(email.startswith(prefix) for prefix in ALLOWED_PREFIXES):
            found.add(email)
    return sorted(found)


def find_company_name(soup: BeautifulSoup, detail_url: str):
    for selector in ["h1", "h2", ".title", ".brand-title", ".page-title"]:
        el = soup.select_one(selector)
        if el:
            name = clean_text(el.get_text(" "))
            if name and len(name) > 2:
                return name
    title = clean_text(soup.title.get_text(" ") if soup.title else "")
    if title:
        title = re.split(r"[|\-–]", title)[0].strip()
        if title:
            return title
    return detail_url.rstrip("/").split("/")[-1].replace("-", " ").upper()


def find_external_websites_from_detail(soup: BeautifulSoup, base_url: str):
    base_domain = domain_of(base_url)
    urls = []
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if href.startswith("mailto:"):
            continue
        full = normalize_url(urljoin(base_url, href))
        d = domain_of(full)
        if not d or d == base_domain or d.endswith(base_domain):
            continue
        if is_bad_url(full):
            continue
        urls.append(full)
    # dedupe by domain, keep first
    seen = set()
    out = []
    for u in urls:
        d = domain_of(u)
        if d not in seen:
            seen.add(d)
            out.append(u)
    return out


def collect_detail_links(list_url: str, max_pages: int = 40):
    seen_pages = set()
    to_visit = [list_url]
    detail_links = []
    detail_seen = set()
    list_domain = domain_of(list_url)

    while to_visit and len(seen_pages) < max_pages:
        page_url = to_visit.pop(0)
        if page_url in seen_pages:
            continue
        seen_pages.add(page_url)
        print(f"List page: {page_url}")
        soup, _ = get_soup(page_url)
        if soup is None:
            continue
        for a in soup.find_all("a", href=True):
            href = a["href"].strip()
            full = normalize_url(urljoin(page_url, href))
            d = domain_of(full)
            if d != list_domain:
                continue
            path = urlparse(full).path.lower()
            if "/brand/" in path or "/exhibitor/" in path or "/katilimci/" in path:
                if full not in detail_seen and full.rstrip("/") != list_url.rstrip("/"):
                    detail_seen.add(full)
                    detail_links.append(full)
            # pagination/list pages
            text = clean_text(a.get_text(" ")).lower()
            if ("page" in href.lower() or "sayfa" in href.lower() or text in {"next", "sonraki", ">", "»"} or text.isdigit()):
                if full not in seen_pages and full not in to_visit and d == list_domain:
                    to_visit.append(full)
    return detail_links


def candidate_contact_urls(website: str, homepage_soup: BeautifulSoup | None):
    urls = []
    website = normalize_url(website)
    urls.append(website)
    for path in CONTACT_PATHS:
        urls.append(urljoin(website + "/", path.lstrip("/")))

    if homepage_soup:
        for a in homepage_soup.find_all("a", href=True):
            href = a["href"].strip()
            text = clean_text(a.get_text(" ")).lower()
            href_l = href.lower()
            if any(k in text or k in href_l for k in CONTACT_KEYWORDS):
                full = normalize_url(urljoin(website, href))
                if domain_of(full) == domain_of(website) and not full.lower().endswith((".jpg", ".png", ".pdf", ".zip")):
                    urls.append(full)
    # dedupe
    out = []
    seen = set()
    for u in urls:
        key = u.rstrip("/")
        if key not in seen:
            seen.add(key)
            out.append(u)
    return out


def scan_website_for_emails(website: str, sleep: float = 0.3):
    website = normalize_url(website)
    emails = set()
    homepage_soup, homepage_resp = get_soup(website)
    if homepage_resp and homepage_resp.text:
        emails.update(extract_allowed_emails(homepage_resp.text))
    urls = candidate_contact_urls(website, homepage_soup)
    for u in urls:
        time.sleep(sleep)
        resp = safe_get(u)
        if not resp or resp.status_code >= 400:
            continue
        emails.update(extract_allowed_emails(resp.text))
    return sorted(emails)


def search_serpapi(company: str, api_key: str, limit: int = 5):
    if not api_key:
        return []
    q = f'"{company}" resmi web sitesi OR iletişim OR contact'
    try:
        r = requests.get(
            "https://serpapi.com/search.json",
            params={"engine": "google", "q": q, "api_key": api_key, "num": limit, "hl": "tr"},
            headers=HEADERS,
            timeout=20,
        )
        data = r.json()
        urls = []
        for item in data.get("organic_results", [])[:limit]:
            link = item.get("link")
            if link and not is_bad_url(link):
                urls.append(link)
        return urls
    except Exception:
        return []


def search_brave(company: str, api_key: str, limit: int = 5):
    if not api_key:
        return []
    q = f'"{company}" resmi web sitesi iletişim contact'
    try:
        r = requests.get(
            "https://api.search.brave.com/res/v1/web/search",
            params={"q": q, "count": limit, "country": "TR", "search_lang": "tr"},
            headers={**HEADERS, "X-Subscription-Token": api_key},
            timeout=20,
        )
        data = r.json()
        urls = []
        for item in data.get("web", {}).get("results", [])[:limit]:
            link = item.get("url")
            if link and not is_bad_url(link):
                urls.append(link)
        return urls
    except Exception:
        return []


def choose_search_candidates(company: str, serpapi_key: str = "", brave_key: str = ""):
    urls = []
    if serpapi_key:
        urls.extend(search_serpapi(company, serpapi_key))
    if brave_key:
        urls.extend(search_brave(company, brave_key))
    # dedupe by domain
    out = []
    seen = set()
    for u in urls:
        d = domain_of(u)
        if not d or d in seen or is_bad_url(u):
            continue
        seen.add(d)
        out.append(u)
    return out


def process_detail(detail_url: str, args):
    soup, resp = get_soup(detail_url)
    if soup is None:
        return {"company": detail_url.split("/")[-1], "emails": []}
    company = find_company_name(soup, detail_url)
    # emails directly on fair detail page too
    emails = set(extract_allowed_emails(resp.text if resp else ""))

    websites = find_external_websites_from_detail(soup, detail_url)
    searched = False
    if not websites and (args.serpapi_key or args.brave_key):
        searched = True
        websites = choose_search_candidates(company, args.serpapi_key, args.brave_key)

    print(f"Company: {company}")
    print(f"Website candidates: {', '.join(websites[:3]) if websites else 'NO WEBSITE'}" + (" (search used)" if searched else ""))

    for site in websites[:args.max_candidate_sites]:
        try:
            found = scan_website_for_emails(site, sleep=args.sleep)
            if found:
                print(f"Emails found: {', '.join(found)}")
            emails.update(found)
        except Exception:
            continue
        if emails and args.stop_after_first_email:
            break
    if not emails:
        print("Emails found: -")
    print("---")
    return {"company": company, "emails": sorted(emails)}


def write_xlsx(rows, output_path: str):
    wb = Workbook()
    ws = wb.active
    ws.title = "company_emails"
    ws.append(["company", "emails"])
    for row in rows:
        ws.append([row["company"], ", ".join(row["emails"])])
    ws.column_dimensions["A"].width = 55
    ws.column_dimensions["B"].width = 70
    wb.save(output_path)


def main():
    parser = argparse.ArgumentParser(description="Fair participant company-email scraper. Output columns: company, emails only.")
    parser.add_argument("--url", required=True, help="Katılımcı listesi URL")
    parser.add_argument("--output", default="company_emails.xlsx", help="Excel output file")
    parser.add_argument("--max-companies", type=int, default=0, help="Only process first N companies. 0 = all")
    parser.add_argument("--max-pages", type=int, default=40, help="Max list/pagination pages to scan")
    parser.add_argument("--sleep", type=float, default=0.3, help="Wait between page requests")
    parser.add_argument("--serpapi-key", default="", help="Optional SerpAPI key for companies without website")
    parser.add_argument("--brave-key", default="", help="Optional Brave Search API key for companies without website")
    parser.add_argument("--max-candidate-sites", type=int, default=3, help="Search/site candidates per company")
    parser.add_argument("--stop-after-first-email", action="store_true", help="Stop scanning candidates after first email found")
    args = parser.parse_args()

    details = collect_detail_links(args.url, max_pages=args.max_pages)
    if args.max_companies and args.max_companies > 0:
        details = details[: args.max_companies]
    print(f"Found {len(details)} company detail links")

    rows = []
    for i, detail in enumerate(details, 1):
        print(f"[{i}/{len(details)}] Detail: {detail}")
        rows.append(process_detail(detail, args))
        time.sleep(args.sleep)

    write_xlsx(rows, args.output)
    print(f"Done. Output created: {args.output}")


if __name__ == "__main__":
    main()
