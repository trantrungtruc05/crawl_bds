import time
import sys
import random
from curl_cffi import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

BASE_URL = "https://batdongsan.com.vn"
START_URL = f"{BASE_URL}/ban-can-ho-chung-cu"
TOTAL_PAGES = 2355
OUTPUT_FILE = "batdongsan_canho.xlsx"
SAVE_EVERY = 5
MAX_RETRIES = 3
MAX_CONSECUTIVE_FAILURES = 3
FETCH_DETAIL_DESCRIPTION = True  # Visit detail page to get description when card has none


def extract_text(element, selector):
    el = element.select_one(selector)
    return el.get_text(strip=True) if el else ""


def parse_price(text):
    """Convert '2,64 tỷ' -> 2.64, '500 triệu' -> 0.5, 'Giá thỏa thuận' -> None"""
    if not text:
        return None
    text = text.strip()
    if "tỷ" in text:
        num = text.replace("tỷ", "").replace(",", ".").strip()
        try:
            return float(num)
        except ValueError:
            return None
    if "triệu" in text:
        num = text.replace("triệu", "").replace(",", ".").strip()
        try:
            return round(float(num) / 1000, 4)
        except ValueError:
            return None
    return None


def parse_area(text):
    """Convert '59,4 m²' -> 59.4"""
    if not text:
        return None
    num = text.replace("m²", "").replace(",", ".").strip()
    try:
        return float(num)
    except ValueError:
        return None


def parse_price_per_m2(text):
    """Convert '56,06 tr/m²' -> 56.06"""
    if not text:
        return None
    num = text.replace("tr/m²", "").replace(",", ".").strip()
    try:
        return float(num)
    except ValueError:
        return None


def parse_listings(html):
    soup = BeautifulSoup(html, "lxml")
    cards = soup.select("div.js__card")
    listings = []

    for card in cards:
        title = extract_text(card, "h3.re__card-title span.pr-title")
        price = parse_price(extract_text(card, "span.re__card-config-price"))
        area = parse_area(extract_text(card, "span.re__card-config-area"))
        price_per_m2 = parse_price_per_m2(extract_text(card, "span.re__card-config-price_per_m2"))

        bedroom_el = card.select_one("span.re__card-config-bedroom span")
        bedrooms = bedroom_el.get_text(strip=True) if bedroom_el else ""

        toilet_el = card.select_one("span.re__card-config-toilet span")
        toilets = toilet_el.get_text(strip=True) if toilet_el else ""

        location = extract_text(card, "div.re__card-location")
        location = location.lstrip("·").strip()

        description = extract_text(card, "div.re__card-description")

        link_el = card.select_one("a.js__product-link-for-product-id")
        link = BASE_URL + link_el["href"] if link_el and link_el.get("href") else ""

        posted_date = extract_text(card, "span.re__card-published-info-published-at")

        listings.append({
            "title": title,
            "price": price,
            "area": area,
            "price_per_m2": price_per_m2,
            "bedrooms": bedrooms,
            "toilets": toilets,
            "location": location,
            "description": description,
            "link": link,
            "posted_date": posted_date,
        })

    return listings


def write_to_excel(all_listings, filename):
    wb = Workbook()
    ws = wb.active
    ws.title = "Căn hộ chung cư"

    headers = [
        "STT", "Tiêu đề", "Giá (tỷ VND)", "Diện tích (m²)", "Giá/m² (tr/m²)",
        "Phòng ngủ", "Nhà vệ sinh", "Vị trí", "Mô tả",
        "Link", "Ngày đăng",
    ]

    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border

    data_font = Font(name="Arial", size=10)
    wrap_alignment = Alignment(vertical="top", wrap_text=True)

    for row_idx, listing in enumerate(all_listings, 2):
        values = [
            row_idx - 1,
            listing["title"],
            listing["price"],
            listing["area"],
            listing["price_per_m2"],
            listing["bedrooms"],
            listing["toilets"],
            listing["location"],
            listing["description"],
            listing["link"],
            listing["posted_date"],
        ]
        for col_idx, value in enumerate(values, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.font = data_font
            cell.alignment = wrap_alignment
            cell.border = thin_border

    col_widths = [6, 50, 15, 12, 15, 10, 12, 30, 60, 60, 15]
    for i, width in enumerate(col_widths, 1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = width

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"

    wb.save(filename)
    print(f"  [Saved {len(all_listings)} listings to {filename}]")


def fetch_detail_description(session, url):
    """Visit a listing's detail page and extract the full description."""
    DETAIL_SELECTORS = [
        "div.re__section-description-content",
        "div.re__pr-description",
        "div.re__section-body--pr-description",
        "div.re__section-description .re__section-body",
        "div[class*='description'] p",
    ]
    try:
        resp = fetch_with_retry(session, url)
        soup = BeautifulSoup(resp.text, "lxml")
        for selector in DETAIL_SELECTORS:
            el = soup.select_one(selector)
            if el:
                text = el.get_text(separator=" ", strip=True)
                if text:
                    return text
    except Exception as e:
        print(f"  [detail fetch failed: {e}]", end=" ")
    return ""


IMPERSONATE_PROFILES = ["chrome120", "chrome110", "chrome107", "safari17_0", "safari15_5"]

HEADERS = {
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
    "Accept-Language": "vi-VN,vi;q=0.9,en-US;q=0.8,en;q=0.7",
    "Accept-Encoding": "gzip, deflate, br",
    "Referer": "https://batdongsan.com.vn/",
    "DNT": "1",
    "Connection": "keep-alive",
    "Upgrade-Insecure-Requests": "1",
    "Sec-Fetch-Dest": "document",
    "Sec-Fetch-Mode": "navigate",
    "Sec-Fetch-Site": "same-origin",
    "Sec-Fetch-User": "?1",
    "Cache-Control": "max-age=0",
}


def fetch_with_retry(session, url):
    for attempt in range(1, MAX_RETRIES + 1):
        profile = IMPERSONATE_PROFILES[(attempt - 1) % len(IMPERSONATE_PROFILES)]
        try:
            resp = session.get(url, headers=HEADERS, timeout=30, impersonate=profile)
            if resp.status_code == 403:
                raise Exception(f"HTTP 403 Forbidden (profile={profile})")
            resp.raise_for_status()
            return resp
        except Exception as e:
            if attempt < MAX_RETRIES:
                wait = attempt * 5
                print(f"  Retry {attempt}/{MAX_RETRIES} after {wait}s ({e})", end=" ... ")
                sys.stdout.flush()
                time.sleep(wait)
            else:
                raise


def crawl():
    all_listings = []
    seen_links = set()
    consecutive_failures = 0
    session = requests.Session()

    for page_num in range(1, TOTAL_PAGES + 1):
        url = START_URL if page_num == 1 else f"{START_URL}/p{page_num}"
        print(f"[Page {page_num}/{TOTAL_PAGES}] {url}", end=" ... ")
        sys.stdout.flush()

        try:
            resp = fetch_with_retry(session, url)
            listings = parse_listings(resp.text)

            # Deduplicate by link
            new_listings = [l for l in listings if l["link"] not in seen_links]
            for l in new_listings:
                seen_links.add(l["link"])

            if new_listings:
                if FETCH_DETAIL_DESCRIPTION:
                    missing = [l for l in new_listings if not l["description"] and l["link"]]
                    if missing:
                        print(f"OK ({len(new_listings)} new, fetching {len(missing)} descriptions)", end=" ")
                        sys.stdout.flush()
                        for l in missing:
                            l["description"] = fetch_detail_description(session, l["link"])
                            time.sleep(random.uniform(1, 3))
                        print()
                    else:
                        print(f"OK ({len(new_listings)} new listings)")
                else:
                    print(f"OK ({len(new_listings)} new listings)")
                all_listings.extend(new_listings)
                consecutive_failures = 0
            else:
                print(f"NO DATA (status {resp.status_code}, {len(resp.text)} bytes)")
                consecutive_failures += 1

        except Exception as e:
            print(f"ERROR: {e}")
            consecutive_failures += 1

        sys.stdout.flush()

        if consecutive_failures >= MAX_CONSECUTIVE_FAILURES:
            print(f"\n{MAX_CONSECUTIVE_FAILURES} consecutive failures — stopping early.")
            break

        if page_num % SAVE_EVERY == 0 and all_listings:
            write_to_excel(all_listings, OUTPUT_FILE)

        time.sleep(random.uniform(3, 7))

    print(f"\nTotal listings crawled: {len(all_listings)}")

    if all_listings:
        write_to_excel(all_listings, OUTPUT_FILE)

    return all_listings


if __name__ == "__main__":
    crawl()
