"""
Ascend Labs — Google Maps Scraper (No API Key Required)
=======================================================
Uses Playwright to control a real Chrome browser and scrape
Google Maps directly. 100% free, no accounts, no API keys.

Install:
    pip install playwright openpyxl
    playwright install chromium

Usage:
    python scraper.py --category "restaurant" --area "Anna Nagar" --limit 100
    python scraper.py --category "dental clinic" --area "Chennai" --limit 200
    python scraper.py --batch restaurants
    python scraper.py --batch dental
"""

import argparse
import json
import random
import re
import sys
import time
from datetime import datetime
from pathlib import Path

OPENPYXL_IMPORT_ERROR = None
PLAYWRIGHT_IMPORT_ERROR = None

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError as exc:
    Workbook = None
    Font = PatternFill = Alignment = Border = Side = None
    get_column_letter = None
    OPENPYXL_IMPORT_ERROR = exc

try:
    from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeout
except ImportError as exc:
    sync_playwright = None
    PlaywrightTimeout = TimeoutError
    PLAYWRIGHT_IMPORT_ERROR = exc

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "output"
HISTORY_FILE = OUTPUT_DIR / "lead_history.json"
SCRIPT_NAME = "scraper.py"


def configure_console():
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(errors="replace")
            except ValueError:
                pass


def require_openpyxl():
    if OPENPYXL_IMPORT_ERROR is not None:
        raise SystemExit(
            "Missing dependency 'openpyxl'. Install it with: pip install openpyxl"
        ) from OPENPYXL_IMPORT_ERROR


def require_playwright():
    if PLAYWRIGHT_IMPORT_ERROR is not None:
        raise SystemExit(
            "Missing dependency 'playwright'. Install it with: pip install playwright "
            "and then run: playwright install chromium"
        ) from PLAYWRIGHT_IMPORT_ERROR


configure_console()

# ── Helpers ───────────────────────────────────────────────────────
def human_delay(min_s=0.8, max_s=2.2):
    """Random delay to mimic human behaviour."""
    time.sleep(random.uniform(min_s, max_s))


def strip_ui_artifacts(raw):
    text = raw or ""
    text = re.sub(r"[\u200b-\u200f\u202a-\u202e\ue000-\uf8ff]", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def clean_address(raw):
    addr = strip_ui_artifacts(raw)
    addr = re.sub(r',?\s*India$', '', addr.strip())
    addr = re.sub(r',?\s*Tamil Nadu\s+\d{6}', '', addr)
    addr = re.sub(r',?\s*Tamil Nadu', '', addr)
    addr = re.sub(r',\s*Chennai\s*$', '', addr.strip())
    addr = re.sub(r'\s{2,}', ' ', addr).strip().strip(',').strip()
    if len(addr) > 65:
        parts = [p.strip() for p in addr.split(',')]
        short = ', '.join(parts[:3])
        if len(parts) > 3:
            short += ', ' + parts[-1]
        addr = short
    return addr

def extract_pincode(text):
    m = re.search(r'\b6\d{5}\b', text or '')
    return m.group() if m else ''


def clean_phone(raw):
    phone = strip_ui_artifacts(raw)
    phone = re.sub(r"^(Phone:|Call)\s*", "", phone, flags=re.IGNORECASE).strip()
    phone = re.sub(r"[^0-9+()\-\s]", " ", phone)
    phone = re.sub(r"\s+", " ", phone).strip()
    return phone


def normalize_text(value):
    return re.sub(r"\s+", " ", (value or "").strip().lower())


def normalize_phone(value):
    digits = re.sub(r"\D+", "", value or "")
    if len(digits) >= 10:
        return digits[-10:]
    return digits


def make_lead_key(name, phone="", address=""):
    phone_key = normalize_phone(phone)
    address_key = normalize_text(address)
    return f"{normalize_text(name)}|{phone_key or address_key}"


def load_lead_history():
    OUTPUT_DIR.mkdir(exist_ok=True)
    if not HISTORY_FILE.exists():
        return set()

    try:
        payload = json.loads(HISTORY_FILE.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return set()

    if isinstance(payload, dict):
        items = payload.get("keys", [])
    elif isinstance(payload, list):
        items = payload
    else:
        items = []

    return {str(item) for item in items if item}


def save_lead_history(keys):
    OUTPUT_DIR.mkdir(exist_ok=True)
    payload = {
        "updated_at": datetime.now().isoformat(timespec="seconds"),
        "keys": sorted(keys),
    }
    HISTORY_FILE.write_text(json.dumps(payload, indent=2), encoding="utf-8")


def clear_lead_history():
    if HISTORY_FILE.exists():
        HISTORY_FILE.unlink()
        print(f"Cleared history: {HISTORY_FILE}")


def goto_with_fallback(page, url, timeout=45000):
    for wait_until in ("domcontentloaded", "load"):
        try:
            page.goto(url, wait_until=wait_until, timeout=timeout)
            break
        except PlaywrightTimeout:
            if wait_until == "load":
                raise

    try:
        page.wait_for_load_state("networkidle", timeout=5000)
    except PlaywrightTimeout:
        pass

# ── Core scraper ──────────────────────────────────────────────────
def scrape_google_maps(category, area, limit=100, headless=True, seen_keys=None):
    """
    Opens Google Maps, searches for businesses, scrolls through results,
    clicks each listing and extracts details.
    Returns list of lead dicts.
    """
    require_playwright()

    search_query = f"{category} in {area} Chennai"
    leads = []
    seen  = set()
    known_keys = seen_keys if seen_keys is not None else set()

    print(f"\nOpening Google Maps: {search_query}")

    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=headless,
            args=[
                '--no-sandbox',
                '--disable-blink-features=AutomationControlled',
                '--disable-dev-shm-usage',
            ]
        )
        context = browser.new_context(
            viewport={"width": 1280, "height": 800},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/120.0.0.0 Safari/537.36"
            ),
            locale="en-IN",
        )
        page = context.new_page()

        # ── Navigate to Google Maps ───────────────────────────────
        url = f"https://www.google.com/maps/search/{search_query.replace(' ', '+')}"
        goto_with_fallback(page, url)
        human_delay(2, 3)

        # Dismiss cookie banner if present
        try:
            page.click('button:has-text("Accept all")', timeout=3000)
            human_delay(1, 2)
        except:
            pass

        # ── Scroll results panel to load more listings ────────────
        target_listings = max(limit * 3, limit + 25)
        print(f"   Scrolling to load enough listings for up to {limit} usable leads...")
        results_panel = None

        # Try to find the results panel
        for selector in ['[role="feed"]', 'div[aria-label*="Results"]', '.m6QErb']:
            try:
                results_panel = page.wait_for_selector(selector, timeout=5000)
                if results_panel:
                    break
            except:
                continue

        # Scroll the panel to load more results
        scroll_attempts = 0
        max_scrolls = (target_listings // 7) + 5

        while scroll_attempts < max_scrolls:
            if results_panel:
                results_panel.evaluate("el => el.scrollTop += 1200")
            else:
                page.keyboard.press("End")
            human_delay(1.2, 2.5)
            scroll_attempts += 1

            # Check if "You've reached the end" message appears
            try:
                end_msg = page.locator('text="You\'ve reached the end of the list"').count()
                if end_msg > 0:
                    print("   Reached end of results list.")
                    break
            except:
                pass

        # ── Collect all listing links ─────────────────────────────
        human_delay(1, 2)
        listing_links = page.locator('a[href*="/maps/place/"]').all()
        hrefs = []
        seen_hrefs = set()
        for link in listing_links:
            try:
                href = link.get_attribute("href")
                if href and "/maps/place/" in href and href not in seen_hrefs:
                    seen_hrefs.add(href)
                    hrefs.append(href)
            except:
                pass

        print(f"   Found {len(hrefs)} listing links. Extracting details...")

        # ── Visit each listing and extract data ───────────────────
        for i, href in enumerate(hrefs, 1):
            if len(leads) >= limit:
                print(f"   Reached target of {limit} usable leads.")
                break

            try:
                goto_with_fallback(page, href, timeout=30000)
                human_delay(1.5, 2.8)

                # Name
                name = ""
                for sel in ['h1.DUwDvf', 'h1[class*="fontHeadlineLarge"]', 'h1']:
                    try:
                        el = page.locator(sel).first
                        name = strip_ui_artifacts(el.inner_text(timeout=3000).strip())
                        if name:
                            break
                    except:
                        pass

                if not name:
                    continue

                # Address
                address = ""
                for sel in ['button[data-item-id="address"]', '[data-tooltip="Copy address"]',
                            'button[aria-label*="Address"]']:
                    try:
                        el = page.locator(sel).first
                        address = el.inner_text(timeout=2000).strip()
                        if address:
                            break
                    except:
                        pass

                # Phone
                phone = ""
                for sel in ['button[data-item-id*="phone"]', '[data-tooltip="Copy phone number"]',
                            'button[aria-label*="Phone"]']:
                    try:
                        el = page.locator(sel).first
                        phone = clean_phone(el.inner_text(timeout=2000).strip())
                        if phone:
                            break
                    except:
                        pass

                if not normalize_phone(phone):
                    print(f"   [{i}/{len(hrefs)}] Skipping {name} - no phone number")
                    continue

                # Website
                website = ""
                for sel in ['a[data-item-id="authority"]', 'a[aria-label*="Website"]',
                            'a[data-tooltip="Open website"]']:
                    try:
                        el = page.locator(sel).first
                        website = el.get_attribute("href", timeout=2000) or ""
                        if website:
                            break
                    except:
                        pass

                # Rating
                rating = 0.0
                try:
                    r_text = page.locator('div.F7nice span[aria-hidden="true"]').first.inner_text(timeout=2000)
                    rating = float(r_text.strip())
                except:
                    pass

                # Reviews count
                reviews = 0
                try:
                    rev_text = page.locator('div.F7nice span[aria-label*="review"]').first.get_attribute("aria-label", timeout=2000)
                    rev_match = re.search(r'([\d,]+)', rev_text or '')
                    if rev_match:
                        reviews = int(rev_match.group(1).replace(',', ''))
                except:
                    pass

                # Category/type
                biz_type = category.title()
                try:
                    biz_type = page.locator('button.DkEaL').first.inner_text(timeout=2000).strip()
                    biz_type = strip_ui_artifacts(biz_type)
                except:
                    pass

                clean_addr = clean_address(address)
                pincode    = extract_pincode(address)
                lead_key = make_lead_key(name, phone, clean_addr)

                if lead_key in seen or lead_key in known_keys:
                    print(f"   [{i}/{len(hrefs)}] Skipping duplicate lead: {name}")
                    continue

                seen.add(lead_key)
                known_keys.add(lead_key)

                lead = {
                    "name":     name,
                    "type":     biz_type,
                    "address":  clean_addr,
                    "pincode":  pincode,
                    "phone":    phone,
                    "has_website": "Yes" if website else "No",
                    "website":  website,
                    "rating":   rating,
                    "reviews":  reviews,
                    "area":     area,
                    "category": category,
                    "scraped_at": datetime.now().strftime("%Y-%m-%d"),
                }
                leads.append(lead)

                web_status = "Yes" if website else "No"
                print(f"   [{i}/{len(hrefs)}] Website: {web_status} | {name} | {phone}")

            except PlaywrightTimeout:
                print(f"   [{i}/{len(hrefs)}] Timeout - skipping")
            except Exception as e:
                print(f"   [{i}/{len(hrefs)}] Error: {str(e)[:60]}")

            human_delay(0.5, 1.5)

        browser.close()

    print(f"\nDone. Extracted {len(leads)} new contactable leads for '{category}' in '{area}'")
    return leads


# ── Excel export ──────────────────────────────────────────────────
def save_excel(leads, filename, title="Chennai Business Leads"):
    require_openpyxl()

    if not leads:
        print("No new leads to save. Existing export file was left unchanged.")
        return None

    NAVY="1A3C5E"; BLUE="2B6CB0"; LIGHT="EBF4FF"; ALT="F4F8FF"; WHITE="FFFFFF"
    GOLD="856404"; GOLDBG="FFF3CD"; RED="C53030"; ORG="D97706"; BLU2="2563EB"; GRN="166534"

    def fill(c): return PatternFill("solid", fgColor=c)
    thin = Side(style="thin", color="C0D4EC")
    bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)
    CA   = Alignment(horizontal="center", vertical="center", wrap_text=True)
    LA   = Alignment(horizontal="left",   vertical="center", wrap_text=True)
    def hf(sz=9, color=WHITE): return Font(name="Arial", bold=True, size=sz, color=color)
    def cf(sz=8, bold=False, color="1a1a1a"): return Font(name="Arial", bold=bold, size=sz, color=color)

    ordered_leads = sorted(
        leads,
        key=lambda lead: (
            lead.get("has_website") == "Yes",
            -(lead.get("reviews") or 0),
            -(lead.get("rating") or 0),
            normalize_text(lead.get("name")),
        ),
    )

    wb = Workbook()
    ws = wb.active
    ws.title = "Lead Database"
    ws.sheet_view.showGridLines = False

    headers = [
        "#",
        "Business Name",
        "Type",
        "Address",
        "Pincode",
        "Phone",
        "Has Website",
        "Website URL",
        "Rating ★",
        "Reviews",
        "Priority",
        "Status",
    ]
    col_widths = [4, 34, 18, 40, 10, 18, 12, 28, 10, 10, 14, 14]
    last_col = get_column_letter(len(headers))

    ws.merge_cells(f"A1:{last_col}1")
    ws["A1"] = f"🏢  {title}  ({len(ordered_leads)} leads)"
    ws["A1"].font = Font(name="Arial", bold=True, size=14, color=WHITE)
    ws["A1"].fill = fill(NAVY); ws["A1"].alignment = CA
    ws.row_dimensions[1].height = 30

    ws.merge_cells(f"A2:{last_col}2")
    ws["A2"] = f"Ascend Labs  ·  ascendlabs.space  ·  Source: Google Maps (Playwright)  ·  {datetime.now().strftime('%B %Y')}"
    ws["A2"].font = Font(name="Arial", italic=True, size=8, color=WHITE)
    ws["A2"].fill = fill(BLUE); ws["A2"].alignment = CA
    ws.row_dimensions[2].height = 16

    for col,(h,w) in enumerate(zip(headers, col_widths), 1):
        c = ws.cell(row=3, column=col, value=h)
        c.font=hf(); c.fill=fill(BLUE); c.alignment=CA; c.border=bdr
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.row_dimensions[3].height = 18

    for i, lead in enumerate(ordered_leads, 1):
        r      = i + 3
        rating = lead['rating']
        reviews= lead['reviews']
        has_web= lead.get("has_website") == "Yes"
        bg     = ALT if i % 2 == 0 else WHITE

        if not has_web:
            tier, tc = "🔥 High", RED
        elif rating >= 4.3 and reviews >= 30:
            tier, tc = "⭐ Medium", ORG
        else:
            tier, tc = "📋 Standard", BLU2

        vals = [
            i,
            lead['name'],
            lead['type'],
            lead['address'],
            lead['pincode'] or '—',
            lead['phone'] or '—',
            lead.get("has_website", "No"),
            lead.get("website") or '—',
            f"{rating}★" if rating else '—',
            reviews or '—',
            tier,
            "Pending",
        ]

        for col, val in enumerate(vals, 1):
            c = ws.cell(row=r, column=col, value=val)
            c.fill   = fill(GOLDBG if (col == 11 and tier == "🔥 High") else bg)
            c.border = bdr
            c.alignment = CA if col in [1, 5, 7, 9, 10, 11, 12] else LA
            if   col==1:  c.font = cf(bold=True, color=NAVY)
            elif col==2:  c.font = cf(bold=True, color=NAVY)
            elif col==7:  c.font = cf(bold=True, color=GRN if has_web else RED)
            elif col==8:  c.font = cf(color=BLU2 if has_web else "444444")
            elif col==9:  c.font = cf(bold=True, color=GOLD if rating>=4.7 else GRN)
            elif col==11: c.font = cf(bold=True, color=tc)
            elif col in [3,4,5]: c.font = cf(color="444444")
            else:         c.font = cf()
        ws.row_dimensions[r].height = 15

    ws.freeze_panes = "A4"

    # Summary
    gap   = len(ordered_leads) + 5
    has_w = sum(1 for l in ordered_leads if l.get("has_website") == "Yes")
    hi    = sum(1 for l in ordered_leads if l.get("has_website") == "No")
    avg_r = round(sum(l['rating'] for l in ordered_leads)/len(ordered_leads), 2) if ordered_leads else 0

    ws.merge_cells(f"A{gap}:C{gap}")
    ws[f"A{gap}"] = "📊 SUMMARY"
    ws[f"A{gap}"].font = hf(sz=10)
    ws[f"A{gap}"].fill = fill(NAVY)
    ws[f"A{gap}"].alignment = CA

    for j,(k,v) in enumerate([("Total Leads",len(ordered_leads)),("Avg Rating",f"{avg_r}★"),
                                ("With Website",has_w),("No Website",len(ordered_leads)-has_w),
                                ("🔥 High Priority",hi)]):
        r2 = gap+1+j
        ws.cell(row=r2,column=1,value=k).font=cf(bold=True,color=NAVY)
        ws.cell(row=r2,column=1).fill=fill(LIGHT); ws.cell(row=r2,column=1).alignment=LA
        ws.cell(row=r2,column=2,value=v).font=cf(bold=True)
        ws.cell(row=r2,column=2).fill=fill(WHITE); ws.cell(row=r2,column=2).alignment=CA

    OUTPUT_DIR.mkdir(exist_ok=True)
    path = OUTPUT_DIR / filename
    wb.save(path)
    path_str = str(path)
    print(f"Saved: {path_str}")
    return path_str


# ── Batch configs ─────────────────────────────────────────────────
def save_excel(leads, filename, title="Chennai Business Leads"):
    require_openpyxl()

    if not leads:
        print("No new leads to save. Existing export file was left unchanged.")
        return None

    NAVY = "163B65"
    BLUE = "2E75B6"
    LIGHT = "EAF4FF"
    ALT = "F7FBFF"
    WHITE = "FFFFFF"
    TEXT = "1F2937"
    MUTED = "475569"
    GRID = "C8DAED"
    GOLD = "B45309"
    GOLD_BG = "FFF4CC"
    RED = "C62828"
    RED_BG = "FDECEC"
    ORANGE = "D97706"
    BLUE_LINK = "1D4ED8"
    GREEN = "15803D"
    GREEN_BG = "EAF7ED"
    STATUS_BG = "FFF7E8"

    BUILDING_ICON = "\U0001F3E2"
    CHART_ICON = "\U0001F4CA"
    HIGH_ICON = "\U0001F525"
    MEDIUM_ICON = "\u2B50"
    STANDARD_ICON = "\U0001F4CB"
    STAR_ICON = "\u2605"
    DASH = "\u2014"
    BULLET = "\u00B7"

    def fill(color):
        return PatternFill("solid", fgColor=color)

    thin = Side(style="thin", color=GRID)
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    def header_font(size=9, color=WHITE, italic=False):
        return Font(name="Arial", bold=True, size=size, color=color, italic=italic)

    def cell_font(size=8, bold=False, color=TEXT, underline=None):
        return Font(name="Arial", bold=bold, size=size, color=color, underline=underline)

    ordered_leads = sorted(
        leads,
        key=lambda lead: (
            lead.get("has_website") == "Yes",
            -(lead.get("reviews") or 0),
            -(lead.get("rating") or 0),
            normalize_text(lead.get("name")),
        ),
    )

    wb = Workbook()
    ws = wb.active
    ws.title = "Lead Database"
    ws.sheet_view.showGridLines = False

    headers = [
        "#",
        "Business Name",
        "Type",
        "Address",
        "Pincode",
        "Phone",
        "Has Website",
        "Website URL",
        f"Rating {STAR_ICON}",
        "Reviews",
        "Priority",
        "Status",
    ]
    col_widths = [4, 30, 20, 36, 11, 16, 13, 22, 10, 10, 12, 12]
    last_col = get_column_letter(len(headers))

    clean_title = strip_ui_artifacts(title)
    clean_title = clean_title.replace("\u2014", "-")
    clean_title = clean_title.replace("â€”", "-").replace("Â·", BULLET).replace("â˜…", STAR_ICON)

    ws.merge_cells(f"A1:{last_col}1")
    ws["A1"] = f"{BUILDING_ICON}  {clean_title} ({len(ordered_leads)} leads)"
    ws["A1"].font = header_font(size=14)
    ws["A1"].fill = fill(NAVY)
    ws["A1"].alignment = center
    ws.row_dimensions[1].height = 30

    ws.merge_cells(f"A2:{last_col}2")
    ws["A2"] = (
        f"Ascend Labs  {BULLET}  ascendlabs.space  {BULLET}  "
        f"Source: Google Maps (Playwright)  {BULLET}  {datetime.now().strftime('%B %Y')}"
    )
    ws["A2"].font = header_font(size=8, italic=True)
    ws["A2"].fill = fill(BLUE)
    ws["A2"].alignment = center
    ws.row_dimensions[2].height = 16

    for col, (header, width) in enumerate(zip(headers, col_widths), 1):
        ws.column_dimensions[get_column_letter(col)].width = width
        cell = ws.cell(row=3, column=col, value=header)
        cell.font = header_font()
        cell.fill = fill(BLUE)
        cell.alignment = center
        cell.border = border

    ws.row_dimensions[3].height = 20

    for index, lead in enumerate(ordered_leads, 1):
        row = index + 3
        rating = float(lead.get("rating") or 0)
        reviews = int(lead.get("reviews") or 0)
        has_website = lead.get("has_website") == "Yes"
        row_fill = fill(ALT if index % 2 == 0 else WHITE)

        if not has_website:
            priority = f"{HIGH_ICON} High"
            priority_color = RED
            priority_fill = fill(GOLD_BG)
        elif rating >= 4.3 and reviews >= 30:
            priority = f"{MEDIUM_ICON} Medium"
            priority_color = ORANGE
            priority_fill = row_fill
        else:
            priority = f"{STANDARD_ICON} Standard"
            priority_color = BLUE_LINK
            priority_fill = row_fill

        values = [
            index,
            lead.get("name") or DASH,
            lead.get("type") or DASH,
            lead.get("address") or DASH,
            lead.get("pincode") or DASH,
            lead.get("phone") or DASH,
            "Yes" if has_website else "No",
            lead.get("website") or DASH,
            f"{rating:.1f}{STAR_ICON}" if rating else DASH,
            reviews or DASH,
            priority,
            "Pending",
        ]

        for col, value in enumerate(values, 1):
            cell = ws.cell(row=row, column=col, value=value)
            cell.border = border
            cell.alignment = center if col in (1, 5, 7, 9, 10, 11, 12) else left
            cell.fill = priority_fill if col == 11 else row_fill

            if col == 1:
                cell.font = cell_font(bold=True, color=NAVY)
            elif col == 2:
                cell.font = cell_font(bold=True, color=NAVY)
            elif col == 5:
                cell.font = cell_font(color=MUTED)
            elif col == 6:
                cell.font = cell_font(color=ORANGE)
            elif col == 7:
                cell.font = cell_font(bold=True, color=GREEN if has_website else RED)
                cell.fill = fill(GREEN_BG if has_website else RED_BG)
            elif col == 8:
                if has_website and lead.get("website"):
                    cell.hyperlink = lead["website"]
                    cell.font = cell_font(color=BLUE_LINK, underline="single")
                else:
                    cell.font = cell_font(color=MUTED)
            elif col == 9:
                cell.font = cell_font(bold=True, color=GOLD if rating >= 4.7 else GREEN)
            elif col == 11:
                cell.font = cell_font(bold=True, color=priority_color)
            elif col == 12:
                cell.font = cell_font(bold=True, color=ORANGE)
                cell.fill = fill(STATUS_BG)
            elif col in (3, 4):
                cell.font = cell_font(color=MUTED)
            else:
                cell.font = cell_font()

        ws.row_dimensions[row].height = 30

    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:{last_col}{len(ordered_leads) + 3}"

    summary_row = len(ordered_leads) + 6
    with_website = sum(1 for lead in ordered_leads if lead.get("has_website") == "Yes")
    high_priority = sum(1 for lead in ordered_leads if lead.get("has_website") != "Yes")
    average_rating = (
        round(sum(float(lead.get("rating") or 0) for lead in ordered_leads) / len(ordered_leads), 2)
        if ordered_leads
        else 0
    )

    ws.merge_cells(f"A{summary_row}:C{summary_row}")
    ws[f"A{summary_row}"] = f"{CHART_ICON} SUMMARY"
    ws[f"A{summary_row}"].font = header_font(size=10)
    ws[f"A{summary_row}"].fill = fill(NAVY)
    ws[f"A{summary_row}"].alignment = center
    ws[f"A{summary_row}"].border = border

    summary_items = [
        ("Total Leads", len(ordered_leads)),
        ("Average Rating", f"{average_rating:.2f}{STAR_ICON}" if average_rating else DASH),
        ("With Website", with_website),
        ("No Website", len(ordered_leads) - with_website),
        (f"{HIGH_ICON} High Priority", high_priority),
    ]

    for offset, (label, value) in enumerate(summary_items, 1):
        label_cell = ws.cell(row=summary_row + offset, column=1, value=label)
        value_cell = ws.cell(row=summary_row + offset, column=2, value=value)

        label_cell.font = cell_font(bold=True, color=NAVY)
        label_cell.fill = fill(LIGHT)
        label_cell.alignment = left
        label_cell.border = border

        value_cell.font = cell_font(bold=True)
        value_cell.fill = fill(WHITE)
        value_cell.alignment = center
        value_cell.border = border

        ws.row_dimensions[summary_row + offset].height = 20

    OUTPUT_DIR.mkdir(exist_ok=True)
    path = OUTPUT_DIR / filename
    wb.save(path)
    path_str = str(path)
    print(f"Saved: {path_str}")
    return path_str


BATCH_CONFIG = {
    "restaurants": {
        "categories": ["restaurant", "biryani restaurant", "south indian restaurant",
                       "seafood restaurant", "vegetarian restaurant", "fast food restaurant",
                       "fine dining restaurant", "chettinad restaurant", "north indian restaurant"],
        "areas": ["Anna Nagar", "T Nagar", "Adyar", "Velachery", "OMR Road",
                  "Porur", "Tambaram", "Nungambakkam", "Kilpauk", "Perambur",
                  "Mylapore", "Besant Nagar", "Vadapalani", "Chromepet", "Ambattur",
                  "Sholinganallur", "Medavakkam", "Pallavaram", "Royapettah", "Triplicane"],
    },
    "dental": {
        "categories": ["dental clinic", "dentist", "dental hospital", "orthodontist"],
        "areas": ["Anna Nagar", "T Nagar", "Adyar", "Velachery", "OMR Road",
                  "Nungambakkam", "Kilpauk", "Mylapore", "Besant Nagar",
                  "Vadapalani", "Chromepet", "Tambaram", "Porur", "Perambur", "Ambattur"],
    },
    "salons": {
        "categories": ["beauty salon", "hair salon", "spa", "unisex salon"],
        "areas": ["Anna Nagar", "T Nagar", "Adyar", "Velachery", "Nungambakkam",
                  "Mylapore", "Besant Nagar", "Kilpauk", "OMR Road", "Porur"],
    },
    "gyms": {
        "categories": ["gym", "fitness center", "yoga studio", "crossfit"],
        "areas": ["Anna Nagar", "T Nagar", "Adyar", "Velachery", "Nungambakkam",
                  "OMR Road", "Porur", "Kilpauk", "Mylapore", "Perambur"],
    },
}


# ── Main ──────────────────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(
        description="Google Maps Scraper - No API Key Needed",
        prog=SCRIPT_NAME,
    )
    parser.add_argument("--category", type=str, help='e.g. "restaurant" or "dental clinic"')
    parser.add_argument("--area",     type=str, help='e.g. "Anna Nagar"')
    parser.add_argument("--limit",    type=int, default=100, help="Max leads per search (default: 100)")
    parser.add_argument("--batch",    type=str, help="Run batch: restaurants / dental / salons / gyms")
    parser.add_argument("--visible",  action="store_true", help="Show the browser window (for debugging)")
    parser.add_argument("--allow-repeats", action="store_true", help="Include leads already saved in earlier runs")
    parser.add_argument("--reset-history", action="store_true", help="Clear saved lead history before scraping")
    args = parser.parse_args()

    headless = not args.visible
    if args.reset_history:
        clear_lead_history()

    known_lead_keys = set() if args.allow_repeats else load_lead_history()

    # Single search
    if args.category and args.area:
        leads  = scrape_google_maps(args.category, args.area, args.limit, headless, known_lead_keys)
        fname  = f"{args.category.replace(' ','_')}_{args.area.replace(' ','_')}.xlsx"
        save_excel(leads, fname, title=f"{args.category.title()} — {args.area}, Chennai")
        if not args.allow_repeats:
            save_lead_history(known_lead_keys)

    # Batch search
    elif args.batch:
        config = BATCH_CONFIG.get(args.batch)
        if not config:
            print(f"Unknown batch. Choose: {list(BATCH_CONFIG.keys())}")
            return

        all_leads = []
        total     = len(config['categories']) * len(config['areas'])
        done      = 0

        for category in config['categories']:
            for area in config['areas']:
                done += 1
                print(f"\n[{done}/{total}] {category} - {area}")
                leads = scrape_google_maps(category, area, args.limit or 60, headless, known_lead_keys)
                all_leads.extend(leads)

                if not args.allow_repeats:
                    save_lead_history(known_lead_keys)

                print(f"   Running total: {len(all_leads)} unique leads")

                # Save progress every 5 searches
                if done % 5 == 0:
                    save_excel(all_leads,
                               f"{args.batch}_PARTIAL_{done}of{total}.xlsx",
                               title=f"Chennai {args.batch.title()} — {len(all_leads)} leads (partial)")

                # Longer break every 20 searches to avoid detection
                if done % 20 == 0:
                    print("   Taking a 30s break to avoid detection...")
                    time.sleep(30)

        fname = f"{args.batch}_COMPLETE_{len(all_leads)}_leads.xlsx"
        save_excel(all_leads, fname, title=f"Chennai {args.batch.title()} — {len(all_leads)} leads")
        print(f"\nComplete. {len(all_leads)} unique leads scraped.")

    else:
        print("\nUsage:")
        print("  python scraper.py --category 'restaurant' --area 'Anna Nagar' --limit 100")
        print("  python scraper.py --batch restaurants")
        print("  python scraper.py --batch dental")
        print("  python scraper.py --visible  (shows browser window)")
        print("  python scraper.py --reset-history  (clear saved lead history)")


if __name__ == "__main__":
    main()
