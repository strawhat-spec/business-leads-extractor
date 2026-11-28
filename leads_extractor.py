#!/usr/bin/env python3
"""
Business Leads Extractor
========================
Author : strawxhat_07
Repo   : https://github.com/strawxhat_07/business-leads-extractor
License: MIT

Extracts public B2B business listings, enriches them with contact e-mails found
on company websites, cleans/deduplicates the data and exports a formatted
multi-sheet Excel workbook.

Modes
-----
1. Live Search : Queries OpenStreetMap (Nominatim + Overpass APIs) - open,
                 public, ToS-friendly data. No CAPTCHAs, no API keys.
2. Demo Mode   : Fully offline simulated run that generates 30 realistic (and
                 entirely synthetic) "Dental Clinics in Austin, TX" records.

Usage
-----
    python leads_extractor.py                       # interactive menu
    python leads_extractor.py --demo                # instant offline demo
    python leads_extractor.py --query "Dentist" --location "Austin, TX" --max 25
"""

from __future__ import annotations

import argparse
import random
import re
import sys
import time
from dataclasses import dataclass, asdict, field
from typing import Optional
from urllib.parse import urljoin, urlparse

try:
    import requests
    from bs4 import BeautifulSoup
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError as exc:  # pragma: no cover
    sys.exit(
        f"Missing dependency: {exc.name}\n"
        "Install everything with:  pip install -r requirements.txt"
    )

# --------------------------------------------------------------------------- #
# Configuration
# --------------------------------------------------------------------------- #
APP_NAME = "Business Leads Extractor"
REPO_URL = "https://github.com/strawxhat_07/business-leads-extractor"
API_USER_AGENT = f"business-leads-extractor/1.0 (+{REPO_URL})"  # required by OSM policy

NOMINATIM_URL = "https://nominatim.openstreetmap.org/search"
OVERPASS_URL = "https://overpass-api.de/api/interpreter"

# Rotating desktop user agents, used when visiting business websites.
USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.4 Safari/605.1.15",
    "Mozilla/5.0 (X11; Linux x86_64; rv:125.0) Gecko/20100101 Firefox/125.0",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:125.0) Gecko/20100101 Firefox/125.0",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/123.0 Safari/537.36",
]

REQUEST_TIMEOUT = 10
MIN_DELAY, MAX_DELAY = 1.0, 2.5  # polite delay (seconds) between website requests

# Friendly keyword -> OpenStreetMap tag mapping (extend freely).
CATEGORY_TAGS: dict[str, tuple[str, str]] = {
    "dental": ("amenity", "dentist"),
    "dentist": ("amenity", "dentist"),
    "doctor": ("amenity", "doctors"),
    "clinic": ("amenity", "clinic"),
    "hospital": ("amenity", "hospital"),
    "pharmacy": ("amenity", "pharmacy"),
    "restaurant": ("amenity", "restaurant"),
    "cafe": ("amenity", "cafe"),
    "coffee": ("amenity", "cafe"),
    "bar": ("amenity", "bar"),
    "bank": ("amenity", "bank"),
    "gym": ("leisure", "fitness_centre"),
    "fitness": ("leisure", "fitness_centre"),
    "hotel": ("tourism", "hotel"),
    "real estate": ("office", "estate_agent"),
    "estate agen": ("office", "estate_agent"),
    "lawyer": ("office", "lawyer"),
    "law firm": ("office", "lawyer"),
    "attorney": ("office", "lawyer"),
    "accountant": ("office", "accountant"),
    "insurance": ("office", "insurance"),
    "salon": ("shop", "hairdresser"),
    "hair": ("shop", "hairdresser"),
    "barber": ("shop", "hairdresser"),
    "bakery": ("shop", "bakery"),
    "supermarket": ("shop", "supermarket"),
    "car repair": ("shop", "car_repair"),
    "mechanic": ("shop", "car_repair"),
    "car dealer": ("shop", "car"),
    "florist": ("shop", "florist"),
    "veterinar": ("amenity", "veterinary"),
    "school": ("amenity", "school"),
}

EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")
JUNK_EMAIL_PARTS = ("example.", "sentry", "wixpress", "domain.com", "yourdomain", "email.com")
JUNK_EMAIL_SUFFIXES = (".png", ".jpg", ".jpeg", ".gif", ".svg", ".webp", ".css", ".js")

COLUMNS = [
    "Business Name", "Category", "Phone Number", "Website URL", "Email",
    "Full Street Address", "City", "State/Country", "Rating", "Review Count",
    "Listing URL",
]


# --------------------------------------------------------------------------- #
# Data model
# --------------------------------------------------------------------------- #
@dataclass
class Lead:
    """A single cleaned business lead."""

    business_name: str
    category: str = "N/A"
    phone: str = "N/A"
    website: str = "No Website"
    email: str = "N/A"
    address: str = "N/A"
    city: str = "N/A"
    state_country: str = "N/A"
    rating: Optional[float] = None
    reviews: Optional[int] = None
    listing_url: str = "N/A"
    _meta: dict = field(default_factory=dict, repr=False)

    def to_row(self) -> list:
        """Return the lead as a row matching COLUMNS."""
        return [
            self.business_name, self.category, self.phone, self.website,
            self.email, self.address, self.city, self.state_country,
            self.rating if self.rating is not None else "N/A",
            self.reviews if self.reviews is not None else "N/A",
            self.listing_url,
        ]


# --------------------------------------------------------------------------- #
# Terminal helpers
# --------------------------------------------------------------------------- #
def banner() -> None:
    """Print the application banner."""
    line = "=" * 62
    print(f"\n{line}\n  {APP_NAME}  |  by strawxhat_07\n  {REPO_URL}\n{line}")


def progress(i: int, total: int, label: str) -> None:
    """Render an in-place progress line such as: [7/25] Extracting... Name  [####---]."""
    width = 24
    filled = int(width * i / total) if total else width
    bar = "#" * filled + "-" * (width - filled)
    pct = int(100 * i / total) if total else 100
    print(f"\r[{i}/{total}] Extracting... {label[:34]:<34} [{bar}] {pct:3d}%", end="", flush=True)
    if i == total:
        print()


# --------------------------------------------------------------------------- #
# Cleaning utilities
# --------------------------------------------------------------------------- #
def standardize_phone(raw: Optional[str], default_country: str = "US") -> str:
    """
    Normalize a phone number.

    US/Canada numbers -> "(512) 555-0142". Other numbers keep an international
    "+<digits>" form. Returns "N/A" when nothing usable is found.
    """
    if not raw:
        return "N/A"
    raw = raw.split(";")[0].strip()  # OSM may hold several numbers separated by ';'
    digits = re.sub(r"\D", "", raw)
    if not digits:
        return "N/A"
    if default_country == "US" or raw.startswith("+1"):
        if len(digits) == 11 and digits.startswith("1"):
            digits = digits[1:]
        if len(digits) == 10:
            return f"({digits[:3]}) {digits[3:6]}-{digits[6:]}"
    if raw.startswith("+") and 8 <= len(digits) <= 15:
        return f"+{digits}"
    return raw if len(digits) >= 7 else "N/A"


def normalize_url(url: Optional[str]) -> str:
    """Ensure a website value is a full http(s) URL, else 'No Website'."""
    if not url:
        return "No Website"
    url = url.strip()
    if not url.lower().startswith(("http://", "https://")):
        url = "https://" + url
    return url if urlparse(url).netloc else "No Website"


def _key_text(text: str) -> str:
    """Lowercase and strip punctuation/whitespace for fuzzy comparison."""
    return re.sub(r"[^a-z0-9]", "", text.lower())


def deduplicate(leads: list[Lead]) -> tuple[list[Lead], int]:
    """
    Remove duplicates by normalized phone number OR by (name + address).

    Returns (unique_leads, removed_count). First occurrence wins.
    """
    seen_phones: set[str] = set()
    seen_name_addr: set[str] = set()
    unique: list[Lead] = []
    for lead in leads:
        phone_key = re.sub(r"\D", "", lead.phone)[-10:] if lead.phone != "N/A" else ""
        na_key = _key_text(lead.business_name) + "|" + _key_text(lead.address)
        if (phone_key and phone_key in seen_phones) or na_key in seen_name_addr:
            continue
        if phone_key:
            seen_phones.add(phone_key)
        seen_name_addr.add(na_key)
        unique.append(lead)
    return unique, len(leads) - len(unique)


# --------------------------------------------------------------------------- #
# Live extraction (OpenStreetMap)
# --------------------------------------------------------------------------- #
def polite_sleep() -> None:
    """Sleep a random, human-like interval to avoid hammering servers."""
    time.sleep(random.uniform(MIN_DELAY, MAX_DELAY))


def build_session() -> requests.Session:
    """Create a requests session with retry-friendly defaults."""
    session = requests.Session()
    session.headers.update({"Accept-Language": "en-US,en;q=0.9"})
    return session


def geocode(session: requests.Session, location: str) -> tuple[tuple[float, float, float, float], str]:
    """Resolve a location string to a bounding box (south, west, north, east) + country code."""
    resp = session.get(
        NOMINATIM_URL,
        params={"q": location, "format": "jsonv2", "limit": 1, "addressdetails": 1},
        headers={"User-Agent": API_USER_AGENT},
        timeout=REQUEST_TIMEOUT,
    )
    resp.raise_for_status()
    data = resp.json()
    if not data:
        raise ValueError(f"Could not find location: '{location}'")
    s, n, w, e = (float(x) for x in data[0]["boundingbox"])  # Nominatim: S, N, W, E
    country = data[0].get("address", {}).get("country_code", "us").upper()
    return (s, w, n, e), country


def build_overpass_query(keyword: str, bbox: tuple[float, float, float, float], limit: int) -> str:
    """Build an Overpass QL query from a keyword, using tag mapping or a name regex fallback."""
    s, w, n, e = bbox
    kw = keyword.lower()
    matches = [tag for key, tag in CATEGORY_TAGS.items() if key in kw]
    if matches:
        body = "".join(f'nwr["{k}"="{v}"]["name"]({s},{w},{n},{e});' for k, v in dict.fromkeys(matches))
    else:
        safe = re.sub(r'["\\]', "", keyword)
        body = f'nwr["name"~"{safe}",i]({s},{w},{n},{e});'
    # Over-fetch so we still have enough after cleaning / dedup.
    return f"[out:json][timeout:60];({body});out center tags {max(limit * 4, 40)};"


def fetch_osm_elements(session: requests.Session, keyword: str, bbox, limit: int) -> list[dict]:
    """Run the Overpass query and return raw elements."""
    resp = session.post(
        OVERPASS_URL,
        data={"data": build_overpass_query(keyword, bbox, limit)},
        headers={"User-Agent": API_USER_AGENT},
        timeout=90,
    )
    resp.raise_for_status()
    return resp.json().get("elements", [])


def element_to_lead(el: dict, fallback_category: str, location: str, country: str) -> Optional[Lead]:
    """Convert a raw OSM element into a Lead (or None if it has no usable name)."""
    tags = el.get("tags", {})
    name = tags.get("name")
    if not name:
        return None

    street = " ".join(filter(None, [tags.get("addr:housenumber"), tags.get("addr:street")]))
    parts = [street, tags.get("addr:city"), tags.get("addr:state"), tags.get("addr:postcode")]
    address = ", ".join(p for p in parts if p) or "N/A"

    loc_parts = [p.strip() for p in location.split(",")]
    city = tags.get("addr:city") or loc_parts[0]
    state = tags.get("addr:state") or (loc_parts[1] if len(loc_parts) > 1 else country)

    cat_raw = next((tags[k] for k in ("amenity", "shop", "office", "healthcare", "tourism", "leisure") if k in tags), "")
    category = cat_raw.replace("_", " ").title() if cat_raw else fallback_category.title()

    site = tags.get("website") or tags.get("contact:website") or tags.get("url")
    return Lead(
        business_name=name.strip(),
        category=category,
        phone=standardize_phone(tags.get("phone") or tags.get("contact:phone"),
                                "US" if country == "US" else country),
        website=normalize_url(site),
        email=(tags.get("email") or tags.get("contact:email") or "N/A").strip(),
        address=address,
        city=city,
        state_country=state,
        listing_url=f"https://www.openstreetmap.org/{el.get('type', 'node')}/{el.get('id')}",
    )


def find_email_on_website(session: requests.Session, url: str) -> str:
    """
    Look for a public contact e-mail on a business website.

    Checks the homepage first, then up to two 'contact' style pages.
    Returns 'N/A' when nothing valid is found or the site is unreachable.
    """

    def clean(candidates: list[str]) -> Optional[str]:
        for c in candidates:
            c = c.strip().lower().rstrip(".")
            if c.endswith(JUNK_EMAIL_SUFFIXES) or any(j in c for j in JUNK_EMAIL_PARTS):
                continue
            return c
        return None

    def get_html(target: str) -> Optional[str]:
        try:
            r = session.get(target, headers={"User-Agent": random.choice(USER_AGENTS)},
                            timeout=REQUEST_TIMEOUT, allow_redirects=True)
            if r.ok and "text/html" in r.headers.get("Content-Type", ""):
                return r.text
        except requests.RequestException:
            pass
        return None

    html = get_html(url)
    if not html:
        return "N/A"

    def extract(page_html: str) -> Optional[str]:
        soup = BeautifulSoup(page_html, "html.parser")
        mailtos = [a["href"][7:].split("?")[0] for a in soup.find_all("a", href=True)
                   if a["href"].lower().startswith("mailto:")]
        return clean(mailtos) or clean(EMAIL_RE.findall(soup.get_text(" ")))

    found = extract(html)
    if found:
        return found

    soup = BeautifulSoup(html, "html.parser")
    contact_links = []
    for a in soup.find_all("a", href=True):
        if "contact" in (a["href"] + a.get_text()).lower():
            full = urljoin(url, a["href"])
            if urlparse(full).netloc == urlparse(url).netloc and full not in contact_links:
                contact_links.append(full)
    for link in contact_links[:2]:
        polite_sleep()
        page = get_html(link)
        if page and (found := extract(page)):
            return found
    return "N/A"


def run_live(query: str, location: str, max_results: int, find_emails: bool = True) -> list[Lead]:
    """Run a live extraction from OpenStreetMap and enrich leads with website e-mails."""
    session = build_session()
    print(f"\n[*] Resolving location '{location}' ...")
    bbox, country = geocode(session, location)
    polite_sleep()

    print(f"[*] Searching '{query}' in {location} ...")
    elements = fetch_osm_elements(session, query, bbox, max_results)
    leads = [l for el in elements if (l := element_to_lead(el, query, location, country))]
    leads, _ = deduplicate(leads)

    # Prefer richer records (phone + website) so clients get the best leads first.
    leads.sort(key=lambda l: (l.phone == "N/A") + (l.website == "No Website"))
    leads = leads[:max_results]
    if not leads:
        return []

    total = len(leads)
    print(f"[*] Found {total} listings. Enriching...\n")
    for i, lead in enumerate(leads, 1):
        progress(i, total, lead.business_name)
        if find_emails and lead.email == "N/A" and lead.website != "No Website":
            lead.email = find_email_on_website(session, lead.website)
            polite_sleep()
    return leads


# --------------------------------------------------------------------------- #
# Demo mode (offline, synthetic data)
# --------------------------------------------------------------------------- #
DEMO_NAMES = [
    "Barton Springs Family Dentistry", "Zilker Park Dental Studio", "South Congress Smiles",
    "Hyde Park Dental Care", "Lakeline Dental Associates", "Mueller Modern Dentistry",
    "Rainey Street Orthodontics", "Domain Premier Dental", "Westlake Hills Dental Group",
    "Round Rock Gentle Dental", "Cedar Park Family Smiles", "Pflugerville Pediatric Dentistry",
    "Travis Heights Dental Arts", "Capital City Dental Implants", "Lone Star Smile Center",
    "Bee Cave Cosmetic Dentistry", "Riverside Dental Wellness", "Austin Oaks Dental",
    "Clarksville Dental Boutique", "Tarrytown Dental Partners", "Crestview Family Dental",
    "North Loop Dental Studio", "Onion Creek Dental Care", "Brodie Lane Dentistry",
    "Anderson Mill Smiles", "Steiner Ranch Dental", "Burnet Road Dental Group",
    "Slaughter Lane Family Dental", "Bouldin Creek Dentistry", "Hill Country Orthodontics",
]
DEMO_CATEGORIES = ["Dentist", "Family Dentist", "Cosmetic Dentist", "Orthodontist",
                   "Pediatric Dentist", "Dental Implants Provider"]
DEMO_STREETS = ["S Lamar Blvd", "Congress Ave", "Burnet Rd", "W Anderson Ln", "E Riverside Dr",
                "Guadalupe St", "Slaughter Ln", "Brodie Ln", "Research Blvd", "Manor Rd",
                "Barton Springs Rd", "Lake Austin Blvd", "N Mopac Expy", "William Cannon Dr"]
DEMO_CITY_OVERRIDE = {"Round Rock": "Round Rock", "Cedar Park": "Cedar Park",
                      "Pflugerville": "Pflugerville", "Bee Cave": "Bee Cave",
                      "Westlake Hills": "Westlake Hills"}


def generate_demo_leads(seed: int = 7) -> list[Lead]:
    """
    Build 30 realistic but fully synthetic dental-clinic leads for Austin, TX,
    plus 2 deliberate duplicates so the dedup step visibly does its job.
    Phone numbers use the reserved fictional 555-01XX range.
    """
    rng = random.Random(seed)
    leads: list[Lead] = []
    for idx, name in enumerate(DEMO_NAMES):
        slug = re.sub(r"[^a-z0-9]+", "", name.lower())
        city = next((c for k, c in DEMO_CITY_OVERRIDE.items() if k in name), "Austin")
        has_site = idx % 7 != 3  # roughly 1 in 7 has no website
        website = f"https://www.{slug}.com" if has_site else "No Website"
        email = f"info@{slug}.com" if has_site and rng.random() < 0.75 else "N/A"
        leads.append(Lead(
            business_name=name,
            category=rng.choice(DEMO_CATEGORIES),
            phone=f"(512) 555-01{idx:02d}",
            website=website,
            email=email,
            address=f"{rng.randint(100, 9800)} {rng.choice(DEMO_STREETS)}, {city}, TX 787{rng.randint(1, 59):02d}",
            city=city,
            state_country="TX, USA",
            rating=round(rng.uniform(3.8, 5.0), 1),
            reviews=rng.randint(12, 640),
            listing_url=f"https://maps.example.com/place/{slug}",
        ))

    # Inject two duplicates with different phone/name formatting.
    for src_idx, fmt_phone in ((4, "512.555.0104"), (17, "+1 512 555 0117")):
        dup = Lead(**{k: v for k, v in asdict(leads[src_idx]).items() if k != "_meta"})
        dup.business_name = dup.business_name.upper()
        dup.phone = fmt_phone
        leads.append(dup)
    return leads


def run_demo() -> list[Lead]:
    """Simulate an extraction run with a live progress bar and return the demo leads."""
    print("\n[*] DEMO MODE - simulated run: 'Dental Clinics in Austin, TX'")
    print("[*] Offline-safe: no network requests, no CAPTCHAs.\n")
    leads = generate_demo_leads()
    total = len(leads)
    for i, lead in enumerate(leads, 1):
        progress(i, total, lead.business_name)
        time.sleep(random.uniform(0.05, 0.16))
    return leads


# --------------------------------------------------------------------------- #
# Excel export
# --------------------------------------------------------------------------- #
HEADER_FILL = PatternFill("solid", start_color="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
LINK_FONT = Font(color="0563C1", underline="single", name="Calibri")
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _autofit(ws, min_w: int = 10, max_w: int = 60) -> None:
    """Auto-fit column widths to their longest cell value."""
    for col in ws.columns:
        longest = max((len(str(c.value)) for c in col if c.value is not None), default=0)
        ws.column_dimensions[get_column_letter(col[0].column)].width = max(min_w, min(longest + 3, max_w))


def _is_url(value) -> bool:
    return isinstance(value, str) and value.lower().startswith(("http://", "https://"))


def export_excel(leads: list[Lead], path: str, title: str) -> None:
    """Write the All_Leads and Summary_Stats sheets to an .xlsx workbook."""
    wb = Workbook()

    # ---- Sheet 1: All_Leads -------------------------------------------------
    ws = wb.active
    ws.title = "All_Leads"
    ws.append(COLUMNS)
    for cell in ws[1]:
        cell.font, cell.fill, cell.border = HEADER_FONT, HEADER_FILL, BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    url_cols = {COLUMNS.index("Website URL") + 1, COLUMNS.index("Listing URL") + 1}
    for lead in leads:
        ws.append(lead.to_row())
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = BORDER
            cell.alignment = Alignment(vertical="center")
            if cell.column in url_cols and _is_url(cell.value):
                cell.hyperlink, cell.font = cell.value, LINK_FONT
            elif cell.column == COLUMNS.index("Email") + 1 and "@" in str(cell.value):
                cell.hyperlink, cell.font = f"mailto:{cell.value}", LINK_FONT
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    _autofit(ws)

    # ---- Sheet 2: Summary_Stats --------------------------------------------
    ss = wb.create_sheet("Summary_Stats")
    total = len(leads)
    with_site = sum(1 for l in leads if l.website != "No Website")
    with_email = sum(1 for l in leads if "@" in l.email)
    rated = [l for l in leads if l.rating is not None]
    avg_rating = round(sum(l.rating for l in rated) / len(rated), 2) if rated else "N/A"

    ss["A1"] = f"Lead Summary - {title}"
    ss["A1"].font = Font(bold=True, size=14, color="1F4E78")
    ss.append([])
    ss.append(["Metric", "Value"])
    metrics = [
        ("Total leads found", total),
        ("Leads WITH website", with_site),
        ("Leads WITHOUT website", total - with_site),
        ("% with website", f"{with_site / total:.0%}" if total else "0%"),
        ("Leads with email", with_email),
        ("Average rating", avg_rating),
    ]
    for m in metrics:
        ss.append(list(m))
    header_rows = [3]

    ss.append([])
    ss.append(["Top-Rated Businesses", "Rating", "Reviews", "Phone", "Website URL"])
    header_rows.append(ss.max_row)
    top = sorted(rated, key=lambda l: (l.rating, l.reviews or 0), reverse=True)[:5]
    if top:
        for l in top:
            ss.append([l.business_name, l.rating, l.reviews, l.phone, l.website])
    else:
        ss.append(["No rating data available from this source", "", "", "", ""])

    for r in header_rows:
        for cell in ss[r]:
            if cell.value is not None:
                cell.font, cell.fill, cell.border = HEADER_FONT, HEADER_FILL, BORDER
    for row in ss.iter_rows(min_row=4):
        for cell in row:
            if _is_url(cell.value):
                cell.hyperlink, cell.font = cell.value, LINK_FONT
    _autofit(ss)

    wb.save(path)


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def parse_args() -> argparse.Namespace:
    """Parse command-line arguments."""
    p = argparse.ArgumentParser(
        description="Extract public business leads and export them to a formatted Excel workbook.",
        epilog="Run with no arguments for the interactive menu.",
    )
    p.add_argument("--demo", action="store_true", help="Run the offline demo (30 sample dental leads).")
    p.add_argument("--query", "-q", help='Business category/keyword, e.g. "Dental Clinics".')
    p.add_argument("--location", "-l", help='City / region, e.g. "Austin, TX".')
    p.add_argument("--max", "-m", type=int, default=25, dest="max_results", help="Max results (default 25).")
    p.add_argument("--output", "-o", default="business_leads.xlsx", help="Output file (default business_leads.xlsx).")
    p.add_argument("--no-email", action="store_true", help="Skip website e-mail enrichment (faster).")
    return p.parse_args()


def interactive_menu() -> argparse.Namespace:
    """Show the interactive menu and return args equivalent to the CLI flags."""
    banner()
    print("\n  [1] Live Search      - extract real public listings (OpenStreetMap)")
    print("  [2] Demo / Sample    - instant offline run (30 sample leads)  <- default\n")
    choice = input("Select mode [1/2, Enter = Demo]: ").strip()
    ns = argparse.Namespace(demo=True, query=None, location=None, max_results=25,
                            output="business_leads.xlsx", no_email=False)
    if choice != "1":
        return ns

    ns.demo = False
    ns.query = input('Business category / keyword (e.g. "Dental Clinics"): ').strip()
    ns.location = input('Location / city (e.g. "Austin, TX"): ').strip()
    raw_max = input("Max results [25]: ").strip()
    ns.max_results = int(raw_max) if raw_max.isdigit() and int(raw_max) > 0 else 25
    if not ns.query or not ns.location:
        print("[!] Category and location are required - falling back to Demo Mode.")
        ns.demo = True
    return ns


def main() -> int:
    """Program entry point."""
    args = parse_args()
    if not (args.demo or args.query):
        args = interactive_menu()
    else:
        banner()

    if not args.demo and not (args.query and args.location):
        print("[!] --query and --location are both required for live search (or use --demo).")
        return 2

    try:
        if args.demo:
            title = "Dental Clinics in Austin, TX (Demo)"
            raw = run_demo()
        else:
            title = f"{args.query} in {args.location}"
            raw = run_live(args.query, args.location, args.max_results, not args.no_email)
    except KeyboardInterrupt:
        print("\n[!] Cancelled by user.")
        return 130
    except (requests.RequestException, ValueError) as exc:
        print(f"\n[!] Extraction failed: {exc}")
        print("    Tip: check your connection, or try --demo for an offline run.")
        return 1

    if not raw:
        print("[!] No listings found. Try a broader keyword or a larger area.")
        return 0

    print("\n[*] Cleaning & deduplicating records ...")
    leads, removed = deduplicate(raw)
    print(f"    Removed {removed} duplicate(s) -> {len(leads)} unique leads.")

    try:
        export_excel(leads, args.output, title)
    except PermissionError:
        print(f"[!] Cannot write '{args.output}'. Close it in Excel and try again.")
        return 1

    with_site = sum(1 for l in leads if l.website != "No Website")
    print(f"\n[OK] Exported {len(leads)} leads -> {args.output}")
    print(f"     With website: {with_site} | Without: {len(leads) - with_site} | "
          f"With email: {sum('@' in l.email for l in leads)}")
    print("     Sheets: All_Leads, Summary_Stats\n")
    return 0


if __name__ == "__main__":
    sys.exit(main())
