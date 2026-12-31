import csv
import datetime
import html
import json
import os
import re
import socket
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from threading import Lock
from urllib.parse import quote, urljoin, urlsplit, urlunsplit

import requests
import urllib3.util.connection as urllib3_cn
from bs4 import BeautifulSoup
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

try:
    import openpyxl
except ImportError:
    print("[FATAL] Missing library 'openpyxl'. Install it first using: pip install openpyxl")
    sys.exit(1)

# ================= Force IPv4 to Prevent ConnectTimeout on Windows =================
def allowed_gai_family():
    return socket.AF_INET

urllib3_cn.allowed_gai_family = allowed_gai_family

# ================= Script Configuration =================
BASE_URL = "https://www.faircointl.com"
API_URL = f"{BASE_URL}/ProductsApi.ashx"

RULES_EXCEL = "Fairco Brands.xlsx"                # Sheet 1: 'all' brands | Sheet 2: selected product codes
CUSTOM_SEO_EXCEL = "Fairco_Custom_SEO.xlsx"       # Optional Layer 2 SEO overrides (Code, Custom_Title, Custom_Description)
CACHE_FILE = "pid_cache.json"                     # Permanent PID -> item_code cache
IMAGE_CACHE_FILE = "image_cache.json"             # Permanent PID -> verified image URL cache
OUTPUT_CSV = "fairco_google_meta_feed.csv"        # Final cleaned, filtered & SEO-optimized feed
SKIPPED_IMAGES_CSV = "skipped_missing_images.csv" # Log of products excluded due to 404 or placeholder images

# Safety Guard & Smart Retry Settings (prevent wiping/overwriting feeds on server timeouts)
MIN_EXPORT_ITEMS = 1000          # Abort without overwriting OUTPUT_CSV if exported items < this threshold
MIN_API_COMPLETION_RATIO = 0.80  # Abort if API fetch stops early with < 80% of totalCount
API_MAX_ATTEMPTS = 3             # Total API fetch attempts before aborting (1 initial + 2 retries)
API_RETRY_DELAYS = [300, 600]    # Wait times in seconds before retry #2 (5 min) and retry #3 (10 min)

# Image Verification & Cloudflare CDN (wsrv.nl) Settings
USE_IMAGE_CDN = True             # Route verified URLs through wsrv.nl to avoid IIS crawl-burst throttling
THUMBNAIL_FALLBACK_SIZE = 800    # Pad/upscale Thumbnail fallbacks to 800x800 white-bg (>= 500x500 GMC 2027 rule)
IMAGE_WORKERS = 12               # Concurrent threads for lightweight HEAD image verification
MISSING_RECHECK_DAYS = 1         # Re-check previously missing images after N days
FALLBACK_RECHECK_DAYS = 7        # Re-check Thumbnail fallbacks after N days in case higher-res becomes available

# Placeholder and non-product image patterns to always reject
INVALID_IMAGE_PATTERNS = (
    "noimage",
    "no_image",
    "notavailable",
    "outofstock",
    "placeholder",
    "comingsoon",
    "/features/",
    "/logo",
    "/icon",
)

PAGE_SIZE = 200                  # Number of products per API batch
MAX_WORKERS = 6                  # Concurrent threads for fetching missing item_codes
SAVE_EVERY = 100                 # Auto-save caches every N newly processed products
CONNECT_TIMEOUT = 30             # Seconds to wait for initial TCP connection
READ_TIMEOUT = 60                # Seconds to wait for server response body
IMAGE_HEAD_TIMEOUT = 15          # Seconds to wait for lightweight image HEAD check

API_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Accept": "application/json, text/javascript, */*; q=0.01",
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": f"{BASE_URL}/products.aspx",
}

HTML_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": f"{BASE_URL}/products.aspx",
}

CSV_COLUMNS = [
    "id", "title", "description", "link", "image_link",
    "availability", "price", "sale_price", "condition",
    "brand", "mpn", "product_type"
]

SKIPPED_IMAGES_COLUMNS = [
    "pid", "item_code", "mpn", "brand", "title", "raw_img_src", "link"
]

# Brands NOT prepended to product titles (internal/factory codes)
EXCLUDED_BRAND_PREFIX = {
    "ryn", "fairco", "tranbo", "dingli", "reap",
    "chanyi", "nora", "bdr", "rebolt", "2*3"
}

# Non-descriptive categories NOT appended to titles/descriptions
NON_DESCRIPTIVE_CATEGORIES = {
    "new arrival", "primo", "offers", "sale", "featured", "all", "other", "misc"
}

# Lebanon stationery, art, craft & gifts SEO synonym dictionary
CATEGORY_SYNONYMS = {
    "brush": "painting brush, artist brushes, acrylic & watercolor brush set, art supplies",
    "colored pencil": "coloring pencils, coloured pencils, drawing pencils, school & art stationery",
    "coloring pencil": "colored pencils, coloured pencils, drawing pencils, school & art stationery",
    "colour pencil": "coloring pencils, colored pencils, drawing pencils, school & art stationery",
    "gel pen": "gel ink pen, smooth writing pen, school & office stationery",
    "roller": "rollerball pen, liquid ink pen, smooth writing pen, office & school stationery",
    "ballpoint": "ballpoint pen, everyday writing pen, office & school stationery",
    "marker": "permanent & art markers, drawing & highlighting supplies, stationery",
    "whiteboard": "whiteboard, dry erase board, office & classroom supplies",
    "notebook": "notebook, writing pad, school & office stationery",
    "copybook": "copybook, school exercise book, stationery",
    "diary": "planner, agenda, 2027 diary, office & desk organizer",
    "calendar": "desk calendar, planner, office stationery",
    "canvas": "painting canvas, stretched canvas, acrylic & oil painting art supplies",
    "clay": "modeling clay, air dry clay, kids craft & sculpting supplies",
    "resin": "epoxy resin, resin craft supplies, DIY jewelry & art materials",
    "cutter": "craft knife, utility cutter, precision cutting tool, art & office supplies",
    "glue": "adhesive, craft & office glue, school stationery",
    "adhesive": "glue, tape, craft & office adhesive supplies",
    "tape": "adhesive tape, packaging & office tape, stationery",
    "calculator": "scientific & desk calculator, school & office electronics",
    "batter": "alkaline batteries, long-lasting power cells",
    "paint": "acrylic, watercolor & gouache art paints, fine art supplies",
    "acrylic": "acrylic paint, fine art & craft painting supplies",
    "watercolor": "watercolour paint, fine art & illustration supplies",
    "gift box": "gift packaging box, decorative gift boxes & ribbons",
    "water bottle": "reusable drinking bottle, school & sport water bottle",
    "toy": "kids toys, creative play & educational gifts",
    "puzzle": "jigsaw puzzle, educational brain teaser game",
    "board game": "family board games, strategy & kids games",
    "educational": "STEM learning kit, educational science & craft set",
    "maquet": "architectural model making, maquette trees & scale scenery supplies",
    "sign holder": "acrylic display stand, plexi menu & flyer holder, office & retail signage",
    "stamp": "self-inking rubber stamp, office & business stamp",
    "sticky note": "self-stick notes, memo pads, office & study stationery",
    "bead": "craft beads, jewelry making & DIY kids craft supplies",
    "wooden": "wood craft supplies, DIY hobby & school craft materials",
    "styrofoam": "foam craft shapes, DIY school project & decoration supplies",
    "birthday": "party decorations, birthday celebration supplies",
    "paper": "drawing & printing paper, fine art & office paper pads",
    "sketch": "sketchbook, drawing pad, artist paper supplies",
}

cache_lock = Lock()
image_cache_lock = Lock()


# ================= Dual-Sheet Marketing Rules Loader =================
def load_marketing_rules(excel_path):
    if not os.path.exists(excel_path):
        print(f"[FATAL] Rules Excel file not found: '{excel_path}'")
        print("        Place 'Fairco Brands.xlsx' in the same folder as generate.py and try again.")
        sys.exit(1)

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    sheet_names = wb.sheetnames

    # Sheet 1: Brands marked 'all'
    ws_brands = wb[sheet_names[0]]
    all_brands_map = {}

    for row in ws_brands.iter_rows(values_only=True):
        if not row:
            continue
        brand_val = None
        mode_val = None

        if len(row) >= 3 and row[1] is not None and str(row[1]).strip() != "":
            brand_val = row[1]
            mode_val = row[2]
        elif len(row) >= 2 and row[0] is not None and str(row[0]).strip() != "":
            c0 = str(row[0]).strip()
            c1 = str(row[1]).strip() if row[1] is not None else ""
            if c1.lower() == "all":
                brand_val = c0
                mode_val = c1
            else:
                brand_val = c1
                mode_val = ""

        if brand_val is None:
            continue
        brand_name = clean_text(str(brand_val))
        mode_str = clean_text(str(mode_val)).lower() if mode_val is not None else ""

        if not brand_name or brand_name.lower() in ("brand", "brands", "brand name", "total", "total (all brands)"):
            continue
        if mode_str == "all" and brand_name.lower() not in all_brands_map:
            all_brands_map[brand_name.lower()] = brand_name

    # Sheet 2: Selected product codes
    selected_codes_map = {}
    if len(sheet_names) >= 2:
        ws_codes = wb[sheet_names[1]]
        for row in ws_codes.iter_rows(values_only=True):
            if not row:
                continue
            for val in row:
                if val is None:
                    continue
                code = clean_text(str(val))
                if not code or code.lower() in ("id", "code", "code2", "mpn", "item_code", "product code"):
                    continue
                if code.lower() not in selected_codes_map:
                    selected_codes_map[code.lower()] = code
                break

    if not all_brands_map and not selected_codes_map:
        print(f"[FATAL] No 'all' brands or selected codes found inside '{excel_path}'.")
        sys.exit(1)

    return all_brands_map, selected_codes_map, sheet_names


# ================= Layer 2: Optional Custom SEO Loader =================
def load_custom_seo(excel_path):
    """Load optional Custom_Title & Custom_Description overrides from Fairco_Custom_SEO.xlsx."""
    if not os.path.exists(excel_path):
        return {}

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return {}

    headers = [str(h).strip().lower() if h is not None else "" for h in rows[0]]
    code_idx = headers.index("code") if "code" in headers else 0
    title_idx = headers.index("custom_title") if "custom_title" in headers else None
    desc_idx = headers.index("custom_description") if "custom_description" in headers else None

    overrides = {}
    for row in rows[1:]:
        if not row or code_idx >= len(row) or row[code_idx] is None:
            continue
        code = clean_text(str(row[code_idx]))
        if not code:
            continue
        c_title = clean_text(str(row[title_idx])) if (title_idx is not None and title_idx < len(row) and row[title_idx]) else ""
        c_desc = clean_text(str(row[desc_idx])) if (desc_idx is not None and desc_idx < len(row) and row[desc_idx]) else ""
        if c_title or c_desc:
            overrides[code.lower()] = {"title": c_title[:150], "description": c_desc}

    return overrides


# ================= HTTP Session Builder =================
def create_session(for_html=False, pool_size=None):
    session = requests.Session()
    session.trust_env = False
    session.headers.update(HTML_HEADERS if for_html else API_HEADERS)

    effective_pool = pool_size or (max(MAX_WORKERS, IMAGE_WORKERS) + 4)
    retry_strategy = Retry(
        total=4,
        connect=4,
        read=4,
        backoff_factor=2,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["HEAD", "GET"],
    )
    adapter = HTTPAdapter(
        max_retries=retry_strategy,
        pool_connections=effective_pool,
        pool_maxsize=effective_pool,
    )
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    return session


# ================= Data Cleaning & Layer 1 SEO Engine =================
def decode_unicode_escapes(text):
    if not text:
        return ""
    return re.sub(r"\\u([0-9a-fA-F]{4})", lambda m: chr(int(m.group(1), 16)), str(text)).strip()


def clean_text(text):
    if not text:
        return ""
    s = html.unescape(str(text))
    s = s.replace("\xa0", " ").replace("\r", " ").replace("\n", " ").replace("\t", " ")
    return re.sub(r"\s{2,}", " ", s).strip()


def smart_title_case(text):
    latin_chars = [c for c in text if ("A" <= c <= "Z") or ("a" <= c <= "z")]
    if not latin_chars or not all("A" <= c <= "Z" for c in latin_chars):
        return text

    words = text.split(" ")
    out = []
    for w in words:
        if any("\u0600" <= c <= "\u06FF" for c in w):
            out.append(w)
        elif re.match(r"^\d+[A-Z]+$", w):
            out.append(w)
        elif "/" in w:
            out.append("/".join(p.capitalize() for p in w.split("/")))
        else:
            out.append(w.capitalize())
    return " ".join(out)


def encode_image_url(url):
    parts = urlsplit(url)
    encoded_path = quote(parts.path, safe="/:@!$&'()*+,;=-._~%")
    return urlunsplit((parts.scheme, parts.netloc, encoded_path, parts.query, parts.fragment))


def is_invalid_image_url(url_or_path):
    """Return True if URL/path is empty, a placeholder (e.g. imagenotAvailable), or a feature swatch."""
    if not url_or_path:
        return True
    low = str(url_or_path).replace("\\", "/").strip().lower()
    return any(pattern in low for pattern in INVALID_IMAGE_PATTERNS)


def format_final_image_url(resolved_url, source):
    """Wrap verified image URLs with wsrv.nl CDN and enforce >= 500x500 px on Thumbnail fallbacks."""
    if not resolved_url or is_invalid_image_url(resolved_url):
        return ""
    if not USE_IMAGE_CDN:
        return resolved_url

    encoded_target = quote(resolved_url, safe="")
    if source == "thumbnail":
        return (
            f"https://wsrv.nl/?url={encoded_target}"
            f"&w={THUMBNAIL_FALLBACK_SIZE}&h={THUMBNAIL_FALLBACK_SIZE}"
            f"&fit=contain&bg=ffffff&cbg=ffffff&output=jpg&q=85"
        )
    return f"https://wsrv.nl/?url={encoded_target}&bg=ffffff&output=jpg&q=85"


def optimize_title_seo(raw_title, brand, category):
    """Layer 1 automatic SEO title cleaner & enricher (feed-only, does not alter website)."""
    t = smart_title_case(raw_title)
    t = re.sub(r"\?{2,}", "", t)
    t = re.sub(r"\b\d{2}BS\d+[A-Z0-9]*\b", "", t, flags=re.IGNORECASE)
    t = re.sub(r"\bW/", "With ", t, flags=re.IGNORECASE)
    t = re.sub(
        r"(\d+(?:\.\d+)?)\s*\*\s*(\d+(?:\.\d+)?)(?:\s*\*\s*(\d+(?:\.\d+)?))?",
        lambda m: f"{m.group(1)} x {m.group(2)}" + (f" x {m.group(3)}" if m.group(3) else ""),
        t,
    )
    t = re.sub(r"\bBall\s+Point\b", "Ballpoint", t, flags=re.IGNORECASE)
    t = re.sub(r"\bNote\s+Book\b", "Notebook", t, flags=re.IGNORECASE)
    t = re.sub(r"\bCopy\s+Book\b", "Copybook", t, flags=re.IGNORECASE)
    t = re.sub(r"\bWhite\s*Board\b", "Whiteboard", t, flags=re.IGNORECASE)
    t = re.sub(r"\s{2,}", " ", t).strip(" -/")

    b_clean = str(brand).strip()
    if b_clean and b_clean.lower() not in EXCLUDED_BRAND_PREFIX:
        b_norm = re.sub(r"[\s\-]+", "", b_clean.lower())
        t_norm = re.sub(r"[\s\-]+", "", t.lower())
        if b_norm not in t_norm:
            t = f"{b_clean} {t}"

    cat_clean = str(category).strip()
    if cat_clean and cat_clean.lower() not in NON_DESCRIPTIVE_CATEGORIES:
        cat_words = [w for w in re.split(r"[\s&/,-]+", cat_clean.lower()) if len(w) > 2]
        has_cat_word = False
        t_low = t.lower()
        for w in cat_words:
            stem = w[:-1] if w.endswith("s") and len(w) > 3 else w
            if stem in t_low:
                has_cat_word = True
                break
        if not has_cat_word and len(t) + len(cat_clean) + 3 <= 150:
            t = f"{t} - {cat_clean}"

    return re.sub(r"\s{2,}", " ", t).strip()[:150]


def get_seo_synonyms(title, category):
    haystack = f"{title} {category}".lower()
    seen_terms = set()
    terms_out = []
    matched_keys = 0
    for key, phrase in CATEGORY_SYNONYMS.items():
        if key in haystack:
            matched_keys += 1
            for term in phrase.split(","):
                t_clean = term.strip()
                if t_clean.lower() not in seen_terms:
                    seen_terms.add(t_clean.lower())
                    terms_out.append(t_clean)
            if matched_keys >= 2:
                break
    return ", ".join(terms_out[:6])


def build_seo_description(opt_title, brand, category, code2):
    """Layer 1 automatic SEO description builder with Lebanon stationery/art keywords."""
    b_clean = str(brand).strip()
    cat_clean = str(category).strip()
    synonyms = get_seo_synonyms(opt_title, cat_clean)

    parts = [opt_title + "."]
    if b_clean and b_clean.lower() not in EXCLUDED_BRAND_PREFIX:
        if cat_clean and cat_clean.lower() not in NON_DESCRIPTIVE_CATEGORIES:
            parts.append(f"Authentic {b_clean} {cat_clean}.")
        else:
            parts.append(f"Authentic {b_clean} product.")
    elif cat_clean and cat_clean.lower() not in NON_DESCRIPTIVE_CATEGORIES:
        parts.append(f"Category: {cat_clean}.")

    if synonyms:
        parts.append(f"Ideal for {synonyms}.")
    if code2:
        parts.append(f"Code: {code2}.")
    parts.append("Available in Lebanon at Fairco.")
    return re.sub(r"\s{2,}", " ", " ".join(parts)).strip()


# ================= Permanent Cache Management =================
def load_cache():
    if not os.path.exists(CACHE_FILE):
        return {}
    try:
        with open(CACHE_FILE, "r", encoding="utf-8") as f:
            cache_data = json.load(f)
    except Exception:
        return {}

    cleaned_count = 0
    for pid, code in list(cache_data.items()):
        if isinstance(code, str) and "\\u" in code:
            new_code = decode_unicode_escapes(code)
            if new_code != code:
                cache_data[pid] = new_code
                cleaned_count += 1

    if cleaned_count > 0:
        save_cache(cache_data)
        print(f"[CACHE] Auto-cleaned {cleaned_count} escaped item_codes (\\u0026 -> &) in {CACHE_FILE}.")

    return cache_data


def save_cache(cache_data):
    tmp_file = CACHE_FILE + ".tmp"
    with open(tmp_file, "w", encoding="utf-8") as f:
        json.dump(cache_data, f, ensure_ascii=False, indent=2)
    os.replace(tmp_file, CACHE_FILE)


def load_image_cache():
    if not os.path.exists(IMAGE_CACHE_FILE):
        return {}
    try:
        with open(IMAGE_CACHE_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_image_cache(image_cache):
    tmp_file = IMAGE_CACHE_FILE + ".tmp"
    with open(tmp_file, "w", encoding="utf-8") as f:
        json.dump(image_cache, f, ensure_ascii=False, indent=2)
    os.replace(tmp_file, IMAGE_CACHE_FILE)


def needs_image_verification(entry, raw_src, today_date):
    """Determine if a product image requires live verification (auto-invalidates placeholders & feature swatches)."""
    if not isinstance(entry, dict):
        return True
    if entry.get("raw_src") != raw_src:
        return True

    source = entry.get("source", "")
    resolved = entry.get("resolved_url", "")

    # Auto-invalidate any previously cached placeholder (imagenotAvailable) or /Features/ swatch
    if source != "missing" and is_invalid_image_url(resolved):
        return True

    checked_str = entry.get("checked_at", "")
    try:
        checked_dt = datetime.date.fromisoformat(checked_str)
        age_days = (today_date - checked_dt).days
    except Exception:
        age_days = 9999

    if source in ("popup", "medium", "scraped"):
        return not bool(resolved)
    if source == "thumbnail":
        return age_days >= FALLBACK_RECHECK_DAYS or not bool(resolved)
    if source == "missing":
        return age_days >= MISSING_RECHECK_DAYS
    return True


# ================= Parsing Helpers =================
def parse_float(text):
    if not text:
        return 0.0
    m = re.search(r"(\d+(?:\.\d+)?)", str(text).replace(",", ""))
    return float(m.group(1)) if m else 0.0


def extract_unquoted_attr(raw_html, attr_name, next_attrs):
    next_pattern = "|".join(next_attrs)
    pattern = rf"{attr_name}=([^\r\n>]+?)(?=\s+(?:{next_pattern})=|\s*>)"
    m = re.search(pattern, raw_html, flags=re.IGNORECASE)
    if m:
        return clean_text(m.group(1).strip().strip("'\""))
    return ""


def ensure_product_detail_params(product_url):
    """Guarantee cid and scid exist so ASP.NET does not redirect to productscategories.aspx."""
    url = product_url
    if "cid=" not in url.lower():
        url += "&cid=0"
    if "scid=" not in url.lower():
        url += "&scid=0"
    return url


def parse_item_card(raw_html, all_brands_lower, selected_codes_lower, pid_cache):
    soup = BeautifulSoup(raw_html, "html.parser")

    brand = extract_unquoted_attr(raw_html, "data-brand", ["data-category", "data-name", "data-price"])
    if not brand:
        brand = "FAIRCO"

    link_tag = soup.select_one(".Title3 a[href]") or soup.select_one("a[href*='productsdetails.aspx']")
    if not link_tag:
        return None
    href = clean_text(link_tag.get("href", "")).lstrip("/")
    pid_match = re.search(r"pid=(\d+)", href, flags=re.IGNORECASE)
    if not pid_match:
        return None
    pid = pid_match.group(1)
    code2 = clean_text(link_tag.get_text(strip=True))

    cached_id = pid_cache.get(pid, "")
    if brand.lower() in all_brands_lower:
        match_source = "all_brand"
        matched_code_key = None
    elif code2.lower() in selected_codes_lower:
        match_source = "selected_code"
        matched_code_key = code2.lower()
    elif cached_id and cached_id.lower() in selected_codes_lower:
        match_source = "selected_code"
        matched_code_key = cached_id.lower()
    else:
        return {"skip_reason": "not_in_rules"}

    full_link = f"{BASE_URL}/{href}"
    category = extract_unquoted_attr(raw_html, "data-category", ["data-name", "data-brand", "data-price"])

    title_tag = soup.select_one(".Title3 p")
    raw_title = clean_text(title_tag.get_text(" ", strip=True)) if title_tag else code2
    opt_title = optimize_title_seo(raw_title, brand, category)
    if not opt_title:
        opt_title = code2
    opt_desc = build_seo_description(opt_title, brand, category, code2)

    img_tag = soup.select_one("img.ProductImage")
    img_src = img_tag.get("src", "").strip().replace("\\", "/") if img_tag else ""
    if is_invalid_image_url(img_src):
        return {"skip_reason": "no_image"}
    raw_img_src = img_src.lstrip("/")

    price_tag = soup.select_one("span.Price")
    current_price = parse_float(price_tag.get_text(strip=True) if price_tag else "")
    if current_price <= 0:
        return {"skip_reason": "zero_price"}

    old_price = 0.0
    old_price_tag = soup.select_one("span.OldPrice")
    if old_price_tag:
        parent_div = old_price_tag.find_parent("div")
        parent_style = (parent_div.get("style", "") if parent_div else "").lower().replace(" ", "")
        if "display:none" not in parent_style:
            old_price = parse_float(old_price_tag.get_text(strip=True))

    if old_price > current_price:
        price_str = f"{old_price:.2f} USD"
        sale_price_str = f"{current_price:.2f} USD"
    else:
        price_str = f"{current_price:.2f} USD"
        sale_price_str = ""

    availability = "in_stock"
    oos_img = soup.select_one("img.outOfStockImage[src*='outofstock']")
    if oos_img:
        oos_parent = oos_img.find_parent("div")
        parent_style = (oos_parent.get("style", "") if oos_parent else "").lower().replace(" ", "")
        img_style = oos_img.get("style", "").lower().replace(" ", "")
        if "display:none" not in parent_style and "display:none" not in img_style:
            availability = "out_of_stock"

    return {
        "pid": pid,
        "match_source": match_source,
        "matched_code_key": matched_code_key,
        "title": opt_title,
        "description": opt_desc,
        "link": full_link,
        "raw_img_src": raw_img_src,
        "image_link": "",
        "availability": availability,
        "price": price_str,
        "sale_price": sale_price_str,
        "condition": "new",
        "brand": brand,
        "mpn": code2,
        "product_type": category,
    }


# ================= Step 1: Fetch All Products from API (with Smart Retry) =================
def _fetch_products_single_attempt(attempt_num):
    session = create_session(for_html=False)

    all_items = []
    page = 1
    total_count = None
    api_failed = False

    print(f"[Step 1] Attempt {attempt_num}/{API_MAX_ATTEMPTS}: Fetching products from ProductsApi.ashx (IPv4 mode)...")
    while True:
        params = {
            "scid": "",
            "keyword": "",
            "category": "all",
            "bid": "all",
            "sortBy": "default",
            "page": page,
            "pageSize": PAGE_SIZE,
        }
        try:
            resp = session.get(API_URL, params=params, timeout=(CONNECT_TIMEOUT, READ_TIMEOUT))
            resp.raise_for_status()
            data = resp.json()
        except Exception as e:
            print(f"[ERROR] Attempt {attempt_num} - Batch {page} failed after HTTP retries: {e}")
            api_failed = True
            break

        if total_count is None:
            total_count = data.get("totalCount", 0)
            print(f"[INFO] Total active products on site: {total_count}")

        items = data.get("items", [])
        if not items:
            break

        all_items.extend(items)
        print(f"   [OK] Fetched batch {page} ({len(all_items)} / {total_count})")

        if len(all_items) >= total_count:
            break

        page += 1
        time.sleep(0.5)

    return all_items, total_count, api_failed


def fetch_all_products_from_api():
    last_items = []
    last_total = None

    for attempt in range(1, API_MAX_ATTEMPTS + 1):
        all_items, total_count, api_failed = _fetch_products_single_attempt(attempt)
        last_items = all_items
        last_total = total_count

        min_required = int(total_count * MIN_API_COMPLETION_RATIO) if total_count else 1
        is_complete_enough = bool(all_items) and (
            (not api_failed) or (total_count and len(all_items) >= min_required)
        )

        if is_complete_enough:
            if api_failed:
                print(
                    f"[WARN] Attempt {attempt} stopped early ({len(all_items)} / {total_count}), "
                    f"above {int(MIN_API_COMPLETION_RATIO * 100)}% safety threshold — continuing."
                )
            return all_items

        print(
            f"[WARN] Attempt {attempt}/{API_MAX_ATTEMPTS} incomplete "
            f"({len(all_items)} / {total_count or '?'} products)."
        )

        if attempt < API_MAX_ATTEMPTS:
            delay_sec = API_RETRY_DELAYS[min(attempt - 1, len(API_RETRY_DELAYS) - 1)]
            delay_min = delay_sec / 60
            print(f"[RETRY] Waiting {delay_min:.0f} minute(s) ({delay_sec}s) before attempt {attempt + 1}/{API_MAX_ATTEMPTS}...")
            time.sleep(delay_sec)

    print(
        f"[SAFETY GUARD] All {API_MAX_ATTEMPTS} API fetch attempts failed/incomplete "
        f"(last attempt: {len(last_items)} / {last_total or '?'}). "
        f"Aborting WITHOUT overwriting '{OUTPUT_CSV}' so the existing feed remains intact."
    )
    sys.exit(1)


# ================= Step 2: Fetch item_code from Full Product Detail URL =================
def fetch_item_code_for_product(pid, product_url, session):
    url = ensure_product_detail_params(product_url)

    try:
        resp = session.get(url, timeout=(CONNECT_TIMEOUT, READ_TIMEOUT))
        if resp.status_code == 200:
            m = re.search(r'"item_code"\s*:\s*"((?:[^"\\]|\\.)+)"', resp.text)
            if m:
                raw_code = m.group(1)
                try:
                    decoded_code = json.loads(f'"{raw_code}"').strip()
                except Exception:
                    decoded_code = decode_unicode_escapes(raw_code)
                return pid, decoded_code, resp.url
        return pid, None, resp.url
    except Exception as e:
        return pid, None, f"ERROR: {e}"


def populate_missing_item_codes(products, pid_cache):
    missing_items = [(p["pid"], p["link"]) for p in products if p["pid"] not in pid_cache]
    print(f"\n[Step 2] Selected Products: {len(products)} | Cached PIDs: {len(products) - len(missing_items)} | Missing PIDs to fetch: {len(missing_items)}")

    if not missing_items:
        print("[OK] All item_codes for selected products are already cached.")
        return

    session = create_session(for_html=True)

    fetched_count = 0
    failed_count = 0
    warn_printed = 0

    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        futures = {
            executor.submit(fetch_item_code_for_product, pid, url, session): (pid, url)
            for pid, url in missing_items
        }
        for i, future in enumerate(as_completed(futures), start=1):
            pid, item_code, final_info = future.result()
            with cache_lock:
                if item_code:
                    pid_cache[pid] = item_code
                    fetched_count += 1
                    if fetched_count == 1:
                        print(f"   [SAMPLE] First new item_code extracted: PID {pid} -> {item_code}")
                else:
                    failed_count += 1
                    if warn_printed < 3:
                        print(f"   [WARN] Failed PID {pid} -> {final_info}")
                        warn_printed += 1

                if i % SAVE_EVERY == 0 or i == len(missing_items):
                    save_cache(pid_cache)
                    print(f"   [CACHE] Progress: {i}/{len(missing_items)} | Found: {fetched_count} | Not found: {failed_count}")


# ================= Step 2.5: Image Verification, Scraping & Fallback =================
def check_image_url_live(session, url):
    """
    Verify an image URL with a lightweight HEAD request (falling back to streamed GET).
    Returns: 'ok', 'missing' (404/410/soft-404/empty/placeholder), or 'error' (transient timeout/5xx).
    """
    if is_invalid_image_url(url):
        return "missing"

    try:
        resp = session.head(url, timeout=(CONNECT_TIMEOUT, IMAGE_HEAD_TIMEOUT), allow_redirects=True)
        if resp.status_code in (403, 405, 501):
            resp.close()
            resp = session.get(url, timeout=(CONNECT_TIMEOUT, IMAGE_HEAD_TIMEOUT), stream=True, allow_redirects=True)

        code = resp.status_code
        final_url = getattr(resp, "url", "") or url
        ctype = (resp.headers.get("Content-Type") or "").lower()
        clen = resp.headers.get("Content-Length")
        resp.close()

        if is_invalid_image_url(final_url):
            return "missing"

        if code == 200:
            if "text/html" in ctype:
                return "missing"
            if clen is not None and clen.isdigit() and int(clen) == 0:
                return "missing"
            return "ok"
        if code in (404, 410):
            return "missing"
        return "error"
    except requests.exceptions.RequestException:
        return "error"


def scrape_real_product_images(product_url, session):
    """
    Scrape actual high-resolution product image URLs from productsdetails.aspx
    without guessing filename suffixes. Prioritizes Popup -> Medium -> Large -> og:image,
    and strictly excludes placeholders (imagenotAvailable) and /Features/ color swatches.
    """
    url = ensure_product_detail_params(product_url)
    try:
        resp = session.get(url, timeout=(CONNECT_TIMEOUT, READ_TIMEOUT))
        if resp.status_code != 200 or "productscategories.aspx" in resp.url.lower():
            return []
    except requests.exceptions.RequestException:
        return []

    soup = BeautifulSoup(resp.text, "html.parser")
    raw_candidates = []

    for meta in soup.select('meta[property="og:image"], meta[name="og:image"]'):
        content = (meta.get("content") or "").strip()
        if content:
            raw_candidates.append(content)

    for tag in soup.select("a[href*='imagesdb/Products'], img[src*='imagesdb/Products'], img[data-zoom-image*='imagesdb/Products']"):
        for attr in ("data-zoom-image", "href", "src"):
            val = (tag.get(attr) or "").strip()
            if val and "imagesdb/products" in val.lower():
                raw_candidates.append(val)

    # Also capture direct Popup/Medium/Large paths embedded in inline scripts or attributes
    for m in re.findall(r"imagesdb/Products/(?:Popup|Medium|Large)/[^\"'<>\\)]+\.(?:jpg|jpeg|png|webp)", resp.text, flags=re.IGNORECASE):
        raw_candidates.append(m)

    prioritized = []
    seen = set()
    for cand in raw_candidates:
        c = cand.replace("\\", "/").strip()
        c_low = c.lower()
        if is_invalid_image_url(c) or "/thumbnail/" in c_low:
            continue
        full_url = encode_image_url(urljoin(f"{BASE_URL}/", c.lstrip("/")))
        if full_url not in seen:
            seen.add(full_url)
            if "/popup/" in full_url.lower():
                rank = 0
            elif "/medium/" in full_url.lower():
                rank = 1
            else:
                rank = 2
            prioritized.append((rank, full_url))

    prioritized.sort(key=lambda x: x[0])
    return [u for _, u in prioritized]


def resolve_single_product_image(pid, raw_img_src, product_url, session):
    """
    Resolve a verified live image URL in strict priority order:
      1) Popup/ URL (converted from API Thumbnail path)
      2) Medium/ URL (converted from API Thumbnail path)
      3) Scraped high-res image from productsdetails.aspx (if 1 & 2 return 404)
      4) Original Thumbnail/ URL (padded/upscaled via wsrv.nl to >= 500x500 px)
      5) Mark as 'missing' if all paths return 404 or placeholder (excluded from feed)
    """
    def to_full_url(rel_path):
        if rel_path.lower().startswith(("http://", "https://")):
            return encode_image_url(rel_path)
        return encode_image_url(f"{BASE_URL}/{rel_path.lstrip('/')}")

    popup_rel = re.sub(r"/Thumbnail/", "/Popup/", raw_img_src, flags=re.IGNORECASE)
    medium_rel = re.sub(r"/Thumbnail/", "/Medium/", raw_img_src, flags=re.IGNORECASE)

    popup_url = to_full_url(popup_rel)
    medium_url = to_full_url(medium_rel)
    thumb_url = to_full_url(raw_img_src)

    had_transient_error = False
    checked_urls = set()

    # 1. Check Popup/
    checked_urls.add(popup_url)
    st = check_image_url_live(session, popup_url)
    if st == "ok":
        return pid, raw_img_src, popup_url, "popup"
    if st == "error":
        had_transient_error = True

    # 2. Check Medium/
    if medium_url not in checked_urls:
        checked_urls.add(medium_url)
        st = check_image_url_live(session, medium_url)
        if st == "ok":
            return pid, raw_img_src, medium_url, "medium"
        if st == "error":
            had_transient_error = True

    # 3. Scrape real high-res image from product detail page (handles renamed files like -2.jpg)
    scraped_candidates = scrape_real_product_images(product_url, session)
    for cand_url in scraped_candidates:
        if cand_url in checked_urls:
            continue
        checked_urls.add(cand_url)
        st = check_image_url_live(session, cand_url)
        if st == "ok":
            return pid, raw_img_src, cand_url, "scraped"
        if st == "error":
            had_transient_error = True

    # 4. Fallback to original Thumbnail/ (covers legacy 2019-2021 products)
    if thumb_url not in checked_urls:
        checked_urls.add(thumb_url)
        st = check_image_url_live(session, thumb_url)
        if st == "ok":
            return pid, raw_img_src, thumb_url, "thumbnail"
        if st == "error":
            had_transient_error = True

    # Avoid poisoning cache as 'missing' if a transient network error occurred
    if had_transient_error:
        return pid, raw_img_src, "", "error"

    return pid, raw_img_src, "", "missing"


def verify_and_resolve_images(products, image_cache):
    today_date = datetime.date.today()
    today_str = today_date.isoformat()

    to_verify = [
        (p["pid"], p["raw_img_src"], p["link"])
        for p in products
        if needs_image_verification(image_cache.get(p["pid"]), p["raw_img_src"], today_date)
    ]

    print(
        f"\n[Step 2.5] Image Verification: Total={len(products)} | "
        f"Cached={len(products) - len(to_verify)} | To Verify={len(to_verify)}"
    )

    if not to_verify:
        print("[OK] All product images are already verified in image_cache.json.")
        return

    session = create_session(for_html=True, pool_size=IMAGE_WORKERS + 4)
    counts = {"popup": 0, "medium": 0, "scraped": 0, "thumbnail": 0, "missing": 0, "error": 0}

    with ThreadPoolExecutor(max_workers=IMAGE_WORKERS) as executor:
        futures = {
            executor.submit(resolve_single_product_image, pid, raw_src, link, session): pid
            for pid, raw_src, link in to_verify
        }
        for i, future in enumerate(as_completed(futures), start=1):
            pid, raw_src, resolved_url, source = future.result()
            with image_cache_lock:
                counts[source] = counts.get(source, 0) + 1
                if source != "error":
                    image_cache[pid] = {
                        "raw_src": raw_src,
                        "resolved_url": resolved_url,
                        "source": source,
                        "checked_at": today_str,
                    }
                if i % SAVE_EVERY == 0 or i == len(to_verify):
                    save_image_cache(image_cache)
                    print(
                        f"   [IMG CACHE] Progress: {i}/{len(to_verify)} | "
                        f"Popup: {counts['popup']} | Medium: {counts['medium']} | "
                        f"Scraped: {counts['scraped']} | ThumbFallback: {counts['thumbnail']} | "
                        f"Missing(404): {counts['missing']} | NetErr: {counts['error']}"
                    )


# ================= Main Execution =================
def main():
    start_time = time.time()

    all_brands_map, selected_codes_map, sheet_names = load_marketing_rules(RULES_EXCEL)
    all_brands_lower = set(all_brands_map.keys())
    selected_codes_lower = set(selected_codes_map.keys())
    custom_seo_map = load_custom_seo(CUSTOM_SEO_EXCEL)

    sheet2_label = sheet_names[1] if len(sheet_names) >= 2 else "None"
    print(f"[INIT] Rules loaded from '{RULES_EXCEL}':")
    print(f"       Sheet 1 ('{sheet_names[0]}'): {len(all_brands_lower)} brands marked 'all'")
    print(f"       Sheet 2 ('{sheet2_label}'): {len(selected_codes_lower)} unique selected codes")
    print(f"[INIT] Layer 2 Custom SEO overrides loaded from '{CUSTOM_SEO_EXCEL}': {len(custom_seo_map)} entries")

    pid_cache = load_cache()
    image_cache = load_image_cache()
    raw_items = fetch_all_products_from_api()

    parsed_products = []
    skipped_rules = 0
    skipped_zero_price = 0
    skipped_no_image = 0
    seen_pids = set()

    for raw_html in raw_items:
        item = parse_item_card(raw_html, all_brands_lower, selected_codes_lower, pid_cache)
        if not item:
            continue
        if "skip_reason" in item:
            reason = item["skip_reason"]
            if reason == "not_in_rules":
                skipped_rules += 1
            elif reason == "zero_price":
                skipped_zero_price += 1
            elif reason == "no_image":
                skipped_no_image += 1
            continue
        if item["pid"] in seen_pids:
            continue
        seen_pids.add(item["pid"])
        parsed_products.append(item)

    populate_missing_item_codes(parsed_products, pid_cache)
    verify_and_resolve_images(parsed_products, image_cache)

    print("\n[Step 3] Generating final SEO-optimized CSV file...")
    final_rows = []
    skipped_missing_rows = []
    seen_ids = set()
    matched_brands_lower = set()
    matched_codes_lower = set()
    exported_from_all = 0
    exported_from_codes = 0
    custom_seo_applied = 0
    skipped_no_id = 0
    skipped_dup_id = 0
    skipped_broken_img = 0
    discounted_count = 0
    img_source_stats = {"popup": 0, "medium": 0, "scraped": 0, "thumbnail": 0}

    for p in parsed_products:
        item_code = pid_cache.get(p["pid"])
        if not item_code:
            skipped_no_id += 1
            continue

        item_code = decode_unicode_escapes(item_code)
        id_key = item_code.lower()
        if id_key in seen_ids:
            skipped_dup_id += 1
            continue

        img_entry = image_cache.get(p["pid"])
        resolved_img = img_entry.get("resolved_url", "") if isinstance(img_entry, dict) else ""
        if (
            not img_entry
            or img_entry.get("source") == "missing"
            or is_invalid_image_url(resolved_img)
        ):
            skipped_broken_img += 1
            skipped_missing_rows.append({
                "pid": p["pid"],
                "item_code": item_code,
                "mpn": p["mpn"],
                "brand": p["brand"],
                "title": p["title"],
                "raw_img_src": p["raw_img_src"],
                "link": p["link"],
            })
            continue

        seen_ids.add(id_key)
        img_source = img_entry.get("source", "popup")
        img_source_stats[img_source] = img_source_stats.get(img_source, 0) + 1
        final_image_link = format_final_image_url(resolved_img, img_source)

        if p["match_source"] == "all_brand":
            exported_from_all += 1
            matched_brands_lower.add(p["brand"].lower())
        else:
            exported_from_codes += 1
            if p["matched_code_key"]:
                matched_codes_lower.add(p["matched_code_key"])

        # Apply Layer 2 Custom SEO overrides if present (matches mpn or item_code)
        final_title = p["title"]
        final_desc = p["description"]
        override = custom_seo_map.get(p["mpn"].lower()) or custom_seo_map.get(id_key)
        if override:
            if override["title"]:
                final_title = override["title"]
            if override["description"]:
                final_desc = override["description"]
            custom_seo_applied += 1

        if p["sale_price"]:
            discounted_count += 1

        final_rows.append({
            "id": item_code,
            "title": final_title,
            "description": final_desc,
            "link": p["link"],
            "image_link": final_image_link,
            "availability": p["availability"],
            "price": p["price"],
            "sale_price": p["sale_price"],
            "condition": p["condition"],
            "brand": p["brand"],
            "mpn": p["mpn"],
            "product_type": p["product_type"],
        })

    # Safety Guard: Never overwrite OUTPUT_CSV with an abnormally small or empty dataset
    if len(final_rows) < MIN_EXPORT_ITEMS:
        print(
            f"[SAFETY GUARD] Exported items ({len(final_rows)}) is below minimum threshold ({MIN_EXPORT_ITEMS}). "
            f"Aborting WITHOUT overwriting '{OUTPUT_CSV}' so the existing feed remains intact."
        )
        sys.exit(1)

    tmp_output = OUTPUT_CSV + ".tmp"
    with open(tmp_output, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_COLUMNS)
        writer.writeheader()
        writer.writerows(final_rows)
    os.replace(tmp_output, OUTPUT_CSV)

    tmp_skipped = SKIPPED_IMAGES_CSV + ".tmp"
    with open(tmp_skipped, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=SKIPPED_IMAGES_COLUMNS)
        writer.writeheader()
        writer.writerows(skipped_missing_rows)
    os.replace(tmp_skipped, SKIPPED_IMAGES_CSV)

    missing_brands = [orig for low, orig in all_brands_map.items() if low not in matched_brands_lower]
    missing_codes = [orig for low, orig in selected_codes_map.items() if low not in matched_codes_lower]

    elapsed = time.time() - start_time
    print("\n================ FINAL REPORT ================")
    print(f"Rules File                   : {RULES_EXCEL}")
    print(f"Custom SEO File              : {CUSTOM_SEO_EXCEL} (Applied: {custom_seo_applied})")
    print(f"Matched 'all' Brands         : {len(matched_brands_lower)} / {len(all_brands_lower)}")
    print(f"Matched Sheet2 Codes         : {len(matched_codes_lower)} / {len(selected_codes_lower)}")
    print(f"Exported from 'all' Brands   : {exported_from_all}")
    print(f"Exported from Sheet2 Codes   : {exported_from_codes}")
    print(f"Total Exported Items         : {len(final_rows)}")
    print(f"Discounted Items             : {discounted_count}")
    print(f"Image CDN (wsrv.nl) Enabled  : {USE_IMAGE_CDN}")
    print(f"  - Popup Images             : {img_source_stats.get('popup', 0)}")
    print(f"  - Medium Fallback Images   : {img_source_stats.get('medium', 0)}")
    print(f"  - Scraped Page Images      : {img_source_stats.get('scraped', 0)}")
    print(f"  - Thumbnail Fallback (800p): {img_source_stats.get('thumbnail', 0)}")
    print(f"Skipped (Not in Rules)       : {skipped_rules}")
    print(f"Skipped (Zero Price)         : {skipped_zero_price}")
    print(f"Skipped (No Image Tag)       : {skipped_no_image}")
    print(f"Skipped (Broken 404 Image)   : {skipped_broken_img} -> {SKIPPED_IMAGES_CSV}")
    print(f"Skipped (No item_code)       : {skipped_no_id}")
    print(f"Skipped (Duplicate ID)       : {skipped_dup_id}")
    print(f"Output File                  : {OUTPUT_CSV}")
    print(f"Elapsed Time                 : {elapsed / 60:.1f} min")
    if missing_brands:
        print(f"[WARN] 'all' brands with 0 active items: {', '.join(missing_brands)}")
    if missing_codes:
        sample_missing = ", ".join(missing_codes[:15])
        suffix = f" ... (+{len(missing_codes) - 15} more)" if len(missing_codes) > 15 else ""
        print(f"[WARN] Sheet2 codes not found active on site ({len(missing_codes)}): {sample_missing}{suffix}")
    print("==============================================")


if __name__ == "__main__":
    main()
