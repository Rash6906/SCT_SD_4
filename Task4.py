"""
E-Commerce Product Scraper v12 — SkillCraft Technology Task 04
Full-width layout, Analytics charts, Data Manager, Settings, Help, About
pip install customtkinter requests beautifulsoup4 lxml matplotlib pillow openpyxl
"""

import customtkinter as ctk
import threading, csv, os, re, time, subprocess, platform
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from datetime import datetime
from collections import Counter
import matplotlib.pyplot as plt
import requests
from bs4 import BeautifulSoup
import matplotlib
matplotlib.use("TkAgg")
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import matplotlib.patches as mpatches

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    EXCEL_OK = True
except ImportError:
    EXCEL_OK = False

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")

# ══════════════════════════════════════════════════════════
#  THEME PALETTES  (Light · Dark · Ocean · Forest · Sunset · Violet)
# ══════════════════════════════════════════════════════════
THEMES = {
    "Light": {
        "bg":"#EEF2F7","sidebar":"#FFFFFF","card":"#FFFFFF",
        "card_alt":"#F5F8FC","header":"#FFFFFF",
        "accent":"#1A73E8","accent2":"#4CAF50","accent3":"#FF6B35","accent4":"#9C27B0",
        "border":"#E0E8F0","border2":"#C5D5E8",
        "text":"#1A2332","text2":"#4A5568","text3":"#8A9BB0",
        "log_bg":"#F8FBFF","log_found":"#2E7D32","log_page":"#1565C0","log_done":"#2E7D32",
        "tbl_hdr":"#EBF3FF","star":"#FFA726","star_empty":"#D0D8E4",
        "nav_act":"#1A73E8","nav_bg":"#EBF3FF",
        "stat1":"#1A73E8","stat2":"#FFA726","stat3":"#4CAF50","stat4":"#9C27B0",
        "pie1":"#4CAF50","pie2":"#1A73E8","pie3":"#FFA726","pie4":"#FF6B35","pie5":"#F44336",
        "white":"#FFFFFF",
    },
    "Dark": {
        "bg":"#1A1D27","sidebar":"#111318","card":"#21253A",
        "card_alt":"#2A2E45","header":"#111318",
        "accent":"#4E9EFF","accent2":"#5CCA76","accent3":"#FF8C5A","accent4":"#C77DFF",
        "border":"#2E3455","border2":"#3E4465",
        "text":"#E8EAF2","text2":"#9BA3BE","text3":"#6A7490",
        "log_bg":"#191C2C","log_found":"#5CCA76","log_page":"#4E9EFF","log_done":"#5CCA76",
        "tbl_hdr":"#2A2E45","star":"#FFC947","star_empty":"#3E4465",
        "nav_act":"#4E9EFF","nav_bg":"#252A42",
        "stat1":"#4E9EFF","stat2":"#FFC947","stat3":"#5CCA76","stat4":"#C77DFF",
        "pie1":"#5CCA76","pie2":"#4E9EFF","pie3":"#FFC947","pie4":"#FF8C5A","pie5":"#FF5A5A",
        "white":"#E8EAF2",
    },
    "Ocean": {
        "bg":"#0D1B2A","sidebar":"#071526","card":"#112338",
        "card_alt":"#162C45","header":"#071526",
        "accent":"#00B4D8","accent2":"#48CAE4","accent3":"#FF9E64","accent4":"#ADE8F4",
        "border":"#1E3A5F","border2":"#2A4F7A",
        "text":"#CAF0F8","text2":"#90E0EF","text3":"#5A9FBF",
        "log_bg":"#071526","log_found":"#48CAE4","log_page":"#00B4D8","log_done":"#48CAE4",
        "tbl_hdr":"#162C45","star":"#FFB703","star_empty":"#2A4F7A",
        "nav_act":"#00B4D8","nav_bg":"#162C45",
        "stat1":"#00B4D8","stat2":"#FFB703","stat3":"#48CAE4","stat4":"#ADE8F4",
        "pie1":"#48CAE4","pie2":"#00B4D8","pie3":"#FFB703","pie4":"#FF9E64","pie5":"#FF6B6B",
        "white":"#CAF0F8",
    },
    "Forest": {
        "bg":"#0F1B11","sidebar":"#0A140C","card":"#162218",
        "card_alt":"#1E2E20","header":"#0A140C",
        "accent":"#52B788","accent2":"#74C69D","accent3":"#FFB347","accent4":"#B7E4C7",
        "border":"#2D4A32","border2":"#3A5E40",
        "text":"#D8F3DC","text2":"#B7E4C7","text3":"#74A87E",
        "log_bg":"#0A140C","log_found":"#74C69D","log_page":"#52B788","log_done":"#74C69D",
        "tbl_hdr":"#1E2E20","star":"#FFB347","star_empty":"#3A5E40",
        "nav_act":"#52B788","nav_bg":"#1E2E20",
        "stat1":"#52B788","stat2":"#FFB347","stat3":"#74C69D","stat4":"#B7E4C7",
        "pie1":"#74C69D","pie2":"#52B788","pie3":"#FFB347","pie4":"#FF8C42","pie5":"#FF5A5A",
        "white":"#D8F3DC",
    },
    "Sunset": {
        "bg":"#1A0A0A","sidebar":"#120606","card":"#221010",
        "card_alt":"#2E1515","header":"#120606",
        "accent":"#FF6B6B","accent2":"#FFB347","accent3":"#FFC8A2","accent4":"#FF9B71",
        "border":"#4A1E1E","border2":"#622828",
        "text":"#FFE8E8","text2":"#FFBDBD","text3":"#CC8888",
        "log_bg":"#120606","log_found":"#FFB347","log_page":"#FF6B6B","log_done":"#FFB347",
        "tbl_hdr":"#2E1515","star":"#FFB347","star_empty":"#622828",
        "nav_act":"#FF6B6B","nav_bg":"#2E1515",
        "stat1":"#FF6B6B","stat2":"#FFB347","stat3":"#FFC8A2","stat4":"#FF9B71",
        "pie1":"#FFB347","pie2":"#FF6B6B","pie3":"#FFC8A2","pie4":"#FF9B71","pie5":"#FF5050",
        "white":"#FFE8E8",
    },
    "Violet": {
        "bg":"#120D1E","sidebar":"#0D0918","card":"#1A1230",
        "card_alt":"#221840","header":"#0D0918",
        "accent":"#9D4EDD","accent2":"#C77DFF","accent3":"#FF9E64","accent4":"#E0AAFF",
        "border":"#2D1B55","border2":"#3D2870",
        "text":"#EDE9FF","text2":"#C4B5FD","text3":"#7C6FA0",
        "log_bg":"#0D0918","log_found":"#C77DFF","log_page":"#9D4EDD","log_done":"#C77DFF",
        "tbl_hdr":"#221840","star":"#FFD700","star_empty":"#3D2870",
        "nav_act":"#9D4EDD","nav_bg":"#221840",
        "stat1":"#9D4EDD","stat2":"#FFD700","stat3":"#C77DFF","stat4":"#E0AAFF",
        "pie1":"#C77DFF","pie2":"#9D4EDD","pie3":"#FFD700","pie4":"#FF9E64","pie5":"#FF6B6B",
        "white":"#EDE9FF",
    },
    # User-built custom theme — populated at runtime by the colour picker
    "Custom": {
        "bg":"#EEF2F7","sidebar":"#FFFFFF","card":"#FFFFFF",
        "card_alt":"#F5F8FC","header":"#FFFFFF",
        "accent":"#1A73E8","accent2":"#4CAF50","accent3":"#FF6B35","accent4":"#9C27B0",
        "border":"#E0E8F0","border2":"#C5D5E8",
        "text":"#1A2332","text2":"#4A5568","text3":"#8A9BB0",
        "log_bg":"#F8FBFF","log_found":"#2E7D32","log_page":"#1565C0","log_done":"#2E7D32",
        "tbl_hdr":"#EBF3FF","star":"#FFA726","star_empty":"#D0D8E4",
        "nav_act":"#1A73E8","nav_bg":"#EBF3FF",
        "stat1":"#1A73E8","stat2":"#FFA726","stat3":"#4CAF50","stat4":"#9C27B0",
        "pie1":"#4CAF50","pie2":"#1A73E8","pie3":"#FFA726","pie4":"#FF6B35","pie5":"#F44336",
        "white":"#FFFFFF",
    },
}

# Active palette — mutated in-place on theme change
P = dict(THEMES["Light"])

STAR_COLORS = {1: P["pie5"], 2: P["pie4"], 3: P["pie3"], 4: P["pie2"], 5: P["pie1"]}
RMAP = {"One":1, "Two":2, "Three":3, "Four":4, "Five":5}
RATING_OPTIONS = [
    "1 Star & Above", "2 Stars & Above", "3 Stars & Above",
    "4 Stars & Above", "5 Stars Only"
]

PRESET_SOURCES = {
    "📚  Books to Scrape (all)":
        "https://books.toscrape.com/catalogue/page-1.html",
    "🌐  ScrapeThisSite — Countries":
        "https://www.scrapethissite.com/pages/simple/",
    "🎬  ScrapeThisSite — Films":
        "https://www.scrapethissite.com/pages/ajax-javascript/#2015",
    "🛒  Books — Mystery":
        "https://books.toscrape.com/catalogue/category/books/mystery_3/page-1.html",
    "💻  Books — Sci-Fi":
        "https://books.toscrape.com/catalogue/category/books/science-fiction_16/page-1.html",
    "🎭  Books — Fiction":
        "https://books.toscrape.com/catalogue/category/books/fiction_10/page-1.html",
}

BASE_URL  = "https://books.toscrape.com/catalogue/"
START_URL = "https://books.toscrape.com/catalogue/page-1.html"


def star_str_unicode(n, filled="★", empty="☆"):
    return filled * n + empty * (5 - n)


# ══════════════════════════════════════════════════════════
#  UNIVERSAL SCRAPER ENGINE
# ══════════════════════════════════════════════════════════
from urllib.parse import urljoin, urlparse

def _extract_price(text):
    """Pull the first numeric price from any string."""
    clean = re.sub(r"[^\d.,]", " ", text)
    m = re.search(r"\d{1,6}(?:[.,]\d{1,3})*(?:\.\d{1,2})?", clean)
    if not m:
        return 0.0
    try:
        return float(m.group().replace(",", ""))
    except ValueError:
        return 0.0

def _extract_rating(text):
    """Return 1-5 star rating inferred from a text snippet."""
    # "4.5 out of 5" / "4/5"
    m = re.search(r"(\d(?:\.\d)?)\s*(?:out\s+of|/)\s*5", text, re.I)
    if m:
        return max(1, min(5, round(float(m.group(1)))))
    # count star glyphs
    stars = len(re.findall(r"[★⭐\*]", text))
    if 1 <= stars <= 5:
        return stars
    # bare digit 1-5
    m = re.search(r"\b([1-5])\b", text)
    if m:
        return int(m.group(1))
    return 3

def _emit(callback, products, name, price, rating, category):
    """Append product to list and fire callbacks."""
    products.append({
        "Name":        name,
        "Price_GBP":   f"{price:.2f}",
        "Rating":      str(rating),
        "Stars_Count": str(rating),
        "Category":    category,
        "Scraped":     datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    })
    callback("product", {"name": name, "price": price,
                          "rating": rating, "category": category})
    callback("log_found",
             f"✅ {name[:32]} | {price:.2f} | {'★'*rating}{'☆'*(5-rating)}")

def _generic_scrape(soup, base_url, min_rating, max_price,
                    callback, products):
    """
    Generic strategy: tries 20+ common product container selectors.
    Returns number of items found.
    """
    PRODUCT_SELS = [
        # Generic e-commerce
        "[class*='product-item']",  "[class*='product_item']",
        "[class*='product-card']",  "[class*='product-tile']",
        "[class*='item-card']",     "[class*='item-container']",
        "[class*='listing-item']",  "[class*='search-result']",
        "[class*='goods-item']",    "[class*='sku-item']",
        # Amazon
        "[data-component-type='s-search-result']", "div[data-asin]",
        # eBay
        ".s-item", "li[class*='s-item']",
        # WooCommerce / Shopify
        "li.product", ".products .product",
        ".grid__item", ".product-grid-item",
        # General listing / blog
        "article", ".post-item", ".entry",
        # Table rows
        "table tbody tr",
    ]

    containers = []
    for sel in PRODUCT_SELS:
        try:
            els = soup.select(sel)
            if len(els) >= 3:
                containers = els
                callback("log_info", f"   Selector: {sel} → {len(els)} items")
                break
        except Exception:
            continue

    found = 0

    if containers:
        for item in containers[:150]:
            # ── title ─────────────────────────────────────
            name = ""
            for ts in ["h1","h2","h3","h4",
                       "[class*='title']","[class*='name']",
                       "[class*='heading']","a"]:
                el = item.select_one(ts)
                if el:
                    txt = el.get_text(strip=True)
                    if len(txt) > 4:
                        name = txt[:90]
                        break
            if not name:
                name = item.get_text(strip=True)[:60]
            if len(name) < 3:
                continue

            # ── price ──────────────────────────────────────
            price = 0.0
            for ps in ["[class*='price']","[class*='cost']",
                       "[class*='amount']","span[itemprop='price']",
                       "[data-price]","ins","del"]:
                el = item.select_one(ps)
                if el:
                    p = _extract_price(el.get_text(strip=True))
                    if p > 0:
                        price = p
                        break
            if price == 0:
                m = re.search(r"[\$£€¥₹]\s*(\d[\d,]*(?:\.\d{1,2})?)",
                               item.get_text())
                if m:
                    price = _extract_price(m.group())

            if max_price and price > max_price:
                continue

            # ── rating ─────────────────────────────────────
            rating = 3
            for rs in ["[class*='rating']","[class*='star']",
                       "[class*='review']","[class*='score']",
                       "[aria-label*='star']","[aria-label*='rating']"]:
                el = item.select_one(rs)
                if el:
                    txt = el.get_text(strip=True) + " " + el.get("aria-label","")
                    r = _extract_rating(txt)
                    if 1 <= r <= 5:
                        rating = r
                        break

            if rating < min_rating:
                continue

            # ── category ───────────────────────────────────
            category = "General"
            for cs in ["[class*='category']","[class*='brand']",
                       "[class*='department']","[class*='badge']"]:
                el = item.select_one(cs)
                if el:
                    category = el.get_text(strip=True)[:30]
                    break

            _emit(callback, products, name, price, rating, category)
            found += 1

    else:
        # Last resort: every anchor with length > 10 + nearby price
        callback("log_info", "   Strategy: fallback link+price extraction")
        price_re = re.compile(r"[\$£€¥₹]\s*\d[\d,]*(?:\.\d{1,2})?")
        seen = set()
        for a in soup.select("a[href]"):
            txt = a.get_text(strip=True)
            if len(txt) < 6 or txt in seen:
                continue
            seen.add(txt)
            parent_txt = a.parent.get_text() if a.parent else ""
            pm = price_re.search(parent_txt)
            price = _extract_price(pm.group()) if pm else 0.0
            if max_price and price > max_price:
                continue
            rating = min_rating
            _emit(callback, products, txt[:80], price, rating, "Web")
            found += 1
            if found >= 60:
                break

    return found


def scrape_universal(start_url, max_pages, min_rating, max_price,
                     callback, done_cb, stop_flag):
    """
    Multi-strategy universal scraper.
    Handles: books.toscrape.com · scrapethissite.com · any generic site.
    """
    products = []
    url      = start_url
    page     = 0

    callback("log_info", "🚀 Universal Scraper starting...")
    callback("log_page", f"   Source : {start_url}")
    callback("log_page", f"   Pages  : {max_pages}")
    callback("log_page", f"   Rating : {RATING_OPTIONS[min_rating-1]}")
    if max_price:
        callback("log_page", f"   MaxPrc : {max_price:.2f}")

    domain = urlparse(start_url).netloc.lower()
    if "books.toscrape.com" in domain:
        mode = "books"
    elif "scrapethissite.com" in start_url and "simple" in start_url:
        mode = "countries"
    elif "scrapethissite.com" in start_url and (
            "films" in start_url or "ajax" in start_url):
        mode = "films"
    else:
        mode = "generic"

    callback("log_info", f"   Mode   : {mode.upper()} strategy")
    callback("log_info", "-" * 48)

    session = requests.Session()
    session.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                      "AppleWebKit/537.36 Chrome/120.0 Safari/537.36",
        "Accept-Language": "en-US,en;q=0.9",
    })

    while url and page < max_pages:
        if stop_flag():
            break
        callback("log_page", f"[Page {page+1}/{max_pages}]  {url[:70]}")
        try:
            resp = session.get(url, timeout=12)
            resp.raise_for_status()
        except Exception as e:
            callback("log_warn", f"  ⚠ {e}")
            break

        soup     = BeautifulSoup(resp.text, "lxml")
        next_url = None
        n_before = len(products)

        # ── books.toscrape.com ────────────────────────────
        if mode == "books":
            cat_el   = soup.select_one("ul.breadcrumb li:nth-of-type(3) a")
            category = cat_el.get_text(strip=True) if cat_el else "Books"
            for art in soup.select("article.product_pod"):
                n_el   = art.select_one("h3 > a")
                name   = n_el["title"] if n_el else "N/A"
                pt     = art.select_one("p.price_color")
                price  = _extract_price(pt.text if pt else "0")
                rt     = art.select_one("p.star-rating")
                rating = RMAP.get(rt["class"][1] if rt else "Zero", 0)
                if rating < min_rating or (max_price and price > max_price):
                    continue
                _emit(callback, products, name, price, rating, category)
            nxt = soup.select_one("li.next > a")
            if nxt:
                href = nxt["href"]
                next_url = (href if href.startswith("http")
                            else urljoin(url, href))

        # ── scrapethissite.com/pages/simple (countries) ───
        elif mode == "countries":
            for row in soup.select("div.country"):
                nm_el = (row.select_one(".country-name")
                         or row.select_one("h3"))
                if not nm_el:
                    continue
                name  = nm_el.get_text(strip=True)
                cap   = row.select_one(".country-capital")
                pop   = row.select_one(".country-population")
                area  = row.select_one(".country-area")
                cap_s = cap.get_text(strip=True) if cap else "—"
                pop_v = _extract_price(pop.get_text() if pop else "0")
                # Use population (millions) as the numeric value
                price  = round(pop_v / 1_000_000, 2)
                rating = max(1, min(5, round(price / 100) or 3))
                _emit(callback, products,
                      f"{name} (cap: {cap_s})", price, rating, "Countries")

        # ── scrapethissite.com films ───────────────────────
        elif mode == "films":
            for row in soup.select("tr.film"):
                tit = row.select_one(".film-title")
                rtg = row.select_one(".film-imdb-rating")
                rev = row.select_one(".film-worldwide-gross")
                if not tit:
                    continue
                name   = tit.get_text(strip=True)
                rating = max(1, min(5, round(
                    float(rtg.get_text(strip=True) or 0))))  if rtg else 3
                price  = round(
                    _extract_price(rev.get_text() if rev else "0")
                    / 1_000_000, 2)
                if rating < min_rating:
                    continue
                _emit(callback, products, name, price, rating, "Films")

        # ── generic ───────────────────────────────────────
        else:
            _generic_scrape(soup, url, min_rating, max_price,
                            callback, products)
            # Common next-page patterns
            for sel in ["a[rel='next']", ".next a", "a.next",
                        "li.next a", "[aria-label='Next'] a",
                        "a[aria-label='Next page']",
                        ".pagination .next a"]:
                nxt = soup.select_one(sel)
                if nxt and nxt.get("href"):
                    next_url = urljoin(url, nxt["href"])
                    break
            if not next_url:
                for a in soup.select("a[href]"):
                    href = a.get("href", "")
                    if re.search(r"[?&/]page[=/]?" + str(page + 2) + r"\b",
                                 href, re.I):
                        next_url = urljoin(url, href)
                        break

        gained = len(products) - n_before
        callback("log_info", f"   +{gained} items  (total {len(products)})")
        if gained == 0 and page > 0:
            callback("log_warn", "  ⚠ No new items — stopping early.")
            break

        url = next_url
        page += 1
        time.sleep(0.25)

    callback("log_done", "✔  Scraping complete!")
    callback("log_done", f"   Total items : {len(products)}")
    done_cb(products)


# ══════════════════════════════════════════════════════════
#  MAIN APP
# ══════════════════════════════════════════════════════════
class ScraperApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("E-Commerce Product Scraper  |  Smart Scraping. Better Insights.")
        self.geometry("1400x860")
        self.minsize(1200, 720)
        self.configure(fg_color=P["bg"])

        self._stop       = False
        self._products   = []
        self._prices     = []
        self._ratings    = []
        self._t_start    = None
        self._pie_cv     = None
        self._nav_btns   = {}
        self._active_nav = "Scraper"
        self._pages      = {}
        self._rebuilding = False

        self._s_timeout   = tk.IntVar(value=10)
        self._s_delay     = tk.DoubleVar(value=0.25)
        self._s_retry     = tk.IntVar(value=3)
        self._s_theme     = ctk.StringVar(value="Light")
        self._s_exp_dir   = tk.StringVar(value=os.path.expanduser("~"))
        self._s_theme.trace_add("write", self._apply_theme)

        self._build()

    def _build(self):
        self._build_statusbar()
        self._build_sidebar()
        self._build_outer()
        self._build_scraper_page()
        self._build_analytics_page()
        self._build_data_manager_page()
        self._build_settings_page()
        self._build_help_page()
        self._build_about_page()
        self._show_page("Scraper")

    # ══════════════════════════════════════════════════════
    #  SIDEBAR
    # ══════════════════════════════════════════════════════
    def _build_sidebar(self):
        sb = ctk.CTkFrame(self, fg_color=P["sidebar"], corner_radius=0,
                          width=190, border_width=1, border_color=P["border"])
        sb.pack(side="left", fill="y")
        sb.pack_propagate(False)

        logo_f = ctk.CTkFrame(sb, fg_color=P["sidebar"], corner_radius=0)
        logo_f.pack(fill="x", padx=16, pady=(20, 8))
        badge = ctk.CTkFrame(logo_f, fg_color=P["accent"],
                             corner_radius=50, width=58, height=58)
        badge.pack()
        badge.pack_propagate(False)
        ctk.CTkLabel(badge, text="🛒", font=ctk.CTkFont("Helvetica", 28),
                     text_color="white").place(relx=0.5, rely=0.5, anchor="center")

        ctk.CTkLabel(sb, text="E-Commerce",
                     font=ctk.CTkFont("Helvetica", 12, weight="bold"),
                     text_color=P["text"]).pack(pady=(8, 0))
        ctk.CTkLabel(sb, text="Scraper",
                     font=ctk.CTkFont("Helvetica", 10),
                     text_color=P["text3"]).pack(pady=(0, 14))

        ctk.CTkFrame(sb, fg_color=P["border"], height=1).pack(fill="x", padx=14, pady=(0, 12))

        nav_items = [
            ("Scraper",      "🏠"),
            ("Analytics",    "📊"),
            ("Data Manager", "🗄"),
            ("Settings",     "⚙"),
            ("Help",         "❓"),
            ("About",        "ℹ"),
        ]
        nf = ctk.CTkFrame(sb, fg_color="transparent")
        nf.pack(fill="x", padx=8)
        for label, icon in nav_items:
            btn = ctk.CTkButton(
                nf, text=f"  {icon}  {label}", anchor="w",
                height=42, corner_radius=10,
                font=ctk.CTkFont("Helvetica", 12,
                                 weight="bold" if label == "Scraper" else "normal"),
                fg_color=P["nav_bg"] if label == "Scraper" else "transparent",
                text_color=P["nav_act"] if label == "Scraper" else P["text2"],
                hover_color=P["nav_bg"],
                command=lambda l=label: self._on_nav(l),
            )
            btn.pack(fill="x", pady=2)
            self._nav_btns[label] = btn

        ctk.CTkFrame(sb, fg_color=P["border"], height=1).pack(fill="x", padx=14, pady=(18, 10))

        cart_f = ctk.CTkFrame(sb, fg_color=P["card_alt"], corner_radius=16)
        cart_f.pack(fill="x", padx=12, pady=(0, 8))
        ctk.CTkLabel(cart_f, text="🛒",
                     font=ctk.CTkFont("Helvetica", 44)).pack(pady=(14, 4))
        ctk.CTkLabel(cart_f,
                     text='"Collect data,\nGain insights.\nGrow better."',
                     font=ctk.CTkFont("Helvetica", 9, slant="italic"),
                     text_color=P["text3"], justify="center").pack(pady=(0, 14))

    def _on_nav(self, label):
        self._active_nav = label
        for lbl, btn in self._nav_btns.items():
            if lbl == label:
                btn.configure(fg_color=P["nav_bg"], text_color=P["nav_act"],
                              font=ctk.CTkFont("Helvetica", 12, weight="bold"))
            else:
                btn.configure(fg_color="transparent", text_color=P["text2"],
                              font=ctk.CTkFont("Helvetica", 12))
        self._show_page(label)

    def _show_page(self, label):
        for frame in self._pages.values():
            frame.place_forget()
        if label in self._pages:
            self._pages[label].place(x=0, y=0, relwidth=1.0, relheight=1.0)
        if label == "Analytics":
            self.after(50, self._refresh_analytics)
        if label == "Data Manager":
            self._refresh_data_manager()

    # ══════════════════════════════════════════════════════
    #  OUTER CONTAINER (header + page area)
    # ══════════════════════════════════════════════════════
    def _build_outer(self):
        self._outer = ctk.CTkFrame(self, fg_color=P["bg"], corner_radius=0)
        self._outer.pack(side="left", fill="both", expand=True)

        hdr = ctk.CTkFrame(self._outer, fg_color=P["header"], corner_radius=0, height=64)
        hdr.pack(fill="x", side="top")
        hdr.pack_propagate(False)
        hdr.columnconfigure(1, weight=1)

        gear = ctk.CTkFrame(hdr, fg_color=P["accent"], corner_radius=10, width=38, height=38)
        gear.grid(row=0, column=0, padx=(18, 10), pady=13)
        gear.grid_propagate(False)
        ctk.CTkLabel(gear, text="⚙", font=ctk.CTkFont("Helvetica", 18),
                     text_color="white").place(relx=0.5, rely=0.5, anchor="center")
        ctk.CTkLabel(hdr, text="E-Commerce Product Scraper ",
                     font=ctk.CTkFont("Helvetica", 16, weight="bold"),
                     text_color=P["text"]).grid(row=0, column=1, sticky="w")
        ctk.CTkLabel(hdr, text="Smart Scraping. Better Insights.",
                     font=ctk.CTkFont("Helvetica", 11),
                     text_color=P["text3"]).grid(row=0, column=2, sticky="e", padx=(0, 20))

        self._page_cont = ctk.CTkFrame(self._outer, fg_color=P["bg"], corner_radius=0)
        self._page_cont.pack(fill="both", expand=True)

    # ══════════════════════════════════════════════════════
    #  PAGE: SCRAPER
    # ══════════════════════════════════════════════════════
    def _build_scraper_page(self):
        page = ctk.CTkFrame(self._page_cont, fg_color=P["bg"], corner_radius=0)
        page.columnconfigure(0, weight=1)
        page.rowconfigure(0, weight=0)
        page.rowconfigure(1, weight=0)
        page.rowconfigure(2, weight=1)
        page.rowconfigure(3, weight=0)
        self._pages["Scraper"] = page

        self._build_source_bar(page)
        self._build_control_panel(page)
        self._build_log_and_table(page)
        self._build_bottom_stats(page)

    def _build_source_bar(self, parent):
        bar = ctk.CTkFrame(parent, fg_color=P["card"], corner_radius=0,
                           border_width=0, border_color=P["border"])
        bar.grid(row=0, column=0, sticky="ew", padx=0, pady=(0, 2))
        bar.columnconfigure(2, weight=1)

        ctk.CTkLabel(bar, text="🌐  Data Source",
                     font=ctk.CTkFont("Helvetica", 12, weight="bold"),
                     text_color=P["text"]).grid(row=0, column=0, padx=(18, 10), pady=12)

        self._src_preset = ctk.StringVar(value=list(PRESET_SOURCES.keys())[0])
        preset_menu = ctk.CTkOptionMenu(
            bar, variable=self._src_preset,
            values=list(PRESET_SOURCES.keys()),
            width=260, height=34,
            fg_color=P["card_alt"], button_color=P["accent"],
            button_hover_color="#1558B0",
            text_color=P["text"],
            font=ctk.CTkFont("Helvetica", 11),
            dropdown_fg_color=P["card"],
            dropdown_text_color=P["text"],
            dropdown_hover_color=P["nav_bg"],
            command=self._on_preset_select,
        )
        preset_menu.grid(row=0, column=1, padx=(0, 8), pady=12)

        url_frame = ctk.CTkFrame(bar, fg_color=P["card_alt"], corner_radius=8,
                                 border_width=1, border_color=P["border2"])
        url_frame.grid(row=0, column=2, padx=(0, 8), pady=12, sticky="ew")
        ctk.CTkLabel(url_frame, text="🔗",
                     font=ctk.CTkFont("Helvetica", 13),
                     text_color=P["text3"]).pack(side="left", padx=(10, 4))
        self._src_url_var = tk.StringVar(value=START_URL)
        ctk.CTkEntry(url_frame, textvariable=self._src_url_var,
                     height=32, fg_color="transparent", border_width=0,
                     text_color=P["text"],
                     font=ctk.CTkFont("Helvetica", 10),
                     placeholder_text="https://..."
                     ).pack(side="left", fill="x", expand=True, padx=(0, 8))

        ctk.CTkButton(bar, text="🔍 Test URL", width=90, height=34,
                      fg_color=P["card_alt"], hover_color=P["border"],
                      text_color=P["text2"], corner_radius=8,
                      border_width=1, border_color=P["border2"],
                      font=ctk.CTkFont("Helvetica", 10),
                      command=self._test_url
                      ).grid(row=0, column=3, padx=(0, 18), pady=12)

    def _on_preset_select(self, choice):
        url = PRESET_SOURCES.get(choice, START_URL)
        self._src_url_var.set(url)

    def _test_url(self):
        url = self._src_url_var.get().strip()
        if not url:
            messagebox.showwarning("No URL", "Please enter a URL to test.")
            return
        try:
            r = requests.get(url, timeout=8, headers={"User-Agent": "Mozilla/5.0"})
            r.raise_for_status()
            messagebox.showinfo("✅ URL OK",
                                f"URL is reachable!\nStatus: {r.status_code}\n"
                                f"Content length: {len(r.text):,} chars")
        except Exception as e:
            messagebox.showerror("❌ URL Error", f"Could not reach URL:\n{e}")

    def _build_control_panel(self, parent):
        ctrl = ctk.CTkFrame(parent, fg_color=P["card"], corner_radius=0,
                            border_width=0, border_color=P["border"])
        ctrl.grid(row=1, column=0, sticky="ew", padx=0, pady=(0, 2))
        ctrl.columnconfigure((0, 1, 2, 3), weight=1)

        pg_f = ctk.CTkFrame(ctrl, fg_color="transparent")
        pg_f.grid(row=0, column=0, padx=18, pady=14, sticky="w")
        ctk.CTkLabel(pg_f, text="📄  Max Pages",
                     font=ctk.CTkFont("Helvetica", 11),
                     text_color=P["text2"]).pack(anchor="w")
        spin_row = ctk.CTkFrame(pg_f, fg_color="transparent")
        spin_row.pack(anchor="w", pady=(4, 0))
        self.pages_var = tk.IntVar(value=10)
        ctk.CTkEntry(spin_row, textvariable=self.pages_var,
                     width=80, height=36, fg_color=P["card_alt"],
                     border_color=P["border2"], text_color=P["text"],
                     font=ctk.CTkFont("Helvetica", 14, weight="bold"),
                     justify="center").pack(side="left")
        sb2 = ctk.CTkFrame(spin_row, fg_color="transparent")
        sb2.pack(side="left", padx=(2, 0))
        ctk.CTkButton(sb2, text="▲", width=28, height=17,
                      fg_color=P["card_alt"], hover_color=P["border"],
                      text_color=P["text2"], corner_radius=4,
                      border_width=1, border_color=P["border2"],
                      command=lambda: self.pages_var.set(
                          min(50, self.pages_var.get()+1))).pack()
        ctk.CTkButton(sb2, text="▼", width=28, height=17,
                      fg_color=P["card_alt"], hover_color=P["border"],
                      text_color=P["text2"], corner_radius=4,
                      border_width=1, border_color=P["border2"],
                      command=lambda: self.pages_var.set(
                          max(1, self.pages_var.get()-1))).pack(pady=(2, 0))

        rt_f = ctk.CTkFrame(ctrl, fg_color="transparent")
        rt_f.grid(row=0, column=1, padx=18, pady=14, sticky="w")
        ctk.CTkLabel(rt_f, text="⭐  Min Rating",
                     font=ctk.CTkFont("Helvetica", 11),
                     text_color=P["text2"]).pack(anchor="w")
        self.rating_var = ctk.StringVar(value=RATING_OPTIONS[2])
        ctk.CTkOptionMenu(rt_f, variable=self.rating_var,
                          values=RATING_OPTIONS, width=180, height=36,
                          fg_color=P["card_alt"], button_color=P["accent"],
                          button_hover_color="#1558B0", text_color=P["text"],
                          font=ctk.CTkFont("Helvetica", 11),
                          dropdown_fg_color=P["card"],
                          dropdown_text_color=P["text"],
                          dropdown_hover_color=P["nav_bg"],
                          ).pack(anchor="w", pady=(4, 0))

        pr_f = ctk.CTkFrame(ctrl, fg_color="transparent")
        pr_f.grid(row=0, column=2, padx=18, pady=14, sticky="w")
        ctk.CTkLabel(pr_f, text="💰  Max Price (GBP)",
                     font=ctk.CTkFont("Helvetica", 11),
                     text_color=P["text2"]).pack(anchor="w")
        price_row = ctk.CTkFrame(pr_f, fg_color=P["card_alt"],
                                 corner_radius=8, border_width=1,
                                 border_color=P["border2"])
        price_row.pack(anchor="w", pady=(4, 0))
        ctk.CTkLabel(price_row, text="£",
                     font=ctk.CTkFont("Helvetica", 14, weight="bold"),
                     text_color=P["accent"]).pack(side="left", padx=(10, 4))
        self.max_price = ctk.CTkEntry(
            price_row, placeholder_text="50.00",
            width=90, height=34, fg_color="transparent",
            border_width=0, text_color=P["text"],
            font=ctk.CTkFont("Helvetica", 14, weight="bold"))
        self.max_price.insert(0, "50.00")
        self.max_price.pack(side="left", padx=(0, 10))

        btn_f = ctk.CTkFrame(ctrl, fg_color="transparent")
        btn_f.grid(row=0, column=3, padx=(10, 18), pady=14, sticky="e")

        self.btn_start = ctk.CTkButton(
            btn_f, text="▶  Start Scraping", width=160, height=44,
            font=ctk.CTkFont("Helvetica", 13, weight="bold"),
            fg_color=P["accent"], hover_color="#1558B0",
            text_color="white", corner_radius=10, command=self._start)
        self.btn_start.pack(side="left", padx=(0, 8))

        self.btn_stop = ctk.CTkButton(
            btn_f, text="■  Stop", width=90, height=44,
            font=ctk.CTkFont("Helvetica", 12, weight="bold"),
            fg_color=P["card_alt"], hover_color=P["border"],
            text_color=P["accent3"], corner_radius=10,
            border_width=2, border_color=P["accent3"],
            command=self._do_stop, state="disabled")
        self.btn_stop.pack(side="left", padx=(0, 8))

        self.btn_clear = ctk.CTkButton(
            btn_f, text="🗑  Clear", width=90, height=44,
            font=ctk.CTkFont("Helvetica", 12, weight="bold"),
            fg_color=P["card_alt"], hover_color=P["border"],
            text_color=P["text2"], corner_radius=10,
            border_width=2, border_color=P["border2"],
            command=self._clear_all)
        self.btn_clear.pack(side="left")

    def _build_log_and_table(self, parent):
        mid = ctk.CTkFrame(parent, fg_color=P["bg"], corner_radius=0)
        mid.grid(row=2, column=0, sticky="nsew", padx=0, pady=2)
        mid.columnconfigure(0, weight=4)
        mid.columnconfigure(1, weight=6)
        mid.rowconfigure(0, weight=1)

        # Log
        log_card = ctk.CTkFrame(mid, fg_color=P["card"], corner_radius=0,
                                border_width=0)
        log_card.grid(row=0, column=0, sticky="nsew", padx=(8, 2), pady=0)
        log_card.columnconfigure(0, weight=1)
        log_card.rowconfigure(1, weight=1)

        lh = ctk.CTkFrame(log_card, fg_color="transparent")
        lh.grid(row=0, column=0, sticky="ew", padx=14, pady=(10, 6))
        lh.columnconfigure(1, weight=1)
        li = ctk.CTkFrame(lh, fg_color=P["accent"], corner_radius=8, width=30, height=30)
        li.grid(row=0, column=0)
        li.grid_propagate(False)
        ctk.CTkLabel(li, text="📋", font=ctk.CTkFont("Helvetica", 14),
                     text_color="white").place(relx=0.5, rely=0.5, anchor="center")
        ctk.CTkLabel(lh, text="  Live Scraping Log",
                     font=ctk.CTkFont("Helvetica", 13, weight="bold"),
                     text_color=P["accent"]).grid(row=0, column=1, sticky="w")
        ctk.CTkButton(lh, text="🗑 Clear", width=80, height=28,
                      font=ctk.CTkFont("Helvetica", 10),
                      fg_color=P["card_alt"], hover_color=P["border"],
                      text_color=P["text2"], corner_radius=8,
                      border_width=1, border_color=P["border2"],
                      command=self._clear_log).grid(row=0, column=2, sticky="e")

        log_inner = ctk.CTkFrame(log_card, fg_color=P["log_bg"], corner_radius=0,
                                 border_width=0)
        log_inner.grid(row=1, column=0, sticky="nsew", padx=0, pady=0)
        log_inner.columnconfigure(0, weight=1)
        log_inner.rowconfigure(0, weight=1)

        self.log = tk.Text(log_inner, bg=P["log_bg"], fg=P["text"],
                           font=("Consolas", 10), bd=0, highlightthickness=0,
                           padx=10, pady=8, wrap="word", state="disabled")
        lvsb = tk.Scrollbar(log_inner, command=self.log.yview, bg=P["border"])
        self.log.configure(yscrollcommand=lvsb.set)
        lvsb.pack(side="right", fill="y")
        self.log.pack(fill="both", expand=True)
        self.log.tag_config("info",  foreground=P["text"])
        self.log.tag_config("page",  foreground=P["log_page"],
                            font=("Consolas", 10, "bold"))
        self.log.tag_config("found", foreground=P["log_found"])
        self.log.tag_config("done",  foreground=P["log_done"],
                            font=("Consolas", 10, "bold"))
        self.log.tag_config("warn",  foreground="#E65100")
        self.log.tag_config("ts",    foreground=P["text3"])

        # Table
        tbl_card = ctk.CTkFrame(mid, fg_color=P["card"], corner_radius=0,
                                border_width=0)
        tbl_card.grid(row=0, column=1, sticky="nsew", padx=(2, 8), pady=0)
        tbl_card.columnconfigure(0, weight=1)
        tbl_card.rowconfigure(1, weight=1)

        th = ctk.CTkFrame(tbl_card, fg_color="transparent")
        th.grid(row=0, column=0, sticky="ew", padx=14, pady=(10, 6))
        th.columnconfigure(1, weight=1)
        ti = ctk.CTkFrame(th, fg_color=P["accent"], corner_radius=8, width=30, height=30)
        ti.grid(row=0, column=0)
        ti.grid_propagate(False)
        ctk.CTkLabel(ti, text="🛍", font=ctk.CTkFont("Helvetica", 14),
                     text_color="white").place(relx=0.5, rely=0.5, anchor="center")
        self.tbl_title = ctk.CTkLabel(th, text="  Scraped Products (0)",
                                      font=ctk.CTkFont("Helvetica", 13, weight="bold"),
                                      text_color=P["accent"])
        self.tbl_title.grid(row=0, column=1, sticky="w")
        br = ctk.CTkFrame(th, fg_color="transparent")
        br.grid(row=0, column=2, sticky="e")
        self.btn_export = ctk.CTkButton(br, text="⬇ CSV", width=80, height=28,
                                        font=ctk.CTkFont("Helvetica", 10, weight="bold"),
                                        fg_color=P["accent"], hover_color="#1558B0",
                                        text_color="white", corner_radius=8,
                                        command=self._export_csv, state="disabled")
        self.btn_export.pack(side="left", padx=(0, 4))
        ctk.CTkButton(br, text="📂 Folder", width=80, height=28,
                      font=ctk.CTkFont("Helvetica", 10),
                      fg_color=P["card_alt"], hover_color=P["border"],
                      text_color=P["text2"], corner_radius=8,
                      border_width=1, border_color=P["border2"],
                      command=self._open_folder).pack(side="left")

        style = ttk.Style()
        style.theme_use("default")
        style.configure("Light.Treeview", background=P["card"], foreground=P["text"],
                        rowheight=32, fieldbackground=P["card"],
                        borderwidth=0, font=("Helvetica", 10))
        style.configure("Light.Treeview.Heading", background=P["tbl_hdr"],
                        foreground=P["text2"], font=("Helvetica", 10, "bold"),
                        relief="flat", borderwidth=0)
        style.map("Light.Treeview",
                  background=[("selected", P["nav_bg"])],
                  foreground=[("selected", P["accent"])])
        style.layout("Light.Treeview",
                     [("Light.Treeview.treearea", {"sticky": "nswe"})])

        tbl_inner = ctk.CTkFrame(tbl_card, fg_color="transparent")
        tbl_inner.grid(row=1, column=0, sticky="nsew", padx=0, pady=0)
        tbl_inner.columnconfigure(0, weight=1)
        tbl_inner.rowconfigure(0, weight=1)

        cols = ("#", "Name", "Price (GBP)", "Rating", "Stars")
        self.tree = ttk.Treeview(tbl_inner, columns=cols,
                                 show="headings", style="Light.Treeview")
        for c, w, anc in zip(cols, [40, 280, 100, 70, 120],
                              ["center", "w", "center", "center", "center"]):
            self.tree.heading(c, text=c)
            self.tree.column(c, width=w, minwidth=w//2, anchor=anc)
        self.tree.tag_configure("odd",  background=P["card"])
        self.tree.tag_configure("even", background=P["card_alt"])
        for r, c in STAR_COLORS.items():
            self.tree.tag_configure(f"star{r}", foreground=c)
        vsb = ttk.Scrollbar(tbl_inner, orient="vertical",   command=self.tree.yview)
        hsb = ttk.Scrollbar(tbl_inner, orient="horizontal",  command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        self.tree.grid(row=0, column=0, sticky="nsew")

    def _build_bottom_stats(self, parent):
        bot = ctk.CTkFrame(parent, fg_color=P["bg"], corner_radius=0)
        bot.grid(row=3, column=0, sticky="nsew", padx=0, pady=(2, 0))
        bot.columnconfigure(0, weight=1)
        bot.columnconfigure(1, weight=1)
        bot.columnconfigure(2, weight=1)
        bot.rowconfigure(0, weight=1)

        # Quick Stats
        qs = ctk.CTkFrame(bot, fg_color=P["card"], corner_radius=0, border_width=0)
        qs.grid(row=0, column=0, sticky="nsew", padx=(8, 2), pady=(0, 6))
        qs.columnconfigure((0, 1), weight=1)
        qs.rowconfigure(1, weight=1)
        qs.rowconfigure(2, weight=1)
        ctk.CTkLabel(qs, text="📊  Quick Stats",
                     font=ctk.CTkFont("Helvetica", 12, weight="bold"),
                     text_color=P["text"]).grid(
            row=0, column=0, columnspan=2, sticky="w", padx=14, pady=(10, 6))
        self.sv_prod  = self._stat_card(qs, 1, 0, "🛍", "Products Found",  P["stat1"])
        self.sv_rate  = self._stat_card(qs, 1, 1, "⭐", "Avg Rating",      P["stat2"])
        self.sv_price = self._stat_card(qs, 2, 0, "£",  "Avg Price",       P["stat3"])
        self.sv_recs  = self._stat_card(qs, 2, 1, "🗄", "Total Records",   P["stat4"])

        # Top Rated
        tr = ctk.CTkFrame(bot, fg_color=P["card"], corner_radius=0, border_width=0)
        tr.grid(row=0, column=1, sticky="nsew", padx=2, pady=(0, 6))
        tr.columnconfigure(0, weight=1)
        tr_hdr = ctk.CTkFrame(tr, fg_color="transparent")
        tr_hdr.grid(row=0, column=0, sticky="ew", padx=14, pady=(10, 6))
        ti2 = ctk.CTkFrame(tr_hdr, fg_color=P["stat2"], corner_radius=8, width=26, height=26)
        ti2.pack(side="left")
        ti2.pack_propagate(False)
        ctk.CTkLabel(ti2, text="🏆", font=ctk.CTkFont("Helvetica", 12),
                     text_color="white").place(relx=0.5, rely=0.5, anchor="center")
        ctk.CTkLabel(tr_hdr, text="  Top Rated Products",
                     font=ctk.CTkFont("Helvetica", 12, weight="bold"),
                     text_color=P["text"]).pack(side="left")
        tr.rowconfigure(0, weight=0)
        tr.rowconfigure(1, weight=1)
        self.top_frame = ctk.CTkFrame(tr, fg_color="transparent")
        self.top_frame.grid(row=1, column=0, sticky="nsew", padx=14, pady=(0, 10))
        self._top_rows = []
        for i in range(5):
            row = ctk.CTkFrame(self.top_frame, fg_color="transparent")
            row.pack(fill="x", pady=2)
            ctk.CTkLabel(row, text=f"{i+1}.", width=22,
                         font=ctk.CTkFont("Helvetica", 11, weight="bold"),
                         text_color=P["text3"]).pack(side="left")
            nm = ctk.CTkLabel(row, text="—", anchor="w",
                              font=ctk.CTkFont("Helvetica", 10),
                              text_color=P["text2"])
            nm.pack(side="left", fill="x", expand=True, padx=(4, 8))
            pr = ctk.CTkLabel(row, text="", width=55,
                              font=ctk.CTkFont("Helvetica", 10),
                              text_color=P["accent"])
            pr.pack(side="left")
            st = ctk.CTkLabel(row, text="", width=80,
                              font=ctk.CTkFont("Helvetica", 10),
                              text_color=P["star"])
            st.pack(side="left")
            self._top_rows.append((nm, pr, st))

        # Rating Distribution (pie)
        rd = ctk.CTkFrame(bot, fg_color=P["card"], corner_radius=0, border_width=0)
        rd.grid(row=0, column=2, sticky="nsew", padx=(2, 8), pady=(0, 6))
        rd.columnconfigure(0, weight=1)
        rd.rowconfigure(1, weight=1)
        rd_hdr = ctk.CTkFrame(rd, fg_color="transparent")
        rd_hdr.grid(row=0, column=0, sticky="ew", padx=14, pady=(10, 0))
        ri2 = ctk.CTkFrame(rd_hdr, fg_color=P["stat4"], corner_radius=8, width=26, height=26)
        ri2.pack(side="left")
        ri2.pack_propagate(False)
        ctk.CTkLabel(ri2, text="📈", font=ctk.CTkFont("Helvetica", 12),
                     text_color="white").place(relx=0.5, rely=0.5, anchor="center")
        ctk.CTkLabel(rd_hdr, text="  Rating Distribution",
                     font=ctk.CTkFont("Helvetica", 12, weight="bold"),
                     text_color=P["text"]).pack(side="left")
        self.pie_frame = ctk.CTkFrame(rd, fg_color="transparent")
        self.pie_frame.grid(row=1, column=0, sticky="nsew", padx=4, pady=(0, 4))
        self.after(400, self._draw_empty_pie)

    def _stat_card(self, parent, row, col, icon, label, color):
        f = ctk.CTkFrame(parent, fg_color=P["card_alt"], corner_radius=12)
        f.grid(row=row, column=col, padx=8, pady=4, sticky="nsew")
        top = ctk.CTkFrame(f, fg_color="transparent")
        top.pack(fill="x", padx=10, pady=(8, 0))
        b = ctk.CTkFrame(top, fg_color=color, corner_radius=10, width=34, height=34)
        b.pack(side="left")
        b.pack_propagate(False)
        ctk.CTkLabel(b, text=icon, font=ctk.CTkFont("Helvetica", 15),
                     text_color="white").place(relx=0.5, rely=0.5, anchor="center")
        lv = ctk.CTkLabel(top, text="0",
                          font=ctk.CTkFont("Helvetica", 20, weight="bold"),
                          text_color=color)
        lv.pack(side="right", padx=4)
        ctk.CTkLabel(f, text=label, font=ctk.CTkFont("Helvetica", 9),
                     text_color=P["text3"]).pack(anchor="w", padx=10, pady=(2, 6))
        return lv

    # ══════════════════════════════════════════════════════
    #  PAGE: ANALYTICS
    # ══════════════════════════════════════════════════════
    def _build_analytics_page(self):
        page = ctk.CTkFrame(self._page_cont, fg_color=P["bg"], corner_radius=0)
        page.columnconfigure(0, weight=1)
        page.rowconfigure(0, weight=0)   # banner
        page.rowconfigure(1, weight=0)   # summary cards
        page.rowconfigure(2, weight=1)   # charts 2x2 grid
        self._pages["Analytics"] = page

        # ── Header banner ──────────────────────────────────
        banner = ctk.CTkFrame(page, fg_color=P["accent"], corner_radius=0, height=56)
        banner.grid(row=0, column=0, sticky="ew")
        banner.grid_propagate(False)
        ctk.CTkLabel(banner, text="📊  Analytics Dashboard",
                     font=ctk.CTkFont("Helvetica", 16, weight="bold"),
                     text_color="white").pack(side="left", padx=20, pady=16)
        self._ana_info_lbl = ctk.CTkLabel(
            banner, text="Navigate here after scraping to view charts.",
            font=ctk.CTkFont("Helvetica", 11), text_color="#C2D8FF")
        self._ana_info_lbl.pack(side="left", padx=6)
        ctk.CTkButton(banner, text="🔄 Refresh", width=100, height=32,
                      font=ctk.CTkFont("Helvetica", 11, weight="bold"),
                      fg_color="white", hover_color="#EEF2F7",
                      text_color=P["accent"], corner_radius=8,
                      command=self._refresh_analytics
                      ).pack(side="right", padx=20)

        # ── 6 Summary stat cards ───────────────────────────
        card_row = ctk.CTkFrame(page, fg_color=P["card"], corner_radius=0)
        card_row.grid(row=1, column=0, sticky="ew", padx=0, pady=(2, 2))
        for col in range(6):
            card_row.columnconfigure(col, weight=1)

        self._ana_cards = {}
        cards_data = [
            ("total",   "🛍", "Total Products", P["stat1"]),
            ("avg_r",   "⭐", "Avg Rating",     P["stat2"]),
            ("avg_p",   "£",  "Avg Price",      P["stat3"]),
            ("min_p",   "🏷", "Min Price",      P["accent4"]),
            ("max_p",   "📈", "Max Price",      P["stat4"]),
            ("five_st", "🏆", "5★ Products",   P["accent2"]),
        ]
        for i, (key, icon, label, color) in enumerate(cards_data):
            card = ctk.CTkFrame(card_row, fg_color=P["card_alt"], corner_radius=14,
                                border_width=1, border_color=P["border"])
            card.grid(row=0, column=i, padx=6, pady=10, sticky="nsew")
            top = ctk.CTkFrame(card, fg_color="transparent")
            top.pack(fill="x", padx=10, pady=(12, 4))
            badge = ctk.CTkFrame(top, fg_color=color, corner_radius=10, width=38, height=38)
            badge.pack(side="left")
            badge.pack_propagate(False)
            ctk.CTkLabel(badge, text=icon, font=ctk.CTkFont("Helvetica", 17),
                         text_color="white").place(relx=0.5, rely=0.5, anchor="center")
            val = ctk.CTkLabel(top, text="—",
                               font=ctk.CTkFont("Helvetica", 22, weight="bold"),
                               text_color=color)
            val.pack(side="right")
            ctk.CTkLabel(card, text=label, font=ctk.CTkFont("Helvetica", 9),
                         text_color=P["text3"]).pack(anchor="w", padx=10, pady=(0, 12))
            self._ana_cards[key] = val

        # ── 2×2 Charts grid ────────────────────────────────
        charts_grid = ctk.CTkFrame(page, fg_color=P["bg"], corner_radius=0)
        charts_grid.grid(row=2, column=0, sticky="nsew", padx=0, pady=0)
        charts_grid.columnconfigure(0, weight=1)
        charts_grid.columnconfigure(1, weight=1)
        charts_grid.rowconfigure(0, weight=1)
        charts_grid.rowconfigure(1, weight=1)

        def _chart_cell(parent, row, col, px_l, px_r, py_t, py_b, icon, icon_color, title):
            """Helper — returns (outer_frame, canvas_frame)."""
            outer = ctk.CTkFrame(parent, fg_color=P["card"], corner_radius=0, border_width=0)
            outer.grid(row=row, column=col, sticky="nsew",
                       padx=(px_l, px_r), pady=(py_t, py_b))
            outer.columnconfigure(0, weight=1)
            outer.rowconfigure(1, weight=1)
            hdr = ctk.CTkFrame(outer, fg_color="transparent")
            hdr.grid(row=0, column=0, sticky="ew", padx=14, pady=(10, 2))
            ic_f = ctk.CTkFrame(hdr, fg_color=icon_color, corner_radius=8, width=26, height=26)
            ic_f.pack(side="left")
            ic_f.pack_propagate(False)
            ctk.CTkLabel(ic_f, text=icon, font=ctk.CTkFont("Helvetica", 13),
                         text_color="white").place(relx=0.5, rely=0.5, anchor="center")
            ctk.CTkLabel(hdr, text=f"  {title}",
                         font=ctk.CTkFont("Helvetica", 12, weight="bold"),
                         text_color=P["text"]).pack(side="left")
            canvas_f = ctk.CTkFrame(outer, fg_color="transparent")
            canvas_f.grid(row=1, column=0, sticky="nsew", padx=4, pady=(0, 6))
            canvas_f.columnconfigure(0, weight=1)
            canvas_f.rowconfigure(0, weight=1)
            return canvas_f

        self._ana_price_frame  = _chart_cell(charts_grid, 0, 0, 8, 2, 2, 2,
                                              "💰", P["stat3"],  "Price Distribution Histogram")
        self._ana_rating_frame = _chart_cell(charts_grid, 0, 1, 2, 8, 2, 2,
                                              "⭐", P["stat2"],  "Rating Breakdown by Stars")
        self._ana_scatter_frame= _chart_cell(charts_grid, 1, 0, 8, 2, 2, 4,
                                              "🔵", P["accent"], "Price vs Rating Scatter Plot")
        self._ana_donut_frame  = _chart_cell(charts_grid, 1, 1, 2, 8, 2, 4,
                                              "🍩", P["stat4"],  "Rating Share Donut Chart")
        # Row 2: full-width category chart
        charts_grid.rowconfigure(2, weight=3)
        self._ana_cat_frame    = _chart_cell(charts_grid, 2, 0, 8, 2, 2, 3,
                                              "📂", P["stat1"],  "Category Breakdown")
        charts_grid.columnconfigure(0, weight=1)
        charts_grid.columnconfigure(1, weight=1)
        # Span the category frame across both columns
        self._ana_cat_frame.master.master.grid(
            row=2, column=0, columnspan=2, sticky="nsew", padx=8, pady=(0, 8))

        self._draw_placeholder_charts()

    # ── internal helper ────────────────────────────────────
    def _blank_chart(self, frame, title="Run a scrape to populate this chart"):
        """Render a styled empty placeholder into *frame*."""
        for w in frame.winfo_children():
            w.destroy()
        fig = Figure(dpi=88)
        fig.patch.set_facecolor(P["card"])
        ax = fig.add_subplot(111)
        ax.set_facecolor(P["card_alt"])
        ax.set_title(title, fontsize=9, color=P["text3"], style="italic")
        ax.tick_params(colors=P["text2"], labelsize=8)
        for sp in ax.spines.values():
            sp.set_color(P["border"])
        fig.tight_layout(pad=1.1)
        cv = FigureCanvasTkAgg(fig, master=frame)
        cv.draw()
        cv.get_tk_widget().grid(row=0, column=0, sticky="nsew")

    def _embed_chart(self, fig, frame):
        """Clear *frame* then embed *fig* into it."""
        for w in frame.winfo_children():
            w.destroy()
        cv = FigureCanvasTkAgg(fig, master=frame)
        cv.draw()
        cv.get_tk_widget().grid(row=0, column=0, sticky="nsew")

    def _draw_placeholder_charts(self):
        """Draw placeholder charts with empty axes (shown before first scrape)."""
        for frame in (self._ana_price_frame, self._ana_rating_frame,
                      self._ana_scatter_frame, self._ana_donut_frame,
                      self._ana_cat_frame):
            self._blank_chart(frame)

    def _refresh_analytics(self):
        if not self._products:
            self._ana_info_lbl.configure(
                text="Navigate here after scraping to view charts.")
            self._draw_placeholder_charts()
            for lbl in self._ana_cards.values():
                lbl.configure(text="—")
            return

        n      = len(self._products)
        prices = [float(p["Price_GBP"]) for p in self._products]
        rats   = [int(p["Rating"])       for p in self._products]
        rc     = Counter(rats)

        # ── Stat cards ──────────────────────────────────────
        avg_p = sum(prices) / n
        self._ana_info_lbl.configure(
            text=f"✅  Showing analysis for {n} scraped products.")
        self._ana_cards["total"].configure(text=str(n))
        self._ana_cards["avg_r"].configure(text=f"{sum(rats)/n:.2f}")
        self._ana_cards["avg_p"].configure(text=f"£{avg_p:.2f}")
        self._ana_cards["min_p"].configure(text=f"£{min(prices):.2f}")
        self._ana_cards["max_p"].configure(text=f"£{max(prices):.2f}")
        self._ana_cards["five_st"].configure(text=str(rc.get(5, 0)))
        self.update_idletasks()

        import statistics, random

        def _style_ax(ax):
            ax.yaxis.grid(True, color=P["border"], linewidth=0.5, linestyle="--", alpha=0.8)
            ax.set_axisbelow(True)
            ax.tick_params(colors=P["text2"], labelsize=8)
            for sp in ax.spines.values():
                sp.set_color(P["border"])

        # ── 1. Price Distribution Histogram ────────────────
        mean_p   = statistics.mean(prices)
        median_p = statistics.median(prices)
        f1 = Figure(dpi=82)
        f1.patch.set_facecolor(P["card"])
        a1 = f1.add_subplot(111)
        a1.set_facecolor(P["card_alt"])
        bins = max(6, min(22, n // 3))
        a1.hist(prices, bins=bins, color=P["accent"],
                edgecolor=P["card"], linewidth=0.8, alpha=0.85)
        a1.axvline(mean_p,   color=P["accent3"], linewidth=1.5,
                   linestyle="--", label=f"Mean  £{mean_p:.2f}")
        a1.axvline(median_p, color=P["accent2"], linewidth=1.5,
                   linestyle=":",  label=f"Median £{median_p:.2f}")
        a1.legend(fontsize=8, frameon=True, facecolor=P["card"],
                  edgecolor=P["border"], labelcolor=P["text2"],
                  loc="upper right")
        a1.set_xlabel("Price (GBP)", fontsize=8, color=P["text2"])
        a1.set_ylabel("Products", fontsize=8, color=P["text2"])
        _style_ax(a1)
        f1.subplots_adjust(left=0.13, right=0.97, top=0.93, bottom=0.14)
        self._embed_chart(f1, self._ana_price_frame)

        # ── 2. Rating Breakdown Bar Chart ──────────────────
        xs       = [1, 2, 3, 4, 5]
        ys       = [rc.get(x, 0) for x in xs]
        bar_cols = [STAR_COLORS[x] for x in xs]
        f2 = Figure(dpi=82)
        f2.patch.set_facecolor(P["card"])
        a2 = f2.add_subplot(111)
        a2.set_facecolor(P["card_alt"])
        bars2 = a2.bar(xs, ys, color=bar_cols, edgecolor=P["card"],
                       linewidth=0.8, width=0.52)
        # Extend y-axis top so count+% labels never clip
        top_val = max(ys) if max(ys) else 1
        a2.set_ylim(0, top_val * 1.38)
        for bar, val in zip(bars2, ys):
            if val:
                pct = val / n * 100
                a2.text(bar.get_x() + bar.get_width() / 2,
                        bar.get_height() + top_val * 0.03,
                        f"{val}  ({pct:.0f}%)",
                        ha="center", va="bottom",
                        fontsize=7.5, color=P["text2"], fontweight="bold")
        a2.set_xticks(xs)
        a2.set_xticklabels([f"{x}★" for x in xs], fontsize=9, color=P["text2"])
        a2.set_ylabel("Products", fontsize=8, color=P["text2"])
        _style_ax(a2)
        f2.subplots_adjust(left=0.13, right=0.97, top=0.93, bottom=0.14)
        self._embed_chart(f2, self._ana_rating_frame)

        # ── 3. Price vs Rating Scatter Plot ────────────────
        f3 = Figure(dpi=82)
        f3.patch.set_facecolor(P["card"])
        a3 = f3.add_subplot(111)
        a3.set_facecolor(P["card_alt"])
        random.seed(42)
        jitter = [r + random.uniform(-0.14, 0.14) for r in rats]
        scatter_colors = [STAR_COLORS[r] for r in rats]
        a3.scatter(jitter, prices, c=scatter_colors, alpha=0.65,
                   s=26, edgecolors=P["card"], linewidths=0.4, zorder=3)
        # Diamond = mean per star, annotate to the left to avoid right-edge clipping
        for star in range(1, 6):
            sp2 = [prices[i] for i, r in enumerate(rats) if r == star]
            if sp2:
                mp = statistics.mean(sp2)
                a3.plot(star, mp, marker="D", color=STAR_COLORS[star],
                        markersize=7, markeredgecolor=P["text"],
                        markeredgewidth=0.8, zorder=4)
                offset = (-30, 4) if star == 5 else (6, 4)
                a3.annotate(f"£{mp:.0f}", (star, mp),
                            textcoords="offset points", xytext=offset,
                            fontsize=7, color=P["text2"],
                            arrowprops=None)
        a3.set_xticks([1, 2, 3, 4, 5])
        a3.set_xticklabels([f"{x}★" for x in [1, 2, 3, 4, 5]],
                           fontsize=9, color=P["text2"])
        a3.set_xlim(0.5, 5.5)
        a3.set_xlabel("Star Rating", fontsize=8, color=P["text2"])
        a3.set_ylabel("Price (GBP)", fontsize=8, color=P["text2"])
        # Compact legend bottom-left — away from data clusters top-right
        legend_sc = [mpatches.Patch(color=STAR_COLORS[s], label=f"{s}★")
                     for s in [5, 4, 3, 2, 1] if rc.get(s, 0)]
        if legend_sc:
            a3.legend(handles=legend_sc, fontsize=7.5, frameon=True,
                      facecolor=P["card"], edgecolor=P["border"],
                      labelcolor=P["text2"], loc="lower left",
                      ncol=len(legend_sc))
        _style_ax(a3)
        f3.subplots_adjust(left=0.13, right=0.97, top=0.93, bottom=0.14)
        self._embed_chart(f3, self._ana_scatter_frame)

        # ── 4. Rating Share Donut Chart ────────────────────
        f4 = Figure(dpi=82)
        f4.patch.set_facecolor(P["card"])
        # Split axes: donut left, legend right
        a4 = f4.add_subplot(111)
        a4.set_facecolor(P["card"])
        d_labels, sizes, colors4 = [], [], []
        for s, col in [(5, P["pie1"]), (4, P["pie2"]), (3, P["pie3"]),
                       (2, P["pie4"]), (1, P["pie5"])]:
            v = rc.get(s, 0)
            if v:
                d_labels.append(f"{s}★  {v} ({v/n*100:.0f}%)")
                sizes.append(v)
                colors4.append(col)
        a4.pie(sizes, colors=colors4, startangle=90,
               wedgeprops={"width": 0.50, "linewidth": 2,
                           "edgecolor": P["card"]})
        a4.text(0, 0, f"{n}\nprods", ha="center", va="center",
                fontsize=9, color=P["text"], fontweight="bold",
                linespacing=1.4)
        leg4 = a4.legend(
            handles=[mpatches.Patch(color=c, label=l)
                     for l, c in zip(d_labels, colors4)],
            loc="lower center",
            bbox_to_anchor=(0.5, -0.08),
            fontsize=7.5, frameon=False,
            labelcolor=P["text2"],
            ncol=1)
        f4.subplots_adjust(left=0.05, right=0.95, top=0.95, bottom=0.28)
        self._embed_chart(f4, self._ana_donut_frame)

        # ── Chart 5: Category Breakdown ────────────────────
        from collections import Counter as _Counter
        cats = [p.get("Category", "General") for p in self._products]
        cat_counts = _Counter(cats)
        cat_labels = [k for k, _ in cat_counts.most_common(15)]
        cat_vals   = [cat_counts[k] for k in cat_labels]

        pie_cols5 = [P["pie1"],P["pie2"],P["pie3"],P["pie4"],P["pie5"],
                     P["stat1"],P["stat2"],P["stat3"],P["stat4"],
                     P["accent"],P["accent2"],P["accent3"],
                     "#E57373","#81C784","#64B5F6"]

        f5, a5 = plt.subplots(figsize=(10, 3.2),
                              facecolor=P["card"])
        a5.set_facecolor(P["card_alt"])

        bar_colors = [pie_cols5[i % len(pie_cols5)]
                      for i in range(len(cat_labels))]
        bars = a5.barh(cat_labels[::-1], cat_vals[::-1],
                       color=bar_colors[::-1],
                       edgecolor=P["card"], linewidth=0.8)

        for bar, val in zip(bars, cat_vals[::-1]):
            a5.text(bar.get_width() + max(cat_vals) * 0.01,
                    bar.get_y() + bar.get_height() / 2,
                    str(val),
                    va="center", ha="left",
                    fontsize=8.5, color=P["text2"])

        a5.set_xlabel("Items", fontsize=9, color=P["text2"])
        a5.tick_params(colors=P["text"], labelsize=8.5)
        for sp in a5.spines.values():
            sp.set_color(P["border"])
        a5.set_title("Category Breakdown",
                     fontsize=11, color=P["text"], pad=8)
        f5.subplots_adjust(left=0.20, right=0.93, top=0.88, bottom=0.14)
        self._embed_chart(f5, self._ana_cat_frame)


    # ══════════════════════════════════════════════════════
    #  PAGE: DATA MANAGER
    # ══════════════════════════════════════════════════════
    def _build_data_manager_page(self):
        page = ctk.CTkFrame(self._page_cont, fg_color=P["bg"], corner_radius=0)
        page.columnconfigure(0, weight=1)
        page.rowconfigure(0, weight=0)
        page.rowconfigure(1, weight=1)
        self._pages["Data Manager"] = page

        banner = ctk.CTkFrame(page, fg_color=P["accent"], corner_radius=0, height=56)
        banner.grid(row=0, column=0, sticky="ew")
        banner.grid_propagate(False)
        banner.columnconfigure(4, weight=1)

        ctk.CTkLabel(banner, text="🗄  Data Manager",
                     font=ctk.CTkFont("Helvetica", 16, weight="bold"),
                     text_color="white").grid(row=0, column=0, padx=20, pady=12)

        ctk.CTkButton(banner, text="⬇ Export CSV", width=110, height=32,
                      font=ctk.CTkFont("Helvetica", 11, weight="bold"),
                      fg_color="white", hover_color="#EEF2F7",
                      text_color=P["accent"], corner_radius=8,
                      command=self._export_csv
                      ).grid(row=0, column=1, padx=(0, 8), pady=12)

        self._btn_export_xl = ctk.CTkButton(
            banner, text="📊 Export Excel", width=120, height=32,
            font=ctk.CTkFont("Helvetica", 11, weight="bold"),
            fg_color="#217346", hover_color="#185c37",
            text_color="white", corner_radius=8,
            command=self._export_excel)
        self._btn_export_xl.grid(row=0, column=2, padx=(0, 8), pady=12)

        ctk.CTkButton(
            banner, text="📄 PDF Report", width=115, height=32,
            font=ctk.CTkFont("Helvetica", 11, weight="bold"),
            fg_color="#C62828", hover_color="#961A1A",
            text_color="white", corner_radius=8,
            command=self._export_pdf
        ).grid(row=0, column=3, padx=(0, 8), pady=12)

        sf = ctk.CTkFrame(banner, fg_color="#2E84F0", corner_radius=8)
        sf.grid(row=0, column=4, padx=8, pady=12, sticky="ew")
        ctk.CTkLabel(sf, text="🔍", font=ctk.CTkFont("Helvetica", 13),
                     text_color="white").pack(side="left", padx=(10, 4))
        self._dm_search_var = tk.StringVar()
        self._dm_search_var.trace_add("write", lambda *_: self._refresh_data_manager())
        ctk.CTkEntry(sf, textvariable=self._dm_search_var,
                     placeholder_text="Search products...",
                     height=30, fg_color="transparent", border_width=0,
                     text_color="white",
                     placeholder_text_color="#C2D8FF",
                     font=ctk.CTkFont("Helvetica", 11)
                     ).pack(side="left", fill="x", expand=True, padx=(0, 10))

        ctk.CTkButton(banner, text="📥 Import CSV", width=110, height=32,
                      font=ctk.CTkFont("Helvetica", 11),
                      fg_color="#2E84F0", hover_color="#3D8FF5",
                      text_color="white", corner_radius=8,
                      border_width=1, border_color="#6AAEF8",
                      command=self._import_csv
                      ).grid(row=0, column=5, padx=(0, 8), pady=12)

        ctk.CTkButton(banner, text="🗑 Clear All", width=100, height=32,
                      font=ctk.CTkFont("Helvetica", 11),
                      fg_color="#FF6B35", hover_color="#D84315",
                      text_color="white", corner_radius=8,
                      command=self._clear_all
                      ).grid(row=0, column=6, padx=(0, 8), pady=12)

        self._dm_count_lbl = ctk.CTkLabel(banner, text="0 records",
                                          font=ctk.CTkFont("Helvetica", 11),
                                          text_color="#C2D8FF")
        self._dm_count_lbl.grid(row=0, column=7, padx=16)

        # Table
        tbl_card = ctk.CTkFrame(page, fg_color=P["card"], corner_radius=0, border_width=0)
        tbl_card.grid(row=1, column=0, sticky="nsew", padx=0, pady=0)
        tbl_card.columnconfigure(0, weight=1)
        tbl_card.rowconfigure(0, weight=1)

        tbl_inner = ctk.CTkFrame(tbl_card, fg_color="transparent")
        tbl_inner.grid(row=0, column=0, sticky="nsew", padx=12, pady=10)
        tbl_inner.columnconfigure(0, weight=1)
        tbl_inner.rowconfigure(0, weight=1)

        dm_cols = ("#", "📖 Name", "💰 Price (GBP)", "⭐ Rating", "Stars", "📅 Scraped At")
        self._dm_tree = ttk.Treeview(tbl_inner, columns=dm_cols,
                                     show="headings", style="Light.Treeview")
        col_cfg = [
            ("#",              40,  False, "center"),
            ("📖 Name",        360, True,  "w"),
            ("💰 Price (GBP)", 110, False, "center"),
            ("⭐ Rating",       80,  False, "center"),
            ("Stars",          120, False, "center"),
            ("📅 Scraped At",  170, False, "center"),
        ]
        for c, w, stretch, anc in col_cfg:
            self._dm_tree.heading(c, text=c,
                                  command=lambda col=c: self._dm_sort(col))
            self._dm_tree.column(c, width=w, minwidth=max(40, w//2),
                                 anchor=anc, stretch=stretch)
        self._dm_tree.tag_configure("odd",  background=P["card"])
        self._dm_tree.tag_configure("even", background=P["card_alt"])
        for r, c in STAR_COLORS.items():
            self._dm_tree.tag_configure(f"star{r}", foreground=c)
        dv  = ttk.Scrollbar(tbl_inner, orient="vertical",   command=self._dm_tree.yview)
        dh  = ttk.Scrollbar(tbl_inner, orient="horizontal",  command=self._dm_tree.xview)
        self._dm_tree.configure(yscrollcommand=dv.set, xscrollcommand=dh.set)
        dv.grid(row=0, column=1, sticky="ns")
        dh.grid(row=1, column=0, sticky="ew")
        self._dm_tree.grid(row=0, column=0, sticky="nsew")

        self._dm_sort_col = None
        self._dm_sort_rev = False

    def _refresh_data_manager(self):
        if not hasattr(self, "_dm_tree"):
            return
        for row in self._dm_tree.get_children():
            self._dm_tree.delete(row)
        q = (self._dm_search_var.get().lower()
             if hasattr(self, "_dm_search_var") else "")
        shown = 0
        for p in self._products:
            if q and q not in p["Name"].lower():
                continue
            shown += 1
            r = int(p["Rating"])
            tag_p = "odd" if shown % 2 == 1 else "even"
            self._dm_tree.insert("", "end",
                values=(shown, p["Name"], f"£{p['Price_GBP']}",
                        r, star_str_unicode(r), p.get("Scraped", "")),
                tags=(tag_p, f"star{r}"))
        total = len(self._products)
        self._dm_count_lbl.configure(
            text=f"{shown} of {total} records" if q else f"{total} records")

    def _dm_sort(self, col):
        if self._dm_sort_col == col:
            self._dm_sort_rev = not self._dm_sort_rev
        else:
            self._dm_sort_col = col
            self._dm_sort_rev = False
        col_map = {
            "Name":         lambda p: p["Name"].lower(),
            "Price (GBP)":  lambda p: float(p["Price_GBP"]),
            "Rating":       lambda p: int(p["Rating"]),
            "Scraped At":   lambda p: p.get("Scraped", ""),
        }
        for key, fn in col_map.items():
            if key in col:
                self._products.sort(key=fn, reverse=self._dm_sort_rev)
                break
        self._refresh_data_manager()

    def _import_csv(self):
        path = filedialog.askopenfilename(
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")])
        if not path:
            return
        try:
            with open(path, newline="", encoding="utf-8") as f:
                reader = csv.DictReader(f)
                imported = 0
                for row in reader:
                    if "Name" in row:
                        price  = row.get("Price_GBP", "0.00")
                        rating = row.get("Rating", "3")
                        self._products.append({
                            "Name":       row["Name"],
                            "Price_GBP":  price,
                            "Rating":     rating,
                            "Stars_Count":rating,
                            "Category":   row.get("Category", ""),
                            "Scraped":    row.get("Scraped",
                                           datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
                        })
                        self._prices.append(float(price))
                        self._ratings.append(int(rating))
                        imported += 1
            self._refresh_data_manager()
            messagebox.showinfo("✅ Import Complete",
                                f"Imported {imported} records from CSV.")
        except Exception as e:
            messagebox.showerror("❌ Import Error", str(e))

    def _export_excel(self):
        if not self._products:
            messagebox.showinfo("No Data", "Run a scrape first.")
            return
        if not EXCEL_OK:
            messagebox.showerror("openpyxl Missing",
                "Install openpyxl:\n\npip install openpyxl")
            return
        init_dir = (self._s_exp_dir.get()
                    if hasattr(self, "_s_exp_dir") else os.path.expanduser("~"))
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
            initialdir=init_dir,
            initialfile=f"products_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
        if not path:
            return

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Scraped Products"

        hdr_fill  = PatternFill("solid", fgColor="1A73E8")
        hdr_font  = Font(bold=True, color="FFFFFF", size=11)
        center    = Alignment(horizontal="center", vertical="center")
        left      = Alignment(horizontal="left",   vertical="center")
        thin      = Side(style="thin", color="C5D5E8")
        border    = Border(left=thin, right=thin, top=thin, bottom=thin)
        alt_fill  = PatternFill("solid", fgColor="F5F8FC")
        star_fills = {
            5: PatternFill("solid", fgColor="E8F5E9"),
            4: PatternFill("solid", fgColor="E3F2FD"),
            3: PatternFill("solid", fgColor="FFF8E1"),
            2: PatternFill("solid", fgColor="FBE9E7"),
            1: PatternFill("solid", fgColor="FFEBEE"),
        }

        headers    = ["#", "Product Name", "Price (GBP)", "Rating", "Stars", "Category", "Scraped At"]
        col_widths = [6, 55, 14, 10, 12, 14, 26]
        for ci, (h, w) in enumerate(zip(headers, col_widths), 1):
            cell = ws.cell(row=1, column=ci, value=h)
            cell.font      = hdr_font
            cell.fill      = hdr_fill
            cell.alignment = center
            cell.border    = border
            ws.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = w
        ws.row_dimensions[1].height = 24

        for ri, p in enumerate(self._products, 2):
            r = int(p["Rating"])
            row_fill = star_fills.get(r, alt_fill) if ri % 2 == 0 else None
            # Use ASCII-safe star representation to avoid encoding issues
            stars_str = "*" * r + "-" * (5 - r)
            scraped_str = str(p.get("Scraped", ""))
            vals = [ri-1, p["Name"], float(p["Price_GBP"]), r,
                    stars_str, p.get("Category", ""), scraped_str]
            for ci, val in enumerate(vals, 1):
                cell = ws.cell(row=ri, column=ci, value=val)
                cell.border    = border
                cell.alignment = left if ci == 2 else center
                if row_fill:
                    cell.fill = row_fill
                if ci == 3:
                    cell.number_format = '£#,##0.00'
                if ci == 7:                       # Scraped At → force text
                    cell.number_format = "@"
            ws.row_dimensions[ri].height = 20

        ws2 = wb.create_sheet("Summary")
        ws2["A1"] = "📊 Scrape Summary"
        ws2["A1"].font = Font(bold=True, size=14, color="1A73E8")
        n  = len(self._products)
        prices = [float(p["Price_GBP"]) for p in self._products]
        rats   = [int(p["Rating"])       for p in self._products]
        rc2    = Counter(rats)
        for i, (label, value) in enumerate([
            ("Total Products", n),
            ("Average Rating",  f"{sum(rats)/n:.2f}" if n else "—"),
            ("Average Price",   f"£{sum(prices)/n:.2f}" if n else "—"),
            ("Min Price",       f"£{min(prices):.2f}" if prices else "—"),
            ("Max Price",       f"£{max(prices):.2f}" if prices else "—"),
            ("5★ Products",     rc2.get(5, 0)),
            ("4★ Products",     rc2.get(4, 0)),
            ("3★ Products",     rc2.get(3, 0)),
            ("2★ Products",     rc2.get(2, 0)),
            ("1★ Products",     rc2.get(1, 0)),
            ("Export Date",     datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ], 3):
            ws2[f"A{i}"] = label
            ws2[f"B{i}"] = value
            ws2[f"A{i}"].font = Font(bold=True)
            ws2.column_dimensions["A"].width = 20
            ws2.column_dimensions["B"].width = 20

        wb.save(path)
        messagebox.showinfo("✅ Excel Saved", f"Saved {n} products to Excel:\n{path}")

    # ══════════════════════════════════════════════════════
    #  PDF REPORT EXPORT
    # ══════════════════════════════════════════════════════
    def _export_pdf(self):
        if not self._products:
            messagebox.showinfo("No Data", "Run a scrape first, then export the PDF report.")
            return
        init_dir = (self._s_exp_dir.get()
                    if hasattr(self, "_s_exp_dir") else os.path.expanduser("~"))
        path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF Report", "*.pdf")],
            initialdir=init_dir,
            initialfile=f"scraper_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf")
        if not path:
            return

        import statistics
        from matplotlib.backends.backend_pdf import PdfPages

        n      = len(self._products)
        prices = [float(p["Price_GBP"]) for p in self._products]
        rats   = [int(p["Rating"])       for p in self._products]
        rc_d   = Counter(rats)

        # ── colour palette (matches app) ──────────────────
        C = {
            "accent":  "#1A73E8", "green":  "#4CAF50",
            "orange":  "#FFA726", "red":    "#FF6B35",
            "purple":  "#9C27B0", "bg":     "#F5F8FC",
            "border":  "#E0E8F0", "text":   "#1A2332",
            "text2":   "#4A5568", "white":  "#FFFFFF",
        }
        SCOL = {1:"#F44336", 2:"#FF6B35", 3:"#FFA726",
                4:"#1A73E8", 5:"#4CAF50"}

        def _style(ax):
            ax.yaxis.grid(True, color=C["border"], linewidth=0.5,
                          linestyle="--", alpha=0.8)
            ax.set_axisbelow(True)
            ax.tick_params(colors=C["text2"], labelsize=8)
            for sp in ax.spines.values():
                sp.set_color(C["border"])

        def _hdr(fig, subtitle=""):
            """Blue header bar across the top of *fig*."""
            ax = fig.add_axes([0, 0.935, 1, 0.065])
            ax.set_facecolor(C["accent"])
            ax.set_xlim(0, 1); ax.set_ylim(0, 1)
            ax.set_axis_off()
            ax.text(0.015, 0.58, "E-Commerce Scraper Report",
                    fontsize=17, fontweight="bold", color=C["white"], va="center")
            ax.text(0.015, 0.16, subtitle or
                    f"Generated: {datetime.now().strftime('%d %B %Y  %I:%M %p')}  |  {n} products",
                    fontsize=9, color="#C2D8FF", va="center")

        with PdfPages(path) as pdf:

            # ══════════════════════════════════════════════
            # PAGE 1 — Summary cards + Price & Rating charts
            # ══════════════════════════════════════════════
            fig1, axes1 = None, None
            fig1 = Figure(figsize=(11.69, 8.27))   # A4 landscape
            fig1.patch.set_facecolor(C["white"])
            _hdr(fig1)

            # Six summary stat cards
            stats_data = [
                ("Total Products", str(n),                    C["accent"]),
                ("Avg Rating",     f"{sum(rats)/n:.2f} ★",   C["orange"]),
                ("Avg Price",      f"£{sum(prices)/n:.2f}",  C["green"]),
                ("Min Price",      f"£{min(prices):.2f}",    C["purple"]),
                ("Max Price",      f"£{max(prices):.2f}",    C["red"]),
                ("5★ Products",   str(rc_d.get(5, 0)),       C["green"]),
            ]
            for i, (lbl, val, col) in enumerate(stats_data):
                x0 = 0.015 + i * 0.163
                bg_ax = fig1.add_axes([x0, 0.80, 0.155, 0.115])
                bg_ax.set_facecolor(C["bg"])
                bg_ax.set_xlim(0,1); bg_ax.set_ylim(0,1)
                bg_ax.set_axis_off()
                bg_ax.add_patch(matplotlib.patches.FancyBboxPatch(
                    (0.04, 0.08), 0.92, 0.84,
                    boxstyle="round,pad=0.04",
                    facecolor=C["white"], edgecolor=C["border"], linewidth=1))
                bg_ax.text(0.50, 0.67, val, ha="center", va="center",
                           fontsize=14, fontweight="bold", color=col)
                bg_ax.text(0.50, 0.22, lbl, ha="center", va="center",
                           fontsize=8,  color=C["text2"])

            # Chart 1 — Price Histogram
            ax1 = fig1.add_axes([0.055, 0.10, 0.42, 0.64])
            ax1.set_facecolor(C["bg"])
            bins = max(6, min(22, n // 3))
            ax1.hist(prices, bins=bins, color=C["accent"],
                     edgecolor=C["white"], linewidth=0.7, alpha=0.88)
            mean_p   = statistics.mean(prices)
            median_p = statistics.median(prices)
            ax1.axvline(mean_p,   color=C["red"],    lw=1.5, ls="--",
                        label=f"Mean £{mean_p:.2f}")
            ax1.axvline(median_p, color=C["green"],  lw=1.5, ls=":",
                        label=f"Median £{median_p:.2f}")
            ax1.legend(fontsize=8, frameon=True, facecolor=C["white"],
                       edgecolor=C["border"])
            ax1.set_xlabel("Price (GBP)", fontsize=9, color=C["text2"])
            ax1.set_ylabel("Number of Products", fontsize=9, color=C["text2"])
            ax1.set_title("Price Distribution", fontsize=11,
                          fontweight="bold", color=C["text"], pad=8)
            _style(ax1)

            # Chart 2 — Rating Bar Chart
            xs       = [1, 2, 3, 4, 5]
            ys       = [rc_d.get(x, 0) for x in xs]
            bar_cols = [SCOL[x] for x in xs]
            ax2 = fig1.add_axes([0.565, 0.10, 0.41, 0.64])
            ax2.set_facecolor(C["bg"])
            bars2 = ax2.bar(xs, ys, color=bar_cols,
                            edgecolor=C["white"], width=0.55)
            top_v = max(ys) if max(ys) else 1
            ax2.set_ylim(0, top_v * 1.35)
            for bar, val in zip(bars2, ys):
                if val:
                    ax2.text(bar.get_x() + bar.get_width() / 2,
                             bar.get_height() + top_v * 0.03,
                             f"{val} ({val/n*100:.0f}%)",
                             ha="center", va="bottom",
                             fontsize=8, fontweight="bold", color=C["text2"])
            ax2.set_xticks(xs)
            ax2.set_xticklabels([f"{x}★" for x in xs],
                                fontsize=9, color=C["text2"])
            ax2.set_ylabel("Number of Products", fontsize=9, color=C["text2"])
            ax2.set_title("Rating Breakdown by Stars", fontsize=11,
                          fontweight="bold", color=C["text"], pad=8)
            _style(ax2)

            pdf.savefig(fig1, bbox_inches="tight")

            # ══════════════════════════════════════════════
            # PAGE 2 — Donut + Scatter + Top-15 table
            # ══════════════════════════════════════════════
            fig2 = Figure(figsize=(11.69, 8.27))
            fig2.patch.set_facecolor(C["white"])
            _hdr(fig2, subtitle="Visual Breakdown & Top Products")

            # Donut chart
            ax3 = fig2.add_axes([0.02, 0.30, 0.26, 0.58])
            ax3.set_facecolor(C["white"])
            d_lbls, d_sizes, d_cols = [], [], []
            for s, col in [(5,C["green"]),(4,C["accent"]),(3,C["orange"]),
                           (2,C["red"]),(1,"#F44336")]:
                v = rc_d.get(s, 0)
                if v:
                    d_lbls.append(f"{s}★  {v}  ({v/n*100:.0f}%)")
                    d_sizes.append(v); d_cols.append(col)
            ax3.pie(d_sizes, colors=d_cols, startangle=90,
                    wedgeprops={"width":0.50,"linewidth":2,"edgecolor":C["white"]})
            ax3.text(0, 0, f"{n}\nprods", ha="center", va="center",
                     fontsize=10, fontweight="bold", color=C["text"])
            ax3.set_title("Rating Share", fontsize=11,
                          fontweight="bold", color=C["text"], pad=6)
            ax3.legend(handles=[mpatches.Patch(color=c, label=l)
                                 for l, c in zip(d_lbls, d_cols)],
                       loc="lower center", bbox_to_anchor=(0.5, -0.18),
                       fontsize=8, frameon=False, ncol=1)

            # Scatter plot
            import random; random.seed(42)
            ax4 = fig2.add_axes([0.33, 0.12, 0.30, 0.76])
            ax4.set_facecolor(C["bg"])
            jit = [r + random.uniform(-0.14, 0.14) for r in rats]
            ax4.scatter(jit, prices,
                        c=[SCOL[r] for r in rats],
                        alpha=0.65, s=26, edgecolors=C["white"], linewidths=0.4)
            for star in range(1, 6):
                sp2 = [prices[i] for i, r in enumerate(rats) if r == star]
                if sp2:
                    mp = statistics.mean(sp2)
                    ax4.plot(star, mp, marker="D", color=SCOL[star],
                             markersize=7, markeredgecolor=C["text"],
                             markeredgewidth=0.8, zorder=4)
                    off = (-30, 4) if star == 5 else (6, 4)
                    ax4.annotate(f"£{mp:.0f}", (star, mp),
                                 textcoords="offset points", xytext=off,
                                 fontsize=7, color=C["text2"])
            ax4.set_xticks([1,2,3,4,5])
            ax4.set_xticklabels([f"{x}★" for x in [1,2,3,4,5]],
                                fontsize=9, color=C["text2"])
            ax4.set_xlim(0.5, 5.5)
            ax4.set_xlabel("Star Rating",   fontsize=9, color=C["text2"])
            ax4.set_ylabel("Price (GBP)",   fontsize=9, color=C["text2"])
            ax4.set_title("Price vs Rating  (◆ = mean)",
                          fontsize=11, fontweight="bold", color=C["text"], pad=8)
            _style(ax4)

            # Top-15 table
            top15 = sorted(self._products,
                           key=lambda x: (int(x["Rating"]),
                                          -float(x["Price_GBP"])),
                           reverse=True)[:15]
            t_ax = fig2.add_axes([0.65, 0.06, 0.34, 0.86])
            t_ax.set_axis_off()
            t_ax.set_title("Top 15 Products by Rating",
                           fontsize=10, fontweight="bold",
                           color=C["text"], pad=10, loc="left")
            t_data = [[str(i+1),
                       p["Name"][:30] + ("…" if len(p["Name"]) > 30 else ""),
                       f"£{float(p['Price_GBP']):.2f}",
                       f"{int(p['Rating'])}/5"]
                      for i, p in enumerate(top15)]
            tbl = t_ax.table(
                cellText=t_data,
                colLabels=["#", "Name", "Price", "Rating"],
                cellLoc="left", loc="upper left",
                colWidths=[0.08, 0.54, 0.20, 0.18])
            tbl.auto_set_font_size(False)
            tbl.set_fontsize(7.5)
            for (ri, ci), cell in tbl.get_celld().items():
                cell.set_edgecolor(C["border"])
                cell.set_height(0.056)
                if ri == 0:
                    cell.set_facecolor(C["accent"])
                    cell.set_text_props(color=C["white"], fontweight="bold")
                elif ri % 2 == 0:
                    cell.set_facecolor(C["bg"])
                else:
                    cell.set_facecolor(C["white"])

            pdf.savefig(fig2, bbox_inches="tight")

        messagebox.showinfo("✅ PDF Report Saved",
                            f"2-page report saved to:\n{path}")

    # ══════════════════════════════════════════════════════
    #  PAGE: SETTINGS
    # ══════════════════════════════════════════════════════
    def _build_settings_page(self):
        page = ctk.CTkFrame(self._page_cont, fg_color=P["bg"], corner_radius=0)
        page.columnconfigure(0, weight=1)
        page.rowconfigure(0, weight=0)
        page.rowconfigure(1, weight=1)
        self._pages["Settings"] = page

        banner = ctk.CTkFrame(page, fg_color=P["accent"], corner_radius=0, height=56)
        banner.grid(row=0, column=0, sticky="ew")
        banner.grid_propagate(False)
        ctk.CTkLabel(banner, text="⚙  Settings",
                     font=ctk.CTkFont("Helvetica", 16, weight="bold"),
                     text_color="white").pack(side="left", padx=20, pady=16)
        ctk.CTkLabel(banner, text="Customize scraper behaviour and appearance",
                     font=ctk.CTkFont("Helvetica", 11),
                     text_color="#C2D8FF").pack(side="left", padx=6)

        scroll = ctk.CTkScrollableFrame(page, fg_color=P["bg"])
        scroll.grid(row=1, column=0, sticky="nsew", padx=0, pady=0)
        scroll.columnconfigure(0, weight=1)

        def section(parent, title, icon, row):
            f = ctk.CTkFrame(parent, fg_color=P["card"], corner_radius=14,
                             border_width=1, border_color=P["border"])
            f.grid(row=row, column=0, sticky="ew", padx=16, pady=(0, 12))
            f.columnconfigure(0, weight=1)
            hf = ctk.CTkFrame(f, fg_color=P["tbl_hdr"], corner_radius=10)
            hf.pack(fill="x", padx=2, pady=2)
            ctk.CTkLabel(hf, text=f"{icon}  {title}",
                         font=ctk.CTkFont("Helvetica", 13, weight="bold"),
                         text_color=P["accent"]).pack(anchor="w", padx=16, pady=10)
            body = ctk.CTkFrame(f, fg_color="transparent")
            body.pack(fill="x", padx=20, pady=(0, 16))
            body.columnconfigure(1, weight=1)
            return body

        def setting_row(parent, label, desc, widget_fn):
            r = ctk.CTkFrame(parent, fg_color="transparent")
            r.pack(fill="x", pady=8)
            info = ctk.CTkFrame(r, fg_color="transparent")
            info.pack(side="left", fill="x", expand=True)
            ctk.CTkLabel(info, text=label,
                         font=ctk.CTkFont("Helvetica", 12, weight="bold"),
                         text_color=P["text"]).pack(anchor="w")
            ctk.CTkLabel(info, text=desc,
                         font=ctk.CTkFont("Helvetica", 10),
                         text_color=P["text3"]).pack(anchor="w")
            widget_fn(r)
            ctk.CTkFrame(parent, fg_color=P["border"], height=1).pack(fill="x")

        s1 = section(scroll, "Scraper Settings", "🕷", 0)
        setting_row(s1, "⏱  Request Timeout",
                    "Seconds to wait before timing out each HTTP request",
                    lambda p: ctk.CTkEntry(p, textvariable=self._s_timeout,
                                           width=80, height=34, fg_color=P["card_alt"],
                                           border_color=P["border2"], text_color=P["text"],
                                           justify="center",
                                           font=ctk.CTkFont("Helvetica", 13, weight="bold")
                                           ).pack(side="right"))
        setting_row(s1, "⏳  Request Delay (sec)",
                    "Pause between consecutive page requests (be polite to servers)",
                    lambda p: ctk.CTkEntry(p, textvariable=self._s_delay,
                                           width=80, height=34, fg_color=P["card_alt"],
                                           border_color=P["border2"], text_color=P["text"],
                                           justify="center",
                                           font=ctk.CTkFont("Helvetica", 13, weight="bold")
                                           ).pack(side="right"))

        def retry_w(parent):
            f = ctk.CTkFrame(parent, fg_color="transparent")
            f.pack(side="right")
            ctk.CTkSlider(f, from_=1, to=10, number_of_steps=9,
                          variable=self._s_retry, width=140,
                          fg_color=P["border2"], button_color=P["accent"],
                          progress_color=P["accent"]).pack(side="left", padx=(0, 8))
            ctk.CTkLabel(f, textvariable=self._s_retry, width=24,
                         font=ctk.CTkFont("Helvetica", 13, weight="bold"),
                         text_color=P["accent"]).pack(side="left")
        setting_row(s1, "🔄  Max Retries",
                    "How many times to retry a failed request", retry_w)

        s2 = section(scroll, "Appearance & Theme", "🎨", 1)

        # ── Theme colour cards ────────────────────────────
        THEME_META = [
            ("Light",  "☀️",  "#EEF2F7", "#FFFFFF", "#1A73E8"),
            ("Dark",   "🌙",  "#1A1D27", "#21253A", "#4E9EFF"),
            ("Ocean",  "🌊",  "#0D1B2A", "#112338", "#00B4D8"),
            ("Forest", "🌲",  "#0F1B11", "#162218", "#52B788"),
            ("Sunset", "🌅",  "#1A0A0A", "#221010", "#FF6B6B"),
            ("Violet", "💜",  "#120D1E", "#1A1230", "#9D4EDD"),
        ]

        def _build_theme_cards(parent):
            grid = ctk.CTkFrame(parent, fg_color="transparent")
            grid.pack(side="right", padx=(0, 4))
            current = self._s_theme.get()

            def _pick(name):
                self._s_theme.set(name)

            for col, (name, emoji, bg_c, card_c, acc_c) in enumerate(THEME_META):
                selected = (name == current)
                border_c = acc_c if selected else P["border2"]
                card = ctk.CTkFrame(
                    grid, fg_color=card_c, corner_radius=10,
                    border_width=3 if selected else 1,
                    border_color=border_c,
                    width=82, height=74)
                card.grid(row=0, column=col, padx=4, pady=2)
                card.pack_propagate(False)
                card.bind("<Button-1>", lambda e, n=name: _pick(n))

                # Mini colour swatches
                sw = ctk.CTkFrame(card, fg_color="transparent")
                sw.pack(pady=(8, 2))
                sw.bind("<Button-1>", lambda e, n=name: _pick(n))
                for sc in [bg_c, card_c, acc_c]:
                    dot = ctk.CTkFrame(sw, fg_color=sc, corner_radius=5,
                                       width=18, height=18)
                    dot.pack(side="left", padx=2)
                    dot.bind("<Button-1>", lambda e, n=name: _pick(n))

                em_lbl = ctk.CTkLabel(card, text=emoji,
                                      font=ctk.CTkFont("Helvetica", 14))
                em_lbl.pack()
                em_lbl.bind("<Button-1>", lambda e, n=name: _pick(n))

                nm_lbl = ctk.CTkLabel(card, text=name,
                                      font=ctk.CTkFont("Helvetica", 9,
                                                       weight="bold" if selected else "normal"),
                                      text_color=acc_c)
                nm_lbl.pack(pady=(0, 4))
                nm_lbl.bind("<Button-1>", lambda e, n=name: _pick(n))

        setting_row(s2, "🎨  Colour Theme",
                    "Choose a preset theme — applies instantly",
                    _build_theme_cards)

        # ── Custom Colour Picker ─────────────────────────
        PICKER_FIELDS = [
            ("Accent",      "accent",   "Primary buttons, links, highlights"),
            ("Background",  "bg",       "Main window background"),
            ("Card",        "card",     "Panel and card surfaces"),
            ("Text",        "text",     "Primary text colour"),
            ("Sidebar",     "sidebar",  "Left sidebar background"),
            ("Border",      "border",   "Dividers and outlines"),
        ]

        # Store swatch widgets so we can update them
        self._picker_swatches = {}

        def _open_picker(key, swatch_ref):
            from tkinter.colorchooser import askcolor
            init = THEMES["Custom"].get(key, P[key])
            result = askcolor(color=init, title=f"Pick colour — {key.capitalize()}")
            if result and result[1]:
                hex_col = result[1]
                # Update Custom theme dict
                THEMES["Custom"][key] = hex_col
                # Also update derivative keys that share this slot
                extras = {
                    "accent": ["accent", "nav_act", "stat1", "log_page",
                               "pie2", "tbl_hdr"],
                    "bg":     ["bg"],
                    "card":   ["card", "header", "card_alt",
                               "log_bg", "tbl_hdr"],
                    "text":   ["text", "text2", "white"],
                    "sidebar":["sidebar"],
                    "border": ["border", "border2", "star_empty"],
                }
                for k in extras.get(key, [key]):
                    if k in THEMES["Custom"]:
                        THEMES["Custom"][k] = hex_col
                swatch_ref.configure(fg_color=hex_col)

        def _build_custom_picker(parent):
            outer = ctk.CTkFrame(parent, fg_color="transparent")
            outer.pack(side="right", padx=(0, 4))

            grid = ctk.CTkFrame(outer, fg_color="transparent")
            grid.pack()

            for i, (label, key, tip) in enumerate(PICKER_FIELDS):
                col = i % 3
                row_idx = i // 3
                cell = ctk.CTkFrame(grid, fg_color="transparent")
                cell.grid(row=row_idx, column=col, padx=8, pady=4)

                init_col = THEMES["Custom"].get(key, P[key])
                sw = ctk.CTkFrame(cell, fg_color=init_col, corner_radius=8,
                                  width=60, height=38,
                                  border_width=2, border_color=P["border2"])
                sw.pack()
                sw.pack_propagate(False)
                self._picker_swatches[key] = sw

                def _click(e=None, k=key, s=sw):
                    _open_picker(k, s)

                sw.bind("<Button-1>", _click)
                ctk.CTkButton(cell, text=label, width=60, height=22,
                              fg_color="transparent",
                              text_color=P["text2"],
                              hover_color=P["border"],
                              font=ctk.CTkFont("Helvetica", 9),
                              command=lambda k=key, s=sw: _open_picker(k, s)
                              ).pack(pady=(2, 0))
                ctk.CTkLabel(cell, text=tip, font=ctk.CTkFont("Helvetica", 7),
                             text_color=P["text3"], wraplength=68
                             ).pack()

            def _apply_custom():
                self._s_theme.set("Custom")   # triggers _apply_theme → rebuild

            ctk.CTkButton(outer, text="✨  Apply Custom Theme",
                          width=250, height=38,
                          fg_color=P["accent"],
                          hover_color=P["accent2"],
                          text_color="white",
                          font=ctk.CTkFont("Helvetica", 12, weight="bold"),
                          corner_radius=10,
                          command=_apply_custom).pack(pady=(10, 0))

        setting_row(s2, "🖌  Custom Builder",
                    "Click a swatch to pick any colour, then Apply",
                    _build_custom_picker)

        s3 = section(scroll, "Export Settings", "💾", 2)

        def export_dir_w(parent):
            f = ctk.CTkFrame(parent, fg_color="transparent")
            f.pack(side="right")
            ctk.CTkEntry(f, textvariable=self._s_exp_dir, width=280, height=34,
                         fg_color=P["card_alt"], border_color=P["border2"],
                         text_color=P["text"],
                         font=ctk.CTkFont("Helvetica", 10)).pack(side="left", padx=(0, 6))
            ctk.CTkButton(f, text="📂 Browse", width=90, height=34,
                          fg_color=P["accent"], hover_color="#1558B0",
                          text_color="white", corner_radius=8,
                          command=lambda: self._s_exp_dir.set(
                              filedialog.askdirectory() or self._s_exp_dir.get())
                          ).pack(side="left")
        setting_row(s3, "📁  Default Export Folder",
                    "Pre-selected folder when saving CSV or Excel exports", export_dir_w)

        save_row = ctk.CTkFrame(scroll, fg_color="transparent")
        save_row.grid(row=3, column=0, sticky="e", padx=16, pady=(4, 16))
        ctk.CTkButton(save_row, text="✔  Save Settings", width=160, height=42,
                      font=ctk.CTkFont("Helvetica", 13, weight="bold"),
                      fg_color=P["accent2"], hover_color="#388E3C",
                      text_color="white", corner_radius=10,
                      command=lambda: messagebox.showinfo(
                          "✅ Settings Saved", "Your settings have been applied.")
                      ).pack(side="right")

    def _apply_theme(self, *_):
        if self._rebuilding:
            return
        name = self._s_theme.get()
        if name not in THEMES:
            name = "Light"
        # Update palette in-place so every P["x"] ref picks up new values
        P.update(THEMES[name])
        STAR_COLORS.update({1:P["pie5"],2:P["pie4"],3:P["pie3"],4:P["pie2"],5:P["pie1"]})
        dark_themes = {"Dark", "Ocean", "Forest", "Sunset", "Violet"}
        ctk.set_appearance_mode("dark" if name in dark_themes else "light")
        self._rebuilding = True
        try:
            self._rebuild_ui()
        finally:
            self._rebuilding = False

    def _rebuild_ui(self):
        """Destroy and recreate all widgets while preserving scraped data."""
        _products = list(self._products)
        _prices   = list(self._prices)
        _ratings  = list(self._ratings)

        for w in self.winfo_children():
            w.destroy()

        self._pages      = {}
        self._nav_btns   = {}
        self._pie_cv     = None
        self._active_nav = "Scraper"
        self.configure(fg_color=P["bg"])
        self._build()

        self._products = _products
        self._prices   = _prices
        self._ratings  = _ratings

        if self._products:
            n    = len(self._products)
            avg  = sum(self._prices)  / n
            avgr = sum(self._ratings) / n
            # Re-insert rows into scraper treeview
            for i, p in enumerate(self._products, 1):
                r     = int(p["Rating"])
                tag_p = "odd" if i % 2 == 1 else "even"
                self.tree.insert("", "end",
                    values=(i, p["Name"],
                            f"£{float(p['Price_GBP']):.2f}",
                            r, star_str_unicode(r)),
                    tags=(tag_p, f"star{r}"))
            # Restore quick-stat cards
            self.sv_prod.configure(text=str(n))
            self.sv_rate.configure(text=f"{avgr:.2f}")
            self.sv_price.configure(text=f"£{avg:.2f}")
            self.sv_recs.configure(text=str(n))
            self.tbl_title.configure(text=f"  Scraped Products ({n})")
            # Restore auxiliary widgets
            self._refresh_top_rated()
            self._draw_pie()
            self._refresh_data_manager()

    # ══════════════════════════════════════════════════════
    #  PAGE: HELP
    # ══════════════════════════════════════════════════════
    def _build_help_page(self):
        page = ctk.CTkFrame(self._page_cont, fg_color=P["bg"], corner_radius=0)
        page.columnconfigure(0, weight=1)
        page.rowconfigure(0, weight=0)
        page.rowconfigure(1, weight=1)
        self._pages["Help"] = page

        banner = ctk.CTkFrame(page, fg_color=P["accent"], corner_radius=0, height=56)
        banner.grid(row=0, column=0, sticky="ew")
        banner.grid_propagate(False)
        ctk.CTkLabel(banner, text="❓  Help & Documentation",
                     font=ctk.CTkFont("Helvetica", 16, weight="bold"),
                     text_color="white").pack(side="left", padx=20, pady=16)
        ctk.CTkLabel(banner, text="Everything you need to know about using the scraper",
                     font=ctk.CTkFont("Helvetica", 11),
                     text_color="#C2D8FF").pack(side="left", padx=6)

        scroll = ctk.CTkScrollableFrame(page, fg_color=P["bg"])
        scroll.grid(row=1, column=0, sticky="nsew", padx=0, pady=0)
        scroll.columnconfigure(0, weight=1)

        faqs = [
            ("🚀", "Getting Started",
             "1️⃣  Select a Data Source URL from the preset dropdown or paste your own URL.\n"
             "2️⃣  Set the Max Pages to control how many pages are scraped.\n"
             "3️⃣  Choose a Minimum Rating filter (e.g. 3 Stars & Above).\n"
             "4️⃣  Set an optional Maximum Price in GBP.\n"
             "5️⃣  Click ▶ Start Scraping — results appear in real time in the log and table."),
            ("🌐", "Data Source & URL Presets",
             "Use the 🌐 Data Source bar at the top of the Scraper page.\n\n"
             "• Preset URLs include books.toscrape.com (full catalogue and categories).\n"
             "• Paste any URL in the custom entry box.\n"
             "• Click 🔍 Test URL to verify a URL is reachable before scraping.\n\n"
             "⚠ Only books.toscrape.com URLs use the full structured parser (name, price, rating)."),
            ("📊", "Analytics Page",
             "Switch to 📊 Analytics for deeper insights after scraping:\n\n"
             "• Six summary cards: Total Products, Avg/Min/Max Price, Avg Rating, 5★ Count\n"
             "• 💰 Price Distribution Histogram — spread of prices with mean & median lines\n"
             "• ⭐ Rating Breakdown — bar chart with count and percentage per star rating\n"
             "• 🔵 Price vs Rating Scatter — individual products plotted by price & star, diamond = mean\n"
             "• 🍩 Rating Share Donut — proportion of products at each star level\n\n"
             "Analytics automatically refreshes when you switch to this page.\n"
             "Use the 🔄 Refresh button to force an update."),
            ("🗄", "Data Manager Page",
             "• 🔍 Search — filter products by name as you type\n"
             "• Sort — click any column header to sort ascending/descending\n"
             "• ⬇ Export CSV — save all products as a standard CSV file\n"
             "• 📊 Export Excel — save a rich Excel workbook with colour-coded rows\n"
             "• 📥 Import CSV — reload a previously exported CSV file\n"
             "• 🗑 Clear All — remove all loaded data"),
            ("⚙", "Settings Page",
             "• ⏱ Request Timeout — seconds to wait before a page request times out\n"
             "• ⏳ Request Delay — pause between requests (keeps servers happy)\n"
             "• 🔄 Max Retries — how many times to retry a failed request\n"
             "• 🌓 App Theme — instantly switches between Light, Dark and System themes\n"
             "• 📁 Default Export Folder — pre-selects a save location for exports"),
            ("💾", "Exporting Data",
             "Two export formats are available:\n\n"
             "📄 CSV — simple comma-separated values, compatible with Excel, Google Sheets.\n"
             "📊 Excel (.xlsx) — rich formatted spreadsheet with colour-coded rows and a Summary sheet.\n\n"
             "Requires: pip install openpyxl"),
            ("⚠", "Troubleshooting",
             "• URL not loading? Use 🔍 Test URL to verify it's reachable.\n"
             "• Scraping stalls? Check your internet connection.\n"
             "• Low results? Try lowering Min Rating or raising Max Price.\n"
             "• Excel export fails? Run:  pip install openpyxl\n"
             "• Analytics charts blank? Click 🔄 Refresh on the Analytics page.\n"
             "• App looks wrong? Try toggling the theme in ⚙ Settings."),
        ]

        for i, (icon, title, body) in enumerate(faqs):
            card = ctk.CTkFrame(scroll, fg_color=P["card"], corner_radius=14,
                                border_width=1, border_color=P["border"])
            card.grid(row=i, column=0, sticky="ew", padx=16, pady=(0, 10))

            title_frame = ctk.CTkFrame(card, fg_color=P["tbl_hdr"], corner_radius=10)
            title_frame.pack(fill="x", padx=2, pady=2)
            badge = ctk.CTkFrame(title_frame, fg_color=P["accent"],
                                 corner_radius=8, width=32, height=32)
            badge.pack(side="left", padx=(12, 8), pady=8)
            badge.pack_propagate(False)
            ctk.CTkLabel(badge, text=icon, font=ctk.CTkFont("Helvetica", 16),
                         text_color="white").place(relx=0.5, rely=0.5, anchor="center")
            ctk.CTkLabel(title_frame, text=title,
                         font=ctk.CTkFont("Helvetica", 13, weight="bold"),
                         text_color=P["accent"]).pack(side="left", pady=10)

            ctk.CTkLabel(card, text=body,
                         font=ctk.CTkFont("Helvetica", 11),
                         text_color=P["text2"],
                         justify="left", wraplength=1100,
                         anchor="w").pack(anchor="w", padx=16, pady=(8, 14))

    # ══════════════════════════════════════════════════════
    #  PAGE: ABOUT
    # ══════════════════════════════════════════════════════
    def _build_about_page(self):
        page = ctk.CTkFrame(self._page_cont, fg_color=P["bg"], corner_radius=0)
        page.columnconfigure(0, weight=1)
        page.rowconfigure(0, weight=1)
        self._pages["About"] = page

        scroll = ctk.CTkScrollableFrame(page, fg_color=P["bg"])
        scroll.grid(row=0, column=0, sticky="nsew", padx=0, pady=0)
        scroll.columnconfigure(0, weight=1)

        # Hero
        hero = ctk.CTkFrame(scroll, fg_color=P["accent"], corner_radius=20)
        hero.grid(row=0, column=0, sticky="ew", padx=16, pady=(12, 16))
        hero.columnconfigure(0, weight=1)

        hero_inner = ctk.CTkFrame(hero, fg_color="transparent")
        hero_inner.pack(pady=30)
        badge = ctk.CTkFrame(hero_inner, fg_color="white", corner_radius=50,
                             width=90, height=90)
        badge.pack(pady=(0, 12))
        badge.pack_propagate(False)
        ctk.CTkLabel(badge, text="🛒",
                     font=ctk.CTkFont("Helvetica", 44)).place(
            relx=0.5, rely=0.5, anchor="center")
        ctk.CTkLabel(hero_inner, text="E-Commerce Product Scraper",
                     font=ctk.CTkFont("Helvetica", 22, weight="bold"),
                     text_color="white").pack()
        ctk.CTkLabel(hero_inner, text="Version 12  •  SkillCraft Technology — Task 04",
                     font=ctk.CTkFont("Helvetica", 12),
                     text_color="#C2D8FF").pack(pady=(4, 0))
        ctk.CTkLabel(hero_inner, text='"Smart Scraping. Better Insights."',
                     font=ctk.CTkFont("Helvetica", 13, slant="italic"),
                     text_color="#DCE8FF").pack(pady=(4, 0))

        # Feature cards
        feat_row = ctk.CTkFrame(scroll, fg_color="transparent")
        feat_row.grid(row=1, column=0, sticky="ew", padx=16, pady=(0, 16))
        feat_row.columnconfigure((0, 1, 2, 3), weight=1)

        features = [
            ("🕷",  "Live Scraping",   "Real-time log and product table as data is collected"),
            ("📊",  "Analytics",       "Charts, histograms and top-product rankings"),
            ("🗄",  "Data Manager",    "Search, sort, import/export with CSV & Excel"),
            ("🌐",  "Multi-Source",    "Books.toscrape presets plus custom URL support"),
        ]
        for ci, (icon, title, desc) in enumerate(features):
            card = ctk.CTkFrame(feat_row, fg_color=P["card"], corner_radius=14,
                                border_width=1, border_color=P["border"])
            card.grid(row=0, column=ci, padx=6, sticky="nsew")
            b = ctk.CTkFrame(card, fg_color=P["accent"], corner_radius=12,
                             width=48, height=48)
            b.pack(pady=(16, 8))
            b.pack_propagate(False)
            ctk.CTkLabel(b, text=icon, font=ctk.CTkFont("Helvetica", 22),
                         text_color="white").place(relx=0.5, rely=0.5, anchor="center")
            ctk.CTkLabel(card, text=title,
                         font=ctk.CTkFont("Helvetica", 12, weight="bold"),
                         text_color=P["text"]).pack()
            ctk.CTkLabel(card, text=desc,
                         font=ctk.CTkFont("Helvetica", 10),
                         text_color=P["text3"], wraplength=200,
                         justify="center").pack(pady=(4, 16))

        # Tech stack + Credits
        mid_row = ctk.CTkFrame(scroll, fg_color="transparent")
        mid_row.grid(row=2, column=0, sticky="ew", padx=16, pady=(0, 16))
        mid_row.columnconfigure((0, 1), weight=1)

        tech_card = ctk.CTkFrame(mid_row, fg_color=P["card"], corner_radius=14,
                                 border_width=1, border_color=P["border"])
        tech_card.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        ctk.CTkLabel(tech_card, text="🛠  Technology Stack",
                     font=ctk.CTkFont("Helvetica", 13, weight="bold"),
                     text_color=P["accent"]).pack(anchor="w", padx=16, pady=(14, 8))
        ctk.CTkFrame(tech_card, fg_color=P["border"], height=1).pack(fill="x", padx=16, pady=(0, 10))
        for icon, name, desc in [
            ("🐍", "Python 3",        "Core language"),
            ("🖥", "CustomTkinter",   "Modern UI framework"),
            ("🌐", "Requests",        "HTTP requests"),
            ("🔍", "BeautifulSoup4",  "HTML parsing"),
            ("📈", "Matplotlib",      "Charts & visualizations"),
            ("📊", "openpyxl",        "Excel file generation"),
            ("⚡", "Threading",       "Non-blocking scraping"),
        ]:
            row = ctk.CTkFrame(tech_card, fg_color="transparent")
            row.pack(fill="x", padx=16, pady=3)
            ctk.CTkLabel(row, text=f"{icon}  {name}",
                         font=ctk.CTkFont("Helvetica", 11, weight="bold"),
                         text_color=P["text2"], width=160, anchor="w").pack(side="left")
            ctk.CTkLabel(row, text=desc,
                         font=ctk.CTkFont("Helvetica", 10),
                         text_color=P["text3"]).pack(side="left")
        ctk.CTkFrame(tech_card, fg_color="transparent", height=12).pack()

        cred_card = ctk.CTkFrame(mid_row, fg_color=P["card"], corner_radius=14,
                                 border_width=1, border_color=P["border"])
        cred_card.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        ctk.CTkLabel(cred_card, text="👥  Credits",
                     font=ctk.CTkFont("Helvetica", 13, weight="bold"),
                     text_color=P["accent"]).pack(anchor="w", padx=16, pady=(14, 8))
        ctk.CTkFrame(cred_card, fg_color=P["border"], height=1).pack(fill="x", padx=16, pady=(0, 10))
        for icon, label, value in [
            ("📋", "Project",      "SkillCraft Technology — Task 04"),
            ("🎯", "Target Site",  "books.toscrape.com"),
            ("🔗", "UI Library",   "CustomTkinter by Tom Schimansky"),
            ("📦", "HTTP",         "Requests by Kenneth Reitz"),
            ("🔍", "HTML",         "BeautifulSoup4 + lxml"),
            ("📊", "Charts",       "Matplotlib"),
            ("📑", "Excel",        "openpyxl"),
        ]:
            row = ctk.CTkFrame(cred_card, fg_color="transparent")
            row.pack(fill="x", padx=16, pady=3)
            ctk.CTkLabel(row, text=f"{icon}  {label}",
                         font=ctk.CTkFont("Helvetica", 11, weight="bold"),
                         text_color=P["text2"], width=120, anchor="w").pack(side="left")
            ctk.CTkLabel(row, text=value,
                         font=ctk.CTkFont("Helvetica", 10),
                         text_color=P["text3"]).pack(side="left")
        ctk.CTkFrame(cred_card, fg_color="transparent", height=12).pack()

        # Data sources
        src_card = ctk.CTkFrame(scroll, fg_color=P["card"], corner_radius=14,
                                border_width=1, border_color=P["border"])
        src_card.grid(row=3, column=0, sticky="ew", padx=16, pady=(0, 16))
        ctk.CTkLabel(src_card, text="🌐  Supported Data Sources & Practice URLs",
                     font=ctk.CTkFont("Helvetica", 13, weight="bold"),
                     text_color=P["accent"]).pack(anchor="w", padx=16, pady=(14, 6))
        ctk.CTkFrame(src_card, fg_color=P["border"], height=1).pack(fill="x", padx=16, pady=(0, 10))
        for name, url in PRESET_SOURCES.items():
            row = ctk.CTkFrame(src_card, fg_color=P["card_alt"], corner_radius=8)
            row.pack(fill="x", padx=16, pady=3)
            ctk.CTkLabel(row, text=name,
                         font=ctk.CTkFont("Helvetica", 11, weight="bold"),
                         text_color=P["text2"], width=280, anchor="w").pack(side="left", padx=10, pady=8)
            ctk.CTkLabel(row, text=url,
                         font=ctk.CTkFont("Helvetica", 10),
                         text_color=P["text3"], anchor="w").pack(side="left", padx=4)
        ctk.CTkFrame(src_card, fg_color="transparent", height=8).pack()

        # Disclaimer
        disc = ctk.CTkFrame(scroll, fg_color="#FFF8E1", corner_radius=14,
                            border_width=1, border_color="#FFE082")
        disc.grid(row=4, column=0, sticky="ew", padx=16, pady=(0, 16))
        ctk.CTkLabel(disc, text="⚠  Disclaimer",
                     font=ctk.CTkFont("Helvetica", 12, weight="bold"),
                     text_color="#F57F17").pack(anchor="w", padx=16, pady=(12, 4))
        ctk.CTkLabel(disc,
                     text="This tool is built for educational purposes using free scraping practice websites.\n"
                          "Always respect a website's Terms of Service and robots.txt before scraping any site.\n"
                          "books.toscrape.com is a safe, legal sandbox specifically designed for practising web scraping.",
                     font=ctk.CTkFont("Helvetica", 10),
                     text_color="#795548", justify="left", anchor="w"
                     ).pack(anchor="w", padx=16, pady=(0, 12))

    # ══════════════════════════════════════════════════════
    #  STATUS BAR
    # ══════════════════════════════════════════════════════
    def _build_statusbar(self):
        bar = ctk.CTkFrame(self, fg_color=P["card"], corner_radius=0,
                           height=40, border_width=1, border_color=P["border"])
        bar.pack(fill="x", side="bottom")
        bar.pack_propagate(False)

        sw = ctk.CTkFrame(bar, fg_color="transparent")
        sw.pack(side="left", padx=16)
        self.status_dot = ctk.CTkLabel(sw, text="●",
                                       font=ctk.CTkFont("Helvetica", 14),
                                       text_color=P["accent2"])
        self.status_dot.pack(side="left")
        ctk.CTkLabel(sw, text=" Status: ",
                     font=ctk.CTkFont("Helvetica", 10),
                     text_color=P["text3"]).pack(side="left")
        self.status_lbl = ctk.CTkLabel(sw, text="Ready",
                                       font=ctk.CTkFont("Helvetica", 10, weight="bold"),
                                       text_color=P["text"])
        self.status_lbl.pack(side="left")

        self.time_lbl = ctk.CTkLabel(bar, text="",
                                      font=ctk.CTkFont("Helvetica", 10),
                                      text_color=P["text3"])
        self.time_lbl.pack(side="left", padx=24)
        self._update_clock()

        self.saved_lbl = ctk.CTkLabel(bar, text="",
                                       font=ctk.CTkFont("Helvetica", 10),
                                       text_color=P["text3"])
        self.saved_lbl.pack(side="left", padx=12)

        rb = ctk.CTkFrame(bar, fg_color="transparent")
        rb.pack(side="right", padx=12)
        ctk.CTkButton(rb, text="⬇ Export CSV", width=110, height=30,
                      font=ctk.CTkFont("Helvetica", 10, weight="bold"),
                      fg_color=P["accent"], hover_color="#1558B0",
                      text_color="white", corner_radius=8,
                      command=self._export_csv).pack(side="right", padx=(4, 0))
        ctk.CTkButton(rb, text="📄 PDF Report", width=100, height=30,
                      font=ctk.CTkFont("Helvetica", 10, weight="bold"),
                      fg_color="#C62828", hover_color="#961A1A",
                      text_color="white", corner_radius=8,
                      command=self._export_pdf).pack(side="right", padx=(4, 0))
        ctk.CTkButton(rb, text="📊 Excel", width=80, height=30,
                      font=ctk.CTkFont("Helvetica", 10, weight="bold"),
                      fg_color="#217346", hover_color="#185c37",
                      text_color="white", corner_radius=8,
                      command=self._export_excel).pack(side="right", padx=(4, 0))
        ctk.CTkButton(rb, text="📂 Folder", width=80, height=30,
                      font=ctk.CTkFont("Helvetica", 10),
                      fg_color=P["card_alt"], hover_color=P["border"],
                      text_color=P["text2"], corner_radius=8,
                      border_width=1, border_color=P["border2"],
                      command=self._open_folder).pack(side="right")

    def _update_clock(self):
        self.time_lbl.configure(text="⏱  " + datetime.now().strftime("%I:%M:%S %p"))
        self.after(1000, self._update_clock)

    # ══════════════════════════════════════════════════════
    #  PIE CHART (Scraper page — Rating Distribution)
    # ══════════════════════════════════════════════════════
    def _draw_empty_pie(self):
        fig = Figure(figsize=(3.8, 2.4), dpi=88)
        ax  = fig.add_subplot(111)
        fig.patch.set_facecolor(P["card"])
        ax.set_facecolor(P["card"])
        ax.pie([1], colors=[P["border"]], startangle=90,
               wedgeprops={"width": 0.50, "linewidth": 0})
        ax.text(0, 0, "No\nData", ha="center", va="center",
                fontsize=9, color=P["text3"])
        fig.subplots_adjust(left=0.02, right=0.98, top=0.98, bottom=0.02)
        self._embed_pie(fig)

    def _draw_pie(self):
        if not self._ratings:
            return
        rc    = Counter(self._ratings)
        total = len(self._ratings)
        fig   = Figure(figsize=(3.8, 2.4), dpi=88)
        ax    = fig.add_subplot(111)
        fig.patch.set_facecolor(P["card"])
        ax.set_facecolor(P["card"])
        labels, sizes, colors = [], [], []
        for s, c in [(5, P["pie1"]), (4, P["pie2"]), (3, P["pie3"]),
                     (2, P["pie4"]), (1, P["pie5"])]:
            v = rc.get(s, 0)
            if v:
                labels.append(f"{s}★ ({v})")
                sizes.append(v)
                colors.append(c)

        def _autopct(pct):
            return f"{pct:.0f}%" if pct >= 8 else ""

        _, _, autotexts = ax.pie(
            sizes, colors=colors, startangle=90,
            wedgeprops={"width": 0.50, "linewidth": 1.5, "edgecolor": P["card"]},
            autopct=_autopct, pctdistance=0.76)
        for at in autotexts:
            at.set_fontsize(7)
            at.set_color("white")
            at.set_fontweight("bold")
        ax.text(0, 0, f"{total}", ha="center", va="center",
                fontsize=13, color=P["accent"], fontweight="bold")
        # Legend placed inside the right side — reserve room via subplots_adjust
        ax.legend(handles=[mpatches.Patch(color=c, label=l)
                            for l, c in zip(labels, colors)],
                  loc="center left", bbox_to_anchor=(1.02, 0.5),
                  fontsize=7, frameon=False, labelcolor=P["text2"])
        fig.subplots_adjust(left=0.02, right=0.72, top=0.98, bottom=0.02)
        self._embed_pie(fig)

    def _embed_pie(self, fig):
        for w in self.pie_frame.winfo_children():
            w.destroy()
        if self._pie_cv:
            try:
                self._pie_cv.get_tk_widget().destroy()
            except Exception:
                pass
        self.pie_frame.columnconfigure(0, weight=1)
        self.pie_frame.rowconfigure(0, weight=1)
        cv = FigureCanvasTkAgg(fig, master=self.pie_frame)
        cv.draw()
        cv.get_tk_widget().grid(row=0, column=0, sticky="nsew")
        self._pie_cv = cv

    # ══════════════════════════════════════════════════════
    #  SCRAPING LOGIC
    # ══════════════════════════════════════════════════════
    def _start(self):
        self._stop     = False
        self._products = []
        self._prices   = []
        self._ratings  = []
        self._t_start  = time.time()

        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")
        for row in self.tree.get_children():
            self.tree.delete(row)
        self.tbl_title.configure(text="  Scraped Products (0)")
        for lv in [self.sv_prod, self.sv_rate, self.sv_price, self.sv_recs]:
            lv.configure(text="0")
        for nm, pr, st in self._top_rows:
            nm.configure(text="—"); pr.configure(text=""); st.configure(text="")
        self._draw_empty_pie()

        self.btn_start.configure(state="disabled")
        self.btn_stop.configure(state="normal")
        self.btn_export.configure(state="disabled")
        self.status_lbl.configure(text="Scraping...")
        self.status_dot.configure(text_color=P["accent3"])

        start_url = self._src_url_var.get().strip() or START_URL
        max_p     = self.pages_var.get()
        min_r     = RATING_OPTIONS.index(self.rating_var.get()) + 1
        raw_pr    = self.max_price.get().strip()
        try:
            max_pr = float(raw_pr) if raw_pr else 0
        except ValueError:
            max_pr = 0

        threading.Thread(
            target=scrape_universal,
            args=(start_url, max_p, min_r, max_pr,
                  self._cb, self._done, lambda: self._stop),
            daemon=True,
        ).start()

    def _do_stop(self):
        self._stop = True
        self.btn_stop.configure(state="disabled")
        self.status_lbl.configure(text="Stopping...")

    def _clear_all(self):
        self._stop     = True
        self._products = []
        self._prices   = []
        self._ratings  = []
        if hasattr(self, "log"):
            self.log.configure(state="normal")
            self.log.delete("1.0", "end")
            self.log.configure(state="disabled")
        if hasattr(self, "tree"):
            for row in self.tree.get_children():
                self.tree.delete(row)
            self.tbl_title.configure(text="  Scraped Products (0)")
            for lv in [self.sv_prod, self.sv_rate, self.sv_price, self.sv_recs]:
                lv.configure(text="0")
            for nm, pr, st in self._top_rows:
                nm.configure(text="—"); pr.configure(text=""); st.configure(text="")
            self._draw_empty_pie()
            self.btn_start.configure(state="normal")
            self.btn_stop.configure(state="disabled")
            self.btn_export.configure(state="disabled")
        self.status_lbl.configure(text="Ready")
        self.status_dot.configure(text_color=P["text3"])

    def _clear_log(self):
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

    def _cb(self, kind, data):
        self.after(0, self._safe_cb, kind, data)

    def _safe_cb(self, kind, data):
        ts = f"[{datetime.now().strftime('%H:%M:%S')}]  "
        tag_map = {
            "log_info": "info", "log_page": "page",
            "log_found": "found", "log_done": "done", "log_warn": "warn",
        }
        if kind in tag_map:
            self.log.configure(state="normal")
            self.log.insert("end", ts, "ts")
            self.log.insert("end", str(data) + "\n", tag_map[kind])
            self.log.see("end")
            self.log.configure(state="disabled")
        elif kind == "product":
            p = {
                "Name":       data["name"],
                "Price_GBP":  f"{data['price']:.2f}",
                "Rating":     str(data["rating"]),
                "Stars_Count":str(data["rating"]),
                "Category":   data.get("category", ""),
                "Scraped":    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
            self._products.append(p)
            self._prices.append(data["price"])
            self._ratings.append(data["rating"])

            cnt  = len(self._products)
            avg  = sum(self._prices) / cnt
            avgr = sum(self._ratings) / cnt
            r    = data["rating"]

            self.sv_prod.configure(text=str(cnt))
            self.sv_rate.configure(text=f"{avgr:.2f}")
            self.sv_price.configure(text=f"£{avg:.2f}")
            self.sv_recs.configure(text=str(cnt))
            self.tbl_title.configure(text=f"  Scraped Products ({cnt})")

            tag_p = "odd" if cnt % 2 == 1 else "even"
            self.tree.insert("", "end",
                values=(cnt, data["name"], f"£{data['price']:.2f}",
                        r, star_str_unicode(r)),
                tags=(tag_p, f"star{r}"))
            children = self.tree.get_children()
            if children:
                self.tree.see(children[-1])
            self._refresh_top_rated()

    def _done(self, products):
        self.after(0, self._finish)

    def _finish(self):
        n = len(self._products)
        self.btn_start.configure(state="normal")
        self.btn_stop.configure(state="disabled")
        if n:
            self.btn_export.configure(state="normal")
        self.status_lbl.configure(text="Completed")
        self.status_dot.configure(text_color=P["accent2"])
        self._draw_pie()
        self.saved_lbl.configure(
            text=f"📅 Last saved: {datetime.now().strftime('%d-%m-%Y %I:%M %p')}")

    def _refresh_top_rated(self):
        top5 = sorted(self._products,
                      key=lambda x: (int(x["Rating"]), float(x["Price_GBP"])),
                      reverse=True)[:5]
        for i, (nm, pr, st) in enumerate(self._top_rows):
            if i < len(top5):
                p = top5[i]
                r = int(p["Rating"])
                nm.configure(
                    text=p["Name"][:28] + ("…" if len(p["Name"]) > 28 else ""),
                    text_color=P["text"])
                pr.configure(text=f"£{p['Price_GBP']}")
                st.configure(text=star_str_unicode(r))
            else:
                nm.configure(text="—", text_color=P["text3"])
                pr.configure(text="")
                st.configure(text="")

    # ══════════════════════════════════════════════════════
    #  EXPORT / FOLDER
    # ══════════════════════════════════════════════════════
    def _export_csv(self):
        if not self._products:
            messagebox.showinfo("No Data", "Run a scrape first.")
            return
        init_dir = (self._s_exp_dir.get()
                    if hasattr(self, "_s_exp_dir") else os.path.expanduser("~"))
        path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV files", "*.csv")],
            initialdir=init_dir,
            initialfile=f"products_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv")
        if not path:
            return
        with open(path, "w", newline="", encoding="utf-8") as f:
            w = csv.DictWriter(
                f, fieldnames=["Name", "Price_GBP", "Rating",
                               "Stars_Count", "Category", "Scraped"])
            w.writeheader()
            w.writerows(self._products)
        self.saved_lbl.configure(
            text=f"📅 Last saved: {datetime.now().strftime('%d-%m-%Y %I:%M %p')}")
        messagebox.showinfo("✅ Saved", f"{len(self._products)} rows → {path}")

    def _open_folder(self):
        path = (self._s_exp_dir.get()
                if hasattr(self, "_s_exp_dir") else os.path.expanduser("~"))
        try:
            if platform.system() == "Windows":
                os.startfile(path)
            elif platform.system() == "Darwin":
                subprocess.call(["open", path])
            else:
                subprocess.call(["xdg-open", path])
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def on_closing(self):
        self._stop = True
        self.after(200, self.destroy)


# ══════════════════════════════════════════════════════════
if __name__ == "__main__":
    app = ScraperApp()
    app.protocol("WM_DELETE_WINDOW", app.on_closing)
    app.mainloop()
