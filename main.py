"""
Install : pip install selenium pandas openpyxl
Jalankan: python tiktokshop_scraper_v2.py
"""

import json
import re
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import urlparse

import pandas as pd
from selenium import webdriver
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

# ------------------------------------------------------------- KONFIGURASI

PRODUCT_LINK_SELECTOR = 'a[href*="/pdp/"], a[href*="/view/product/"]'

OUTPUT_DIR = Path("hasil_scraping")
CSV_SEPARATOR = ";"          # ";" untuk Excel Indonesia, "," untuk Google Sheets

LOAD_TIMEOUT = 20
SCROLL_PAUSE = 2.0
MAX_IDLE_ROUNDS = 3

DEBUG_MODE = True            # simpan kartu mentah + page source ke folder hasil
DEBUG_CARD_COUNT = 5         # jumlah kartu yang disimpan lengkap dengan HTML
ESTIMASI_HARGA_NORMAL = True # hitung harga normal dari persen diskon bila tidak ada harga coret

HEADER_NAMES = {
    "product_id": "Product ID",
    "judul": "Nama Produk",
    "harga": "Harga Normal",
    "harga_diskon": "Harga Diskon",
    "terjual": "Terjual",
    "terjual_angka": "Terjual (Angka)",
    "toko": "Nama Toko",
    "rating": "Rating",
    "url": "URL Produk",
}
COLUMN_ORDER = list(HEADER_NAMES.keys())
CHECK_COLUMNS = ["judul", "harga", "harga_diskon", "terjual", "toko", "rating"]
REQUIRED_FIELDS = ["judul", "harga", "terjual", "rating"]

stats = {"ditemukan": 0, "berhasil": 0, "gagal": 0, "duplikat": 0}


# ------------------------------------------------------------ FOLDER OUTPUT

def create_output_folder():
    """Folder baru per scraping: nomor_YYYY-MM-DD_HH-MM-SS"""
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    numbers = []
    for folder in OUTPUT_DIR.iterdir():
        match = re.match(r"^(\d+)_", folder.name)
        if folder.is_dir() and match:
            numbers.append(int(match.group(1)))

    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    folder = OUTPUT_DIR / f"{max(numbers, default=0) + 1}_{timestamp}"
    folder.mkdir(parents=True, exist_ok=False)

    print(f"\nFolder scraping dibuat: {folder}")
    return folder


# ------------------------------------------------------------- INISIALISASI

def init_driver():
    options = webdriver.ChromeOptions()
    options.add_argument("--start-maximized")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--lang=id-ID")
    return webdriver.Chrome(options=options)


# -------------------------------------------------------------- BUKA TOKO

def open_store(driver, url):
    """Buka halaman toko dan tunggu produk muncul."""
    driver.get(url)

    for attempt in range(2):
        try:
            WebDriverWait(driver, LOAD_TIMEOUT).until(
                EC.presence_of_element_located(
                    (By.CSS_SELECTOR, PRODUCT_LINK_SELECTOR)
                )
            )
            return True
        except TimeoutException:
            if attempt == 0:
                input(
                    "Produk belum muncul. Jika ada captcha/login, selesaikan "
                    "di browser lalu tekan Enter..."
                )
    return False


# ------------------------------------------------------------- NAMA TOKO

GENERIC_STORE_NAMES = {"", "tiktok shop", "tiktok", "shop", "tiktokshop"}
STORE_KEYS = ("shop_name", "shopName", "seller_name", "sellerName",
              "store_name", "storeName")

STORE_DOM_JS = """
const sels = [
  '[data-e2e*="shop-name" i]', '[data-e2e*="seller-name" i]',
  '[data-e2e*="store-name" i]', '[class*="shop-name" i]',
  '[class*="store-name" i]', '[class*="seller-name" i]',
  '[class*="shopname" i]', 'h1'
];
for (const s of sels) {
  try {
    const el = document.querySelector(s);
    if (el && el.innerText && el.innerText.trim())
      return el.innerText.trim().split('\\n')[0];
  } catch (e) {}
}
return '';
"""

META_JS = """
const m = document.querySelector('meta[property="og:title"]')
       || document.querySelector('meta[name="title"]');
return (m && m.content) || document.title || '';
"""


def clean_store_name(name):
    name = (name or "").strip()
    name = re.sub(r"\s*[|\-–—]\s*(TikTok\s*Shop|TikTok).*$", "", name, flags=re.I)
    name = name.strip()
    if name.lower() in GENERIC_STORE_NAMES or len(name) > 80:
        return ""
    return name


def load_state_json(driver):
    """Ambil JSON yang tertanam di halaman (jika ada)."""
    states = []
    for sid in ("__UNIVERSAL_DATA_FOR_REHYDRATION__", "SIGI_STATE", "__NEXT_DATA__"):
        try:
            raw = driver.execute_script(
                "var e=document.getElementById(arguments[0]);"
                "return e ? e.textContent : '';", sid
            )
            if raw:
                states.append(json.loads(raw))
        except Exception:
            continue
    return states


def walk_dicts(obj):
    """Telusuri semua dict di dalam struktur JSON (tanpa rekursi)."""
    stack = [obj]
    while stack:
        cur = stack.pop()
        if isinstance(cur, dict):
            yield cur
            stack.extend(cur.values())
        elif isinstance(cur, list):
            stack.extend(cur)


def find_store_in_json(states):
    for state in states:
        for d in walk_dicts(state):
            for key in STORE_KEYS:
                value = d.get(key)
                if isinstance(value, str) and clean_store_name(value):
                    return clean_store_name(value)
    return ""


def get_store_name(driver, store_url):
    """Nama toko: JSON halaman -> elemen DOM -> meta/title -> URL."""
    name = find_store_in_json(load_state_json(driver))

    if not name:
        try:
            name = clean_store_name(driver.execute_script(STORE_DOM_JS))
        except Exception:
            name = ""

    if not name:
        try:
            name = clean_store_name(driver.execute_script(META_JS))
        except Exception:
            name = ""

    if not name:
        parts = [p for p in urlparse(store_url).path.split("/") if p]
        if "store" in parts and parts.index("store") + 1 < len(parts):
            slug = parts[parts.index("store") + 1]
            if not slug.isdigit():
                name = slug.replace("-", " ").title()

    return name or "Toko TikTok Shop"


# --------------------------------------------------------- PARSER TEKS

def get_product_id(href):
    ids = re.findall(r"\d{8,}", urlparse(href or "").path)
    return ids[-1] if ids else None


def to_int_price(raw):
    raw = raw.strip().rstrip(".,")
    m = re.fullmatch(r"(.*\d[.,]\d{3})[.,]\d{1,2}", raw)   # 15.000,00 -> 15.000
    if m:
        raw = m.group(1)
    digits = re.sub(r"\D", "", raw)
    return int(digits) if digits else None


def extract_prices(text):
    """Semua harga 'Rp ...' dalam teks, sesuai urutan kemunculan."""
    values = []
    for m in re.finditer(r"Rp\s?(\d[\d.,]*)", text or "", re.I):
        value = to_int_price(m.group(1))
        if value:
            values.append(value)
    return values


def get_product_prices(struck_texts, text):
    """Return (harga_normal, harga_diskon)."""
    all_prices = extract_prices(text)
    if not all_prices:
        return None, None

    # 1) Harga coret terdeteksi lewat CSS line-through
    struck_values = [v for t in struck_texts for v in extract_prices(t)]
    if struck_values:
        normal = max(struck_values)
        lower = [p for p in all_prices if p < normal]
        return normal, (lower[0] if lower else None)

    # 2) Rentang harga "Rp10.000 - Rp20.000": tidak ada diskon
    if re.search(r"Rp\s?\d[\d.,]*\s*[-–—~]\s*Rp\s?\d", text, re.I):
        return min(all_prices), None

    uniq = list(dict.fromkeys(all_prices))
    pct_line = re.search(r"(?m)^\s*-?\s?(\d{1,2})\s?%(?:\s?off)?\s*$", text, re.I)
    has_pct = bool(pct_line) or re.search(r"-\s?\d{1,2}\s?%", text)

    # 3) Dua harga + badge persen: harga tertinggi = normal
    if len(uniq) >= 2 and has_pct:
        return max(uniq), min(uniq)

    # 4) Satu harga + badge persen: harga itu adalah harga diskon
    if len(uniq) == 1 and pct_line:
        pct = int(pct_line.group(1))
        if 0 < pct < 90 and ESTIMASI_HARGA_NORMAL:
            return int(round(uniq[0] * 100 / (100 - pct), -2)), uniq[0]
        return None, uniq[0]

    return uniq[0], None


_UNIT = r"(?:rb|ribu|jt|juta|k|m)?"
_NUM = r"\d[\d.,]*[ ]?" + _UNIT + r"\+?"
SOLD_PATTERNS = [
    re.compile(r"(?<![\d.,])(" + _NUM + r")[ ]*(?:terjual|sold)\b", re.I),
    re.compile(r"\b(?:terjual|sold)[ ]*:?[ ]*(" + _NUM + r")", re.I),
]


def sold_to_number(raw):
    s = raw.lower().replace(" ", "").rstrip("+")
    m = re.fullmatch(r"([\d.,]+)(rb|ribu|jt|juta|k|m)?", s)
    if not m:
        return None
    num, unit = m.groups()
    if unit:
        mult = 1_000 if unit in ("rb", "ribu", "k") else 1_000_000
        try:
            return int(round(float(num.replace(",", ".")) * mult))
        except ValueError:
            return None
    digits = re.sub(r"\D", "", num)
    return int(digits) if digits else None


def extract_sold(text):
    for pattern in SOLD_PATTERNS:
        m = pattern.search(text or "")
        if m:
            raw = m.group(1).strip()
            return raw, sold_to_number(raw)
    return "", None


def norm_rating(value):
    try:
        number = float(str(value).replace(",", "."))
    except ValueError:
        return ""
    return f"{number:.1f}" if 0 < number <= 5 else ""


def extract_rating(text, aria=""):
    # a) bintang diikuti angka: "★ 4.8"
    m = re.search(r"[★⭐]\s*([1-5](?:[.,]\d)?)(?!\d)", text or "")
    # b) angka desimal yang berdiri sendiri / diikuti bintang, "(", "/5", "|", "·"
    if not m:
        m = re.search(
            r"(?m)(?<![\d.,])([1-5][.,]\d)(?=\s*(?:[★⭐]|/\s*5|\(|[|·•]|$))",
            text or "",
        )
    # c) label aksesibilitas: "rating 4.8"
    if not m:
        m = re.search(r"(?:rating|peringkat|bintang)\D{0,12}([1-5](?:[.,]\d)?)",
                      f"{aria} {text}", re.I)
    return norm_rating(m.group(1)) if m else ""


NOISE_RE = re.compile(
    r"(terlaris|gratis ongkir|cod|flash sale|promo|diskon|sale|baru|mall|star|"
    r"iklan|ad|best ?seller|bayar di tempat|ongkir.*|voucher.*|cashback.*|"
    r"rekomendasi|lihat.*|terbaru)",
    re.I,
)


def is_noise_line(line):
    line = line.strip()
    if len(line) < 4:
        return True
    if re.search(r"Rp\s?\d", line, re.I):
        return True
    if re.search(r"\b(terjual|sold)\b", line, re.I):
        return True
    if re.fullmatch(r"-?\d{1,3}\s?%(\s?off)?", line, re.I):
        return True
    if re.fullmatch(r"[\d.,\s()★⭐·|•+/]*(?:rb|ribu|jt|juta|k|m)?[\d.,\s()★⭐·|•+/]*", line, re.I):
        return True
    return bool(NOISE_RE.fullmatch(line))


def extract_title(lines, alt="", aria=""):
    candidates = [ln for ln in lines if not is_noise_line(ln)]
    title = max(candidates, key=len) if candidates else ""
    for extra in (alt, aria):
        extra = (extra or "").strip()
        if len(extra) > 8 and not is_noise_line(extra):
            if not title or title in extra or extra in title:
                title = max([title, extra], key=len)
    return title


# ------------------------------------------------------ PEMBACA KARTU (JS)

# Mengambil setiap kartu produk beserta teks, alt gambar, dan teks yang
# dicoret (dideteksi dari CSS asli, jadi tidak tergantung nama class).
READ_CARDS_JS = """
const sel = arguments[0], htmlCount = arguments[1];
const norm = h => (h || '').split('?')[0];
const out = [], done = new Set();
document.querySelectorAll(sel).forEach(a => {
  let node = a;
  for (let i = 0; i < 8; i++) {
    const p = node.parentElement;
    if (!p || p === document.body) break;
    const hrefs = new Set(Array.from(p.querySelectorAll(sel)).map(x => norm(x.href)));
    if (hrefs.size > 1) break;
    node = p;
  }
  if (done.has(node)) return;
  done.add(node);
  const struck = [];
  node.querySelectorAll('*').forEach(el => {
    const t = (el.innerText || '').trim();
    if (!t || t.length > 40 || !/Rp/i.test(t)) return;
    const cs = getComputedStyle(el);
    const d = cs.textDecorationLine || cs.textDecoration || '';
    if (d.indexOf('line-through') >= 0) struck.push(t);
  });
  const img = node.querySelector('img[alt]');
  out.push({
    href: a.href,
    text: node.innerText || '',
    alt: img ? img.alt : '',
    aria: a.getAttribute('aria-label') || a.getAttribute('title') || '',
    struck: struck,
    html: out.length < htmlCount ? node.outerHTML.slice(0, 4000) : ''
  });
});
return out;
"""

LOAD_MORE_JS = """
const words = ['lihat lebih banyak', 'muat lebih banyak', 'lihat lainnya',
               'load more', 'view more', 'see more'];
const btn = Array.from(document.querySelectorAll('button, [role=button]'))
  .find(b => words.includes((b.innerText || '').trim().toLowerCase()));
if (btn) { btn.click(); return true; }
return false;
"""


def read_cards(driver, html_count=0):
    return driver.execute_script(READ_CARDS_JS, PRODUCT_LINK_SELECTOR, html_count)


def parse_card(card):
    """Ubah satu kartu mentah menjadi baris data. None jika tanpa Product ID."""
    product_id = get_product_id(card.get("href"))
    if not product_id:
        return None

    text = (card.get("text") or "").strip()
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    aria = card.get("aria") or ""

    harga, harga_diskon = get_product_prices(card.get("struck") or [], text)
    terjual, terjual_angka = extract_sold(text)

    return {
        "product_id": product_id,
        "judul": extract_title(lines, card.get("alt"), aria),
        "harga": harga,
        "harga_diskon": harga_diskon,
        "terjual": terjual,
        "terjual_angka": terjual_angka,
        "rating": extract_rating(text, aria),
        "url": (card.get("href") or "").split("?")[0],
    }


def fill_missing(old, new):
    """Isi field kosong di baris lama dengan data baru (tanpa menimpa)."""
    for key, value in new.items():
        if old.get(key) in (None, "") and value not in (None, ""):
            old[key] = value


def is_incomplete(row):
    return any(row.get(f) in (None, "") for f in REQUIRED_FIELDS)


# ------------------------------------------------------ SCROLL + SCRAPING

def scroll_page(driver):
    """Scroll bertahap agar kartu/gambar lazy-load ikut termuat."""
    pos = driver.execute_script("return window.pageYOffset")
    height = driver.execute_script("return document.body.scrollHeight")
    steps = 0
    while pos < height and steps < 30:
        pos += 700
        driver.execute_script("window.scrollTo(0, arguments[0]);", pos)
        time.sleep(0.35)
        height = driver.execute_script("return document.body.scrollHeight")
        steps += 1
    driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")


def scrape_store(driver, store_name):
    """Loop: baca kartu -> ambil data -> scroll -> ada produk baru?"""
    products = {}
    failed_hrefs = set()
    debug_cards = []
    idle_rounds = 0
    first_round = True

    while idle_rounds < MAX_IDLE_ROUNDS:
        cards = read_cards(driver, DEBUG_CARD_COUNT if first_round else 0)
        if first_round and DEBUG_MODE:
            debug_cards = cards[:DEBUG_CARD_COUNT]
        first_round = False

        before = len(products)
        incomplete_before = sum(is_incomplete(r) for r in products.values())
        snapshot_ids = set()

        for card in cards:
            row = parse_card(card)
            if row is None:
                failed_hrefs.add(card.get("href"))
                continue

            pid = row["product_id"]
            if pid in snapshot_ids:           # produk sama muncul 2x di halaman
                stats["duplikat"] += 1
                continue
            snapshot_ids.add(pid)

            if pid in products:               # sudah ada: lengkapi field kosong
                fill_missing(products[pid], row)
                continue

            row["toko"] = store_name
            products[pid] = row

        incomplete_after = sum(is_incomplete(r) for r in products.values())
        print(f"Produk terkumpul: {len(products)} "
              f"(belum lengkap: {incomplete_after})")

        progress = len(products) > before or incomplete_after < incomplete_before
        idle_rounds = 0 if progress else idle_rounds + 1

        scroll_page(driver)
        try:
            driver.execute_script(LOAD_MORE_JS)
        except Exception:
            pass
        time.sleep(SCROLL_PAUSE)

    stats["gagal"] += len(failed_hrefs)
    return list(products.values()), debug_cards


# ------------------------------------------------- FALLBACK DATA JSON HALAMAN

ID_KEYS = ("product_id", "productId", "item_id", "itemId")
TITLE_KEYS = ("title", "product_name", "productName", "name")
SALE_KEYS = ("sale_price", "salePrice", "real_price", "price", "min_price")
ORIGIN_KEYS = ("origin_price", "original_price", "originPrice", "market_price",
               "marketPrice", "strikethrough_price")
SOLD_KEYS = ("sold_count", "soldCount", "sold", "sales_count")
RATING_KEYS = ("rating", "product_rating", "avg_rating", "rating_score",
               "review_rating")


def json_price(value):
    """Hanya terima harga berformat teks ('Rp15.000') agar tidak salah satuan."""
    if isinstance(value, str):
        prices = extract_prices(value)
        return prices[0] if prices else None
    if isinstance(value, dict):
        for sub in value.values():
            result = json_price(sub)
            if result:
                return result
    return None


def first_value(d, keys):
    for key in keys:
        if d.get(key) not in (None, "", {}):
            return d[key]
    return None


def collect_json_products(driver):
    found = {}
    for state in load_state_json(driver):
        for d in walk_dicts(state):
            pid = None
            for key in ID_KEYS:
                if re.fullmatch(r"\d{8,}", str(d.get(key, ""))):
                    pid = str(d[key])
                    break
            title = first_value(d, TITLE_KEYS)
            if not pid or not isinstance(title, str) or len(title) < 5:
                continue

            sale = json_price(first_value(d, SALE_KEYS))
            origin = json_price(first_value(d, ORIGIN_KEYS))
            sold_raw = first_value(d, SOLD_KEYS)
            rating_raw = first_value(d, RATING_KEYS)

            row = {"judul": title.strip()}
            if origin and sale and sale < origin:
                row["harga"], row["harga_diskon"] = origin, sale
            elif sale or origin:
                row["harga"] = sale or origin
            if sold_raw not in (None, ""):
                if isinstance(sold_raw, (int, float)):
                    row["terjual"], row["terjual_angka"] = str(int(sold_raw)), int(sold_raw)
                else:
                    row["terjual"] = str(sold_raw)
                    row["terjual_angka"] = sold_to_number(str(sold_raw))
            if rating_raw not in (None, ""):
                row["rating"] = norm_rating(rating_raw)
            found.setdefault(pid, {}).update(row)
    return found


def enrich_from_json(rows, driver):
    """Lengkapi kolom kosong dari JSON halaman (tanpa menimpa data yang ada)."""
    try:
        json_map = collect_json_products(driver)
    except Exception:
        json_map = {}
    filled = 0
    for row in rows:
        extra = json_map.get(row["product_id"])
        if extra and is_incomplete(row):
            fill_missing(row, extra)
            filled += 1
    if json_map:
        print(f"Data JSON halaman dipakai untuk melengkapi {filled} produk.")


# ----------------------------------------------------------- DEBUG & SIMPAN

def save_debug(driver, debug_cards, output_folder):
    debug_dir = output_folder / "debug"
    debug_dir.mkdir(exist_ok=True)

    with open(debug_dir / "kartu_mentah.txt", "w", encoding="utf-8") as f:
        for i, card in enumerate(debug_cards, start=1):
            f.write(f"===== KARTU {i} =====\n")
            f.write(f"href  : {card.get('href')}\n")
            f.write(f"alt   : {card.get('alt')}\n")
            f.write(f"aria  : {card.get('aria')}\n")
            f.write(f"coret : {card.get('struck')}\n")
            f.write(f"--- innerText ---\n{card.get('text')}\n")
            f.write(f"--- HTML ---\n{card.get('html')}\n\n")

    with open(debug_dir / "halaman.html", "w", encoding="utf-8") as f:
        f.write(driver.page_source)

    print(f"Debug disimpan di: {debug_dir}")


def clean_and_save(rows, output_folder):
    df = pd.DataFrame(rows)
    if df.empty:
        print("Tidak ada data produk untuk disimpan.")
        return df, None, None

    for col in COLUMN_ORDER:
        if col not in df.columns:
            df[col] = None

    before = len(df)
    df = df.drop_duplicates(subset="product_id")
    # Buang hanya baris yang benar-benar kosong (tanpa nama dan tanpa harga)
    empty = df["judul"].fillna("").str.strip().eq("") & df["harga"].isna()
    df = df[~empty][COLUMN_ORDER]
    stats["duplikat"] += before - len(df) - int(empty.sum())
    stats["gagal"] += int(empty.sum())

    for col in ("harga", "harga_diskon", "terjual_angka"):
        df[col] = pd.to_numeric(df[col], errors="coerce").astype("Int64")

    df = df.rename(columns=HEADER_NAMES)
    csv_file = output_folder / "hasil_scraping_tiktokshop.csv"
    xlsx_file = output_folder / "hasil_scraping_tiktokshop.xlsx"

    df.to_csv(csv_file, index=False, sep=CSV_SEPARATOR, encoding="utf-8-sig")

    with pd.ExcelWriter(xlsx_file, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Produk")
        sheet = writer.sheets["Produk"]

        for idx, col in enumerate(df.columns, start=1):
            longest = max(len(str(col)), df[col].astype(str).str.len().max())
            letter = sheet.cell(1, idx).column_letter
            sheet.column_dimensions[letter].width = min(longest + 2, 60)
            if col in ("Harga Normal", "Harga Diskon", "Terjual (Angka)"):
                for row_idx in range(2, len(df) + 2):
                    sheet.cell(row_idx, idx).number_format = "#,##0"

        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions

    return df, csv_file, xlsx_file


# ----------------------------------------------------------------- RINGKASAN

def print_summary(df, output_folder, csv_file, xlsx_file):
    print("\n" + "=" * 48)
    print("          RINGKASAN HASIL SCRAPING")
    print("=" * 48)
    print(f"Total produk ditemukan : {stats['ditemukan']}")
    print(f"Total produk berhasil  : {stats['berhasil']}")
    print(f"Total data gagal       : {stats['gagal']}")
    print(f"Total data duplikat    : {stats['duplikat']}")

    if not df.empty:
        print("-" * 48)
        print("Kelengkapan kolom (kosong / total):")
        for key in CHECK_COLUMNS:
            col = HEADER_NAMES[key]
            empty = int(df[col].isna().sum() + (df[col].astype(str).str.strip() == "").sum())
            print(f"  {col:<14}: {empty} / {len(df)}")

    print("-" * 48)
    print(f"Folder hasil : {output_folder}")
    if csv_file:
        print(f"File CSV     : {csv_file}")
    if xlsx_file:
        print(f"File Excel   : {xlsx_file}")
    print("=" * 48)


# --------------------------------------------------------------------- MAIN

def main():
    output_folder = create_output_folder()
    driver = init_driver()

    df = pd.DataFrame()
    csv_file = xlsx_file = None

    try:
        store_url = input("Masukkan URL toko TikTok Shop: ").strip()
        if not store_url:
            print("URL toko tidak boleh kosong.")
            return

        if not open_store(driver, store_url):
            print("Gagal membuka halaman toko / produk tidak ditemukan.")
            return

        store_name = get_store_name(driver, store_url)
        print(f"\nNama toko: {store_name}")
        print("\nMemulai scraping produk...\n")

        rows, debug_cards = scrape_store(driver, store_name)
        enrich_from_json(rows, driver)

        if DEBUG_MODE:
            save_debug(driver, debug_cards, output_folder)

        df, csv_file, xlsx_file = clean_and_save(rows, output_folder)
    finally:
        driver.quit()

    stats["berhasil"] = len(df)
    stats["ditemukan"] = stats["berhasil"] + stats["gagal"] + stats["duplikat"]
    print_summary(df, output_folder, csv_file, xlsx_file)


if __name__ == "__main__":
    main()
