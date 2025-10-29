# pip install beautifulsoup4 lxml openpyxl
from bs4 import BeautifulSoup
from openpyxl import Workbook
from datetime import datetime
import re

# --- Helpers ---
def _digits_from_rp(s):
    return re.sub(r'[^\d]', '', s or "")

def get_rp_matches_from_node(node):
    if not node:
        return []
    txt = node.get_text(" ", strip=True)
    return re.findall(r'Rp\s*[\d\.]+', txt)

# --- Baca HTML lokal ---
with open("data_tokped.html", "r", encoding="utf-8") as f:
    soup = BeautifulSoup(f, "lxml")

rows = []

# --- Regex utk ukuran & pattern ---
re_size = re.compile(r'(\d{3})\s*[ /-]?\s*(\d{2,3})\s*[ /-]?\s*(?:[Rr]?\s*)?(\d{2})\b')
re_rim = re.compile(r'[Rr]\s*(\d{2})\b')  # cari Rxx
re_pattern = re.compile(
    r'\b('
    r'Enasave\s*(?:EC\s*300\+?|EC\s*350\+?)|'
    r'SP\s*Touring\s*R1|'
    r'SP\s*Sport\s*(?:LM\s*705|Maxx\s*0\d{2}\+?|300|D80V4|060)|'
    r'SP\s*10|'
    r'SP\s*300|'
    r'LT\s*5|'
    r'Grandtrek\s*(?:AT\s*\d+|MT\s*2|PT\s*2A|PT\s*3A|ST\s*20|ST\s*30|TG\s*30|AT\s*5)|'
    r'Direzza\s*(?:DZ\s*102|102)|'
    r'SP\s*VAN\s*01|'
    r'SP\s*31|'
    r'Prosafer\s*S-?02'
    r')\b', re.I
)

# --- Loop produk ---
for card in soup.select('a[data-theme="default"]'):
    # Nama produk
    name_el = card.select_one('[data-testid="spnSRPProdName"]')
    if not name_el:
        name_el = next(
            (s for s in card.find_all('span')
             if len(s.get_text(" ", strip=True)) > 5 and not s.get_text(" ", strip=True).startswith("Rp")),
            None
        )
    nama = name_el.get_text(" ", strip=True) if name_el else ""

    # Harga: cari elemen harga utama (prioritas) dan kumpulkan semua Rp di area
    price_el = card.select_one('[data-testid="spnSRPProdPrice"]')
    if not price_el:
        price_el = next(
            (d for d in card.find_all(['div', 'span'])
             if re.search(r'Rp\s*[\d\.]+', d.get_text(" ", strip=True))),
            None
        )

    rp_in_price_el = get_rp_matches_from_node(price_el) if price_el else []

    # kumpulkan semua Rp naik beberapa parent (untuk dapat harga coret)
    rp_matches = []
    node = price_el if price_el else card
    for _ in range(4):
        if node is None:
            break
        for m in get_rp_matches_from_node(node):
            if m not in rp_matches:
                rp_matches.append(m)
        node = node.find_parent()
    # pastikan semua dari card juga masuk
    for m in get_rp_matches_from_node(card):
        if m not in rp_matches:
            rp_matches.append(m)

    # Normalisasi urutan rp_matches (tetap order kemunculan)
    harga = ""
    harga_coret = ""
    if rp_in_price_el:
        harga = rp_in_price_el[0]
        others = [p for p in rp_matches if p != harga]
        if others:
            harga_coret = max(others, key=lambda x: int(_digits_from_rp(x)))
    else:
        if rp_matches:
            harga = rp_matches[0]
            others = rp_matches[1:]
            if others:
                harga_coret = max(others, key=lambda x: int(_digits_from_rp(x)))

    # --- Toko & Lokasi ---
    shop_name = shop_loc = ""
    shop_el = card.select_one('[data-testid="spnSRPProdShopName"]')
    loc_el  = card.select_one('[data-testid="spnSRPProdShopLoc"]')
    if shop_el:
        shop_name = shop_el.get_text(" ", strip=True)
    if loc_el:
        shop_loc  = loc_el.get_text(" ", strip=True)
    if not shop_name or not shop_loc:
        spans = [s.get_text(" ", strip=True) for s in card.find_all('span')]
        if len(spans) >= 2:
            shop_name = shop_name or spans[-2]
            shop_loc  = shop_loc  or spans[-1]

    # --- Rating ---
    rating_el = card.select_one('[data-testid="spnSRPProdRating"]')
    if not rating_el:
        rating_el = next(
            (s for s in card.find_all('span')
             if re.match(r'^[0-9]+(\.[0-9]+)?$', s.get_text(" ", strip=True))),
            None
        )
    rating = rating_el.get_text(" ", strip=True) if rating_el else ""

    # --- Terjual ---
    sold_el = card.select_one('[data-testid="spnSRPProdSold"]')
    if not sold_el:
        sold_el = next(
            (s for s in card.find_all('span')
             if 'terjual' in s.get_text(" ", strip=True).lower()),
            None
        )
    terjual = sold_el.get_text(" ", strip=True) if sold_el else ""

    # --- Link Produk ---
    link = card.get('href', '')

    # --- Ekstraksi Ukuran dan RIM (perbaikan) ---
    size_desc = rim_size = pattern = ""
    size_match = re_size.search(nama)
    w = h = r_from_size = None
    if size_match:
        w, h, r_from_size = size_match.groups()
        # don't assign rim yet — we will validate range below

    # 1) cari pola "Rxx" terlebih dahulu dan pastikan 10..21
    rim_found = None
    for m in re_rim.findall(nama):
        try:
            n = int(m)
            if 10 <= n <= 21:
                rim_found = n
                break
        except:
            continue

    # 2) jika belum ditemukan dari "Rxx", gunakan kelompok r dari ukuran (jika ada) jika dalam range
    if rim_found is None and r_from_size:
        try:
            rr = int(r_from_size)
            if 10 <= rr <= 21:
                rim_found = rr
        except:
            pass

    # 3) fallback: cari angka 2-digit lain di teks yang berada dalam 10..21 
    if rim_found is None:
        two_digits = re.findall(r'\b(\d{2})\b', nama)
        for t in two_digits:
            try:
                n = int(t)
                if 10 <= n <= 21:
                    rim_found = n
                    break
            except:
                continue

    if rim_found is not None:
        rim_size = f"R{rim_found}"
        if w and h:
            size_desc = f"{w}/{h} R{rim_found}"
        elif w and h is None:
            size_desc = f"{w} R{rim_found}"
    else:
        # jika tidak ditemukan rim valid, tetap berikan ukuran (jika ada) tanpa rim
        if w and h:
            size_desc = f"{w}/{h}"

    # --- Pattern ban ---
    pattern_match = re_pattern.search(nama)
    if pattern_match:
        pattern = pattern_match.group(0).strip()
    else:
        if size_match:
            after_size = nama[size_match.end():].strip()
            words = after_size.split()
            if words:
                pattern = words[0].capitalize()

    # gabungkan size+pattern jika ada
    if size_desc and pattern:
        size_desc = f"{size_desc} {pattern}"

    rows.append([
        nama, harga, harga_coret, shop_name, shop_loc, rating, terjual, link,
        size_desc, rim_size, pattern
    ])

# --- Simpan ke Excel ---
wb = Workbook()
ws = wb.active
ws.title = "Produk Tokopedia"

ws.append([
    "Nama Produk", "Harga", "Harga Coret", "Toko", "Lokasi", "Rating", "Terjual", "Link",
    "Size Description", "Rim Size", "Pattern"
])

for r in rows:
    ws.append(r)

timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
filename = f"tokped_output_{timestamp}.xlsx"
wb.save(filename)

print(f"Berhasil menulis {len(rows)} produk ke {filename}")
