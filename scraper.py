# pip install beautifulsoup4 lxml openpyxl
from bs4 import BeautifulSoup
from openpyxl import Workbook
from datetime import datetime
import re

# --- Baca HTML lokal ---
with open("data_tokped.html", "r", encoding="utf-8") as f:
    soup = BeautifulSoup(f, "lxml")

rows = []

for card in soup.select('a[data-theme="default"]'):
    # --- Nama Produk ---
    name_el = card.select_one('[data-testid="spnSRPProdName"]')
    if not name_el:
        # Fallback: span pertama yang bukan harga & panjang teks > 5
        name_el = next(
            (s for s in card.find_all('span')
             if len(s.get_text(strip=True)) > 5 and not s.get_text(strip=True).startswith("Rp")),
            None
        )
    nama = name_el.get_text(strip=True) if name_el else ""

    # --- Harga ---
    price_el = card.select_one('[data-testid="spnSRPProdPrice"]')
    if not price_el:
        price_el = next(
            (d for d in card.find_all(['div', 'span'])
             if re.match(r'^Rp[\d\.]+', d.get_text(strip=True))),
            None
        )
    harga = price_el.get_text(strip=True) if price_el else ""

    # --- Toko & Lokasi ---
    shop_name = shop_loc = ""
    shop_el = card.select_one('[data-testid="spnSRPProdShopName"]')
    loc_el  = card.select_one('[data-testid="spnSRPProdShopLoc"]')
    if shop_el:
        shop_name = shop_el.get_text(strip=True)
    if loc_el:
        shop_loc  = loc_el.get_text(strip=True)

    # Fallback: dua span terakhir di blok toko
    if not shop_name or not shop_loc:
        spans = [s.get_text(strip=True) for s in card.find_all('span')]
        if len(spans) >= 2:
            shop_name = shop_name or spans[-2]
            shop_loc  = shop_loc  or spans[-1]

    # --- Rating (bintang) ---
    rating_el = card.select_one('[data-testid="spnSRPProdRating"]')
    if not rating_el:
        rating_el = next(
            (s for s in card.find_all('span')
             if re.match(r'^\d(\.\d)?$', s.get_text(strip=True))),
            None
        )
    rating = rating_el.get_text(strip=True) if rating_el else ""

    # --- Terjual ---
    sold_el = card.select_one('[data-testid="spnSRPProdSold"]')
    if not sold_el:
        sold_el = next(
            (s for s in card.find_all('span')
             if 'terjual' in s.get_text(strip=True).lower()),
            None
        )
    terjual = sold_el.get_text(strip=True) if sold_el else ""

    # --- Link Produk ---
    link = card.get('href', '')

    rows.append([nama, harga, shop_name, shop_loc, rating, terjual, link])

# --- Simpan ke Excel (.xlsx) dengan nama unik ---
wb = Workbook()
ws = wb.active
ws.title = "Produk Tokopedia"

# Header (tanpa kolom Gambar)
ws.append(["Nama Produk", "Harga", "Toko", "Lokasi", "Rating", "Terjual", "Link"])

for r in rows:
    ws.append(r)

timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
filename = f"tokped_output_{timestamp}.xlsx"
wb.save(filename)

print(f"Berhasil menulis {len(rows)} produk ke {filename}")
