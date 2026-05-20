# BANI CUSTOM — Luxury Sales Catalog (PowerPoint)

Presentasi PowerPoint premium dengan tema **luxury dark + gold** untuk katalog
produk **BANI CUSTOM** (custom box, koper, medali, kipas, apparel, dst).

## File

- **`PRESENTASI_LUXURY_BANI.pptx`** — File PowerPoint final (37 slide). Buka langsung
  di PowerPoint / Keynote / Google Slides.
- **`build_pptx.py`** — Script Python untuk re-generate PPT dari folder `materi/`.
- **`MATERI SLIDESHOW PPT.rar`** — Bahan asli (foto + deskripsi produk per folder).

## Fitur PPT

- Tema premium: dark navy `#0A1422` + gold `#D4AF37`
- 37 slide: cover, profil singkat, section dividers, gallery, multi-product
  overview, product detail, dan closing/contact
- **Animasi entrance** (fade-in staggered) di setiap text & gambar
- **Transisi antar slide** bermotion (fade, push, cover, split, wipe, zoom)
- Setiap gambar diberi border tipis emas
- Layout per produk otomatis menyesuaikan jumlah foto (single hero / gallery
  3x4 / multi-product overview)

## Edit / Re-generate

```bash
# 1) extract bahan ke folder materi/
bsdtar -xvf "MATERI SLIDESHOW PPT.rar" -C ./materi
# (folder /materi sudah di-gitignore agar repo tetap ramping)

# 2) install dependency
pip install python-pptx Pillow

# 3) build ulang PPT
python3 build_pptx.py
```

Hasil: `PRESENTASI_LUXURY_BANI.pptx`.

## Customisasi cepat

Edit konstanta di bagian atas `build_pptx.py`:

```python
BRAND_NAME    = "BANI CUSTOM"
BRAND_TAGLINE = "PREMIUM CRAFTED MERCHANDISE & PACKAGING"
BRAND_SUB     = "Katalog Produk Eksklusif"

COLOR_GOLD = RGBColor(0xD4, 0xAF, 0x37)
COLOR_BG_DARK = RGBColor(0x0A, 0x14, 0x22)
```

Untuk mengubah teks kontak, edit fungsi `build_closing()`.
