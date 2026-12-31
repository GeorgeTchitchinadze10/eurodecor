# -*- coding: utf-8 -*-
"""
Eurodecor static-site generator.
Reads 'Eurodecor - Catalog.xlsx' + the category photo folders, optimizes images,
and writes a static site into ./docs (ready for GitHub Pages).

Run:  py build.py
"""
import os, re, shutil, html, datetime
import openpyxl
from PIL import Image, ImageOps

# ---------------------------------------------------------------- paths
ROOT     = r"D:\Eurodecor"
XLSX     = os.path.join(ROOT, "Eurodecor - Catalog.xlsx")
LOGO_SRC = os.path.join(ROOT, "Eurodecor Media", "Eurodecor logo.jpg")
COVER_SRC = os.path.join(ROOT, "Eurodecor Media", "Eurodecor cover.png")
HERE     = os.path.dirname(os.path.abspath(__file__))
OUT      = os.path.join(HERE, "docs")
IMG_OUT  = os.path.join(OUT, "assets", "img")

# ---------------------------------------------------------------- business config
# EDIT THESE with the real details, then re-run.  (Placeholders for now.)
BIZ = {
    "name_ka": "ევროდეკორი",
    "name_en": "Eurodecor",
    "sub_ka":  "შპალერების მაღაზია",
    "sub_en":  "Wallpaper Store",
    "phone_display": "+995 599 92 27 49",
    "phone_tel":     "+995599922749",
    "whatsapp":      "995599922749",
    "messenger":     "https://m.me/eurodecorwallpaper",
    "facebook":      "https://www.facebook.com/eurodecorwallpaper",
    "email":         "eurodecor.wallpaper@gmail.com",
    "address_ka": "აკაკი წერეთლის გამზირი 130, თბილისი 0119",
    "address_en": "130 Akaki Tsereteli Ave, Tbilisi 0119",
    "address_ru": "проспект Акакия Церетели 130, Тбилиси 0119",
    "maps": "https://maps.app.goo.gl/YRNTNxxe1ZpKK7hP9",
    "hours_ka": "ყოველდღე 10:00 – 19:00",
    "hours_en": "Every day 10:00 – 19:00",
    "hours_ru": "Ежедневно 10:00 – 19:00",
    "site_url": "https://eurodecor.com.ge",
    "geo": (41.74599730813633, 44.77777287260151),  # shop lat/lng for local-SEO schema
}

# custom domain written to docs/CNAME on every build
CUSTOM_DOMAIN = "eurodecor.com.ge"

C_PRIMARY = "#461c5d"
C_SECOND  = "#d1c2b9"

# ---------------------------------------------------------------- type + EN descriptions
TYPE_MAP = {
    "Wallpaper":            {"ka": "შპალერი",           "en": "Wallpaper",          "ru": "Обои",                    "key": "wallpaper"},
    "შესაღები ფლიზერინი":   {"ka": "შესაღები ფლიზელინი", "en": "Paintable flizeline","ru": "Флизелин под покраску",   "key": "paintable"},
    "Glue":                {"ka": "შპალერის წებო",      "en": "Wallpaper glue",     "ru": "Клей для обоев",          "key": "glue"},
}
EN_DESC = {
    "wallpaper": [
        "Vinyl on non-woven (flizeline) base",
        "Washable & moisture-resistant",
        "Easy to hang",
        "Wide choice of modern & classic designs",
    ],
    "paintable": [
        "Paintable surface",
        "Easy to hang",
    ],
    "glue": [
        "Coverage: 70–75 m²",
        "Universal wallpaper glue",
        "Easy to mix & use",
        "Strong adhesion",
        "Ideal for all wallpaper types",
    ],
}
RU_DESC = {
    "wallpaper": [
        "Винил на флизелиновой основе",
        "Моющиеся и влагостойкие",
        "Легко клеить",
        "Большой выбор современных и классических дизайнов",
    ],
    "paintable": [
        "Поверхность под покраску",
        "Легко клеить",
    ],
    "glue": [
        "Покрытие: 70–75 м²",
        "Универсальный клей для обоев",
        "Легко разводить и использовать",
        "Прочное сцепление",
        "Подходит для всех типов обоев",
    ],
}

IMG_EXT = (".png", ".jpg", ".jpeg", ".webp")

# ---------------------------------------------------------------- helpers
def esc(s):
    return html.escape(str(s), quote=True)

def clean_size(s):
    return str(s).replace("m^2", "m²").replace("^2", "²").strip() if s else ""

def bullets_ka(desc):
    if not desc:
        return []
    out = []
    for line in str(desc).split("\n"):
        line = line.strip().lstrip("✅").strip()
        if line:
            out.append(line)
    return out

def price_html(old, new, lang):
    """Return inner HTML for a price block for a given language."""
    def fmt(v):
        if v is None:
            return None
        if isinstance(v, (int, float)):
            return f"{int(v)} ₾"
        # string price (e.g. wholesale)
        s = str(v).replace("₾", "").strip()
        m = re.match(r"(\d+)", s)
        num = f"{m.group(1)} ₾" if m else s
        has_tag = "საბითუმო" in str(v)
        tag = {"ka": "საბითუმო", "en": "wholesale", "ru": "опт"}.get(lang, "") if has_tag else ""
        return f'{num} <span class="ptag">{tag}</span>' if tag else num
    new_s = fmt(new)
    old_s = fmt(old)
    parts = []
    if old_s:
        parts.append(f'<span class="old">{old_s}</span>')
    parts.append(f'<span class="new">{new_s}</span>')
    return "".join(parts)

def optimize(src, dst, maxw=1100, quality=80):
    if os.path.exists(dst):
        return
    im = Image.open(src)
    im = ImageOps.exif_transpose(im)
    if im.mode in ("RGBA", "P", "LA"):
        im = im.convert("RGB")
    w, h = im.size
    if w > maxw:
        im = im.resize((maxw, round(h * maxw / w)), Image.LANCZOS)
    im.save(dst, "WEBP", quality=quality, method=6)

def optimize_logo(src, dst, maxw=420, box=None):
    im = Image.open(src)
    im = ImageOps.exif_transpose(im)
    if box:
        im = im.crop(box)
    if im.mode != "RGBA":
        im = im.convert("RGBA")
    w, h = im.size
    if w > maxw:
        im = im.resize((maxw, round(h * maxw / w)), Image.LANCZOS)
    im.save(dst, "WEBP", quality=90, method=6)

def make_thumb(src, dst, maxw=520, q=76):
    """Downscale an already-optimized image to a small card thumbnail."""
    im = Image.open(src)
    w, h = im.size
    if w > maxw:
        im = im.resize((maxw, round(h * maxw / w)), Image.LANCZOS)
    im.save(dst, "WEBP", quality=q, method=6)

def optimize_cover(src, dst, box=None, maxw=1000, q=82):
    """Crop the product scene out of the Facebook cover for the hero art."""
    im = Image.open(src)
    im = ImageOps.exif_transpose(im)
    if box:
        im = im.crop(box)
    im = im.convert("RGB")
    w, h = im.size
    if w > maxw:
        im = im.resize((maxw, round(h * maxw / w)), Image.LANCZOS)
    im.save(dst, "WEBP", quality=q, method=6)

# ---------------------------------------------------------------- read catalog
def read_categories():
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    ws = wb["Categories"]
    cats = []
    for row in ws.iter_rows(min_row=5, values_only=True):
        no, typ, desc, size, old, new = row[:6]
        if no is None or str(no).strip() == "" or typ is None:
            continue
        no = str(no).strip().zfill(2)
        if not no.isdigit():
            continue
        tinfo = TYPE_MAP.get(str(typ).strip(), {"ka": str(typ), "en": str(typ), "ru": str(typ), "key": "wallpaper"})
        cats.append({
            "no": no,
            "type_ka": tinfo["ka"], "type_en": tinfo["en"], "type_ru": tinfo.get("ru", tinfo["en"]), "key": tinfo["key"],
            "desc_ka": bullets_ka(desc),
            "desc_en": EN_DESC.get(tinfo["key"], []),
            "desc_ru": RU_DESC.get(tinfo["key"], []),
            "size": clean_size(size),
            "old": old, "new": new,
        })
    return cats

# ---------------------------------------------------------------- scan + build item images
def build_items(cat):
    """Scan the source folder for a category, optimize images, return item list.

    Images in a `new/` subfolder are flagged as new-collection items (is_new).
    cat['has_new'] is set True when the category contains any such item.
    """
    folder = os.path.join(ROOT, "First Ad", f"category {int(cat['no'])}")
    out_dir = os.path.join(IMG_OUT, f"c{cat['no']}")
    os.makedirs(out_dir, exist_ok=True)

    items = []

    # --- existing items in the main folder ---
    if os.path.isdir(folder):
        files = [f for f in os.listdir(folder) if f.lower().endswith(IMG_EXT)]

        # Numbered files (category 1 style): "#0101.png", "#0101 (2).png"
        numbered = {}
        plain = []
        for f in files:
            m = re.match(r"#?\s*(\d{3,4})\s*(\(2\))?", f)
            if m and f.lstrip().startswith("#"):
                num = m.group(1)
                numbered.setdefault(num, {"main": None, "detail": None})
                if m.group(2):
                    numbered[num]["detail"] = f
                else:
                    numbered[num]["main"] = f
            else:
                plain.append(f)

        if numbered:
            for num in sorted(numbered):
                src_name = numbered[num]["main"] or numbered[num]["detail"]
                optimize(os.path.join(folder, src_name), os.path.join(out_dir, f"{num}.webp"))
                items.append({"num": num, "img": f"assets/img/c{cat['no']}/{num}.webp", "is_new": False})
        else:
            for i, f in enumerate(sorted(plain), start=1):
                num = f"{cat['no']}{i:02d}"
                optimize(os.path.join(folder, f), os.path.join(out_dir, f"{num}.webp"))
                items.append({"num": num, "img": f"assets/img/c{cat['no']}/{num}.webp", "is_new": False})

    # --- new-collection items: `new/`, then later batches `new 2/`, `new 3/` ... ---
    # numbering continues the sequence, so earlier items keep their numbers
    batches = []
    if os.path.isdir(folder):
        for d in os.listdir(folder):
            m = re.fullmatch(r"new(?: (\d+))?", d)
            if m and os.path.isdir(os.path.join(folder, d)):
                batches.append((int(m.group(1) or 1), d))
    for batch, d in sorted(batches):
        new_folder = os.path.join(folder, d)
        nfiles = sorted(f for f in os.listdir(new_folder) if f.lower().endswith(IMG_EXT))
        for k, f in enumerate(nfiles, start=len(items) + 1):
            num = f"{cat['no']}{k:02d}"
            optimize(os.path.join(new_folder, f), os.path.join(out_dir, f"{num}.webp"))
            items.append({"num": num, "img": f"assets/img/c{cat['no']}/{num}.webp", "is_new": True, "batch": batch})

    cat["has_new"] = any(it.get("is_new") for it in items)
    # newest batch shows first (keeps each item's stable number/filename)
    items.sort(key=lambda it: -it.get("batch", 0))
    return items

# ---------------------------------------------------------------- HTML fragments
def i18n(ka, en, tag="span", ru=None):
    if ru is None:
        ru = en
    return (f'<{tag} class="ka">{ka}</{tag}>'
            f'<{tag} class="en">{en}</{tag}>'
            f'<{tag} class="ru">{ru}</{tag}>')

ICON_PATHS = {
    "phone": '<path d="M22 16.9v3a2 2 0 0 1-2.2 2 19.8 19.8 0 0 1-8.6-3.1 19.5 19.5 0 0 1-6-6 19.8 19.8 0 0 1-3.1-8.7A2 2 0 0 1 4.1 2h3a2 2 0 0 1 2 1.7c.1.9.3 1.8.6 2.6a2 2 0 0 1-.5 2.1L8 9.9a16 16 0 0 0 6 6l1.5-1.2a2 2 0 0 1 2.1-.5c.8.3 1.7.5 2.6.6a2 2 0 0 1 1.7 2z"/>',
    "chat": '<path d="M21 11.5a8.4 8.4 0 0 1-9 8.4 8.4 8.4 0 0 1-3.9-.9L3 20l1.3-3.9A8.4 8.4 0 1 1 21 11.5z"/>',
    "send": '<path d="M22 2 11 13"/><path d="M22 2 15 22l-4-9-9-4z"/>',
    "pin": '<path d="M21 10c0 7-9 13-9 13s-9-6-9-13a9 9 0 0 1 18 0z"/><circle cx="12" cy="10" r="3"/>',
    "mail": '<rect x="2" y="4" width="20" height="16" rx="2"/><path d="m2 7 10 6 10-6"/>',
    "chevL": '<polyline points="15 18 9 12 15 6"/>',
    "chevR": '<polyline points="9 18 15 12 9 6"/>',
    "chevD": '<polyline points="6 9 12 15 18 9"/>',
    "close": '<line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/>',
    "zoom": '<circle cx="11" cy="11" r="7"/><line x1="21" y1="21" x2="16.5" y2="16.5"/><line x1="11" y1="8" x2="11" y2="14"/><line x1="8" y1="11" x2="14" y2="11"/>',
    "ruler": '<path d="M2.5 15.5 15.5 2.5a2 2 0 0 1 2.8 0l3.2 3.2a2 2 0 0 1 0 2.8L8.5 21.5a2 2 0 0 1-2.8 0l-3.2-3.2a2 2 0 0 1 0-2.8z"/><path d="m7.5 10.5 2 2"/><path d="m10.5 7.5 2 2"/><path d="m13.5 4.5 2 2"/><path d="m4.5 13.5 2 2"/>',
}

def icon(name, size=20):
    return (f'<svg class="ic" width="{size}" height="{size}" viewBox="0 0 24 24" '
            f'fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" '
            f'stroke-linejoin="round" aria-hidden="true">{ICON_PATHS[name]}</svg>')

# heart (fill toggled via CSS .is-fav) — used for the favourites / shortlist feature
HEART_SVG = ('<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" '
             'stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">'
             '<path d="M20.8 4.6a5.5 5.5 0 0 0-7.8 0L12 5.7l-1.1-1.1a5.5 5.5 0 0 0-7.8 7.8'
             'l1.1 1.1L12 21l7.7-7.5 1.1-1.1a5.5 5.5 0 0 0 0-7.8z"/></svg>')

def price_num(v):
    """Best-effort numeric price for sorting / totals; None if not numeric."""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return int(v)
    m = re.match(r"(\d+)", str(v).replace("₾", "").strip())
    return int(m.group(1)) if m else None

# a single gold leaf (used in the line·leaf·line divider that echoes the logo lockup)
LEAF_SVG = ('<svg viewBox="0 0 24 24" fill="currentColor" aria-hidden="true">'
            '<path d="M12 2C7.5 6 6 11.5 9 17c.6 1.1 1.7 2.4 3 5 1.3-2.6 2.4-3.9 3-5 3-5.5 1.5-11-3-15z"/>'
            '<path d="M12 6v11" stroke="rgba(0,0,0,.18)" stroke-width="1" fill="none"/></svg>')

def leaf_div(center=False, light=False):
    cls = "leaf-div" + (" center" if center else "") + (" light" if light else "")
    return f'<span class="{cls}"><i></i>{LEAF_SVG}<i></i></span>'

# a laurel sprig used as a faint corner flourish in the hero
def sprig_svg(cls="hero-sprig"):
    stem = '<path d="M100 22V184" stroke="currentColor" stroke-width="2.2" fill="none"/>'
    leaves = []
    for y in (46, 72, 98, 124, 150):
        leaves.append(f'<path d="M100 {y}c14-13 34-14 46-6-12 12-32 12-46 6z"/>')
        leaves.append(f'<path d="M100 {y+12}c-14-13-34-14-46-6 12 12 32 12 46 6z"/>')
    return (f'<svg class="{cls}" viewBox="0 0 200 200" fill="currentColor" aria-hidden="true">'
            f'{stem}{"".join(leaves)}</svg>')

FONT_URL = ("https://fonts.googleapis.com/css2?family=Playfair+Display:wght@600;700"
            "&family=Noto+Serif+Georgian:wght@600;700"
            "&family=Noto+Sans+Georgian:wght@400;600&display=swap")

CSS_VER = "1"         # set in write_css(): changes with the file, so browsers never mix new pages with old styles

def head(title_ka, title_en, desc_ka, canonical, preload_img=None, og_image=None, extra_ld=None):
    preload = f'\n<link rel="preload" as="image" href="{preload_img}" fetchpriority="high">' if preload_img else ""
    og_img = og_image or (BIZ["site_url"] + "/assets/img/logo.webp")
    lat, lng = BIZ["geo"]
    ld = f'''{{
      "@context":"https://schema.org","@type":"HomeGoodsStore",
      "@id":"{esc(BIZ["site_url"])}/#store",
      "name":"Eurodecor {esc(BIZ["sub_en"])}",
      "image":"{esc(BIZ["site_url"])}/assets/img/logo.webp",
      "logo":"{esc(BIZ["site_url"])}/assets/img/logo.webp",
      "url":"{esc(BIZ["site_url"])}",
      "telephone":"{esc(BIZ["phone_tel"])}",
      "email":"{esc(BIZ["email"])}",
      "priceRange":"₾","currenciesAccepted":"GEL",
      "address":{{"@type":"PostalAddress","streetAddress":"{esc(BIZ["address_en"])}","addressLocality":"Tbilisi","postalCode":"0119","addressCountry":"GE"}},
      "geo":{{"@type":"GeoCoordinates","latitude":{lat},"longitude":{lng}}},
      "hasMap":"{esc(BIZ["maps"])}",
      "openingHoursSpecification":{{"@type":"OpeningHoursSpecification","dayOfWeek":["Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"],"opens":"10:00","closes":"19:00"}},
      "sameAs":["{esc(BIZ["facebook"])}"]
    }}'''
    ld_block = f'<script type="application/ld+json">{ld}</script>'
    if extra_ld:
        ld_block += f'\n<script type="application/ld+json">{extra_ld}</script>'
    return f'''<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{esc(title_ka)} | {esc(title_en)}</title>
<meta name="description" content="{esc(desc_ka)}">
<link rel="canonical" href="{esc(canonical)}">
<meta name="robots" content="index,follow">
<meta property="og:site_name" content="Eurodecor">
<meta property="og:title" content="{esc(title_ka)} | {esc(title_en)}">
<meta property="og:description" content="{esc(desc_ka)}">
<meta property="og:type" content="website">
<meta property="og:url" content="{esc(canonical)}">
<meta property="og:image" content="{esc(og_img)}">
<meta property="og:locale" content="ka_GE">
<meta property="og:locale:alternate" content="en_US">
<meta property="og:locale:alternate" content="ru_RU">
<meta name="twitter:card" content="summary_large_image">
<meta name="twitter:title" content="{esc(title_ka)} | {esc(title_en)}">
<meta name="twitter:description" content="{esc(desc_ka)}">
<meta name="twitter:image" content="{esc(og_img)}">{preload}
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link rel="preload" as="style" href="{FONT_URL}">
<link rel="stylesheet" href="{FONT_URL}" media="print" onload="this.media='all'">
<noscript><link rel="stylesheet" href="{FONT_URL}"></noscript>
<link rel="stylesheet" href="styles.css?v={CSS_VER}">
<link rel="icon" href="assets/img/logo.webp">
{ld_block}
{BF_GATE}
{NY_GATE if NEW_YEAR else ''}'''

def header_html():
    return f'''<header class="site-header">
  <a class="brand" href="index.html">
    <span class="brand-mark"><img src="assets/img/mark.webp" alt="Eurodecor"></span>
    <span class="brand-text">
      <strong>{i18n("ევროდეკორი","Eurodecor","span",ru="Евродекор")}</strong>
      {i18n("შპალერების მაღაზია","Wallpaper Store","small",ru="Магазин обоев")}
    </span>
  </a>
  <div class="head-actions">
    <a class="fb-top" href="{esc(BIZ['facebook'])}" target="_blank" rel="noopener" aria-label="Facebook">
      <svg viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><path d="M24 12.07C24 5.4 18.63 0 12 0S0 5.4 0 12.07c0 6.02 4.39 11.01 10.13 11.93v-8.44H7.08v-3.49h3.05V9.41c0-3.02 1.79-4.69 4.53-4.69 1.31 0 2.68.24 2.68.24v2.97h-1.51c-1.49 0-1.95.93-1.95 1.88v2.26h3.33l-.53 3.49h-2.8V24C19.61 23.08 24 18.09 24 12.07z"/></svg>
    </a>
    <button type="button" class="fav-open" id="favOpen" aria-label="შენახული · Shortlist">
      <span class="fav-open-ic">{HEART_SVG}</span>
      <span class="fav-count" data-favcount data-empty="1">0</span>
    </button>
    <div class="lang-dd" data-langdd>
      <button type="button" class="lang-btn" id="langBtn" aria-haspopup="listbox" aria-expanded="false" aria-label="Language">
        <span class="lang-globe" aria-hidden="true"><svg viewBox="0 0 24 24" width="17" height="17" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="9"/><path d="M3 12h18M12 3c2.6 2.7 2.6 15.3 0 18M12 3c-2.6 2.7-2.6 15.3 0 18"/></svg></span>
        <span class="lang-cur"><span class="ka">ქართული</span><span class="en">English</span><span class="ru">Русский</span></span>
        <span class="lang-code"><span class="ka">GEO</span><span class="en">ENG</span><span class="ru">RUS</span></span>
        {icon('chevD', 16)}
      </button>
      <ul class="lang-menu" role="listbox" hidden>
        <li><button type="button" role="option" class="lang-item" data-lang-set="ka">ქართული</button></li>
        <li><button type="button" role="option" class="lang-item" data-lang-set="en">English</button></li>
        <li><button type="button" role="option" class="lang-item" data-lang-set="ru">Русский</button></li>
      </ul>
    </div>
  </div>
</header>'''

def contact_bar():
    b = BIZ
    return f'''<nav class="contact-bar" aria-label="Contact">
  <a href="tel:{esc(b['phone_tel'])}" class="cbtn cbtn-call" aria-label="დარეკვა · Call">{icon('phone')}<span>{i18n("დარეკვა","Call",ru="Позвонить")}</span></a>
  <a href="https://wa.me/{esc(b['whatsapp'])}" class="cbtn cbtn-wa" target="_blank" rel="noopener" aria-label="WhatsApp">{icon('chat')}<span>WhatsApp</span></a>
  <a href="{esc(b['messenger'])}" class="cbtn cbtn-msg" target="_blank" rel="noopener" aria-label="Messenger">{icon('send')}<span>Messenger</span></a>
  <a href="{esc(b['maps'])}" class="cbtn cbtn-map" target="_blank" rel="noopener" aria-label="მისამართი · Directions">{icon('pin')}<span>{i18n("მისამართი","Directions",ru="Маршрут")}</span></a>
  <a href="mailto:{esc(b['email'])}" class="cbtn cbtn-mail" aria-label="Email">{icon('mail')}<span>Email</span></a>
</nav>'''

def calc_section(cats=None):
    price_opts = []
    for c in (cats or []):
        pv = price_num(c["new"])
        if pv:
            # language-neutral label: category number + price
            price_opts.append(f'<option value="{pv}">#{c["no"]} · {pv} ₾</option>')
    price_field = f'''<label class="calc-field"><span>{i18n("რულონის ფასი (არჩევითი)","Roll price (optional)","span",ru="Цена рулона (необязательно)")}</span>
          <select id="calcPrice"><option value="">—</option>{"".join(price_opts)}</select></label>''' if price_opts else ""
    return f'''<section class="calc-section" aria-label="Wallpaper calculator">
  <div class="container">
    <div class="calc-card">
      <div class="calc-head">
        <span class="calc-ic">{icon('ruler', 24)}</span>
        <div>
          <h2 class="calc-title">{i18n("შპალერის კალკულატორი","Wallpaper calculator","span",ru="Калькулятор обоев")}</h2>
          <p class="calc-sub">{i18n("გამოთვალეთ რამდენი რულონი დაგჭირდებათ","Estimate how many rolls you need","span",ru="Рассчитайте, сколько рулонов вам нужно")}</p>
        </div>
      </div>
      <div class="calc-grid">
        <label class="calc-field"><span>{i18n("ოთახის სიგრძე (მ)","Room length (m)","span",ru="Длина комнаты (м)")}</span>
          <input type="number" id="calcL" min="0" step="0.1" inputmode="decimal" placeholder="4"></label>
        <label class="calc-field"><span>{i18n("ოთახის სიგანე (მ)","Room width (m)","span",ru="Ширина комнаты (м)")}</span>
          <input type="number" id="calcW" min="0" step="0.1" inputmode="decimal" placeholder="3"></label>
        <label class="calc-field"><span>{i18n("კედლის სიმაღლე (მ)","Wall height (m)","span",ru="Высота стены (м)")}</span>
          <input type="number" id="calcH" min="0" step="0.1" inputmode="decimal" placeholder="2.7"></label>
        <label class="calc-field"><span>{i18n("რულონის ზომა","Roll size","span",ru="Размер рулона")}</span>
          <select id="calcRW"><option value="1.06">1.06 m × 10 m</option><option value="0.53">0.53 m × 10 m</option></select></label>
        {price_field}
      </div>
      <button type="button" id="calcBtn" class="btn btn-gold calc-btn">{icon('ruler')}<span>{i18n("გამოთვლა","Calculate",ru="Рассчитать")}</span></button>
      <div class="calc-result" id="calcResult" hidden></div>
    </div>
  </div>
</section>'''

def map_section():
    b = BIZ
    coords = "41.74599397323277,44.777773328922635"
    embed = f"https://www.google.com/maps?q={coords}&z=17&output=embed&hl=ka"
    return f'''<section class="map-section" aria-label="Location">
  <div class="container map-inner">
    <div class="map-head">
      <div>
        <h2 class="map-title">{i18n("მისამართი","Address","span",ru="Адрес")}</h2>
        <p class="map-addr">{i18n(b['address_ka'], b['address_en'],"span",ru=b['address_ru'])}</p>
        <p class="map-hours">{i18n(b['hours_ka'], b['hours_en'],"span",ru=b['hours_ru'])} <span class="open-status" data-openstatus></span></p>
      </div>
      <a href="{esc(b['maps'])}" class="btn btn-gold map-btn" target="_blank" rel="noopener">{icon('pin')}<span>{i18n("რუკაზე ნახვა","View on map",ru="Смотреть на карте")}</span></a>
    </div>
    <div class="map-frame">
      <iframe src="{embed}" width="100%" height="380" style="border:0" loading="lazy" allowfullscreen referrerpolicy="no-referrer-when-downgrade" title="Eurodecor — რუკა"></iframe>
    </div>
  </div>
</section>'''

def footer_html():
    b = BIZ
    return f'''<footer class="site-footer">
  <div class="foot-grid">
    <div>
      <span class="foot-mark"><img src="assets/img/mark.webp" alt="Eurodecor"></span>
      <p class="foot-tag">{i18n("პირდაპირ ქარხნიდან · 25 წლიანი გამოცდილება","Factory-direct · 25 years of experience","span",ru="Напрямую с фабрики · 25 лет опыта")}</p>
      {foot_about()}
    </div>
    <div>
      <h2>{i18n("კონტაქტი","Contact","span",ru="Контакты")}</h2>
      <p>{i18n(b['address_ka'], b['address_en'],"span",ru=b['address_ru'])}</p>
      <p><a href="tel:{esc(b['phone_tel'])}">{esc(b['phone_display'])}</a></p>
      <p><a href="mailto:{esc(b['email'])}">{esc(b['email'])}</a></p>
      <p>{i18n(b['hours_ka'], b['hours_en'],"span",ru=b['hours_ru'])} <span class="open-status" data-openstatus></span></p>
    </div>
    <div>
      <h2>{i18n("გვეწვიეთ","Visit us","span",ru="Посетите нас")}</h2>
      <p><a href="{esc(b['maps'])}" target="_blank" rel="noopener">{i18n("რუკაზე ნახვა →","Open in Maps →","span",ru="Открыть на карте →")}</a></p>
      <p><a href="{esc(b['facebook'])}" target="_blank" rel="noopener">Facebook →</a></p>
    </div>
  </div>
  <p class="copyright">© 2027 Eurodecor · {i18n("ყველა უფლება დაცულია","All rights reserved","span",ru="Все права защищены")}</p>
</footer>
<div class="sticky-contact" aria-label="Quick contact">
  <a href="https://wa.me/{esc(b['whatsapp'])}" class="sc-btn sc-wa" target="_blank" rel="noopener" aria-label="WhatsApp">{icon('chat', 26)}</a>
  <a href="tel:{esc(b['phone_tel'])}" class="sc-btn sc-call" aria-label="დარეკვა · Call">{icon('phone', 26)}</a>
</div>
<div class="fav-drawer" id="favDrawer" aria-hidden="true">
  <aside class="fav-panel" role="dialog" aria-label="შენახული ნიმუშები">
    <div class="fav-head">
      <h2>{i18n("შენახული ნიმუშები","Saved patterns","span",ru="Сохранённые образцы")}</h2>
      <button type="button" class="fav-close" id="favClose" aria-label="დახურვა · Close">{icon('close', 24)}</button>
    </div>
    <div class="fav-list" id="favList"></div>
    <p class="fav-empty" id="favEmpty">{i18n("ჯერ არაფერია შენახული. დააჭირეთ ♡ ნებისმიერ ნიმუშზე.","Nothing saved yet. Tap ♡ on any pattern.","span",ru="Пока ничего не сохранено. Нажмите ♡ на любом образце.")}</p>
    <a class="btn btn-gold fav-wa" id="favWa" target="_blank" rel="noopener" href="https://wa.me/{esc(b['whatsapp'])}">{icon('chat')}<span>{i18n("გაგზავნა WhatsApp-ით","Send via WhatsApp","span",ru="Отправить в WhatsApp")}</span></a>
  </aside>
</div>
{STATUS_JS}'''

LANG_JS = '''<script>
(function(){
  var root=document.documentElement;
  var valid={ka:1,en:1,ru:1};
  var saved=localStorage.getItem('lang');
  if(!valid[saved])saved='ka';
  var btn=document.getElementById('langBtn');
  var menu=document.querySelector('.lang-menu');
  var items=document.querySelectorAll('[data-lang-set]');
  function apply(l){
    root.setAttribute('data-lang',l);
    root.setAttribute('lang',l);
    localStorage.setItem('lang',l);
    for(var i=0;i<items.length;i++){
      items[i].setAttribute('aria-selected',items[i].getAttribute('data-lang-set')===l?'true':'false');
    }
  }
  function setOpen(o){
    if(!menu||!btn)return;
    menu.hidden=!o;
    btn.setAttribute('aria-expanded',o?'true':'false');
  }
  apply(saved);
  if(btn){btn.addEventListener('click',function(e){e.stopPropagation();setOpen(menu.hidden);});}
  for(var i=0;i<items.length;i++){
    items[i].addEventListener('click',function(e){e.stopPropagation();apply(this.getAttribute('data-lang-set'));setOpen(false);});
  }
  document.addEventListener('click',function(){setOpen(false);});
  document.addEventListener('keydown',function(e){if(e.key==='Escape')setOpen(false);});
})();
</script>'''

STATUS_JS = '''<script>
(function(){
  var els=document.querySelectorAll('[data-openstatus]');
  if(!els.length)return;
  var h;
  try{h=parseInt(new Intl.DateTimeFormat('en-GB',{hour:'2-digit',hour12:false,timeZone:'Asia/Tbilisi'}).format(new Date()),10);}
  catch(e){h=new Date().getHours();}
  h=h%24;
  var open=h>=10&&h<19;
  var html=open
    ?'<span class="ka">ღიაა ახლა</span><span class="en">Open now</span><span class="ru">Открыто</span>'
    :'<span class="ka">დაკეტილია</span><span class="en">Closed</span><span class="ru">Закрыто</span>';
  for(var i=0;i<els.length;i++){
    els[i].className='open-status '+(open?'open-status--open':'open-status--closed');
    els[i].innerHTML=html;
  }
})();
</script>'''

# Cloudflare Web Analytics — privacy-first, no cookies, no consent banner
# Google Analytics 4 — paste the Measurement ID here (looks like G-XXXXXXXXXX), then re-run build.
# Leave "" to keep GA4 off (Cloudflare analytics still runs regardless).
GA4_ID = "G-2X9VH4FGCS"

_ga4 = ''
if GA4_ID:
    _ga4 = ('<!-- Google Analytics 4 -->'
      f'<script async src="https://www.googletagmanager.com/gtag/js?id={GA4_ID}"></script>'
      '<script>window.dataLayer=window.dataLayer||[];function gtag(){dataLayer.push(arguments);}'
      f"gtag('js',new Date());gtag('config','{GA4_ID}');</script>"
      '<!-- End Google Analytics 4 -->')

ANALYTICS = ('<!-- Cloudflare Web Analytics -->'
  '<script defer src="https://static.cloudflareinsights.com/beacon.min.js" '
  'data-cf-beacon=\'{"token": "a14e153b08084af595898b33aef479fe"}\'></script>'
  '<!-- End Cloudflare Web Analytics -->' + _ga4)

CALC_JS = '''<script>
(function(){
  var btn=document.getElementById('calcBtn');
  if(!btn)return;
  var res=document.getElementById('calcResult');
  function num(id){var v=parseFloat(document.getElementById(id).value);return isNaN(v)?0:v;}
  function warn(ka,en,ru){res.hidden=false;res.className='calc-result calc-result--warn';
    res.innerHTML='<span class="ka">'+ka+'</span><span class="en">'+en+'</span><span class="ru">'+ru+'</span>';}
  function ruRolls(n){var m=n%10,h=n%100;
    if(m===1&&h!==11)return 'рулон';
    if(m>=2&&m<=4&&(h<10||h>=20))return 'рулона';
    return 'рулонов';}
  function calc(){
    var L=num('calcL'),W=num('calcW'),H=num('calcH');
    var rw=parseFloat(document.getElementById('calcRW').value)||1.06;
    var rollLen=10;
    if(L<=0||W<=0||H<=0){return warn('შეავსეთ ყველა ველი სწორად.','Please fill in all fields correctly.','Заполните все поля правильно.');}
    if(H>rollLen){return warn('კედელი ძალიან მაღალია ამ რულონისთვის.','Wall is too tall for this roll.','Стена слишком высокая для этого рулона.');}
    var perimeter=2*(L+W);
    var strips=Math.ceil(perimeter/rw);
    var stripsPerRoll=Math.floor(rollLen/H);
    var rolls=Math.ceil(strips/stripsPerRoll);
    var withExtra=rolls+1;
    var pEl=document.getElementById('calcPrice');
    var price=pEl?(parseFloat(pEl.value)||0):0;
    var totalHtml='';
    if(price>0){
      var total=rolls*price,totalRec=withExtra*price;
      totalHtml='<div class="calc-total">'
        +'<span class="ka">სავარაუდო ღირებულება <b>'+total+' ₾</b></span>'
        +'<span class="en">Estimated cost <b>'+total+' ₾</b></span>'
        +'<span class="ru">Примерная стоимость <b>'+total+' ₾</b></span>'
        +'<em class="calc-total-rec"><span class="ka">'+withExtra+' რულონით (მარაგით) — '+totalRec+' ₾</span>'
        +'<span class="en">with '+withExtra+' rolls (incl. spare) — '+totalRec+' ₾</span>'
        +'<span class="ru">с '+withExtra+' '+ruRolls(withExtra)+' (с запасом) — '+totalRec+' ₾</span></em></div>';
    }
    res.hidden=false;res.className='calc-result';
    res.innerHTML=
      '<div class="calc-big"><span class="calc-num">'+rolls+'</span>'
      +'<span class="ka">&nbsp;რულონი</span><span class="en">&nbsp;rolls</span><span class="ru">&nbsp;'+ruRolls(rolls)+'</span></div>'
      +totalHtml
      +'<p class="calc-rec"><span class="ka">გირჩევთ აიღოთ '+withExtra+' რულონი — მარაგი ჭრისა და ნახატის დასამთხვევად.</span>'
      +'<span class="en">We recommend buying '+withExtra+' rolls — one spare for cutting and pattern matching.</span>'
      +'<span class="ru">Рекомендуем купить '+withExtra+' '+ruRolls(withExtra)+' — один запасной для подрезки и подгонки рисунка.</span></p>'
      +'<p class="calc-hint"><span class="ka">პერიმეტრი ≈ '+perimeter.toFixed(1)+' მ · '+strips+' ზოლი · '+stripsPerRoll+' ზოლი / რულონი</span>'
      +'<span class="en">Perimeter ≈ '+perimeter.toFixed(1)+' m · '+strips+' strips · '+stripsPerRoll+' strips / roll</span>'
      +'<span class="ru">Периметр ≈ '+perimeter.toFixed(1)+' м · '+strips+' полос · '+stripsPerRoll+' полос / рулон</span></p>';
  }
  btn.addEventListener('click',calc);
  ['calcL','calcW','calcH'].forEach(function(id){
    document.getElementById(id).addEventListener('keydown',function(e){if(e.key==='Enter')calc();});
  });
})();
</script>'''

LIGHTBOX_JS = '''<script>
(function(){
  var figs=[].slice.call(document.querySelectorAll('.item-grid .item'));
  var ov=document.getElementById('lb');
  if(!figs.length||!ov)return;
  var big=document.getElementById('lb-img'),cap=document.getElementById('lb-cap'),
      cnt=document.getElementById('lb-count'),idx=0;
  var data=figs.map(function(f){return {src:f.querySelector('img').getAttribute('src'),cap:f.getAttribute('data-cap')||'#'+f.getAttribute('data-num')};});
  var zoomed=false;
  function setZoom(z){zoomed=z;big.classList.toggle('zoomed',z);if(!z){big.style.transformOrigin='center center';}}
  function show(i){idx=(i+data.length)%data.length;big.src=data[idx].src;cap.textContent=data[idx].cap;cnt.textContent=(idx+1)+' / '+data.length;setZoom(false);}
  function open(i){show(i);ov.classList.add('open');ov.setAttribute('aria-hidden','false');document.body.style.overflow='hidden';}
  function close(){ov.classList.remove('open');ov.setAttribute('aria-hidden','true');document.body.style.overflow='';setZoom(false);}
  figs.forEach(function(f,i){
    f.addEventListener('click',function(){open(i);});
    f.addEventListener('keydown',function(e){
      if(e.target.closest('.fav'))return;
      if(e.key==='Enter'||e.key===' '){e.preventDefault();open(i);}
    });
  });
  // click image to zoom into the texture; move to pan
  big.addEventListener('click',function(e){e.stopPropagation();setZoom(!zoomed);});
  function pan(e){
    if(!zoomed)return;
    var t=e.touches?e.touches[0]:e,r=big.getBoundingClientRect();
    var x=Math.max(0,Math.min(100,((t.clientX-r.left)/r.width)*100));
    var y=Math.max(0,Math.min(100,((t.clientY-r.top)/r.height)*100));
    big.style.transformOrigin=x+'% '+y+'%';
  }
  big.addEventListener('mousemove',pan);
  big.addEventListener('touchmove',function(e){pan(e);},{passive:true});
  document.getElementById('lb-next').addEventListener('click',function(e){e.stopPropagation();show(idx+1);});
  document.getElementById('lb-prev').addEventListener('click',function(e){e.stopPropagation();show(idx-1);});
  document.getElementById('lb-close').addEventListener('click',close);
  ov.addEventListener('click',function(e){if(e.target===ov||e.target.classList.contains('lb-stage'))close();});
  document.addEventListener('keydown',function(e){
    if(!ov.classList.contains('open'))return;
    if(e.key==='Escape'){if(zoomed){setZoom(false);}else{close();}}
    else if(e.key==='ArrowRight')show(idx+1);else if(e.key==='ArrowLeft')show(idx-1);
  });
})();
</script>'''

# favourites / shortlist — heart toggle, count badge, slide-in drawer, WhatsApp handoff.
# __WA__ is replaced with the WhatsApp number at build time.
FAV_JS = '''<script>
(function(){
  var KEY='eurodecorFavs';
  function read(){try{return JSON.parse(localStorage.getItem(KEY))||[];}catch(e){return [];}}
  function write(a){try{localStorage.setItem(KEY,JSON.stringify(a));}catch(e){}}
  function idxOf(a,num){for(var i=0;i<a.length;i++){if(a[i].num===num)return i;}return -1;}
  var favs=read();
  var counts=document.querySelectorAll('[data-favcount]');
  function updateCount(){for(var i=0;i<counts.length;i++){counts[i].textContent=favs.length;counts[i].setAttribute('data-empty',favs.length?'0':'1');}}
  function syncHearts(){
    var b=document.querySelectorAll('.item .fav');
    for(var i=0;i<b.length;i++){b[i].classList.toggle('is-fav',idxOf(favs,b[i].getAttribute('data-num'))>-1);}
  }
  var drawer=document.getElementById('favDrawer'),list=document.getElementById('favList'),
      empty=document.getElementById('favEmpty'),wa=document.getElementById('favWa');
  function renderList(){
    if(!list)return;
    list.innerHTML='';
    var any=favs.length>0;
    if(empty)empty.style.display=any?'none':'';
    if(wa)wa.style.display=any?'':'none';
    for(var i=0;i<favs.length;i++){
      var f=favs[i],el=document.createElement('div');el.className='fav-item';
      el.innerHTML='<a class="fav-thumb" href="category-'+f.cat+'.html"><img src="'+f.img+'" alt="#'+f.num+'"></a>'
        +'<a class="fav-meta" href="category-'+f.cat+'.html">#'+f.num+'</a>'
        +'<button type="button" class="fav-rm" data-num="'+f.num+'" aria-label="Remove">&times;</button>';
      list.appendChild(el);
    }
    if(wa&&any){
      var lang=document.documentElement.getAttribute('data-lang')||'ka';
      var pre=lang==='en'?'Hi! I am interested in these patterns: ':lang==='ru'?'Здравствуйте! Меня интересуют эти образцы: ':'გამარჯობა! მაინტერესებს ეს ნიმუშები: ';
      var nums=favs.map(function(f){return '#'+f.num;}).join(', ');
      wa.href='https://wa.me/__WA__?text='+encodeURIComponent(pre+nums);
    }
  }
  var items=document.querySelectorAll('.item .fav');
  for(var i=0;i<items.length;i++){
    items[i].addEventListener('click',function(e){
      e.stopPropagation();e.preventDefault();
      var fig=this.closest('.item'),num=this.getAttribute('data-num'),k=idxOf(favs,num);
      if(k>-1){favs.splice(k,1);}else{favs.push({num:num,cat:fig.getAttribute('data-cat'),img:fig.getAttribute('data-img')});}
      write(favs);this.classList.toggle('is-fav',k===-1);updateCount();renderList();
    });
  }
  function setOpen(o){if(!drawer)return;drawer.classList.toggle('open',o);drawer.setAttribute('aria-hidden',o?'false':'true');document.body.style.overflow=o?'hidden':'';}
  var openBtn=document.getElementById('favOpen'),closeBtn=document.getElementById('favClose');
  if(openBtn)openBtn.addEventListener('click',function(){renderList();setOpen(true);});
  if(closeBtn)closeBtn.addEventListener('click',function(){setOpen(false);});
  if(drawer)drawer.addEventListener('click',function(e){if(e.target===drawer)setOpen(false);});
  if(list)list.addEventListener('click',function(e){
    var b=e.target.closest('.fav-rm');if(!b)return;
    var k=idxOf(favs,b.getAttribute('data-num'));
    if(k>-1){favs.splice(k,1);write(favs);renderList();updateCount();syncHearts();}
  });
  document.addEventListener('keydown',function(e){if(e.key==='Escape')setOpen(false);});
  updateCount();syncHearts();renderList();
})();
</script>'''

# category filter + price sort on the home grid
FILTER_JS = '''<script>
(function(){
  var bar=document.getElementById('filterBar');
  var grid=document.getElementById('catGrid');
  if(!bar||!grid)return;
  var cards=[].slice.call(grid.querySelectorAll('.cat-card'));
  var filter='all',sort='';
  function apply(){
    cards.forEach(function(c){
      var ok = filter==='all' ? true
             : filter==='sale' ? c.getAttribute('data-sale')==='1'
             : filter==='new' ? c.getAttribute('data-new')==='1'
             : c.getAttribute('data-type')===filter;
      c.style.display=ok?'':'none';
    });
    if(sort){
      var vis=cards.slice().sort(function(a,b){
        var pa=parseInt(a.getAttribute('data-price')||'0',10),pb=parseInt(b.getAttribute('data-price')||'0',10);
        return sort==='price-asc'?pa-pb:pb-pa;
      });
      vis.forEach(function(c){grid.appendChild(c);});
    }
  }
  bar.addEventListener('click',function(e){
    var b=e.target.closest('.chip');if(!b)return;
    if(b.hasAttribute('data-filter')){
      filter=b.getAttribute('data-filter');
      bar.querySelectorAll('[data-filter]').forEach(function(x){x.classList.toggle('is-active',x===b);});
    }else if(b.hasAttribute('data-sort')){
      var s=b.getAttribute('data-sort');
      if(sort===s){sort='';b.classList.remove('is-active');}
      else{sort=s;bar.querySelectorAll('[data-sort]').forEach(function(x){x.classList.toggle('is-active',x===b);});}
    }
    apply();
  });
})();
</script>'''

# ---------------------------------------------------------------- page: home
def cat_prose(c):
    """Keyword-rich descriptive paragraph for a category page (KA/EN/RU)."""
    no, size, key = c["no"], c["size"], c["key"]
    ka_sz = f"რულონის ზომა {size}. " if size else ""
    en_sz = f"Roll size {size}. " if size else ""
    ru_sz = f"Размер рулона {size}. " if size else ""
    if key == "paintable":
        ka = (f"შესაღები ფლიზელინი (#{no}) — საღებავისთვის მზა ზედაპირი, რომელსაც სასურველ ფერში "
              f"შეღებავთ და საჭიროებისას ხელახლა გადააფერადებთ. {ka_sz}ევროდეკორი გთავაზობთ ფლიზელინსა "
              f"და შპალერს საუკეთესო ფასად თბილისში, აკაკი წერეთლის გამზირი 130. ხელმისაწვდომია მიწოდება.")
        en = (f"Paintable flizeline #{no} has a ready-to-paint surface you can colour in any shade and "
              f"repaint later. {en_sz}Eurodecor offers flizeline and wallpaper at the best prices in "
              f"Tbilisi, 130 Akaki Tsereteli Ave. Delivery available.")
        ru = (f"Флизелин под покраску #{no} — поверхность, готовая к покраске в любой цвет с возможностью "
              f"перекраски. {ru_sz}«Евродекор» предлагает флизелин и обои по лучшим ценам в Тбилиси, "
              f"проспект Акакия Церетели 130. Доступна доставка.")
    elif key == "glue":
        ka = ("შპალერის წებო — უნივერსალური წებო ყველა ტიპის შპალერისთვის. ადვილად იხსნება, ძლიერი "
              "შეჭიდულობით; დაახლოებით 70–75 მ² დაფარვა. ევროდეკორში იყიდება შპალერთან ერთად საუკეთესო "
              "ფასად, თბილისში, აკაკი წერეთლის გამზირი 130.")
        en = ("Wallpaper glue — a universal adhesive for all wallpaper types. Easy to mix, strong hold, "
              "covers roughly 70–75 m². Available at Eurodecor alongside your wallpaper at the best price, "
              "130 Akaki Tsereteli Ave, Tbilisi.")
        ru = ("Клей для обоев — универсальный клей для всех типов обоев. Легко разводится, прочное "
              "сцепление, покрытие примерно 70–75 м². В «Евродекор» — вместе с обоями по лучшей цене, "
              "Тбилиси, проспект Акакия Церетели 130.")
    else:  # wallpaper
        ka = (f"ეს შპალერი (#{no}) დამზადებულია ვინილისგან ფლიზელინის ბაზაზე — რეცხვადი და ტენგამძლე, "
              f"ადვილად გასაკრავი. {ka_sz}შესანიშნავი არჩევანია საძინებლის, მისაღებისა თუ დერეფნის "
              f"კედლებისთვის. ევროდეკორში შპალერების დიდი არჩევანი გელოდებათ საუკეთესო ფასად, პირდაპირ "
              f"ქარხნიდან. მოგვინახულეთ თბილისში, აკაკი წერეთლის გამზირი 130, ან შეუკვეთეთ მიწოდებით "
              f"საქართველოს მასშტაბით.")
        en = (f"Wallpaper #{no} is made of vinyl on a non-woven (flizeline) base — washable, "
              f"moisture-resistant and easy to hang. {en_sz}A great choice for bedrooms, living rooms and "
              f"hallways. At Eurodecor you'll find a huge selection of wallpaper at the best prices, "
              f"factory-direct. Visit us in Tbilisi at 130 Akaki Tsereteli Ave, or order with delivery "
              f"across Georgia.")
        ru = (f"Обои #{no} — винил на флизелиновой основе: моющиеся, влагостойкие и лёгкие в поклейке. "
              f"{ru_sz}Отличный выбор для спальни, гостиной и коридора. В «Евродекор» — большой выбор обоев "
              f"по лучшим ценам, напрямую с фабрики. Приходите в Тбилиси, проспект Акакия Церетели 130, "
              f"или закажите доставку по Грузии.")
    return f'<div class="cat-desc">{i18n(ka, en, "p", ru=ru)}</div>'


def foot_about():
    """Small, low-key SEO blurb for the footer (KA/EN/RU)."""
    ka = ("ევროდეკორი — შპალერების მაღაზია თბილისში. ვინილის შპალერი ფლიზელინის ბაზაზე, შესაღები "
          "ფლიზელინი და შპალერის წებო საუკეთესო ფასად, პირდაპირ ქარხნიდან. რეცხვადი, ტენგამძლე, "
          "ადვილად გასაკრავი. მიწოდება საქართველოს მასშტაბით.")
    en = ("Eurodecor — wallpaper store in Tbilisi. Vinyl wallpaper on a flizeline base, paintable "
          "flizeline and wallpaper glue at the best prices, factory-direct. Washable, moisture-resistant, "
          "easy to hang. Delivery across Georgia.")
    ru = ("«Евродекор» — магазин обоев в Тбилиси. Виниловые обои на флизелиновой основе, флизелин под "
          "покраску и клей для обоев по лучшим ценам, напрямую с фабрики. Моющиеся, влагостойкие, "
          "легко клеить. Доставка по Грузии.")
    return f'<p class="foot-about">{i18n(ka, en, "span", ru=ru)}</p>'


# ---------------------------------------------------------------- Black Friday mode (date-gated)
BF_N = 0  # number of framed images, set in main()

BF_GATE = '''<script>
(function(){try{
  var p=new URLSearchParams(location.search),f=p.get('bf'),on;
  if(f==='1')on=true;else if(f==='0')on=false;
  else{var t=new Date(Date.now()+14400000);var y=t.getUTCFullYear(),m=t.getUTCMonth()+1,d=t.getUTCDate();on=(y===2026&&m===11&&d>=23&&d<=29);}
  if(on){var h=document.documentElement;h.classList.add('bf');if(/(^|\\/)(index\\.html)?$/.test(location.pathname))h.classList.add('bf-home');}
}catch(e){}})();
</script>'''

BF_JS = '''<script>
(function(){
  if(!document.documentElement.classList.contains('bf-home'))return;
  document.querySelectorAll('.bf-gallery img[data-src]').forEach(function(im){im.src=im.getAttribute('data-src');im.removeAttribute('data-src');});
  try{
    var pop=document.getElementById('bfPop');
    if(pop){
      if(!sessionStorage.getItem('bfpop'))pop.classList.add('show');
      var close=function(){pop.classList.remove('show');try{sessionStorage.setItem('bfpop','1');}catch(e){}};
      var x=document.getElementById('bfPopX');if(x)x.addEventListener('click',close);
      pop.addEventListener('click',function(e){if(e.target===pop)close();});
    }
  }catch(e){}
})();
</script>'''

def bf_card():
    return f'''<a class="bf-card" href="black-friday.html" aria-label="Black Friday">
  <span class="bf-card-main">
    <span class="bf-card-tag">BLACK FRIDAY</span>
    <span class="bf-card-offer">{i18n("ფლიზელინის შპალერი","Flizeline wallpaper","span",ru="Флизелиновые обои")} — <b>40₾</b> <s>70₾</s></span>
    <span class="bf-card-date">{i18n("23–29 ნოემბერი · მხოლოდ 7 დღე","Nov 23–29 · only 7 days","span",ru="23–29 ноября · только 7 дней")}</span>
  </span>
  <span class="bf-card-btn">{i18n("ნახეთ კოლექცია","View collection","span",ru="Смотреть коллекцию")} <span aria-hidden="true">→</span></span>
</a>'''

def bf_cat_card():
    return f'''<a class="bf-cat" href="black-friday.html" aria-label="Black Friday">
      <div class="bf-cat-media"><img loading="lazy" src="assets/bf/bf-01.webp" alt="Black Friday"></div>
      <div class="bf-cat-body">
        <span class="bf-cat-tag">BLACK FRIDAY</span>
        <div class="bf-cat-price"><s>70₾</s> <b>40₾</b></div>
        <span class="bf-cat-link">{i18n("ნახეთ კოლექცია","View collection","span",ru="Смотреть коллекцию")} →</span>
      </div>
    </a>'''

def bf_popup():
    return f'''<div class="bf-pop" id="bfPop" role="dialog" aria-modal="true" aria-label="Black Friday">
  <div class="bf-pop-card">
    <button class="bf-pop-x" id="bfPopX" type="button" aria-label="Close">&times;</button>
    <span class="bf-pop-tag">BLACK FRIDAY</span>
    <h2 class="bf-pop-h">{i18n("შავი პარასკევი დაიწყო","Black Friday is here","span",ru="Чёрная пятница")}</h2>
    <p class="bf-pop-price"><s>70₾</s> <b>40₾</b></p>
    <p class="bf-pop-sub">{i18n("ფლიზელინის შპალერი · 1.06×10მ · 23–29 ნოემბერი","Flizeline wallpaper · 1.06×10m · Nov 23–29","span",ru="Флизелиновые обои · 1.06×10м · 23–29 ноября")}</p>
    <a class="btn btn-gold bf-pop-btn" href="black-friday.html">{i18n("ნახეთ კოლექცია","View collection","span",ru="Смотреть коллекцию")}</a>
    <a class="bf-pop-dir" href="{esc(BIZ["maps"])}" target="_blank" rel="noopener">{icon('pin',18)}<span>{i18n("მოგვძებნეთ რუკაზე","Get directions","span",ru="Маршрут")}</span></a>
  </div>
</div>'''

def render_bf():
    items = []
    for i in range(1, BF_N + 1):
        img = f"assets/bf/bf-{i:02d}.webp"
        items.append(f'''<figure class="item" data-num="{i:02d}" data-img="{img}" tabindex="0" role="button" aria-label="#{i:02d}">
      <div class="item-img">
        <img loading="lazy" src="{img}" alt="Black Friday wallpaper {i}">
        <span class="zoom">{icon('zoom')}</span>
      </div>
      <figcaption>#{i:02d}</figcaption>
    </figure>''')
    grid = "\n".join(items) if items else f'<p class="muted">{i18n("ფოტოები მალე","Photos coming soon",ru="Фото скоро")}</p>'
    lightbox = f'''<div class="lb" id="lb" aria-hidden="true">
  <button class="lb-close" id="lb-close" aria-label="Close">{icon('close', 26)}</button>
  <button class="lb-nav lb-prev" id="lb-prev" aria-label="Previous">{icon('chevL', 30)}</button>
  <figure class="lb-stage"><img id="lb-img" src="" alt=""></figure>
  <button class="lb-nav lb-next" id="lb-next" aria-label="Next">{icon('chevR', 30)}</button>
  <div class="lb-bar"><span id="lb-cap"></span><span id="lb-count"></span></div>
</div>'''
    hero = f'''<section class="bfp-hero">
  <div class="bfp-in">
    <span class="bfp-tag">BLACK FRIDAY · EURODECOR</span>
    <h1 class="bfp-h">{i18n("შავი პარასკევი","Black Friday","span",ru="Чёрная пятница")}</h1>
    <p class="bfp-price"><s>70₾</s><b>40₾</b></p>
    <p class="bfp-sub">{i18n("ფლიზელინის შპალერი · ზომა 1.06 × 10 მ · მხოლოდ 7 დღე (23–29 ნოემბერი)","Flizeline wallpaper · 1.06 × 10 m · only 7 days (Nov 23–29)","span",ru="Флизелиновые обои · 1.06 × 10 м · только 7 дней (23–29 ноября)")}</p>
    <div class="bfp-cta">
      <a class="btn btn-gold" href="{esc(BIZ['maps'])}" target="_blank" rel="noopener">{icon('pin')}<span>{i18n("მოგვძებნეთ რუკაზე","Get directions","span",ru="Маршрут")}</span></a>
      <a class="btn btn-ghost" href="{esc(BIZ['messenger'])}" target="_blank" rel="noopener">{i18n("მოგვწერეთ","Message us","span",ru="Напишите нам")}</a>
    </div>
  </div>
</section>'''
    body = f'''{header_html()}
{hero}
{contact_bar()}
<main class="container">
  <h2 class="section-title">{i18n("Black Friday კოლექცია","Black Friday collection","span",ru="Коллекция Black Friday")}</h2>
  {leaf_div(center=True)}
  <p class="bfp-note">{i18n("დააჭირეთ ფოტოს გასადიდებლად და დაათვალიერეთ ერთმანეთის მიყოლებით","Tap a photo to open it and browse one by one","span",ru="Нажмите на фото, чтобы открыть и листать по одному")}</p>
  <div class="item-grid">
    {grid}
  </div>
  <p class="back"><a href="index.html">← {i18n("მთავარ გვერდზე","Back to home",ru="На главную")}</a></p>
</main>
{footer_html()}
{lightbox}
{LANG_JS}
{LIGHTBOX_JS}
{FAV_JS.replace("__WA__", BIZ['whatsapp'])}'''
    title_ka = "Black Friday — ფლიზელინის შპალერი 40₾ | ევროდეკორი"
    title_en = "Black Friday — Flizeline wallpaper 40₾ | Eurodecor"
    desc = "Black Friday Eurodecor — ფლიზელინის შპალერი 40₾ ნაცვლად 70₾, 23–29 ნოემბერი. თბილისი, აკაკი წერეთლის 130."
    canonical = BIZ["site_url"] + "/black-friday.html"
    og = BIZ["site_url"] + "/assets/bf/bf-01.webp"
    return f'''<!doctype html><html lang="ka" data-lang="ka"><head>
{head(title_ka, title_en, desc, canonical, og_image=og)}
</head><body>
{body}
{ANALYTICS}
</body></html>'''

BF_CSS = """
/* ===== BLACK FRIDAY — date-gated card + popup, premium on-brand ===== */
.bf-card,.bf-pop{display:none}
html.bf .bf-card{display:flex}
html.bf-home .bf-pop.show{display:flex}

/* homepage promo card */
.bf-card{max-width:1160px;margin:22px auto 4px;padding:18px 24px;gap:18px;flex-wrap:wrap;
  align-items:center;justify-content:space-between;
  background:linear-gradient(135deg,var(--plum-d),var(--royal));
  border:1px solid rgba(228,207,149,.5);border-radius:18px;color:#fff;
  box-shadow:0 16px 40px rgba(42,15,62,.28)}
.bf-card-main{display:flex;flex-direction:column;gap:3px;min-width:0}
.bf-card-tag{letter-spacing:.3em;font-size:.68rem;font-weight:600;color:var(--gold-l)}
.bf-card-offer{font-family:var(--serif);font-size:1.5rem;color:#fff}
.bf-card-offer b{color:var(--gold-l)}
.bf-card-offer s{color:rgba(255,255,255,.55);font-size:1rem;margin-left:4px}
.bf-card-date{font-size:.86rem;color:rgba(255,255,255,.75)}
.bf-card-btn{flex:none;background:linear-gradient(135deg,var(--gold-l),var(--gold));color:#3a2410;
  font-weight:700;padding:12px 20px;border-radius:999px;white-space:nowrap}
.bf-card:hover .bf-card-btn{filter:brightness(1.06)}

/* Black Friday tile inside the categories grid */
.bf-cat{display:none;flex-direction:column;border-radius:16px 16px 14px 14px;overflow:hidden;
  border:1px solid rgba(228,207,149,.6);background:linear-gradient(135deg,var(--plum-d),var(--royal));
  color:#fff;box-shadow:0 14px 34px rgba(42,15,62,.25);transition:transform .15s}
html.bf .bf-cat{display:flex}
.bf-cat:hover{transform:translateY(-3px)}
.bf-cat-media{position:relative;aspect-ratio:3/4;overflow:hidden;background:#120d08}
.bf-cat-media img{width:100%;height:100%;object-fit:cover}
.bf-cat-body{padding:16px 18px 20px;text-align:center;display:flex;flex-direction:column;gap:6px}
.bf-cat-tag{letter-spacing:.26em;font-size:.66rem;font-weight:600;color:var(--gold-l)}
.bf-cat-price{font-family:var(--serif);font-size:1.4rem}
.bf-cat-price b{color:var(--gold-l)}
.bf-cat-price s{color:rgba(255,255,255,.5);font-size:.95rem;margin-right:5px}
.bf-cat-link{font-size:.85rem;color:rgba(255,255,255,.85);font-weight:600}
.bf-cat:hover .bf-cat-link{color:var(--gold-l)}

/* dedicated Black Friday page hero */
.bfp-hero{background:linear-gradient(135deg,var(--plum-d),var(--royal));color:#fff;text-align:center;
  padding:clamp(44px,8vw,80px) 20px}
.bfp-in{max-width:760px;margin:0 auto}
.bfp-tag{display:inline-block;letter-spacing:.3em;text-indent:.3em;font-weight:600;font-size:.72rem;
  color:var(--gold-l);border:1px solid rgba(228,207,149,.45);border-radius:999px;padding:7px 15px}
.bfp-h{font-family:var(--serif);font-weight:700;font-size:clamp(2.4rem,7vw,4rem);margin:.4em 0 .05em;color:#fff}
.bfp-price{font-family:var(--serif);margin:.1em 0}
.bfp-price s{color:rgba(255,255,255,.5);font-size:clamp(1.3rem,3.4vw,2rem);margin-right:.35em}
.bfp-price b{color:var(--gold-l);font-size:clamp(2.6rem,7vw,4.2rem)}
.bfp-sub{color:rgba(255,255,255,.85);font-size:1.02rem;margin:.6em auto 0;max-width:34em}
.bfp-cta{display:flex;flex-wrap:wrap;gap:12px;justify-content:center;margin-top:24px}
.bfp-note{text-align:center;color:var(--muted);font-size:.92rem;margin:6px 0 2px}

/* popup — premium cream card */
.bf-pop{position:fixed;inset:0;z-index:120;background:rgba(42,15,62,.55);align-items:center;justify-content:center;padding:20px}
.bf-pop-card{position:relative;max-width:380px;width:100%;text-align:center;background:var(--cream);
  border:1px solid rgba(194,161,92,.6);border-radius:20px;padding:34px 26px 28px;
  box-shadow:0 30px 70px rgba(42,15,62,.4)}
.bf-pop-x{position:absolute;top:8px;right:14px;background:none;border:none;color:var(--muted);font-size:1.7rem;line-height:1;cursor:pointer}
.bf-pop-tag{display:inline-block;letter-spacing:.3em;text-indent:.3em;font-size:.66rem;font-weight:600;color:var(--gold)}
.bf-pop-h{font-family:var(--serif);font-size:1.6rem;margin:.5em 0 .1em;color:var(--plum)}
.bf-pop-price{font-family:var(--serif);margin:.1em 0}
.bf-pop-price s{color:var(--muted);margin-right:.3em;font-size:1.3rem}
.bf-pop-price b{color:var(--plum);font-size:2.6rem}
.bf-pop-sub{color:var(--muted);font-size:.9rem;margin:.4em auto 1em;max-width:26em}
.bf-pop-btn{width:100%;justify-content:center}
.bf-pop-dir{display:inline-flex;align-items:center;gap:6px;margin-top:12px;color:var(--plum);font-weight:600;font-size:.9rem}
.bf-pop-dir:hover{color:var(--royal)}
"""

# ---------------------------------------------------------------- New Year mode (manual on/off)
NEW_YEAR = False      # master switch: set to False, then rebuild + push, to END the promo
NY_N = 0              # number of framed images, set in main()
NY_GROUPS = []        # price tiers [{"new":int,"old":int,"imgs":[{"n":int,"img":str}]}], set in main()
_NY_DEF = "true" if NEW_YEAR else "false"

NY_GATE = (r'''<script>
(function(){try{
  var p=new URLSearchParams(location.search),f=p.get('ny'),on;
  if(f==='1')on=true;else if(f==='0')on=false;else on=__DEF__;
  if(on){var h=document.documentElement;h.classList.add('ny');if(/(^|\/)(index\.html)?$/.test(location.pathname))h.classList.add('ny-home');}
}catch(e){}})();
</script>''').replace('__DEF__', _NY_DEF)

NY_JS = '''<script>
(function(){
  if(!document.documentElement.classList.contains('ny-home'))return;
  try{
    var pop=document.getElementById('nyPop');
    if(pop){
      if(!sessionStorage.getItem('nypop')){
        setTimeout(function(){pop.classList.add('show');try{sessionStorage.setItem('nypop','1');}catch(e){}},2200);
      }
      var close=function(){pop.classList.remove('show');};
      var x=document.getElementById('nyPopX');if(x)x.addEventListener('click',close);
      pop.addEventListener('click',function(e){if(e.target===pop)close();});
    }
  }catch(e){}
})();
</script>'''

def ny_card():
    return f'''<a class="ny-card" href="new-year.html" aria-label="New Year 2027">
  <span class="ny-card-main">
    <span class="ny-card-tag">❄ NEW YEAR 2027 ❄</span>
    <span class="ny-card-offer">{i18n("შპალერები","Wallpapers","span",ru="Обои")} <b>{i18n("20₾-დან","from 20₾","span",ru="от 20₾")}</b> · {i18n("−50%-მდე","up to −50%","span",ru="до −50%")}</span>
    <span class="ny-card-date">{i18n("შეხვდი ახალ წელს განახლებულ სახლში","Meet the New Year in a renewed home","span",ru="Встречайте Новый год в обновлённом доме")}</span>
  </span>
  <span class="ny-card-btn">{i18n("ნახეთ კოლექცია","View collection","span",ru="Смотреть коллекцию")} <span aria-hidden="true">→</span></span>
</a>'''

def ny_cat_card():
    return f'''<a class="ny-cat" href="new-year.html" aria-label="New Year 2027">
      <div class="ny-cat-media"><img loading="lazy" src="assets/ny/ny-01.webp" alt="New Year 2027"></div>
      <div class="ny-cat-body">
        <span class="ny-cat-tag">❄ {i18n("−50%-მდე","up to −50%","span",ru="до −50%")}</span>
        <div class="ny-cat-price"><b>{i18n("20₾-დან","from 20₾","span",ru="от 20₾")}</b></div>
        <span class="ny-cat-link">{i18n("ნახეთ კოლექცია","View collection","span",ru="Смотреть коллекцию")} →</span>
      </div>
    </a>'''

def ny_popup():
    return f'''<div class="ny-pop" id="nyPop" role="dialog" aria-modal="true" aria-label="New Year 2027">
  <div class="ny-pop-card">
    <button class="ny-pop-x" id="nyPopX" type="button" aria-label="Close">&times;</button>
    <span class="ny-pop-tag">❄ NEW YEAR 2027 ❄</span>
    <h2 class="ny-pop-h">{i18n("შეხვდი ახალ 2027 წელს განახლებულ სახლში","Meet the New 2027 in a renewed home","span",ru="Встречайте Новый 2027 год в обновлённом доме")}</h2>
    <p class="ny-pop-price"><b>{i18n("20₾-დან","from 20₾","span",ru="от 20₾")}</b></p>
    <p class="ny-pop-sub"><span class="ny-chip">{i18n("ფასდაკლება −50%-მდე","up to −50% off","span",ru="скидка до −50%")}</span></p>
    <a class="btn btn-gold ny-pop-btn" href="new-year.html">{i18n("ნახეთ კოლექცია","View collection","span",ru="Смотреть коллекцию")}</a>
    <a class="ny-pop-dir" href="{esc(BIZ["maps"])}" target="_blank" rel="noopener">{icon('pin',18)}<span>{i18n("მოგვძებნეთ რუკაზე","Get directions","span",ru="Маршрут")}</span></a>
  </div>
</div>'''

def render_ny():
    def _fig(n, img):
        return f'''<figure class="item" data-num="{n:02d}" data-img="{img}" tabindex="0" role="button" aria-label="#{n:02d}">
      <div class="item-img">
        <img loading="lazy" src="{img}" alt="New Year wallpaper {n}">
        <span class="zoom">{icon('zoom')}</span>
      </div>
      <figcaption>#{n:02d}</figcaption>
    </figure>'''
    if NY_GROUPS:
        sections = []
        for g in NY_GROUPS:
            cnt = len(g["imgs"])
            count_lbl = i18n(f"{cnt} დიზაინი", f"{cnt} designs", "span", ru=f"{cnt} дизайна")
            figs = "\n".join(_fig(it["n"], it["img"]) for it in g["imgs"])
            sections.append(f'''<div class="ny-tier">
    <span class="ny-tier-price"><b>{g["new"]}₾</b> <s>{g["old"]}₾</s></span>
    <span class="ny-tier-count">{count_lbl}</span>
  </div>
  <div class="item-grid">
    {figs}
  </div>''')
        grid = "\n".join(sections)
    else:
        grid = f'<p class="muted">{i18n("ფოტოები მალე","Photos coming soon",ru="Фото скоро")}</p>'
    lightbox = f'''<div class="lb" id="lb" aria-hidden="true">
  <button class="lb-close" id="lb-close" aria-label="Close">{icon('close', 26)}</button>
  <button class="lb-nav lb-prev" id="lb-prev" aria-label="Previous">{icon('chevL', 30)}</button>
  <figure class="lb-stage"><img id="lb-img" src="" alt=""></figure>
  <button class="lb-nav lb-next" id="lb-next" aria-label="Next">{icon('chevR', 30)}</button>
  <div class="lb-bar"><span id="lb-cap"></span><span id="lb-count"></span></div>
</div>'''
    hero = f'''<section class="nyp-hero">
  <div class="nyp-in">
    <span class="nyp-tag">❄ NEW YEAR 2027 · EURODECOR ❄</span>
    <h1 class="nyp-h">{i18n("შეხვდი ახალ 2027 წელს განახლებულ სახლში","Meet the New 2027 in a renewed home","span",ru="Встречайте Новый 2027 год в обновлённом доме")}</h1>
    <p class="nyp-price"><b>{i18n("შპალერები 20₾-დან","Wallpapers from 20₾","span",ru="Обои от 20₾")}</b></p>
    <p class="nyp-sub">{i18n("საახალწლო ფასდაკლება −50%-მდე · ზომა 1.06 × 10 მ","New Year sale up to −50% · size 1.06 × 10 m","span",ru="Новогодняя распродажа до −50% · размер 1.06 × 10 м")}</p>
    <div class="nyp-cta">
      <a class="btn btn-gold" href="{esc(BIZ['maps'])}" target="_blank" rel="noopener">{icon('pin')}<span>{i18n("მოგვძებნეთ რუკაზე","Get directions","span",ru="Маршрут")}</span></a>
      <a class="btn btn-ghost" href="{esc(BIZ['messenger'])}" target="_blank" rel="noopener">{i18n("მოგვწერეთ","Message us","span",ru="Напишите нам")}</a>
    </div>
  </div>
</section>'''
    body = f'''{header_html()}
{hero}
{contact_bar()}
<main class="container">
  <h2 class="section-title">{i18n("საახალწლო კოლექცია","New Year collection","span",ru="Новогодняя коллекция")}</h2>
  {leaf_div(center=True)}
  <p class="nyp-note">{i18n("ფასდაკლებული ფასებით დაჯგუფებული · დააჭირეთ ფოტოს გასადიდებლად","Grouped by discounted price · tap a photo to enlarge","span",ru="Сгруппировано по цене со скидкой · нажмите на фото")}</p>
  {grid}
  <p class="back"><a href="index.html">← {i18n("მთავარ გვერდზე","Back to home",ru="На главную")}</a></p>
</main>
{footer_html()}
{lightbox}
{LANG_JS}
{LIGHTBOX_JS}
{FAV_JS.replace("__WA__", BIZ['whatsapp'])}'''
    title_ka = "საახალწლო ფასდაკლება — შპალერი 20₾-დან | ევროდეკორი"
    title_en = "New Year Sale — wallpaper from 20₾ | Eurodecor"
    desc = "საახალწლო ფასდაკლება Eurodecor-ში — შპალერები 20₾-დან, −50%-მდე. თბილისი, აკაკი წერეთლის 130."
    canonical = BIZ["site_url"] + "/new-year.html"
    og = BIZ["site_url"] + "/assets/ny/ny-01.webp"
    return f'''<!doctype html><html lang="ka" data-lang="ka"><head>
{head(title_ka, title_en, desc, canonical, og_image=og)}
</head><body>
{body}
{ANALYTICS}
</body></html>'''

NY_CSS = """
/* ===== NEW YEAR 2027 — manual-gated card + popup, red/gold/snow ===== */
.ny-card,.ny-pop{display:none}
html.ny .ny-card{display:flex}
html.ny-home .ny-pop.show{display:flex}

/* new-year.html price-tier headers */
.ny-tier{display:flex;align-items:baseline;gap:14px;flex-wrap:wrap;
  margin:34px 0 2px;padding:10px 18px;border-radius:14px;
  background:linear-gradient(135deg,#8c121e,#b01c2a);
  border:1px solid rgba(230,205,138,.5);box-shadow:0 10px 26px rgba(140,18,30,.22)}
.ny-tier:first-of-type{margin-top:18px}
.ny-tier-price{font-family:var(--serif);font-size:1.7rem;line-height:1;color:#fff}
.ny-tier-price b{color:#e6cd8a;font-weight:700}
.ny-tier-price s{font-size:1.05rem;color:rgba(255,255,255,.62);text-decoration-thickness:2px;margin-left:4px}
.ny-tier-count{margin-left:auto;font-size:.82rem;letter-spacing:.08em;
  color:#e6cd8a;text-transform:uppercase;font-weight:600}
@media(max-width:560px){.ny-tier-count{margin-left:0}}

/* homepage promo card */
.ny-card{max-width:1160px;margin:22px auto 4px;padding:18px 24px;gap:18px;flex-wrap:wrap;
  align-items:center;justify-content:space-between;
  background:linear-gradient(135deg,#8c121e,#b01c2a);
  border:1px solid rgba(230,205,138,.55);border-radius:18px;color:#fff;
  box-shadow:0 16px 40px rgba(140,18,30,.28)}
.ny-card-main{display:flex;flex-direction:column;gap:3px;min-width:0}
.ny-card-tag{letter-spacing:.3em;font-size:.68rem;font-weight:600;color:#e6cd8a}
.ny-card-offer{font-family:var(--serif);font-size:1.5rem;color:#fff}
.ny-card-offer b{color:#e6cd8a}
.ny-card-date{font-size:.86rem;color:rgba(255,255,255,.8)}
.ny-card-btn{flex:none;background:linear-gradient(135deg,#e6cd8a,#c6a04a);color:#4a1410;
  font-weight:700;padding:12px 20px;border-radius:999px;white-space:nowrap}
.ny-card:hover .ny-card-btn{filter:brightness(1.06)}

/* tile inside the categories grid */
.ny-cat{display:none;flex-direction:column;border-radius:16px 16px 14px 14px;overflow:hidden;
  border:1px solid rgba(230,205,138,.6);background:linear-gradient(135deg,#8c121e,#b01c2a);
  color:#fff;box-shadow:0 14px 34px rgba(140,18,30,.25);transition:transform .15s}
html.ny .ny-cat{display:flex}
.ny-cat:hover{transform:translateY(-3px)}
.ny-cat-media{position:relative;aspect-ratio:3/4;overflow:hidden;background:#7a0f1a}
.ny-cat-media img{width:100%;height:100%;object-fit:cover}
.ny-cat-body{padding:16px 18px 20px;text-align:center;display:flex;flex-direction:column;gap:6px}
.ny-cat-tag{letter-spacing:.2em;font-size:.66rem;font-weight:600;color:#e6cd8a}
.ny-cat-price{font-family:var(--serif);font-size:1.4rem}
.ny-cat-price b{color:#e6cd8a}
.ny-cat-link{font-size:.85rem;color:rgba(255,255,255,.85);font-weight:600}
.ny-cat:hover .ny-cat-link{color:#e6cd8a}

/* dedicated New Year page hero */
.nyp-hero{background:linear-gradient(135deg,#8c121e,#b01c2a);color:#fff;text-align:center;
  padding:clamp(44px,8vw,80px) 20px}
.nyp-in{max-width:760px;margin:0 auto}
.nyp-tag{display:inline-block;letter-spacing:.24em;text-indent:.24em;font-weight:600;font-size:.72rem;
  color:#e6cd8a;border:1px solid rgba(230,205,138,.45);border-radius:999px;padding:7px 15px}
.nyp-h{font-family:var(--serif);font-weight:700;font-size:clamp(2rem,6vw,3.3rem);margin:.4em 0 .1em;color:#fff}
.nyp-price{font-family:var(--serif);margin:.1em 0}
.nyp-price b{color:#e6cd8a;font-size:clamp(2rem,6vw,3.2rem)}
.nyp-sub{color:rgba(255,255,255,.88);font-size:1.02rem;margin:.6em auto 0;max-width:36em}
.nyp-cta{display:flex;flex-wrap:wrap;gap:12px;justify-content:center;margin-top:24px}
.nyp-note{text-align:center;color:var(--muted);font-size:.92rem;margin:6px 0 2px}

/* popup — cream card */
.ny-pop{position:fixed;inset:0;z-index:120;background:rgba(80,10,18,.55);align-items:center;justify-content:center;padding:20px}
.ny-pop-card{position:relative;max-width:384px;width:100%;text-align:center;background:var(--cream,#f8f2e4);
  border:1px solid rgba(198,160,74,.6);border-radius:20px;padding:34px 26px 28px;
  box-shadow:0 30px 70px rgba(80,10,18,.4)}
.ny-pop-x{position:absolute;top:8px;right:14px;background:none;border:none;color:#9a7b5a;font-size:1.7rem;line-height:1;cursor:pointer}
.ny-pop-tag{display:inline-block;letter-spacing:.24em;text-indent:.24em;font-size:.66rem;font-weight:600;color:#b8901f}
.ny-pop-h{font-family:var(--serif);font-size:1.5rem;margin:.5em 0 .25em;color:#8c121e;line-height:1.25}
.ny-pop-price{font-family:var(--serif);margin:.1em 0}
.ny-pop-price b{color:#b01c2a;font-size:2.4rem}
.ny-pop-sub{margin:.5em auto 1em}
.ny-chip{display:inline-block;background:#b01c2a;color:#fff;font-weight:700;font-size:.9rem;
  padding:6px 14px;border-radius:999px;letter-spacing:.02em}
.ny-pop-btn{width:100%;justify-content:center}
.ny-pop-dir{display:inline-flex;align-items:center;gap:6px;margin-top:12px;color:#8c121e;font-weight:600;font-size:.9rem}
.ny-pop-dir:hover{color:#b01c2a}
"""

# ---------------------------------------------------------------- Sale collection (year-round, no holiday look)
SALE_SRC = r"D:\Eurodecor\New Year Campaign ad"
SALE_TIERS = [(40, 20), (65, 40), (70, 50), (75, 60), (85, 60)]   # (old, new) = the "(Raw)" folders
SALE_GROUPS = []      # set in main()

def sale_cat_card():
    """The sale collection as a normal category card."""
    if not SALE_GROUPS:
        return ""
    lo = min(g["new"] for g in SALE_GROUPS)
    n = sum(len(g["imgs"]) for g in SALE_GROUPS)
    return f"""<a class="cat-card" href="sale.html" data-type="wallpaper" data-price="{lo}" data-sale="1" data-new="0">
      <div class="cat-thumb"><span class="badge">{i18n("ფასდაკლება","Sale",ru="Скидка")}</span>
        <img loading="lazy" decoding="async" width="520" height="693" src="assets/sale/card.webp" alt="Wallpaper on sale">
      </div>
      <div class="cat-body">
        <span class="cat-type">{i18n("შპალერი","Wallpaper",ru="Обои")}</span>
        <div class="price-wrap"><span class="new">{i18n(f"{lo} ₾-დან",f"from {lo} ₾","span",ru=f"от {lo} ₾")}</span></div>
        <span class="cat-size">1.06m × 10m · {i18n(f"{n} ფოტო",f"{n} photos","span",ru=f"{n} фото")}</span>
      </div>
    </a>"""

def render_sale():
    lo = min(g["new"] for g in SALE_GROUPS)
    hi = max(g["new"] for g in SALE_GROUPS)
    sections = []
    for g in SALE_GROUPS:
        cnt = len(g["imgs"])
        figs = "\n".join(f"""<figure class="item" data-num="{it['n']:02d}" data-cap="#{it['n']:02d} · {g['new']} ₾" data-img="{it['img']}" tabindex="0" role="button" aria-label="#{it['n']:02d}, {g['new']} ₾">
      <div class="item-img">
        <img loading="lazy" src="{it['img']}" alt="Wallpaper {it['n']:02d}, {g['new']} ₾">
        <span class="zoom">{icon('zoom')}</span>
      </div>
      <figcaption>#{it['n']:02d} · {g['new']} ₾</figcaption>
    </figure>""" for it in g["imgs"])
        sections.append(f"""<div class="sale-tier">
    <span class="sale-tier-price"><b>{g['new']} ₾</b> <s>{g['old']} ₾</s></span>
    <span class="sale-tier-count">{i18n(f"{cnt} ფოტო", f"{cnt} photos", "span", ru=f"{cnt} фото")}</span>
  </div>
  <div class="item-grid">
    {figs}
  </div>""")
    grid = "\n".join(sections)
    body = f"""{header_html()}
{contact_bar()}
<main class="container">
  <section class="cat-head">
    <nav class="crumb"><a href="index.html">{i18n("მთავარი","Home",ru="Главная")}</a> <span>/</span> {i18n("ფასდაკლება","Sale","span",ru="Скидка")}</nav>
    <h1 class="cat-title">{i18n("ფასდაკლებული შპალერები","Wallpaper on sale","span",ru="Обои со скидкой")}</h1>
    {leaf_div(center=True)}
    <div class="cat-price"><span class="new">{lo}–{hi} ₾</span></div>
    <p class="cat-size-big">{i18n("ზომა 1.06 × 10 მ","Size 1.06 × 10 m","span",ru="Размер 1.06 × 10 м")}</p>
    <p class="order-hint">{i18n("ფოტოები დაჯგუფებულია ფასით. დააჭირეთ ფოტოს გასადიდებლად.","Photos are grouped by price. Tap a photo to enlarge it.",ru="Фото сгруппированы по цене. Нажмите на фото, чтобы увеличить.")}</p>
  </section>
  {grid}
  <p class="back"><a href="index.html">← {i18n("ყველა კატეგორია","All categories",ru="Все категории")}</a></p>
</main>
{footer_html()}
<div class="lb" id="lb" aria-hidden="true">
  <button class="lb-close" id="lb-close" aria-label="Close">{icon('close', 26)}</button>
  <button class="lb-nav lb-prev" id="lb-prev" aria-label="Previous">{icon('chevL', 30)}</button>
  <figure class="lb-stage"><img id="lb-img" src="" alt=""></figure>
  <button class="lb-nav lb-next" id="lb-next" aria-label="Next">{icon('chevR', 30)}</button>
  <div class="lb-bar"><span id="lb-cap"></span><span id="lb-count"></span></div>
</div>
{LANG_JS}
{LIGHTBOX_JS}
{FAV_JS.replace("__WA__", BIZ['whatsapp'])}"""
    desc = f"ფასდაკლებული შპალერები Eurodecor-ში — {lo} ₾-დან. ზომა 1.06 × 10 მ. თბილისი, აკაკი წერეთლის 130."
    return f"""<!doctype html><html lang="ka" data-lang="ka"><head>
{head(f"ფასდაკლებული შპალერები {lo} ₾-დან — ევროდეკორი", f"Wallpaper on sale from {lo} ₾ — Eurodecor", desc, BIZ["site_url"] + "/sale.html", og_image=BIZ["site_url"] + "/assets/sale/sale-01.webp")}
</head><body>
{body}
{ANALYTICS}
</body></html>"""

def redirect_page(to):
    return f"""<!doctype html><html lang="ka"><head><meta charset="utf-8">
<title>ევროდეკორი</title>
<link rel="canonical" href="{BIZ['site_url']}/{to}">
<script>location.replace('{to}'+location.search+location.hash)</script>
<meta http-equiv="refresh" content="0;url={to}">
</head><body><a href="{to}">ევროდეკორი</a></body></html>"""

SALE_CSS = """
/* ===== sale collection ===== */
.sale-tier{display:flex;align-items:baseline;gap:14px;margin:38px 0 14px;padding-bottom:10px;border-bottom:1px solid var(--line)}
.sale-tier-price b{font-family:var(--serif);color:var(--plum);font-size:1.8rem;line-height:1}
.sale-tier-price s{color:var(--muted);font-size:1.05rem;margin-left:6px}
.sale-tier-count{margin-left:auto;color:var(--muted);font-size:.9rem}
/* ===== holiday snow (home page) ===== */
.snow{position:fixed;inset:0;width:100%;height:100%;z-index:35;pointer-events:none}
"""

# ---------------------------------------------------------------- holiday snow: home page only, ends by itself
SNOW_UNTIL = "2027-01-15T00:00:00+04:00"   # last day = 14 January, Tbilisi time. ?snow=1 / ?snow=0 to preview

def snow_html():
    return """<script>
(function(){
  var f=new URLSearchParams(location.search).get('snow'),end=Date.parse('__END__');
  if(f==='0'||(f!=='1'&&Date.now()>=end))return;
  if(matchMedia('(prefers-reduced-motion: reduce)').matches)return;
  var c=document.createElement('canvas'),x=c.getContext('2d');if(!x)return;
  c.className='snow';c.style.cssText='position:fixed;left:0;top:0;width:100%;height:100%;z-index:35;pointer-events:none';c.setAttribute('aria-hidden','true');document.body.appendChild(c);
  var W,H,D,fl=[],last=0,raf=0;
  function size(){D=Math.min(devicePixelRatio||1,2);W=c.clientWidth;H=c.clientHeight;c.width=W*D;c.height=H*D;}
  function make(top){var r=Math.random();return {x:Math.random()*W,y:top?-20:Math.random()*H,r:4+r*5,v:16+r*22,
    s:6+Math.random()*12,p:Math.random()*6.3,a:Math.random()*6.3,w:(Math.random()-.5)*.5,o:.55+r*.4};}
  function arms(r){x.beginPath();for(var i=0;i<6;i++){var a=i*Math.PI/3,k=Math.cos(a),n=Math.sin(a);
    x.moveTo(0,0);x.lineTo(k*r,n*r);
    for(var j=-1;j<2;j+=2){var b=a+j*.8;x.moveTo(k*r*.55,n*r*.55);x.lineTo(k*r*.55+Math.cos(b)*r*.35,n*r*.55+Math.sin(b)*r*.35);}}x.stroke();}
  function draw(t){
    raf=requestAnimationFrame(draw);
    var d=Math.min((t-last)/1000,.05);last=t;
    x.setTransform(D,0,0,D,0,0);x.clearRect(0,0,W,H);x.lineCap='round';
    for(var i=0;i<fl.length;i++){var q=fl[i];q.y+=q.v*d;q.p+=d*.7;q.a+=q.w*d;
      if(q.y>H+20)q=fl[i]=make(1);
      x.save();x.translate(q.x+Math.sin(q.p)*q.s,q.y);x.rotate(q.a);x.globalAlpha=q.o;
      x.strokeStyle='rgba(120,92,160,.55)';x.lineWidth=2.6;arms(q.r);
      x.strokeStyle='#fff';x.lineWidth=1.3;arms(q.r);x.restore();}
  }
  size();for(var i=0,n=W<700?14:34;i<n;i++)fl.push(make(0));
  addEventListener('resize',size);
  document.addEventListener('visibilitychange',function(){cancelAnimationFrame(raf);if(!document.hidden){last=performance.now();raf=requestAnimationFrame(draw);}});
  last=performance.now();raf=requestAnimationFrame(draw);
})();
</script>""".replace("__END__", SNOW_UNTIL)

def render_home(cats):
    cards = []
    for c in cats:
        first_img = c.get("thumb", "assets/img/logo.webp")
        badge = f'<span class="badge">{i18n("ფასდაკლება","Sale",ru="Скидка")}</span>' if c["old"] else ""
        new_badge = f'<span class="badge-new">{i18n("ახალი","New",ru="Новинка")}</span>' if c.get("has_new") else ""
        pv = price_num(c["new"]) or 0
        cards.append(f'''<a class="cat-card" href="category-{c['no']}.html" data-type="{c['key']}" data-price="{pv}" data-sale="{1 if c['old'] else 0}" data-new="{1 if c.get('has_new') else 0}">
      <div class="cat-thumb">{badge}{new_badge}
        <img loading="lazy" decoding="async" width="520" height="693" src="{first_img}" alt="{esc(c['type_en'])} {c['no']}">
      </div>
      <div class="cat-body">
        <span class="cat-type">{i18n(c['type_ka'], c['type_en'],ru=c['type_ru'])}</span>
        <div class="price-wrap"><span class="ka">{price_html(c["old"], c["new"], "ka")}</span><span class="en">{price_html(c["old"], c["new"], "en")}</span><span class="ru">{price_html(c["old"], c["new"], "ru")}</span></div>
        <span class="cat-size">{esc(c['size'])} · #{c['no']}</span>
      </div>
    </a>''')
    grid = "\n".join(cards)

    # filter/sort bar — only the dimensions the catalog actually carries: type, sale, price
    type_labels = {
        "wallpaper": ("შპალერი", "Wallpaper", "Обои"),
        "paintable": ("შესაღები", "Paintable", "Под покраску"),
        "glue":      ("წებო", "Glue", "Клей"),
    }
    present = [k for k in ("wallpaper", "paintable", "glue") if any(c["key"] == k for c in cats)]
    chips = [f'<button type="button" class="chip is-active" data-filter="all">{i18n("ყველა","All",ru="Все")}</button>']
    for k in present:
        ka, en, ru = type_labels[k]
        chips.append(f'<button type="button" class="chip" data-filter="{k}">{i18n(ka, en, ru=ru)}</button>')
    if any(c.get("has_new") for c in cats):
        chips.append(f'<button type="button" class="chip chip-new" data-filter="new">{i18n("ახალი კოლექცია","New collection",ru="Новинки")}</button>')
    if any(c["old"] for c in cats):
        chips.append(f'<button type="button" class="chip chip-sale" data-filter="sale">{i18n("ფასდაკლება","On sale",ru="Скидка")}</button>')
    filter_bar = f'''<div class="filter-bar" id="filterBar">
    <div class="chip-row">{"".join(chips)}</div>
    <div class="chip-row sort-row">
      <span class="sort-label">{i18n("დახარისხება","Sort",ru="Сортировка")}</span>
      <button type="button" class="chip" data-sort="price-asc">{i18n("იაფი ჯერ","Price ↑",ru="Сначала дешёвые")}</button>
      <button type="button" class="chip" data-sort="price-desc">{i18n("ძვირი ჯერ","Price ↓",ru="Сначала дорогие")}</button>
    </div>
  </div>'''
    hero = f'''<section class="hero">
    {sprig_svg()}
    <div class="hero-grid">
      <div class="hero-copy">
        <span class="hero-over">{i18n("· 25 წლიანი გამოცდილება ·","· EST. 25 YEARS ·","span",ru="· 25 ЛЕТ ОПЫТА ·")}</span>
        <h1>{i18n("ევროდეკორი","Eurodecor","span",ru="Евродекор")}</h1>
        {leaf_div(light=True)}
        <p class="hero-sub">{i18n("შპალერების მაღაზია","Wallpaper Store","span",ru="Магазин обоев")}</p>
        <p class="hero-usp">{i18n("პირდაპირ ქარხნიდან · საუკეთესო ფასები თბილისში · დიდი არჩევანი","Factory-direct · best prices in Tbilisi · huge selection","span",ru="Напрямую с фабрики · лучшие цены в Тбилиси · огромный выбор")}</p>
        <div class="hero-cta">
          <a class="btn btn-gold" href="https://wa.me/{esc(BIZ['whatsapp'])}" target="_blank" rel="noopener">{icon('chat')}<span>{i18n("მოგვწერეთ","Message us",ru="Напишите нам")}</span></a>
          <a class="btn btn-ghost" href="#categories">{i18n("კატალოგის ნახვა","Browse catalog",ru="Смотреть каталог")}</a>
        </div>
      </div>
      <div class="hero-art"><img src="assets/img/hero.webp" width="1000" height="762" fetchpriority="high" decoding="async" alt="Eurodecor — ევროდეკორის შპალერები"></div>
    </div>
  </section>'''
    body = f'''{header_html()}
{bf_popup()}
{ny_popup() if NEW_YEAR else ''}
{snow_html()}
{hero}
{glue_card(cats)}
{bf_card()}
{ny_card() if NEW_YEAR else ''}
{contact_bar()}
<main class="container">
  <h2 class="section-title" id="categories">{i18n("კატეგორიები","Categories","span",ru="Категории")}</h2>
  {leaf_div(center=True)}
  {filter_bar}
  <div class="cat-grid" id="catGrid">
    {bf_cat_card()}
    {ny_cat_card() if NEW_YEAR else ''}
    {sale_cat_card()}
    {grid}
  </div>
</main>
{calc_section(cats)}
{map_section()}
{footer_html()}
{LANG_JS}
{CALC_JS}
{FAV_JS.replace("__WA__", BIZ['whatsapp'])}
{FILTER_JS}
{BF_JS}
{NY_JS if NEW_YEAR else ''}'''
    title_ka = "ევროდეკორი — შპალერების მაღაზია თბილისში"
    title_en = "Eurodecor — Wallpaper Store in Tbilisi"
    desc = "შპალერი, ვინილის შპალერი, ფლიზელინი, შესაღები შპალერი და შპალერის წებო — საუკეთესო ფასებში, პირდაპირ ქარხნიდან. თბილისი, აკაკი წერეთლის 130."
    return f'''<!doctype html><html lang="ka" data-lang="ka"><head>
{head(title_ka, title_en, desc, BIZ["site_url"] + "/", preload_img="assets/img/hero.webp", og_image=BIZ["site_url"] + "/assets/img/hero.webp")}
</head><body>
{body}
{ANALYTICS}
</body></html>'''

# ---------------------------------------------------------------- 3D model viewer
# category no -> model file in docs/assets/3d (built in D:\\Eurodecor\\Glue\\build); poster = <name>.webp
MODELS_3D = {"10": "glue-500g"}

def viewer_3d(c):
    """Rotatable 3D product box. The viewer script loads only when it is near the screen."""
    name = MODELS_3D.get(c["no"])
    if not name:
        return ""
    return f'''<section class="v3d">
    <model-viewer id="v3d" src="assets/3d/{name}.glb" poster="assets/3d/{name}.webp" alt="{esc(c['type_en'])} 3D"
      camera-controls touch-action="pan-y" auto-rotate auto-rotate-delay="1500" rotation-per-second="24deg" interaction-prompt="none"
      camera-orbit="28deg 78deg 0.72m" min-camera-orbit="auto auto 0.3m" max-camera-orbit="auto auto 0.85m" field-of-view="24deg"
      environment-image="neutral" tone-mapping="neutral" exposure="1.05" shadow-intensity="0.8" shadow-softness="1"></model-viewer>
    <p class="v3d-hint">{i18n("დაატრიალეთ და ნახეთ ყველა მხრიდან","Drag to see every side",ru="Поверните и посмотрите со всех сторон")}</p>
  </section>
  <script>(function(){{var v=document.getElementById('v3d');
    if(matchMedia('(pointer:fine)').matches)v.setAttribute('disable-zoom','');
    function go(){{var s=document.createElement('script');s.type='module';s.src='assets/3d/model-viewer.min.js';document.head.appendChild(s)}}
    if(!('IntersectionObserver' in window))return go();
    var o=new IntersectionObserver(function(e){{if(e[0].isIntersecting){{o.disconnect();go()}}}},{{rootMargin:'300px'}});o.observe(v)}})()</script>'''

# ---------------------------------------------------------------- home banner: wholesale glue
def glue_card(cats):
    """Spinning glue box + wholesale price, right under the hero. Price and size come from the catalog sheet."""
    c = next((x for x in cats if x["key"] == "glue" and x["no"] in MODELS_3D), None)
    if not c or not price_num(c["new"]):
        return ""
    return f'''<a class="gl-card" href="category-{c['no']}.html">
  <span class="gl-media"><video muted loop playsinline preload="none" poster="assets/3d/glue-spin.webp" width="480" height="540" aria-hidden="true" tabindex="-1" data-src="assets/3d/glue-spin.mp4"></video></span>
  <span class="gl-main">
    <span class="gl-tag">{i18n("საბითუმო ფასად","Wholesale price",ru="Оптовая цена")}</span>
    <span class="gl-offer">{i18n("შპალერის წებო","Wallpaper glue",ru="Клей для обоев")} <b>{price_num(c["new"])}\u00a0₾</b></span>
    <span class="gl-sub">{i18n("500 გ · 70–75 მ²","500 g · 70–75 m²",ru="500 г · 70–75 м²")}</span>
    <span class="gl-btn">{i18n("ნახეთ წებო","See the glue",ru="Смотреть клей")} <span aria-hidden="true">→</span></span>
  </span>
</a>
<script>(function(){{var v=document.querySelector('.gl-card video');
  if(!v||matchMedia('(prefers-reduced-motion:reduce)').matches||!('IntersectionObserver' in window))return;
  v.muted=true;
  new IntersectionObserver(function(e){{if(e[e.length-1].isIntersecting){{if(!v.src)v.src=v.dataset.src;var p=v.play();if(p)p.catch(function(){{}})}}else v.pause()}},{{rootMargin:'100px'}}).observe(v)}})()</script>'''

GLUE_CSS = """
/* ===== home banner: wholesale glue ===== */
.gl-card{display:flex;align-items:stretch;max-width:1160px;margin:22px auto 4px;overflow:hidden;
  background:linear-gradient(135deg,#371449,#5a2a75);border:1px solid rgba(230,205,138,.55);
  border-radius:18px;color:#fff;box-shadow:0 16px 40px rgba(70,28,93,.25)}
.gl-media{flex:none;width:200px;background:#f4ecdd;display:block}
.gl-media video{display:block;width:100%;height:100%;min-height:200px;object-fit:cover;pointer-events:none}
.gl-media video::-webkit-media-controls-start-playback-button{display:none}
.gl-main{flex:1;min-width:0;display:grid;grid-template-columns:1fr auto;column-gap:18px;align-content:center;align-items:center;padding:18px 28px}
.gl-tag{grid-column:1;font-size:.95rem;font-weight:600;color:#e6cd8a}
.gl-offer{grid-column:1;font-family:var(--serif);font-size:1.7rem;line-height:1.3}
.gl-offer b{color:#e6cd8a;white-space:nowrap}
.gl-sub{grid-column:1;font-size:.95rem;color:rgba(255,255,255,.82)}
.gl-btn{grid-column:2;grid-row:1/4;background:linear-gradient(135deg,#e6cd8a,#c6a04a);color:#3a2410;
  font-weight:700;padding:12px 20px;border-radius:999px;white-space:nowrap}
.gl-card:hover .gl-btn{filter:brightness(1.06)}
@media(max-width:1200px){.gl-card,.ny-card,.bf-card{margin-left:16px;margin-right:16px}}
@media(max-width:640px){
  .gl-media{width:40%}
  .gl-main{display:flex;flex-direction:column;align-items:flex-start;justify-content:center;gap:4px;padding:16px}
  .gl-offer{font-size:1.3rem}
  .gl-btn{margin-top:8px;padding:11px 16px;font-size:.92rem}
}
@media(max-width:350px){.gl-main{padding:14px 12px}.gl-btn{padding:12px 13px;font-size:.84rem}}
"""

# ---------------------------------------------------------------- page: category
def render_category(c):
    items = []
    for it in c["items"]:
        items.append(f'''<figure class="item" data-num="{it['num']}" data-cat="{c['no']}" data-img="{it['img']}" tabindex="0" role="button" aria-label="#{it['num']}">
      <div class="item-img">
        <img loading="lazy" src="{it['img']}" alt="{esc(c['type_en'])} #{it['num']}">
        {'<span class="item-new">' + i18n("ახალი","New",ru="Новинка") + '</span>' if it.get('is_new') else ''}
        <button type="button" class="fav" data-num="{it['num']}" aria-label="შენახვა · Save">{HEART_SVG}</button>
        <span class="zoom">{icon('zoom')}</span>
      </div>
      <figcaption>#{it['num']}</figcaption>
    </figure>''')
    grid = "\n".join(items) if items else f'<p class="muted">{i18n("ფოტოები მალე","Photos coming soon",ru="Фото скоро")}</p>'

    d_ka = "".join(f"<li>{esc(x)}</li>" for x in c["desc_ka"])
    d_en = "".join(f"<li>{esc(x)}</li>" for x in c["desc_en"])
    d_ru = "".join(f"<li>{esc(x)}</li>" for x in c["desc_ru"])
    badge = f'<span class="badge badge-dark">{i18n("ფასდაკლება","Sale",ru="Скидка")}</span>' if c["old"] else ""

    intro = f'''<section class="cat-head">
    <nav class="crumb"><a href="index.html">{i18n("მთავარი","Home",ru="Главная")}</a> <span>/</span> #{c['no']}</nav>
    <span class="cat-over">{i18n(c['type_ka'], c['type_en'],ru=c['type_ru'])} · #{c['no']}</span>
    <h1 class="cat-title">{i18n(c['type_ka'], c['type_en'],"span",ru=c['type_ru'])}</h1>
    {'<div class="new-banner">' + i18n("ახალი კოლექცია","New Collection",ru="Новая коллекция") + '</div>' if c.get("has_new") else ''}
    {leaf_div(center=True)}
    <div class="cat-price">{badge}
      <span class="ka">{price_html(c['old'], c['new'], 'ka')}</span><span class="en">{price_html(c['old'], c['new'], 'en')}</span><span class="ru">{price_html(c['old'], c['new'], 'ru')}</span>
    </div>
    <p class="cat-size-big">{esc(c['size'])}</p>{viewer_3d(c)}
    <ul class="feat ka">{d_ka}</ul>
    <ul class="feat en">{d_en}</ul>
    <ul class="feat ru">{d_ru}</ul>
    {cat_prose(c)}
    <p class="order-hint">{i18n("მოგწონთ რომელიმე? მოგვწერეთ ნომერი (მაგ. #"+c['no']+"01) Messenger-ში ან WhatsApp-ში.","Like one? Message us the number (e.g. #"+c['no']+"01) on Messenger or WhatsApp.",ru="Понравился какой-то? Напишите нам номер (напр. #"+c['no']+"01) в Messenger или WhatsApp.")}</p>
  </section>'''

    lightbox = f'''<div class="lb" id="lb" aria-hidden="true">
  <button class="lb-close" id="lb-close" aria-label="Close">{icon('close', 26)}</button>
  <button class="lb-nav lb-prev" id="lb-prev" aria-label="Previous">{icon('chevL', 30)}</button>
  <figure class="lb-stage"><img id="lb-img" src="" alt=""></figure>
  <button class="lb-nav lb-next" id="lb-next" aria-label="Next">{icon('chevR', 30)}</button>
  <div class="lb-bar"><span id="lb-cap"></span><span id="lb-count"></span></div>
</div>'''

    body = f'''{header_html()}
{contact_bar()}
<main class="container">
  {intro}
  <div class="item-grid">
    {grid}
  </div>
  <p class="back"><a href="index.html">← {i18n("ყველა კატეგორია","All categories",ru="Все категории")}</a></p>
</main>
{footer_html()}
{lightbox}
{LANG_JS}
{LIGHTBOX_JS}
{FAV_JS.replace("__WA__", BIZ['whatsapp'])}'''
    title_ka = f"{c['type_ka']} #{c['no']} თბილისში — ევროდეკორი"
    title_en = f"{c['type_en']} #{c['no']} in Tbilisi — Eurodecor"
    desc = f"{c['type_ka']} #{c['no']}, {c['size']} — ევროდეკორი, თბილისი, აკაკი წერეთლის 130. საუკეთესო ფასი."
    canonical = f"{BIZ['site_url']}/category-{c['no']}.html"
    prod_img = (f"{BIZ['site_url']}/{c['items'][0]['img']}" if c.get("items")
                else f"{BIZ['site_url']}/assets/img/logo.webp")
    pv = price_num(c["new"])
    offer = ""
    if pv:
        offer = (f',"offers":{{"@type":"Offer","priceCurrency":"GEL","price":"{pv}",'
                 f'"availability":"https://schema.org/InStock","url":"{esc(canonical)}",'
                 f'"seller":{{"@id":"{esc(BIZ["site_url"])}/#store"}}}}')
    prod_ld = (f'{{"@context":"https://schema.org","@type":"Product",'
               f'"name":"{esc(c["type_en"])} #{c["no"]} — Eurodecor",'
               f'"image":"{esc(prod_img)}",'
               f'"description":"{esc(c["type_en"])} #{c["no"]}, {esc(c["size"])}, Eurodecor Tbilisi",'
               f'"brand":{{"@type":"Brand","name":"Eurodecor"}}{offer}}}')
    return f'''<!doctype html><html lang="ka" data-lang="ka"><head>
{head(title_ka, title_en, desc, canonical, og_image=prod_img, extra_ld=prod_ld)}
</head><body>
{body}
{ANALYTICS}
</body></html>'''

# ---------------------------------------------------------------- CSS
def write_css():
    css = f''':root{{
  --plum:{C_PRIMARY};
  --royal:#5a2288;
  --royal-2:#712fa6;
  --plum-d:#2a0f3e;
  --taupe:{C_SECOND};
  --taupe-l:#e6ddd6;
  --cream:#f5efe7;
  --cream-2:#efe6da;
  --ink:#2c2333;
  --muted:#6e6377;
  --gold:#c2a15c;
  --gold-l:#e4cf95;
  --sale:#8d2846;
  --line:rgba(70,28,93,.12);
  --serif:'Playfair Display','Noto Serif Georgian',Georgia,serif;
  --sans:'Noto Sans Georgian','Segoe UI',system-ui,-apple-system,sans-serif;
}}
*{{box-sizing:border-box}}
html{{-webkit-text-size-adjust:100%;scroll-behavior:smooth}}
body{{margin:0;font-family:var(--sans);color:var(--ink);background:var(--cream);line-height:1.55}}
img{{max-width:100%;display:block}}
a{{color:inherit;text-decoration:none}}
.ic{{flex:none}}
.container{{max-width:1160px;margin:0 auto;padding:0 22px}}

/* language toggle */
html[data-lang="ka"] .en,html[data-lang="ka"] .ru{{display:none !important}}
html[data-lang="en"] .ka,html[data-lang="en"] .ru{{display:none !important}}
html[data-lang="ru"] .ka,html[data-lang="ru"] .en{{display:none !important}}

/* gold leaf divider (echoes the logo lockup) */
.leaf-div{{display:flex;align-items:center;gap:12px;margin:16px 0}}
.leaf-div.center{{justify-content:center;margin:14px 0 4px}}
.leaf-div i{{display:block;height:1px;width:44px;background:linear-gradient(90deg,transparent,var(--gold))}}
.leaf-div i:last-child{{background:linear-gradient(90deg,var(--gold),transparent)}}
.leaf-div svg{{width:16px;height:16px;color:var(--gold);flex:none}}
.leaf-div.light svg{{color:var(--gold-l)}}
.leaf-div.light i{{background:linear-gradient(90deg,transparent,rgba(228,207,149,.9))}}
.leaf-div.light i:last-child{{background:linear-gradient(90deg,rgba(228,207,149,.9),transparent)}}

/* header */
.site-header{{position:sticky;top:0;z-index:40;display:flex;align-items:center;justify-content:space-between;
  padding:11px 22px;background:rgba(245,239,231,.88);backdrop-filter:blur(10px);
  border-bottom:1px solid var(--line);color:var(--plum)}}
.brand{{display:flex;align-items:center;gap:12px}}
.brand-mark{{display:block;width:46px;height:46px;border-radius:12px;overflow:hidden;flex:none;
  box-shadow:0 4px 12px rgba(70,28,93,.22)}}
.brand-mark img{{width:100%;height:100%;object-fit:cover}}
.brand-text{{display:flex;flex-direction:column;line-height:1.05}}
.brand-text strong{{font-family:var(--serif);font-size:1.3rem;font-weight:700;letter-spacing:.3px;color:var(--plum)}}
.brand-text small{{font-size:.68rem;letter-spacing:.16em;text-transform:uppercase;color:var(--muted);margin-top:3px}}
.lang-dd{{position:relative}}
.lang-btn{{display:inline-flex;align-items:center;gap:8px;background:#fff;color:var(--plum);
  border:1px solid var(--line);border-radius:10px;padding:8px 12px;font-family:inherit;font-weight:600;
  font-size:.85rem;cursor:pointer;transition:.15s;line-height:1.2}}
.lang-btn:hover{{border-color:var(--plum)}}
.lang-btn .ic{{transition:transform .2s}}
.lang-btn[aria-expanded="true"]{{border-color:var(--plum)}}
.lang-btn[aria-expanded="true"] .ic{{transform:rotate(180deg)}}
.lang-globe,.lang-code{{display:none}}
.lang-code{{font-weight:700;letter-spacing:.04em}}
.lang-menu{{position:absolute;right:0;top:calc(100% + 6px);margin:0;padding:5px;list-style:none;
  background:#fff;border:1px solid var(--line);border-radius:12px;min-width:158px;
  box-shadow:0 12px 30px rgba(70,28,93,.18);z-index:60}}
.lang-menu[hidden]{{display:none}}
.lang-menu li{{margin:0}}
.lang-item{{display:block;width:100%;text-align:left;background:transparent;border:0;border-radius:8px;
  padding:9px 12px;font-family:inherit;font-size:.9rem;font-weight:500;color:var(--ink);cursor:pointer;transition:.12s}}
.lang-item:hover{{background:var(--cream)}}
.lang-item[aria-selected="true"]{{background:var(--plum);color:#fff;font-weight:600}}

/* hero */
.hero{{position:relative;overflow:hidden;color:#fff;
  background:linear-gradient(120deg,#39144f 0%,var(--royal) 52%,#45206c 100%)}}
.hero-grid{{position:relative;z-index:2;max-width:1220px;margin:0 auto;
  display:grid;grid-template-columns:1.02fr .98fr;align-items:stretch;min-height:clamp(380px,50vw,540px)}}
.hero-copy{{align-self:center;padding:54px clamp(22px,4vw,60px)}}
.hero-over{{display:block;letter-spacing:.32em;text-transform:uppercase;font-size:.72rem;color:var(--gold-l);font-weight:600}}
.hero h1{{font-family:var(--serif);font-weight:600;font-size:clamp(2.6rem,5.4vw,4rem);margin:.4rem 0 0;letter-spacing:.5px;line-height:1.05}}
.hero-sub{{font-family:var(--serif);font-style:italic;color:var(--taupe);font-size:clamp(1.1rem,2.3vw,1.5rem);margin:.2rem 0 0}}
.hero-usp{{color:rgba(255,255,255,.85);font-size:1rem;letter-spacing:.02em;margin:14px 0 0;max-width:30em}}
.hero-cta{{display:flex;flex-wrap:wrap;gap:12px;margin-top:26px}}
.btn{{display:inline-flex;align-items:center;gap:9px;padding:13px 26px;border-radius:999px;
  font-weight:600;font-size:.96rem;transition:.18s;cursor:pointer}}
.btn-gold{{background:linear-gradient(135deg,var(--gold-l),var(--gold));color:#3a2410;
  box-shadow:0 10px 26px rgba(0,0,0,.28)}}
.btn-gold:hover{{transform:translateY(-2px);box-shadow:0 16px 34px rgba(0,0,0,.34)}}
.btn-ghost{{border:1px solid rgba(255,255,255,.55);color:#fff}}
.btn-ghost:hover{{background:rgba(255,255,255,.12);border-color:#fff}}
.hero-art{{position:relative;align-self:stretch;min-height:260px}}
.hero-art img{{position:absolute;inset:0;width:100%;height:100%;object-fit:cover;object-position:center;
  -webkit-mask-image:linear-gradient(90deg,transparent 0,#000 10%);
  mask-image:linear-gradient(90deg,transparent 0,#000 10%)}}
.hero-sprig{{position:absolute;left:-26px;bottom:-40px;width:230px;z-index:1;color:var(--gold-l);opacity:.13;pointer-events:none}}

/* contact bar */
.contact-bar{{display:flex;gap:12px;justify-content:center;flex-wrap:wrap;padding:22px 14px;background:var(--cream-2)}}
.cbtn{{display:inline-flex;align-items:center;gap:9px;background:#fff;color:var(--plum);
  padding:11px 20px;border-radius:999px;border:1px solid var(--line);font-weight:600;font-size:.92rem;
  box-shadow:0 2px 10px rgba(70,28,93,.05);transition:.18s}}
.cbtn:hover{{background:var(--plum);color:#fff;border-color:var(--plum);transform:translateY(-2px);box-shadow:0 12px 24px rgba(70,28,93,.18)}}
.cbtn span{{white-space:nowrap}}

/* section */
.section-title{{font-family:var(--serif);text-align:center;margin:52px 0 0;font-size:2.1rem;font-weight:600;color:var(--plum);scroll-margin-top:80px}}

/* category grid */
.cat-grid{{display:grid;grid-template-columns:repeat(auto-fill,minmax(250px,1fr));gap:28px;margin:30px 0 66px}}
.cat-card{{background:#fff;border:1px solid var(--line);border-radius:16px 16px 14px 14px;overflow:hidden;
  box-shadow:0 6px 22px rgba(70,28,93,.07);transition:transform .22s,box-shadow .22s}}
.cat-card:hover{{transform:translateY(-5px);box-shadow:0 24px 48px rgba(70,28,93,.17)}}
.cat-thumb{{position:relative;aspect-ratio:3/4;overflow:hidden;background:var(--royal);border-radius:15px 15px 0 0}}
.cat-thumb img{{width:100%;height:100%;object-fit:cover;transition:transform .55s ease}}
.cat-card:hover .cat-thumb img{{transform:scale(1.06)}}
.cat-thumb::after{{content:"";position:absolute;inset:10px;z-index:2;pointer-events:none;
  border:1px solid rgba(226,207,149,.85);border-radius:125px 125px 6px 6px;
  box-shadow:0 0 0 1px rgba(0,0,0,.05) inset}}
.badge{{position:absolute;top:14px;left:14px;z-index:3;background:linear-gradient(135deg,var(--gold-l),var(--gold));color:#3a2410;
  font-size:.64rem;letter-spacing:.12em;text-transform:uppercase;font-weight:700;padding:5px 12px;border-radius:999px;
  box-shadow:0 3px 10px rgba(0,0,0,.18)}}
/* new-collection markers (photoshoot 2.0) */
.badge-new{{position:absolute;top:14px;right:14px;z-index:4;
  background:linear-gradient(135deg,var(--royal-2),var(--plum));color:var(--gold-l);
  font-size:.64rem;letter-spacing:.1em;text-transform:uppercase;font-weight:700;padding:5px 12px;border-radius:999px;
  box-shadow:0 3px 11px rgba(0,0,0,.25);border:1px solid rgba(226,207,149,.5)}}
.item-new{{position:absolute;top:11px;left:11px;z-index:4;
  background:linear-gradient(135deg,var(--royal-2),var(--plum));color:var(--gold-l);
  font-size:.56rem;letter-spacing:.08em;text-transform:uppercase;font-weight:700;padding:4px 9px;border-radius:999px;
  box-shadow:0 3px 9px rgba(0,0,0,.28)}}
.new-banner{{display:inline-flex;align-items:center;gap:9px;margin-top:14px;
  background:linear-gradient(135deg,var(--royal-2),var(--plum));color:var(--gold-l);
  font-size:.72rem;letter-spacing:.18em;text-transform:uppercase;font-weight:700;padding:8px 18px;border-radius:999px;
  box-shadow:0 5px 16px rgba(70,28,93,.22)}}
.new-banner::before,.new-banner::after{{content:"";width:16px;height:1px;background:rgba(226,207,149,.6)}}
.cat-body{{padding:16px 18px 20px;text-align:center}}
.cat-type{{display:block;font-weight:600;color:var(--ink);font-size:1.06rem}}
.price-wrap{{margin:9px 0 5px}}
.old{{text-decoration:line-through;color:var(--muted);margin-right:9px;font-size:.95rem}}
.new{{font-family:var(--serif);color:var(--plum);font-weight:700;font-size:1.5rem}}
.ptag{{font-size:.62rem;letter-spacing:.1em;text-transform:uppercase;background:var(--gold);color:#3a2410;
  padding:3px 8px;border-radius:999px;vertical-align:middle;margin-left:7px}}
.cat-size{{display:block;color:var(--muted);font-size:.82rem;margin-top:6px;letter-spacing:.03em}}

/* category page */
.cat-head{{max-width:760px;margin:36px auto 8px;text-align:center}}
.crumb{{color:var(--muted);font-size:.84rem}}
.crumb a{{color:var(--plum)}}
.crumb span{{margin:0 5px;opacity:.6}}
.cat-head .leaf-div{{margin-top:6px}}
.cat-over{{display:block;letter-spacing:.28em;text-transform:uppercase;font-size:.72rem;color:var(--gold);font-weight:700;margin-top:16px}}
.cat-title{{font-family:var(--serif);color:var(--plum);font-size:clamp(1.9rem,4vw,2.7rem);margin:.25rem 0 .3rem;font-weight:600}}
.cat-price{{font-family:var(--serif);font-size:1.55rem;margin:.3rem 0;display:flex;gap:12px;align-items:center;justify-content:center;flex-wrap:wrap}}
.badge-dark{{font-family:var(--sans);background:var(--sale);color:#fff;font-size:.64rem;letter-spacing:.1em;
  text-transform:uppercase;padding:5px 11px;border-radius:999px;font-weight:700}}
.cat-size-big{{color:var(--muted);margin:.1rem 0 1.1rem;letter-spacing:.04em}}
.feat{{list-style:none;padding:0;margin:0 auto 1.2rem;display:inline-block;text-align:left}}
.feat li{{position:relative;padding-left:26px;margin:.44rem 0;color:#40354a}}
.feat li::before{{content:"";position:absolute;left:4px;top:.15em;width:6px;height:11px;
  border:solid var(--gold);border-width:0 2px 2px 0;transform:rotate(45deg)}}
.order-hint{{max-width:560px;margin:8px auto 0;background:#fff;border:1px solid var(--taupe);
  border-radius:12px;padding:12px 18px;color:#4a3a52;font-size:.92rem}}

/* item grid + lightbox trigger */
.v3d{{max-width:380px;margin:0 auto 22px;text-align:center}}
.v3d model-viewer{{display:block;width:100%;height:auto;aspect-ratio:4/5;--progress-bar-color:transparent;background:url(assets/3d/glue-500g.webp) center/contain no-repeat;outline:none}}
.v3d model-viewer:defined{{background:none}}
.v3d-hint{{margin:6px 0 0;color:var(--muted);font-size:.9rem}}
.item-grid{{display:grid;grid-template-columns:repeat(auto-fill,minmax(180px,1fr));gap:20px;margin:28px 0 36px}}
.item{{margin:0;cursor:pointer;outline:none}}
.item-img{{position:relative;aspect-ratio:3/4;border-radius:14px 14px 8px 8px;overflow:hidden;background:var(--royal);
  box-shadow:0 6px 20px rgba(70,28,93,.09)}}
.item-img img{{width:100%;height:100%;object-fit:cover;transition:transform .45s}}
.item-img::after{{content:"";position:absolute;inset:8px;z-index:2;pointer-events:none;
  border:1px solid rgba(226,207,149,.8);border-radius:110px 110px 5px 5px}}
.item:hover .item-img img,.item:focus .item-img img{{transform:scale(1.07)}}
.zoom{{position:absolute;inset:0;z-index:3;display:flex;align-items:center;justify-content:center;color:#fff;
  background:rgba(44,17,64,.32);opacity:0;transition:.2s}}
.item:hover .zoom,.item:focus-visible .zoom{{opacity:1}}
.item figcaption{{text-align:center;padding:9px 0 0;font-weight:600;color:var(--plum);font-size:.9rem;letter-spacing:.05em}}
.back{{margin:6px 0 44px}}
.back a{{color:var(--plum);font-weight:600}}
.muted{{color:var(--muted);text-align:center}}

/* calculator */
.calc-section{{padding:26px 0 8px}}
.calc-card{{background:#fff;border:1px solid var(--taupe);border-radius:20px;padding:26px 24px;
  box-shadow:0 14px 34px rgba(70,28,93,.10);position:relative}}
.calc-card::after{{content:"";position:absolute;inset:0;border-radius:20px;pointer-events:none;
  box-shadow:inset 0 0 0 2px rgba(194,161,92,.28)}}
.calc-head{{display:flex;align-items:center;gap:14px;margin-bottom:20px}}
.calc-ic{{display:flex;align-items:center;justify-content:center;width:46px;height:46px;flex:0 0 auto;
  border-radius:12px;background:var(--plum);color:var(--gold-l,#e4cf95)}}
.calc-title{{font-family:var(--serif);color:var(--plum);font-weight:700;font-size:1.4rem;margin:0}}
.calc-sub{{color:var(--muted);font-size:.92rem;margin:2px 0 0}}
.calc-grid{{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:14px 16px;margin-bottom:20px}}
.calc-field{{display:flex;flex-direction:column;gap:6px;font-size:.86rem;font-weight:600;color:var(--ink)}}
.calc-field input,.calc-field select{{font:inherit;font-weight:500;padding:11px 12px;border:1px solid var(--taupe);
  border-radius:10px;background:var(--cream);color:var(--ink);width:100%}}
.calc-field input:focus,.calc-field select:focus{{outline:none;border-color:var(--plum);
  box-shadow:0 0 0 3px rgba(90,34,136,.15)}}
.calc-btn{{width:100%;justify-content:center}}
.calc-result{{margin-top:20px;padding:20px;border-radius:14px;background:var(--cream);
  border:1px dashed var(--gold);text-align:center}}
.calc-result--warn{{border-style:solid;border-color:#c14b4b;background:rgba(193,75,75,.06);color:#a24141;font-weight:600}}
.calc-big{{font-family:var(--serif);color:var(--plum);font-weight:700;font-size:1.5rem}}
.calc-num{{font-size:2.6rem;line-height:1;color:var(--royal,#5a2288)}}
.calc-rec{{color:var(--ink);font-weight:600;margin:10px 0 0;font-size:.95rem}}
.calc-hint{{color:var(--muted);font-size:.82rem;margin:8px 0 0}}

/* map */
.map-section{{padding:10px 0 6px}}
.map-inner{{margin-top:8px}}
.map-head{{display:flex;align-items:flex-end;justify-content:space-between;gap:18px;flex-wrap:wrap;margin-bottom:16px}}
.map-title{{font-family:var(--serif);color:var(--plum);font-weight:700;font-size:1.5rem;margin:0}}
.map-addr{{color:var(--ink);font-weight:600;margin:6px 0 2px}}
.map-hours{{color:var(--muted);font-size:.92rem;margin:0}}
.map-btn{{flex:0 0 auto}}
.map-frame{{position:relative;border-radius:16px;overflow:hidden;border:1px solid var(--taupe);
  box-shadow:0 14px 34px rgba(70,28,93,.16)}}
.map-frame::after{{content:"";position:absolute;inset:0;border-radius:16px;pointer-events:none;
  box-shadow:inset 0 0 0 3px rgba(194,161,92,.35)}}
.map-frame iframe{{display:block}}
@media(max-width:560px){{.map-head{{align-items:flex-start}}.map-btn{{width:100%;justify-content:center}}.map-title{{font-size:1.3rem}}}}

/* open/closed status badge */
.open-status{{display:none;align-items:center;gap:6px;margin-left:8px;padding:2px 10px;border-radius:999px;
  font-size:.78rem;font-weight:700;letter-spacing:.02em;vertical-align:middle;white-space:nowrap}}
.open-status--open,.open-status--closed{{display:inline-flex}}
.open-status::before{{content:"";width:7px;height:7px;border-radius:50%}}
.open-status--open{{background:rgba(46,140,74,.14);color:#1f7a3d}}
.open-status--open::before{{background:#25a04c;box-shadow:0 0 0 3px rgba(37,160,76,.22)}}
.open-status--closed{{background:rgba(150,60,60,.12);color:#a24141}}
.open-status--closed::before{{background:#c14b4b}}
.site-footer .open-status--open{{background:rgba(255,255,255,.12);color:#8fe6a6}}
.site-footer .open-status--closed{{background:rgba(255,255,255,.1);color:#e8a9a9}}

/* sticky mobile contact */
.sticky-contact{{display:none}}
@media(max-width:820px){{
  .sticky-contact{{display:flex;flex-direction:column;gap:12px;position:fixed;right:16px;
    bottom:calc(16px + env(safe-area-inset-bottom));z-index:200}}
  .sc-btn{{display:flex;align-items:center;justify-content:center;width:54px;height:54px;border-radius:50%;
    color:#fff;box-shadow:0 8px 20px rgba(0,0,0,.28)}}
  .sc-btn svg{{width:26px;height:26px}}
  .sc-wa{{background:#25d366}}
  .sc-call{{background:var(--plum)}}
}}
/* keep floating buttons from covering an open overlay */
body:has(.lb.open) .sticky-contact,
body:has(.fav-drawer.open) .sticky-contact,
body:has(.ny-pop.show) .sticky-contact{{display:none !important}}

/* footer */
.site-footer{{position:relative;background:var(--plum-d);color:#e7dcee;margin-top:24px;padding:46px 22px 26px;
  border-top:2px solid transparent;border-image:linear-gradient(90deg,transparent,var(--gold),transparent) 1}}
.foot-grid{{max-width:1160px;margin:0 auto;display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:30px}}
.foot-mark{{display:block;width:56px;height:56px;border-radius:14px;overflow:hidden;
  box-shadow:0 6px 16px rgba(0,0,0,.35)}}
.foot-mark img{{width:100%;height:100%;object-fit:cover}}
.foot-tag{{color:var(--taupe);margin-top:12px;font-size:.9rem;max-width:230px}}
.site-footer h2{{font-family:var(--serif);color:#fff;margin:0 0 10px;font-weight:600;font-size:1.08rem}}
.site-footer a{{color:var(--taupe);transition:.15s}}
.site-footer a:hover{{color:#fff}}
.site-footer p{{margin:.35rem 0;font-size:.92rem}}
.copyright{{text-align:center;color:#a58cb8;margin-top:32px;font-size:.8rem;letter-spacing:.04em}}

/* lightbox */
.lb{{position:fixed;inset:0;z-index:100;display:none;align-items:center;justify-content:center;
  background:rgba(22,9,31,.95);padding:20px}}
.lb.open{{display:flex}}
.lb-stage{{margin:0;display:flex;align-items:center;justify-content:center}}
.lb-stage img{{max-width:92vw;max-height:82vh;object-fit:contain;border-radius:6px;box-shadow:0 24px 70px rgba(0,0,0,.65)}}
.lb-close{{position:absolute;top:16px;right:18px;width:46px;height:46px}}
.lb-nav{{position:absolute;top:50%;transform:translateY(-50%);width:54px;height:54px}}
.lb-prev{{left:16px}}.lb-next{{right:16px}}
.lb-close,.lb-nav{{display:flex;align-items:center;justify-content:center;border:none;cursor:pointer;
  color:#fff;background:rgba(255,255,255,.1);border-radius:50%;transition:.15s}}
.lb-close:hover,.lb-nav:hover{{background:rgba(255,255,255,.26)}}
.lb-bar{{position:absolute;bottom:18px;left:0;right:0;display:flex;justify-content:center;gap:18px;
  color:#fff;font-size:.95rem;letter-spacing:.05em}}
#lb-cap{{font-weight:700;color:var(--taupe)}}
.lb-stage img{{cursor:zoom-in;transition:transform .25s ease}}
.lb-stage img.zoomed{{transform:scale(2.6);cursor:zoom-out}}

/* header actions + shortlist button */
.head-actions{{display:flex;align-items:center;gap:10px}}
.fav-open{{position:relative;display:inline-flex;align-items:center;justify-content:center;width:40px;height:40px;
  background:#fff;border:1px solid var(--line);border-radius:10px;color:var(--plum);cursor:pointer;transition:.15s}}
.fav-open:hover{{border-color:var(--plum)}}
.fav-open-ic{{display:flex}}
.fav-open-ic svg{{width:20px;height:20px}}
.fb-top{{display:inline-flex;align-items:center;justify-content:center;width:40px;height:40px;
  background:#fff;border:1px solid var(--line);border-radius:10px;color:var(--plum);transition:.15s}}
.fb-top:hover{{border-color:#1877F2;color:#1877F2}}
.fb-top svg{{width:20px;height:20px;display:block}}
.fav-count{{position:absolute;top:-7px;right:-7px;min-width:18px;height:18px;padding:0 5px;border-radius:999px;
  background:var(--sale);color:#fff;font-size:.68rem;font-weight:700;display:flex;align-items:center;justify-content:center;line-height:1}}
.fav-count[data-empty="1"]{{display:none}}

/* heart button on each pattern */
.fav{{position:absolute;top:10px;right:10px;z-index:4;width:38px;height:38px;display:flex;align-items:center;justify-content:center;
  border:none;border-radius:50%;background:rgba(255,255,255,.9);color:var(--plum);cursor:pointer;
  box-shadow:0 3px 10px rgba(70,28,93,.18);transition:.15s}}
.fav svg{{width:20px;height:20px;transition:.15s}}
.fav:hover{{background:#fff;transform:scale(1.08)}}
.fav.is-fav{{color:var(--sale)}}
.fav.is-fav svg{{fill:var(--sale)}}

/* shortlist drawer */
.fav-drawer{{position:fixed;inset:0;z-index:120;display:none;background:rgba(22,9,31,.5)}}
.fav-drawer.open{{display:block}}
.fav-panel{{position:absolute;top:0;right:0;height:100%;width:min(380px,90vw);background:var(--cream);
  box-shadow:-16px 0 44px rgba(0,0,0,.3);display:flex;flex-direction:column;padding:20px}}
.fav-head{{display:flex;align-items:center;justify-content:space-between;margin-bottom:14px}}
.fav-head h2{{font-family:var(--serif);color:var(--plum);font-size:1.3rem;margin:0}}
.fav-close{{display:flex;align-items:center;justify-content:center;width:38px;height:38px;border:none;border-radius:50%;
  background:#fff;color:var(--plum);cursor:pointer;box-shadow:0 2px 8px rgba(70,28,93,.12)}}
.fav-list{{flex:1 1 auto;overflow-y:auto;display:flex;flex-direction:column;gap:10px}}
.fav-item{{display:flex;align-items:center;gap:12px;background:#fff;border:1px solid var(--line);border-radius:12px;padding:8px}}
.fav-thumb{{flex:none;width:56px;height:56px;border-radius:8px;overflow:hidden;background:var(--royal)}}
.fav-thumb img{{width:100%;height:100%;object-fit:cover}}
.fav-meta{{flex:1 1 auto;font-weight:700;color:var(--plum);letter-spacing:.04em}}
.fav-rm{{flex:none;width:30px;height:30px;border:none;border-radius:50%;background:var(--cream-2);color:var(--muted);
  font-size:1.2rem;line-height:1;cursor:pointer;transition:.15s}}
.fav-rm:hover{{background:var(--sale);color:#fff}}
.fav-empty{{color:var(--muted);text-align:center;margin:32px 0}}
.fav-wa{{justify-content:center;margin-top:14px}}

/* filter + sort bar */
.filter-bar{{display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:12px;margin:22px 0 4px}}
.chip-row{{display:flex;flex-wrap:wrap;align-items:center;gap:8px}}
.chip{{background:#fff;border:1px solid var(--line);color:var(--plum);border-radius:999px;padding:8px 16px;
  font-family:inherit;font-weight:600;font-size:.86rem;cursor:pointer;transition:.15s}}
.chip:hover{{border-color:var(--plum)}}
.chip.is-active{{background:var(--plum);color:#fff;border-color:var(--plum)}}
.chip-sale.is-active{{background:var(--sale);border-color:var(--sale)}}
.chip-new{{border-color:var(--royal-2);color:var(--plum)}}
.chip-new.is-active{{background:var(--plum);border-color:var(--plum);color:var(--gold-l)}}
.sort-label{{color:var(--muted);font-size:.82rem;font-weight:600;letter-spacing:.04em}}

/* calculator total */
.calc-total{{margin-top:12px;padding-top:12px;border-top:1px dashed var(--gold);
  font-size:1.05rem;color:var(--ink);display:flex;flex-direction:column;gap:2px}}
.calc-total b{{font-family:var(--serif);color:var(--plum);font-size:1.35rem}}
.calc-total-rec{{color:var(--muted);font-size:.82rem;font-style:normal}}

@media(max-width:820px){{
  .hero-grid{{grid-template-columns:1fr;min-height:0}}
  .hero-copy{{order:2;text-align:center;padding:38px 22px 34px}}
  .hero-over,.hero-usp{{margin-left:auto;margin-right:auto}}
  .leaf-div{{justify-content:center}}
  .hero-cta{{justify-content:center}}
  .hero-art{{order:1;height:230px;min-height:230px}}
  .hero-art img{{-webkit-mask-image:linear-gradient(180deg,#000 78%,transparent);
    mask-image:linear-gradient(180deg,#000 78%,transparent)}}
  .hero-sprig{{display:none}}
}}
@media(max-width:560px){{
  /* header: tighten + collapse language to globe + short code */
  .site-header{{padding:9px 13px}}
  .head-actions{{gap:7px}}
  .brand{{gap:9px;min-width:0}}
  .brand-mark{{width:40px;height:40px}}
  .brand-text{{min-width:0}}
  .brand-text strong{{font-size:1.1rem;white-space:nowrap}}
  .brand-text small{{font-size:.6rem;letter-spacing:.11em}}
  .fb-top,.fav-open{{width:38px;height:38px}}
  .lang-cur{{display:none}}
  .lang-globe{{display:inline-flex;align-items:center}}
  .lang-code{{display:inline-flex}}
  .lang-btn{{gap:5px;padding:7px 9px;font-size:.82rem}}
  /* contact row: keep labels (clear), let them wrap */
  .contact-bar{{gap:8px;padding:16px 12px}}
  .cbtn{{padding:10px 14px;font-size:.84rem}}
  .cat-grid{{gap:16px;grid-template-columns:repeat(auto-fill,minmax(150px,1fr))}}
  .cat-thumb::after{{inset:7px;border-radius:90px 90px 5px 5px}}
  .item-grid{{grid-template-columns:repeat(auto-fill,minmax(140px,1fr));gap:14px}}
  .item-img::after{{inset:6px;border-radius:80px 80px 4px 4px}}
  .lb-nav{{width:44px;height:44px}}
  .lb-prev{{left:8px}}.lb-next{{right:8px}}
}}
.foot-about{{margin-top:12px;max-width:40ch;color:#b9a9c9;font-size:.74rem;line-height:1.55;opacity:.85}}
.cat-desc{{max-width:680px;margin:16px auto 2px;line-height:1.68}}
.cat-desc p{{color:#5a5064;font-size:.99rem;margin:.45em 0}}
'''
    css += BF_CSS
    css += NY_CSS
    css += SALE_CSS
    css += GLUE_CSS
    with open(os.path.join(OUT, "styles.css"), "w", encoding="utf-8") as f:
        f.write(css)
    global CSS_VER
    import hashlib
    CSS_VER = hashlib.md5(css.encode("utf-8")).hexdigest()[:8]

# ---------------------------------------------------------------- main
def main():
    os.makedirs(IMG_OUT, exist_ok=True)
    # .nojekyll so GitHub Pages serves everything as-is
    open(os.path.join(OUT, ".nojekyll"), "w").close()
    # CNAME so a rebuild never drops the custom-domain binding
    with open(os.path.join(OUT, "CNAME"), "w", encoding="utf-8", newline="\n") as f:
        f.write(CUSTOM_DOMAIN + "\n")

    # full logo (favicon / schema / social) + cropped emblem chip for the header & footer
    optimize_logo(LOGO_SRC, os.path.join(IMG_OUT, "logo.webp"))
    optimize_logo(LOGO_SRC, os.path.join(IMG_OUT, "mark.webp"), maxw=200, box=(348, 244, 852, 748))
    # hero art = the product scene cropped from the Facebook cover
    optimize_cover(COVER_SRC, os.path.join(IMG_OUT, "hero.webp"), box=(880, 0, 1942, 809))

    # Black Friday framed images -> date-gated gallery (assets/bf)
    global BF_N
    import glob as _glob
    bf_src = r"D:\Eurodecor\Black Friday 2026\Framed"
    if os.path.isdir(bf_src):
        bf_dir = os.path.join(OUT, "assets", "bf")
        os.makedirs(bf_dir, exist_ok=True)
        bf_files = sorted(_glob.glob(os.path.join(bf_src, "bf-*.jpg")))
        for i, bf in enumerate(bf_files, 1):
            optimize(bf, os.path.join(bf_dir, f"bf-{i:02d}.webp"), maxw=820, quality=80)
        BF_N = len(bf_files)
        print(f"  black friday: {BF_N} framed images -> assets/bf")

    # New Year framed images -> manual-gated gallery (assets/ny)
    global NY_N, NY_GROUPS
    ny_src = r"D:\Eurodecor\New Year Campaign ad\NY Labeled Photos"
    if NEW_YEAR and os.path.isdir(ny_src):
        ny_dir = os.path.join(OUT, "assets", "ny")
        os.makedirs(ny_dir, exist_ok=True)
        ny_files = sorted(_glob.glob(os.path.join(ny_src, "NY_*.jpg")))
        groups = {}  # (new_price, old_price) -> [{"n","img"}]
        for i, ny in enumerate(ny_files, 1):
            optimize(ny, os.path.join(ny_dir, f"ny-{i:02d}.webp"), maxw=820, quality=80)
            rel = f"assets/ny/ny-{i:02d}.webp"
            m = re.search(r"NY_(\d+)-(\d+)_", os.path.basename(ny))
            old_p, new_p = (int(m.group(1)), int(m.group(2))) if m else (0, 0)
            groups.setdefault((new_p, old_p), []).append({"n": i, "img": rel})
        NY_N = len(ny_files)
        NY_GROUPS = [{"new": k[0], "old": k[1], "imgs": v} for k, v in sorted(groups.items())]
        print(f"  new year: {NY_N} framed images in {len(NY_GROUPS)} price tiers -> assets/ny")

    # Sale collection: the same photos without frames or badges -> assets/sale
    global SALE_GROUPS
    sale_n = 0
    sale_dir = os.path.join(OUT, "assets", "sale")
    os.makedirs(sale_dir, exist_ok=True)
    SALE_GROUPS = []
    for old_p, new_p in SALE_TIERS:   # this order keeps the photo numbers customers already know
        imgs = []
        src_dir = os.path.join(SALE_SRC, f"{old_p} -- {new_p} (Raw)")
        for src in sorted(_glob.glob(os.path.join(_glob.escape(src_dir), "*.jp*g"))):
            sale_n += 1
            rel = f"assets/sale/sale-{sale_n:02d}.webp"
            optimize(src, os.path.join(OUT, rel), maxw=820, quality=74)
            imgs.append({"n": sale_n, "img": rel})
        if imgs:
            SALE_GROUPS.append({"new": new_p, "old": old_p, "imgs": imgs})
    if SALE_GROUPS:
        make_thumb(os.path.join(OUT, SALE_GROUPS[0]["imgs"][0]["img"]), os.path.join(OUT, "assets/sale/card.webp"))
    print(f"  sale: {sale_n} photos in {len(SALE_GROUPS)} price groups -> assets/sale")

    cats = read_categories()
    for c in cats:
        c["items"] = build_items(c)
        # small thumbnail for the home grid (the full item photo is far too big for a card)
        if c["items"]:
            src = os.path.join(OUT, c["items"][0]["img"])
            thumb_rel = f"assets/img/card-{c['no']}.webp"
            make_thumb(src, os.path.join(OUT, thumb_rel))
            c["thumb"] = thumb_rel
        else:
            c["thumb"] = "assets/img/logo.webp"
        print(f"  category {c['no']} ({c['type_en']}): {len(c['items'])} items")

    write_css()
    with open(os.path.join(OUT, "index.html"), "w", encoding="utf-8") as f:
        f.write(render_home(cats))
    for c in cats:
        with open(os.path.join(OUT, f"category-{c['no']}.html"), "w", encoding="utf-8") as f:
            f.write(render_category(c))

    if BF_N:
        with open(os.path.join(OUT, "black-friday.html"), "w", encoding="utf-8") as f:
            f.write(render_bf())
        print("  black-friday.html")

    if NY_N:
        with open(os.path.join(OUT, "new-year.html"), "w", encoding="utf-8") as f:
            f.write(render_ny())
        print("  new-year.html")
    if SALE_GROUPS:
        with open(os.path.join(OUT, "sale.html"), "w", encoding="utf-8") as f:
            f.write(render_sale())
        print("  sale.html")
        if not NEW_YEAR:   # old ad links keep working
            with open(os.path.join(OUT, "new-year.html"), "w", encoding="utf-8") as f:
                f.write(redirect_page("sale.html"))

    write_sitemap(cats)
    print(f"\nBuilt {len(cats)} categories -> {OUT}")


def write_sitemap(cats):
    """sitemap.xml + robots.txt so crawlers discover every page."""
    base = BIZ["site_url"]
    today = datetime.date.today().isoformat()
    urls = [(base + "/", "1.0")]
    urls += [(f"{base}/category-{c['no']}.html", "0.8") for c in cats]
    if SALE_GROUPS:
        urls.append((f"{base}/sale.html", "0.8"))
    entries = "\n".join(
        f'  <url><loc>{u}</loc><lastmod>{today}</lastmod>'
        f'<changefreq>weekly</changefreq><priority>{p}</priority></url>'
        for u, p in urls)
    sitemap = ('<?xml version="1.0" encoding="UTF-8"?>\n'
               '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n'
               f'{entries}\n</urlset>\n')
    with open(os.path.join(OUT, "sitemap.xml"), "w", encoding="utf-8", newline="\n") as f:
        f.write(sitemap)
    robots = f"User-agent: *\nAllow: /\n\nSitemap: {base}/sitemap.xml\n"
    with open(os.path.join(OUT, "robots.txt"), "w", encoding="utf-8", newline="\n") as f:
        f.write(robots)
    print(f"  sitemap.xml ({len(urls)} urls) + robots.txt")

if __name__ == "__main__":
    main()
