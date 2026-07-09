"""
CSV'deki çanta, kasket, kulaklık, şapka, üst giyim ürünlerini çeker.
Kullanım: python diger_kategoriler_scraper.py
"""
import csv
import json
import re
import shutil
import time
from html import unescape
from pathlib import Path
from urllib.parse import parse_qs, unquote, urljoin, urlparse

import requests
from bs4 import BeautifulSoup

try:
    from openpyxl import Workbook
except Exception:
    Workbook = None

BASE_URL = "https://nordbron.com"
ROOT = Path(__file__).resolve().parent
SOURCE_CSV = ROOT / "nordbron_atkilar_bereler.csv"

CATEGORY_MAP = {
    "cantalar":   ("cantalar_cekimi",   "Cantalar"),
    "kasketler":  ("kasketler_cekimi",  "Kasketler"),
    "kulakliklar":("kulakliklar_cekimi","Kulakliklar"),
    "sapkalar":   ("sapkalar_cekimi",   "Sapkalar"),
    "ust-giyim":  ("ust_giyim_cekimi",  "UstGiyim"),
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/126.0 Safari/537.36"
    ),
    "Accept-Language": "tr-TR,tr;q=0.9,en-US;q=0.8,en;q=0.7",
}

FIELDS = [
    "kategori", "sayfa", "urun_adi", "renk", "beden", "ozellikler",
    "urun_url", "gorsel_yolu", "gorsel_yollari", "gorsel_url",
    "urun_klasoru", "liste_sayfasi",
]


def clean_text(value):
    value = unescape(str(value or ""))
    value = re.sub(r"<[^>]+>", " ", value)
    return re.sub(r"\s+", " ", value).strip()


def slugify(value, fallback="urun"):
    tr_map = str.maketrans("çğıöşüÇĞİÖŞÜâîÂÎ", "cgiosuCGIOSUaiAI")
    value = unquote(str(value or "")).translate(tr_map).lower()
    value = re.sub(r"[^a-z0-9]+", "-", value)
    return re.sub(r"-+", "-", value).strip("-")[:120] or fallback


def get_text(session, url, retries=3):
    last_error = None
    for attempt in range(1, retries + 1):
        try:
            r = session.get(url, timeout=40)
            r.raise_for_status()
            r.encoding = "utf-8"
            return r.text
        except Exception as exc:
            last_error = exc
            print(f"  ! {attempt}/{retries} sayfa alinamadi: {url} ({exc})")
            time.sleep(1.5 * attempt)
    raise last_error


def get_bytes(session, url, retries=3):
    last_error = None
    for attempt in range(1, retries + 1):
        try:
            r = session.get(url, timeout=45)
            r.raise_for_status()
            return r.content, r.headers.get("content-type", "")
        except Exception as exc:
            last_error = exc
            print(f"  ! {attempt}/{retries} gorsel alinamadi: {url} ({exc})")
            time.sleep(1.5 * attempt)
    raise last_error


def normalize_image_url(url):
    if not url or str(url).startswith("data:"):
        return ""
    return urljoin(BASE_URL, str(url).replace("/10/", "/1080/").replace("/180/", "/1080/"))


def infer_extension(url, content_type):
    suffix = Path(urlparse(url).path).suffix.lower()
    if suffix in {".jpg", ".jpeg", ".png", ".webp"}:
        return suffix
    if "png" in content_type:
        return ".png"
    if "webp" in content_type:
        return ".webp"
    return ".jpg"


def _store_id_from_jsonld(soup):
    for script in soup.find_all("script", attrs={"type": "application/ld+json"}):
        raw = (script.string or script.get_text() or "").strip()
        if not raw:
            continue
        try:
            data = json.loads(raw)
        except json.JSONDecodeError:
            continue
        imgs = []
        if isinstance(data, dict):
            if data.get("@type") == "Product":
                imgs = data.get("image") or []
            elif isinstance(data.get("@graph"), list):
                for item in data["@graph"]:
                    if isinstance(item, dict) and item.get("@type") == "Product":
                        imgs = item.get("image") or []
                        break
        if isinstance(imgs, str):
            imgs = [imgs]
        for img_url in imgs:
            if "myikas.com" not in img_url:
                continue
            parts = img_url.split("/")
            try:
                return parts[parts.index("images") + 1]
            except (ValueError, IndexError):
                continue
    return ""


def extract_detail_images(soup, product_url="", fallback_url=""):
    try:
        tag = soup.find("script", id="__NEXT_DATA__")
        if tag and product_url:
            color_slug = slugify(
                (parse_qs(urlparse(product_url).query).get("renk") or [""])[0]
            )
            if color_slug:
                nd = json.loads(tag.string or "{}")
                psd = nd.get("props", {}).get("pageProps", {}).get("pageSpecificData", {})
                target_ids: set = set()
                for vt_entry in (psd.get("variantTypes") or []):
                    for val in (vt_entry.get("variantType") or {}).get("values") or []:
                        if slugify(val.get("name", "")) == color_slug:
                            target_ids.add(val["id"])
                if target_ids:
                    store_id = _store_id_from_jsonld(soup)
                    urls = []
                    for variant in (psd.get("variants") or []):
                        v_ids = {vv["id"] for vv in (variant.get("variantValues") or []) if vv.get("id")}
                        if not target_ids.intersection(v_ids):
                            continue
                        for img in sorted(variant.get("images") or [], key=lambda x: x.get("order", 0)):
                            if img.get("isVideo"):
                                continue
                            img_id = img.get("imageId", "")
                            filename = img.get("fileName", "")
                            if img_id and filename and store_id:
                                urls.append(
                                    f"https://cdn.myikas.com/images/{store_id}/{img_id}/3840/{filename}.webp"
                                )
                    if urls:
                        return urls
    except Exception:
        pass

    seen_uuids: set = set()
    urls = []
    for script in soup.find_all("script", attrs={"type": "application/ld+json"}):
        raw = (script.string or script.get_text() or "").strip()
        if not raw:
            continue
        try:
            data = json.loads(raw)
        except json.JSONDecodeError:
            continue
        items = []
        if isinstance(data, dict):
            if data.get("@type") == "Product":
                items = [data]
            elif isinstance(data.get("@graph"), list):
                items = [d for d in data["@graph"] if isinstance(d, dict) and d.get("@type") == "Product"]
        for item in items:
            images = item.get("image") or []
            if isinstance(images, str):
                images = [images]
            for img_url in images:
                if "myikas.com" not in img_url:
                    continue
                parts = img_url.split("/")
                try:
                    uid = parts[parts.index("images") + 2]
                except (ValueError, IndexError):
                    uid = img_url
                if uid in seen_uuids:
                    continue
                seen_uuids.add(uid)
                urls.append(re.sub(r"/\d+/([^/]+\.webp)$", r"/3840/\1", img_url))

    if not urls and fallback_url:
        urls.append(normalize_image_url(fallback_url))

    return urls


def download_all_images(session, image_urls, product_dir):
    images_dir = product_dir / "images"
    images_dir.mkdir(parents=True, exist_ok=True)
    paths = []
    for i, url in enumerate(image_urls, 1):
        try:
            content, content_type = get_bytes(session, url)
            ext = infer_extension(url, content_type)
            path = images_dir / f"{i:02d}{ext}"
            path.write_bytes(content)
            paths.append(str(path))
            print(f"    Gorsel {i}: {path.name}")
        except Exception as exc:
            print(f"    ! Gorsel {i} indirilemedi: {url} ({exc})")
    return (paths[0] if paths else ""), paths


def visible_product_text(soup):
    main = soup.find("main") or soup.body or soup
    text = clean_text(main.get_text(" "))
    stop_words = ["Yorum Ekle", "Benzer Ürünler", "Son Baktıklarınız", "Koleksiyon", "İletişim", "Sipariş Destek"]
    cut_at = len(text)
    for word in stop_words:
        idx = text.find(word)
        if idx >= 0:
            cut_at = min(cut_at, idx)
    return text[:cut_at].strip()


def extract_between(text, starts, ends):
    start_match = None
    for start in starts:
        m = re.search(start, text, flags=re.I)
        if m and (start_match is None or m.start() < start_match.start()):
            start_match = m
    if not start_match:
        return ""
    start_index = start_match.end()
    end_index = len(text)
    for end in ends:
        m = re.search(end, text[start_index:], flags=re.I)
        if m:
            end_index = min(end_index, start_index + m.start())
    return clean_text(text[start_index:end_index])


def extract_color(product, soup, page_text):
    if " - " in product["urun_adi"]:
        return clean_text(product["urun_adi"].rsplit(" - ", 1)[-1])
    query = parse_qs(urlparse(product["urun_url"]).query)
    if query.get("renk"):
        return clean_text(query["renk"][0].replace("-", " ").title())
    for wrapper in soup.select('div[class*="variant-wrapper_container"]'):
        label = wrapper.select_one('label[class*="variant-wrapper_label"]')
        if clean_text((label.get_text(" ") if label else "")).lower() != "renk":
            continue
        vals = [clean_text(i.get_text(" ")) for i in wrapper.select('div[class*="variantItem"], div[class*="boxVariantValue"]')]
        if vals:
            return " | ".join(v for v in vals if v)
    return extract_between(page_text, [r"\bRenk\s*-\s*"], [r"\bBeden\b", r"\bSEPETE EKLE\b", r"\bÖzellikler\b"])


def extract_features(page_text):
    return extract_between(page_text, [r"\bÖzellikler\b", r"\bOzellikler\b"],
                           [r"\bBakım\b", r"\bBakim\b", r"\bYorum Ekle\b", r"\bDeğerlendirme\b"])


def load_category_from_csv(kategori_key):
    products = []
    with SOURCE_CSV.open(encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            if (row.get("kategori") or "").lower() != kategori_key:
                continue
            products.append({
                "urun_adi": row.get("urun_adi", ""),
                "urun_url": row.get("urun_url", ""),
                "liste_gorsel_url": row.get("gorsel_url", ""),
                "kategori": row.get("kategori", kategori_key),
                "liste_sayfasi": row.get("liste_sayfasi", ""),
                "sayfa": row.get("sayfa", "1"),
            })
    return products


def process_category(session, kategori_key):
    out_folder, excel_sheet = CATEGORY_MAP[kategori_key]
    out_root = ROOT / out_folder
    products_root = out_root / "urunler"

    # Temizle
    if out_root.exists():
        shutil.rmtree(out_root)
    products_root.mkdir(parents=True, exist_ok=True)

    products = load_category_from_csv(kategori_key)
    print(f"\n{'='*50}")
    print(f"Kategori: {kategori_key} — {len(products)} urun")
    print(f"{'='*50}")

    rows = []
    for index, product in enumerate(products, 1):
        print(f"[{index}/{len(products)}] {product['urun_adi']}")
        try:
            soup = BeautifulSoup(get_text(session, product["urun_url"]), "html.parser")
        except Exception as exc:
            print(f"  ! Sayfa alinamadi, atlaniyor: {exc}")
            continue
        page_text = visible_product_text(soup)

        page_dir = products_root / f"sayfa-{product['sayfa']}"
        product_dir = page_dir / slugify(product["urun_adi"], "urun")
        product_dir.mkdir(parents=True, exist_ok=True)

        all_image_urls = extract_detail_images(soup, product["urun_url"], product["liste_gorsel_url"])
        print(f"  {len(all_image_urls)} gorsel URL bulundu")
        first_path, all_paths = download_all_images(session, all_image_urls, product_dir)

        row = {
            "kategori": product["kategori"],
            "sayfa": product["sayfa"],
            "urun_adi": product["urun_adi"],
            "renk": extract_color(product, soup, page_text),
            "beden": "",
            "ozellikler": extract_features(page_text),
            "urun_url": product["urun_url"],
            "gorsel_yolu": first_path,
            "gorsel_yollari": json.dumps(all_paths, ensure_ascii=False),
            "gorsel_url": product["liste_gorsel_url"],
            "urun_klasoru": str(product_dir),
            "liste_sayfasi": product["liste_sayfasi"],
        }
        (product_dir / "urun_bilgileri.json").write_text(
            json.dumps(row, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        rows.append(row)
        time.sleep(0.3)

    # CSV & Excel yaz
    csv_path = out_root / f"{out_folder}.csv"
    with csv_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=FIELDS)
        writer.writeheader()
        writer.writerows(rows)
    print(f"CSV yazildi: {csv_path}")

    if Workbook is not None:
        xlsx_path = out_root / f"{out_folder}.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = excel_sheet
        ws.append(FIELDS)
        for r in rows:
            ws.append([r.get(f, "") for f in FIELDS])
        for cells in ws.columns:
            width = max(len(str(cell.value or "")) for cell in cells)
            ws.column_dimensions[cells[0].column_letter].width = min(max(width + 2, 12), 70)
        ws.freeze_panes = "A2"
        wb.save(xlsx_path)
        print(f"Excel yazildi: {xlsx_path}")

    return len(rows)


def main():
    if not SOURCE_CSV.is_file():
        raise FileNotFoundError(f"Kaynak CSV bulunamadi: {SOURCE_CSV}")

    session = requests.Session()
    session.headers.update(HEADERS)

    toplam = 0
    for kat in CATEGORY_MAP:
        toplam += process_category(session, kat)

    print(f"\nTamamlandi. Toplam {toplam} urun islendi.")


if __name__ == "__main__":
    main()
