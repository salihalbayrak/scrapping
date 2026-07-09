import csv
import json
import re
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
PRODUCTS_ROOT = ROOT / "urunler"
OUTPUT_CSV = ROOT / "nordbron_urunleri.csv"
OUTPUT_XLSX = ROOT / "nordbron_urunleri.xlsx"

CATEGORY_URLS = [
    "https://nordbron.com/sapkalar",
    "https://nordbron.com/atkilar",
    "https://nordbron.com/bereler",
    "https://nordbron.com/kasketler",
    "https://nordbron.com/kulakliklar",
    "https://nordbron.com/ust-giyim",
]

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/126.0 Safari/537.36"
    ),
    "Accept-Language": "tr-TR,tr;q=0.9,en-US;q=0.8,en;q=0.7",
}


def clean_text(value):
    value = unescape(str(value or ""))
    value = re.sub(r"<[^>]+>", " ", value)
    value = re.sub(r"\s+", " ", value).strip()
    return value


def slugify(value, fallback="urun"):
    tr_map = str.maketrans("çğıöşüÇĞİÖŞÜâîÂÎ", "cgiosuCGIOSUaiAI")
    value = unquote(str(value or "")).translate(tr_map).lower()
    value = re.sub(r"[^a-z0-9]+", "-", value)
    value = re.sub(r"-+", "-", value).strip("-")
    return value[:120] or fallback


def get_text(session, url, retries=3):
    last_error = None
    for attempt in range(1, retries + 1):
        try:
            response = session.get(url, timeout=40)
            response.raise_for_status()
            response.encoding = "utf-8"
            return response.text
        except Exception as exc:
            last_error = exc
            print(f"  ! {attempt}/{retries} sayfa alinamadi: {url} ({exc})")
            time.sleep(1.5 * attempt)
    raise last_error


def get_bytes(session, url, retries=3):
    last_error = None
    for attempt in range(1, retries + 1):
        try:
            response = session.get(url, timeout=45)
            response.raise_for_status()
            return response.content, response.headers.get("content-type", "")
        except Exception as exc:
            last_error = exc
            print(f"  ! {attempt}/{retries} gorsel alinamadi: {url} ({exc})")
            time.sleep(1.5 * attempt)
    raise last_error


def iter_json_ld(soup):
    for tag in soup.find_all("script", attrs={"type": "application/ld+json"}):
        raw = (tag.string or tag.get_text() or "").strip()
        if not raw:
            continue
        try:
            yield json.loads(raw)
        except json.JSONDecodeError:
            continue


def best_image_from_srcset(srcset):
    if not srcset:
        return ""
    candidates = []
    for item in srcset.split(","):
        parts = item.strip().split()
        if parts:
            candidates.append(parts[0])
    return candidates[-1] if candidates else ""


def normalize_image_url(url):
    if not url or url.startswith("data:"):
        return ""
    url = url.replace("/10/", "/1080/").replace("/180/", "/1080/")
    return urljoin(BASE_URL, url)


def product_links_from_json_ld(soup):
    products = []
    for data in iter_json_ld(soup):
        if not (isinstance(data, dict) and data.get("@type") == "ItemList"):
            continue
        for element in data.get("itemListElement", []):
            item = element.get("item") if isinstance(element, dict) else None
            if not isinstance(item, dict):
                continue
            offer = item.get("offers") or {}
            if isinstance(offer, list):
                offer = offer[0] if offer and isinstance(offer[0], dict) else {}
            url = offer.get("url") or item.get("url")
            image = item.get("image")
            if isinstance(image, list):
                image = image[0] if image else ""
            if url:
                products.append(
                    {
                        "name": clean_text(item.get("name")),
                        "url": urljoin(BASE_URL, url),
                        "list_image": normalize_image_url(image),
                    }
                )
    return products


def product_links_from_cards(soup):
    products = []
    for card in soup.select('[class*="product-card"]'):
        link = card.find("a", href=True)
        title = card.select_one('[class*="productTitle"]')
        if not link or not title:
            continue
        image = ""
        img = card.find("img")
        if img:
            image = (
                best_image_from_srcset(img.get("srcset") or img.get("srcSet"))
                or img.get("src")
                or ""
            )
            if not image:
                style = img.get("style") or ""
                match = re.search(r"url\(&quot;([^&]+)&quot;\)", style)
                image = match.group(1) if match else ""
        products.append(
            {
                "name": clean_text(title.get_text(" ")),
                "url": urljoin(BASE_URL, link["href"]),
                "list_image": normalize_image_url(image),
            }
        )
    return products


def max_page(soup):
    pages = []
    for item in soup.select(".rc-pagination-item"):
        value = item.get("title") or item.get_text(" ")
        if str(value).isdigit():
            pages.append(int(value))
    return max(pages) if pages else 1


def category_slug(category_url):
    return urlparse(category_url).path.strip("/") or "kategori"


def collect_category(session, category_url):
    category = category_slug(category_url)
    print(f"Kategori: {category_url}")
    first_html = get_text(session, category_url)
    first_soup = BeautifulSoup(first_html, "html.parser")
    page_count = max_page(first_soup)
    products = []

    for page in range(1, page_count + 1):
        page_url = category_url if page == 1 else f"{category_url}?page={page}"
        soup = first_soup if page == 1 else BeautifulSoup(get_text(session, page_url), "html.parser")
        page_products = product_links_from_json_ld(soup) or product_links_from_cards(soup)
        print(f"  Sayfa {page}/{page_count}: {len(page_products)} urun")
        for product in page_products:
            product["category"] = category
            product["category_url"] = category_url
            products.append(product)
    return products


def visible_product_text(soup):
    main = soup.find("main") or soup.body or soup
    text = clean_text(main.get_text(" "))
    stop_words = [
        "Yorum Ekle",
        "Benzer Ürünler",
        "Son Baktıklarınız",
        "Koleksiyon",
        "İletişim",
        "Sipariş Destek",
    ]
    cut_at = len(text)
    for word in stop_words:
        index = text.find(word)
        if index >= 0:
            cut_at = min(cut_at, index)
    return text[:cut_at].strip()


def extract_between(text, starts, ends):
    start_match = None
    for start in starts:
        match = re.search(start, text, flags=re.I)
        if match and (start_match is None or match.start() < start_match.start()):
            start_match = match
    if not start_match:
        return ""
    start_index = start_match.end()
    end_index = len(text)
    for end in ends:
        match = re.search(end, text[start_index:], flags=re.I)
        if match:
            end_index = min(end_index, start_index + match.start())
    return clean_text(text[start_index:end_index])


def extract_color(product_name, product_url, page_text):
    if " - " in product_name:
        return clean_text(product_name.rsplit(" - ", 1)[-1])
    query = parse_qs(urlparse(product_url).query)
    if query.get("renk"):
        return clean_text(query["renk"][0].replace("-", " ").title())
    color = extract_between(
        page_text,
        [r"\bRenk\s*-\s*"],
        [r"\bBeden\b", r"\bSEPETE EKLE\b", r"\bÖzellikler\b", r"\bOzellikler\b"],
    )
    if color:
        return color
    return ""


def extract_features(page_text):
    return extract_between(
        page_text,
        [r"\bÖzellikler\b", r"\bOzellikler\b"],
        [r"\bBakım\b", r"\bBakim\b", r"\bYorum Ekle\b", r"\bDeğerlendirme\b"],
    )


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


def product_key(product):
    parsed = urlparse(product["url"])
    return f"{parsed.path}?{parsed.query}"


def write_tables(rows):
    fields = [
        "kategori",
        "urun_adi",
        "renk",
        "ozellikler",
        "urun_url",
        "gorsel_yolu",
        "gorsel_yollari",
        "gorsel_url",
        "urun_klasoru",
    ]
    with OUTPUT_CSV.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=fields)
        writer.writeheader()
        writer.writerows(rows)

    if Workbook is None:
        return
    wb = Workbook()
    ws = wb.active
    ws.title = "Nordbron Urunleri"
    ws.append(fields)
    for row in rows:
        ws.append([row.get(field, "") for field in fields])
    for cells in ws.columns:
        width = max(len(str(cell.value or "")) for cell in cells)
        ws.column_dimensions[cells[0].column_letter].width = min(max(width + 2, 12), 70)
    ws.freeze_panes = "A2"
    wb.save(OUTPUT_XLSX)


def main():
    session = requests.Session()
    session.headers.update(HEADERS)
    PRODUCTS_ROOT.mkdir(parents=True, exist_ok=True)

    discovered = []
    for category_url in CATEGORY_URLS:
        discovered.extend(collect_category(session, category_url))

    unique = {}
    for product in discovered:
        key = product_key(product)
        unique.setdefault(key, product)

    products = list(unique.values())
    print(f"Toplam tekil urun: {len(products)}")

    rows = []
    for index, product in enumerate(products, 1):
        print(f"[{index}/{len(products)}] {product['name']}")
        soup = BeautifulSoup(get_text(session, product["url"]), "html.parser")
        page_text = visible_product_text(soup)
        color = extract_color(product["name"], product["url"], page_text)
        features = extract_features(page_text)

        category_dir = PRODUCTS_ROOT / slugify(product["category"], "kategori")
        product_dir = category_dir / slugify(product["name"], "urun")
        product_dir.mkdir(parents=True, exist_ok=True)
        all_image_urls = extract_detail_images(soup, product["url"], product["list_image"])
        print(f"  {len(all_image_urls)} gorsel URL bulundu")
        first_path, all_paths = download_all_images(session, all_image_urls, product_dir)

        data = {
            "kategori": product["category"],
            "urun_adi": product["name"],
            "renk": color,
            "ozellikler": features,
            "urun_url": product["url"],
            "gorsel_yolu": first_path,
            "gorsel_yollari": json.dumps(all_paths, ensure_ascii=False),
            "gorsel_url": product["list_image"],
            "urun_klasoru": str(product_dir),
        }
        (product_dir / "urun_bilgileri.json").write_text(
            json.dumps(data, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        rows.append(data)

    write_tables(rows)
    print(f"CSV yazildi: {OUTPUT_CSV}")
    if Workbook is not None:
        print(f"Excel yazildi: {OUTPUT_XLSX}")
    print(f"Urun klasorleri: {PRODUCTS_ROOT}")


if __name__ == "__main__":
    main()
