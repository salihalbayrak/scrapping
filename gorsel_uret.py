from __future__ import annotations

import argparse
import base64
import json
import mimetypes
import os
import sqlite3
import sys
from datetime import datetime
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen


BASE_DIR = Path(__file__).resolve().parent


def load_env_file(path: Path) -> None:
    if not path.is_file():
        return
    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key:
            os.environ.setdefault(key, value)


load_env_file(BASE_DIR / ".env")
load_env_file(BASE_DIR.parent / ".env")

DB_PATH = BASE_DIR / "nordbron.db"
OUTPUT_DIR = BASE_DIR / "outputs" / "gorsel_uretimi"
OPENROUTER_API_BASE_URL = "https://openrouter.ai/api/v1/images"
DEFAULT_MODEL = os.environ.get("OPENROUTER_MODEL", "x-ai/grok-imagine-image-quality")
IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png", ".webp"}


def image_data_url(path: Path) -> str:
    mime_type = mimetypes.guess_type(str(path))[0] or "image/png"
    encoded = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"data:{mime_type};base64,{encoded}"


def get_product(urun_id: int) -> dict:
    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        row = conn.execute(
            "SELECT * FROM urunler WHERE id = ?",
            (urun_id,),
        ).fetchone()
    if not row:
        raise ValueError(f"Urun bulunamadi: id={urun_id}")
    return dict(row)


def list_products(limit: int = 20, kategori: str | None = None) -> None:
    with sqlite3.connect(DB_PATH) as conn:
        if kategori:
            rows = conn.execute(
                "SELECT id, kategori, urun_adi, renk FROM urunler WHERE kategori = ? LIMIT ?",
                (kategori, limit),
            ).fetchall()
        else:
            rows = conn.execute(
                "SELECT id, kategori, urun_adi, renk FROM urunler LIMIT ?",
                (limit,),
            ).fetchall()
    for r in rows:
        print(f"  [{r[0]:>4}] {r[1]:<15} {r[2]} - {r[3]}")


def product_text(row: dict) -> str:
    fields = [
        ("Urun adi", "urun_adi"),
        ("Kategori", "kategori"),
        ("Renk", "renk"),
        ("Beden", "beden"),
        ("Ozellikler", "ozellikler"),
        ("URL", "urun_url"),
    ]
    lines = []
    for label, key in fields:
        value = row.get(key)
        if value and str(value).strip():
            lines.append(f"{label}: {value}")
    return "\n".join(lines)


def source_product_image(row: dict) -> Path:
    path = Path(row.get("gorsel_yolu") or "")
    if path.is_file() and path.suffix.lower() in IMAGE_SUFFIXES:
        return path
    raise FileNotFoundError(f"Urun gorseli bulunamadi: {path}")


def build_prompt(row: dict, extra_prompt: str = "", use_mannequin: bool = False, mod: str = "manken") -> str:
    kategori = (row.get("kategori") or "").lower()
    extra = ("\nExtra request: " + extra_prompt.strip()) if extra_prompt.strip() else ""

    if mod == "urun":
        if "atki" in kategori:
            styling = "Arrange the scarf in an elegant fold or drape on a clean flat surface or hanging display."
        elif "bere" in kategori:
            styling = "Place the beanie on a minimal stand or folded neatly on a flat surface."
        elif "kasket" in kategori or "sapka" in kategori:
            styling = "Display the cap/hat on a minimal hat stand or placed on a clean surface at a slight angle."
        elif "canta" in kategori:
            styling = "Display the bag standing upright or slightly open on a clean surface, showing its shape and details."
        elif "kulaklik" in kategori:
            styling = "Display the earmuffs flat or on a minimal stand, showing both sides."
        else:
            styling = "Display the product neatly on a clean minimal surface or hanging, showing all key details."
        return (
            "Create a premium product showcase photo for an e-commerce store. "
            f"The reference images show the exact product. {styling}\n"
            "Use soft, even studio lighting with subtle shadows to give depth. "
            "Background should be pure white or very light neutral gray. "
            "Preserve the product's exact color, texture, pattern, logo, and every distinctive detail from the reference. "
            "High-end minimalist style, no model, no extra props, no text or watermarks.\n\n"
            f"Product details:\n{product_text(row)}{extra}"
        )

    # manken modu
    if "atki" in kategori:
        placement = "Wrap the scarf naturally around the neck over a simple outfit."
    elif "bere" in kategori:
        placement = "Place the beanie/hat naturally on the head."
    elif "eldiven" in kategori:
        placement = "Show the gloves worn naturally on the hands."
    elif "ust" in kategori or "mont" in kategori or "kazak" in kategori:
        placement = "Show the garment worn naturally on the upper body."
    else:
        placement = "Show the product worn naturally on an appropriate body part."

    mannequin_line = (
        "The first image is a mannequin/human reference; preserve the face, pose and body proportions. "
        "The second image is the product reference."
        if use_mannequin
        else f"The reference images show the exact product. Show this product on a professional fashion model. {placement}"
    )

    return (
        "Create a realistic fashion catalog image. "
        f"{mannequin_line}\n"
        "Preserve the product's exact color, shape, texture, logo, and distinctive details from the reference image. "
        "Use clean studio lighting, realistic shadows, natural body proportions, and an e-commerce catalog style. "
        "Do not add text, labels, watermarks, extra products, or distorted anatomy.\n\n"
        f"Product details:\n{product_text(row)}{extra}"
    )


def parse_openrouter_response(raw: dict) -> tuple[str, bytes]:
    image_bytes = b""
    media_type = "image/png"
    for item in raw.get("data") or []:
        if item.get("b64_json"):
            image_bytes = base64.b64decode(item["b64_json"])
            media_type = item.get("media_type") or media_type
            break
    usage = raw.get("usage") or {}
    text = ""
    if usage:
        text = "Usage: " + json.dumps(usage, ensure_ascii=False)
    if media_type and media_type != "image/png":
        text = (text + "\n" if text else "") + f"Media type: {media_type}"
    return text, image_bytes


def run_openrouter(
    *,
    api_key: str,
    model: str,
    prompt: str,
    product_path: Path,
    mannequin_path: Path | None,
    size: str,
) -> tuple[str, bytes, dict]:
    references = []
    if mannequin_path:
        references.append({"type": "image_url", "image_url": {"url": image_data_url(mannequin_path)}})
    references.append({"type": "image_url", "image_url": {"url": image_data_url(product_path)}})

    payload = {
        "model": model,
        "prompt": prompt,
        "input_references": references,
        "n": 1,
        "output_format": "png",
        "quality": "high",
        "size": size,
    }
    request = Request(
        OPENROUTER_API_BASE_URL,
        data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
        headers={
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
            "HTTP-Referer": "http://localhost/nordbron_gorsel_uretimi",
            "X-OpenRouter-Title": "Nordbron Product Image Generation",
        },
        method="POST",
    )
    with urlopen(request, timeout=300) as response:
        raw = json.loads(response.read().decode("utf-8"))
    text, image_bytes = parse_openrouter_response(raw)
    return text, image_bytes, raw


def save_outputs(urun_id: int, urun_adi: str, text: str, image_bytes: bytes, raw: dict, prompt: str) -> tuple[Path | None, Path, Path]:
    safe_name = "".join(c if c.isalnum() or c in "-_" else "_" for c in urun_adi)[:40]
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    prefix = f"{urun_id}_{safe_name}_{stamp}"

    text_path = OUTPUT_DIR / f"{prefix}.txt"
    raw_path = OUTPUT_DIR / f"{prefix}.json"
    image_path = OUTPUT_DIR / f"{prefix}.png"

    full_text = (f"PROMPT:\n{prompt}\n\n" + text) if text else f"PROMPT:\n{prompt}"
    text_path.write_text(full_text, encoding="utf-8")
    raw_path.write_text(json.dumps(raw, ensure_ascii=False, indent=2), encoding="utf-8")

    if image_bytes:
        image_path.write_bytes(image_bytes)
        return image_path, text_path, raw_path
    return None, text_path, raw_path


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Nordbron urun gorselini AI ile yeniden uret (OpenRouter / Grok Imagine)."
    )
    parser.add_argument("--id", type=int, default=1, help="urunler tablosundaki id")
    parser.add_argument("--list", action="store_true", help="Veritabanindaki urunleri listele ve cik")
    parser.add_argument("--kategori", default=None, help="--list ile birlikte kullanilir, filtre icin")
    parser.add_argument("--model", default=DEFAULT_MODEL, help="OpenRouter model adi")
    parser.add_argument("--prompt", default="", help="Ek ozel yonlendirme")
    parser.add_argument("--with-mannequin", action="store_true", help="Manken referans gorselini de gonder")
    parser.add_argument("--mannequin", type=Path, default=None, help="Manken referans gorseli yolu")
    parser.add_argument("--mod", default="manken", choices=["manken", "urun"], help="Uretim modu: manken veya urun")
    parser.add_argument("--size", default="1024x1024", help="Cikti boyutu, orn: 1024x1024 veya 1024x1792")
    args = parser.parse_args()

    if args.list:
        print("Veritabanindaki urunler:")
        list_products(limit=50, kategori=args.kategori)
        return 0

    if not DB_PATH.is_file():
        print(f"HATA: Veritabani bulunamadi: {DB_PATH}", file=sys.stderr)
        print("Once csv_to_sqlite.py calistirin.", file=sys.stderr)
        return 1

    api_key = os.environ.get("OPENROUTER_API_KEY")
    if not api_key:
        raise RuntimeError("OPENROUTER_API_KEY ortam degiskeni tanimli degil (.env dosyasina ekleyin).")

    row = get_product(args.id)
    product_path = source_product_image(row)

    mannequin_path = None
    if args.with_mannequin:
        if not args.mannequin or not args.mannequin.is_file():
            raise FileNotFoundError(f"Manken gorseli bulunamadi: {args.mannequin}")
        mannequin_path = args.mannequin

    prompt = build_prompt(row, args.prompt, use_mannequin=bool(mannequin_path), mod=args.mod)

    print(f"Urun     : #{args.id} - {row.get('urun_adi')} ({row.get('renk')})")
    print(f"Kategori : {row.get('kategori')}")
    print(f"Gorsel   : {product_path}")
    if mannequin_path:
        print(f"Manken   : {mannequin_path}")
    print(f"Model    : {args.model}")
    print(f"Boyut    : {args.size}")
    print()
    print("--- PROMPT ---")
    print(prompt)
    print("--------------")
    print()

    try:
        text, image_bytes, raw = run_openrouter(
            api_key=api_key,
            model=args.model,
            prompt=prompt,
            product_path=product_path,
            mannequin_path=mannequin_path,
            size=args.size,
        )
    except HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="ignore")
        raise RuntimeError(f"OpenRouter HTTP {exc.code} {exc.reason}: {detail}") from exc
    except URLError as exc:
        raise RuntimeError(f"OpenRouter baglanti hatasi: {exc.reason}") from exc

    image_path, text_path, raw_path = save_outputs(
        args.id, row.get("urun_adi", "urun"), text, image_bytes, raw, prompt
    )

    if text:
        print("API cevabi:")
        print(text)

    print(f"\nPrompt + meta : {text_path}")
    print(f"Ham JSON      : {raw_path}")
    if image_path:
        print(f"Uretilen gorsel: {image_path}")
    else:
        print("Model gorsel dondurmedi.")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"HATA: {exc}", file=sys.stderr)
        raise SystemExit(1)
