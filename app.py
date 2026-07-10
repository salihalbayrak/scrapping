from __future__ import annotations

import base64
import json
import mimetypes
import os
import sqlite3
import sys
import threading
from datetime import datetime
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

from flask import Flask, jsonify, request, send_file, send_from_directory

BASE_DIR = Path(__file__).resolve().parent


def load_env(path: Path) -> None:
    if not path.is_file():
        return
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, v = line.split("=", 1)
        k = k.strip()
        v = v.strip().strip('"').strip("'")
        if k:
            os.environ.setdefault(k, v)


load_env(BASE_DIR / ".env")
load_env(BASE_DIR.parent / ".env")

DB_PATH = BASE_DIR / "nordbron.db"
OUTPUT_DIR = BASE_DIR / "outputs" / "gorsel_uretimi"


def resolve_image_path(gorsel_yolu: str) -> Path:
    """Windows/Linux mutlak yolunu BASE_DIR'e göre çöz."""
    import re as _re
    p = Path(gorsel_yolu)
    if p.is_file():
        return p
    # Windows path ayırıcılarını normalize et
    normalized = gorsel_yolu.replace("\\", "/")
    parts = normalized.split("/")
    # Bilinen klasör adlarından birinden sonrasını al
    anchors = {"scrapping", "atkilar_cekimi", "bereler_cekimi", "kasketler_cekimi",
               "sapkalar_cekimi", "cantalar_cekimi", "kulakliklar_cekimi",
               "eldiven_cekimi", "ust_giyim_cekimi", "urunler"}
    for i, part in enumerate(parts):
        if part.lower() in anchors and i > 0:
            candidate = BASE_DIR / "/".join(parts[i:])
            if candidate.is_file():
                return candidate
    # Repo kök klasör adlarından doğrudan dene
    for anchor in anchors:
        if anchor in normalized:
            idx = normalized.index(anchor)
            candidate = BASE_DIR / normalized[idx:]
            if candidate.is_file():
                return candidate
    # sayfa-N segmentini atlayarak tekrar dene
    stripped = _re.sub(r"/sayfa-\d+/", "/", normalized)
    if stripped != normalized:
        for anchor in anchors:
            if anchor in stripped:
                idx = stripped.index(anchor)
                candidate = BASE_DIR / stripped[idx:]
                if candidate.is_file():
                    return candidate

    # urunler/<kategori>/<urun>/<rest> → <kategori>_cekimi/urunler/[sayfa-N/]<urun>/<rest>
    m = _re.search(r"/urunler/([^/]+)/([^/]+)/(.+)", normalized)
    if m:
        cat_raw = m.group(1)
        prod = m.group(2)
        rest = m.group(3)
        cat_dir = cat_raw.replace("-", "_")
        folder = BASE_DIR / f"{cat_dir}_cekimi" / "urunler"
        if folder.is_dir():
            candidate = folder / prod / rest
            if candidate.is_file():
                return candidate
            for sayfa in sorted(folder.iterdir()):
                if sayfa.is_dir():
                    candidate = sayfa / prod / rest
                    if candidate.is_file():
                        return candidate

    return p


def init_db() -> None:
    """DB yoksa CSV'lerden oluştur."""
    if DB_PATH.is_file() and DB_PATH.stat().st_size > 0:
        return
    import csv
    with sqlite3.connect(DB_PATH) as con:
        con.execute("""CREATE TABLE IF NOT EXISTS urunler (
            id            INTEGER PRIMARY KEY AUTOINCREMENT,
            kategori      TEXT, sayfa TEXT, urun_adi TEXT, renk TEXT,
            beden         TEXT, ozellikler TEXT, urun_url TEXT,
            gorsel_yolu   TEXT, gorsel_yollari TEXT, gorsel_url TEXT,
            urun_klasoru  TEXT, liste_sayfasi TEXT
        )""")
        for csv_file in sorted(BASE_DIR.glob("*.csv")):
            with open(csv_file, encoding="utf-8-sig", newline="") as f:
                rows = list(csv.DictReader(f))
            for r in rows:
                if "urun_adi" not in r:
                    continue
                con.execute(
                    """INSERT INTO urunler
                    (kategori,sayfa,urun_adi,renk,beden,ozellikler,
                     urun_url,gorsel_yolu,gorsel_yollari,gorsel_url,urun_klasoru,liste_sayfasi)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (r.get("kategori"), r.get("sayfa"), r.get("urun_adi"),
                     r.get("renk"), r.get("beden"), r.get("ozellikler"),
                     r.get("urun_url"), r.get("gorsel_yolu"), r.get("gorsel_yollari"),
                     r.get("gorsel_url"), r.get("urun_klasoru"), r.get("liste_sayfasi")),
                )
        con.commit()
    print(f"DB oluşturuldu: {DB_PATH}")


init_db()
OPENROUTER_API_BASE_URL = "https://openrouter.ai/api/v1/images"
DEFAULT_MODEL = os.environ.get("OPENROUTER_MODEL", "x-ai/grok-imagine-image-quality")
IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png", ".webp"}

# job state: id -> {status, message, image_path}
jobs: dict[str, dict] = {}

app = Flask(__name__)


# ── DB helpers ──────────────────────────────────────────────────────────────

def db_conn():
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    return con


def get_products(kategori: str | None = None) -> list[dict]:
    with db_conn() as con:
        if kategori:
            rows = con.execute(
                "SELECT * FROM urunler WHERE kategori = ? ORDER BY id", (kategori,)
            ).fetchall()
        else:
            rows = con.execute("SELECT * FROM urunler ORDER BY kategori, id").fetchall()
    return [dict(r) for r in rows]


def get_product(uid: int) -> dict:
    with db_conn() as con:
        row = con.execute("SELECT * FROM urunler WHERE id = ?", (uid,)).fetchone()
    if not row:
        raise ValueError(f"Ürün bulunamadı: id={uid}")
    return dict(row)


def get_categories() -> list[str]:
    with db_conn() as con:
        rows = con.execute(
            "SELECT DISTINCT kategori FROM urunler ORDER BY kategori"
        ).fetchall()
    return [r[0] for r in rows]


# ── Image generation ─────────────────────────────────────────────────────────

def image_data_url(path: Path) -> str:
    mime = mimetypes.guess_type(str(path))[0] or "image/png"
    return f"data:{mime};base64,{base64.b64encode(path.read_bytes()).decode()}"


def product_text(row: dict) -> str:
    fields = [
        ("Ürün adı", "urun_adi"), ("Kategori", "kategori"),
        ("Renk", "renk"), ("Beden", "beden"), ("Özellikler", "ozellikler"),
    ]
    return "\n".join(
        f"{lbl}: {row[k]}" for lbl, k in fields if row.get(k) and str(row[k]).strip()
    )


def build_prompt(row: dict, extra: str = "", mod: str = "manken") -> str:
    kat = (row.get("kategori") or "").lower()
    extra_line = f"\nExtra request: {extra.strip()}" if extra.strip() else ""

    if mod == "urun":
        # Ürün tanıtım modu — modelsiz, ürün odaklı
        if "atki" in kat:
            styling = "Arrange the scarf in an elegant fold or drape on a clean flat surface or hanging display."
        elif "bere" in kat:
            styling = "Place the beanie on a minimal stand or folded neatly on a flat surface."
        elif "kasket" in kat or "sapka" in kat:
            styling = "Display the cap/hat on a minimal hat stand or placed on a clean surface at a slight angle."
        elif "canta" in kat:
            styling = "Display the bag standing upright or slightly open on a clean surface, showing its shape and details."
        elif "kulaklik" in kat:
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
            f"Product details:\n{product_text(row)}{extra_line}"
        )
    else:
        # Manken modu (varsayılan)
        if "atki" in kat:
            placement = "Wrap the scarf naturally around the neck over a simple outfit."
        elif "bere" in kat:
            placement = "Place the beanie/hat naturally on the head."
        elif "eldiven" in kat:
            placement = "Show the gloves worn naturally on the hands."
        elif "kasket" in kat or "sapka" in kat:
            placement = "Place the cap/hat naturally on the head."
        elif "canta" in kat:
            placement = "Show the bag carried naturally by the model."
        else:
            placement = "Show the product worn or carried naturally."

        return (
            "Create a realistic fashion catalog image. "
            f"The reference images show the exact product. Show this product on a professional fashion model. {placement}\n"
            "Preserve the product's exact color, shape, texture, logo, and distinctive details. "
            "Use clean studio lighting, realistic shadows, natural body proportions, e-commerce catalog style. "
            "Do not add text, labels, watermarks, extra products, or distorted anatomy.\n\n"
            f"Product details:\n{product_text(row)}{extra_line}"
        )


def collect_reference_images(row: dict) -> list[Path]:
    """gorsel_yollari JSON dizisinden mevcut tüm görsel yollarını döndür."""
    paths = []
    raw = row.get("gorsel_yollari") or ""
    try:
        yollar = json.loads(raw) if raw else []
    except (json.JSONDecodeError, TypeError):
        yollar = []

    if not yollar and row.get("gorsel_yolu"):
        yollar = [row["gorsel_yolu"]]

    for yol in yollar:
        p = resolve_image_path(yol)
        if p.is_file():
            paths.append(p)
        if len(paths) >= 3:
            break

    return paths


def run_generation(job_id: str, row: dict, model: str, size: str, extra: str, mod: str = "manken") -> None:
    api_key = os.environ.get("OPENROUTER_API_KEY", "")
    if not api_key:
        jobs[job_id] = {"status": "error", "message": "OPENROUTER_API_KEY tanımlı değil."}
        return

    ref_images = collect_reference_images(row)
    if not ref_images:
        jobs[job_id] = {"status": "error", "message": f"Ürün görseli bulunamadı."}
        return

    prompt = build_prompt(row, extra, mod)
    jobs[job_id]["prompt"] = prompt
    jobs[job_id]["ref_count"] = len(ref_images)
    jobs[job_id]["mod"] = mod

    input_references = [
        {"type": "image_url", "image_url": {"url": image_data_url(p)}}
        for p in ref_images
    ]

    payload = {
        "model": model,
        "prompt": prompt,
        "input_references": input_references,
        "n": 1,
        "output_format": "png",
        "quality": "high",
        "size": size,
    }
    req = Request(
        OPENROUTER_API_BASE_URL,
        data=json.dumps(payload, ensure_ascii=False).encode(),
        headers={
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
            "HTTP-Referer": "http://localhost/nordbron",
            "X-OpenRouter-Title": "Nordbron Image Gen",
        },
        method="POST",
    )
    try:
        with urlopen(req, timeout=300) as resp:
            raw = json.loads(resp.read().decode())
    except HTTPError as e:
        detail = e.read().decode("utf-8", errors="ignore")
        jobs[job_id] = {"status": "error", "message": f"HTTP {e.code}: {detail[:300]}"}
        return
    except URLError as e:
        jobs[job_id] = {"status": "error", "message": f"Bağlantı hatası: {e.reason}"}
        return

    image_bytes = b""
    for item in raw.get("data") or []:
        if item.get("b64_json"):
            image_bytes = base64.b64decode(item["b64_json"])
            break

    if not image_bytes:
        jobs[job_id] = {"status": "error", "message": "Model görsel döndürmedi.", "raw": raw}
        return

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe = "".join(c if c.isalnum() or c in "-_" else "_" for c in row.get("urun_adi", "urun"))[:40]
    out_path = OUTPUT_DIR / f"{row['id']}_{safe}_{stamp}.png"
    out_path.write_bytes(image_bytes)

    usage = raw.get("usage") or {}
    cost = usage.get("cost", "?")

    jobs[job_id] = {
        "status": "done",
        "image_path": str(out_path),
        "image_name": out_path.name,
        "cost": cost,
        "prompt": prompt,
    }


# ── Flask routes ─────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return send_from_directory(BASE_DIR, "index.html")


@app.route("/api/categories")
def api_categories():
    return jsonify(get_categories())


@app.route("/api/products")
def api_products():
    kat = request.args.get("kategori")
    products = get_products(kat)
    # sadece UI'ya lazım olan alanlar
    result = []
    for p in products:
        result.append({
            "id": p["id"],
            "urun_adi": p["urun_adi"],
            "renk": p["renk"],
            "kategori": p["kategori"],
            "ozellikler": p["ozellikler"],
            "gorsel_yolu": p["gorsel_yolu"],
            "urun_url": p["urun_url"],
        })
    return jsonify(result)


@app.route("/api/product-image/<int:uid>")
def product_image(uid: int):
    try:
        row = get_product(uid)
    except ValueError:
        return "not found", 404
    path = resolve_image_path(row.get("gorsel_yolu") or "")
    if not path.is_file():
        return "image not found", 404
    return send_file(path)


@app.route("/api/generate", methods=["POST"])
def api_generate():
    data = request.get_json()
    uid = int(data.get("id", 0))
    model = data.get("model", DEFAULT_MODEL)
    size = data.get("size", "1024x1024")
    extra = data.get("extra", "")
    mod = data.get("mod", "manken")

    try:
        row = get_product(uid)
    except ValueError as e:
        return jsonify({"error": str(e)}), 400

    job_id = f"{uid}_{mod}_{datetime.now().strftime('%H%M%S%f')}"
    jobs[job_id] = {"status": "running", "urun_adi": row.get("urun_adi"), "mod": mod}

    t = threading.Thread(target=run_generation, args=(job_id, row, model, size, extra, mod), daemon=True)
    t.start()

    return jsonify({"job_id": job_id})


@app.route("/api/job/<job_id>")
def api_job(job_id: str):
    job = jobs.get(job_id)
    if not job:
        return jsonify({"error": "job not found"}), 404
    return jsonify(job)


@app.route("/api/output-image/<filename>")
def output_image(filename: str):
    return send_from_directory(OUTPUT_DIR, filename)


@app.route("/api/history")
def api_history():
    if not OUTPUT_DIR.exists():
        return jsonify([])
    files = sorted(OUTPUT_DIR.glob("*.png"), key=lambda f: f.stat().st_mtime, reverse=True)
    result = []
    for f in files[:50]:
        result.append({"name": f.name, "size": f.stat().st_size, "mtime": f.stat().st_mtime})
    return jsonify(result)


if __name__ == "__main__":
    print(f"DB: {DB_PATH}")
    print(f"Çıktılar: {OUTPUT_DIR}")
    print("http://localhost:5000")
    app.run(debug=False, port=5000)
