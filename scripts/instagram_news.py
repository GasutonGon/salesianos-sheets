#!/usr/bin/env python3
"""
Genera novedades.json para el sitio a partir de las publicaciones de Instagram.

Usa la API OFICIAL de Instagram (Instagram API with Instagram Login). No hace scraping:
necesita un token de la propia cuenta (que debe ser profesional: Business o Creator).

Uso:
  IG_TOKEN=xxxx python scripts/instagram_news.py            # actualiza novedades.json
  IG_TOKEN=xxxx python scripts/instagram_news.py --limit 8  # cantidad de publicaciones
  IG_TOKEN=xxxx python scripts/instagram_news.py refresh    # renueva el token (dura 60 días)
  python scripts/instagram_news.py --solo-manual            # solo las novedades escritas a mano
  python scripts/instagram_news.py --sample ejemplo.json    # prueba sin conexión

Las novedades cargadas a mano en novedades-manual.json se suman (las que tengan
"fijada": true van primero). Las imágenes se guardan en assets/news/ porque los
links de imagen de Instagram vencen.
"""
import argparse, json, os, pathlib, re, sys
import requests

API = "https://graph.instagram.com"
ROOT = pathlib.Path(__file__).resolve().parent.parent
SITE = ROOT
OUT, MANUAL, IMGDIR = SITE / "novedades.json", SITE / "novedades-manual.json", SITE / "assets" / "news"
FIELDS = "id,caption,media_type,media_url,thumbnail_url,permalink,timestamp,children{media_type,media_url}"
MAX_TOTAL = 12


def fetch_media(token, limit):
    r = requests.get(f"{API}/me/media", params={"fields": FIELDS, "limit": limit, "access_token": token}, timeout=30)
    if r.status_code in (400, 401, 403):
        sys.exit("Instagram rechazó el token (venció o es inválido). Renovalo con: python scripts/instagram_news.py refresh")
    r.raise_for_status()
    return r.json().get("data", [])


def image_url(m):
    t = m.get("media_type")
    if t == "VIDEO":
        return m.get("thumbnail_url")
    if t == "CAROUSEL_ALBUM":
        for c in (m.get("children") or {}).get("data", []):
            if c.get("media_type") == "IMAGE" and c.get("media_url"):
                return c["media_url"]
    return m.get("media_url")


def cut(text, n):
    text = text.strip()
    if len(text) <= n:
        return text
    return text[:n].rsplit(" ", 1)[0].rstrip(",.;:- ") + "…"


def split_caption(caption):
    """Primera línea = título; el resto = texto. Se sacan los #hashtags."""
    lines = [re.sub(r"\s*#\w+", "", l).strip() for l in (caption or "").splitlines()]
    lines = [l for l in lines if l]
    if not lines:
        return "Publicación de Instagram", ""
    return cut(lines[0], 90), cut(" ".join(lines[1:]), 280)


def download(url, dest):
    if dest.exists():
        return
    dest.parent.mkdir(parents=True, exist_ok=True)
    r = requests.get(url, timeout=60)
    r.raise_for_status()
    dest.write_bytes(r.content)


def build_items(media, get_image=download):
    items = []
    for m in media:
        titulo, texto = split_caption(m.get("caption"))
        img = None
        url = image_url(m)
        if url:
            name = f"{m['id']}.jpg"
            try:
                get_image(url, IMGDIR / name)
                img = f"assets/news/{name}"
            except Exception as e:  # sin imagen igual se publica el texto
                print(f"  (sin imagen para {m['id']}: {e})")
        items.append({
            "id": m["id"], "fecha": (m.get("timestamp") or "")[:10], "titulo": titulo, "texto": texto,
            "imagen": img, "link": m.get("permalink"), "fuente": "instagram",
        })
    return sorted(items, key=lambda x: x["fecha"], reverse=True)


def load_manual():
    if not MANUAL.exists():
        return []
    data = json.loads(MANUAL.read_text(encoding="utf-8") or "[]")
    return [dict(d, fuente="manual") for d in data if d.get("titulo")]


def prune_images(keep):
    if IMGDIR.exists():
        for f in IMGDIR.glob("*.jpg"):
            if f"assets/news/{f.name}" not in keep:
                f.unlink()


def refresh(token):
    r = requests.get(f"{API}/refresh_access_token", params={"grant_type": "ig_refresh_token", "access_token": token}, timeout=30)
    r.raise_for_status()
    d = r.json()
    print(f"Token nuevo (válido {d.get('expires_in', 0) // 86400} días). Guardalo en el secreto IG_TOKEN:\n{d['access_token']}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("cmd", nargs="?", default="news", choices=["news", "refresh"])
    ap.add_argument("--limit", type=int, default=9)
    ap.add_argument("--solo-manual", action="store_true", help="arma novedades.json solo con novedades-manual.json (sin Instagram)")
    ap.add_argument("--sample", help="archivo JSON con una respuesta de ejemplo de la API (prueba sin conexión)")
    a = ap.parse_args()
    if a.solo_manual:
        media = []
    elif a.sample:
        media = json.loads(pathlib.Path(a.sample).read_text(encoding="utf-8")).get("data", [])
    else:
        token = os.environ.get("IG_TOKEN")
        if not token:
            sys.exit("Falta la variable de entorno IG_TOKEN (ver README).")
        if a.cmd == "refresh":
            return refresh(token)
        media = fetch_media(token, a.limit)
    manual = load_manual()
    pinned = [m for m in manual if m.get("fijada")]
    rest = [m for m in manual if not m.get("fijada")]
    ig = build_items(media)
    items = (pinned + sorted(rest + ig, key=lambda x: str(x.get("fecha", "")), reverse=True))[:MAX_TOTAL]
    OUT.write_text(json.dumps(items, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    prune_images({i.get("imagen") for i in items if i.get("imagen")})
    print(f"Listo: {len(items)} novedades en {OUT.name} ({len(ig)} de Instagram, {len(manual)} manuales).")


if __name__ == "__main__":
    main()
