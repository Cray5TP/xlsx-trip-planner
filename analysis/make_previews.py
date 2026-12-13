"""Rebuilds examples/kyoto_{en,ko,ja}.xlsx and the sheet previews in assets/previews/ (needs the `preview` extra)."""
import shutil
import sys
from pathlib import Path

from PIL import Image, ImageChops

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
from tripxl import build_file  # noqa: E402
from tripxl.preview import preview  # noqa: E402



def save_trimmed(src, dst, pad=18):
    """Cut the white page margin off a rendered sheet."""
    im = Image.open(src).convert("RGB")
    box = ImageChops.difference(im, Image.new("RGB", im.size, "white")).getbbox()
    x0, y0, x1, y1 = box
    im.crop((max(0, x0 - pad), max(0, y0 - pad), min(im.width, x1 + pad), min(im.height, y1 + pad))).save(dst, optimize=True)


out = ROOT / "assets" / "previews"
out.mkdir(exist_ok=True)
for lang in ("en", "ko", "ja"):
    xlsx = build_file(ROOT / "examples" / "kyoto.json", ROOT / "examples" / f"kyoto_{lang}.xlsx", lang=lang)
    pngs, errors, engine = preview(xlsx, out / "_tmp", zoom=1.6)
    print(lang, engine, "error cells:", errors)
    if lang == "en":  # every sheet page, English only
        for p in pngs:
            save_trimmed(p, out / p.name.replace("kyoto_en_", "").lower())
    else:  # just the Home sheet for the other languages
        save_trimmed(pngs[0], out / f"home_{lang}.png")
    shutil.rmtree(out / "_tmp")
