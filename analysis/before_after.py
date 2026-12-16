"""Regenerate assets/before-after.png by running the tool on its own synthetic input.

    python analysis/before_after.py
"""
import os
import sys
from PIL import Image, ImageDraw, ImageFont

KO = "--ko" in sys.argv   # python analysis/before_after.py --ko -> before-after.ko.png only (Korean captions; the sheet panel is cut from the English before-after.png so no Excel is needed)
T = lambda en, ko: ko if KO else en
KO_FONT = "C:/Windows/Fonts/NotoSansKR-VF.ttf"   # any Korean TTF; override with env KO_FONT


def _ko(size, path=None, bold=False):
    f = ImageFont.truetype(path or os.environ.get("KO_FONT", KO_FONT), size)
    try:  # 가변 글꼴은 기본이 Thin이라 굵기를 지정한다
        f.set_variation_by_name("Bold" if bold else "Medium" if size >= 24 else "Regular")
    except (OSError, AttributeError):
        pass  # 가변 글꼴이 아님
    return f
BG, PANEL, FG, DIM = (22, 24, 29), (13, 17, 23), (201, 209, 217), (125, 133, 144)
RED, GREEN, AMBER = (255, 123, 114), (126, 231, 135), (240, 190, 90)
W, M, PW = 1600, 20, 770  # image width, margin, panel width


def font(size, mono=True, extra=None):
    if KO and not mono and not extra:
        extra = [os.environ.get("KO_FONT", KO_FONT)]
    names = extra or (["consola.ttf", "DejaVuSansMono.ttf", "LiberationMono-Regular.ttf", "Menlo.ttc"] if mono
             else ["segoeui.ttf", "arial.ttf", "DejaVuSans.ttf", "LiberationSans-Regular.ttf", "Helvetica.ttc"])
    for n in names:
        try:
            return _ko(size, n) if KO and not mono else ImageFont.truetype(n, size)
        except OSError:
            pass
    return ImageFont.load_default()


def _fit(t, f, w):
    """Hard-wrap one line to pixel width w; continuation lines are indented."""
    out = []
    while f.getlength(t) > w and len(t) > 4:
        k = len(t)
        while k > 1 and f.getlength(t[:k]) > w:
            k -= 1
        cut = t.rfind(" ", 0, k)
        k = cut if cut > k // 2 else k
        out.append(t[:k])
        t = "  " + t[k:].lstrip()
    return out + [t]


def term(lines, size=14, title="terminal", width=PW, min_h=0):
    """Render text lines (str or (str, color)) as a terminal-style panel image."""
    f, lh = font(size), int(size * 1.45)
    kf = font(size, False, ["malgun.ttf", "NanumGothic.ttf", "NotoSansCJK-Regular.ttc"])  # Hangul fallback
    rows = []
    for ln in lines:
        t, c = (ln, FG) if isinstance(ln, str) else ln
        ff = kf if any(ord(ch) > 127 for ch in t) else f
        rows += [(x, c, ff) for x in _fit(t, ff, width - 24)]
    h = max(34 + len(rows) * lh + 18, min_h)
    im = Image.new("RGB", (width, h), PANEL)
    d = ImageDraw.Draw(im)
    d.rectangle([0, 0, width, 26], fill=(33, 38, 45))
    for i, c in enumerate([(255, 95, 86), (255, 189, 46), (39, 201, 63)]):
        d.ellipse([10 + i * 18, 8, 20 + i * 18, 18], fill=c)
    d.text((80, 5), title, font=font(13, False), fill=DIM)
    y = 34
    for t, c, ff in rows:
        d.text((12, y), t, font=ff, fill=c)
        y += lh
    return im


def _wrap(text, f, w):
    out, cur = [], ""
    for word in text.split():
        if f.getlength((cur + " " + word).strip()) > w:
            out.append(cur)
            cur = word
        else:
            cur = (cur + " " + word).strip()
    return out + [cur]


def compose(before, after, cap_b, cap_a, out):
    """Two labelled panels on a dark background, one caption under each, 1600 px wide."""
    panels = []
    for im in (before, after):
        if im.width != PW:
            im = im.resize((PW, round(im.height * PW / im.width)), Image.LANCZOS)
        panels.append(im)
    ph = max(p.height for p in panels)
    cf, lf = font(17, False), font(26, False)
    caps = [_wrap(c, cf, PW) for c in (cap_b, cap_a)]
    H = M + 44 + ph + 14 + 24 * max(len(c) for c in caps) + M
    img = Image.new("RGB", (W, H), BG)
    d = ImageDraw.Draw(img)
    for i, (p, label, col, cap) in enumerate(zip(panels, ("이전", "이후") if KO else ("Before", "After"), (RED, GREEN), caps)):
        x = M + i * (PW + M)
        d.text((x, M), label, font=lf, fill=col)
        img.paste(p, (x, M + 44))
        for j, ln in enumerate(cap):
            d.text((x, M + 44 + ph + 14 + j * 24), ln, font=cf, fill=(170, 177, 187))
    os.makedirs(os.path.dirname(out) or ".", exist_ok=True)
    img.save(out)
    print("wrote", out, img.size)


import json, pathlib, sys, tempfile

from PIL import Image, ImageChops

ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "src"))
if not KO:
    from tripxl import build_file  # noqa: E402
    from tripxl.preview import preview  # noqa: E402  (needs Excel via pywin32, or LibreOffice, plus PyMuPDF)

SRC = ROOT / "examples" / "kyoto.json"
if KO:  # right panel = the same Excel render, cut out of the English image (rows until the first all-background row)
    en = Image.open(ROOT / "assets" / "before-after.png").convert("RGB")
    x = M + PW + M
    y = M + 44
    while any(en.getpixel((x + dx, y)) != BG for dx in (0, 100, 385, 700)) or y < M + 60:
        y += 1
    sheet = en.crop((x, M + 44, x + PW, y))
    engine, npages = "Excel", len([q for q in (ROOT / "assets" / "previews").glob("*.png") if q.name[:2].isdigit() and ".ko." not in q.name])
else:
    tmp = pathlib.Path(tempfile.mkdtemp())
    xlsx = build_file(SRC, tmp / "kyoto.xlsx", lang="en")
    pngs, errors, engine = preview(xlsx, tmp / "png", zoom=1.6)
    page = next(p for p in pngs if "itinerary" in pathlib.Path(p).name.lower())
    im = Image.open(page).convert("RGB")
    x0, y0, x1, y1 = ImageChops.difference(im, Image.new("RGB", im.size, "white")).getbbox()  # cut the white page margin
    sheet = im.crop((x0, y0, x1, min(y1, y0 + 760)))

    npages = len(pngs)

items = json.loads(SRC.read_text(encoding="utf-8"))["itinerary"]
before = [(T("$ cat examples/kyoto.json   # the itinerary part of the input", "$ cat examples/kyoto.json   # 입력 중 일정 부분"), DIM)] + \
         [(json.dumps(i, ensure_ascii=False), FG) for i in items[:8]] + [("...", DIM), (T(f"{len(items)} rows of JSON, no filters, no day totals, no map links", f"JSON {len(items)}행, 필터도 일별 합계도 지도 링크도 없어요"), AMBER)]
compose(term([(l[:260], c) for l, c in before], 12, "trip.json", min_h=sheet.height * 770 // sheet.width),
        sheet,
        T("The trip as JSON (examples/kyoto.json). Readable by a program, not something you can filter, total up or hand to a friend.",
          "JSON으로 된 여행 계획(examples/kyoto.json)이에요. 프로그램은 읽지만, 거르거나 합계를 내거나 친구에게 건네기엔 어려워요."),
        T(f"The itinerary sheet of the .xlsx that tripxl built from that JSON, rendered by {engine} (no macros). {npages} pages in all.",
          f"그 JSON으로 tripxl이 만든 .xlsx의 일정 시트예요. {engine}로 그렸고 매크로는 없어요. 모두 {npages}쪽이에요."),
        str(ROOT / "assets" / ("before-after.ko.png" if KO else "before-after.png")))
