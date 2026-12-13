"""Trip JSON -> designed .xlsx (no macros).

Native Excel features only: tables with filters, dropdowns, conditional formatting (color chips,
data bars, icon sets), HYPERLINK buttons, a doughnut chart, sparklines, defined names (FX, PEOPLE),
repeated print headers and page setup. The home banner is pixel art drawn from cell background colors.
"""
import datetime as dt
import math
import random
import tempfile
from pathlib import Path
from urllib.parse import quote, urlparse

import xlsxwriter
from PIL import Image, ImageDraw, ImageFont
from xlsxwriter.utility import xl_col_to_name as CN

from .labels import FONTS, LABELS
from .xl import gsearch

TXT, SUB, LINE, BAND, INPUT = "#1F2937", "#6B7280", "#E5E7EB", "#F3F4F6", "#FFF7CC"
# kind / reserve keys -> (background, text) of the colored chip
KIND = {"food": ("#FFE7C7", "#8A4B00"), "transport": ("#DCE6F5", "#25476E"), "sightseeing": ("#D7EFDC", "#1D6633"),
        "stay": ("#E6DCF3", "#583A8A"), "shopping": ("#FBD9DE", "#9A2A3A")}
RESERVE = {"required": ("#D93025", "#FFFFFF"), "recommended": ("#FDE7B0", "#7A4B00"), "not_needed": ("#EEF0F3", "#6B7280"),
           "walk_in": ("#D4EEF0", "#126A72"), "queue": ("#FDE7B0", "#7A4B00")}
SYMBOL = {"USD": "$", "EUR": "€", "GBP": "£", "JPY": "¥", "KRW": "₩", "CNY": "¥", "INR": "₹"}
NO_DECIMALS = {"JPY", "KRW", "VND", "IDR", "CLP", "HUF"}
NH = 48  # home grid width in cells
BUF = 300  # spare rows below a table that formulas still read


def hexrgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def mix(a, b, t):  # move from a toward b by t
    ra, rb = hexrgb(a), hexrgb(b)
    return "#%02X%02X%02X" % tuple(round(x + (y - x) * t) for x, y in zip(ra, rb))


def pdate(s):
    return dt.date.fromisoformat(s) if s else None


def money(code, dec=None):
    """Excel number format for a currency code, e.g. $#,##0.00 or "CAD "#,##0."""
    if dec is None:
        dec = 0 if code in NO_DECIMALS else 2
    return (SYMBOL.get(code) or '"%s "' % code) + "#,##0" + ("." + "0" * dec if dec else "")


def signed(fmt):
    return "%s;-%s;\"–\"" % (fmt, fmt)


def gmap(it):
    if it.get("lat") is not None:
        return f"https://www.google.com/maps/search/?api=1&query={it['lat']},{it['lng']}"
    return None


def pano(it):
    if it.get("lat") is not None:
        return f"https://www.google.com/maps/@?api=1&map_action=pano&viewpoint={it['lat']},{it['lng']}"
    return None


# ---------- pixel-art banner (48x14) ----------
def draw_banner(accent, path):
    W, Hh = NH, 14
    top, bot = mix(accent, "#000000", .30), mix(accent, "#FFFFFF", .55)
    im = Image.new("RGB", (W, Hh))
    px = im.load()
    for y in range(Hh):
        c = hexrgb(mix(top, bot, y / (Hh - 1)))
        for x in range(W):
            px[x, y] = c
    rnd = random.Random(7)
    for _ in range(14):  # stars
        x, y = rnd.randrange(W), rnd.randrange(0, 5)
        px[x, y] = (255, 255, 255) if rnd.random() < .6 else hexrgb(mix(bot, "#FFFFFF", .6))
    for dx, dy in [(0, -1), (0, 0), (0, 1), (-1, 0), (1, 0)]:  # moon: cross first, corners round it off
        px[41 + dx, 3 + dy] = (255, 240, 200)
    for dx, dy in [(-1, -1), (1, -1), (-1, 1), (1, 1)]:
        px[41 + dx, 3 + dy] = (255, 240, 200)
    x = 0  # city skyline
    sil, win = hexrgb(mix(accent, "#000000", .72)), (255, 214, 107)
    while x < W:
        bw, bh = rnd.randint(3, 5), rnd.randint(4, 8)
        for xx in range(x, min(W, x + bw)):
            for yy in range(Hh - 1 - bh, Hh - 1):
                px[xx, yy] = sil
                if (xx - x) % 2 == 1 and (yy % 2 == 0) and yy < Hh - 4 and rnd.random() < .55:
                    px[xx, yy] = win
        x += bw + rnd.randint(0, 1)
    for xx in range(W):  # rail
        px[xx, 13] = hexrgb(mix(accent, "#000000", .85))
    body, stripe, glass = (244, 246, 250), hexrgb(mix(accent, "#FFFFFF", .15)), (150, 190, 235)
    for xx in range(6, 34):  # train
        for yy in (10, 11, 12):
            px[xx, yy] = body
        px[xx, 11] = stripe
        if (xx - 6) % 4 in (1, 2):
            px[xx, 10] = glass
        if (xx - 6) % 5 == 2:
            px[xx, 12] = (40, 44, 52)
    px[34, 11], px[34, 12], px[35, 12] = body, body, body
    px[34, 10] = glass
    px[33, 9] = (60, 64, 72)
    br, pk = (92, 62, 50), (255, 183, 197)  # blossom branch (top left) and drifting petals
    for i in range(0, 9):
        px[i, min(5, i // 2)] = br
    for (x0, y0) in [(1, 1), (3, 2), (5, 3), (7, 3), (2, 4), (6, 5), (8, 4)]:
        for dx, dy in [(0, 0), (1, 0), (0, 1)]:
            if x0 + dx < W and y0 + dy < Hh:
                px[x0 + dx, y0 + dy] = pk
    for _ in range(10):
        px[rnd.randint(10, W - 1), rnd.randint(0, 9)] = pk
    im.save(path)
    return path


def load_banner(spec, accent, tmpdir):
    if spec and Path(spec).exists():
        im = Image.open(spec).convert("RGB")
        if im.size != (NH, 14):
            im = im.resize((NH, 14), Image.NEAREST)
        return im
    p = Path(tmpdir) / "banner_pixel.png"
    draw_banner(accent, p)
    return Image.open(p).convert("RGB")


def _font(size, bold, lang):
    names = {"ko": ["malgunbd.ttf" if bold else "malgun.ttf", "NotoSansCJK-Bold.ttc" if bold else "NotoSansCJK-Regular.ttc"],
             "ja": ["YuGothB.ttc" if bold else "YuGothR.ttc", "meiryob.ttc" if bold else "meiryo.ttc", "NotoSansCJK-Regular.ttc"]}.get(lang, [])
    for n in names + (["arialbd.ttf", "DejaVuSans-Bold.ttf"] if bold else ["arial.ttf", "DejaVuSans.ttf"]):
        try:
            return ImageFont.truetype(n, size)
        except OSError:
            continue
    return ImageFont.load_default()


def draw_pinmap(pts, accent, path, caption, lang="en"):
    """Numbered-pin sketch (relative positions only, not a real map). pts: [{'n','lat','lng'}] in visiting order."""
    W, Hh, pad = 640, 340, 46
    im = Image.new("RGB", (W, Hh), mix(accent, "#FFFFFF", .93))
    dr = ImageDraw.Draw(im)
    for x in range(0, W, 40):
        dr.line([(x, 0), (x, Hh)], fill=mix(accent, "#FFFFFF", .85))
    for y in range(0, Hh, 40):
        dr.line([(0, y), (W, y)], fill=mix(accent, "#FFFFFF", .85))
    k = math.cos(math.radians(sum(p["lat"] for p in pts) / len(pts)))
    xs, ys = [p["lng"] * k for p in pts], [-p["lat"] for p in pts]
    sx = (W - 2 * pad) / max(max(xs) - min(xs), 1e-6)
    sy = (Hh - 2 * pad - 14) / max(max(ys) - min(ys), 1e-6)
    sc = min(sx, sy)
    ox = (W - sc * (max(xs) - min(xs))) / 2
    oy = (Hh - 14 - sc * (max(ys) - min(ys))) / 2
    pos = [[ox + (x - min(xs)) * sc, oy + (y - min(ys)) * sc] for x, y in zip(xs, ys)]
    for _ in range(80):  # push close pins apart, keeping the layout roughly true
        for i in range(len(pos)):
            for j in range(i + 1, len(pos)):
                dx, dy = pos[j][0] - pos[i][0], pos[j][1] - pos[i][1]
                dd = math.hypot(dx, dy) or 0.01
                if dd < 34:
                    m = (34 - dd) / 2
                    ux, uy = (dx / dd, dy / dd) if dd > 0.02 else (1, 0)
                    pos[i][0] -= ux * m; pos[i][1] -= uy * m; pos[j][0] += ux * m; pos[j][1] += uy * m
        for q in pos:
            q[0] = min(max(q[0], 18), W - 18); q[1] = min(max(q[1], 18), Hh - 32)
    xy = [tuple(q) for q in pos]
    dr.line(xy, fill=mix(accent, "#FFFFFF", .45), width=3)
    ft, fs = _font(17, True, lang), _font(12, False, lang)
    for (x, y), p in zip(xy, pts):
        dr.ellipse([x - 13, y - 13, x + 13, y + 13], fill=accent, outline="white", width=2)
        dr.text((x, y - 1), str(p["n"]), fill="white", font=ft, anchor="mm")
    dr.text((10, Hh - 18), caption, fill=SUB, font=fs)
    im.save(path)
    return im.size


# ---------- builder ----------
class Kit:
    def __init__(self, data, out, lang="en", font=None):
        self.d, self.out, self.lang = data, out, lang
        self.font = font or data.get("font") or FONTS[lang]
        self.hc, self.tc = data.get("home_currency", "USD"), data.get("trip_currency", "JPY")
        self.per = data.get("fx_per", 1000)  # fx = home currency per `per` units of trip currency
        self.fx = data.get("fx", 6.7)
        self.acc = data.get("accent", "#2F4FA8")
        self.dark, self.tint, self.mid = mix(self.acc, "#000000", .35), mix(self.acc, "#FFFFFF", .90), mix(self.acc, "#FFFFFF", .62)
        self.mh, self.mt = money(self.hc), money(self.tc)  # number formats: home / trip currency
        self.start, self.end = pdate(data["start"]), pdate(data["end"])
        self.kinds = {self.T("kind_" + k): v for k, v in KIND.items()}
        self.reserves = {self.T("res_" + k): v for k, v in RESERVE.items()}
        self.N = {k: self.T("sheet_" + k) for k in ("home", "itin", "map", "food", "stay", "trans", "budget", "pack", "deals", "src")}
        self.wb = xlsxwriter.Workbook(out)
        self.wb.formats[0].set_font_name(self.font)
        self.wb.formats[0].set_font_size(11)
        self._f = {}
        self.ws = {k: self.wb.add_worksheet(n) for k, n in self.N.items()}
        for w in self.ws.values():
            w.hide_gridlines(2)
            w.set_tab_color(self.acc)
            w.set_default_row(24)
            w.set_paper(9)
            w.set_landscape()
            w.fit_to_pages(1, 0)
            w.center_horizontally()
        self.R = {}  # cross-sheet references

    def T(self, key, **kw):
        return LABELS[self.lang][key].format(hc=self.hc, tc=self.tc, per=self.per, **kw)

    def f(self, **kw):
        base = {"font_name": self.font, "font_size": 11, "valign": "vcenter", "font_color": TXT}
        base.update(kw)
        k = tuple(sorted(base.items()))
        if k not in self._f:
            self._f[k] = self.wb.add_format(base)
        return self._f[k]

    def cf(self, **kw):  # conditional-format style (not cached)
        return self.wb.add_format(kw)

    def ref(self, key, cell):  # 'Sheet name'!cell
        return "'%s'!%s" % (self.N[key], cell)

    # --- shared pieces ---
    def put(self, ws, r, c, v, fmt):
        if isinstance(v, tuple):
            if v[0] == "f":
                ws.write_formula(r, c, v[1], fmt, v[2] if len(v) > 2 else "")
            elif v[0] == "link":
                url, label = v[1], v[2]
                if not url:
                    ws.write(r, c, "—", self.f(font_color=SUB, align="center"))
                elif len(url) <= 250:  # HYPERLINK() is limited to 255 characters
                    ws.write_formula(r, c, '=HYPERLINK("%s","%s")' % (url.replace('"', '""'), label), fmt, label)
                else:
                    ws.write_url(r, c, url, fmt, label)
        elif isinstance(v, dt.date):
            ws.write_datetime(r, c, dt.datetime.combine(v, dt.time()), fmt)
        elif v is None or v == "":
            ws.write_blank(r, c, None, fmt)
        else:
            ws.write(r, c, v, fmt)

    def linkfmt(self, **kw):
        return self.f(font_color="#FFFFFF", bg_color=self.acc, bold=True, align="center", border=1, border_color=self.acc, **kw)

    def head(self, key, title, sub, ncols):
        ws = self.ws[key]
        ws.set_column(0, 0, 2)
        ws.set_row(0, 8)
        ws.set_row(1, 42)
        ws.set_row(2, 26)
        bar = self.f(bg_color=self.dark, font_color="#FFFFFF", font_size=20, bold=True, indent=1)
        ws.merge_range(1, 1, 1, ncols, title, bar)
        ws.write_url(2, 1, "internal:'%s'!A1" % self.N["home"], self.f(font_color=self.acc, bold=True, underline=1), self.T("back_home"))
        ws.merge_range(2, 2, 2, ncols, sub, self.f(font_color=SUB, font_size=10, indent=1))
        return ws

    def table(self, key, tname, r0, cols, rows, height=30):
        """cols: [(title, width, format kwargs)], rows: list of value lists. Returns first and last data row."""
        ws, c0 = self.ws[key], 1
        hdr = self.f(bg_color=self.dark, font_color="#FFFFFF", bold=True, align="center", text_wrap=True)
        fmts, bfmts = [], []
        for i, (t, w, kw) in enumerate(cols):
            ws.set_column(c0 + i, c0 + i, w)
            k = dict(border=1, border_color=LINE, text_wrap=True)
            k.update(kw)
            fmts.append(self.f(**k))
            bfmts.append(self.f(**{"bg_color": "#F6F7F9", **k}))
        n = max(1, len(rows))
        ws.add_table(r0, c0, r0 + n, c0 + len(cols) - 1, {"name": tname, "style": "Table Style Light 1", "banded_rows": False,
                     "columns": [{"header": t, "header_format": hdr} for t, _, _ in cols]})
        ws.set_row(r0, 32)
        for i, row in enumerate(rows):
            ws.set_row(r0 + 1 + i, height)
            for j, v in enumerate(row):
                self.put(ws, r0 + 1 + i, c0 + j, v, (bfmts if i % 2 else fmts)[j])
        if not rows:
            for j in range(len(cols)):
                ws.write_blank(r0 + 1, c0 + j, None, fmts[j])
        ws.repeat_rows(r0)
        return r0 + 1, r0 + n, fmts

    def chips(self, ws, rng, mapping):
        for k, (bg, fg) in mapping.items():
            ws.conditional_format(rng, {"type": "cell", "criteria": "==", "value": '"%s"' % k,
                                        "format": self.cf(bg_color=bg, font_color=fg, bold=True)})

    def rng(self, key, col, r0, n=BUF):  # sheet-qualified range with spare rows
        return "'%s'!$%s$%d:$%s$%d" % (self.N[key], CN(col), r0 + 1, CN(col), r0 + 1 + n)

    def linkcol(self, title, w=9):
        return (title, w, dict(align="center", font_color=self.acc, underline=1))

    # ---------- itinerary ----------
    def sheet_itin(self):
        d, ws, N = self.d, self.ws["itin"], "itin"
        its = d["itinerary"]
        days = sorted({i["day"] for i in its})
        self.head(N, self.T("t_itin"), self.T("s_itin"), 14)
        ws.write(4, 1, self.T("day_summary"), self.f(bold=True, font_size=13, font_color=self.dark))
        sh = self.f(bg_color=self.mid, bold=True, align="center", border=1, border_color=LINE, font_color=self.dark)
        for c, t in [(1, "Day"), (2, self.T("h_date")), (3, self.T("h_count")), (9, self.T("h_minutes_sum")),
                     (10, self.T("h_pp_trip")), (11, self.T("h_pp_home"))]:
            ws.write(5, c, t, sh)
        ws.merge_range(5, 4, 5, 8, self.T("h_first_last"), sh)
        hdr_r = 6 + len(days) + 1
        t0 = hdr_r + 1  # first data row of the detail table (0-based)
        self.R["itin_first"] = t0
        B, Ec, Ic, Jc, Kc = (self.rng(N, c, t0) for c in (1, 4, 8, 9, 10))
        sd = dict(border=1, border_color=LINE)
        for i, dy in enumerate(days):
            r = 6 + i
            first = next(x for x in its if x["day"] == dy)
            ws.write_number(r, 1, dy, self.f(**sd, align="center", bold=True, num_format='"Day "0'))
            self.put(ws, r, 2, pdate(first["date"]), self.f(**sd, align="center", num_format="m/d (ddd)"))
            ws.write_formula(r, 3, "=COUNTIF(%s,B%d)" % (B, r + 1), self.f(**sd, align="center", num_format=self.T("fmt_items")))
            key1 = '$B%d&"#1"' % (r + 1)
            ws.merge_range(r, 4, r, 8, "", self.f(**sd, indent=1))
            ws.write_formula(r, 4, '=IFERROR(INDEX(%s,MATCH(%s,%s,0))&"  →  "&LOOKUP(2,1/(%s=B%d),%s),"")' % (
                Ec, key1, self.rng(N, 15, t0), B, r + 1, Ec), self.f(**sd, indent=1))
            ws.write_formula(r, 9, "=SUMIF(%s,B%d,%s)" % (B, r + 1, Ic), self.f(**sd, align="right", num_format=self.T("fmt_min")))
            ws.write_formula(r, 10, "=SUMIF(%s,B%d,%s)" % (B, r + 1, Jc), self.f(**sd, align="right", num_format=self.mt))
            ws.write_formula(r, 11, "=SUMIF(%s,B%d,%s)" % (B, r + 1, Kc), self.f(**sd, align="right", num_format=self.mh))
        ws.conditional_format(6, 11, 5 + len(days), 11, {"type": "data_bar", "bar_solid": True, "bar_color": self.mid, "min_type": "num", "min_value": 0})
        self.R["day_cost"] = "'%s'!$K$7:$K$%d" % (self.N[N], 6 + len(days))
        cols = [("Day", 7, dict(align="center", num_format='"D"0', bold=True)),
                (self.T("h_date"), 11, dict(align="center", num_format="m/d (ddd)")),
                (self.T("h_time"), 8, dict(align="center")),
                (self.T("h_place"), 18, dict(bold=True)),
                (self.T("h_todo"), 26, {}),
                (self.T("h_kind"), 11, dict(align="center")),
                (self.T("h_move"), 11, dict(align="center")),
                (self.T("h_minutes"), 9, dict(align="right", num_format="#,##0")),
                (self.T("h_cost_trip"), 12, dict(align="right", num_format=signed(self.mt))),
                (self.T("h_cost_home"), 13, dict(align="right", num_format=signed(self.mh))),
                (self.T("h_reserve"), 11, dict(align="center")),
                self.linkcol(self.T("h_map")), self.linkcol(self.T("h_street"), 15),
                (self.T("h_memo"), 24, dict(font_color=SUB, font_size=10)),
                ("key", 6, dict(font_color="#FFFFFF"))]
        rows, cnt = [], {}
        for k, x in enumerate(its):
            r = t0 + k + 1
            cnt[x["day"]] = cnt.get(x["day"], 0) + 1
            cost = x.get("cost", 0)
            rows.append([x["day"], pdate(x["date"]), x["time"], x["place"], x["todo"], self.T("kind_" + x["kind"]), x.get("move", ""),
                         x.get("minutes", 0), cost, ("f", "=J%d*FX/%s" % (r, self.per), cost * self.fx / self.per),
                         self.T("res_" + x.get("reserve", "not_needed")),
                         ("link", gmap(x) or gsearch(x["place"] + " " + d.get("city", "")), self.T("btn_map")),
                         ("link", pano(x), self.T("btn_street")), x.get("memo", ""),
                         ("f", '=B%d&"#"&COUNTIF(B$%d:B%d,B%d)' % (r, t0 + 1, r, r), "%d#%d" % (x["day"], cnt[x["day"]]))])
        a, b, _ = self.table(N, "Itin", hdr_r, cols, rows)
        ws.set_column(15, 15, None, None, {"hidden": True})
        rr = lambda c: "%s%d:%s%d" % (CN(c), a + 1, CN(c), b + 1)
        ws.data_validation(rr(6), {"validate": "list", "source": list(self.kinds)})
        ws.data_validation(rr(11), {"validate": "list", "source": [self.T("res_" + k) for k in ("required", "recommended", "not_needed", "walk_in")]})
        self.chips(ws, rr(6), self.kinds)
        self.chips(ws, rr(11), self.reserves)
        ws.conditional_format(rr(10), {"type": "data_bar", "bar_solid": True, "bar_color": self.mid, "min_type": "num", "min_value": 0})
        self.R["itin_key"] = self.rng(N, 15, t0)

    # ---------- map ----------
    def map_points(self):
        pts, seen = [], {}
        for x in self.d["itinerary"]:
            if x.get("lat") is None:
                continue
            key = (x["lat"], x["lng"])
            if key not in seen:
                seen[key] = {"n": len(pts) + 1, "name": x["place"], "lat": x["lat"], "lng": x["lng"], "days": [], "addr": x.get("addr", "")}
                pts.append(seen[key])
            if x["day"] not in seen[key]["days"]:
                seen[key]["days"].append(x["day"])
        return pts

    def sheet_map(self, tmpdir):
        N, ws = "map", self.head("map", self.T("t_map"), self.T("s_map"), 6)
        pts = self.map_points()
        if not pts:
            ws.write(4, 1, self.T("no_coords"), self.f(font_color=SUB))
            return

        def route(ps):
            c = lambda p: "%.4f,%.4f" % (p["lat"], p["lng"])
            u = "https://www.google.com/maps/dir/?api=1&origin=%s&destination=%s&travelmode=transit" % (c(ps[0]), c(ps[-1]))
            return u + ("&waypoints=" + "|".join(c(p) for p in ps[1:-1]) if len(ps) > 2 else "")

        big = self.linkfmt(font_size=16)
        ws.set_row(4, 52)
        if len(pts) - 2 <= 9:
            ws.merge_range(4, 1, 4, 6, self.T("btn_route_all"), big)
            ws.write_url(4, 1, route(pts), big, self.T("btn_route_all"))
            note = self.T("route_note", n=len(pts))
        else:  # one Google Maps link holds 9 waypoints at most
            ws.merge_range(4, 1, 4, 6, self.T("route_split"), self.f(font_size=14, bold=True, align="center", bg_color=BAND))
            note = self.T("route_limit", n=len(pts))
        ws.merge_range(5, 1, 5, 6, note, self.f(font_size=10, font_color=SUB, align="center"))
        days = sorted({x["day"] for x in self.d["itinerary"]})
        btns = []
        for dy in days:
            ps = [p for p in pts if dy in p["days"]]
            for k in range(0, max(len(ps), 1), 10):  # one link holds 11 stops: origin, destination, 9 waypoints
                chunk = ps[k:k + 11]
                if len(chunk) >= 2:
                    btns.append((self.T("day_route", day=dy) + ("" if len(ps) <= 11 else " (%d)" % (k // 10 + 1)), chunk))
        r = 6
        dayf = self.f(font_color=self.acc, bold=True, align="center", bg_color=self.tint, border=1, border_color=self.mid)
        for k, (lbl, ch) in enumerate(btns):
            c1 = 1 + (k % 3) * 2
            if k % 3 == 0:
                r += 1
                ws.set_row(r, 32)
            ws.merge_range(r, c1, r, c1 + 1, lbl, dayf)
            ws.write_url(r, c1, route(ch), dayf, "📍 " + lbl)
        r += 2
        img = self.d.get("map_image")
        if img and Path(img).exists():
            w, h = Image.open(img).size
            sc = min(1.0, 640 / w)
            path = img
        else:
            path = str(Path(tmpdir) / "map_pins.png")
            w, h = draw_pinmap(pts, self.acc, path, self.T("pinmap_caption"), self.lang)
            sc = 1.0
        ws.insert_image(r, 1, path, {"x_scale": sc, "y_scale": sc, "object_position": 2})
        t0 = r + int(h * sc / 32) + 2
        ws.write(t0 - 1, 1, self.T("place_table"), self.f(bold=True, font_size=13, font_color=self.dark))
        rows = [[p["n"], p["name"], ", ".join("D%d" % x for x in p["days"]), p["addr"] or "%.4f, %.4f" % (p["lat"], p["lng"]),
                 ("link", gmap(p), self.T("btn_map")), ("link", pano(p), self.T("btn_street"))] for p in pts]
        cols = [(self.T("h_no"), 7, dict(align="center", bold=True, font_color="#FFFFFF", bg_color=self.acc, font_size=12)),
                (self.T("h_place"), 24, dict(bold=True)), ("Day", 9, dict(align="center")),
                (self.T("h_addr"), 28, dict(font_color=SUB, font_size=10)), self.linkcol(self.T("h_map"), 11), self.linkcol(self.T("h_street"), 15)]
        self.table(N, "MapPts", t0, cols, rows, 28)

    # ---------- food ----------
    def sheet_food(self):
        N, ws = "food", self.head("food", self.T("t_food"), self.T("s_food"), 9)
        rows = [[x["name"], x["menu"], x["price"], self.T("res_" + x["reserve"]), x["best_time"], x["hours"],
                 ("link", gmap(x) or gsearch(x["name"]), self.T("btn_map_short")),
                 ("link", x.get("url"), self.T("btn_book")), x.get("source", "")] for x in self.d.get("food", [])]
        cols = [(self.T("h_name"), 25, dict(bold=True)), (self.T("h_menu"), 20, {}), (self.T("h_price_range"), 14, dict(align="center")),
                (self.T("h_reserve"), 11, dict(align="center")), (self.T("h_best_time"), 15, dict(align="center")),
                (self.T("h_hours"), 22, dict(font_size=10)), self.linkcol(self.T("btn_map_short")), self.linkcol(self.T("btn_book"), 18),
                (self.T("h_source"), 18, dict(font_color=SUB, font_size=10))]
        a, b, _ = self.table(N, "Food", 4, cols, rows, 32)
        rr = "E%d:E%d" % (a + 1, b + 1)
        ws.data_validation(rr, {"validate": "list", "source": [self.T("res_" + k) for k in ("required", "recommended", "queue", "walk_in")]})
        self.chips(ws, rr, self.reserves)

    # ---------- stay ----------
    def sheet_stay(self):
        N, ws = "stay", self.head("stay", self.T("t_stay"), self.T("s_stay"), 8)
        rows = [[x["name"], x["area"], x["why"], x["price"], x["walk_min"], x["check"], ("link", x.get("url"), self.T("btn_book_short")), x.get("asof", "")]
                for x in self.d.get("stay", [])]
        cols = [(self.T("h_stay"), 24, dict(bold=True)), (self.T("h_area"), 12, dict(align="center")), (self.T("h_why"), 26, {}),
                (self.T("h_price_night"), 15, dict(align="right", num_format=self.mh)), (self.T("h_walk"), 12, dict(align="center", num_format=self.T("fmt_min"))),
                (self.T("h_check"), 14, dict(align="center")), self.linkcol(self.T("btn_book_short"), 10),
                (self.T("h_asof"), 16, dict(font_color=SUB, font_size=10))]
        a, b, _ = self.table(N, "Stay", 4, cols, rows, 32)
        ws.conditional_format("E%d:E%d" % (a + 1, b + 1), {"type": "data_bar", "bar_solid": True, "bar_color": self.mid, "min_type": "num", "min_value": 0})

    # ---------- transport ----------
    def sheet_transport(self):
        N, ws = "trans", self.head("trans", self.T("t_trans"), self.T("s_trans"), 8)
        p = self.d.get("pass") or {"name": self.T("pass_default"), "price": 0, "legs": []}
        T0 = 12
        legs = self.d.get("transport", [])
        a = T0 + 1  # first data row, 0-based
        FARE, INP = self.rng(N, 4, a), self.rng(N, 8, a)
        lab = self.f(bg_color=self.tint, font_color=SUB, font_size=10, bold=True, align="center", text_wrap=True)
        ws.set_row(5, 32)
        ws.write(4, 1, self.T("pass_title"), self.f(bold=True, font_size=13, font_color=self.dark))
        for c1, c2, t in [(1, 2, self.T("pass_single")), (3, 4, self.T("pass_price", name=p["name"])), (5, 6, self.T("pass_diff"))]:
            ws.merge_range(5, c1, 5, c2, t, lab)
        big = dict(bg_color=self.tint, font_size=18, bold=True, font_color=self.dark, align="center")
        ws.merge_range(6, 1, 6, 2, "", self.f(num_format=self.mt, **big))
        ws.write_formula(6, 1, '=SUMIFS(%s,%s,"O")' % (FARE, INP), self.f(num_format=self.mt, **big), 0)
        ws.merge_range(6, 3, 6, 4, p["price"], self.f(num_format=self.mt, **{**big, "bg_color": INPUT}))
        ws.merge_range(6, 5, 6, 6, "", self.f(num_format=self.mt + ";-" + self.mt, **big))
        ws.write_formula(6, 5, "=B7-D7", self.f(num_format=self.mt + ";-" + self.mt, **big), 0)
        ws.set_row(6, 40)
        ws.merge_range(8, 1, 8, 8, "", self.f(bold=True, font_size=14, align="center", bg_color=BAND))
        sym = SYMBOL.get(self.hc) or self.hc + " "
        win, even, lose = self.T("pass_win"), self.T("pass_even"), self.T("pass_lose")
        ws.write_formula(8, 1, '=IF(F7>0,"✔ %s %s"&TEXT(F7*FX/%s,"#,##0.00"),IF(F7=0,"%s","%s %s"&TEXT(-F7*FX/%s,"#,##0.00")))' % (
            win, sym, self.per, even, lose, sym, self.per), self.f(bold=True, font_size=14, align="center", bg_color=BAND), "")
        ws.set_row(8, 34)
        ws.conditional_format("B9:I9", {"type": "text", "criteria": "begins with", "value": "✔", "format": self.cf(bg_color="#D7EFDC", font_color="#1D6633")})
        ws.conditional_format("B9:I9", {"type": "text", "criteria": "begins with", "value": lose, "format": self.cf(bg_color="#FDE7B0", font_color="#7A4B00")})
        ws.write(10, 1, self.T("leg_title"), self.f(bold=True, font_size=13, font_color=self.dark))
        inp = dict(align="center", bg_color=INPUT, bold=True)
        rows = []
        for k, x in enumerate(legs):
            r = T0 + 2 + k
            rows.append([x["leg"], x["mode"], x["minutes"], x["fare"], ("f", "=E%d*FX/%s" % (r, self.per), x["fare"] * self.fx / self.per),
                         self.T("res_" + x.get("reserve", "not_needed")), ("link", x.get("url"), self.T("btn_book_short")), "O" if x["leg"] in p.get("legs", []) else "X"])
        cols = [(self.T("h_leg"), 24, dict(bold=True)), (self.T("h_mode"), 17, dict(align="center")),
                (self.T("h_minutes"), 9, dict(align="right", num_format="#,##0")),
                (self.T("h_fare_trip"), 11, dict(align="right", num_format=self.mt)), (self.T("h_fare_home"), 12, dict(align="right", num_format=self.mh)),
                (self.T("h_reserve_needed"), 11, dict(align="center")), self.linkcol(self.T("btn_book_short"), 10), (self.T("h_in_pass"), 10, inp)]
        a2, b2, _ = self.table(N, "Trans", T0, cols, rows)
        ws.data_validation("I%d:I%d" % (a2 + 1, b2 + 1), {"validate": "list", "source": ["O", "X"]})
        ws.data_validation("F%d:F%d" % (a2 + 1, b2 + 1), {"validate": "list", "source": [self.T("res_" + k) for k in ("required", "recommended", "not_needed")]})
        self.chips(ws, "G%d:G%d" % (a2 + 1, b2 + 1), self.reserves)
        ws.fit_to_pages(1, 1)
        ws.conditional_format("I%d:I%d" % (a2 + 1, b2 + 1), {"type": "cell", "criteria": "==", "value": '"O"', "format": self.cf(font_color="#1D6633", bg_color="#D7EFDC")})

    # ---------- budget ----------
    def sheet_budget(self):
        N, ws = "budget", self.head("budget", self.T("t_budget"), self.T("s_budget"), 6)
        items = self.d.get("budget", [])
        t0 = 4
        tot = t0 + max(1, len(items)) + 1  # total row, 0-based
        rows = []
        for k, (nm, amt, unit) in enumerate(items):
            r = t0 + 2 + k
            home = amt * (self.fx / self.per if unit == self.tc else 1)
            rows.append([nm, amt, unit, ("f", '=IF(D%d="%s",C%d*FX/%s,C%d)' % (r, self.tc, r, self.per, r), home),
                         ("f", "=E%d*PEOPLE" % r, home * self.d.get("people", 1)), ("f", "=IFERROR(E%d/E$%d,0)" % (r, tot + 1), 0)])
        whole = all(float(x[1]).is_integer() for x in items)
        cols = [(self.T("h_item"), 22, dict(bold=True)), (self.T("h_amount_pp"), 14, dict(align="right", bg_color=INPUT, num_format="#,##0" if whole else "#,##0.00")),
                (self.T("h_unit"), 8, dict(align="center", bg_color=INPUT)), (self.T("h_pp_home_cur"), 15, dict(align="right", num_format=self.mh)),
                (self.T("h_total_home_cur"), 16, dict(align="right", num_format=self.mh)), (self.T("h_share"), 16, dict(align="right", num_format="0%"))]
        a2, b2, _ = self.table(N, "Budget", t0, cols, rows)
        ws.data_validation("D%d:D%d" % (a2 + 1, b2 + 1), {"validate": "list", "source": [self.hc, self.tc]})
        ws.conditional_format("G%d:G%d" % (a2 + 1, b2 + 1), {"type": "data_bar", "bar_solid": True, "bar_color": self.acc, "min_type": "num", "min_value": 0, "max_type": "num", "max_value": 1})
        tf = dict(bold=True, bg_color=self.tint, top=2, top_color=self.dark, font_size=12)
        ws.set_row(tot, 32)
        ws.write(tot, 1, self.T("total"), self.f(**tf))
        for c in (2, 3):
            ws.write_blank(tot, c, None, self.f(**tf))
        ws.write_formula(tot, 4, "=SUM(E%d:E%d)" % (a2 + 1, b2 + 1), self.f(num_format=self.mh, align="right", **tf), 0)
        ws.write_formula(tot, 5, "=SUM(F%d:F%d)" % (a2 + 1, b2 + 1), self.f(num_format=self.mh, align="right", **tf), 0)
        ws.write_formula(tot, 6, "=SUM(G%d:G%d)" % (a2 + 1, b2 + 1), self.f(num_format="0%", align="right", **tf), 1)
        self.R["bud_pp"] = self.ref("budget", "$E$%d" % (tot + 1))
        if not items:
            return
        pal = [self.acc, mix(self.acc, "#FFFFFF", .35), "#F4A259", "#5B8E7D", "#BC4B51", "#8B80C7", "#E9C46A", "#9AA5B1"]
        ch = self.wb.add_chart({"type": "doughnut"})
        sh = self.N["budget"]
        ch.add_series({"name": self.T("chart_series"), "categories": "='%s'!$B$%d:$B$%d" % (sh, a2 + 1, b2 + 1), "values": "='%s'!$E$%d:$E$%d" % (sh, a2 + 1, b2 + 1),
                       "points": [{"fill": {"color": pal[i % len(pal)]}, "border": {"color": "#FFFFFF"}} for i in range(len(items))],
                       "data_labels": {"percentage": True, "font": {"name": self.font, "size": 10, "color": "#FFFFFF", "bold": True}}})
        ch.set_title({"name": self.T("chart_title"), "name_font": {"name": self.font, "size": 13, "color": TXT}})
        ch.set_legend({"position": "right", "font": {"name": self.font, "size": 10}})
        ch.set_hole_size(55)
        ch.set_size({"width": 560, "height": 300})
        ch.set_chartarea({"border": {"none": True}})
        ws.insert_chart(tot + 2, 1, ch, {"x_offset": 4, "y_offset": 4})
        ws.fit_to_pages(1, 1)  # table and chart on one printed page

    # ---------- packing list ----------
    def sheet_pack(self):
        N, ws = "pack", self.head("pack", self.T("t_pack"), self.T("s_pack"), 3)
        items = [x if isinstance(x, list) else [x, ""] for x in self.d.get("checklist", [])]
        done = set(self.d.get("checklist_done", []))
        a = 8  # first data row, 0-based
        b = a + max(1, len(items)) - 1
        B, C = "B%d:B%d" % (a + 1, b + 1), "C%d:C%d" % (a + 1, b + 1)
        n_done = sum(1 for x in items if x[0] in done)
        pct = n_done / max(1, len(items))
        fill = round(pct * 20)
        bar = '=REPT("■",ROUND(COUNTIF(%s,"☑")/MAX(1,COUNTA(%s))*20,0))&REPT("□",20-ROUND(COUNTIF(%s,"☑")/MAX(1,COUNTA(%s))*20,0))' % (B, C, B, C)
        ws.merge_range(4, 1, 4, 3, "", self.f(font_size=18, font_color=self.acc, bg_color=self.tint, align="center"))
        ws.write_formula(4, 1, bar, self.f(font_size=18, font_color=self.acc, bg_color=self.tint, align="center"), "■" * fill + "□" * (20 - fill))
        ws.set_row(4, 40)
        done_t = self.T("done_suffix")
        txt = '=COUNTIF(%s,"☑")&" / "&COUNTA(%s)&"%s · "&TEXT(COUNTIF(%s,"☑")/MAX(1,COUNTA(%s)),"0%%")' % (B, C, done_t, B, C)
        ws.merge_range(5, 1, 5, 3, "", self.f(bold=True, align="center", bg_color=self.tint))
        ws.write_formula(5, 1, txt, self.f(bold=True, align="center", bg_color=self.tint), "%d / %d%s · %d%%" % (n_done, len(items), done_t, pct * 100))
        self.R["chk_bar"], self.R["chk_txt"] = self.ref("pack", "$B$5"), self.ref("pack", "$B$6")
        rows = [["☑" if x[0] in done else "☐", x[0], x[1]] for x in items]
        cols = [(self.T("h_check_box"), 9, dict(align="center", bg_color=INPUT, font_size=14)), (self.T("h_pack_item"), 34, {}),
                (self.T("h_note"), 30, dict(font_color=SUB, font_size=10))]
        a2, b2, _ = self.table(N, "Check", 7, cols, rows, 28)
        ws.data_validation(B, {"validate": "list", "source": ["☐", "☑"]})
        ws.conditional_format("C%d:D%d" % (a2 + 1, b2 + 1), {"type": "formula", "criteria": '=$B%d="☑"' % (a2 + 1), "format": self.cf(font_color="#9CA3AF", font_strikeout=True)})
        ws.conditional_format(B, {"type": "cell", "criteria": "==", "value": '"☑"', "format": self.cf(font_color="#1D6633", bold=True)})

    # ---------- deals ----------
    def sheet_deals(self):
        N, ws = "deals", self.head("deals", self.T("t_deals"), self.T("s_deals"), 10)
        t0 = 4
        closed, soon, running, upcoming = (self.T(k) for k in ("st_closed", "st_soon", "st_running", "st_upcoming"))
        rows = []
        for k, x in enumerate(self.d.get("discounts", [])):
            r = t0 + 2 + k
            rows.append([x["name"], x["target"], x["benefit"], x["how"], pdate(x["start"]), pdate(x["end"]),
                         ("f", '=IF(G%d="","",G%d-TODAY())' % (r, r), ""),
                         ("f", '=IF(G%d="","",IF(H%d<0,"%s",IF(H%d<=7,"%s",IF(F%d>TODAY(),"%s","%s"))))' % (r, r, closed, r, soon, r, upcoming, running), ""),
                         ("link", x.get("url"), self.T("btn_official")), x.get("source", "")])
        cols = [(self.T("h_name"), 20, dict(bold=True)), (self.T("h_target"), 13, {}), (self.T("h_benefit"), 24, {}), (self.T("h_how"), 20, dict(font_size=10)),
                (self.T("h_start"), 11, dict(align="center", num_format="yyyy-mm-dd")), (self.T("h_end"), 11, dict(align="center", num_format="yyyy-mm-dd")),
                (self.T("h_left"), 9, dict(align="center", num_format=self.T("fmt_days"))), (self.T("h_status"), 15, dict(align="center")),
                self.linkcol(self.T("btn_official")), (self.T("h_source_short"), 16, dict(font_color=SUB, font_size=10))]
        a, b, _ = self.table(N, "Disc", t0, cols, rows, 32)
        self.chips(ws, "I%d:I%d" % (a + 1, b + 1), {closed: ("#E5E7EB", "#6B7280"), soon: ("#D93025", "#FFFFFF"), running: ("#D7EFDC", "#1D6633"), upcoming: ("#DCE6F5", "#25476E")})
        ws.conditional_format("H%d:H%d" % (a + 1, b + 1), {"type": "icon_set", "icon_style": "3_traffic_lights", "icons": [
            {"criteria": ">=", "type": "number", "value": 8}, {"criteria": ">=", "type": "number", "value": 0}]})
        self.R["disc_left"] = self.rng(N, 7, a)

    # ---------- sources ----------
    def sheet_src(self):
        N, ws = "src", self.head("src", self.T("t_src"), self.T("s_src"), 4)
        rows = [[x["fact"], ("link", x["url"], "🔗 " + urlparse(x["url"]).netloc.replace("www.", "")), pdate(x["checked"]), self.T("lvl_" + x["level"])]
                for x in self.d.get("sources", [])]
        cols = [(self.T("h_fact"), 40, {}), (self.T("h_url"), 26, dict(align="center", font_color=self.acc, underline=1)),
                (self.T("h_checked"), 12, dict(align="center", num_format="yyyy-mm-dd")), (self.T("h_level"), 11, dict(align="center"))]
        a, b, _ = self.table(N, "Src", 4, cols, rows)
        self.chips(ws, "E%d:E%d" % (a + 1, b + 1), {self.T("lvl_official"): ("#D7EFDC", "#1D6633"), self.T("lvl_cross"): ("#FDE7B0", "#7A4B00")})
        self.R["src_dates"] = self.rng(N, 3, a)

    # ---------- home ----------
    def sheet_home(self, tmpdir):
        d, ws = self.d, self.ws["home"]
        ws.set_column(0, NH - 1, 1.9)
        ws.set_default_row(24)
        ws.hide_gridlines(2)
        im = load_banner(d.get("pixel_art"), self.acc, tmpdir)
        for y in range(14):
            ws.set_row(y, 13.5)
            for x in range(NH):
                r, g, b = im.getpixel((x, y))
                ws.write_blank(y, x, None, self.f(bg_color="#%02X%02X%02X" % (r, g, b)))
        ws.set_row(14, 8)
        ws.set_row(15, 46)
        ws.merge_range(15, 1, 15, 46, d["title"], self.f(font_size=28, bold=True, font_color=self.dark))
        ws.set_row(16, 26)
        ws.merge_range(16, 1, 16, 46, d.get("subtitle", ""), self.f(font_size=11, font_color=SUB))
        nights = (self.end - self.start).days
        ws.set_row(17, 26)
        ws.merge_range(17, 1, 17, 46, "📅 %s – %s  (%s)   ·   📍 %s" % (self.start.strftime("%Y.%m.%d"), self.end.strftime("%m.%d"),
                       self.T("nights", n=nights, nd=nights + 1), d["city"]), self.f(font_size=13, bold=True, font_color=self.acc))
        ws.set_row(18, 10)

        def card(r, c1, c2, label, value, sub, vkw=None, inp=False, formula=False, cached=""):
            bg = INPUT if inp else self.tint
            ws.set_row(r, 22)
            ws.set_row(r + 1, 40)
            ws.set_row(r + 2, 22)
            ws.merge_range(r, c1, r, c2, label, self.f(bg_color=bg, font_size=10, bold=True, font_color=SUB, indent=1))
            vf = self.f(**{**dict(bg_color=bg, font_size=24, bold=True, font_color=self.dark, indent=1), **(vkw or {})})
            ws.merge_range(r + 1, c1, r + 1, c2, "" if formula else value, vf)
            if formula:
                ws.write_formula(r + 1, c1, value, vf, cached)
            sf = self.f(bg_color=bg, font_size=10, font_color=SUB, indent=1)
            if isinstance(sub, tuple):
                ws.merge_range(r + 2, c1, r + 2, c2, "", sf)
                ws.write_formula(r + 2, c1, sub[0], sf, sub[1])
            else:
                ws.merge_range(r + 2, c1, r + 2, c2, sub, sf)

        S, E = self.start, self.end
        sdate = "DATE(%d,%d,%d)" % (S.year, S.month, S.day)
        edate = "DATE(%d,%d,%d)" % (E.year, E.month, E.day)
        card(19, 1, 14, "D-DAY", '=IF(TODAY()<%s,"D-"&(%s-TODAY()),IF(TODAY()<=%s,"%s","%s"))' % (sdate, sdate, edate, self.T("on_trip"), self.T("back")),
             self.T("departs", mon=S.strftime("%b"), m=S.month, dom=S.day, n=nights, nd=nights + 1),
             formula=True, cached="D-?")
        fxfmt = '"%s %s = "%s' % (f"{self.per:,}", self.tc, money(self.hc, 2))
        card(19, 17, 30, self.T("c_fx"), self.fx, self.T("c_fx_sub"), vkw=dict(num_format=fxfmt, font_size=20), inp=True)
        card(19, 33, 46, self.T("c_people"), d.get("people", 1), self.T("c_people_sub"), vkw=dict(num_format=self.T("fmt_people")), inp=True)
        home = self.N["home"]
        self.wb.define_name("FX", "='%s'!$R$21" % home)
        self.wb.define_name("PEOPLE", "='%s'!$AH$21" % home)
        ws.data_validation(20, 17, 20, 17, {"validate": "decimal", "criteria": ">", "value": 0, "input_title": self.T("fx_title"), "input_message": self.T("fx_msg")})
        ws.data_validation(20, 33, 20, 33, {"validate": "integer", "criteria": ">=", "value": 1})
        ws.set_row(22, 10)
        bp = self.R["bud_pp"]
        card(23, 1, 14, self.T("c_pp"), "=%s" % bp, self.T("c_pp_sub"), vkw=dict(num_format=self.mh, font_size=20), formula=True, cached=0)
        card(23, 17, 30, self.T("c_total"), "=%s*PEOPLE" % bp, ('="%s"&PEOPLE&"%s"' % (self.T("people_pre"), self.T("people_post")), ""), vkw=dict(num_format=self.mh, font_size=20), formula=True, cached=0)
        card(23, 33, 46, self.T("c_total_trip"), "=%s*PEOPLE/FX*%s" % (bp, self.per), self.T("c_total_trip_sub"), vkw=dict(num_format=self.mt, font_size=20), formula=True, cached=0)
        ws.set_row(26, 10)
        card(27, 1, 20, self.T("c_pack"), "=" + self.R["chk_bar"], ("=" + self.R["chk_txt"], ""), vkw=dict(font_size=13, font_color=self.acc), formula=True)
        card(27, 23, 32, self.T("c_soon"), '=COUNTIFS(%s,">=0",%s,"<=7")&"%s"' % (self.R["disc_left"], self.R["disc_left"], self.T("count_suffix")),
             self.T("c_soon_sub"), formula=True, cached="0" + self.T("count_suffix"))
        card(27, 35, 46, self.T("c_spark"), "", self.T("c_spark_sub"), vkw=dict(font_size=12))
        ws.add_sparkline(28, 35, {"range": self.R["day_cost"], "type": "column", "series_color": self.acc, "high_point": True, "markers": False, "min": 0})
        ws.set_row(30, 10)

        # today's plan
        dayx = 'IF(AND(TODAY()>=%s,TODAY()<=%s),TODAY()-%s+1,1)' % (sdate, edate, sdate)
        ws.set_row(31, 30)
        ws.merge_range(31, 1, 31, 22, self.T("today"), self.f(font_size=15, bold=True, font_color=self.dark))
        lab = '=IF(AND(TODAY()>=%s,TODAY()<=%s),"%s"&%s,"%s")' % (sdate, edate, self.T("today_day"), dayx, self.T("preview_day1"))
        ws.merge_range(31, 23, 31, 46, "", self.f(align="right", bold=True, font_color=self.acc))
        ws.write_formula(31, 23, lab, self.f(align="right", bold=True, font_color=self.acc), self.T("preview_day1"))
        hf = self.f(bg_color=self.dark, font_color="#FFFFFF", bold=True, font_size=10, align="center")
        ws.set_row(32, 22)
        for c1, c2, t in [(1, 5, self.T("h_time")), (6, 17, self.T("h_place")), (18, 35, self.T("h_todo")), (36, 40, self.T("h_kind")), (41, 46, self.T("h_pp_cost"))]:
            ws.merge_range(32, c1, 32, c2, t, hf)
        K = self.R["itin_key"]

        def look(col, i):
            return '=IFERROR(INDEX(%s,MATCH(%s&"#%d",%s,0)),"")' % (self.rng("itin", col, self.R["itin_first"]), dayx, i, K)
        for i in range(1, 7):
            r = 32 + i
            ws.set_row(r, 28)
            line = dict(bottom=1, bottom_color=LINE)
            for c1, c2, col, kw in [(1, 5, 3, dict(align="center", bold=True, font_color=self.acc)), (6, 17, 4, dict(bold=True)), (18, 35, 5, dict(font_size=10)),
                                    (36, 40, 6, dict(align="center", font_size=10)), (41, 46, 9, dict(align="right", num_format=signed(self.mt), indent=1))]:
                fm = self.f(**kw, **line)
                ws.merge_range(r, c1, r, c2, "", fm)
                ws.write_formula(r, c1, look(col, i), fm, "")
        self.chips(ws, "AK34:AO39", self.kinds)
        ws.set_row(39, 10)
        # shortcuts
        ws.set_row(40, 30)
        ws.merge_range(40, 1, 40, 46, self.T("shortcuts"), self.f(font_size=15, bold=True, font_color=self.dark))
        for k, (icon, key) in enumerate([("📅", "itin"), ("🗺", "map"), ("🍜", "food"), ("🏨", "stay"), ("🚆", "trans"),
                                         ("💰", "budget"), ("🧳", "pack"), ("🎟", "deals"), ("📚", "src")]):
            r = 41 + (k // 3) * 2
            c1 = 1 + (k % 3) * 16
            ws.set_row(r, 34)
            ws.set_row(r + 1, 8)
            fm = self.linkfmt(font_size=12)
            lbl = "%s %s" % (icon, self.N[key])
            ws.merge_range(r, c1, r, c1 + 13, lbl, fm)
            ws.write_url(r, c1, "internal:'%s'!A1" % self.N[key], fm, lbl)
        ws.set_row(47, 12)
        ws.set_row(48, 24)
        ws.merge_range(48, 1, 48, 46, "", self.f(font_size=10, font_color=SUB))
        ws.write_formula(48, 1, '="%s"&TEXT(MAX(%s),"yyyy.mm.dd")&"  ·  %s"' % (self.T("checked_on"), self.R["src_dates"], self.T("disclaimer")),
                         self.f(font_size=10, font_color=SUB), "")
        if d.get("note"):
            ws.set_row(49, 24)
            ws.merge_range(49, 1, 49, 46, d["note"], self.f(font_size=10, font_color="#B45309", bold=True))
        ws.print_area(0, 0, 49, NH - 1)
        ws.fit_to_pages(1, 1)
        ws.set_portrait()
        ws.activate()

    def build(self, tmpdir):
        # budget and packing first: the home cards read their cells
        self.sheet_itin()
        self.sheet_map(tmpdir)
        self.sheet_food()
        self.sheet_stay()
        self.sheet_transport()
        self.sheet_budget()
        self.sheet_pack()
        self.sheet_deals()
        self.sheet_src()
        self.sheet_home(tmpdir)
        self.wb.set_properties({"title": self.d["title"], "author": "tripxl", "comments": self.T("props_comment")})
        self.wb.close()


def build(data, out, lang=None, font=None):
    """Build `out` (.xlsx path) from an already validated trip dict."""
    lang = lang or data.get("lang", "en")
    with tempfile.TemporaryDirectory() as tmp:
        Kit(data, str(out), lang, font).build(tmp)
    return out
