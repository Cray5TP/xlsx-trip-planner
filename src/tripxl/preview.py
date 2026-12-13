"""Render every sheet to PNG (needs the `preview` extra: pymupdf, plus pywin32 + Excel or LibreOffice).

Usage: python -m tripxl.preview book.xlsx [out_dir]
Excel (win32com) is tried first; without it, LibreOffice (`soffice`) is used. Formula errors (#NAME? and
friends) are reported when Excel does the rendering.
"""
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import fitz  # PyMuPDF


def _pdf_to_png(pdf, outdir, stem, zoom):
    out = []
    with fitz.open(pdf) as doc:
        for p, page in enumerate(doc, 1):
            png = Path(outdir) / ("%s%s.png" % (stem, "" if p == 1 else "_p%d" % p))
            page.get_pixmap(matrix=fitz.Matrix(zoom, zoom)).save(png)
            out.append(png)
    return out


def with_excel(xlsx, outdir, tmp, zoom):
    import win32com.client
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    pngs, errs = [], []
    try:
        wb = xl.Workbooks.Open(str(xlsx))
        xl.CalculateFull()
        for i, ws in enumerate(wb.Worksheets, 1):
            v = ws.UsedRange.Value
            if isinstance(v, tuple):
                for r, row in enumerate(v, 1):
                    for c, x in enumerate(row, 1):
                        if isinstance(x, str) and x.startswith("#") and x.endswith(("!", "?", "A")):
                            errs.append((ws.Name, r, c, x))
                        elif isinstance(x, int) and -2146826300 < x < -2146826000:  # raw COM error codes
                            errs.append((ws.Name, r, c, x))
            pdf = Path(tmp) / ("sheet_%d.pdf" % i)
            ws.ExportAsFixedFormat(0, str(pdf))
            pngs += _pdf_to_png(pdf, outdir, "%s_%02d_%s" % (xlsx.stem, i, ws.Name), zoom)
        wb.Close(False)
    finally:
        xl.Quit()
    return pngs, errs


def with_libreoffice(xlsx, outdir, tmp, zoom):
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        raise RuntimeError("neither Excel (pywin32) nor LibreOffice (soffice) is available")
    subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", str(tmp), str(xlsx)], check=True, capture_output=True)
    return _pdf_to_png(Path(tmp) / (xlsx.stem + ".pdf"), outdir, xlsx.stem + "_page", zoom), None


def preview(xlsx, outdir, zoom=2.2):
    """Returns (png paths, error cells or None, engine name)."""
    xlsx, outdir = Path(xlsx).resolve(), Path(outdir).resolve()
    outdir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        try:
            return (*with_excel(xlsx, outdir, tmp, zoom), "Excel")
        except Exception as e:  # no pywin32 / no Excel: fall back
            print("Excel not usable (%s), trying LibreOffice" % e, file=sys.stderr)
            return (*with_libreoffice(xlsx, outdir, tmp, zoom), "LibreOffice")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")  # sheet names may be non-ASCII
    out = sys.argv[2] if len(sys.argv) > 2 else str(Path(sys.argv[1]).parent / "preview")
    pngs, errs, engine = preview(sys.argv[1], out)
    print("engine:", engine)
    for p in pngs:
        print(p)
    print("error cells:", errs if errs else ("none" if errs is not None else "not checked"))
