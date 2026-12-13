"""Measures build time and the native Excel features inside the generated workbook.

Run from the repo root:  python analysis/bench.py   -> writes analysis/results.json
Everything is read back from the .xlsx itself (zip + XML), not from the builder's own bookkeeping.
"""
import json
import platform
import re
import statistics
import subprocess
import sys
import tempfile
import time
import zipfile
from datetime import date
from importlib import metadata
from importlib import resources
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from tripxl import build, validate  # noqa: E402

RUNS = 20


def count(z, pattern, folder="xl/worksheets/"):
    return sum(len(re.findall(pattern, z.read(n).decode("utf-8"))) for n in z.namelist() if n.startswith(folder) and n.endswith(".xml"))


def features(path):
    z = zipfile.ZipFile(path)
    names = z.namelist()
    wb_xml = z.read("xl/workbook.xml").decode("utf-8")
    return {
        "sheets": len(re.findall(r"<sheet ", wb_xml)),
        "tables": len([n for n in names if n.startswith("xl/tables/")]),
        "data_validations": count(z, r"<dataValidation "),
        "conditional_format_ranges": count(z, r"<conditionalFormatting"),
        "conditional_format_rules": count(z, r"<cfRule "),
        "charts": len([n for n in names if n.startswith("xl/charts/chart")]),
        "sparklines": count(z, r"<x14:sparkline>"),
        "hyperlink_formulas": count(z, r"<f>HYPERLINK\("),
        "hyperlink_cells": count(z, r"<hyperlink "),
        "formulas": count(z, r"<f[ >]"),
        "defined_names": len(re.findall(r"<definedName ", wb_xml)) - len(re.findall(r'_xlnm', wb_xml)),
        "images": len([n for n in names if n.startswith("xl/media/")]),
        "has_vba_project": any("vbaProject" in n for n in names),
        "file_size_kb": round(Path(path).stat().st_size / 1024, 1),
    }


def cpu_name():
    try:
        out = subprocess.run(["powershell", "-NoProfile", "-Command", "(Get-CimInstance Win32_Processor).Name"], capture_output=True, text=True, timeout=20)
        return out.stdout.strip() or platform.processor()
    except Exception:
        return platform.processor()


def excel_check(path):
    """Open in real Excel, recalculate everything, count error cells. None when Excel is not installed."""
    try:
        import win32com.client
    except ImportError:
        return None
    try:
        xl = win32com.client.DispatchEx("Excel.Application")
    except Exception:
        return None
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        wb = xl.Workbooks.Open(str(Path(path).resolve()))
        xl.CalculateFull()
        errors = 0
        for ws in wb.Worksheets:
            try:  # formula cells that evaluate to an error (COM raises when there are none)
                errors += ws.UsedRange.SpecialCells(-4123, 16).Count
            except Exception:
                pass
        result = {"excel_version": xl.Version, "recalculated_ok": True, "formula_error_cells": errors}
        wb.Close(False)
        return result
    finally:
        xl.Quit()


def main():
    data = json.loads(resources.files("tripxl").joinpath("data/kyoto.json").read_text(encoding="utf-8"))
    validate(data)
    res = {"date": date.today().isoformat(), "machine": {"cpu": cpu_name(), "python": platform.python_version(), "os": platform.platform(),
           "xlsxwriter": metadata.version("xlsxwriter"), "pillow": metadata.version("pillow")},
           "example": {"itinerary_rows": len(data["itinerary"]), "food": len(data["food"]), "stay": len(data["stay"]),
                       "transport_legs": len(data["transport"]), "budget_items": len(data["budget"])},
           "runs": RUNS, "build": {}}
    with tempfile.TemporaryDirectory() as tmp:
        for lang in ("en", "ko", "ja"):
            out = Path(tmp) / f"{lang}.xlsx"
            build(data, out, lang)  # warm-up
            ms = []
            for _ in range(RUNS):
                t = time.perf_counter()
                build(data, out, lang)
                ms.append((time.perf_counter() - t) * 1000)
            res["build"][lang] = {"median_ms": round(statistics.median(ms)), "min_ms": round(min(ms)), "max_ms": round(max(ms))}
        res["features"] = features(Path(tmp) / "en.xlsx")
        res["excel_check"] = excel_check(Path(tmp) / "en.xlsx")
    res["native_feature_total"] = sum(res["features"][k] for k in (
        "tables", "data_validations", "conditional_format_ranges", "charts", "sparklines", "hyperlink_formulas", "hyperlink_cells"))
    Path(__file__).with_name("results.json").write_text(json.dumps(res, indent=2), encoding="utf-8")
    print(json.dumps(res, indent=2))


if __name__ == "__main__":
    main()
