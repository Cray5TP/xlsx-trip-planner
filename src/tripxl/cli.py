"""Command line: tripxl build trip.json -o trip.xlsx | tripxl schema | tripxl example."""
import argparse
import json
import sys
from importlib import resources
from pathlib import Path

from .kit import build
from .schema import SCHEMA, TripError, validate


def build_file(src, out=None, lang=None, font=None):
    """Read a trip JSON file, validate it and write the .xlsx. Returns the output path."""
    data = validate(json.loads(Path(src).read_text(encoding="utf-8")))
    out = Path(out) if out else Path(src).with_suffix(".xlsx")
    build(data, out, lang, font)
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(prog="tripxl", description="Turn a trip JSON file into a macro-free Excel planner.")
    sub = ap.add_subparsers(dest="cmd", required=True)
    b = sub.add_parser("build", help="build an .xlsx from a trip JSON file")
    b.add_argument("trip", help="trip JSON file")
    b.add_argument("-o", "--out", help="output .xlsx (default: next to the JSON)")
    b.add_argument("--lang", choices=["en", "ko", "ja"], help="label language (default: the file's `lang`, else en)")
    b.add_argument("--font", help="workbook font (default: Calibri, Malgun Gothic for ko, Yu Gothic for ja)")
    sub.add_parser("schema", help="print the JSON schema of a trip file")
    sub.add_parser("example", help="print the bundled example trip (4 days in Kyoto, fictional)")
    a = ap.parse_args(argv)
    if hasattr(sys.stdout, "reconfigure"):  # `tripxl example > trip.json` must write UTF-8 even on a cp949/cp1252 console
        sys.stdout.reconfigure(encoding="utf-8")
    if a.cmd == "schema":
        print(json.dumps(SCHEMA, indent=2, ensure_ascii=False))
    elif a.cmd == "example":
        sys.stdout.write(resources.files("tripxl").joinpath("data/kyoto.json").read_text(encoding="utf-8"))
    else:
        try:
            print(build_file(a.trip, a.out, a.lang, a.font))
        except (OSError, ValueError) as e:  # ValueError covers TripError, bad JSON and bad encoding
            print("tripxl: %s" % e, file=sys.stderr)
            return 1
    return 0
