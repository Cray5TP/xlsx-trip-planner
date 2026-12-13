import copy
import json
import os
import subprocess
import sys
import zipfile
from pathlib import Path
from importlib import resources

import openpyxl
import pytest
from jsonschema import Draft202012Validator

from tripxl import SCHEMA, TripError, build_file, validate
from tripxl.cli import main
from tripxl.labels import LABELS
from tripxl.schema import problems


ROOT = Path(__file__).resolve().parents[1]


def example():
    return json.loads(resources.files("tripxl").joinpath("data/kyoto.json").read_text(encoding="utf-8"))


@pytest.fixture(scope="module")
def xlsx(tmp_path_factory):
    d = tmp_path_factory.mktemp("book")
    (d / "trip.json").write_text(json.dumps(example()), encoding="utf-8")
    return build_file(d / "trip.json", d / "trip.xlsx")


@pytest.fixture(scope="module")
def wb(xlsx):
    return openpyxl.load_workbook(xlsx)


def test_example_is_valid():
    assert problems(example()) == []


def test_repo_example_matches_packaged_example():
    repo = ROOT / "examples" / "kyoto.json"
    assert json.loads(repo.read_text(encoding="utf-8")) == example()


def test_sheets(wb):
    assert wb.sheetnames == ["Home", "Itinerary", "Map", "Food", "Stay", "Transport", "Budget", "Packing", "Deals", "Sources"]


def test_no_macros(xlsx):
    names = zipfile.ZipFile(xlsx).namelist()
    assert not any("vba" in n.lower() for n in names)


def test_formulas_and_names(wb):
    assert "FX" in wb.defined_names and "PEOPLE" in wb.defined_names
    itin = wb["Itinerary"]
    formulas = [c.value for row in itin.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("=")]
    assert any("SUMIF" in f for f in formulas) and any("*FX/" in f for f in formulas)
    assert wb["Budget"]["E7"].value.startswith("=IF(D")  # per-person home currency
    assert wb["Home"]["B35"].value.startswith("=IFERROR(INDEX(")  # today's plan lookup


def test_tables_and_filters(wb):
    assert {t for s in wb for t in s.tables} == {"Itin", "MapPts", "Food", "Stay", "Trans", "Budget", "Check", "Disc", "Src"}


def test_data_validation(wb):
    lists = [dv.formula1 for s in wb for dv in s.data_validations.dataValidation if dv.type == "list"]
    assert '"Food,Transit,Sights,Stay,Shopping"' in lists
    assert '"O,X"' in lists and '"USD,JPY"' in lists and '"☐,☑"' in lists
    assert any(dv.type == "decimal" for dv in wb["Home"].data_validations.dataValidation)  # exchange-rate cell


def test_conditional_formats(wb):
    n = lambda ws: sum(len(r.rules) for r in ws.conditional_formatting)
    assert n(wb["Itinerary"]) >= 10  # kind chips, booking chips, data bars
    assert n(wb["Deals"]) >= 5  # status chips + icon set
    assert n(wb["Packing"]) == 2


def test_chart_and_sparkline(xlsx, wb):
    assert len(wb["Budget"]._charts) == 1
    z = zipfile.ZipFile(xlsx)
    assert any("sparklineGroup" in z.read(n).decode() for n in z.namelist() if n.startswith("xl/worksheets/sheet"))


def test_links(wb):
    links = [c.value for row in wb["Itinerary"].iter_rows() for c in row if isinstance(c.value, str) and "HYPERLINK" in c.value]
    assert links and all("google.com/maps" in x for x in links)
    assert any(c.hyperlink for row in wb["Map"].iter_rows() for c in row)  # per-day route buttons


@pytest.mark.parametrize("lang,home", [("ko", "홈"), ("ja", "ホーム")])
def test_languages(tmp_path, lang, home):
    (tmp_path / "t.json").write_text(json.dumps(example()), encoding="utf-8")
    out = build_file(tmp_path / "t.json", tmp_path / "t.xlsx", lang=lang)
    names = openpyxl.load_workbook(out).sheetnames
    assert names[0] == home and len(names) == 10


def test_label_tables_complete():
    assert set(LABELS["ko"]) == set(LABELS["en"]) == set(LABELS["ja"])


def test_font_option(tmp_path):
    (tmp_path / "t.json").write_text(json.dumps(example()), encoding="utf-8")
    out = build_file(tmp_path / "t.json", tmp_path / "t.xlsx", font="Arial")
    assert openpyxl.load_workbook(out)["Itinerary"]["B2"].font.name == "Arial"


def test_schema_is_valid_json_schema():
    Draft202012Validator.check_schema(SCHEMA)
    assert main(["schema"]) == 0


def break_it(path, value):
    d = copy.deepcopy(example())
    cur = d
    for p in path[:-1]:
        cur = cur[p]
    cur[path[-1]] = value
    return d


@pytest.mark.parametrize("path,value,expect", [
    (["itinerary", 2, "kind"], "museum", "itinerary[2].kind: 'museum' is not one of food, transport"),
    (["start"], "April 6", "start: 'April 6' does not match"),
    (["itinerary", 0, "day"], "one", "itinerary[0].day: 'one' is not of type 'integer'"),
    (["budget", 1, 2], "EUR", "budget[1][2]: 'EUR' must be the home or trip currency"),
    (["end"], "2027-04-01", "end: 2027-04-01 is before start 2027-04-06"),
    (["pass", "legs"], ["Nowhere → Nowhere"], "pass.legs: 'Nowhere → Nowhere' does not match any transport[].leg"),
    (["fx"], -1, "fx: -1 is less than or equal to the minimum of 0"),
])
def test_clear_errors(path, value, expect):
    with pytest.raises(TripError) as e:
        validate(break_it(path, value))
    assert expect in str(e.value)


def test_missing_required_field_named():
    d = example()
    del d["city"]
    with pytest.raises(TripError, match="'city' is a required property"):
        validate(d)


def test_cli_reports_bad_file(tmp_path, capsys):
    bad = tmp_path / "bad.json"
    bad.write_text('{"title": "x"}', encoding="utf-8")
    assert main(["build", str(bad), "-o", str(tmp_path / "o.xlsx")]) == 1
    assert "invalid trip file" in capsys.readouterr().err
    assert not (tmp_path / "o.xlsx").exists()


def test_minimal_trip_builds(tmp_path):
    d = {"title": "Min", "start": "2027-01-01", "end": "2027-01-02", "city": "X",
         "itinerary": [{"day": 1, "date": "2027-01-01", "time": "09:00", "place": "A", "todo": "t", "kind": "food"}]}
    (tmp_path / "m.json").write_text(json.dumps(d), encoding="utf-8")
    assert openpyxl.load_workbook(build_file(tmp_path / "m.json", tmp_path / "m.xlsx")).sheetnames[0] == "Home"


def test_example_redirect_is_utf8():
    # a cp949 console must not leak into `tripxl example > trip.json`
    env = {**os.environ, "PYTHONIOENCODING": "cp949", "PYTHONPATH": str(ROOT / "src")}
    out = subprocess.run([sys.executable, "-m", "tripxl", "example"], capture_output=True, env=env, check=True)
    assert json.loads(out.stdout.decode("utf-8")) == example()
