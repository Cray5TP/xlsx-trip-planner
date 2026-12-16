<p align="center"><img src="assets/hero.png" alt="One JSON file, a 10-sheet Excel planner: 153 native Excel features, 0 macros, measured." width="100%"></p>

<p align="center">
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-191919?style=flat-square" alt="MIT"></a>
  <img src="https://img.shields.io/badge/python-3.10%2B-338ced?style=flat-square" alt="Python 3.10+">
  <img src="https://img.shields.io/badge/tests-26_passed-00a888?style=flat-square" alt="26 tests passed">
  <img src="https://img.shields.io/badge/macros-none-e76624?style=flat-square" alt="no macros">
</p>

<h1 align="center">🧳 One JSON file becomes a 10-sheet Excel trip planner<br>with 153 native features and 0 macros.</h1>

<h3 align="center">tripxl turns a trip JSON into a polished .xlsx: filterable itinerary tables, dropdowns, color chips, a budget donut, sparklines and map links.<br>Everything below was counted inside the generated file and recalculated in real Excel.</h3>

<br>

<table align="center"><tr>
<td align="center" width="33%"><h2>⚡ 177 ms</h2><b>to build the whole workbook</b><br><sub>median of 20 builds, English labels, 19 itinerary rows</sub></td>
<td align="center" width="33%"><h2>🧩 153</h2><b>native Excel features</b><br><sub>9 tables, 9 dropdowns, 16 conditional-format ranges, 1 chart, 1 sparkline, 117 links</sub></td>
<td align="center" width="33%"><h2>✅ 0 + 0</h2><b>macros and Excel error cells</b><br><sub>no <code>vbaProject</code>; Excel 16.0 recalculated 241 formulas</sub></td>
</tr></table>

<p align="center"><a href="#-install">🚀 Install</a> · <a href="#-results">📊 Results</a> · <a href="#%EF%B8%8F-how-it-works">⚙️ How it works</a> · <a href="#-claude-code-skill">🤖 Claude Code skill</a> · <a href="README.ko.md">🇰🇷 한국어</a></p>

<p align="center"><img src="assets/results.png" alt="Home, Itinerary, Transport and Budget sheets rendered by Excel 16.0" width="100%"></p>

> [!TIP]
> **Want to see it first?** Open [examples/kyoto_en.xlsx](examples/kyoto_en.xlsx) (also [Korean](examples/kyoto_ko.xlsx) and [Japanese](examples/kyoto_ja.xlsx)). It is a fictional 4-day Kyoto trip built from [examples/kyoto.json](examples/kyoto.json).

## 🌱 New here?

Planning a trip in a spreadsheet means building the same tables, dropdown lists and budget formulas over and over. tripxl does that boring part for you: you write your trip as a simple text file (or ask an AI assistant to write it), run one command, and get a ready-made Excel workbook with ten sheets, such as itinerary, map links, budget and packing list. It is for travellers who like spreadsheets, and for anyone who wants Excel files made by a program. The headline "153 native features, 0 macros" means everything in the file is a normal built-in Excel feature (tables, dropdowns, charts), not a hidden script, so you can open, edit and share it like any other Excel file with nothing to switch on.

<p align="center"><img src="assets/flow.gif" alt="A trip.json is typed, tripxl build runs, the Excel home sheet appears and the feature counters count up" width="88%"></p>

## Before → After

<p align="center"><img src="assets/before-after.png" alt="Before and after" width="100%"></p>

Left: the trip as JSON (the tool's input). Right: the itinerary sheet of the .xlsx that tripxl built from it, rendered through Excel. Regenerate with `python analysis/before_after.py` (needs Excel or LibreOffice, and PyMuPDF).

## 🤔 Why

Trip spreadsheets are tedious to build by hand: the same table styling, the same dropdowns, the same budget math, every time. With tripxl you only write the data (or ask an AI assistant to write it) and the workbook is generated. The result is plain Excel. You can edit it, filter it, share it. No macros, no add-ins, nothing to enable.

| Sheet | What you get |
|---|---|
| 🏠 Home | D-day, exchange-rate and people inputs (yellow cells), budget cards, a spend-per-day sparkline, today's plan, shortcuts |
| 📅 Itinerary | Day summary with formulas, filterable table, kind and booking chips, data bars, map and street-view links |
| 🗺 Map | One-click route per day (Google Maps), numbered pin sketch, place table |
| 🍜 Food · 🏨 Stay | Shortlists with booking chips, price data bars, links |
| 🚆 Transport | Pass profit check: flip the **In pass** cell between O and X and the saving recalculates |
| 💰 Budget | Per person and total in your home currency, share bars, doughnut chart |
| 🧳 Packing · 🎟 Deals · 📚 Sources | Checkbox list with progress bar, deals with days-left status, sources with check dates |

## 🚀 Install

<p align="center"><img src="assets/terminal.gif" alt="pip install, tripxl example, tripxl build, a validation error and pytest with real output" width="88%"></p>

```sh
git clone https://github.com/Cray5TP/xlsx-trip-planner
cd xlsx-trip-planner
pip install -e .

tripxl example > trip.json                     # 4-day Kyoto sample (fictional)
tripxl build trip.json -o trip.xlsx            # English labels, Calibri
tripxl build trip.json -o viaje.xlsx --lang ko --font "Malgun Gothic"
tripxl schema > trip.schema.json               # every field, enum and type
```

Python 3.10+. Dependencies: `xlsxwriter`, `pillow`, `jsonschema`, `openpyxl`. Sheet previews need `pip install -e ".[preview]"` (PyMuPDF, plus pywin32 and Excel, or LibreOffice).

## 📊 Results

Measured on 2026-12-14 with the bundled Kyoto example (19 itinerary rows, 4 food, 3 stay, 8 transport legs, 8 budget items) on Windows 11, AMD Ryzen 9 7950X3D, Python 3.12.8, xlsxwriter 3.3.1. Every number comes from `python analysis/bench.py`, which writes [analysis/results.json](analysis/results.json).

- **153 native Excel features.** Read back from the .xlsx zip: 9 tables, 9 data validations, 16 conditional-format ranges (41 rules), 1 chart, 1 sparkline, 117 hyperlinks (95 `HYPERLINK()` formulas + 22 link cells). Plus 241 formulas and 2 defined names (`FX`, `PEOPLE`).
- **No macros.** The file contains no `vbaProject` part.
- **About 0.2 s per build.** Median 177 ms (en), 202 ms (ko), 183 ms (ja), 20 builds each after a warm-up, including the pixel banner and the pin sketch. Medians moved between 164 and 223 ms across runs on this PC.
- **59.2 KB.** The whole workbook with one image.
- **0 error cells.** Excel 16.0 opened the file, ran a full recalculation and found no `#NAME?`, `#REF!` or `#DIV/0!`.

**How to read these numbers**

- **Build time (ms).** How long making the workbook takes. About 0.2 s is instant for a person; it only matters if you build thousands of files.
- **Native Excel features (153).** A count of real Excel objects inside the file. More means a richer sheet; what matters is that they are real features and not pictures.
- **Macros: 0.** Good. A macro is a small program hidden in a file, and many people (and email filters) distrust it. 0 means the file is just data and formulas.
- **Error cells: 0.** Good. Excel error cells look like `#NAME?` or `#REF!`. Zero means every formula worked when Excel recalculated.
- **File size (59.2 KB).** Small enough to email.

<table><tr>
<td width="50%"><img src="assets/fig1-features.png" alt="Fig. 1 native features inside the xlsx"><br><sub><b>Fig. 1</b> What is inside the .xlsx: 153 native features, 241 formulas, 0 macros.</sub></td>
<td width="50%"><img src="assets/fig2-build-time.png" alt="Fig. 2 build time per language"><br><sub><b>Fig. 2</b> Build time, median of 20: 177 / 202 / 183 ms for en / ko / ja.</sub></td>
</tr><tr>
<td><img src="assets/fig3-languages.png" alt="Fig. 3 same JSON, three label languages"><br><sub><b>Fig. 3</b> The Home sheet in English, Korean and Japanese, rendered by Excel.</sub></td>
<td><img src="assets/fig4-errors.png" alt="Fig. 4 validation errors by field"><br><sub><b>Fig. 4</b> Two mistakes in one file, reported together with their field paths.</sub></td>
</tr></table>

Sheet previews of every page are in [assets/previews](assets/previews). They were rendered with **Microsoft Excel 16.0** through `win32com` (`python analysis/make_previews.py`). LibreOffice is the built-in fallback, but it is not installed here, so that path is untested.

## ⚙️ How it works

- **One JSON in, one workbook out.** [`src/tripxl/schema.py`](src/tripxl/schema.py) validates the file first and lists every problem with its path (`itinerary[2].kind: 'museum' is not one of ...`). [`src/tripxl/kit.py`](src/tripxl/kit.py) then writes the workbook with xlsxwriter, so every feature is a real Excel object (tables, validations, conditional formats, chart, sparkline), not an image.
- **Formulas stay live.** Day totals, budget totals, the pass check and the today's-plan list are formulas. Change the exchange rate or the headcount on Home and everything follows through the named cells `FX` and `PEOPLE`.
- **Minimal JSON.** Required: `title`, `start`, `end`, `city`, `itinerary`. Everything else (food, stay, transport, pass, budget, checklist, discounts, sources) is optional. Run `tripxl schema` for the full list.

```json
{ "title": "Kyoto in 4 days", "start": "2027-04-06", "end": "2027-04-09", "city": "Kyoto",
  "home_currency": "USD", "trip_currency": "JPY", "fx": 6.7, "fx_per": 1000,
  "itinerary": [
    { "day": 1, "date": "2027-04-06", "time": "16:30", "place": "Kyoto Tower",
      "todo": "Observation deck at sunset", "kind": "sightseeing", "cost": 900,
      "lat": 34.9875, "lng": 135.7592 } ] }
```

`fx` is the home currency per `fx_per` units of the trip currency (here 1,000 JPY = 6.70 USD). `kind` is one of `food`, `transport`, `sightseeing`, `stay`, `shopping`.

## 🛠️ Customize

- **Language:** `--lang en|ko|ja`, or `"lang"` in the JSON. All labels, sheet names, status words and number formats come from [`src/tripxl/labels.py`](src/tripxl/labels.py). Add a language by adding one dictionary.
- **Font:** `--font "Arial"` or `"font"` in the JSON. Default is Calibri (en), Malgun Gothic (ko), Yu Gothic (ja).
- **Colors and banner:** `"accent": "#1F5C8B"` re-colors every sheet. `"pixel_art"` takes a 48x14 image for the home banner; without it a small skyline is drawn from cell colors. `"map_image"` replaces the pin sketch with your own picture.
- **Tests:** `pip install -e ".[test]" && pytest`. 26 tests build the example in every language, reopen it with openpyxl and check sheets, formulas, validations, conditional formats, the chart, and the validation messages.

## 🤖 Claude Code skill

[`skills/trip-planner/SKILL.md`](skills/trip-planner/SKILL.md) lets Claude do the writing: say "plan my trip into a spreadsheet", Claude researches, writes the JSON from `tripxl schema`, runs `tripxl build`, fixes any validation error and hands you the .xlsx. Copy the folder to `~/.claude/skills/trip-planner/` to use it.

## ⚠️ Limits

- **Verified in Excel 16.0 on Windows only.** The file uses features from Excel 2010 and later (sparklines, data bars, icon sets). Google Sheets, LibreOffice, Numbers and Excel for the web were not tested.
- **The map is a sketch.** The pin map shows relative positions only. Real directions come from the Google Maps buttons, which Google limits to 9 waypoints per link (tripxl splits routes per day).
- **One exchange rate.** The whole workbook uses a single fixed rate that you type in. It does not fetch live rates.
- **Sample data is fictional.** The Kyoto example uses real landmarks but made-up shops, hotels, prices and passes. Check real prices and hours on official sites.
- **Benchmark scope.** One machine, one example trip, 20 runs. Build time grows with rows; I did not measure large trips.
- **Weekday names follow your Excel language**, because dates use a native Excel date format.
- `src/tripxl/xl.py` (openpyxl styling helpers) is optional and not used by the builder, except `gsearch`.

## 📖 Words used here

- **JSON.** A plain text way of writing structured information, such as a trip's dates and places. It is the input here.
- **.xlsx / workbook / sheet.** An Excel file, the whole file, and one tab inside it.
- **Itinerary.** The day-by-day plan of where you go and what you do.
- **Macro / VBA.** A small program hidden inside an Excel file. `vbaProject` is the part of the file that holds it; this tool never makes one.
- **Native feature.** Something Excel itself provides (table, dropdown, chart), as opposed to an image or add-in.
- **Table.** An Excel table: a block of cells that you can sort and filter.
- **Data validation / dropdown.** A cell that only lets you pick from a list.
- **Conditional formatting / chips / data bars.** Cell colours or bars that change automatically with the value, such as a coloured label for "booked".
- **Sparkline.** A tiny chart that fits inside one cell.
- **Doughnut (donut) chart.** A ring-shaped chart showing shares of a total, used for the budget.
- **Formula / recalculate.** A cell that calculates from other cells; recalculating makes Excel refresh all of them.
- **Defined name (`FX`, `PEOPLE`).** A nickname for a cell, so formulas can say `FX` instead of a cell address.
- **Hyperlink / `HYPERLINK()`.** A clickable link; here mostly to maps.
- **Exchange rate (`fx`).** How much of your home money equals a set amount of the trip's money.
- **D-day.** The number of days left until the trip starts.
- **Schema / validation.** The list of allowed fields in the JSON, and the check that your file follows it. Mistakes are reported with their exact location.
- **Median / warm-up.** The middle result of many runs, after one practice run to avoid start-up slowness.
- **CLI.** A program you run by typing a command in a terminal.
- **`pip install`.** The standard way to download and set up a Python package.
- **xlsxwriter / openpyxl / Pillow / jsonschema.** Free Python tools for writing Excel files, reading them back, handling pictures and checking JSON.
- **Claude Code skill.** A folder of instructions that teaches the Claude Code assistant how to use this tool.
- **MIT license.** You may use and change the code for free.
- **Tests (pytest).** Small programs that check the code still works.

## ⭐ If this helped

Star the repo so others find it, and open an issue with a trip JSON that broke the builder.

## 📄 License

MIT, see [LICENSE](LICENSE).
