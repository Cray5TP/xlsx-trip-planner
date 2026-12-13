---
name: trip-planner
description: Turn a trip plan into a polished Excel planner. Use when the user says "plan my trip into a spreadsheet", "make a travel itinerary in Excel", "trip budget sheet", or asks for an .xlsx travel plan. Claude writes a trip JSON file, the tripxl tool builds the .xlsx (no macros).
---

# Trip planner (tripxl)

You write the data. The tool builds the workbook. Never hand-write xlsx code.

## Steps

1. **Install once** if `tripxl` is missing: `pip install tripxl` (or `pip install -e .` inside the repo).
2. **Ask only what you need**: city, start and end date, people, home currency, trip currency, rough budget, interests, label language (`en`, `ko` or `ja`). Pick sensible defaults for the rest and say what you assumed.
3. **Get the format right**: run `tripxl example` (a full 4-day sample) and `tripxl schema` (every field, enum and type). Copy the sample's shape.
4. **Write `trip.json`.** Rules that matter:
   - `kind` is one of `food`, `transport`, `sightseeing`, `stay`, `shopping`. `reserve` is `required`, `recommended`, `not_needed`, `walk_in` or `queue`.
   - Dates are `YYYY-MM-DD`, times `HH:MM`, one itinerary row per stop, `day` starts at 1.
   - Give `lat` and `lng` together for stops that should appear on the map sheet.
   - `cost` and `fare` are in the trip currency, per person. Stay `price` is per night in the home currency. `budget` rows are `[item, amount per person, currency code]` and the code must be the home or trip currency.
   - `fx` is home currency per `fx_per` units of trip currency (default 1000). Look the rate up; do not guess it.
   - Prices, hours and passes must come from a source the user can open. Put the link in `url` or `sources` with the date you checked (`checked`, `level`: `official` or `cross`). If you cannot verify a value, say so in `note` or leave the field out. Do not invent restaurants or prices for a real trip.
5. **Build**: `tripxl build trip.json -o trip.xlsx --lang en`. Add `--font "Arial"` to change the font. Validation errors name the field (`itinerary[2].kind: 'museum' is not one of ...`): fix the JSON and rerun.
6. **Check**: confirm the file opens and the numbers add up (the Budget sheet total, the pass check on Transport). If Excel or LibreOffice is installed, `python -m tripxl.preview trip.xlsx previews/` renders each sheet to PNG. Look at them before you hand over the file.
7. **Hand over** the `.xlsx` path, the assumptions you made, and anything unverified. Tell the user the yellow cells (exchange rate, people, amounts, In pass, checklist boxes) are the ones to edit.

## What the workbook contains

Home (D-day, rate and people inputs, budget cards, today's plan, shortcuts), Itinerary (day summary plus a filterable table), Map (route buttons and a pin sketch), Food, Stay, Transport (pass profit check), Budget (doughnut chart), Packing, Deals, Sources. Everything is plain Excel: tables, dropdowns, conditional formatting, formulas. No macros.

## Do not

- Do not edit the generated `.xlsx` by hand-written XML. Change the JSON and rebuild.
- Do not send the user's private details (full names, booking numbers, passport data) into the JSON. The file is meant to be shared.
