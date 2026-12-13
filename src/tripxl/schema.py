"""JSON schema of a trip file and a validator with readable error messages."""
import datetime as dt

from jsonschema import Draft202012Validator

from .kit import KIND, RESERVE

DATE = {"type": "string", "pattern": r"^\d{4}-\d{2}-\d{2}$", "description": "ISO date, YYYY-MM-DD"}
URL = {"type": ["string", "null"], "description": "Link shown as a button; null shows a dash"}
RES = list(RESERVE)
LAT = {"type": "number", "minimum": -90, "maximum": 90}
LNG = {"type": "number", "minimum": -180, "maximum": 180}
CODE = {"type": "string", "pattern": "^[A-Z]{3}$", "description": "ISO 4217 currency code, e.g. USD"}


def obj(required, props):
    return {"type": "object", "required": required, "properties": props}


SCHEMA = {
    "$schema": "https://json-schema.org/draft/2020-12/schema",
    "title": "tripxl trip file",
    "type": "object",
    "required": ["title", "start", "end", "city", "itinerary"],
    "properties": {
        "title": {"type": "string", "minLength": 1},
        "subtitle": {"type": "string"},
        "note": {"type": "string", "description": "Orange line at the bottom of the Home sheet"},
        "city": {"type": "string", "minLength": 1},
        "start": DATE, "end": DATE,
        "lang": {"enum": ["en", "ko", "ja"], "description": "Label language; --lang on the command line wins"},
        "font": {"type": "string", "description": "Workbook font; default depends on lang"},
        "accent": {"type": "string", "pattern": "^#[0-9A-Fa-f]{6}$"},
        "home_currency": CODE, "trip_currency": CODE,
        "fx": {"type": "number", "exclusiveMinimum": 0, "description": "Home currency per `fx_per` units of trip currency"},
        "fx_per": {"type": "integer", "minimum": 1, "description": "Rate base, default 1000"},
        "people": {"type": "integer", "minimum": 1},
        "pixel_art": {"type": ["string", "null"], "description": "Optional 48x14 banner image path"},
        "map_image": {"type": ["string", "null"], "description": "Optional route image path (replaces the pin sketch)"},
        "itinerary": {"type": "array", "minItems": 1, "items": obj(
            ["day", "date", "time", "place", "todo", "kind"],
            {"day": {"type": "integer", "minimum": 1}, "date": DATE, "time": {"type": "string", "pattern": r"^\d{1,2}:\d{2}$"},
             "place": {"type": "string"}, "todo": {"type": "string"}, "kind": {"enum": list(KIND)},
             "move": {"type": "string"}, "minutes": {"type": "number", "minimum": 0}, "cost": {"type": "number", "minimum": 0},
             "reserve": {"enum": RES}, "lat": LAT, "lng": LNG, "addr": {"type": "string"}, "memo": {"type": "string"}})},
        "food": {"type": "array", "items": obj(
            ["name", "menu", "price", "reserve", "best_time", "hours"],
            {"name": {"type": "string"}, "menu": {"type": "string"}, "price": {"type": "string"}, "reserve": {"enum": RES},
             "best_time": {"type": "string"}, "hours": {"type": "string"}, "lat": LAT, "lng": LNG, "url": URL, "source": {"type": "string"}})},
        "stay": {"type": "array", "items": obj(
            ["name", "area", "why", "price", "walk_min", "check"],
            {"name": {"type": "string"}, "area": {"type": "string"}, "why": {"type": "string"}, "price": {"type": "number", "minimum": 0},
             "walk_min": {"type": "number", "minimum": 0}, "check": {"type": "string"}, "url": URL, "asof": {"type": "string"}})},
        "transport": {"type": "array", "items": obj(
            ["leg", "mode", "minutes", "fare"],
            {"leg": {"type": "string"}, "mode": {"type": "string"}, "minutes": {"type": "number", "minimum": 0},
             "fare": {"type": "number", "minimum": 0, "description": "Trip currency"}, "reserve": {"enum": RES[:3]}, "url": URL})},
        "pass": obj(["name", "price", "legs"], {"name": {"type": "string"}, "price": {"type": "number", "minimum": 0},
                                                "legs": {"type": "array", "items": {"type": "string"}, "description": "`leg` names the pass covers"}}),
        "budget": {"type": "array", "items": {"type": "array", "minItems": 3, "maxItems": 3,
                   "prefixItems": [{"type": "string"}, {"type": "number", "minimum": 0}, CODE],
                   "description": "[item, amount per person, currency code (home or trip currency)]"}},
        "checklist": {"type": "array", "items": {"oneOf": [{"type": "string"}, {"type": "array", "minItems": 2, "maxItems": 2, "items": {"type": "string"}}]}},
        "checklist_done": {"type": "array", "items": {"type": "string"}},
        "discounts": {"type": "array", "items": obj(
            ["name", "target", "benefit", "how", "start", "end"],
            {"name": {"type": "string"}, "target": {"type": "string"}, "benefit": {"type": "string"}, "how": {"type": "string"},
             "start": DATE, "end": DATE, "url": URL, "source": {"type": "string"}})},
        "sources": {"type": "array", "items": obj(
            ["fact", "url", "checked", "level"],
            {"fact": {"type": "string"}, "url": {"type": "string", "pattern": "^https?://"}, "checked": DATE, "level": {"enum": ["official", "cross"]}})},
    },
}


class TripError(ValueError):
    """The trip file is invalid; the message lists every problem on its own line."""


def _path(parts):
    out = ""
    for p in parts:
        out += "[%d]" % p if isinstance(p, int) else (("." if out else "") + p)
    return out or "(top level)"


def problems(data):
    """All problems as 'path: message' strings (empty list = valid)."""
    out = []
    if not isinstance(data, dict):
        return ["(top level): a trip file must be a JSON object"]
    for e in sorted(Draft202012Validator(SCHEMA).iter_errors(data), key=lambda e: list(map(str, e.absolute_path))):
        msg = e.message if e.validator != "enum" else "%r is not one of %s" % (e.instance, ", ".join(map(str, e.validator_value)))
        out.append("%s: %s" % (_path(e.absolute_path), msg))
    if out:
        return out
    try:
        s, e = dt.date.fromisoformat(data["start"]), dt.date.fromisoformat(data["end"])
        if e < s:
            out.append("end: %s is before start %s" % (data["end"], data["start"]))
    except ValueError as ex:
        out.append("start/end: %s" % ex)
    for i, x in enumerate(data["itinerary"]):
        try:
            dt.date.fromisoformat(x["date"])
        except ValueError as ex:
            out.append("itinerary[%d].date: %s" % (i, ex))
        if (x.get("lat") is None) != (x.get("lng") is None):
            out.append("itinerary[%d]: lat and lng must be given together" % i)
    codes = {data.get("home_currency", "USD"), data.get("trip_currency", "JPY")}
    for i, (_, _, cur) in enumerate(data.get("budget", [])):
        if cur not in codes:
            out.append("budget[%d][2]: %r must be the home or trip currency (%s)" % (i, cur, " or ".join(sorted(codes))))
    legs = {x["leg"] for x in data.get("transport", [])}
    for leg in data.get("pass", {}).get("legs", []):
        if leg not in legs:
            out.append("pass.legs: %r does not match any transport[].leg" % leg)
    return out


def validate(data):
    errs = problems(data)
    if errs:
        raise TripError("invalid trip file, %d problem%s:\n  %s" % (len(errs), "" if len(errs) == 1 else "s", "\n  ".join(errs)))
    return data
