"""SCI brand settings and shared data loaders for the monitor reports."""
import datetime as dt
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parent
REPORTS = ROOT / "reports"
LOGO = ROOT / "assets" / "sci_logo_light.png"

FONT = "Inter"
SLATE = "111827"
YELLOW = "FBB034"
ORANGE = "F58220"
WHITE = "FFFFFF"
OFFWHITE = "F9FAFB"
RULE = "E5E7EB"

XLSX_NAME = "SCI Competitor Watch.xlsx"


def load():
    watch = json.loads((ROOT / "watchlist.json").read_text())
    seen = json.loads((ROOT / "seen.json").read_text())
    return watch, seen


def parse_date(s):
    return dt.date.fromisoformat(s[:10])


def clean_url(u):
    return u.split("#")[0]


def comparison_rows(watch, names=None):
    ref = watch["sci_reference"]
    rows = [dict(name=ref["name"], sci=True, **{k: ref[k] for k in
             ("program", "duration", "coaching", "credential", "delivery", "locations", "price")})]
    for c in watch["competitors"]:
        if names and c["name"] not in names:
            continue
        rows.append(dict(name=c["name"], sci=False, **c["offer"]))
    return rows


BANNED = ["delve", "realm", "harness", "unlock", "tapestry", "paradigm shift", "cutting-edge",
          "crucial", "pivotal", "leverage", "synergy", "innovative", "game-changer", "showcase",
          "enhance", "holistic", "foster", "align", "seamless", "optimise", "robust",
          "empower", "streamline", "elevate", "transformative", "unprecedented", "—",
          "furthermore", "moreover", "additionally", "in order to", "moving forward"]


def style_check(text):
    """Return banned words/characters found in text written for Tony."""
    low = text.lower()
    return [b for b in BANNED if b in low]
