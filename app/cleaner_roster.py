"""
Cleaner roster: who's in the WhatsApp coordination chain, which property
they cover, which weekdays they're available, their pay rate, contract
expiry, and their tier in the priority chain (سند-معماری, "الگوریتم
نهایی", بخش ۴: tier 1 = two main cleaners, 2 = Karlstraße backup, 3/4 = weekend backups).

Stored in data/cleaners.json (gitignored — real names/rates), so it can be
edited by hand without a code change. This is the phase-3 stage-0 MVP
(2026-09-30) of the architecture doc's "روستر قابل‌تنظیم، نه هاردکد"
principle — a real settings-dashboard page is future work (phase 1
frontend hasn't been built yet), a hand-editable JSON file is the
starting point.

available_days uses Python's date.weekday() convention (0=Montag,
6=Sonntag) — same as the rest of this app (see xlsx_writer.WEEKDAYS_DE).

DEFAULT_ROSTER only seeds the file the first time it's read and holds made-up
SAMPLE people and rates — the real roster (names, rates, numbers, contract
dates) lives in data/cleaners.json and is never committed.
"""
import json
import os

from .config import DATA_DIR

_PATH = os.path.join(DATA_DIR, "data", "cleaners.json")

ALL_DAYS = [0, 1, 2, 3, 4, 5, 6]
WEEKEND = [5, 6]  # Samstag, Sonntag
NOT_SUNDAY = [0, 1, 2, 3, 4, 5]

# SAMPLE data only (made-up people and rates) — the real roster is edited in
# data/cleaners.json. Per person: fixed pay per property (rate_*), optional
# hours_<property>, "hourly": True for someone paid per hour (then rate_* is
# €/hour and the hours are a default that gets corrected by hand).
DEFAULT_ROSTER = {
    "person_a": {"name": "Person A", "code": "A-Ü", "sheet_name": "Person A", "whatsapp_number": None,
                 "properties": ["karlstrasse", "eisenach"], "available_days": ALL_DAYS, "tier": 1,
                 "rate_karlstrasse": 50.0, "rate_eisenach": 60.0,
                 "hours_karlstrasse": 3.0, "hours_eisenach": 4.0, "contract_until": None},
    "person_b": {"name": "Person B", "code": "B-Ü", "sheet_name": "Person B", "whatsapp_number": None,
                 "properties": ["karlstrasse", "eisenach"], "available_days": ALL_DAYS, "tier": 1,
                 "rate_karlstrasse": 50.0, "rate_eisenach": 60.0,
                 "hours_karlstrasse": 3.0, "hours_eisenach": 4.0, "contract_until": None},
    "person_c": {"name": "Person C", "code": "C-Ü", "sheet_name": "Person C", "whatsapp_number": None,
                 "properties": ["karlstrasse"], "available_days": NOT_SUNDAY, "tier": 2,
                 "rate_karlstrasse": 12.0, "rate_eisenach": None, "hourly": True,
                 "hours_karlstrasse": 3.5, "hours_eisenach": None, "contract_until": None},
    "person_d": {"name": "Person D", "code": "D-Ü", "sheet_name": "Person D", "whatsapp_number": None,
                 "properties": ["karlstrasse", "eisenach"], "available_days": WEEKEND, "tier": 3,
                 "rate_karlstrasse": 40.0, "rate_eisenach": 50.0,
                 "hours_karlstrasse": 3.0, "hours_eisenach": 4.0, "contract_until": None},
}


def load_roster() -> dict:
    """{cleaner_id: {...}}. Creates data/cleaners.json with DEFAULT_ROSTER
    the first time this is called, so there's always a real file to edit."""
    if not os.path.exists(_PATH):
        save_roster(DEFAULT_ROSTER)
    with open(_PATH, "r", encoding="utf-8") as f:
        roster = json.load(f)
    only = os.environ.get("SCHEDULER_ONLY_CLEANERS", "").strip()
    if only:  # TEST MODE (see cleaner_coordination.test_mode): hide everybody else
        allowed = {c.strip() for c in only.split(",") if c.strip()}
        roster = {cid: c for cid, c in roster.items() if cid in allowed}
    return roster


# Fallback cleaning hours (karlstrasse, eisenach) for a roster entry without
# hours_<property> fields.
DEFAULT_HOURS = (3.0, 4.0)


def cleaning_pay(cleaner_id: str, cleaner: dict, property_key: str):
    """(hours, amount, hourly_rate) for GästeListe columns T/U. Fixed-pay
    cleaners: amount = their rate for the property, hourly_rate None. Hourly
    ("hourly": True in the roster): amount None (U stays the formula
    =T*rate), hourly_rate = rate. Returns None if the roster has no rate/hours
    for this cleaner+property."""
    index = 0 if property_key == "karlstrasse" else 1
    rate = cleaner.get(f"rate_{property_key}")
    hours = cleaner.get(f"hours_{property_key}") or DEFAULT_HOURS[index]
    if rate is None or hours is None:
        return None
    if cleaner.get("hourly"):
        return hours, None, rate
    return hours, round(float(rate), 2), None


def sheet_label(cleaner: dict) -> str:
    """What goes into Putzplan column A for this cleaner. The real sheet uses
    first names (whatever spelling the sheet uses, see "sheet_name"), not the
    GästeListe codes (X-Ü)."""
    return cleaner.get("sheet_name") or cleaner["name"]


def match_cleaner(roster: dict, text):
    """cleaner_id for a Putzplan column-A value (or None): case-insensitive,
    matched against id, name, sheet_name, code and optional "aliases". Free
    text that is no single name ("ich", "Anna-Berta", notes) -> None."""
    wanted = str(text or "").strip().lower()
    if not wanted:
        return None
    for cid, c in roster.items():
        names = {cid, c.get("name"), c.get("sheet_name"), c.get("code"), *c.get("aliases", [])}
        if wanted in {str(n).strip().lower() for n in names if n}:
            return cid
    return None


def save_roster(roster: dict) -> None:
    os.makedirs(os.path.dirname(_PATH), exist_ok=True)
    with open(_PATH, "w", encoding="utf-8") as f:
        json.dump(roster, f, ensure_ascii=False, indent=2, sort_keys=True)
