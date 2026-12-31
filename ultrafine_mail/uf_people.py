"""PM, BM and ATM per plant, only from the RDC HR master (Zing HR), or its last saved copy if it is down.

The mapping file says which HR person covers a plant; a name that is not in HR is ignored, unless it is
in cfg.NOT_IN_HR_BUT_SHOWN. For a PM it is used only while HR lists nobody at that plant code
(a PM in cfg.HR_PM_REPLACED does not count).

Only name, role, plant code and city are kept from Zing HR. The key is never printed or saved.
Nothing is guessed: no match, or several people for one plant, gives "Not assigned" and is listed.
"""
import csv
import json
import os
import shutil
import subprocess
import urllib.parse
import urllib.request
from datetime import date

import uf_settings as cfg

ROLES = ("PM", "BM", "ATM")
LIVE = "RDC HR master"


def _s(v):
    return " ".join(str(v or "").split())


def location_area(location):
    """Area for an HR location such as "MUM-Uran", or "" if it is not covered in uf_settings."""
    code, _, place = _s(location).partition("-")
    code, place = code.strip().upper(), place.strip().lower()
    for (c, start), area in cfg.LOCATION_PLACES.items():
        if c == code and place.startswith(start.lower()):
            return area
    return cfg.LOCATION_AREAS.get(code, "")


def clean(employees):
    """Keeps only name, role, plant code and city (the area, from the HR location), and only PM, BM and ATM."""
    employees = list(employees)
    for e in employees:
        if _s(e.get("role")).upper() in ROLES and not _s(e.get("city")) and not location_area(e.get("location")):
            print(f"HR LOCATION NOT KNOWN: {_s(e.get('role'))} {_s(e.get('employee_name'))}: '{_s(e.get('location'))}'")
    people = [{"name": _s(e.get("employee_name")), "role": _s(e.get("role")).upper(),
               "plant_code": _s(e.get("plant_code")).upper(), "city": _s(e.get("city")) or location_area(e.get("location"))} for e in employees]
    return [p for p in people if p["name"] and p["role"] in ROLES]


def save(people, as_of, cache):
    cache.write_text(json.dumps({"as_of": as_of.isoformat(), "people": people}, indent=1), encoding="utf-8")


# Runs inside the container. Prints the reply, or only the type of error.
_IN_CONTAINER = """
import os, sys, urllib.error, urllib.request
req = urllib.request.Request(os.environ["ZING_CALL"], headers={"X-Api-Key": os.environ["ZING_API_KEY"]})
try:
    with urllib.request.urlopen(req, timeout=60) as r:
        sys.stdout.buffer.write(r.read())
except urllib.error.HTTPError as e:
    sys.exit(f"HTTP {e.code}")
except Exception as e:
    sys.exit(type(e).__name__)
"""


def call_api(url, key):
    """The reply as text. Uses a container on the HR network where Docker is available, else a direct call."""
    if not shutil.which("docker"):
        with urllib.request.urlopen(urllib.request.Request(url, headers={"X-Api-Key": key}), timeout=60) as r:
            return r.read()
    # -e NAME without a value passes it from the environment, so the key is not in the command line.
    done = subprocess.run(
        ["docker", "run", "--rm", "--network", cfg.HR_DOCKER_NETWORK, "-e", "ZING_CALL", "-e", "ZING_API_KEY",
         cfg.HR_DOCKER_IMAGE, "python", "-c", _IN_CONTAINER],
        env={**os.environ, "ZING_CALL": url, "ZING_API_KEY": key},
        stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=180)
    if done.returncode:
        lines = done.stderr.decode(errors="replace").strip().splitlines()
        raise RuntimeError(f"in Docker: {lines[-1][:120] if lines else 'no message'}")
    return done.stdout


def fetch_zing():
    url, key = os.getenv("ZING_API_URL", ""), os.getenv("ZING_API_KEY", "")
    if not url or not key:
        raise RuntimeError("ZING_API_URL or ZING_API_KEY is not set")
    # The role filter is case-sensitive: "pm" returns nobody, "PM" works.
    query = urllib.parse.urlencode([("role", r) for r in ROLES])
    try:
        employees = json.loads(call_api(f"{url}?{query}", key))["employees"]
    except RuntimeError as exc:   # from Docker: holds no key or request details
        raise RuntimeError(f"Zing HR call failed ({exc})") from None
    except Exception as exc:   # the message may hold request details, so only its type is reported
        raise RuntimeError(f"Zing HR call failed ({type(exc).__name__})") from None
    people = clean(e for e in employees if _s(e.get("is_active")).lower() in ("1", "true", "yes", "y", "active"))
    if not people:
        raise RuntimeError("Zing HR returned no active PM, BM or ATM")
    return people


def get_people(cache, fetch=fetch_zing):
    """Returns (people, where they came from, their date)."""
    try:
        people = fetch()
    except Exception as exc:
        if cache.is_file():
            saved = json.loads(cache.read_text(encoding="utf-8"))
            return saved["people"], f"last saved names ({exc})", date.fromisoformat(saved["as_of"])
        return [], f"no names available ({exc})", None
    save(people, date.today(), cache)
    return people, LIVE, date.today()


def load_mapping():
    if not cfg.PEOPLE_FILE.is_file():
        return {}
    with open(cfg.PEOPLE_FILE, encoding="utf-8-sig", newline="") as f:
        return {(_s(r["plant_code"]).upper(), _s(r["role"]).upper()): _s(r["name"])
                for r in csv.DictReader(f) if _s(r["name"])}


def assign(plants, people, mapping):
    """Fills PM, BM, ATM on every plant and returns the open points [(code, plant, area, role, name, why)].

    PM: whoever HR lists as PM at that plant code (all of them, if several).
    Areas in cfg.NO_BM_AREAS have no BM; it stays blank there.
    BM and ATM: the only one in the plant's area (area of their own plant code, else their city).
    p["area_atms"] holds every ATM of the area, for the area heading.
    """
    area_of = {p["code"]: p["area"] for p in plants}

    def city_area(person):
        city = person.get("city", "")
        return cfg.AREA_NAMES.get(city, city)

    def area(person):
        return cfg.PERSON_AREA.get(person["name"]) or area_of.get(person["plant_code"]) or city_area(person)

    def plant_code(person):
        return cfg.PERSON_PLANT.get(person["name"], person["plant_code"])

    unmatched = []
    for p in plants:
        for role in ROLES:
            if role == "BM" and p["area"] in cfg.NO_BM_AREAS:
                p[role] = ""
                continue
            pool = [x for x in people if x["role"] == role
                    and not (role == "PM" and (p["code"], x["name"]) in cfg.HR_PM_REPLACED)]
            in_area = {x["name"] for x in pool if area(x).lower() == p["area"].lower()}
            chosen = cfg.AREA_PEOPLE.get((p["area"], role))
            if chosen in cfg.NOT_IN_HR_BUT_SHOWN or chosen in {x["name"] for x in pool}:
                in_area = {chosen}
            if role == "ATM":
                p["area_atms"] = sorted(in_area)
            by_hand = mapping.get((p["code"], role), "")
            in_hr = [x["name"] for x in people if x["name"].lower() == by_hand.lower()]
            hr_has_pm = role == "PM" and any(plant_code(x) == p["code"] and city_area(x).lower() in ("", p["area"].lower()) for x in pool)
            if (in_hr or by_hand in cfg.NOT_IN_HR_BUT_SHOWN) and not hr_has_pm:
                p[role] = in_hr[0] if in_hr else by_hand
                if not in_hr:
                    unmatched.append((p["code"], p["name"], p["area"], role, by_hand, "shown, but not in the HR master"))
                continue
            if hr_has_pm:
                by_hand = ""
            why = f"mapping file name '{by_hand}' is not in the HR master; " if by_hand else ""
            if role == "PM":
                here = [x for x in pool if plant_code(x) == p["code"]]
                # Plant code and city disagree in HR: one of them is wrong, so the person is not used.
                clash = {x["name"] for x in here if city_area(x) and city_area(x).lower() != p["area"].lower()}
                found = {x["name"] for x in here} - clash
                why += "".join(f"{n} has this plant code in HR but another city; " for n in sorted(clash))
                p[role] = " / ".join(sorted(found)) or cfg.NOT_ASSIGNED
                if len(found) > 1:
                    why += "HR lists several, all shown"
                elif not found:
                    why += "nobody found"
            else:
                # In an area with several, sitting at a plant does not prove who covers it.
                p[role] = next(iter(in_area)) if len(in_area) == 1 else cfg.NOT_ASSIGNED
                if len(in_area) > 1:
                    why += "several in the area: " + ", ".join(sorted(in_area))
                elif not in_area:
                    why += "nobody found"
            if why:
                unmatched.append((p["code"], p["name"], p["area"], role, "", why.strip("; ")))
    return unmatched
