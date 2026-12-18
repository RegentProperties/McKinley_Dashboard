"""
Build site/data.js for the asset management dashboard from the property's
OneDrive data-warehouse folder.

Folder layout expected under config.json -> dataFolder (full list, cadence and gaps:
Portfolio_Dashboard/DATA_SOURCES.md):
  01 - Leasing/01 - ILS Subscription Costs/           Entrata GL Details, internet advertising
  01 - Leasing/02 - Leasing Funnel Activity Log/      Entrata "Lead Source Attribution"
  01 - Leasing/03 - Availability/                     Entrata "Availability"
  02 - Property Financials/01 - Seller Financials/    *Historical_Financials*.xlsx (Summary sheet template)
  02 - Property Financials/02 - Regent Financials/
       Operating Statement/   Entrata Income Statement T12 with a Tags column
       Rent Roll/             Entrata "Rent Roll (Charge Code)" (every snapshot is used for trends)
       Aged Receivables/      Entrata "Resident Aged Receivables"
       Trade-Outs/            Entrata "Lease Trade-out"
       Retention/             Entrata "Resident Retention"
       ACQ Rents/             acquisition rents by floor plan
  02 - Property Financials/03 - Competitor Financials/  competitor T12s / *_Historical_Financials.xlsx
  02 - Property Financials/04 - Budget/                read through Portfolio_Dashboard/scripts/budget.py
  03 - Market Data/01 - Lease Comps/Hellodata/        HelloData unit-details .csv

Every folder may hold many dated files; the newest by the date in the file name wins
(rent rolls, funnel and GL files: every file is used).

Run:  python scripts/build_data.py            (writes site/data.js)
"""
import datetime as dt
import json
import re
import statistics
import sys
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl
import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))  # refresh runs python -I, which skips the script dir
import mapping_files  # noqa: E402
# GL Master Map (Phase 2, 1.1): every GL's category comes from the portfolio's reviewed map, so Yardi and Entrata
# properties share one Regent standard Pro Forma; the T12 Tags column only
# cover GLs the map doesn't hold yet (and the excluded ones).
sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "Portfolio_Dashboard" / "shared" / "am_core"))
import gl_map  # noqa: E402
import metrics  # noqa: E402  (CALCULATIONS.md: the only implementation of each metric)
import concessions  # noqa: E402  (Entrata Concessions report: the concession burn-off when it is there)
import basis  # noqa: E402  (CALCULATIONS.md "Basis labels")
import freshness  # noqa: E402  (stale-input check: inputs older than their cadence)
import headline  # noqa: E402  (the portfolio page's four headline figures, for the Overview)
sys.path.append(str(Path(__file__).resolve().parents[2] / "Portfolio_Dashboard" / "scripts"))
import budget  # noqa: E402  (Portfolio_Dashboard/scripts/budget.py: budgets read as the portfolio reads them)
import debt  # noqa: E402  (Portfolio_Dashboard/scripts/debt.py: the Debt tab; None without config "debt")
from missing import is_missing, value as mval  # noqa: E402
from periods import annualized  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
CONFIG = json.loads((ROOT / "config.json").read_text(encoding="utf-8"))
DATA_DIR = Path(CONFIG["dataFolder"]).expanduser()  # "~" = the signed-in user's home: same config on every machine
OUT = ROOT / "site" / "data.js"

WARNINGS = []


def warn(msg):
    WARNINGS.append(msg)
    print("  ! " + msg)


# ----------------------------------------------------------------------------- helpers
DATE_PATTERNS = [
    (re.compile(r"(20\d\d)[.\-_](\d\d)[.\-_](\d\d)"), lambda m: dt.date(int(m[1]), int(m[2]), int(m[3]))),
    (re.compile(r"(20\d\d)[.\-_](\d\d)(?!\d)"), lambda m: dt.date(int(m[1]), int(m[2]), 1)),
]


def date_from_name(p: Path):
    for rx, fn in DATE_PATTERNS:
        m = rx.search(p.name)
        if m:
            try:
                return fn(m)
            except ValueError:
                pass
    return dt.date.fromtimestamp(p.stat().st_mtime)


def _bare(name):
    # spaces ignored too, so 'Hello Data' finds 'Hellodata'
    return re.sub(r"\s+", "", re.sub(r"^\d+\s*-\s*", "", name)).lower()


def resolve_folder(rel):
    """DATA_DIR / rel, matching each folder by name with or without its number prefix
    ('01 - ILS Subscription Costs' finds '02 - ILS Subscription Costs' too), so renumbering doesn't break the build."""
    folder = DATA_DIR
    for part in Path(rel).parts:
        if (folder / part).exists():
            folder = folder / part
            continue
        hit = [p for p in folder.iterdir() if p.is_dir() and _bare(p.name) == _bare(part)] if folder.exists() else []
        if len(hit) != 1:
            return DATA_DIR / rel
        folder = hit[0]
    return folder


def files_in(rel, exts, recursive=False):
    folder = resolve_folder(rel)
    if not folder.exists():
        return []
    found = folder.rglob("*") if recursive else folder.iterdir()
    out = [p for p in found if p.is_file() and p.suffix.lower() in exts and not p.name.startswith("~$")]
    return sorted(out, key=date_from_name)


def property_names():
    p = CONFIG["property"]
    return [n.lower() for n in [p["name"], p.get("shortName", "")] + p.get("aliases", []) if n]


def is_this_property(title):
    """A report's title line names a property; False when it names a different one (a misfiled export)."""
    t = str(title or "").strip().lower()
    return not t or any(n in t for n in property_names())


def latest(rel, exts):
    fs = files_in(rel, exts)
    return fs[-1] if fs else None


def num(v):
    if v is None or v == "" or v == "-":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").replace("$", ""))
    except ValueError:
        return 0.0


def to_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, str):
        for fmt in ("%m/%d/%Y", "%Y-%m-%d", "%m/%d/%y"):
            try:
                return dt.datetime.strptime(v.strip(), fmt).date()
            except ValueError:
                pass
    return None


def mlabel(d):
    return d.strftime("%b") + " ’" + d.strftime("%y")


def fmt_date(d):
    return f"{d.month}/{d.day}/{d.year}"


class FileLocked(SystemExit):
    pass


def locked(path):
    return FileLocked(f"\nCan't read '{path.name}' - it is open in Excel or OneDrive is still syncing it.\n"
                      f"Close it (or wait for OneDrive) and run refresh again. Nothing was published.")


_SNAPSHOTS = {}


def readable(path):
    """Path to read. A file open in Excel can't be opened directly, but Windows can still copy its last saved
    version - read that copy and leave a data note rather than stopping the refresh."""
    try:
        with open(path, "rb"):
            return path
    except PermissionError:
        pass
    if path in _SNAPSHOTS:
        return _SNAPSHOTS[path]
    import os, subprocess, tempfile
    dst = Path(tempfile.gettempdir()) / f"dashboard_snapshot_{len(_SNAPSHOTS)}{path.suffix}"
    env = dict(os.environ, SNAP_SRC=str(path), SNAP_DST=str(dst))
    r = subprocess.run(["powershell", "-NoProfile", "-Command",
                        "Copy-Item -LiteralPath $env:SNAP_SRC -Destination $env:SNAP_DST -Force"], capture_output=True, env=env)
    if r.returncode != 0 or not dst.exists():
        raise locked(path)
    warn(f"{path.name} was open in Excel during the refresh - used its last saved version")
    _SNAPSHOTS[path] = dst
    return dst


def sheet_rows(path, sheet=0):
    try:
        wb = openpyxl.load_workbook(readable(path), data_only=True, read_only=True)
    except PermissionError:
        raise locked(path)
    ws = wb.worksheets[sheet] if isinstance(sheet, int) else wb[sheet]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    width = max((len(r) for r in rows), default=0)
    return [r + [None] * (width - len(r)) for r in rows]


def bed_of_floorplan(fp):
    # the floor plan name ('1x1 - ROOSEVELT'), else its Entrata unit type code from the rent roll: McKinley's plans
    # are named 'UNIT 1'...'UNIT 19' and only the unit type ('0X1.524', '2X2.1070') carries the bedroom count
    for name in (fp, FP_UNIT_TYPE.get(str(fp).strip(), "")):
        s = str(name).strip().lower()
        if s.startswith("studio") or s.startswith("0"):
            return "Studio"
        m = re.match(r"(\d)\s*b", s) or re.match(r"(\d)x", s)
        if m:
            return f"{m[1]} Bedroom"
    return "Other"


def bed_of_count(n):
    n = int(n)
    return "Studio" if n == 0 else f"{n} Bedroom"


BED_ORDER = ["Studio", "1 Bedroom", "2 Bedroom", "3 Bedroom", "4 Bedroom", "Other"]


def r1(x):
    return None if x is None else round(x, 1)


# ----------------------------------------------------------------------------- rent rolls
STATUS_KIND = {
    "occupied no notice": "occNoNotice",
    "notice unrented": "noticeUnrented",
    "notice rented": "noticeRented",
    "vacant rented ready": "vacRented",
    "vacant rented not ready": "vacRented",
    "vacant unrented ready": "vacReady",
    "vacant unrented not ready": "vacNotReady",
    "excluded model unit": "model",  # Entrata "Excluded -Model Unit": counted in units, not in service
    "excluded": "model",             # same units in the Availability report ("Excluded")
    "excluded construction unit": "outOfService",  # Linear: "Excluded -Construction Unit" (down unit, not a model)
}


def status_kind(status):
    return STATUS_KIND.get(re.sub(r"[^a-z]+", " ", str(status).lower()).strip())


UNIT_ATTRS = {}   # unit -> {fp, sqft} from the rent rolls read so far (oldest first)


def parse_rent_roll(path):
    """Entrata 'Rent Roll (Charge Code)'. Returns None (with a data note) for a file that isn't this property's
    rent roll in that format, e.g. a misfiled export."""
    rows = sheet_rows(path)
    # the property name is the line under the report title ('Rent Roll (Charge Code)')
    ti = next((i for i, r in enumerate(rows[:6]) if "rent roll" in str(r[0] or "").lower()), None)
    prop = rows[ti + 1][0] if ti is not None and ti + 1 < len(rows) else None
    if not is_this_property(prop):
        warn(f"{path.name} is a rent roll for '{str(prop).strip()}', not {CONFIG['property']['name']} - skipped")
        return None
    hdr_i = next((i for i, r in enumerate(rows) if "Unit" in r and "Unit Status" in r), None)
    if hdr_i is None:
        warn(f"{path.name} isn't a Rent Roll (Charge Code) export (no 'Unit' / 'Unit Status' columns) - skipped")
        return None
    hdr = rows[hdr_i]
    col = {}
    for i, h in enumerate(hdr):
        if h is None:
            continue
        h = str(h).strip()
        # Rent Manager repeats "Market Rent": first is the unit's posted market rent,
        # later one is a charge code some leases bill rent under.
        key = h if h not in col else h + " (charge)"
        col[key] = i
    as_of = None
    for r in rows[:hdr_i]:
        d = to_date(r[0]) if r[0] else None
        if d:
            as_of = d
    as_of = as_of or date_from_name(path)

    # an export without the unit columns (Floor Plan, SQFT) takes them from the earlier rent rolls; without Expected
    # Move-Out, notice move-out dates come from the newest availability report
    missing = [c for c in ("Floor Plan", "SQFT", "Expected Move-Out") if c not in col]
    av_out = {}
    if "Expected Move-Out" in missing:
        avf = latest("01 - Leasing/03 - Availability", {".xlsx"})
        if avf:
            av_out = {u["unit"]: u["moveOut"] for u in parse_availability(avf)["units"] if u["moveOut"]}
    attr = lambda unit, k, default: UNIT_ATTRS.get(str(unit).strip(), {}).get(k, default)
    units = []
    for r in rows[hdr_i + 1:]:
        first = str(r[0] or "").strip()
        if "Future Resident" in first or "Total" in first:
            break
        unit, status = r[col["Unit"]], r[col["Unit Status"]]
        if unit is None or status is None:
            continue
        kind = status_kind(status)
        if kind is None:
            kind = "outOfService"
            warn(f"{path.name}: unit {unit} has unrecognized status '{status}' - treated as out of service")
        # rent can be billed under 'Rent', a 'Market Rent' charge code, or 'Month-to-Month Rent' for MTM residents
        rent = num(r[col["Rent"]]) + sum(num(r[col[k]]) for k in ("Market Rent (charge)", "Month-to-Month Rent") if k in col)
        if "Unit Type" in col and r[col["Unit Type"]]:
            FP_UNIT_TYPE.setdefault(str(r[col["Floor Plan"]]).strip(), str(r[col["Unit Type"]]).strip())
        units.append({
            "unit": str(unit).strip(),
            "fp": str(r[col["Floor Plan"]]).strip() if "Floor Plan" in col else attr(unit, "fp", ""),
            "sqft": num(r[col["SQFT"]]) if "SQFT" in col else attr(unit, "sqft", 0.0),
            "kind": kind,
            "status": str(status).strip(),
            "moveIn": to_date(r[col["Move-In"]]),
            "leaseStart": to_date(r[col["Lease Start"]]),
            "leaseEnd": to_date(r[col["Lease End"]]),
            "moveOut": to_date(r[col["Expected Move-Out"]]) if "Expected Move-Out" in col else av_out.get(str(unit).strip()),
            "market": num(r[col["Market Rent"]]),
            "rent": rent,
            "balance": num(r[col["Balance"]]) if "Balance" in col else 0.0,
            # recurring concessions billed this month (Concession - New / - Renewal, Recurring Concession): negative
            "conc": sum(num(r[col[k]]) for k in col if "concession" in k.lower() and "employee" not in k.lower()),
        })

    # Future Resident Detail: signed leases not yet moved in (unit + move-in date), when the report lists them
    future = []
    fi = next((i for i, r in enumerate(rows) if "Future Resident" in str(r[0] or "")), None)
    if fi is not None:
        fh = next((i for i in range(fi + 1, min(fi + 5, len(rows))) if "Unit" in rows[i] and "Move-In" in rows[i]), None)
        if fh is not None:
            fcol = {str(h).strip(): j for j, h in enumerate(rows[fh]) if h}
            for r in rows[fh + 1:]:
                if "report filter" in str(r[0] or "").lower():
                    break
                if r[fcol["Unit"]] and to_date(r[fcol["Move-In"]]):
                    future.append({"unit": str(r[fcol["Unit"]]).strip(), "moveIn": to_date(r[fcol["Move-In"]])})
    for u in units:
        if u["fp"]:
            UNIT_ATTRS[u["unit"]] = {"fp": u["fp"], "sqft": u["sqft"]}
    if missing:
        gaps = [u["unit"] for u in units if not u["fp"]]
        warn(f"{path.name} was exported without {', '.join(missing)} - "
             + ("floor plan / square feet from the earlier rent rolls" if "Floor Plan" in missing else "")
             + ("; " if "Floor Plan" in missing and "Expected Move-Out" in missing else "")
             + ("notice move-out dates from the availability report" if "Expected Move-Out" in missing else "")
             + (f"; no earlier floor plan for {', '.join(gaps)}" if gaps else "")
             + ". Re-export with those columns to use the rent roll's own.")
    return {"asOf": as_of, "file": path.name, "units": units, "future": future}


def parse_availability_grouped(path, rows):
    """Availability exported grouped by status (12/1/2026): a heading row per status ('Notice Unrented (Available)
    (Results: 6)') instead of a Unit Status column. Its 'Move-In' is the current resident's move-in date, so only a
    Vacant Rented row's date is taken as a scheduled move-in; other signed leases' dates come from the rent roll."""
    hdr_i = next(i for i, r in enumerate(rows) if "Bldg-Unit" in r and "Move-Out" in r)
    col = {str(h).strip(): j for j, h in enumerate(rows[hdr_i]) if h}
    as_of = None
    for r in rows[:hdr_i]:
        m = re.search(r"(\d{1,2}/\d{1,2}/\d{4})", str(r[0] or ""))
        if m:
            as_of = to_date(m[1])
    units, kind = [], None
    for r in rows[hdr_i + 1:]:
        first = str(r[0] or "").strip()
        if not first:
            continue
        if not any(v not in (None, "") for v in r[1:col["Move-Out"] + 1]):     # group heading / totals line
            kind = None if "total" in first.lower() else status_kind(first.split("(")[0])
            if kind is None and "total" not in first.lower() and first.lower() not in ("non-excluded units", "excluded"):
                warn(f"{path.name}: unrecognized status group '{first}' - its units are left out of the projection")
            continue
        if kind is None:
            continue
        mi = to_date(r[col["Move-In"]]) if "Move-In" in col and kind == "vacRented" else None
        units.append({"unit": first, "kind": kind, "moveOut": to_date(r[col["Move-Out"]]), "moveIn": mi})
    return {"asOf": as_of or date_from_name(path), "file": path.name, "units": units, "hasMoveIns": False}


def parse_availability(path):
    """Entrata 'Availability' report: unit status, notice Move-Out and Scheduled Move-In dates for every unit."""
    rows = sheet_rows(path)
    # Linear's export has no Scheduled Move-In column: pre-leased units then count as leased without a move-in date
    hdr_i = next((i for i, r in enumerate(rows) if "Unit Status" in r and ("Bldg-Unit" in r or "Unit" in r)), None)
    if hdr_i is None:
        return parse_availability_grouped(path, rows)
    col = {str(h).strip(): j for j, h in enumerate(rows[hdr_i]) if h}
    unit_c = col.get("Bldg-Unit", col.get("Unit"))
    as_of = None
    for r in rows[:hdr_i]:
        m = re.search(r"(\d{1,2}/\d{1,2}/\d{4})", str(r[0] or ""))
        if m:
            as_of = to_date(m[1])
    units = []
    for r in rows[hdr_i + 1:]:
        unit, status = r[unit_c], r[col["Unit Status"]]
        if unit is None or status is None:
            continue
        kind = status_kind(str(status).split("(")[0])
        if kind is None:
            warn(f"{path.name}: unit {unit} has unrecognized status '{status}' - left out of the projection")
            continue
        units.append({"unit": str(unit).strip(), "kind": kind, "moveOut": to_date(r[col["Move-Out"]]),
                      "moveIn": to_date(r[col["Scheduled Move-In"]]) if "Scheduled Move-In" in col else None})
    return {"asOf": as_of or date_from_name(path), "file": path.name, "units": units,
            "hasMoveIns": "Scheduled Move-In" in col}


def projection_snapshot(rr_snap):
    """The unit list the 6-week projection runs on: the newest Availability report when it is at least as recent as
    the rent roll (it carries scheduled move-in dates), with lease-end dates joined from the rent roll."""
    f = latest("01 - Leasing/03 - Availability", {".xlsx"})
    if not f:
        return dict(rr_snap, source=f"rent roll {fmt_date(rr_snap['asOf'])}")
    av = parse_availability(f)
    if av["asOf"] < rr_snap["asOf"]:
        warn(f"{f.name} ({fmt_date(av['asOf'])}) is older than the latest rent roll - projection uses the rent roll")
        return dict(rr_snap, source=f"rent roll {fmt_date(rr_snap['asOf'])}")
    lease_end = {u["unit"]: u["leaseEnd"] for u in rr_snap["units"]}
    units = [dict(u, leaseEnd=lease_end.get(u["unit"])) for u in av["units"]]
    future = [{"unit": u["unit"], "moveIn": u["moveIn"]} for u in units
              if u["moveIn"] and u["kind"] in ("vacRented", "noticeRented")]
    if not av.get("hasMoveIns", True):
        # this export has no Scheduled Move-In column: signed leases' move-in dates from the rent roll
        rented = {u["unit"] for u in units if u["kind"] in ("vacRented", "noticeRented")}
        future = [x for x in rr_snap.get("future", []) if x["unit"] in rented]
        future += [{"unit": u["unit"], "moveIn": u["moveIn"]} for u in units
                   if u["moveIn"] and u["kind"] == "vacRented" and u["unit"] not in {x["unit"] for x in future}]
        missing = sorted(rented - {x["unit"] for x in future})
        warn(f"{f.name} has no Scheduled Move-In column - move-in dates from the rent roll's future residents"
             + (f"; no date for {', '.join(missing)} (counted as leased, not yet occupied)" if missing else ""))
    return {"asOf": av["asOf"], "file": av["file"], "units": units, "future": future,
            "source": f"Availability report {fmt_date(av['asOf'])}"
                      + (f" + rent roll {fmt_date(rr_snap['asOf'])} lease ends" if lease_end else "")}


def occupancy_projection(snap, model_units, weeks=6):
    """Week-by-week occupancy for the next `weeks` weeks from one unit snapshot: scheduled notice move-outs and dated
    move-ins. Pre-leased units without a move-in date count toward leased %, not occupied. Dates already past (a
    notice still in place after its move-out date, a move-in not yet recorded) fall in the first week."""
    us = [u for u in snap["units"] if u["kind"] != "outOfService"]
    in_service = len(us) - models_in(snap, model_units)
    as_of = snap["asOf"]
    soonest = as_of + dt.timedelta(days=1)
    occupied_now = [u for u in us if occupied(u)]
    notices = [dict(u, moveOut=max(u["moveOut"], soonest)) for u in us
               if u["kind"] in ("noticeUnrented", "noticeRented") and u["moveOut"]]
    overdue_out = [u["unit"] for u in us if u["kind"] in ("noticeUnrented", "noticeRented") and u["moveOut"] and u["moveOut"] <= as_of]
    future = {f["unit"]: max(f["moveIn"], soonest) for f in snap.get("future", [])}
    overdue_in = [f["unit"] for f in snap.get("future", []) if f["moveIn"] <= as_of]
    vac_rented = [u for u in us if u["kind"] == "vacRented"]
    out = []
    for k in range(weeks + 1):
        start, end = as_of + dt.timedelta(days=7 * (k - 1)), as_of + dt.timedelta(days=7 * k)
        gone = [u for u in notices if u["moveOut"] <= end]
        moved_in = [g for g, d in future.items() if d <= end]
        occ = len(occupied_now) - len(gone) + len(moved_in)
        # leased = occupied + signed leases waiting to move in. A rented notice unit only adds once the current
        # resident has left (until then it is already counted as occupied).
        moved = lambda unit: unit in future and future[unit] <= end
        tracked = {v["unit"] for v in vac_rented} | {n["unit"] for n in notices}
        pending = (sum(1 for u in vac_rented if not moved(u["unit"]))
                   + sum(1 for u in gone if u["kind"] == "noticeRented" and not moved(u["unit"]))
                   + sum(1 for g, d in future.items() if d > end and g not in tracked))
        wk = {
            "date": fmt_date(end), "label": "Now" if k == 0 else f"{end.month}/{end.day}",
            "occupied": occ, "leased": occ + pending,
            "occPct": r1(occ / in_service * 100), "leasedPct": r1((occ + pending) / in_service * 100),
            "moveOuts": [], "moveIns": [], "expiring": [],
        }
        if k:
            wk["moveOuts"] = [u["unit"] for u in notices if start < u["moveOut"] <= end]
            wk["moveIns"] = [g for g, d in future.items() if start < d <= end]
            wk["expiring"] = [u["unit"] for u in us if u["kind"] == "occNoNotice" and u["leaseEnd"] and start < u["leaseEnd"] <= end]
        out.append(wk)
    return {
        "asOf": fmt_date(as_of), "inService": in_service, "weeks": out, "source": snap.get("source", ""),
        "undatedPreleased": [u["unit"] for u in vac_rented if u["unit"] not in future],
        "futureListed": len(future), "overdueMoveOuts": overdue_out, "overdueMoveIns": overdue_in,
    }


def occupied(u):
    return u["kind"] in ("occNoNotice", "noticeUnrented", "noticeRented")


def floorplan_markets(snapshots):
    """Rent Manager only reports a unit's market rent on vacant / notice units, so the
    floor-plan market rent is the median posted market rent in the newest snapshot that has one."""
    fp_mkt = {}
    for snap in reversed(snapshots):
        vals = defaultdict(list)
        for u in snap["units"]:
            if u["market"] > 0:
                vals[u["fp"]].append(u["market"])
        for fp, v in vals.items():
            fp_mkt.setdefault(fp, statistics.median(v))
    # floor plans never posted: same-bedroom median $/sf x sqft
    latest_units = snapshots[-1]["units"]
    psf = defaultdict(list)
    for u in latest_units:
        if u["fp"] in fp_mkt and u["sqft"]:
            psf[bed_of_floorplan(u["fp"])].append(fp_mkt[u["fp"]] / u["sqft"])
    for u in latest_units:
        if u["fp"] not in fp_mkt and psf.get(bed_of_floorplan(u["fp"])):
            fp_mkt[u["fp"]] = statistics.median(psf[bed_of_floorplan(u["fp"])]) * u["sqft"]
            warn(f"Floor plan {u['fp']} has no posted market rent; estimated from same-bedroom $/sf")
    return fp_mkt


def market_of(u, fp_mkt):
    return u["market"] if u["market"] > 0 else fp_mkt.get(u["fp"], 0)


def models_in(snap, model_units):
    """Model units in a snapshot: the units the report itself flags 'Excluded' (Entrata), else config modelUnits."""
    flagged = sum(1 for u in snap["units"] if u["kind"] == "model")
    return flagged or model_units


def occupancy_block(snap, model_units):
    us = [u for u in snap["units"] if u["kind"] != "outOfService"]
    in_service = len(us) - models_in(snap, model_units)
    c = Counter(u["kind"] for u in us)
    occ = c["occNoNotice"] + c["noticeUnrented"] + c["noticeRented"]
    soon = snap["asOf"] + dt.timedelta(days=30)
    notice_30 = sum(1 for u in us if u["kind"] == "noticeUnrented" and u["moveOut"] and u["moveOut"] <= soon)
    leased = occ + c["vacRented"] - notice_30
    statuses = [
        {"label": "Occupied — No Notice", "value": c["occNoNotice"], "kind": "occ"},
        {"label": "Occupied — On Notice", "value": c["noticeUnrented"] + c["noticeRented"], "kind": "occ"},
        {"label": "Vacant — Rented", "value": c["vacRented"], "kind": "vacRented"},
        {"label": "Vacant — Unrented Ready", "value": c["vacReady"], "kind": "vac"},
        {"label": "Vacant — Unrented Not Ready", "value": c["vacNotReady"], "kind": "vacNR"},
    ]
    return {
        "units": len(snap["units"]),
        "inService": in_service,
        "statuses": [s for s in statuses if s["value"] > 0],
        "physicalOccPct": mval(metrics.physical_occupancy(snap["units"], model_units)),
        "leasedPctAdjusted": mval(metrics.leased_occupancy(snap["units"], snap["asOf"], model_units)),
        "noticeWithin30d": notice_30,
    }


def lease_type(u):
    if not (u["leaseStart"] and u["moveIn"]):
        return None
    return "new" if (u["leaseStart"] - u["moveIn"]).days <= 31 else "renewal"


def trade_outs(snapshots, fp_mkt):
    latest_s = snapshots[-1]
    as_of = latest_s["asOf"]
    res = {"asOf": fmt_date(as_of), "periods": ["30 Days", "60 Days", "90 Days", "180 Days"],
           "newLeases": [], "renewals": [], "newCounts": [], "renewalCounts": [],
           "retention": [], "retentionBase": []}
    for days in (30, 60, 90, 180):
        start = as_of - dt.timedelta(days=days)
        grp = {"new": [], "renewal": []}
        for u in latest_s["units"]:
            if occupied(u) or u["kind"] == "vacRented":
                if u["leaseStart"] and start < u["leaseStart"] <= as_of and u["rent"] > 0:
                    t = lease_type(u)
                    if t:
                        grp[t].append(u)
        for key, out, cnt in (("new", "newLeases", "newCounts"), ("renewal", "renewals", "renewalCounts")):
            g = grp[key]
            mk = sum(market_of(u, fp_mkt) for u in g)
            res[out].append(r1((sum(u["rent"] for u in g) - mk) / mk * 100) if mk else None)
            res[cnt].append(len(g))
        # retention: residents whose lease expired in the window, using the newest snapshot
        # taken at (or up to 10 days after) the start of the window as the base
        base = [s for s in snapshots[:-1] if s["asOf"] <= start + dt.timedelta(days=10)]
        if not base:
            res["retention"].append(None)
            res["retentionBase"].append(None)
            continue
        b = base[-1]
        _r = metrics.retention_from_rent_rolls(b["units"], latest_s["units"], as_of)
        res["retention"].append(None if is_missing(_r["pct"]) else r1(_r["pct"]))
        res["retentionBase"].append(fmt_date(b["asOf"]))
    return res


def burnoff_json(b, **extra):
    """A concession burn-off for data.js (None when there's no rent roll)."""
    if metrics.is_missing(b):
        return None
    return dict(b, asOf=fmt_date(b["asOf"]) if b.get("asOf") else None, amounts=[round(a) for a in b["amounts"]],
                monthly=round(b["monthly"]), byEnd=[dict(e, amount=round(e["amount"])) for e in b["byEnd"]],
                source=b.get("source", "rentroll"), **extra)


def concessions_report_file():
    """The newest Entrata Concessions report: latest date in the name, then the highest version (v02 over the first
    export of the same month), then the most recently saved."""
    fs = files_in("02 - Property Financials/02 - Regent Financials/Concessions", {".xlsx"})
    if not fs:
        return None
    ver = lambda p: int(m.group(1)) if (m := re.search(r"\bv(\d+)\b", p.stem, re.I)) else 1
    return max(fs, key=lambda p: (date_from_name(p), ver(p), p.stat().st_mtime))


def concession_burnoff_block(rr_burn):
    """The burn-off from Entrata's Concessions report when there is one (each concession to its own end date, partial
    months prorated, leases not yet started included); otherwise the rent roll's (CALCULATIONS.md "Concession
    burn-off"). The report's first month on leases in place is reconciled with the rent roll's concession columns."""
    f = concessions_report_file()
    if not f:
        return rr_burn
    try:
        rep = concessions.read_report(f)
    except Exception as e:  # noqa: BLE001 - a report we can't read falls back to the rent roll, with a note
        warn(f"Concessions report {f.name} couldn't be read ({e}) - concession burn-off from the rent roll instead")
        return rr_burn
    issues = concessions.report_issues(rep)
    if issues:
        warn(f"Concessions report {f.name} not used for the burn-off: " + "; ".join(issues)
             + ". Rerun it with Concession - New, Concession - Renewal and Recurring Concession only - burn-off from the rent roll instead")
        return rr_burn
    b = concessions.burnoff(rep)
    if rr_burn and rr_burn["months"] and rr_burn["months"][0] == b["months"][0]:
        in_place, rr = concessions.current_month_billed(rep), rr_burn["amounts"][0]
        if abs(in_place - rr) > max(5, 0.01 * rr):
            warn(f"Concessions report {f.name} bills ${in_place:,.0f} of {b['months'][0]} concessions on leases in place; "
                 f"the {rr_burn['asOf']} rent roll's concession columns show ${rr:,.0f} - check the report's codes and date")
    return burnoff_json(b, file=f.name, rentRollAsOf=rr_burn["asOf"] if rr_burn else None)


def rent_roll_blocks(snapshots, gpr_month):
    model_units = CONFIG["property"].get("modelUnits", 0)
    latest_s = snapshots[-1]
    fp_mkt = floorplan_markets(snapshots)
    occ = occupancy_block(latest_s, model_units)

    # one point per month (latest snapshot in each month)
    by_month = {}
    for s in snapshots:
        by_month[(s["asOf"].year, s["asOf"].month)] = s
    trend = []
    for key in sorted(by_month):
        s = by_month[key]
        o = occupancy_block(s, model_units)
        trend.append({"month": mlabel(s["asOf"]), "asOf": fmt_date(s["asOf"]),
                      "occPct": r1(o["physicalOccPct"]), "leasedPct": r1(o["leasedPctAdjusted"])})

    us = latest_s["units"]
    paying = [u for u in us if occupied(u) and u["rent"] > 0]
    no_rent = [u["unit"] for u in us if occupied(u) and u["rent"] <= 0]
    if no_rent:
        warn(f"{len(no_rent)} occupied units carry no rent charge in the rent roll and are excluded from rent averages / loss to lease: {', '.join(no_rent)}")
    mk_sum = sum(market_of(u, fp_mkt) for u in paying)
    ltl = mval(metrics.face_rent(us, lambda u: market_of(u, fp_mkt))["lossToLease"])

    delinquent = [u for u in us if u["balance"] > 0.5]
    del_bal = sum(u["balance"] for u in delinquent)

    # unit mix by bedroom and floor plan
    mix, fps = defaultdict(list), defaultdict(list)
    for u in us:
        mix[bed_of_floorplan(u["fp"])].append(u)
        fps[u["fp"]].append(u)

    def avg(vals):
        vals = [v for v in vals if v]
        return sum(vals) / len(vals) if vals else 0

    unit_mix = []
    for bed in sorted(mix, key=BED_ORDER.index):
        g = mix[bed]
        occ_g = [u for u in g if occupied(u)]
        pay_g = [u for u in occ_g if u["rent"] > 0]
        m = avg(market_of(u, fp_mkt) for u in g)
        rent = avg(u["rent"] for u in pay_g)
        mk_pay = sum(market_of(u, fp_mkt) for u in pay_g)
        unit_mix.append({
            "bed": bed, "count": len(g), "occupied": len(occ_g),
            "occPct": r1(len(occ_g) / len(g) * 100),
            "avgSqft": round(avg(u["sqft"] for u in g)),
            "avgMarket": round(m), "avgRent": round(rent),
            "psfMarket": round(m / avg(u["sqft"] for u in g), 2) if g else 0,
            "psfRent": round(rent / avg(u["sqft"] for u in pay_g), 2) if pay_g else None,
            "lossToLeasePct": mval(metrics.face_rent(g, lambda u: market_of(u, fp_mkt))["lossToLease"], 1),
            "sumSqft": sum(u["sqft"] for u in g), "sumMarket": sum(market_of(u, fp_mkt) for u in g),
            "sumRent": sum(u["rent"] for u in pay_g), "sumMarketPaying": mk_pay, "paying": len(pay_g),
        })

    floorplans = []
    for fp in sorted(fps, key=lambda f: (BED_ORDER.index(bed_of_floorplan(f)), avg(u["sqft"] for u in fps[f]))):
        g = fps[fp]
        pay_g = [u for u in g if occupied(u) and u["rent"] > 0]
        floorplans.append({
            "type": fp, "bed": bed_of_floorplan(fp), "sqft": round(avg(u["sqft"] for u in g)),
            "count": len(g), "avgMarket": round(fp_mkt.get(fp, 0)),
            "avgRent": round(avg(u["rent"] for u in pay_g)) if pay_g else None,
            "sumSqft": sum(u["sqft"] for u in g), "sumMarket": round(fp_mkt.get(fp, 0)) * len(g),
            "sumRent": sum(u["rent"] for u in pay_g), "paying": len(pay_g),
            "occupied": sum(1 for u in g if occupied(u)), "sumSqftPaying": sum(u["sqft"] for u in pay_g),
            "sumMarketPaying": sum(market_of(u, fp_mkt) for u in pay_g),   # as loss to lease (metrics.face_rent)
        })

    soon = latest_s["asOf"] + dt.timedelta(days=30)
    expirations = Counter()
    for u in us:
        if occupied(u) and u["leaseEnd"] and u["leaseEnd"] >= latest_s["asOf"].replace(day=1):
            expirations[(u["leaseEnd"].year, u["leaseEnd"].month)] += 1
    lease_exp = [{"month": mlabel(dt.date(y, m, 1)), "count": c} for (y, m), c in sorted(expirations.items())][:14]
    mtm = sum(1 for u in us if occupied(u) and u["leaseEnd"] and u["leaseEnd"] < latest_s["asOf"])

    return {
        "rentRollAsOf": fmt_date(latest_s["asOf"]),
        "rentRollFiles": [s["file"] for s in snapshots],
        "property": {"units": occ["units"], "model": model_units, "inService": occ["inService"]},
        "occupancy": {
            "statuses": occ["statuses"],
            "physicalOccPct": r1(occ["physicalOccPct"]),
            "leasedPctAdjusted": r1(occ["leasedPctAdjusted"]),
            "noticeWithin30d": occ["noticeWithin30d"],
            "trend": trend,
            "targetPhysical": CONFIG["targets"]["physicalOcc"],
            "targetEconomic": CONFIG["targets"]["economicOcc"],
        },
        "delinquency": {
            "units": len(delinquent), "totalBalance": round(del_bal), "gpr": round(gpr_month),
            "pctOfGPR": round(del_bal / gpr_month * 100, 2) if gpr_month else 0,
            "target": CONFIG["targets"]["delinquencyPctOfGPR"],
        },
        "lossToLease": r1(ltl),
        "noRentUnits": no_rent,
        "tradeOuts": trade_outs(snapshots, fp_mkt),
        "unitMix": unit_mix,
        "floorplans": floorplans,
        "leaseExpiration": lease_exp,
        "concessionBurnoff": burnoff_json(metrics.concession_burnoff(latest_s["units"], latest_s["asOf"])),
        "monthToMonth": mtm,
        "projection": occupancy_projection(projection_snapshot(latest_s), model_units),
    }


# ----------------------------------------------------------------------------- T12 (Rent Manager income statement)
ACCT_RX = re.compile(r"^\d{4}-\d{3,4}$")  # 4000-0000 (Salt Flats) or 4001-000 (iLuminate)


def carry_tags_forward(t12, t12_file):
    """A T12 exported without a Tags column takes each GL's tag from the newest earlier T12 in the folder that has
    one (tags rarely change month to month); GLs new this month stay untagged (GL Master Map / data notes)."""
    if t12.get("tagged"):
        return t12
    for f in reversed(files_in("02 - Property Financials/02 - Regent Financials/Operating Statement", {".xlsx"})):
        if f == t12_file:
            continue
        try:
            prev = parse_t12(f)
        except Exception:
            continue
        if not prev.get("tagged"):
            continue
        tags = {a["gl"]: a["tag"] for a in prev["accounts"] if a["tag"]}
        # new GLs the GL Master Map already categorizes don't need a mention (ACH Fees, Nov '26)
        new = [a for a in t12["accounts"] if a["gl"] not in tags and not gl_map.regent(a["gl"])]
        for a in t12["accounts"]:
            a["tag"] = a["tag"] or tags.get(a["gl"], "")
        t12["tagged"] = True
        warn(f"{t12['file']} has no Tags column - each GL's tag carried over from {f.name}"
             + (f"; GL(s) not in that T12: {', '.join(a['gl'] + ' ' + a['name'] for a in new)}" if new else "")
             + ". Tag the T12 to confirm.")
        return t12
    return t12


def parse_t12(path, record=True):
    rows = sheet_rows(path)
    # the 'Account' column is A in a straight Entrata export; a reworked copy (iLuminate's run-rate workbook) has it
    # in B. Account name sits in the next column either way.
    # A reworked copy may head the code column 'Account Name' (codes there, names in the next column - Oct '26).
    hdr_i, c0 = next(((i, j) for i, r in enumerate(rows) for j in range(min(3, len(r))) if r[j] == "Account"), (None, None))
    if hdr_i is None:
        hdr_i, c0 = next(((i, j) for i, r in enumerate(rows) for j in range(min(3, len(r)))
                          if str(r[j] or "").strip() == "Account Name"
                          and any(ACCT_RX.match(str(x[j] or "").strip()) for x in rows[i + 1:i + 40])), (None, None))
    if hdr_i is None:
        raise SystemExit(f"{path.name}: no 'Account' column found")
    hdr = rows[hdr_i]
    month_cols = []
    for i, h in enumerate(hdr):
        if isinstance(h, (dt.date, dt.datetime)):  # month headers stored as dates (month-end) in a reworked copy
            month_cols.append((i, to_date(h).replace(day=1)))
            continue
        try:
            d = dt.datetime.strptime(str(h).strip(), "%b %Y").date()
            month_cols.append((i, d))
        except ValueError:
            continue
    # optional "Tags" column holds Regent's underwriting category for each GL row (the first one, when a workbook
    # has a second summary-level 'Tags' column such as GPR / Econ Vac / Opex)
    # Linear's workbook calls the detailed column 'Summary Tags' and the GPR / Econ Vac / Opex one 'Tags', so when
    # there are several candidates use the one whose values best match the Pro Forma categories.
    cands = [i for i, h in enumerate(hdr) if str(h or "").strip().lower() in ("tag", "tags", "uw category", "summary tags")]
    known = {k.lower() for k, _, _ in CONFIG.get("proFormaRows", [])} | {"excluded", "interest expense"}
    def tag_hits(i):
        return sum(1 for r in rows[hdr_i + 1:] if len(r) > i and str(r[i] or "").strip().lower() in known)
    tag_col = max(cands, key=lambda i: (tag_hits(i), -i)) if cands else None
    if tag_col is None:   # tags under another heading (e.g. 'Summary', Oct '26): the column whose values are categories
        _known = {k.lower() for k in LINE_KEYS} | set(EXCLUDED_TAGS) | {"interest expense", "excluded"}
        _gl = [r for r in rows[hdr_i + 1:] if any(ACCT_RX.match(str(x or "").strip()) for x in r[:3])]
        _hits = lambda i: sum(1 for r in _gl if len(r) > i and str(r[i] or "").strip().lower() in _known)
        _best = max(range(len(hdr)), key=_hits, default=None)
        if _best is not None and _gl and _hits(_best) >= 0.6 * len(_gl):
            tag_col = _best
            warn(f"{path.name}: tags read from the column headed '{hdr[_best] or '(blank)'}' (no 'Tags' heading)")
    accounts, totals, all_totals, income = [], {}, [], True
    for r in rows[hdr_i + 1:]:
        a = str(r[c0] or "").strip()
        vals = [num(r[i]) for i, _ in month_cols]
        if ACCT_RX.match(a):
            tag = str(r[tag_col]).strip() if tag_col is not None and r[tag_col] else ""
            name = str(r[c0 + 1] or "").strip()
            accounts.append({"gl": a, "name": name, "values": vals, "tag": tag, "income": income})
        elif any(isinstance(r[i], (int, float)) for i, _ in month_cols):
            label = a or str(r[c0 + 1] or "").strip()  # subtotal labels sit in either of the first two columns
            if label:
                totals.setdefault(label, vals)  # first occurrence of each subtotal label
                all_totals.append((label, vals))
                if label == "Income":  # accounts after the Income total are expenses
                    income = False
    if GL_MAP:
        gl_map.tag_regent(accounts, known=MAP_KNOWN, record=record)
    t = {"months": [d for _, d in month_cols], "accounts": accounts, "totals": totals, "file": path.name,
         "tagged": tag_col is not None}
    if "Net Operating Income" not in totals and "Income" in totals:
        # Some Entrata T12 layouts have no NOI row: NOI = Income less every Controllable / Non-Controllable
        # Operating Expenses section total (non-operating sections - debt service, amortization, non-recurring /
        # major repairs, unrealized gains - stay below NOI)
        opex = [v for lab, v in all_totals if lab in ("Controllable Operating Expenses", "Non-Controllable Operating Expenses")]
        if opex:
            totals["Net Operating Income"] = [inc - sum(o[i] for o in opex) for i, inc in enumerate(totals["Income"])]
            t["noiComputed"] = True
    return t


# Default mapping of Rent Manager GL accounts onto the seller underwriting categories
# (mirrors the seller workbook's Mapping sheet). Used only for a GL the GL Master Map doesn't hold yet.
def default_category(gl, name):
    n = name.lower()
    head = gl[:4]
    if gl == "4000-0000": return "Market Income"
    if gl == "4000-0300" or "loss to lease" in n: return "Loss to Lease"
    if head == "4100":
        if "concession" in n: return "Concessions"
        if "bad debt" in n: return "Bad Debt"
        if "model" in n or "employee" in n or "admin unit" in n or "non-rev" in n: return "Non-Revenue Units"
        return "General Vacancy"
    if head == "4300": return "Reimbursements"
    if head in ("4200", "4400"):
        if "garage" in n or "parking" in n: return "Parking"
        return "Miscellaneous"
    if head == "5100": return "Payroll"
    if head == "5200":
        if "trash" in n or "internet" in n: return "Contract Services"
        return "Utilities"
    if head == "5300": return "Leasing & Marketing"
    if head == "5400":
        if "liability ins" in n: return "Insurance"
        return "Administrative"
    if head == "5500":
        if any(k in n for k in ("contract", "elevator maint", "housekeeping", "pest control", "security")):
            return "Contract Services"
        if "cleaning supplies" in n: return "Turnover/Redecoration"
        return "Repairs & Maintenance"
    if head == "5600": return "Turnover/Redecoration"
    if head == "5700": return "Contract Services"
    if head == "6100": return "Management Fee"
    if head == "6200": return "Insurance"
    if head == "6300": return "Real Estate Taxes"
    if head in ("6500", "7300"): return "Capital Reserves"
    if head == "7100": return "Owner Expenses"
    return "Excluded"


def map_covers(t12):
    """The GL Master Map holds (nearly) every GL on the T12: enough to categorize an untagged T12."""
    accts = t12["accounts"]
    return bool(GL_MAP) and bool(accts) and sum(1 for a in accts if gl_map.regent(a["gl"])) >= 0.9 * len(accts)


def load_gl_map(accounts):
    """Category for T12 GLs with no tag that the GL Master Map doesn't hold yet (new this month): a keyword guess
    from the GL number and name, flagged until gl_master.py adds them to the map."""
    mapping = {a["gl"]: default_category(a["gl"], a["name"]) for a in accounts}
    if mapping:
        warn(f"{len(mapping)} GL account(s) not in the GL Master Map and untagged - categorized by keyword until "
             f"gl_master.py maps them: " + ", ".join(f"{a['gl']} {a['name']} -> {mapping[a['gl']]}" for a in accounts))
    return mapping


def financials_block(t12):
    months = t12["months"]
    tot = t12["totals"]
    income = tot.get("Income")
    noi = tot.get("Net Operating Income")
    if income is None or noi is None:
        raise SystemExit(f"{t12['file']}: could not find 'Income' / 'Net Operating Income' rows")
    if t12.get("noiComputed"):
        warn(f"{t12['file']} has no Net Operating Income row - NOI = Income less the Controllable and "
             f"Non-Controllable Operating Expenses sections (non-operating sections stay below NOI)")
    gpr = (next((a["values"] for a in t12["accounts"] if a["gl"] == "4000-0000"), None) or tot.get("Gross Potential Rent")
           or next((a["values"] for a in t12["accounts"] if a["name"].lower() == "gross potential rent"), None))
    # income-side concession accounts only (an 'Employee Apartment Concession' is a payroll expense)
    conc = [sum(a["values"][i] for a in t12["accounts"] if "concession" in a["name"].lower() and a["income"])
            for i in range(len(months))]
    t3_conc = -sum(conc[-3:]) / sum(gpr[-3:]) * 100 if sum(gpr[-3:]) else 0
    t12_conc = -sum(conc) / sum(gpr) * 100 if sum(gpr) else 0

    # Occupancy backed out of the T12, monthly, using the same tags as the Pro Forma:
    #   physical = 1 - vacancy loss / GPR at market
    #   economic = net rental revenue (market rent less loss to lease, vacancy, concessions, non-revenue units,
    #              bad debt) / GPR at market
    by_tag = defaultdict(lambda: [0.0] * len(months))
    for a in t12["accounts"]:
        tag = (a["tag"] or default_category(a["gl"], a["name"])).strip().lower()
        by_tag[tag] = [x + y for x, y in zip(by_tag[tag], a["values"])]
    mkt = by_tag["market income"]
    rental = [sum(by_tag[k][i] for k in ("market income", "loss to lease", "general vacancy", "concessions",
                                         "non-revenue units", "bad debt")) for i in range(len(months))]
    phys_occ = [r1((1 + by_tag["general vacancy"][i] / mkt[i]) * 100) if mkt[i] else None for i in range(len(months))]
    # economic occupancy on Pro Forma signs: an expense-side GL on an income line (bad debt expense, employee units)
    # reduces rental revenue
    _canon, signed = gl_map.canon(LINE_KEYS), defaultdict(lambda: [0.0] * len(months))
    for a in t12["accounts"]:
        cat = _canon.get((a["tag"] or default_category(a["gl"], a["name"])).strip().lower())
        if cat is None:
            continue
        flip = -1 if "income" in a and a["income"] != (cat in INCOME_KEYS) else 1
        signed[cat] = [x + flip * y for x, y in zip(signed[cat], a["values"])]
    econ_occ = [None if is_missing(x) else r1(x) for x in metrics.economic_occupancy(dict(signed))]         if signed else [None] * len(months)
    return {
        "t12Range": f"{months[0].strftime('%b %Y')} – {months[-1].strftime('%b %Y')}",
        "t12File": t12["file"],
        "financials": {
            "months": [mlabel(m) for m in months],
            "totalIncome": [round(v) for v in income],
            "noi": [round(v) for v in noi],
            "concessions": [round(v) for v in conc],
            "physOccT12": phys_occ,
            "econOccT12": econ_occ,
            "t12TotalIncome": round(sum(income)),
            "t12NOI": round(sum(noi)),
            "noiMarginPct": r1(sum(noi) / sum(income) * 100),
            "targets": {"target": CONFIG["targets"]["noiMarginTarget"], "goal": CONFIG["targets"].get("noiMarginGoal")},
        },
        "concessionsT3": {"pct": r1(t3_conc), "months": f"{months[-3].strftime('%b')}–{months[-1].strftime('%b %Y')}"},
        "concessionsT12": r1(t12_conc),
        "gprLastMonth": gpr[-1],
    }


# ----------------------------------------------------------------------------- pro forma (seller / Regent / competitors)
PF_ROWS = [
    # key, label, kind  (line = input line; sub = subtotal computed here)
    ("Market Income", "Market Income", "line"),
    ("Loss to Lease", "(Loss) Gain to Lease", "line"),
    ("GPR", "Gross Potential Rent", "sub"),
    ("General Vacancy", "General Vacancy", "loss"),
    ("Concessions", "Concessions", "loss"),
    ("Non-Revenue Units", "Non-Revenue Units", "loss"),
    ("Bad Debt", "Bad Debt", "loss"),
    ("Economic Loss", "Subtotal Economic Loss", "sub"),
    ("Rental Revenue", "Subtotal Rental Revenue", "sub"),
    ("Reimbursements", "Reimbursements", "line"),
    ("Parking", "Parking", "line"),
    ("Fee Income", "Fee Income", "line"),
    ("Amenity/Tech/Trash", "Amenity/Tech/Trash", "line"),
    ("Miscellaneous", "Miscellaneous", "line"),
    ("Other Income", "Subtotal Other Income", "sub"),
    ("EGI", "Effective Gross Income", "total"),
    ("Payroll", "Payroll", "ctrl"),
    ("Administrative", "Administrative", "ctrl"),
    ("Leasing & Marketing", "Leasing & Marketing", "ctrl"),
    ("Utilities", "Utilities", "ctrl"),
    ("Repairs & Maintenance", "Repairs & Maintenance", "ctrl"),
    ("Turnover/Redecoration", "Turnover/Redecoration", "ctrl"),
    ("Telephone/Cable", "Telephone/Cable", "ctrl"),
    ("Contract Services", "Contract Services", "ctrl"),
    ("Controllable", "Subtotal Controllable", "sub"),
    ("Management Fee", "Management Fee", "nonctrl"),
    ("Insurance", "Insurance", "nonctrl"),
    ("Real Estate Taxes", "Real Estate Taxes", "nonctrl"),
    ("Non-Controllable", "Subtotal Non-Controllable", "sub"),
    ("Total Opex", "Total Operating Expenses", "total"),
    ("NOI", "Net Operating Income", "total"),
    ("Capital Reserves", "Capital Reserves", "below"),
    ("Owner Expenses", "Owner Expenses", "below"),
    ("Ground Lease", "Ground Lease", "below"),
]
# A property can set its own Pro Forma (config.json "proFormaRows": [[key, label, kind], ...]), e.g. iLuminate's,
# which adds Amenity/Tech/Trash and carries Interest Expense -> NCFADS -> Net Cash Flow below NOI. The subtotal keys
# (GPR, Economic Loss, Rental Revenue, Other Income, EGI, Controllable, Non-Controllable, Total Opex, NOI) are fixed.
if CONFIG.get("proFormaRows"):
    PF_ROWS = [tuple(r) for r in CONFIG["proFormaRows"]]
LINE_KEYS = [k for k, _, kind in PF_ROWS if kind in ("line", "loss", "ctrl", "nonctrl", "below")]
# Interest Expense stays out of the Pro Forma unless the property's rows carry it (below NOI)
EXCLUDED_TAGS = {"excluded", "(excluded — non-operating)", "(excluded - non-operating)"}
if "Interest Expense" not in LINE_KEYS:
    EXCLUDED_TAGS.add("interest expense")
CTRL = [k for k, _, kind in PF_ROWS if kind == "ctrl"]
NONCTRL = [k for k, _, kind in PF_ROWS if kind == "nonctrl"]
# other-income lines: the input lines between the Rental Revenue and Other Income subtotals
_keys = [k for k, _, _ in PF_ROWS]
OTHER_INCOME = [k for k, _, kind in PF_ROWS[_keys.index("Rental Revenue") + 1:_keys.index("Other Income")] if kind == "line"]
INCOME_KEYS = {k for k, _, kind in PF_ROWS[:_keys.index("EGI")] if kind in ("line", "loss")}
GL_MAP = gl_map.available()  # mapping/gl_master_map.json, written by shared/am_core/gl_master.py
MAP_KNOWN = set(gl_map.canon(LINE_KEYS)) | EXCLUDED_TAGS  # tags this Pro Forma carries
SELLER_SOURCE = f"Seller - {CONFIG['property'].get('shortName', CONFIG['property']['name'])}"
RUN_RATE = dict(metrics.RUN_RATE_MONTHS)  # T3A column: T3 income x 4, T12 expenses (D4, CALCULATIONS.md)

# seller template labels -> line keys (matched on lowercase prefix)
SELLER_LABELS = {
    "market income": "Market Income", "loss to lease": "Loss to Lease", "(loss) gain to lease": "Loss to Lease",
    "general vacancy": "General Vacancy", "concessions": "Concessions", "non-revenue units": "Non-Revenue Units",
    "bad debt": "Bad Debt", "reimbursements": "Reimbursements", "parking": "Parking",
    "miscellaneous": "Miscellaneous", "misc (recurring)": "Miscellaneous", "fee income": "Fee Income",
    "cable income": "Amenity/Tech/Trash", "cable/internet income": "Amenity/Tech/Trash",
    "commercial income": "Miscellaneous", "upgrade potential rent": "Market Income",
    "payroll": "Payroll", "administrative": "Administrative", "leasing & marketing": "Leasing & Marketing",
    "utilities": "Utilities", "repairs & maintenance": "Repairs & Maintenance", "turnover/redecoration": "Turnover/Redecoration",
    "contract services": "Contract Services", "telephone/cable": "Telephone/Cable",
    "management fee": "Management Fee", "insurance": "Insurance", "real estate taxes": "Real Estate Taxes",
    "licenses, permits": "Real Estate Taxes",
    "capital reserves": "Capital Reserves", "owner expenses": "Owner Expenses",
    "amenity/tech/trash": "Amenity/Tech/Trash", "interest expense": "Interest Expense",  # read only when a row uses them
}


SUMMARY_NOI = {}   # template workbook -> {column label: (NOI, basis)}, read by parse_uw_summary


def set_source_noi(col, noi, source):
    """The source's own NOI for a seller / competitor column: (value, basis), basis 'statement' (the statement's
    reported NOI), 'template' (the template's NOI row) or 'after debt service' (a T12 whose NOI line sits below debt
    service - not comparable). The tie-out is checked once the column is final (tie_out_sources)."""
    if noi is not None and noi[0] is not None:
        col["sourceNOI"] = {"value": round(float(noi[0]), 2), "basis": noi[1], "from": source}


def tie_out_sources(columns):
    """Pro Forma NOI vs. the source's own NOI line, per seller / competitor column."""
    for col in columns:
        sn = col.get("sourceNOI")
        if not sn or sn["basis"] == "after debt service":
            continue
        sn["variance"] = round(col["values"]["NOI"] - sn["value"], 2)
        if abs(sn["variance"]) > 1 and sn["from"] == "summary":
            warn(f"{col['label']}: Pro Forma NOI ${col['values']['NOI']:,.0f} vs. ${sn['value']:,.0f} on the "
                 f"{'statement' if sn['basis'] == 'statement' else 'template'} (variance ${sn['variance']:,.0f})")


def finish_column(lines, units):
    v = {k: lines.get(k, 0.0) for k in LINE_KEYS}
    v["GPR"] = v["Market Income"] + v["Loss to Lease"]
    v["Economic Loss"] = v["General Vacancy"] + v["Concessions"] + v["Non-Revenue Units"] + v["Bad Debt"]
    v["Rental Revenue"] = v["GPR"] + v["Economic Loss"]
    v["Other Income"] = sum(v[k] for k in OTHER_INCOME)
    v["EGI"] = v["Rental Revenue"] + v["Other Income"]
    v["Controllable"] = sum(v[k] for k in CTRL)
    v["Non-Controllable"] = sum(v[k] for k in NONCTRL)
    v["Total Opex"] = v["Controllable"] + v["Non-Controllable"]
    v["NOI"] = v["EGI"] - v["Total Opex"]
    keys = {k for k, _, _ in PF_ROWS}
    if "NCFADS" in keys:  # net cash flow after debt service
        v["NCFADS"] = v["NOI"] - v.get("Interest Expense", 0.0)
    if "Net Cash Flow" in keys:
        v["Net Cash Flow"] = v.get("NCFADS", v["NOI"]) - sum(
            v[k] for k, _, kind in PF_ROWS if kind == "below" and k != "Interest Expense")
    return {"units": units, "values": {k: round(x, 2) for k, x in v.items()}}


def parse_uw_summary(path):
    """Read a *_Historical_Financials.xlsx Summary sheet (seller/competitor template)."""
    rows = sheet_rows(path, "Summary")
    # the template's label column is A in some workbooks and B in others
    hdr_i, lc = next((i, j) for i, r in enumerate(rows) for j in (0, 1)
                     if str(r[j] or "").strip().lower().startswith("revenues"))
    title = next((str(v) for v in rows[0] if v), path.stem)
    name = re.split(r"\s+[—–\-�]\s+|\s+�", title)[0].strip().title()
    name = re.sub(r"\b(Ii|Iii|Iv|Vi|Vii)\b", lambda m: m[1].upper(), name)  # keep roman numerals: Republic II
    units = 0
    for r in rows[:hdr_i]:
        if str(r[lc] or "").upper().startswith("UNIT COUNT"):
            units = next((float(v) for v in r[lc + 1:] if isinstance(v, (int, float))), 0)
    periods = [(i, str(h).strip()) for i, h in enumerate(rows[hdr_i]) if i > lc and h]
    sub = rows[hdr_i + 1]
    cols = []
    for i, label in periods:
        sub_label = str(sub[i] or "").strip()
        cols.append({"col": i, "label": label, "sub": "" if sub_label.lower() == "12 mo" else sub_label})
    out = {c["label"]: {} for c in cols}
    # the statement's own NOI per column, for the tie-out: the template's 'Seller-reported NOI (statement)' line,
    # else its NET OPERATING INCOME row
    rep_noi = {}
    for basis, pick in (("statement", lambda l: "reported noi" in l or l == "seller noi"),
                        ("template", lambda l: l == "net operating income")):
        for r in rows[hdr_i + 2:]:
            if pick(str(r[lc] or "").strip().lower()) and any(isinstance(r[c["col"]], (int, float)) for c in cols):
                for c in cols:
                    if isinstance(r[c["col"]], (int, float)) and c["label"] not in rep_noi:
                        rep_noi[c["label"]] = (float(r[c["col"]]), basis)
                break
    SUMMARY_NOI[path.name] = rep_noi
    for r in rows[hdr_i + 2:]:
        lab = str(r[lc] or "").strip().lower()
        if lab.startswith("margin") or lab.startswith("tie-out"):
            if "Interest Expense" not in LINE_KEYS:
                break
            # a Pro Forma that runs below NOI (Interest Expense, Capital Reserves, Owner Expenses) reads the seller's
            # below-NOI memo lines too; ratio and tie-out lines match no category and are skipped
            continue
        if lab.startswith("read before"):  # notes section
            break
        key = next((v for k, v in SELLER_LABELS.items() if lab.startswith(k)), None)
        if not key:
            continue
        for c in cols:
            if isinstance(r[c["col"]], (int, float)):
                out[c["label"]][key] = out[c["label"]].get(key, 0.0) + float(r[c["col"]])
    return name, units, cols, out


def parse_uw_mapping(path, col_for_period):
    """GL-level detail from the template's Mapping sheet: {category: [{gl, name, values: {column label: $}}]}.
    col_for_period maps a Mapping-sheet period header (e.g. '2021') to the dashboard column label it feeds."""
    rows = sheet_rows(path, "Mapping")
    hdr_i = next(i for i, r in enumerate(rows) if str(r[0] or "").strip().lower() in ("gl", "gl account"))
    hdr = [str(h or "").strip() for h in rows[hdr_i]]
    cat_c = next(i for i, h in enumerate(hdr) if h.lower() == "uw category")
    name_c = 1
    # a bare-year Mapping header ('FY2017') feeds the Summary column for that year ('FY2017 Actual',
    # 'FY2024 Actual (Dec-24 T12)') when only one Summary column carries that year
    by_year = defaultdict(list)
    for k, v in col_for_period.items():
        m = re.match(r"\s*(?:FY|CY)?\s*(20\d\d)\b", str(k), re.I)
        if m:
            by_year[m[1]].append(v)

    def target(h):
        if h in col_for_period:
            return col_for_period[h]
        m = re.fullmatch(r"\s*(?:FY|CY)?\s*(20\d\d)\s*", h, re.I)
        return by_year[m[1]][0] if m and len(by_year[m[1]]) == 1 else None
    per_c = {i: target(h) for i, h in enumerate(hdr) if target(h)}
    canon = gl_map.canon(LINE_KEYS)
    detail = defaultdict(list)
    for r in rows[hdr_i + 1:]:
        if r[0] is None:
            continue
        cat = canon.get(str(r[cat_c] or "").strip().lower())
        if not cat:  # excluded / interest / non-operating
            continue
        vals = {lab: round(float(r[i])) for i, lab in per_c.items() if isinstance(r[i], (int, float))}
        if any(vals.values()):
            gl = r[0]
            gl = str(int(gl)) if isinstance(gl, float) and gl.is_integer() else str(gl).strip()
            detail[cat].append({"gl": gl, "name": str(r[name_c] or "").strip(), "values": vals})
    return detail


def check_detail(detail, column, source):
    """GL detail for a column should add up to that column's category totals."""
    for cat in LINE_KEYS:
        rows_ = detail.get(cat, [])
        s = sum(d["values"].get(column["label"], 0) for d in rows_)
        if abs(s - column["values"].get(cat, 0)) > 1 + 0.5 * len(rows_):  # each GL is rounded to the dollar
            warn(f"{source}: {column['label']} {cat} GL detail (${s:,.0f}) doesn't add up to the category total "
                 f"(${column['values'].get(cat, 0):,.0f}) - check that the tags agree")


REG_T12, REG_T3 = "Regent T12", "Regent T3A"  # T3A = trailing 3 months, annualized
MAPPING_DIR = DATA_DIR / CONFIG.get("mappingFolder", "02 - Property Financials/Mapping")
CROSSWALK_FILE = MAPPING_DIR / f"{CONFIG['property'].get('shortName', CONFIG['property']['name'])} GL Crosswalk.xlsx"
REVIEW_FILE = MAPPING_DIR / f"{CONFIG['property'].get('shortName', CONFIG['property']['name'])} Mapping Review.xlsx"


def load_crosswalk(tab="Crosswalk"):
    """A tab of <Property> GL Crosswalk.xlsx in the Mapping folder: source GL -> (Regent GL, Regent account name).
    'Crosswalk' holds the seller; each competitor has a tab named after it. Blank Regent GL = source-only account."""
    if not CROSSWALK_FILE.exists():
        warn(f"No crosswalk found at {CROSSWALK_FILE.name} - GL detail shows on separate rows")
        return {}
    try:
        return mapping_files.read_crosswalk(readable(CROSSWALK_FILE), tab)
    except KeyError:
        warn(f"{CROSSWALK_FILE.name} has no '{tab}' tab - {tab} GL detail shows on its own rows")
        return {}


# source accounts with no Regent match sit on one row per Pro Forma line ('Other Payroll'), written into the GL Crosswalk
# by Portfolio_Dashboard/shared/am_core/crosswalk_fill.py (Luke, 12/8/2026)
OTHER_PREFIX, OTHER_NAME = "Other ", "- no matching Regent GL"


def assemble_detail(regent_rows, sources):
    """Pro Forma GL detail: one row per Regent GL, with each source's GLs mapped to it (seller, competitors) folded
    into that source's columns on the same row; unmapped source GLs follow as '<source> only' rows.
    sources: [(label, {category: [{gl, name, values}]}, crosswalk)].
    Rows: {gl, name, from: {label: [GLs]}, values, kind: regent|only, src}."""
    out, by_gl = defaultdict(list), {}
    for cat, rows_ in regent_rows.items():
        for r in rows_:
            row = {"gl": r["gl"], "name": r["name"], "from": {}, "values": dict(r["values"]), "kind": "regent"}
            out[cat].append(row)
            by_gl[r["gl"]] = (cat, row)
    only = defaultdict(list)
    for label, detail, crosswalk in sources:
        unmapped = []
        for cat, rows_ in detail.items():
            for s in rows_:
                if s["gl"] not in crosswalk:
                    unmapped.append(f"{s['gl']} {s['name']}")
                g, gname = crosswalk.get(s["gl"], ("", ""))
                if g.startswith(OTHER_PREFIX):    # the line's Other row (crosswalk_fill.py): always this account's line
                    g, gname = OTHER_PREFIX + cat, OTHER_NAME
                hit = by_gl.get(g) if g else None
                if g and hit is None:  # mapped to a Regent GL that isn't in the current T12
                    hit = (cat, {"gl": g, "name": gname, "from": {}, "values": {}, "kind": "regent"})
                    out[cat].append(hit[1])
                    by_gl[g] = hit
                if hit and hit[0] != cat:
                    warn(f"GL Crosswalk: {label} {s['gl']} {s['name']} ({cat}) maps to {g}, which is tagged {hit[0]} - "
                         f"shown on {cat}'s Other row; align the tags or the crosswalk")
                    g = OTHER_PREFIX + cat
                    hit = by_gl.get(g)
                    if hit is None:
                        hit = (cat, {"gl": g, "name": OTHER_NAME, "from": {}, "values": {}, "kind": "regent"})
                        out[cat].append(hit[1])
                        by_gl[g] = hit
                if hit:
                    row = hit[1]
                    row["from"].setdefault(label, []).append(f"{s['gl']} {s['name']}")
                    # each source account's own dollars, so a reader can split the row by account (Expense Comp)
                    row.setdefault("parts", []).append({"src": label, "acct": f"{s['gl']} {s['name']}",
                                                        "values": {k: round(v, 2) for k, v in s["values"].items() if v}})
                    for k, v in s["values"].items():
                        row["values"][k] = row["values"].get(k, 0) + v
                else:
                    only[cat].append({"gl": s["gl"], "name": s["name"], "from": {}, "values": s["values"],
                                      "kind": "only", "src": label})
        if unmapped:
            warn(f"{len(unmapped)} {label} GL(s) aren't in the GL Crosswalk and show on their own rows: " + ", ".join(unmapped))
    for cat, rows_ in only.items():
        out[cat] += rows_
    return out


# competitor GL labels: '6100-0005 - Payroll - Office', '40210.0000 - Gross Rent' (Monterra), '3110 GROSS POTENTIAL RENT'
# (Astor at Osborn), '4015800 - Gross Potential Rental Income (Market)' (Sol District), '403011 Residential Income'
# (Sierra Canyon)
GL_LABEL = re.compile(r"^\s*(\d{3,5}-\d{3,5}|\d{4,6}\.\d{1,5}|\d{4,7}(?=\s+(?:-\s*)?[A-Za-z]))\s*(?:-\s*)?(.+?)\s*$")
BARE_GL = re.compile(r"^\d[\d.-]*$")
MONTH_NAMES = {m.lower(): i for i in range(1, 13) for m in (dt.date(2000, i, 1).strftime("%B"), dt.date(2000, i, 1).strftime("%b"))}


def join_month_year(rows):
    """Month headers split over two rows - a year row above a 'September' / 'October' row (Sierra Canyon) - joined
    into 'September 2025' so comp_month reads them."""
    rows = [list(r) for r in rows]
    for i in range(1, min(15, len(rows))):
        cols = [j for j, v in enumerate(rows[i]) if isinstance(v, str) and v.strip().lower() in MONTH_NAMES]
        if len(cols) < 6:
            continue
        for j in cols:
            yr = next((str(rows[k][j]).strip() for k in range(i - 1, max(-1, i - 4), -1)
                       if j < len(rows[k]) and re.fullmatch(r"(19|20)\d\d(\.0)?", str(rows[k][j] or "").strip())), None)
            if yr:
                rows[i][j] = f"{rows[i][j].strip()} {yr[:4]}"
    return rows


def comp_month(v):
    """A T12 month header: a date, or text like 'Oct 2025' / '10/2025'."""
    d = to_date(v)
    if d:
        return d
    for fmt in ("%b %Y", "%B %Y", "%m/%Y"):
        try:
            return dt.datetime.strptime(str(v or "").strip(), fmt).date()
        except ValueError:
            pass
    return None


def comp_t12_rows(path):
    """The sheet of a competitor workbook that holds the T12: the one with the most month headers in its first rows
    (Seven Oaks puts a summary on the first sheet and the statement on 'Report1')."""
    try:
        names = openpyxl.load_workbook(readable(path), read_only=True).sheetnames
    except PermissionError:
        raise locked(path)
    best, best_n = None, -1
    for nm in names:
        rows = join_month_year(sheet_rows(path, nm))
        n = max((sum(1 for v in r if comp_month(v)) for r in rows[:15]), default=0)
        if n > best_n:
            best, best_n = rows, n
    return best


def parse_tagged_t12(path):
    """A property-management T12 export with GL rows like '6100-0005 - Payroll - Office', twelve month columns and a
    'Tags' column holding the underwriting category (e.g. a competitor's financials)."""
    rows = comp_t12_rows(path)
    head = " ".join(str(v) for r in rows[:6] for v in r if v)
    # the configured competitor named in the title lines, else in the file name (Monterra's title lines are blank)
    name = next((n for n in CONFIG.get("competitors", {}) if n.lower() in head.lower()), None) or         next((n for n in CONFIG.get("competitors", {}) if n.lower() in path.name.lower()), path.stem)
    if any(r[j] == "Account" for r in rows[:15] for j in range(min(3, len(r)))):
        # an Entrata T12 like our own (e.g. a sister property's tagged T12): same parser as the Regent T12, tagged by the
        # GL Master Map like our own (not recorded as this property's); same chart of accounts, so GLs line up without a crosswalk
        t = parse_t12(path, record=False)
        noi = t["totals"].get("Net Operating Income")
        # tagged if the file has a Tags column or the GL Master Map tagged its GLs (a raw Entrata export, Nov '26)
        tagged = t["tagged"] or any(a.get("tag") for a in t["accounts"])
        return {"name": name, "months": t["months"], "noi": sum(noi) if noi else None, "tagged": tagged,
                "sameChart": True, "accounts": [dict(a, operating=None) for a in t["accounts"]]}
    hdr = max(range(min(15, len(rows))), key=lambda i: sum(1 for v in rows[i] if comp_month(v)))
    mcols = [(j, comp_month(v)) for j, v in enumerate(rows[hdr]) if comp_month(v)][:12]
    tag_c = next((j for r in rows[:15] for j, v in enumerate(r) if str(v or "").strip().lower() in ("tags", "tag")), None)
    if tag_c is None:
        # no 'Tags' header (Astor at Osborn, Monterra): the column right of the months whose text matches the most
        # Pro Forma categories
        known = {k.lower() for k in LINE_KEYS} | {"excluded"}
        first = mcols[-1][0] + 1 if mcols else 0
        hits = Counter(j for r in rows[hdr + 1:] for j in range(first, len(r))
                       if isinstance(r[j], str) and r[j].strip().lower() in known)
        texts = Counter(j for r in rows[hdr + 1:] for j in range(first, len(r)) if isinstance(r[j], str) and r[j].strip())
        # only a real tag column: at least 10 category cells and most of its text cells are categories (an untagged
        # export's notes or description column doesn't qualify)
        good = [j for j, n in hits.most_common() if n >= 10 and n >= 0.6 * texts[j]]
        tag_c = good[0] if good else None
    label_end = mcols[0][0] if mcols else 2  # labels sit left of the first month column (A in some exports, D in others)
    accounts, income, operating, noi, pending = [], True, True, None, []
    for r in rows[hdr + 1:]:
        texts = [str(v).strip() for v in r[:label_end] if isinstance(v, str) and v.strip()]
        lab = texts[0] if texts else ""
        tag = str(r[tag_c]).strip() if tag_c is not None and r[tag_c] else ""
        if len(texts) > 1 and BARE_GL.match(texts[0]):
            # the GL code and the account name in separate columns (Navona): a tagged row is the account 'code name';
            # an untagged one is a heading or total ('49999-999 | Total Income'), read by its name
            lab = f"{texts[0]} {texts[1]}" if tag else texts[1]
        up = lab.strip().upper()
        m = GL_LABEL.match(lab)
        if m:
            a = {"gl": m[1], "name": m[2], "tag": tag, "values": [num(r[j]) for j, _ in mcols], "income": income,
                 "operating": operating}
            accounts.append(a)
            if not tag:
                pending.append(a)
            continue
        if tag and lab and not up.startswith("TOTAL") and any(isinstance(r[j], (int, float)) for j, _ in mcols):
            # a tagged line with amounts but no GL number (Monterra 'Concessions - Gift Cards') is an account too
            accounts.append({"gl": lab.strip(), "name": lab.strip(), "tag": tag, "values": [num(r[j]) for j, _ in mcols],
                             "income": income, "operating": operating})
            continue
        if up.startswith("TOTAL") or not lab:
            # a group tagged once on its subtotal row ('Total Admin Salaries' -> Payroll): the tag covers the group's
            # untagged GLs
            if up.startswith("TOTAL") and tag:
                for a in pending:
                    a["tag"] = tag
            if up.startswith("TOTAL"):
                pending = []
        else:
            pending = [] if any(isinstance(r[j], (int, float)) for j, _ in mcols) else pending
        if "TOTAL OPERATING INCOME" in up or "TOTAL OPERATING REVENUE" in up or up in ("TOTAL INCOME", "TOTAL REVENUE"):
            income = False
        elif "NET OPERATING INCOME" in up:
            noi = sum(num(r[j]) for j, _ in mcols)
            operating = False
    return {"name": name, "months": [d for _, d in mcols], "accounts": accounts, "noi": noi, "tagged": tag_c is not None}


def competitor_from_tagged_t12(path):
    """Pro forma column + GL detail for a competitor's tagged T12. Returns (column, detail)."""
    t = parse_tagged_t12(path)
    name, months = t["name"], t["months"]
    units = CONFIG.get("competitors", {}).get(name, {}).get("units", 0)
    if not t["tagged"]:
        raise ValueError("no 'Tags' column found")
    canon = gl_map.canon(LINE_KEYS)
    revenue = {k for k, _, kind in PF_ROWS if kind in ("line", "loss")}
    below = {k for k, _, kind in PF_ROWS if kind == "below"}
    by_cat, detail, untagged, crossing = defaultdict(float), defaultdict(list), [], []
    for a in t["accounts"]:
        v, raw = sum(a["values"]), a["tag"]
        if raw.lower() not in canon and raw.lower() not in EXCLUDED_TAGS:
            # a file tag that isn't a dashboard category (Astor's 'Bulk Internet Expense'), or none: the GL Master Map's
            raw = gl_map.source_category(name, a["gl"], a["name"]) or raw
        if not raw:
            if abs(v) > 0.5:
                untagged.append(f"{a['gl']} {a['name']} (${v:,.0f})")
            continue
        excluded = (raw.lower() in EXCLUDED_TAGS or "amortization" in a["name"].lower() or "depreciation" in a["name"].lower()
                    or a["gl"].startswith("8200"))
        cat = None if excluded else canon.get(raw.lower())
        if not excluded and cat is None:
            warn(f"{path.name}: {a['gl']} {a['name']} has tag '{raw}', which isn't a dashboard category - left out")
            continue
        if a["operating"] is not None and a["operating"] != bool(cat and cat not in below) and abs(v) > 0.5:
            crossing.append(f"{a['gl']} {a['name']} (${v:,.0f} -> {cat or 'Excluded'})")
        if cat is None:
            continue
        if (cat in revenue) != a["income"]:  # e.g. rent concessions booked as a marketing expense -> revenue loss
            v = -v
        by_cat[cat] += v
        detail[cat].append({"gl": a["gl"], "name": a["name"], "values": {name: round(v)}})
    if untagged:
        warn(f"{path.name}: {len(untagged)} GL row(s) have no tag and are left out: " + ", ".join(untagged))
    if not units:
        warn(f"{name}: no unit count - add it under competitors in config.json for per-unit figures")
    col = finish_column(by_cat, units)
    col.update({"label": name, "group": "comp", "sameChart": t.get("sameChart", False),
                "sub": f"T12 {months[0].strftime('%b %y')}–{months[-1].strftime('%b %y')}"})
    set_source_noi(col, (t["noi"], "after debt service" if t.get("noiAfterDebt") else "statement"), "t12")
    if t["noi"] is not None and abs(col["values"]["NOI"] - t["noi"]) > 1:
        warn(f"{name}: Pro Forma NOI ${col['values']['NOI']:,.0f} vs. ${t['noi']:,.0f} on its own T12 - tags move "
             + ("; ".join(crossing) or "dollars") + " across the NOI line")
    return col, detail


def period_span(label):
    """Month span for a seller/competitor period label, in the Regent column style ('Oct 25–Sep 26'):
    '2021' / 'FY2023' -> Jan–Dec of that year; 'T12 (Feb-25)' / 'T12 Jul-25 / Jun-26' -> the 12 months ending then."""
    s = str(label)
    m = re.fullmatch(r"\s*(?:FY|CY)?\s*(20\d\d)(?:\s+Actual)?\s*", s, re.I)
    if m:
        y = m[1][2:]
        return f"Jan {y}–Dec {y}"
    ends = re.findall(r"([A-Za-z]{3})[-\s']?(\d{2})\b", s)
    if "t12" in s.lower() and ends:
        end = dt.datetime.strptime(f"{ends[-1][0].title()} {ends[-1][1]}", "%b %y").date()
        start = (end.replace(day=1) - dt.timedelta(days=330)).replace(day=1)
        return f"{start.strftime('%b %y')}–{end.strftime('%b %y')}"
    return None


def proforma_block(t12, rr):
    columns = []
    seller_detail, regent_rows, sources = {}, defaultdict(list), []

    # seller history
    seller_file = latest("02 - Property Financials/01 - Seller Financials", {".xlsx"})
    if seller_file:
        try:
            _, units, cols, vals = parse_uw_summary(seller_file)
            # config.json sellerFromYear: leave out seller years before it ('FY2017 Actual', 'T12 (Dec-24)' -> 2024)
            first = CONFIG.get("sellerFromYear")
            if first:
                def year_of(label):
                    m = re.search(r"(20\d\d)", label) or re.search(r"-(\d\d)\)?\s*$", label)
                    return (int(m[1]) if len(m[1]) == 4 else 2000 + int(m[1])) if m else None
                cols = [c for c in cols if (year_of(c["label"]) or first) >= first]
            for c in cols:
                col = finish_column(vals[c["label"]], units)
                col.update({"label": c["label"], "sub": period_span(c["label"]) or ("Seller" + (f", {c['sub']}" if c["sub"] else "")),
                            "group": "seller"})
                columns.append(col)
            for col in columns:
                set_source_noi(col, SUMMARY_NOI.get(seller_file.name, {}).get(col["label"]), "summary")
            try:
                seller_detail = parse_uw_mapping(seller_file, {c["label"]: c["label"] for c in cols})
                for col in columns:
                    check_detail(seller_detail, col, seller_file.name)
                if GL_MAP:
                    seller_detail, moves = gl_map.rebucket(seller_detail, SELLER_SOURCE, columns, LINE_KEYS, INCOME_KEYS,
                                                           finish_column)
                    if moves:
                        print(f"  GL Master Map: {len(moves)} seller GL(s) moved category: " + "; ".join(moves))  # expected: log only
                sources.append(("Seller", seller_detail, load_crosswalk("Crosswalk")))
            except (KeyError, StopIteration):
                warn(f"{seller_file.name}: no Mapping tab found - seller GL detail not shown")
        except Exception as e:  # keep the build going; surface the problem
            warn(f"Seller workbook {seller_file.name} could not be read ({e})")

    # Regent T12 + T3 annualized. Categories come from the T12's own Tags column; the GL Master Map
    # covers GLs on an untagged T12; a GL in neither gets a keyword guess (load_gl_map).
    untagged = [a for a in t12["accounts"] if not a["tag"]]
    regent_ok = t12["tagged"] or map_covers(t12)
    if not regent_ok:
        # nothing to group Regent GLs by (no Tags column, GLs not in the GL Master Map): leave the Regent columns out rather
        # than guessing categories from another property's chart of accounts
        warn(f"{t12['file']} has no Tags column - Regent T12 / T3A Pro Forma columns are left out until the T12 is tagged")
        untagged = []
    mapping = load_gl_map(untagged) if untagged else {}
    canon = gl_map.canon(LINE_KEYS)
    units = rr["property"]["units"]
    by_cat, by_cat_t3 = defaultdict(float), defaultdict(float)
    rr_missing = None
    monthly_gl, monthly_cat = {}, {}  # Regent monthly $ by GL and by category, for the page's period selectors
    for a in (t12["accounts"] if regent_ok else []):
        raw = a["tag"] or mapping[a["gl"]]
        # amortization is non-cash and always excluded, matching the seller workbook (note 7)
        if raw.lower() in EXCLUDED_TAGS or a["gl"].startswith("8200") or "amortization" in a["name"].lower():
            continue
        cat = canon.get(raw.lower())
        if cat is None:
            warn(f"{a['gl']} {a['name']}: tag '{raw}' isn't a dashboard category - left out of the Pro Forma")
            continue
        # the T12 shows expenses positive and income/losses signed, same as the seller template
        # run-rate column (D4): T3 income x 4, T12 expenses, so a lumpy month of expenses doesn't swing it
        n = RUN_RATE["income"] if cat in INCOME_KEYS else RUN_RATE["expenses"]
        # a GL from the expense sections tagged to an income row (e.g. 9007 Bad Debt Expense -> Bad Debt), or the
        # reverse, flips sign: expenses are positive in the T12, income and losses are signed
        if a["income"] != (cat in INCOME_KEYS):
            a = dict(a, values=[-x for x in a["values"]])
        t12v, t3v = sum(a["values"]), annualized(a["values"], f"T{n}")
        if is_missing(t3v):   # fewer closed months than the window: no run rate, never a partial one
            rr_missing, t3v = t3v.reason, 0.0
        by_cat[cat] += t12v
        by_cat_t3[cat] += t3v
        regent_rows[cat].append({"gl": a["gl"], "name": a["name"], "values": {REG_T12: round(t12v), REG_T3: round(t3v)}})
        monthly_gl[a["gl"]] = [round(x, 2) for x in a["values"]]
        monthly_cat[cat] = [x + y for x, y in zip(monthly_cat.get(cat, [0.0] * len(a["values"])), a["values"])]
    m = t12["months"]
    reg = finish_column(by_cat, units)
    reg.update({"label": REG_T12, "sub": f"{m[0].strftime('%b %y')}–{m[-1].strftime('%b %y')}", "group": "regent"})
    reg_t3 = finish_column(by_cat_t3, units)
    _rr = metrics.run_rate(monthly_cat, zero=set(CONFIG.get("runRateZero", {})) - {"_note"})
    if rr_missing or is_missing(_rr["noi"]):
        warn(f"{t12['file']}: no run-rate (T3A) column - {rr_missing or _rr['noi'].reason}")
    elif abs(reg_t3["values"]["NOI"] - _rr["noi"]) > 1:
        warn(f"Run-rate NOI ${reg_t3['values']['NOI']:,.0f} on the Pro Forma vs. ${_rr['noi']:,.0f} from "
             f"metrics.run_rate - a GL on a category outside the standard income / opex lists")
    win = lambda k: f"{m[-k].strftime('%b')}–{m[-1].strftime('%b %y')}"
    reg_t3.update({"label": REG_T3, "group": "regent", "periods": dict(RUN_RATE),
                   "sub": win(3) if RUN_RATE == {"income": 3, "expenses": 3}
                   else f"Inc T{RUN_RATE['income']} · Exp T{RUN_RATE['expenses']}"})
    if RUN_RATE == {"income": 3, "expenses": 3}:
        reg_t3.pop("periods")  # Salt Flats: unchanged output
    if regent_ok:
        columns += [reg] + ([] if rr_missing else [reg_t3])

    rm_noi = sum(t12["totals"].get("Net Operating Income", [0]))
    tie = round(reg["values"]["NOI"] - rm_noi, 2) if regent_ok else None
    if regent_ok and abs(tie) > 1:
        warn(f"Pro forma NOI differs from the T12's Net Operating Income by ${tie:,.0f} - a tag moves dollars across "
             f"the NOI line (check the Tags column in {t12['file']})")

    # competitors: either the seller-style *_Historical_Financials template (Summary + Mapping tabs, latest period)
    # or a raw T12 export with a Tags column
    comp_files = files_in("02 - Property Financials/03 - Competitor Financials", {".xlsx"})
    for f in comp_files:
        try:
            sheets = openpyxl.load_workbook(readable(f), read_only=True).sheetnames
            if "Summary" in sheets:
                name, cunits, cols, vals = parse_uw_summary(f)
                c = cols[-1]
                col = finish_column(vals[c["label"]], cunits)
                col.update({"label": name, "sub": c["label"], "group": "comp"})
                set_source_noi(col, SUMMARY_NOI.get(f.name, {}).get(c["label"]), "summary")
                if not cunits:
                    warn(f"{f.name}: no unit count on Summary sheet; per-unit figures unavailable")
                try:
                    detail = parse_uw_mapping(f, {c["label"]: name})
                    check_detail(detail, col, f.name)
                except (KeyError, StopIteration):
                    detail = {}
                    warn(f"{f.name}: no Mapping tab found - competitor GL detail not shown")
            else:
                col, detail = competitor_from_tagged_t12(f)
                check_detail(detail, col, f.name)
            same = col.pop("sameChart", False)
            if GL_MAP and not same:
                detail, moves = gl_map.rebucket(detail, col["label"], [col], LINE_KEYS, INCOME_KEYS, finish_column)
                if moves:
                    print(f"  GL Master Map: {len(moves)} {col['label']} GL(s) moved category: " + "; ".join(moves))  # expected: log only
            columns.append(col)
            xw = ({d["gl"]: (d["gl"], d["name"]) for rows_ in detail.values() for d in rows_} if same
                  else load_crosswalk(col["label"]))
            sources.append((col["label"], detail, xw))
        except Exception as e:
            warn(f"Competitor workbook {f.name} could not be read ({e})")

    tie_out_sources(columns)
    out = {
        "rows": [{"key": k, "label": l, "kind": kind} for k, l, kind in PF_ROWS],
        "columns": columns,
        "glDetail": assemble_detail(regent_rows, sources),
        "tieOut": {"rentManagerNOI": round(rm_noi), "variance": tie},
        "mapDiffs": gl_map.diffs() if GL_MAP else None,
        "sellerFile": seller_file.name if seller_file else None,
        "competitorFiles": [f.name for f in comp_files],
    }
    # best comp (shaded on the page) and the average of the other comps (Luke, 12/8/2026)
    # sister Regent properties used as comps stay on the page but out of the average (Luke, 12/8/2026)
    metrics.comp_average(out, CONFIG.get("bestComp"), CONFIG.get("sisterComps") or ())
    if not GL_MAP:
        warn("GL Master Map not found (Portfolio_Dashboard/mapping/gl_master_map.json) - categories come from the "
             "T12 Tags column")
    else:
        miss = gl_map.missing()
        if miss["regent"]:
            warn(f"GL Master Map: {len(miss['regent'])} GL(s) aren't in the map yet and keep their T12 tag - run "
                 "Portfolio_Dashboard/shared/am_core/gl_master.py and review them: " + ", ".join(miss["regent"].values()))
        if miss["source"]:
            warn(f"GL Master Map: {len(miss['source'])} seller / competitor account(s) aren't in the map yet and keep "
                 "their own tag: " + ", ".join(miss["source"]))
        if gl_map.uncarried():
            warn("GL Master Map: mapped to a category this Pro Forma has no row for, so the T12 tag is kept: "
                 + ", ".join(gl_map.uncarried().values()))
    if regent_ok:
        # monthly Regent $ so the page can re-cut each Regent column by income / expense period (T1/T3/T6/T12)
        out["regentMonthly"] = {"months": [mlabel(x) for x in m], "incomeKeys": sorted(INCOME_KEYS),
                                "byCat": {k: [round(x, 2) for x in v] for k, v in monthly_cat.items()},
                                "byGl": monthly_gl}
    return out


# ----------------------------------------------------------------------------- leasing funnel
def parse_lead_source(path):
    rows = sheet_rows(path)
    period = None
    for r in rows[:6]:
        m = re.search(r"(\d\d/\d\d/\d{4})\s*-\s*(\d\d/\d\d/\d{4})", str(r[0] or ""))
        if m:
            period = (to_date(m[1]), to_date(m[2]))
    hdr_i = next(i for i, r in enumerate(rows) if r[0] == "Lead Source" and "Volume" in r)
    hdr = [str(h or "").strip() for h in rows[hdr_i]]
    ci = {h: i for i, h in reversed(list(enumerate(hdr))) if h}
    srcs = []
    for r in rows[hdr_i + 1:]:
        name = str(r[0] or "").strip()
        if not name or name.lower().startswith("total"):
            continue
        # "IlsLeadSource-Zillow Rental Network-1675932407" -> "Zillow Rental Network"
        name = re.sub(r"-\d{5,}$", "", re.sub(r"^IlsLeadSource-", "", name))
        srcs.append({
            "name": name, "leads": num(r[ci["Volume"]]), "tours": num(r[ci["First Visit/Tour"]]),
            "apps": num(r[ci["Application Completed"]]), "leases": num(r[ci["Lease Completed"]]),
            "cost": num(r[ci["Cost"]]),
        })
    return period, srcs


def funnel_through(funnel):
    """First day of the leasing funnel's latest month (marketing spend is carried through it)."""
    ms = (funnel or {}).get("months") or []
    ds = [to_date(m.get("start")) for m in ms if m.get("start")]
    ds = [x for x in ds if x]
    return max(ds).replace(day=1) if ds else None


def accrue_marketing(out, channels, last_month, through, skip=()):
    """The GL runs about a month behind the leasing funnel. Carry the spend table through the funnel's latest month
    and, for a channel whose charge for a month hasn't posted, accrue its last billed amount (row['accrued'][ch] -
    replaced by the invoice once it posts). A channel with no charge in the GL's last two months is treated as ended;
    config "endedChannels" ({channel: last month YYYY-MM}) lists channels confirmed cancelled (never accrued)."""
    if not out:
        return out
    add_month = lambda d: dt.date(d.year + d.month // 12, d.month % 12 + 1, 1)
    d = add_month(dt.datetime.strptime(out[-1]["key"], "%Y-%m").date())
    while through and d <= through:
        out.append({"month": mlabel(d), "key": d.strftime("%Y-%m"), **{ch: 0.0 for ch in channels}})
        d = add_month(d)
    for r in out:
        r["complete"] = True   # every month is whole once missing charges are accrued
    gl_key = last_month.strftime("%Y-%m")
    gl_last = next((i for i, r in enumerate(out) if r["key"] == gl_key), len(out) - 1)
    ended_cfg = CONFIG.get("endedChannels") or {}
    accrued, ended = [], []
    for ch in channels:
        if ch in skip or ch in ended_cfg:
            continue
        billed = [i for i, r in enumerate(out) if r.get(ch)]
        if not billed:
            continue
        last = billed[-1]
        if gl_last - last >= 2:
            ended.append(f"{ch} (last charge {out[last]['month']})")
            continue
        amt = out[last][ch]
        for i in range(last + 1, len(out)):
            out[i][ch] = amt
            out[i].setdefault("accrued", {})[ch] = amt
            accrued.append(f"{ch} {out[i]['month']} ${amt:,.0f}")
    if accrued:
        warn("Marketing Spend: charge not posted yet - accrued at the last billed amount: " + ", ".join(accrued))
    if ended:
        warn("Marketing Spend: no charge in the GL's last two months - treated as ended, not accrued: " + ", ".join(ended))
    return out


def funnel_block():
    files = files_in("01 - Leasing/02 - Leasing Funnel Activity Log", {".xlsx"})
    months = []
    seen = set()
    for f in files:
        try:
            period, srcs = parse_lead_source(f)
        except StopIteration:
            warn(f"{f.name} isn't an {CONFIG['property'].get('system', 'Entrata')} Lead Source Attribution export "
                 f"(no 'Lead Source' / 'Volume' header) - left out of the leasing funnel")
            continue
        if not period:
            warn(f"{f.name}: no reporting period found")
            continue
        if period in seen:
            continue
        seen.add(period)
        a, b = period
        # a calendar month, or month-to-date (starts on the 1st, ends before month end)
        one_month = a.day == 1 and a.year == b.year and a.month == b.month
        month_end = (b.replace(day=28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1)
        if one_month:
            label = mlabel(a) + ("" if b >= month_end else " MTD")
        else:
            label = f"{a.month}/{a.day}–{b.month}/{b.day}/{str(b.year)[2:]}"
        months.append({
            "month": label, "start": fmt_date(a), "end": fmt_date(b), "monthly": one_month, "mtd": one_month and b < month_end,
            "sort": a, "leads": int(sum(s["leads"] for s in srcs)), "tours": int(sum(s["tours"] for s in srcs)),
            "apps": int(sum(s["apps"] for s in srcs)), "leases": int(sum(s["leases"] for s in srcs)),
            "sources": sorted(srcs, key=lambda s: -s["leads"]),
        })
    # config "funnelStart" (YYYY-MM): the first month shown
    if CONFIG.get("funnelStart"):
        fs = dt.datetime.strptime(CONFIG["funnelStart"], "%Y-%m").date()
        months = [m for m in months if m["sort"] >= fs]
    # once there are monthly exports, set aside multi-month summaries (they overlap the months)
    monthly = sorted((m for m in months if m["monthly"]), key=lambda m: m["sort"])
    use = monthly if len(monthly) >= 2 else months
    skipped = [m for m in months if m not in use]
    if skipped:
        warn("Leasing funnel uses the monthly Lead Source Attribution exports; set aside the multi-month export(s) "
             + ", ".join(f"{m['start']}–{m['end']}" for m in skipped))
    elif len(months) == 1 and not months[0]["monthly"]:
        warn("Leasing funnel is one multi-month Lead Source Attribution export; drop one export per month for a monthly funnel")
    for m in months:
        del m["sort"]
    return {"months": use, "targets": CONFIG["targets"]["funnel"], "files": [f.name for f in files]}


# ----------------------------------------------------------------------------- Entrata trade-out & retention reports
def report_period(rows):
    for r in rows[:8]:
        for v in r[:3]:
            m = re.search(r"(\d\d/\d\d/\d{4})\s*-\s*(\d\d/\d\d/\d{4})", str(v or ""))
            if m:
                return to_date(m[1]), to_date(m[2])
    return None, None


FP_UNIT_TYPE = {}  # floor plan -> Entrata unit type code (e.g. '0x1 - PICASSO 539' -> '0x1.539'), from the rent roll


def with_acq_rents(floorplans):
    acq = acq_rents()
    if acq:
        for f in floorplans:
            # acquisition rents keyed by floor plan name (Salt Flats) or by unit type code (iLuminate)
            f["acqRent"] = acq.get(f["type"], acq.get(FP_UNIT_TYPE.get(f["type"])))
            if f["acqRent"] and "sumAcq" not in f:
                f["sumAcq"] = f["acqRent"] * f["count"]
        missing = [f["type"] for f in floorplans if f["acqRent"] is None]
        if missing:
            warn(f"No acquisition rent for floor plan(s): {', '.join(missing)}")
    return floorplans


def acq_rents():
    """Acquisition underwriting rent by floor plan ('Unit Code' / 'Acq UW Rent' columns)."""
    f = latest("02 - Property Financials/02 - Regent Financials/ACQ Rents", {".xlsx"})
    if not f:
        return {}
    rows = sheet_rows(f)
    hi = next((i for i, r in enumerate(rows) if {"Unit Code", "Acq UW Rent"} <= {str(x or "").strip() for x in r}), None)
    if hi is None:
        warn(f"{f.name}: no 'Unit Code' / 'Acq UW Rent' header row - acquisition rents skipped")
        return {}
    h = [str(x or "").strip() for x in rows[hi]]
    code, rent = h.index("Unit Code"), h.index("Acq UW Rent")
    return {str(r[code]).strip(): num(r[rent]) for r in rows[hi + 1:] if r[code] and num(r[rent])}


MARKETING_CHANNELS = [("Apartments.com", ("apartments",)), ("Zillow", ("zillow",)), ("Apartment List", ("apartment list",)),
                      ("Google Ads", ("google",)), ("Meta", ("facebook", "meta ", "meta-", "instagram", "instargram"))]
SUBSCRIPTION_CHANNELS = ("Apartments.com", "Zillow", "Apartment List")
OPTIONAL_CHANNELS = ("Apartment List",)  # shown only when a property has invoices for it
RANGE_RE = re.compile(r"\d{1,2}/\d{1,2}/\d{4}\s*(?:-|to)\s*\d{1,2}/\d{1,2}/\d{4}", re.I)


def next_month(d):
    return dt.date(d.year + d.month // 12, d.month % 12 + 1, 1)


def rates_from_monthly_invoices(ch, lines, last_month):
    """Subscription billed as one flat invoice per month (no invoice dated to a part of a month): each month's rate is
    that month's invoice (transaction-date month). Lines dated to a range (proration credits / charges) are left
    out; a first invoice on a new tier that carries a small partial-month top-up (within 5% above a rate that then
    holds for two months) is shown at that rate; a month with no invoice between two invoiced months keeps the
    prior rate (e.g. paid through another property and moved over by journal entry)."""
    inv = defaultdict(float)
    for ln in lines:
        if ln["ch"] == ch and ln["amt"] > 0 and not RANGE_RE.search(ln["memo"]):
            inv[ln["date"].replace(day=1)] += ln["amt"]
    if not inv:
        return None
    start, end = min(inv), max(inv)
    seq, d = [], start
    while d <= end:
        seq.append(d)
        d = next_month(d)
    rates = {}
    for i, m in enumerate(seq):
        if m not in inv:
            rates[m] = rates[seq[i - 1]]
            warn(f"ILS spend: no {ch} invoice dated {mlabel(m)} - shown at the prior month's ${rates[m]:,.2f} "
                 f"(check for a payment through another property or a journal entry)")
            continue
        v = round(inv[m], 2)
        n1, n2 = (inv.get(seq[i + k]) if i + k < len(seq) else None for k in (1, 2))
        if n1 and n2 and abs(n1 - n2) < 0.01 and n1 < v <= n1 * 1.05:
            warn(f"ILS spend: {ch} {mlabel(m)} invoices total ${v:,.2f}, including ${v - n1:,.2f} of partial-month "
                 f"charges - shown at the ${n1:,.2f} monthly rate")
            v = round(n1, 2)
        rates[m] = v
    if end < last_month:
        gap = next_month(end) < last_month
        if gap:
            warn(f"ILS spend: no {ch} invoices after {mlabel(end)} - shown as $0 from {mlabel(next_month(end))} "
                 f"(subscription ended?)")
        else:  # only the open month is missing: not billed yet
            rates[last_month] = None
    history, prev = [], object()
    for m in seq:
        if rates[m] != prev:
            history.append({"from": mlabel(m), "rate": rates[m]})
            prev = rates[m]
    return {"start": start, "rate": rates[end], "rates": rates, "history": history, "end": end}


def marketing_block(through=None):
    """Monthly ILS / paid-ad spend from Entrata GL Details exports of Internet Advertising. Accrual journal entries
    (and their reversals) are ignored - only invoices count. Apartments.com and Zillow are shown at their monthly
    subscription rate (backed out of invoices that cover part or all of a single month) from the month service
    started; Google Ads and Meta are what was charged, by transaction-date month (promotional credits net in)."""
    files = files_in("01 - Leasing/01 - ILS Subscription Costs", {".xlsx"})
    if not files:
        return None
    period_re = re.compile(r"(\d{1,2}/\d{1,2}/\d{4})\s*-\s*(\d{1,2}/\d{1,2}/\d{4})")
    seen, lines, last_month = set(), [], None
    for f in files:
        rows = sheet_rows(f)
        hi = next((i for i, r in enumerate(rows) if "Memo/Note" in [str(x or "").strip() for x in r]), None)
        if hi is None:
            warn(f"{f.name} isn't an {CONFIG['property'].get('system', 'Entrata')} GL Details export (no 'Memo/Note' "
                 f"column) - left out of Marketing Spend")
            continue
        h = [str(x or "").strip() for x in rows[hi]]
        c = {k: h.index(k) for k in h if k}
        for r in rows[hi + 1:]:
            if not ACCT_RX.match(str(r[0] or "").strip()):
                continue
            pm = to_date(r[c["Post Month"]])
            if pm is None:  # 'Beginning Balance' line
                continue
            last_month = max(last_month or pm, pm)
            if "journal entry" in str(r[c["Transaction Type"]] or "").lower():
                continue
            key = (str(r[c["Reference"]]), str(r[c["Memo/Note"]]), r[c["Transaction Date"]], num(r[c["Debit"]]), num(r[c["Credit"]]))
            if key in seen:      # the same line in two overlapping exports
                continue
            seen.add(key)
            lines.append({"date": to_date(r[c["Transaction Date"]]), "ref": str(r[c["Reference"]] or ""),
                          "memo": str(r[c["Memo/Note"]] or ""), "vendor": str(r[c["Resident/Vendor"]] or ""),
                          "amt": num(r[c["Debit"]]) + num(r[c["Credit"]])})
    # credits (e.g. 'Promotional Credit') take the channel of the invoice they sit on
    ref_channel = {}
    for ln in lines:
        text = f"{ln['memo']} {ln['vendor']} ".lower()
        ln["ch"] = next((name for name, keys in MARKETING_CHANNELS if any(k in text for k in keys)), None)
        if ln["ch"]:
            ref_channel.setdefault(ln["ref"], ln["ch"])
    unassigned = defaultdict(list)
    for ln in lines:
        if not ln["ch"]:
            ln["ch"] = ref_channel.get(ln["ref"])
        if not ln["ch"]:
            unassigned[ln["vendor"]].append(ln)
    for vendor, ls in unassigned.items():  # one note per vendor
        if len(ls) == 1:
            warn(f"ILS spend: couldn't assign '{ls[0]['memo']}' ({vendor}, ${ls[0]['amt']:,.2f}) to a channel - left out")
        else:
            warn(f"ILS spend: {len(ls)} {vendor or 'unnamed vendor'} lines (${sum(x['amt'] for x in ls):,.2f}, e.g. "
                 f"'{ls[0]['memo']}') aren't an ILS, Google Ads or Meta charge - left out")

    # subscription rate and start date per ILS
    subs = {}
    for ch in SUBSCRIPTION_CHANNELS:
        best = None
        for ln in lines:
            m = period_re.search(ln["memo"]) if ln["ch"] == ch else None
            if not m:
                continue
            a, b = to_date(m[1]), to_date(m[2])
            start = subs.setdefault(ch, {"start": a})["start"]
            subs[ch]["start"] = min(start, a)
            if (a.year, a.month) == (b.year, b.month):
                dim = (dt.date(a.year + a.month // 12, a.month % 12 + 1, 1) - dt.timedelta(days=1)).day
                rate = round(ln["amt"] * dim / ((b - a).days + 1), 2)
                if not best or a > best[0]:
                    best = (a, rate)
        if ch in subs:
            if best:
                subs[ch]["rate"] = best[1]
            else:
                warn(f"ILS spend: no {ch} invoice covers a single month, so its monthly rate can't be backed out - left out")
                subs.pop(ch)
        elif any(ln["ch"] == ch for ln in lines):
            # no invoice dated to a period: billed one flat invoice per month (iLuminate's Apartments.com)
            by_month = rates_from_monthly_invoices(ch, lines, last_month)
            if by_month:
                subs[ch] = by_month
    if not subs and not lines:
        return None
    channels = [ch for ch, _ in MARKETING_CHANNELS
                if ch not in OPTIONAL_CHANNELS or any(ln["ch"] == ch for ln in lines)]

    first = min([s["start"].replace(day=1) for s in subs.values()] +
                [ln["date"].replace(day=1) for ln in lines if ln["ch"] and ln["ch"] not in SUBSCRIPTION_CHANNELS])
    months, d = [], first
    while d <= last_month:
        months.append(d)
        d = dt.date(d.year + d.month // 12, d.month % 12 + 1, 1)
    out = []
    for m in months:
        row = {"month": mlabel(m), "key": m.strftime("%Y-%m"), "complete": m < last_month}
        for ch in channels:
            if ch in subs and "rates" in subs[ch]:  # billed per month: that month's invoice
                row[ch] = subs[ch]["rates"].get(m, 0)
            elif ch in subs:
                row[ch] = subs[ch]["rate"] if m >= subs[ch]["start"].replace(day=1) else 0
            else:
                row[ch] = round(sum(ln["amt"] for ln in lines if ln["ch"] == ch and ln["date"].replace(day=1) == m), 2)
        out.append(row)
    # charges not posted yet (the GL runs about a month behind the funnel) are accrued at the last billed amount
    accrue_marketing(out, channels, last_month, through)
    sub_out = {}
    for ch, v in subs.items():
        sub_out[ch] = {"rate": v["rate"], "start": fmt_date(v["start"])}
        if "history" in v:
            sub_out[ch].update(history=v["history"], end=mlabel(v["end"]))
    return {"channels": channels, "subscriptionChannels": [ch for ch in SUBSCRIPTION_CHANNELS if ch in channels],
            "subscriptions": sub_out, "months": out, "files": [f.name for f in files], "glThrough": mlabel(last_month)}


def delinquency_from(rr_del, ar):
    """With an aged receivables report, delinquency = current residents' rent-sized balances over 30 days from it (the rent roll's
    balance column is kept for reference); without one, the rent roll's balances."""
    if not ar:
        return dict(rr_del, source="rent roll")
    gpr = rr_del["gpr"]
    c = ar["current"]
    r30 = ar.get("rent30") or {"units": c["units"], "total": c["total"], "min": None}
    return dict(rr_del, units=r30["units"], totalBalance=r30["total"],
                pctOfGPR=r30.get("pct", round(r30["total"] / gpr * 100, 2) if gpr else None), minBalance=r30["min"],
                allBalance=c["total"], allUnits=c["units"], allPct=round(c["total"] / gpr * 100, 2) if gpr else None,
                over30=c["over30"], over30Pct=round(c["over30"] / gpr * 100, 2) if gpr else None,
                formerBalance=ar["former"]["total"], formerUnits=ar["former"]["units"],
                rentRollBalance=rr_del["totalBalance"], source="aged receivables", asOf=ar["asOf"])


def receivables_block(snapshots, gpr_month):
    """Aged receivables - Yardi 'Aged Receivables' or Entrata 'Resident Aged Receivables': unpaid charges per resident
    by age (0-30 / 31-60 / 61-90 / over 90 days) plus prepayments. Current vs. former: Entrata's Lease Status column
    (Past / Applicant = former), else whether the resident is on the latest rent roll (Yardi resident codes).
    Delinquency = current residents' unpaid charges; a resident whose unpaid charges net to a credit owes nothing."""
    f = (latest("02 - Property Financials/02 - Regent Financials/Aged Receivables", {".xlsx"})
         or latest("02 - Property Financials/02 - Regent Financials/Delinquency", {".xlsx"}))
    if not f:
        return None
    rows = sheet_rows(f)
    # a report for another property (misfiled) is left out - the rent roll's balances are used instead
    check = globals().get("is_this_property")
    title = next((str(r[0]).strip() for r in rows[1:4] if r and r[0] and "receivable" not in str(r[0]).lower()), "")
    if check and title and not check(title):
        warn(f"{f.name} is an aged receivables report for '{title}', not {CONFIG['property']['name']} - left out; "
             f"delinquency is from the rent roll")
        return None
    norm_h = lambda v: re.sub(r"\s+days?$", "", re.sub(r"\s+", " ", str(v or "")).strip().lower())
    hi = next((i for i, r in enumerate(rows[:15]) if {"0-30", "31-60", "61-90"} <= {norm_h(v) for v in r}), None)
    if hi is None:
        warn(f"{f.name}: no 0-30 / 31-60 / 61-90 columns found - aged receivables not read")
        return None
    h = [norm_h(v) for v in rows[hi]]
    col = lambda *names: next((h.index(n) for n in names if n in h), None)
    c_unit = col("unit", "bldg-unit")
    c_res = col("resident", "resident id", "lease id")
    c_tot = col("total", "total unpaid charges", "unallocated charges / credits")
    c_status = col("lease status", "status")
    buckets = [col("0-30"), col("31-60"), col("61-90"), col("over 90", "90+", "91+")]
    c_pre = col("prepays", "prepayments", "pre-payments")
    as_of = None
    MON3 = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"]
    for r in rows[:hi]:
        t = " ".join(str(v or "") for v in r)
        m = re.search(r"month year\s*=\s*(\d{1,2})/(\d{4})", t, re.I) or re.fullmatch(r"\s*([A-Za-z]{3})[a-z]*\s+(\d{4})\s*", t)
        if m:
            mo = int(m[1]) if m[1].isdigit() else MON3.index(m[1][:3].lower()) + 1
            y = int(m[2])
            as_of = dt.date(y + mo // 12, mo % 12 + 1, 1) - dt.timedelta(days=1)
    named = date_from_name(f)
    # a mid-month (weekly) export is labelled by its post month ('Dec 2026'); the date in its file name is the as-of
    if as_of and named and named.replace(day=1) == as_of.replace(day=1) and named < as_of:
        as_of = named
    as_of = as_of or named
    latest_s = snapshots[-1]
    current_res = {u["res"] for u in latest_s["units"] if u.get("res")}
    if c_status is None and not current_res:
        warn(f"{f.name}: no Lease Status column and no resident codes on the rent roll - current vs. former can't be told apart")
    cur = {"units": 0, "total": 0.0, "b": [0.0] * 4}
    old = {"units": 0, "total": 0.0, "b": [0.0] * 4}
    prepays, top = 0.0, []
    for r in rows[hi + 1:]:
        res = str(r[c_res] or "").strip() if c_res is not None else ""
        unit = str(r[c_unit] or "").strip() if c_unit is not None else ""
        if not res or not unit:          # header continuation / property total rows
            continue
        b = [num(r[j]) if j is not None else 0.0 for j in buckets]
        tot = num(r[c_tot]) if c_tot is not None else sum(b)
        prepays += num(r[c_pre]) if c_pre is not None else 0.0
        if c_status is not None:
            is_cur = str(r[c_status] or "").strip().lower() not in ("past", "former", "applicant", "cancelled", "canceled")
        else:
            is_cur = res in current_res
        if tot <= 0.5:
            continue
        g = cur if is_cur else old
        g["units"] += 1
        g["total"] += tot
        g["b"] = [a + max(0.0, x) for a, x in zip(g["b"], b)]
        top.append({"unit": unit, "current": is_cur, "total": round(tot, 2),
                    "b": [round(x, 2) for x in b], "over30": round(sum(max(0.0, x) for x in b[1:]), 2)})
    if latest_s["asOf"] != as_of:
        warn(f"Aged receivables {f.name} is as of {fmt_date(as_of)}; the latest rent roll is {fmt_date(latest_s['asOf'])}"
             + ("" if c_status is not None else " - current vs. former residents are matched to that rent roll"))
    rnd = lambda g: {"units": g["units"], "total": round(g["total"]), "b": [round(x) for x in g["b"]],
                     "over30": round(sum(g["b"][1:]))}
    # delinquency (D6, metrics.delinquency): current residents' balances over 30 days that look like rent - at least
    # $500 (fees, utilities and partial-payment residue below it are left out), as a % of the month's GPR
    dq = metrics.delinquency(top, gpr_month)
    r30 = [t for t in top if t["current"] and t["over30"] >= dq["min"]]
    rent30 = {"units": dq["units"], "total": round(dq["total"]), "min": dq["min"], "pct": mval(dq["pct"], 2),
              "unitList": [t["unit"] for t in sorted(r30, key=lambda t: -t["over30"])]}
    top.sort(key=lambda x: -x["total"])
    return {"file": f.name, "asOf": fmt_date(as_of), "current": rnd(cur), "former": rnd(old), "rent30": rent30,
            "prepays": round(prepays), "gpr": round(gpr_month), "top": top[:12]}


def tradeouts_block():
    """Entrata 'Lease Trade-out' report: every lease signed with prior vs. current lease rent. Trade-out = change in
    lease rent over the prior lease on the same unit (new leases = 'Application'), rent-weighted."""
    f = latest("02 - Property Financials/02 - Regent Financials/Trade-Outs", {".xlsx"})
    if not f:
        return None
    rows = sheet_rows(f)
    start, end = report_period(rows)
    hi = next(i for i, r in enumerate(rows) if "Unit Type" in [str(x or "").strip() for x in r] and
              "Current Lease Type" in [str(x or "").strip() for x in r])
    h = [str(x or "").strip() for x in rows[hi]]
    c = {k: h.index(k) for k in h if k}
    leases = []
    for r in rows[hi + 1:]:
        if not r[c["Bldg-Unit"]]:
            continue
        lease = {"unit": str(r[c["Bldg-Unit"]]).strip(), "type": str(r[c["Current Lease Type"]] or "").strip(),
                 "date": to_date(r[c["Considered Rented On"]]),
                 "prior": num(r[c["Prior Lease Rent"]]), "current": num(r[c["Current Lease Rent"]])}
        # config.json tradeOutOverrides: a prior lease rent the report is missing (e.g. a lease from before takeover)
        ov = CONFIG.get("tradeOutOverrides", {}).get(lease["unit"])
        if ov and str(lease["date"]) == ov.get("rentedOn") and lease["prior"] <= 0 and ov.get("priorLeaseRent"):
            lease["prior"] = float(ov["priorLeaseRent"])
            warn(f"{f.name}: unit {lease['unit']} ({lease['type']}, rented {fmt_date(lease['date'])}) prior lease rent "
                 f"${lease['prior']:,.0f} from config.json tradeOutOverrides - {ov.get('note', '')}".rstrip(" -"))
        leases.append(lease)
    end = end or max(x["date"] for x in leases if x["date"])
    kinds = {"new": "Application", "renewal": "Renewal"}

    def change(group):   # metrics.trade_out: rent-weighted change vs. the prior lease, leases with both rents
        _t = metrics.trade_out(group)
        return None if is_missing(_t["pct"]) else r1(_t["pct"]), _t["n"], _t["signed"]

    out = {"file": f.name, "start": fmt_date(start) if start else None, "asOf": fmt_date(end),
           "periods": ["30 Days", "60 Days", "90 Days", "180 Days"], "monthly": [], "counts": dict(Counter(x["type"] for x in leases))}
    for key, t in kinds.items():
        pct, n, n_all = [], [], []
        for days in (30, 60, 90, 180):
            p, k, a = change([x for x in leases if x["type"] == t and x["date"] and 0 <= (end - x["date"]).days < days])
            pct.append(p); n.append(k); n_all.append(a)
        out[key] = {"pct": pct, "n": n, "signed": n_all}
        ytd = change([x for x in leases if x["type"] == t])
        out[key]["ytd"], out[key]["ytdN"], out[key]["ytdSigned"] = ytd
    months = sorted({(x["date"].year, x["date"].month) for x in leases if x["date"]})
    for y, m in months:
        row = {"month": mlabel(dt.date(y, m, 1))}
        for key, t in kinds.items():
            grp = [x for x in leases if x["type"] == t and x["date"] and (x["date"].year, x["date"].month) == (y, m)]
            p, k, a = change(grp)
            row[key], row[key + "N"], row[key + "Signed"] = p, k, a
            # rent sums behind the month's trade-out, so the page can total any range of months exactly
            ok = [x for x in grp if x["prior"] > 0 and x["current"] > 0]
            row[key + "Prior"], row[key + "Cur"] = round(sum(x["prior"] for x in ok), 2), round(sum(x["current"] for x in ok), 2)
        out["monthly"].append(row)
    missing = sum(1 for x in leases if x["type"] in kinds.values() and not (x["prior"] > 0 and x["current"] > 0))
    if missing:
        warn(f"{f.name}: {missing} new/renewal lease(s) have no prior or current lease rent and are left out of the trade-out averages")
    return out


def retention_block():
    """Entrata 'Resident Retention' report: by lease-expiration month, how expiring leases resolved.
    Retention = renewals (incl. renewal transfers / transfers) / expirations decided so far (renewals + notices to
    vacate + early move-outs). Month-to-month and pending leases are shown but not yet counted either way."""
    f = latest("02 - Property Financials/02 - Regent Financials/Retention", {".xlsx"})
    if not f:
        return None
    rows = sheet_rows(f)
    start, end = report_period(rows)
    hi = next(i for i, r in enumerate(rows) if "Expiring Leases" in [str(x or "").strip() for x in r])
    h = [str(x or "").strip() for x in rows[hi]]
    col = lambda name: h.index(name)
    months = []
    for r in rows[hi + 1:]:
        lab = str(r[col("Month")] or "").strip()
        if not lab or lab.lower().startswith("total"):
            continue
        get = lambda k: int(num(r[col(k)])) if k in h else 0
        mrow = {"month": mlabel(dt.datetime.strptime(lab, "%b %Y").date()), "expiring": get("Expiring Leases"),
                "early": get("Early Move-out"), "ntv": get("NTV"), "renewals": get("Renewals") + get("Renewal Transfers") + get("Transfers"),
                "mtm": get("MTM"), "pending": get("Pending")}
        decided = mrow["renewals"] + mrow["ntv"] + mrow["early"]
        mrow["decided"] = decided
        _r = metrics.retention([mrow])
        mrow["retentionPct"] = None if is_missing(_r["pct"]) else r1(_r["pct"])
        months.append(mrow)

    def roll(ms):
        _r = metrics.retention(ms)
        ren, dec = _r["renewals"], _r["decided"]
        return {"pct": None if is_missing(_r["pct"]) else r1(_r["pct"]), "renewals": ren, "decided": dec,
                "expiring": sum(m["expiring"] for m in ms), "mtm": sum(m["mtm"] for m in ms) + sum(m["pending"] for m in ms)}
    active = [m for m in months if m["expiring"]]
    # 30 / 60 / 90 / 180 days = the latest 1 / 2 / 3 / 6 expiration months in the report
    windows = {}
    for days, n in ((30, 1), (60, 2), (90, 3), (180, 6)):
        if len(months) < n:   # the report doesn't reach back that far: no window (n/a), not a partial one
            continue
        w = roll(months[-n:])
        w["months"] = f"{months[-n]['month']}" + (f" – {months[-1]['month']}" if n > 1 else "")
        windows[f"{days}-day"] = w
    # the chart starts at config "retentionChartStart" (YYYY-MM), if set
    cs = CONFIG.get("retentionChartStart")
    first = dt.datetime.strptime(cs, "%Y-%m").date() if cs else None
    chart = [m for m in months if m["expiring"] and (not first or dt.datetime.strptime(m["month"], "%b ’%y").date() >= first)]
    return {"file": f.name, "start": fmt_date(start) if start else None, "asOf": fmt_date(end) if end else None,
            "months": months, "chartMonths": chart, "last": active[-1]["month"] if active else None, "windows": windows}


# ----------------------------------------------------------------------------- HelloData comps
def market_block(t12_conc_pct):
    f = latest("03 - Market Data/01 - Lease Comps/Hellodata", {".csv"})
    if not f:
        warn("No HelloData export found")
        return {}
    try:
        df = pd.read_csv(readable(f))
    except PermissionError:
        raise locked(f)
    for c in ("Floorplan", "Unit"):
        df[c] = df[c].astype(str).str.replace(r'^="?|"$', "", regex=True)
    # HelloData lists some properties by website (e.g. www.iluminate290.com) - config.json helloDataRename
    df["Property Name"] = df["Property Name"].replace(CONFIG["property"].get("helloDataRename", {}))
    df["bed"] = df["Bedrooms"].map(bed_of_count)
    df["leased"] = df["Off Market Date"].notna()
    df = df[df["Last Effective Rent"].notna() & df["SF"].notna() & (df["SF"] > 0)]

    # Effective rent, checked against each property's own advertised special (config.json property.concessionSpecials).
    # HelloData's effective rent is the first pass. Where the website states weeks free, effective rent is recomputed as
    # asking x (1 - weeks / 52) on a 12-month lease, and overrides HelloData's figure on any listing where the two
    # differ by more than 1% of asking. askingIsNet: the listing's asking rent is already net of the special - left alone.
    eff_site = set()
    for name, sp in CONFIG["property"].get("concessionSpecials", {}).items():
        w, m = sp.get("weeks"), df["Property Name"] == name
        if w is None or sp.get("askingIsNet") or not m.any():
            continue
        asking = df.loc[m, "Last Asking Rent"].fillna(df.loc[m, "Last Effective Rent"])
        calc = (asking * (1 - w / 52)).round(0)
        off = (df.loc[m, "Last Effective Rent"] - calc).abs() > asking * 0.01
        if off.any():
            before = df.loc[m, "Last Effective Rent"].mean()
            df.loc[off[off].index, "Last Effective Rent"] = calc[off]
            df.loc[m, "Last Asking Rent"] = asking
            eff_site.add(name)
            warn(f"Market Comps: {name} effective rent recomputed from its website special ({w:g} weeks free): "
                 f"{int(off.sum())} of {int(m.sum())} listings, avg ${before:,.0f} -> ${df.loc[m, 'Last Effective Rent'].mean():,.0f}")
    subj = CONFIG["property"]["helloDataName"]
    if subj not in set(df["Property Name"]):
        warn(f"HelloData export has no rows for '{subj}' - check config.json helloDataName")

    comps = []
    for name, g in df.groupby("Property Name"):
        comps.append({
            "name": name, "subject": name == subj,
            "avgSf": round(g["SF"].mean()), "avgRent": round(g["Last Effective Rent"].mean()),
            "avgPsf": round(g["Last Effective Rent"].mean() / g["SF"].mean(), 2),
            "dom": round(g["Days on Market"].mean()) if g["Days on Market"].notna().any() else None,
            "leased": int(g["leased"].sum()), "active": int((~g["leased"]).sum()),
            "effSource": "website" if name in eff_site else "HelloData",
            "concPct": float(((g["Last Asking Rent"] - g["Last Effective Rent"]) / g["Last Asking Rent"]).clip(lower=0).mean() * 100),
        })
    comps.sort(key=lambda c: (not c["subject"], -c["avgRent"]))

    # config.json property.keyComps: the comps the Rent vs. Size chart gives their own color and shape (the rest
    # are "Other comps"). Matched to the export's names ignoring case; a name not in the export is warned about.
    names = {n.lower(): n for n in df["Property Name"].unique()}
    key_comps = []
    for k in CONFIG["property"].get("keyComps", []):
        if k.lower() in names:
            key_comps.append(names[k.lower()])
        else:
            warn(f"Market Comps: key comp '{k}' isn't in the HelloData export ({f.name}) - charted without it")

    subj_beds = [b for b in BED_ORDER if ((df["Property Name"] == subj) & (df["bed"] == b)).any()]
    by_bed, scatter = {}, {}
    for bed in subj_beds:
        s = df[(df["Property Name"] == subj) & (df["bed"] == bed)]
        c = df[(df["Property Name"] != subj) & (df["bed"] == bed)]
        by_bed[bed] = {
            "subject": {"avgSf": round(s["SF"].mean()), "avgRent": round(s["Last Effective Rent"].mean())},
            "compAvg": {"avgSf": round(c["SF"].mean()) if len(c) else None, "avgRent": round(c["Last Effective Rent"].mean()) if len(c) else None},
        }
        pts = []
        for (name, sf), g in df[df["bed"] == bed].groupby(["Property Name", "SF"]):
            pts.append({"name": name, "subject": name == subj, "avgSf": round(sf), "avgRent": round(g["Last Effective Rent"].mean()),
                        "active": int((~g["leased"]).sum()), "leased": int(g["leased"].sum())})
        scatter[bed] = pts

    comp_conc = [c["concPct"] for c in comps if not c["subject"] and c["concPct"] >= 0.5]
    for c in comps:
        c["concPct"] = r1(c["concPct"])

    # face (last asking) vs. effective rent by property: all units, then each bedroom type the subject has
    def rent_levels(frame):
        out = []
        for name, g in frame.groupby("Property Name"):
            face = g["Last Asking Rent"].fillna(g["Last Effective Rent"])
            out.append({"name": name, "subject": name == subj, "site": name in eff_site, "n": len(g), "avgSf": round(g["SF"].mean()),
                        "face": round(face.mean()), "eff": round(g["Last Effective Rent"].mean())})
        return sorted(out, key=lambda r: -r["eff"])
    rent_by = {"Property": rent_levels(df)}
    for bed in subj_beds:
        rent_by[bed] = rent_levels(df[df["bed"] == bed])
    return {
        "marketAsOf": fmt_date(date_from_name(f)), "marketFile": f.name,
        "marketComps": comps, "keyComps": key_comps, "marketByBed": by_bed, "marketByBedScatter": scatter, "rentLevels": rent_by,
        "concessions": {"subject": t12_conc_pct, "compAvg": r1(sum(comp_conc) / len(comp_conc)) if comp_conc else 0,
                        "compN": len(comp_conc)},
    }


# ----------------------------------------------------------------------------- main
def main():
    print(f"Reading {DATA_DIR}")
    if not DATA_DIR.exists():
        raise SystemExit(f"Data folder not found: {DATA_DIR}\nIs OneDrive synced? Check config.json -> dataFolder")

    t12_file = latest("02 - Property Financials/02 - Regent Financials/Operating Statement", {".xlsx"})
    if not t12_file:
        raise SystemExit("No T12 found in 02 - Property Financials/02 - Regent Financials/Operating Statement")
    print(f"  T12:        {t12_file.name}")
    t12 = carry_tags_forward(parse_t12(t12_file), t12_file)
    fin = financials_block(t12)

    # rent rolls may sit in month subfolders (Rent Roll/August/...)
    rr_files = files_in("02 - Property Financials/02 - Regent Financials/Rent Roll", {".xlsx"}, recursive=True)
    print(f"  Rent rolls: {', '.join(p.name for p in rr_files)}")
    snapshots = sorted(filter(None, (parse_rent_roll(p) for p in rr_files)), key=lambda s: s["asOf"])
    if not snapshots:
        raise SystemExit("No Rent Roll (Charge Code) exports found in 02 - Property Financials/02 - Regent Financials/Rent Roll")
    rr_files = [p for p in rr_files if p.name in {s["file"] for s in snapshots}]
    rr = rent_roll_blocks(snapshots, fin["gprLastMonth"])
    receivables = receivables_block(snapshots, fin["gprLastMonth"])

    print("  Leasing funnel / HelloData / seller & competitor financials")
    funnel = funnel_block()
    market = market_block(fin["concessionsT12"])
    pf = proforma_block(t12, rr)

    p = CONFIG["property"]
    data = {
        "generatedAt": dt.datetime.now().strftime("%-m/%-d/%Y %-I:%M %p") if sys.platform != "win32" else dt.datetime.now().strftime("%#m/%#d/%Y %#I:%M %p"),
        "meta": {
            "name": p["name"], "shortName": p.get("shortName", p["name"]), "location": p["location"],
            "assetLead": p["assetLead"], "regional": p.get("regional", ""), "pm": p["pm"],
            "pmCompany": p["pmCompany"], "leasing": p.get("leasing", ""),
            "system": p["system"], "benchmarkSource": CONFIG.get("benchmarkSource", ""),
            "rentRollAsOf": rr["rentRollAsOf"], "t12Range": fin["t12Range"],
            "marketAsOf": market.get("marketAsOf"),
        },
        "sources": {
            "t12": fin["t12File"], "rentRolls": rr["rentRollFiles"], "leadSource": funnel["files"],
            "market": market.get("marketFile"), "seller": pf["sellerFile"], "competitors": pf["competitorFiles"],
        },
        "commentary": CONFIG.get("commentary", {}),
        "targets": CONFIG["targets"],
        "property": rr["property"],
        "occupancy": rr["occupancy"],
        "delinquency": delinquency_from(rr["delinquency"], receivables),
        "receivables": receivables,
        "lossToLease": rr["lossToLease"],
        "noRentUnits": rr["noRentUnits"],
        "concessionsT3": fin["concessionsT3"],
        "financials": fin["financials"],
        "tradeOuts": rr["tradeOuts"],
        "leaseExpiration": rr["leaseExpiration"],
        "concessionBurnoff": concession_burnoff_block(rr.get("concessionBurnoff")),
        "monthToMonth": rr["monthToMonth"],
        "occupancyProjection": rr["projection"],
        "tradeOutReport": tradeouts_block(),
        "retentionReport": retention_block(),
        "viewStart": CONFIG.get("viewStart") or None,   # first month the Leasing tab shows by default (page has a month picker)
        "leasingFunnel": funnel,
        "marketingSpend": marketing_block(funnel_through(funnel)),
        "unitMix": rr["unitMix"],
        "floorplans": with_acq_rents(rr["floorplans"]),
        "marketComps": market.get("marketComps", []),
        # move-in specials as the comps' own websites state them, checked by hand (config.json property.concessionSpecials)
        "concessionSpecials": CONFIG["property"].get("concessionSpecials", {}),
        "keyComps": market.get("keyComps", []),
        "marketByBed": market.get("marketByBed", {}),
        "marketByBedScatter": market.get("marketByBedScatter", {}),
        "rentLevels": market.get("rentLevels", {}),
        "concessions": market.get("concessions", {"subject": fin["concessionsT12"], "compAvg": 0, "compN": 0}),
        "proforma": pf,
        "warnings": WARNINGS,
    }
    try:
        REVIEW_FILE.parent.mkdir(parents=True, exist_ok=True)
        mapping_files.write_review(REVIEW_FILE, data)
        print(f"  Mapping review: {REVIEW_FILE.name}")
    except PermissionError:
        warn(f"{REVIEW_FILE.name} is open in Excel - close it to get an updated copy on the next refresh")
    data["budget"] = budget.for_property(data, DATA_DIR, Path(__file__).resolve().parents[1], warn)
    data["debt"] = debt.for_property(data, DATA_DIR, CONFIG, warn)
    data["headline"] = headline.headline(data, ROOT)
    basis.annotate_property(data, warn)
    data["warnings"][:0] = freshness.stale_inputs(data)   # late files first in the Data notes
    OUT.parent.mkdir(exist_ok=True)
    OUT.write_text("/* Generated by scripts/build_data.py - do not edit by hand */\nwindow.DATA = "
                   + json.dumps(data, indent=1, default=str, ensure_ascii=False) + ";\n", encoding="utf-8")
    print(f"\nWrote {OUT.relative_to(ROOT)}")
    print(f"  Occupancy {rr['occupancy']['physicalOccPct']}%  |  Leased {rr['occupancy']['leasedPctAdjusted']}%  |  "
          f"T12 NOI margin {fin['financials']['noiMarginPct']}%  |  Loss to lease {rr['lossToLease']}%")
    if WARNINGS:
        print(f"\n{len(WARNINGS)} note(s) to review (also shown at the bottom of the dashboard).")
    for w in WARNINGS:
        if w.startswith(freshness.PREFIX):
            print("  ! " + w)


if __name__ == "__main__":
    main()
