#!/usr/bin/env python3
"""
ABQ-area flight weather history

Downloads archived airport reports (ABQ, Double Eagle, Belen) and Albuquerque
weather-balloon soundings from the Iowa Environmental Mesonet, finds the worst
conditions during every scheduled flight window, and writes one workbook.

    pip install xlsxwriter openpyxl tzdata
    python abq_flight_weather.py                     full history to yesterday
    python abq_flight_weather.py --backfill          one year at a time, newest first
    python abq_flight_weather.py --start 2025-01-01 --end 2025-03-31

Downloads are kept in data/ so later runs only fetch the current year.
"""
import argparse, bisect, csv, functools, gzip, hashlib, io, json, math, os, re, shutil, subprocess, sys, time
import urllib.error, urllib.parse, urllib.request
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from zoneinfo import ZoneInfo

# ------------------------------------------------------------------ SETTINGS
START = date(2011, 1, 1)            # first day of history
OUTPUT = "ABQ_flight_weather_history.xlsx"
OUTCOME_FILE = "outcomes.xlsx"      # a copy of the workbook with the Outcome column filled in
FINDINGS = "FINDINGS.md"
PROGRESS = "PROGRESS.md"
DASHBOARD = "dashboard.html"
SITE = Path("site")          # only used when PUBLISH_SITE is yes
CACHE = Path("data")

# Flight times and minimums below are SAMPLES. The real ones come from the FLIGHT_SETTINGS
# secret on GitHub, so they never appear in this public file. See the README.
# Weekday numbers: Monday=0 ... Friday=4
# "before" and "after" are extra minutes of weather to check around a flight (0 if left out).
SCHEDULE = {
    "Morning":   {"days": [0, 1, 2, 3, 4], "start": (9, 0), "end": (11, 0), "before": 0, "after": 0},
    "Afternoon": {"days": [0, 1, 2, 3, 4], "start": (13, 0), "end": (15, 0), "before": 0, "after": 0},
    "Night":     {"days": [0, 1, 2, 3], "minutes_after_sunset": 60, "hours": 2, "before": 0, "after": 0},
}
SKIP_FEDERAL_HOLIDAYS = True
# Other days with no flying, such as a winter break: ("12-21", "01-02") covers every year,
# ("2026-11-27", "2026-11-27") covers one date.
OTHER_DAYS_OFF = []
# An extra early morning flight is as long as the normal one and lands this long before the normal morning takeoff.
GO_GAP_MIN = 60
LOOKBACK_MIN = 15    # also use a report issued up to 15 min before the weather window starts

MIN_CEILING_FT, MIN_VIS_SM = 1000, 3    # sample: cancel when below either one
MIN_WHERE = "ABQ at takeoff"            # or "ABQ only" (whole flight) or "Any airport"
MIN_SITES = 1                           # airports that must be below them
COUNT_THUNDERSTORMS = True              # overhead only (METAR code TS); nearby storms (VCTS) are shown, not counted
SEVERE_GUST_KT = 50                     # counted as severe weather
PIREP_DEGREES = 0.75                    # pilot reports within about 45 nm of ABQ
PIREP_MAX_FT = 18000                    # sample: ignore pilot reports above this height (ft MSL)

# Turbulence estimate, from National Weather Service training rules of thumb:
# mountain-top wind 25-50 kt = moderate, above 50 = severe; surface wind above 30 = moderate, above 45 = severe.
# The surface severe cutoff is set lower than that, at 35 kt.
RIDGE_MOD_KT, RIDGE_SEV_KT, SFC_MOD_KT, SFC_SEV_KT = 25, 50, 30, 35
DUST_CODES = ("BLDU", "BLSA", "DU", "DS", "SS", "PO", "SA")

# Belen's identifier changed from E80 to BRG when the station was replaced.
SITES = {"ABQ": [("ABQ", 1900, 9999)], "AEG": [("AEG", 1900, 9999)],
         "Belen": [("E80", 1900, 2018), ("BRG", 2019, 9999)]}
SITE_POS = {"ABQ": (35.0419, -106.6155), "AEG": (35.1452, -106.7952), "Belen": (34.6452, -106.8337)}
RAOB = "KABQ"
LAT, LON, ABQ_ELEV_FT = 35.0419, -106.6155, 5315
TZ, UTC = ZoneInfo("America/Denver"), timezone.utc
IEM = "https://mesonet.agron.iastate.edu/cgi-bin/request/"
AFOS = "https://mesonet.agron.iastate.edu/cgi-bin/afos/retrieve.py?"

# Weather pattern: how close (nautical miles) a feature on the NOAA surface
# analysis must be to ABQ to count.
COLD_NM, FRONT_NM, TROUGH_NM, LOW_NM, HIGH_NM = 150, 100, 60, 160, 430
NO_CEILING = 99999
FIELDS = ("tmpf dwpf drct sknt gust alti vsby skyc1 skyc2 skyc3 skyc4 "
          "skyl1 skyl2 skyl3 skyl4 wxcodes peak_wind_gust peak_wind_time").split()
problems = []
tried = set()        # downloads already attempted in this run
refresh = False      # True = download closed years again too


# ------------------------------------------------------------------ DOWNLOAD
def get(url, must_start):
    """Polite download with retries. IEM asks for one request at a time."""
    err = None
    for attempt in range(6):
        if attempt:
            time.sleep(min(10 * 2 ** (attempt - 1), 120))
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "abq-flight-weather/1.0"})
            with urllib.request.urlopen(req, timeout=300) as r:
                text = r.read().decode("utf-8", "replace")
            if text.startswith("ERROR: Could not"):     # nothing archived for these dates
                return ""
            if must_start in text:
                time.sleep(1)
                return text
            err = "unexpected reply: " + text[:120].replace("\n", " ")
        except (urllib.error.URLError, TimeoutError, OSError) as e:
            err = str(e)
        print(f"    retrying ({err})", flush=True)
    raise RuntimeError(err)


def cached(name, year, fetch):
    """Return CSV text for one source-year; closed years are fetched only once."""
    CACHE.mkdir(exist_ok=True)
    path, logp = CACHE / f"{name}_{year}.csv.gz", CACHE / "fetched.json"
    log = json.loads(logp.read_text()) if logp.exists() else {}
    key = f"{name}_{year}"
    if key in tried or (path.exists() and not refresh and log.get(key, "") >= f"{year + 1}-01-03"):
        return gzip.decompress(path.read_bytes()).decode() if path.exists() else ""
    tried.add(key)
    print(f"  downloading {name} {year}", flush=True)
    try:
        text = fetch()
        if text.count("\n") < 2:
            raise RuntimeError("no reports returned")
    except RuntimeError as e:
        problems.append(f"{name} {year}: {e}")
        print(f"  WARNING {name} {year}: {e}", flush=True)
        return gzip.decompress(path.read_bytes()).decode() if path.exists() else ""
    path.write_bytes(gzip.compress(text.encode(), mtime=0))
    log[key] = datetime.now(UTC).date().isoformat()
    logp.write_text(json.dumps(log, indent=1, sort_keys=True))
    print(f"    saved {text.count(chr(10)) - 1:,} lines", flush=True)
    return text


def fetch_metar(stid, year):
    q = [("station", stid)] + [("data", f) for f in FIELDS] + [
        ("year1", year), ("month1", 1), ("day1", 1),
        ("year2", year + 1), ("month2", 1), ("day2", 2),
        ("tz", "Etc/UTC"), ("format", "onlycomma"), ("latlon", "no"), ("elev", "no"),
        ("missing", "M"), ("trace", "T"), ("direct", "no"),
        ("report_type", 3), ("report_type", 4)]
    return get(IEM + "asos.py?" + urllib.parse.urlencode(q), "station,valid")


def fetch_raob(year):
    """Quarterly requests, trimmed to levels below ~400 mb that carry data."""
    out = []
    for q in range(4):
        a = date(year, 3 * q + 1, 1)
        b = date(year + (q == 3), (3 * q + 3) % 12 + 1, 1)
        if a > datetime.now(UTC).date():
            break
        t = get(IEM + "raob.py?" + urllib.parse.urlencode(
            {"station": RAOB, "sts": f"{a}T00:00:00Z", "ets": f"{b}T00:00:00Z"}), "station,validUTC")
        lines = t.splitlines()
        if not out:
            out.append(lines[0])
        for ln in lines[1:]:
            f = ln.split(",")
            if len(f) > 8 and num(f[3]) and num(f[3]) >= 400 and (f[5] != "M" or f[8] != "M"):
                out.append(ln)
    return "\n".join(out) + "\n"


def fetch_fronts(year):
    """NOAA's coded surface analysis (highs, lows, fronts, troughs), every 3 hours.
    Keeps only features within about 800 nm of ABQ, one analysis per line."""
    keep = {}
    for q in range(4):
        a = date(year, 3 * q + 1, 1)
        b = date(year + (q == 3), (3 * q + 3) % 12 + 1, 1)
        if a > datetime.now(UTC).date():
            break
        text = get(AFOS + urllib.parse.urlencode(
            {"pil": "CODSUS", "ttaaii": "ASUS02", "sdate": f"{a}T00:00Z", "edate": f"{b}T06:00Z",
             "limit": 9999, "fmt": "text", "order": "asc"}), "CODSUS")
        for part in text.split("CODED SURFACE FRONTAL POSITIONS")[1:]:
            m = re.search(r"VALID\s+(?:AT\s+)?(\d\d)(\d\d)(\d\d)Z?(.*)", part, re.S)
            if not m:
                continue
            mo, dy, hr = (int(m[i]) for i in (1, 2, 3))
            y = year - 1 if mo == 12 and q == 0 else year + 1 if mo == 1 and q == 3 else year
            try:
                t = datetime(y, mo, dy, hr)
            except ValueError:
                continue
            if t.year == year:      # a corrected analysis replaces the earlier one
                keep[t] = parse_fronts(m[4])
    return "valid|features\n" + "".join(f"{t:%Y-%m-%d %H:%M}|{json.dumps(f)}\n" for t, f in sorted(keep.items()))


def fetch_pireps(year):
    q = {"sts": f"{year}-01-01T00:00:00Z", "ets": f"{year + 1}-01-01T00:00:00Z", "artcc": "_ALL", "filter": 1,
         "degrees": PIREP_DEGREES, "lat": LAT, "lon": LON, "fmt": "csv"}
    return get(IEM + "gis/pireps.py?" + urllib.parse.urlencode(q), "VALID,URGENT")


def load_pireps(years):
    """Pilot reports of turbulence or icing: (time, kind, rank, text)."""
    levels = [("Extreme", 4, r"EXTRM|EXTREME"), ("Severe", 3, r"SEV"), ("Moderate", 2, r"MOD|MDT"), ("Light", 1, r"LGT|LIGHT|TRACE|\bTRC?\b")]
    out = []
    for y in years:
        for r in csv.DictReader(io.StringIO(cached("PIREP", y, lambda: fetch_pireps(y)))):
            rpt = r.get("REPORT") or ""
            try:
                t = datetime.strptime(r["VALID"][:12], "%Y%m%d%H%M")
            except (TypeError, ValueError):
                continue
            alt = num(r.get("FL"))
            if alt is None:
                m = re.search(r"/FL\s*(\d{3})", rpt); alt = int(m[1]) * 100 if m else None
            if alt is not None and alt > PIREP_MAX_FT:
                continue
            for kind, col, tag in (("tb", "TURBULENCE", "TB"), ("ic", "ICING", "IC")):
                m = re.search(rf"/{tag}\s*([^/]*)", rpt)
                txt = (m[1] if m else r.get(col) or "").upper()
                if re.search(r"\bNEG|SMTH|SMOOTH|\bNIL\b", txt) and not re.search(r"MOD|SEV|EXTR", txt):
                    continue
                for name, rank, rx in levels:
                    if re.search(rx, txt):
                        if kind == "ic" and rank == 1 and re.search(r"TRACE|\bTRC?\b", txt) and not re.search(r"LGT|LIGHT", txt):
                            name, rank = "Trace", 0.5
                        ac = (r.get("AIRCRAFT") or "").strip()
                        out.append((t, kind, rank, name + (f", {ac}" if ac and ac not in ("None", "UNKN") else "") + (f" at {alt:,.0f} ft" if alt else "")))
                        break
    out.sort(key=lambda p: p[0])
    return [p[0] for p in out], out


def worst_pirep(data, kind, a, b):
    times, rows = data
    near = [p for p in rows[bisect.bisect_left(times, a - timedelta(hours=1)):bisect.bisect_right(times, b + timedelta(hours=1))] if p[1] == kind]
    return max(near, key=lambda p: p[2])[3] if near else ""


@functools.lru_cache(maxsize=None)
def load_warnings(first):
    """Severe thunderstorm and tornado warnings whose polygon covered an airport."""
    out = []
    for site, (la, lo) in SITE_POS.items():
        path = CACHE / f"WARN_{site}.json.gz"
        try:
            print(f"  downloading warnings {site}", flush=True)
            text = get("https://mesonet.agron.iastate.edu/json/sbw_by_point.py?" + urllib.parse.urlencode(
                {"lat": la, "lon": lo, "sdate": first.isoformat(), "edate": (datetime.now(UTC) + timedelta(days=1)).date().isoformat()}), '"sbws"')
            events = [[w["phenomena"], w["issue"], w["expire"]] for w in json.loads(text)["sbws"]
                      if w["phenomena"] in ("SV", "TO") and w["significance"] == "W"]
            CACHE.mkdir(exist_ok=True)
            path.write_bytes(gzip.compress(json.dumps(events).encode(), mtime=0))
        except (RuntimeError, ValueError, KeyError) as e:
            problems.append(f"Severe weather warnings {site}: {e}" + (" (used the last saved copy)" if path.exists() else ""))
            events = json.loads(gzip.decompress(path.read_bytes())) if path.exists() else []
        p = lambda x: datetime.fromisoformat(x.replace("Z", "+00:00")).astimezone(UTC).replace(tzinfo=None)
        out += [(p(b), p(c), "Tornado warning" if a == "TO" else "Severe thunderstorm warning", site) for a, b, c in events if b and c]
    return out


def storm(wx):
    """Overhead = TS at an airport. Nearby = only VCTS, in the vicinity."""
    codes = [c.lstrip("+-") for c in wx.split() if "TS" in c]
    return "Overhead" if any(not c.startswith("VC") for c in codes) else "Nearby" if codes else ""


def hazards(row, warns, pireps, ua, ub, wa, wb_):
    """Conditions the minimums refer to that are not a simple number in a report."""
    w = list(row["sites"].values())
    wx = " ".join(x["wx"] for x in w); gust = max([x["gust"] for x in w if x["gust"] is not None], default=0)
    sev = sorted({f"{n} ({s})" for a, b, n, s in warns if a < wb_ and b > wa}, reverse=True)
    if any(c.lstrip("+-") == "FC" for c in wx.split()):
        sev.append("Funnel cloud or tornado reported")
    if gust >= SEVERE_GUST_KT:
        sev.append(f"Gust {gust:.0f} kt")
    # Icing reaching the ground: freezing rain, drizzle or fog reported, or a balloon icing
    # layer starting within ~500 ft of the ground with a low ceiling and ABQ at or below freezing.
    base = row["snd"][1]["base"] if row["snd"] else None
    ceil = min([x["ceil"] for x in w if x["ceil"] is not None], default=NO_CEILING)
    temp = row["sites"]["ABQ"]["temp"]
    ice = any(c in wx for c in ("FZRA", "FZDZ", "FZFG")) or (
        base is not None and base <= ABQ_ELEV_FT + 600 and ceil <= 2000 and temp is not None and temp <= 32)
    dusty = max(x["dust"] for x in w)
    return {"est": turbulence_estimate(row), "dust": ("", "Likely", "Reported")[dusty], "ts": storm(wx), "ice": ice, "sev": ", ".join(sev),
            "tb": worst_pirep(pireps, "tb", ua, ub), "ic": worst_pirep(pireps, "ic", ua, ub)}


def parse_fronts(body):
    """[[kind, [[lat, lon], ...]], ...]. Points are coded LLLOOOO in tenths, lon west."""
    kinds = ("HIGHS", "LOWS", "COLD", "WARM", "STNRY", "OCFNT", "TROF")
    out, cur = [], None
    for tok in body.split("$$")[0].split():
        if tok in kinds:
            cur = [tok, []]; out.append(cur)
        elif cur and tok.isdigit() and len(tok) == 7:
            cur[1].append([int(tok[:3]) / 10, -int(tok[3:]) / 10])
    res = []
    for k, pts in out:
        if k in ("HIGHS", "LOWS"):
            pts = [p for p in pts if to_line([p])[0] < 800]
            if pts:
                res.append([k, pts])
        elif pts and to_line(pts)[0] < 800:
            res.append([k, pts])
    return res


# ------------------------------------------------------------------ DECODE
def to_line(pts):
    """Distance (nm) and bearing (deg) from ABQ to the nearest point of a line."""
    xy = [((lo - LON) * 60 * math.cos(math.radians((la + LAT) / 2)), (la - LAT) * 60) for la, lo in pts]
    best = min(xy, key=lambda p: math.hypot(*p))
    for (x0, y0), (x1, y1) in zip(xy, xy[1:]):
        dx, dy = x1 - x0, y1 - y0
        if dx or dy:
            f = max(0, min(1, -(x0 * dx + y0 * dy) / (dx * dx + dy * dy)))
            best = min(best, (x0 + f * dx, y0 + f * dy), key=lambda p: math.hypot(*p))
    return math.hypot(*best), math.degrees(math.atan2(best[0], best[1])) % 360


def compass(deg):
    return ["N", "NE", "E", "SE", "S", "SW", "W", "NW"][int((deg + 22.5) % 360 // 45)]


PATTERNS = ["Cold front", "Behind cold front", "Warm front", "Stationary front", "Occluded front",
            "Low pressure", "Surface trough", "High pressure", "No clear feature"]
FRONTS = {"COLD": "Cold front", "WARM": "Warm front", "STNRY": "Stationary front", "OCFNT": "Occluded front"}


def load_fronts(years):
    out = []
    for y in years:
        for ln in cached("FRONTS", y, lambda: fetch_fronts(y)).splitlines()[1:]:
            t, f = ln.split("|", 1)
            near = {}
            for k, pts in json.loads(f):
                for d in ([to_line([p]) for p in pts] if k in ("HIGHS", "LOWS") else [to_line(pts)]):
                    if k not in near or d < near[k]:
                        near[k] = d
            out.append((datetime.fromisoformat(t), near))
    out.sort(key=lambda x: x[0])
    return [o[0] for o in out], out


def pattern(maps, t):
    """(label, detail) from the analysis nearest the middle of the flight."""
    times, rows = maps
    i = bisect.bisect_left(times, t)
    now = min((rows[j] for j in (i - 1, i) if 0 <= j < len(rows)), key=lambda r: abs(r[0] - t), default=None)
    if not now or abs(now[0] - t) > timedelta(hours=4):
        return None
    f = now[1]
    say = lambda name, d: (name, f"{name}, over ABQ" if d[0] < 15 else f"{name}, {round(d[0], -1):.0f} nm {compass(d[1])}")
    # A cold front has passed if it was on the other side of ABQ in the last 12 hours.
    cold = f.get("COLD")
    if cold and 30 < cold[0] < 325:
        for tt, g in rows[bisect.bisect_left(times, now[0] - timedelta(hours=12)):bisect.bisect_left(times, now[0])]:
            c = g.get("COLD")
            if c and c[0] < 215 and abs((c[1] - cold[1] + 180) % 360 - 180) > 90:
                return "Behind cold front", f"Cold front passed, now {round(cold[0], -1):.0f} nm {compass(cold[1])}"
    near = [(f[k], k) for k in FRONTS if k in f and f[k][0] <= (COLD_NM if k == "COLD" else FRONT_NM)]
    if near:
        d, k = min(near)
        return say(FRONTS[k], d)
    lo, hi, tr = f.get("LOWS"), f.get("HIGHS"), f.get("TROF")
    if lo and lo[0] <= LOW_NM:
        return say("Low pressure", lo)
    if tr and tr[0] <= TROUGH_NM:
        return say("Surface trough", tr)
    if hi and hi[0] <= HIGH_NM and (not lo or hi[0] < lo[0]):
        return say("High pressure", hi)
    if lo and lo[0] <= HIGH_NM:
        return say("Low pressure", lo)
    return "No clear feature", "No front, trough, high or low close by"


def num(s):
    try:
        return float(s)
    except (TypeError, ValueError):
        return None


def ceiling(r):
    """Lowest BKN/OVC/VV layer. Layers are reported low to high, so a layer that
    is lower than the one before it is a typo (e.g. BKN044 OVC005) and is skipped."""
    prev, seen = -1, False
    for i in "1234":
        c, h = r["skyc" + i], num(r["skyl" + i])
        if c in ("M", "", None):
            continue
        seen = True
        if c in ("CLR", "SKC", "NSC", "NCD", "CAVOK"):
            continue
        if h is None:
            if c in ("BKN", "OVC", "VV"):
                return None
            continue
        if h < prev:
            continue
        prev = h
        if c in ("BKN", "OVC", "VV"):
            return h
    return NO_CEILING if seen else None


def load_metar(site, years):
    obs = []
    for stid, y0, y1 in SITES[site]:
        for y in years:
            if not y0 <= y <= y1:
                continue
            for r in csv.DictReader(io.StringIO(cached(stid, y, lambda: fetch_metar(stid, y)))):
                t = datetime.fromisoformat(r["valid"])
                if t.year != y:
                    continue
                wind, gust, vis = num(r["sknt"]), num(r["gust"]), num(r["vsby"])
                wind = wind if wind is not None and 0 <= wind <= 90 else None
                gust = gust if gust is not None and 0 <= gust <= 120 else None
                pk, pt = num(r["peak_wind_gust"]), None
                if pk is not None and pk <= 120 and r["peak_wind_time"] not in ("M", ""):
                    try:
                        pt = datetime.fromisoformat(r["peak_wind_time"])
                    except ValueError:
                        pass
                obs.append((t, ceiling(r), vis if vis is not None and vis >= 0 else None, wind, gust,
                            r["wxcodes"] if r["wxcodes"] not in ("M", "") else "",
                            num(r["tmpf"]), num(r["alti"]), pk if pt else None, pt, num(r["drct"]), num(r["dwpf"])))
    obs.sort(key=lambda o: o[0])
    return [o[0] for o in obs], obs


def dust(o):
    """2 = dust or sand reported. 1 = likely: haze or no code, under 7 SM, very dry air and 25+ kt."""
    codes = [re.sub(r"^[+-]?(VC)?", "", c) for c in o[5].split()]
    if any(c in DUST_CODES for c in codes):
        return 2
    windy = max(o[3] or 0, o[4] or 0) >= 25
    dry = o[6] is not None and o[11] is not None and o[6] - o[11] >= 30
    return int(windy and dry and o[2] is not None and o[2] < 7 and all(c == "HZ" for c in codes))


def at_takeoff(site_data, a):
    """The last report before takeoff (up to 75 min old), else the first within 15 min after."""
    times, obs = site_data
    i = bisect.bisect_right(times, a) - 1
    if i < 0 or a - times[i] > timedelta(minutes=75):
        i += 1
        if i >= len(times) or times[i] - a > timedelta(minutes=15):
            return None
    o = obs[i]
    local = o[0].replace(tzinfo=UTC).astimezone(TZ)
    return {"time": f"{local:%H:%M}", "dir": o[10], "wind": o[3], "gust": o[4], "vis": o[2], "ceil": o[1]}


def turbulence_estimate(row):
    """Possible severe or likely moderate turbulence from wind alone. Not an observation."""
    ridge = row["snd"][1]["w700"] if row["snd"] else None
    top = lambda k: max([x[k] for x in row["sites"].values() if x[k] is not None], default=0)
    if (ridge or 0) > RIDGE_SEV_KT or top("gust") > SFC_SEV_KT:
        return "Severe possible"
    if (ridge or 0) >= RIDGE_MOD_KT or top("wind") > SFC_MOD_KT:
        return "Moderate likely"
    return ""


def window(site_data, a, b):
    """Worst conditions reported between a and b (naive UTC)."""
    times, obs = site_data
    rows = obs[bisect.bisect_left(times, a - timedelta(minutes=LOOKBACK_MIN)):bisect.bisect_right(times, b)]
    col = lambda i: [o[i] for o in rows if o[i] is not None]
    # A peak wind is often reported after it happened: look one hour past landing too.
    peaks = [o[8] for o in obs[bisect.bisect_left(times, a):bisect.bisect_right(times, b + timedelta(hours=1))]
             if o[9] and a <= o[9] <= b]
    wx = []
    for o in rows:
        wx += [c for c in o[5].split() if c not in wx]
    winds, gusts = col(3), col(3) + col(4) + peaks
    da = []
    for o in rows:
        if o[6] is not None and o[7] is not None and 28 < o[7] < 32:
            pa = ABQ_ELEV_FT + (29.92 - o[7]) * 1000
            da.append(pa + 118.8 * ((o[6] - 32) / 1.8 - (15 - 1.98 * pa / 1000)))
    return {"dust": max((dust(o) for o in rows), default=0), "ceil": min(col(1), default=None), "vis": min(col(2), default=None),
            "wind": max(winds, default=None), "gust": max(gusts, default=None),
            "wx": " ".join(wx), "n": len(rows), "temp": max(col(6), default=None),
            "da": round(max(da), -1) if da else None}


def load_raob(years):
    snd = {}
    for y in years:
        for r in csv.DictReader(io.StringIO(cached("RAOB", y, lambda: fetch_raob(y)))):
            snd.setdefault(r["validUTC"], []).append(r)
    out = []
    for ts, rows in snd.items():
        p = analyse_sounding(rows)
        if p:
            out.append((datetime.fromisoformat(ts), p))
    out.sort(key=lambda x: x[0])
    return [o[0] for o in out], out


def analyse_sounding(rows):
    """Freezing level, lowest likely-icing layer, 700 mb (~10,000 ft) wind.
    Likely icing = 0 to -20 C with temperature/dewpoint within 3 C (cloud)."""
    prof, w700, up = {}, None, None
    for r in rows:
        h, t, d = num(r["height_m"]), num(r["tmpc"]), num(r["dwpc"])
        if num(r["pressure_mb"]) == 700:
            w700 = num(r["speed_kts"])
        if num(r["pressure_mb"]) == 500 and num(r["drct"]) is not None and num(r["speed_kts"]) is not None:
            up = f"{compass(num(r['drct']))} {num(r['speed_kts']):.0f} kt"
        if h is not None and t is not None and h > 1400:
            prof[h] = (t, d)
    hs = sorted(prof)
    if len(hs) < 5 or hs[-1] < 4000 or hs[0] > 1900:
        return None
    ft = lambda m: round(m * 3.28084, -2)
    fz = base = top = None
    done = False
    for h0, h1 in zip(hs, hs[1:]):
        (t0, d0), (t1, d1) = prof[h0], prof[h1]
        n = max(1, int((h1 - h0) / 30))
        for k in range(n):
            f = k / n
            h, t = h0 + f * (h1 - h0), t0 + f * (t1 - t0)
            if fz is None and t <= 0:
                fz = h
            wet = d0 is not None and d1 is not None and -20 <= t <= 0 and t - (d0 + f * (d1 - d0)) <= 3
            if wet and not done:
                base, top = (h if base is None else base), h
            elif base is not None:
                done = True
    if top is not None and top - base < 60:      # ignore paper-thin layers
        base = top = None
    return {"fz": ft(fz) if fz is not None else None, "base": ft(base) if base else None,
            "top": ft(top) if top else None, "w700": w700, "up": up}


def nearest_sounding(sdg, t):
    times, rows = sdg
    i = bisect.bisect_left(times, t)
    best = min((rows[j] for j in (i - 1, i) if 0 <= j < len(rows)),
               key=lambda r: abs(r[0] - t), default=None)
    return best if best and abs(best[0] - t) <= timedelta(hours=9) else None


# ------------------------------------------------------------------ SCHEDULE
def sunset(d):
    """Local sunset at ABQ (NOAA solar calculator equations)."""
    sin, cos, rad, deg = math.sin, math.cos, math.radians, math.degrees
    base = datetime(d.year, d.month, d.day, tzinfo=UTC)
    mins = 1440.0
    for _ in range(3):
        c = ((base - datetime(2000, 1, 1, 12, tzinfo=UTC)).total_seconds() / 86400 + mins / 1440) / 36525
        l0 = rad((280.46646 + 36000.76983 * c) % 360)
        m = rad(357.52911 + 35999.05029 * c)
        e = 0.016708634 - 0.000042037 * c
        ctr = (1.914602 - 0.004817 * c) * sin(m) + 0.019993 * sin(2 * m) + 0.000289 * sin(3 * m)
        lam = rad(deg(l0) + ctr - 0.00569)
        ob = rad(23.4392911 - 0.0130042 * c)
        dec = math.asin(sin(ob) * sin(lam))
        y = math.tan(ob / 2) ** 2
        eq = 4 * deg(y * sin(2 * l0) - 2 * e * sin(m) + 4 * e * y * sin(m) * cos(2 * l0)
                     - 0.5 * y * y * sin(4 * l0) - 1.25 * e * e * sin(2 * m))
        lat = rad(LAT)
        ha = deg(math.acos(cos(rad(90.833)) / (cos(lat) * cos(dec)) - math.tan(lat) * math.tan(dec)))
        mins = 720 - 4 * (LON - ha) - eq
    return (base + timedelta(minutes=mins)).astimezone(TZ)


@functools.lru_cache(maxsize=None)
def federal_holidays(y):
    """Observed dates: a Saturday holiday moves to Friday, a Sunday holiday to Monday."""
    nth = lambda m, wd, n: date(y, m, 1) + timedelta(days=(wd - date(y, m, 1).weekday()) % 7 + 7 * (n - 1))
    may = date(y, 5, 31)
    fixed = [date(y, 1, 1), date(y, 7, 4), date(y, 11, 11), date(y, 12, 25), date(y + 1, 1, 1)] + ([date(y, 6, 19)] if y >= 2021 else [])
    seen = {d - timedelta(days=1) if d.weekday() == 5 else d + timedelta(days=1) if d.weekday() == 6 else d for d in fixed}
    return {d for d in seen if d.year == y} | {nth(1, 0, 3), nth(2, 0, 3), may - timedelta(days=may.weekday()), nth(9, 0, 1), nth(10, 0, 2), nth(11, 3, 4)}


def day_off(d):
    if SKIP_FEDERAL_HOLIDAYS and d in federal_holidays(d.year):
        return True
    for a, b in OTHER_DAYS_OFF:
        k = d.isoformat() if len(a) == 10 else f"{d:%m-%d}"
        if (a <= k <= b) if a <= b else (k >= a or k <= b):
            return True
    return False


def pad(name):
    return SCHEDULE[name].get("before", 0), SCHEDULE[name].get("after", 0)


def window_text():
    """Plain description of the weather window for each flight."""
    extra = [f"{n} flights also include the {pad(n)[0]} minutes before takeoff and {pad(n)[1]} minutes after landing." for n in FL if any(pad(n))]
    return f"Reports from takeoff through landing, plus any issued up to {LOOKBACK_MIN} minutes before that window." + (" " + " ".join(extra) if extra else "")


def schedule_text():
    t = lambda x: f"{x[0]:02d}{x[1]:02d}"
    n = SCHEDULE["Night"]
    return (", ".join(f"{k} {t(SCHEDULE[k]['start'])}-{t(SCHEDULE[k]['end'])}" for k in ("Morning", "Afternoon")) + ", Monday to Friday. Night Monday to Thursday, "
            f"taking off at the first :00 or :30 that is at least {n['minutes_after_sunset']} minutes after sunset, for {n['hours']:g} hours. Local time. "
            "Federal holidays are left out. These are scheduled windows, so some, such as Fridays, may never have been planned.")


def apply_settings(text):
    """Read the FLIGHT_SETTINGS secret: one "name = value" per line."""
    global MIN_CEILING_FT, MIN_VIS_SM, PIREP_MAX_FT
    got = {}
    for line in text.splitlines():
        line = line.split("#")[0].strip()
        if line:
            k, eq, v = line.partition("=")
            got[re.sub(r"[ _]+", " ", k.strip().lower())] = v.strip()
    def read(name, pattern, make):
        m = re.fullmatch(pattern, got.pop(name, ""))
        if not m:
            sys.exit(f'FLIGHT_SETTINGS: the line "{name}" is missing or not written like the example in the README. Nothing was published.')
        return make(*m.groups())
    clock, n = r"(\d{1,2}):(\d\d)", r"(\d+(?:\.\d+)?)"
    for f in ("Morning", "Afternoon"):
        a = read(f.lower(), rf"{clock}\s*(?:-|to)\s*{clock}", lambda *x: [int(v) for v in x])
        if a[0] > 23 or a[2] > 23 or a[1] > 59 or a[3] > 59 or a[:2] >= a[2:]:
            sys.exit(f'FLIGHT_SETTINGS: the "{f.lower()}" times do not make sense. Nothing was published.')
        SCHEDULE[f].update(start=tuple(a[:2]), end=tuple(a[2:]))
    SCHEDULE["Night"].update(minutes_after_sunset=read("night minutes after sunset", r"(\d+)", int), hours=read("night hours", n, float))
    for f in FL:
        b, c = read(f"{f.lower()} extra minutes", r"(\d+)\s*,\s*(\d+)", lambda x, y: (int(x), int(y)))
        SCHEDULE[f].update(before=b, after=c)
    MIN_CEILING_FT, MIN_VIS_SM = read("ceiling", r"(\d+)", int), read("visibility", n, lambda v: int(float(v)) if float(v).is_integer() else float(v))
    PIREP_MAX_FT = read("highest altitude", r"(\d+)", int)
    if got:
        sys.exit(f"FLIGHT_SETTINGS: did not recognize {len(got)} line(s). Compare it with the example in the README. Nothing was published.")


def flights(start, end):
    d = start
    while d <= end:
        for name, s in SCHEDULE.items():
            if d.weekday() not in s["days"] or day_off(d):
                continue
            if "start" in s:
                a = datetime(d.year, d.month, d.day, *s["start"], tzinfo=TZ)
                b = datetime(d.year, d.month, d.day, *s["end"], tzinfo=TZ)
            else:   # first :00 or :30 at least 30 min after sunset
                t = sunset(d) + timedelta(minutes=s["minutes_after_sunset"])
                a = t.replace(minute=0, second=0, microsecond=0)
                while a < t:
                    a += timedelta(minutes=30)
                b = a + timedelta(hours=s["hours"])
            yield d, name, a, b
        d += timedelta(days=1)


def morning_goes():
    """Minutes after midnight for the extra early flight and the normal morning flight: [(start, end), (start, end)]."""
    a, b = (SCHEDULE["Morning"][k][0] * 60 + SCHEDULE["Morning"][k][1] for k in ("start", "end"))
    land = a - GO_GAP_MIN
    first = land - (b - a)
    return [(first, land), (a, b)] if first >= 0 else []


def build_rows(start, end):
    years = range(start.year, end.year + 1)
    ob_years = range(start.year, end.year + 1 + (end.month == 12 and end.day == 31))
    ob_years = [y for y in ob_years if y <= datetime.now(UTC).year]
    print("Airport reports"); data = {s: load_metar(s, ob_years) for s in SITES}
    print("Weather-balloon soundings"); sdg = load_raob(ob_years)
    print("Surface analyses (fronts, highs, lows)"); maps = load_fronts(ob_years)
    print("Pilot reports"); pireps = load_pireps(ob_years)
    print("Severe weather warnings"); warns = load_warnings(min(START, start))
    def flight(d, name, a, b):
        ua, ub = (x.astimezone(UTC).replace(tzinfo=None) for x in (a, b))
        before, after = pad(name)
        wa, wb_ = ua - timedelta(minutes=before), ub + timedelta(minutes=after)
        q = {"date": d, "flight": name, "a": a, "b": b, "mid": ua + (ub - ua) / 2, "sites": {s: window(data[s], wa, wb_) for s in SITES},
             "snd": nearest_sounding(sdg, ua), "tk": at_takeoff(data["ABQ"], ua)}
        q["hz"] = hazards(q, warns, pireps, ua, ub, wa, wb_)
        return q
    rows, goes = [], morning_goes()
    for d, name, a, b in flights(start, end):
        q = flight(d, name, a, b)
        q["pat"] = pattern(maps, q["mid"])
        if name == "Morning":       # the extra early flight and the normal one, for the lineup comparison
            t = lambda m: datetime(d.year, d.month, d.day, m // 60, m % 60, tzinfo=TZ)
            q["goes"] = [flight(d, name, t(x), t(y)) for x, y in goes]
        rows.append(q)
    return rows


# ------------------------------------------------------------------ WORKBOOK
FZ_CODES = ["FZRA", "FZDZ", "PL", "GR"]
MONTHS = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split()
FL = list(SCHEDULE)
OUTCOMES = ["Flew", "Weather cancel", "Other cancel"]


def category(ceil, vis):
    """Standard flight category from the worst ceiling and visibility."""
    if ceil is None and vis is None:
        return ""
    c, v = NO_CEILING if ceil is None else ceil, 99 if vis is None else vis
    return "LIFR" if c < 500 or v < 1 else "IFR" if c < 1000 or v < 3 else "MVFR" if c <= 3000 or v <= 5 else "VFR"


def load_outcomes(rows, path=OUTCOME_FILE):
    """Read filled-in outcomes and attach them to the matching flights."""
    got = {}
    if Path(path).exists():
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb["Flights"] if "Flights" in wb.sheetnames else wb.worksheets[0]
        it = ws.iter_rows(values_only=True)
        head = [str(h or "").strip().lower() for h in next(it, [])]
        try:
            cd, cf = head.index("date"), head.index("flight")
            co = next(i for i, h in enumerate(head) if h.startswith("outcome"))
        except (ValueError, StopIteration):
            sys.exit(f"{path} needs the columns Date, Flight and Outcome in its first row.")
        names, bad = {o.lower(): o for o in OUTCOMES}, set()
        for r in it:
            v = str(r[co] or "").strip() if len(r) > max(cd, cf, co) else ""
            if not v:
                continue
            if v.lower() not in names:
                bad.add(v); continue
            d = r[cd]
            try:
                d = d.date() if isinstance(d, datetime) else date.fromisoformat(str(d)[:10])
            except ValueError:
                continue
            got[d, str(r[cf]).strip().lower()] = names[v.lower()]
        if bad:
            problems.append(f"{path}: ignored outcomes not in the list: {', '.join(sorted(bad)[:5])}")
    for q in rows:
        q["out"] = got.get((q["date"], q["flight"].lower()), "")
    n = sum(bool(q["out"]) for q in rows)
    print(f"Outcomes matched: {n:,}")


# name, key, direction, table cutoffs, search grid, number format
MEASURES = [
    ("Highest gust above (kt)", "gust", ">", [20, 25, 30, 35, 40, 45, 50], range(5, 91), "{:.0f} kt"),
    ("Highest wind above (kt)", "wind", ">", [15, 20, 25, 30, 35], range(5, 71), "{:.0f} kt"),
    ("Lowest ceiling below (ft)", "ceil", "<", [500, 1000, 1500, 2000, 3000, 5000], range(200, 12100, 100), "{:,.0f} ft"),
    ("Lowest visibility below (SM)", "vis", "<", [1, 2, 3, 5, 7], [.25, .5, .75, 1, 1.5, 2, 2.5, 3, 4, 5, 6, 7, 8, 9, 10], "{:g} SM"),
]
MIN_EACH = 20       # weather cancels and flown flights needed before suggesting a cutoff


def suggest_cutoffs(rows):
    """For each measure, the cutoff that best separates weather cancels from flown
    flights: the largest gap between cancels caught and flown flights wrongly flagged."""
    res = []
    for when, test in (("Day", lambda q: q["flight"] != "Night"), ("Night", lambda q: q["flight"] == "Night")):
        for name, key, op, _, grid, fmt in MEASURES:
            get_ = lambda o: [q["worst"][key] for q in rows if test(q) and q["out"] == o and q["worst"][key] is not None]
            bad, good = get_("Weather cancel"), get_("Flew")
            if len(bad) < MIN_EACH or len(good) < MIN_EACH:
                continue
            best = None
            for c in (grid if op == ">" else reversed(list(grid))):
                hit = sum(v > c if op == ">" else v < c for v in bad) / len(bad)
                fa = sum(v > c if op == ">" else v < c for v in good) / len(good)
                if best is None or hit - fa > best[1] - best[2] + 1e-9:
                    best = (c, hit, fa)
            gap = best[1] - best[2]
            res.append({"when": when, "name": name, "cut": best[0], "text": fmt.format(best[0]), "hit": best[1], "fa": best[2],
                        "n": len(bad), "m": len(good), "fit": "Strong" if gap >= .5 else "Some" if gap >= .25 else "Weak"})
    return res


def hazard_patterns(rows):
    """When and under which weather pattern each hazard is most common."""
    ok = [q for q in rows if q["worst"]["cat"]]
    tests = [("Below minimums", None), ("Gusts above 35 kt", lambda w: w["gust"] is not None and w["gust"] > 35),
             ("Ceiling below 1,000 ft or visibility below 3 SM", lambda w: w["cat"] in ("IFR", "LIFR")),
             ("Ceiling 3,000 ft or lower, or visibility 5 SM or less", lambda w: w["cat"] != "VFR"),
             ("Thunderstorm reported", lambda w: "TS" in w["wx"]),
             ("Freezing rain, ice pellets or hail", lambda w: any(c in w["wx"] for c in FZ_CODES)),
             ("Blowing dust, reported or likely", "dust"), ("Severe turbulence possible, estimated from wind", "est")]
    out = []
    for name, tw in tests:
        t = ((lambda q: q["bm"] == "Yes") if tw is None else (lambda q: bool(q["hz"]["dust"])) if tw == "dust"
             else (lambda q: q["hz"]["est"].startswith("Severe")) if tw == "est" else (lambda q: tw(q["worst"])))
        def top(groupkey, n, least):
            g = {}
            for q in ok:
                k = groupkey(q)
                if k:
                    g.setdefault(k, []).append(t(q))
            r = sorted(((sum(v) / len(v), k) for k, v in g.items() if len(v) >= least), reverse=True)
            return ", ".join(f"{k} ({p:.1%})" for p, k in r[:n] if p > 0) or "None"
        rate = sum(t(q) for q in ok) / len(ok) if ok else 0
        out.append((name, rate, top(lambda q: f"{MONTHS[q['date'].month - 1]} {q['flight'].lower()}", 3, 20),
                    top(lambda q: q["pat"] and q["pat"][0], 2, 50)))
    return out


def streak_findings(rows):
    """How often one bad day is followed by another."""
    days = {}
    for q in rows:
        if q["bm"]:
            days[q["date"]] = days.get(q["date"], False) or q["bm"] == "Yes"
    nxt = [days[d + timedelta(days=1)] for d, b in days.items() if b and d + timedelta(days=1) in days]
    if not nxt:
        return []
    runs, cur, best = {}, [], []
    for d in sorted(days) + [None]:
        if d and days[d]:
            cur.append(d)
        elif cur:
            runs[min(len(cur), 4)] = runs.get(min(len(cur), 4), 0) + 1
            best = max(best, cur, key=len); cur = []
    return ["", "## Bad-weather streaks", "", f"A bad day has at least one flight below minimums. That is {sum(days.values()) / len(days):.1%} of flying days. "
            f"After a bad day, the next day was also bad {sum(nxt) / len(nxt):.0%} of the time ({len(nxt)} cases).", "",
            "Streaks of flying days in a row: " + ", ".join(f"{k}{'+' if k == 4 else ''} day{'s' if k > 1 else ''} = {runs[k]}" for k in sorted(runs))
            + f". Longest: {len(best)}, from {best[0]} to {best[-1]}."]


def turbulence_findings(rows):
    """Compare the wind-based estimate with pilot reports."""
    out = ["", "## Turbulence estimate compared with pilot reports", "", "| Estimate from wind | Flights | With a severe report | With a moderate or worse report |", "|---|---|---|---|"]
    for lvl in ("Severe possible", "Moderate likely", ""):
        k = [q["hz"]["tb"] for q in rows if q["hz"]["est"] == lvl]
        if k:
            sv = sum(t.startswith(("Severe", "Extreme")) for t in k); md = sv + sum(t.startswith("Moderate") for t in k)
            out.append(f"| {lvl or 'Neither'} | {len(k):,} | {sv / len(k):.1%} | {md / len(k):.1%} |")
    return out + ["", "If the estimate is useful, the shares should rise from the bottom row to the top. Most flights have no pilot report, so these shares are low even in rough air."]


def write_findings(rows, path, start, end):
    """Plain-language review that GitHub shows as a page."""
    n = sum(q["out"] in ("Weather cancel", "Flew") for q in rows)
    L_ = ["# What the data shows", "", f"{len(rows):,} scheduled flights, {start:%b} {start.day}, {start.year} to {end:%b} {end.day}, {end.year}. "
          "Each uses the worst report from ABQ, Double Eagle and Belen. Rebuilt on every run.", "",
          "## When each hazard is most common", "", "| Hazard | All flights | Worst months and flights | Worst weather patterns |", "|---|---|---|---|"]
    L_ += [f"| {a} | {b:.1%} | {c} | {d} |" for a, b, c, d in hazard_patterns(rows)]
    yes = [q for q in rows if q["bm"] == "Yes"]
    L_ += ["", "## Flights below minimums", "", f"Minimums used: ceiling below {MIN_CEILING_FT} ft, visibility below {MIN_VIS_SM} SM (judged at: {MIN_WHERE}), icing to the ground, "
           f"severe weather, severe turbulence reported{", or a thunderstorm overhead at an airport" if COUNT_THUNDERSTORMS else ""}. {len(yes):,} flights were below. Turbulence is undercounted because few pilots file reports.", "",
           "| Month | " + " | ".join(FL) + " |", "|---|" + "---|" * len(FL)]
    for m in range(1, 13):
        cell = []
        for f in FL:
            k = [q["bm"] == "Yes" for q in rows if q["bm"] and q["flight"] == f and q["date"].month == m]
            cell.append(f"{sum(k) / len(k):.1%}" if k else "")
        L_.append(f"| {MONTHS[m - 1]} | " + " | ".join(cell) + " |")
    L_ += ["", "Reasons: " + ", ".join(f"{r_} {sum(r_ in q['why'] for q in rows):,}" for r_ in ("Ceiling/visibility", "Icing", "Severe weather", "Turbulence", "Thunderstorm")) + ". A flight can have more than one."]
    for o, txt in (("Weather cancel", "actual weather cancels"), ("Flew", "flown flights")):
        k = [q["bm"] == "Yes" for q in rows if q["out"] == o and q["bm"]]
        if k:
            L_ += ["", f"Of {len(k):,} {txt}, {sum(k) / len(k):.0%} were below these minimums."]
    L_ += streak_findings(rows) + turbulence_findings(rows)
    L_ += ["", "## How many flights each cutoff would affect", ""]
    for name, key, op, cuts, _, fmt in MEASURES:
        v = [q["worst"][key] for q in rows if q["worst"][key] is not None]
        if v:
            L_.append(f"- **{name}:** " + ", ".join(f"{fmt.format(c)} = {sum(x > c if op == '>' else x < c for x in v) / len(v):.1%}" for c in cuts))
    L_ += ["", "## Suggested cutoffs from actual cancels", ""]
    sug = suggest_cutoffs(rows)
    if sug:
        L_ += ["| Flights | Measure | Suggested cutoff | Weather cancels caught | Flown flights wrongly flagged | Fit |", "|---|---|---|---|---|---|"]
        L_ += [f"| {x['when']} | {x['name']} | {x['text']} | {x['hit']:.0%} of {x['n']} | {x['fa']:.0%} of {x['m']} | {x['fit']} |" for x in sug]
        L_ += ["", "Each measure is judged by itself. These describe past decisions. They are not a replacement for published minimums."]
    else:
        L_ += [f"Not available yet. This needs at least {MIN_EACH} weather cancels and {MIN_EACH} flown flights, for day or night, in `{OUTCOME_FILE}`. "
               f"Flown flights and weather cancels entered so far: {n:,}."]
    if problems:
        L_ += ["", "## Problems in this run", ""] + [f"- {p}" for p in problems]
    Path(path).write_text("\n".join(L_) + "\n", encoding="utf-8")


def low_cv(x):
    """Ceiling or visibility below minimums in one report or set of reports."""
    return bool(x) and ((x["ceil"] is not None and x["ceil"] < MIN_CEILING_FT) or (x["vis"] is not None and x["vis"] < MIN_VIS_SM))


def low_places(row):
    """Below ceiling/visibility minimums at: any airport, ABQ all flight, ABQ at takeoff."""
    return (sum(low_cv(w) for w in row["sites"].values()) >= MIN_SITES, low_cv(row["sites"]["ABQ"]), low_cv(row["tk"]))


WHERE = ["Any airport", "ABQ only", "ABQ at takeoff"]


def minimum_reasons(row):
    """Which minimums a flight broke, at the starting settings."""
    hz = row["hz"]
    return [n for n, t in (("Ceiling/visibility", low_places(row)[WHERE.index(MIN_WHERE)]), ("Icing", hz["ice"]), ("Severe weather", bool(hz["sev"])),
                           ("Turbulence", hz["tb"].startswith(("Severe", "Extreme"))), ("Thunderstorm", COUNT_THUNDERSTORMS and hz["ts"] == "Overhead")) if t]


# ------------------------------------------------------------------ BACKFILL
def write_progress(years, done, working, start, end, finished=False):
    n = len(done)
    bar = "#" * round(20 * n / len(years)) + "-" * (20 - round(20 * n / len(years)))
    L_ = ["# Backfill progress", "", f"`[{bar}]` **{n} of {len(years)} years**", "",
          f"Updated {datetime.now(TZ):%b %d, %Y at %H:%M} Mountain time. "
          + ("Finished. The weather covers " + f"{start} to {end}." if finished else "Refresh this page to see new years."), "",
          "| Year | Status | ABQ | Double Eagle | Belen | Balloon | Surface analysis |",
          "|---|---|---|---|---|---|---|"]
    for y in years:
        d = done.get(y)
        L_.append(f"| {y} | Done | " + " | ".join(f"{v:.0%}" for v in d["cover"]) + " |" if d
                  else f"| {y} | {'Downloading' if y == working else 'Waiting'} | | | | | |")
    L_ += ["", "The airport, balloon and surface analysis columns show the share of flights with data. Belen is low for 2018 because it has no reports from early November 2018 to January 11, 2019."]
    if problems:
        L_ += ["", "## Downloads that failed", "", "Run the workflow again to retry these.", ""] + [f"- {p}" for p in problems]
    Path(PROGRESS).write_text("\n".join(L_) + "\n", encoding="utf-8")


def publish(message):
    """Commit and push what has arrived so far. A failed push never stops the backfill."""
    git = lambda *a: subprocess.run(["git", *a], capture_output=True, text=True)
    git("add", PROGRESS, *([str(CACHE)] if CACHE.exists() else []))
    if git("diff", "--cached", "--quiet").returncode == 0:
        return
    git("commit", "-m", message)
    for _ in range(3):
        git("pull", "--rebase", "--autostash")
        r = git("push")
        if r.returncode == 0:
            print("  saved to GitHub", flush=True)
            return
        time.sleep(5)
    print("  could not save to GitHub yet, will try again after the next year:", r.stderr.strip()[-200:], flush=True)


def backfill(start, end, push, locked=False):
    years, done = list(range(end.year, start.year - 1, -1)), {}
    so_far = []
    for y in years:
        write_progress(years, done, y, start, end)
        if push:
            publish(f"Backfill: downloading {y}")
        print(f"\n===== {y}  ({len(done)} of {len(years)} years done) =====", flush=True)
        rows = build_rows(max(start, date(y, 1, 1)), min(end, date(y, 12, 31)))
        n = len(rows) or 1
        so_far += rows
        left = len(years) - len(done) - 1
        if not locked:
            write_dashboard(so_far, DASHBOARD, f"Backfill in progress: {len(done) + 1} of {len(years)} years are in. Numbers will change as more years arrive." if left else "")
        gust = max((w["gust"] for q in rows for w in q["sites"].values() if w["gust"] is not None), default=None)
        low = sum(bool(minimum_reasons(q)) for q in rows)
        done[y] = {"n": len(rows), "gust": f"{gust:.0f} kt" if gust is not None else "", "low": low,
                   "cover": [sum(q["sites"][s]["n"] > 0 for q in rows) / n for s in SITES]
                   + [sum(bool(q["snd"]) for q in rows) / n, sum(bool(q["pat"]) for q in rows) / n]}
        print(f"  {y} done", flush=True)
    write_progress(years, done, None, start, end, finished=True)
    if push:
        publish("Backfill: all years downloaded")


def write_weather_workbook(rows, path, start, end):
    import xlsxwriter
    from xlsxwriter.utility import xl_col_to_name as L
    wb = xlsxwriter.Workbook(path)
    F = lambda **k: wb.add_format({"font_name": "Arial", "font_size": 10, "valign": "vcenter", **k})
    title, sub, bold = F(bold=True, font_size=16), F(font_color="#555555"), F(bold=True)
    hk = dict(bold=True, font_color="white", text_wrap=True, align="center")
    head, head2 = F(bg_color="#1F3A5F", **hk), F(bg_color="#5B7083", **hk)
    ctr, lab, n0 = F(align="center"), F(), F(num_format="#,##0", align="center")
    pct, f2 = F(num_format="0%", align="center"), F(num_format="0.##", align="center")
    fc = F(num_format='[>=99999]"none";#,##0', align="center")
    fd, ftm, fdt = F(num_format="yyyy-mm-dd"), F(num_format="hh:mm", align="center"), F(num_format="yyyy-mm-dd hh:mm")
    link = F(font_color="#0563C1", underline=1)
    edit = F(bg_color="#FFF7CC", font_color="#0000FF", border=1, border_color="#C9B458", align="center")
    FS, Q, M, P, K, C, N = (wb.add_worksheet(n) for n in ("Flights", "Minimums", "By month", "By pattern", "Cutoffs", "Coverage", "Notes"))
    for ws in (Q, M, P, K, C, N):
        ws.hide_gridlines(2)

    # ---- Flights
    main_cols = ["Date", "Day", "Month", "Year", "Flight", "Takeoff", "Land", "Outcome (fill in)", "Below minimums", "Which minimum", "Flight category",
                 "Weather pattern", "Pattern detail", "Upper-level flow (500 mb)",
                 "Lowest ceiling (ft AGL)", "Lowest visibility (SM)", "Highest wind (kt)", "Highest gust (kt)", "Weather codes",
                 "Thunderstorm", "Icing to the ground (estimate)", "Severe weather", "Worst turbulence pilot report", "Worst icing pilot report",
                 "Turbulence estimate (from wind)", "Blowing dust",
                 "Freezing level (ft MSL)", "Icing layer base (ft MSL)", "Icing layer top (ft MSL)", "Wind near 10,000 ft (kt)",
                 "Density altitude at ABQ (ft)", "High temp at ABQ (F)",
                 "ABQ takeoff report time", "ABQ takeoff wind from (deg)", "ABQ takeoff wind (kt)", "ABQ takeoff gust (kt)",
                 "ABQ takeoff ceiling (ft)", "ABQ takeoff visibility (SM)"]
    SI, OUT, BM, WHY, CAT, PAT, CE = len(main_cols), 7, 8, 9, 10, 11, 14
    WXC, HZ, FZL, ICE, DA, TK = CE + 4, CE + 5, CE + 12, CE + 13, CE + 16, CE + 18
    cols = main_cols + [f"{s} {x}" for s in SITES for x in ("ceiling (ft)", "visibility (SM)", "wind (kt)", "gust (kt)", "weather", "reports used")]
    cols += ["Sounding used (UTC)", "Surface chart"]
    SND = SI + 6 * len(SITES)
    for i, n in enumerate(cols):
        FS.write(0, i, n, head if i < SI else head2)
    FS.set_row(0, 45); FS.freeze_panes(1, 5)
    FS.set_column(0, 0, 11); FS.set_column(1, 3, 7); FS.set_column(4, 4, 10); FS.set_column(5, 6, 8); FS.set_column(OUT, OUT, 15)
    FS.set_column(BM, BM, 11); FS.set_column(WHY, WHY, 28); FS.set_column(CAT, CAT, 11); FS.set_column(PAT, PAT, 18); FS.set_column(PAT + 1, PAT + 1, 32); FS.set_column(PAT + 2, PAT + 2, 13)
    FS.set_column(CE, CE + 3, 11); FS.set_column(WXC, WXC, 16); FS.set_column(HZ, HZ + 1, 14); FS.set_column(HZ + 2, HZ + 4, 32); FS.set_column(HZ + 5, HZ + 6, 17); FS.set_column(FZL, SI - 1, 12); FS.set_column(SI, SND - 1, 10)
    FS.set_column(SND, SND, 16); FS.set_column(SND + 1, SND + 1, 12)
    for i, row in enumerate(rows):
        r, x, d = i + 1, i + 2, row["date"]
        FS.write_datetime(r, 0, datetime(d.year, d.month, d.day), fd)
        for j, v in enumerate([d.strftime("%a"), d.month, d.year, row["flight"]], 1):
            FS.write(r, j, v, ctr)
        FS.write_datetime(r, 5, row["a"].replace(tzinfo=None).time(), ftm)
        FS.write_datetime(r, 6, row["b"].replace(tzinfo=None).time(), ftm)
        if row["out"]:
            FS.write_string(r, OUT, row["out"], edit)
        else:
            FS.write_blank(r, OUT, None, edit)
        sv = list(row["sites"].values()); worst = row["worst"] = {}
        for k, w in enumerate(sv):
            o = SI + 6 * k
            for j, key in enumerate(("ceil", "vis", "wind", "gust")):
                if w[key] is not None:
                    FS.write_number(r, o + j, w[key], fc if j == 0 else f2)
            if w["wx"]:
                FS.write_string(r, o + 4, w["wx"], ctr)
            FS.write_number(r, o + 5, w["n"], ctr)
        for j, (key, fn, name) in enumerate((("ceil", min, "MIN"), ("vis", min, "MIN"), ("wind", max, "MAX"), ("gust", max, "MAX"))):
            v = [w[key] for w in sv if w[key] is not None]
            worst[key] = fn(v) if v else None
            al = ",".join(f"{L(SI + 6 * k + j)}{x}" for k in range(len(sv)))
            FS.write_formula(r, CE + j, f'=IF(COUNT({al})=0,"",{name}({al}))', fc if j == 0 else f2, "" if not v else worst[key])
        worst["wx"] = " ".join(" ".join(w["wx"] for w in sv).split())
        FS.write_formula(r, WXC, "=TRIM(" + '&" "&'.join(f"{L(SI + 6 * k + 4)}{x}" for k in range(len(sv))) + ")", ctr, worst["wx"])
        c, v = f"{L(CE)}{x}", f"{L(CE + 1)}{x}"      # blank text compares higher than any number
        worst["cat"] = category(worst["ceil"], worst["vis"])
        FS.write_formula(r, CAT, f'=IF(COUNT({c}:{v})=0,"",IF(OR({c}<500,{v}<1),"LIFR",IF(OR({c}<1000,{v}<3),"IFR",IF(OR({c}<=3000,{v}<=5),"MVFR","VFR"))))', ctr, worst["cat"])
        hz = row["hz"]
        for j, v in enumerate((hz["ts"], "Yes" if hz["ice"] else "", hz["sev"], hz["tb"], hz["ic"], hz["est"], hz["dust"])):
            if v:
                FS.write_string(r, HZ + j, v, ctr if j < 2 else lab)
        tk = row["tk"] or {}
        if tk:
            FS.write_string(r, TK, tk["time"], ctr)
            for j, key in enumerate(("dir", "wind", "gust", "ceil", "vis"), 1):
                if tk[key] is not None:
                    FS.write_number(r, TK + j, tk[key], fc if key == "ceil" else f2)
        bad = lambda a, b: f"OR(AND(ISNUMBER({a}),{a}<min_ceiling),AND(ISNUMBER({b}),{b}<min_visibility))"
        low = "+".join(f"IF(OR(AND(ISNUMBER({a}),{a}<min_ceiling),AND(ISNUMBER({b}),{b}<min_visibility)),1,0)"
                       for a, b in ((f"{L(SI + 6 * k)}{x}", f"{L(SI + 6 * k + 1)}{x}") for k in range(len(sv))))
        tsc, icc, svc, tbc = (f"{L(HZ + k)}{x}" for k in range(4))
        why = minimum_reasons(row)
        FS.write_formula(r, WHY, f'=MID(IF(IF(min_where="ABQ only",{bad(f"{L(SI)}{x}", f"{L(SI + 1)}{x}")},IF(min_where="ABQ at takeoff",{bad(f"{L(TK + 4)}{x}", f"{L(TK + 5)}{x}")},{low}>=min_airports)),", Ceiling/visibility","")&IF(AND(min_icing="Yes",{icc}="Yes"),", Icing","")'
                         f'&IF(AND(min_severe="Yes",{svc}<>""),", Severe weather","")'
                         f'&IF(OR(AND(min_turbulence="Yes",OR(LEFT({tbc},3)="Sev",LEFT({tbc},3)="Ext")),AND(min_moderate="Yes",LEFT({tbc},3)="Mod"),AND(min_estimate="Yes",LEFT({L(HZ + 5)}{x},3)="Sev")),", Turbulence","")'
                         f'&IF(AND(min_thunderstorm="Yes",{tsc}="Overhead"),", Thunderstorm",""),3,99)', lab, ", ".join(why))
        row["why"] = why; row["bm"] = "Yes" if why else "No" if worst["cat"] else ""
        FS.write_formula(r, BM, f'=IF({L(WHY)}{x}<>"","Yes",IF({L(CAT)}{x}="","","No"))', ctr, row["bm"])
        if row["pat"]:
            FS.write_string(r, PAT, row["pat"][0], ctr); FS.write_string(r, PAT + 1, row["pat"][1], lab)
        if row["snd"] and row["snd"][1]["up"]:
            FS.write_string(r, PAT + 2, row["snd"][1]["up"], ctr)
        if row["snd"]:
            for j, key in enumerate(("fz", "base", "top", "w700")):
                if row["snd"][1][key] is not None:
                    FS.write_number(r, FZL + j, row["snd"][1][key], n0)
            FS.write_datetime(r, SND, row["snd"][0], fdt)
        for j, key in ((DA, "da"), (DA + 1, "temp")):
            if sv[0][key] is not None:
                FS.write_number(r, j, sv[0][key], n0)
        m = row["mid"]; m = m.replace(hour=m.hour // 3 * 3, minute=0, second=0, microsecond=0)
        FS.write_url(r, SND + 1, "https://www.wpc.ncep.noaa.gov/archives/web_pages/sfc/sfc_archive_maps.php?"
                     f"arcdate={m:%m/%d/%Y}&selmap={m:%Y%m%d%H}&maptype=namussfc", link, f"{m:%HZ} chart")
    last = len(rows) + 1
    FS.autofilter(0, 0, last - 1, len(cols) - 1)
    FS.data_validation(1, OUT, last - 1, OUT, {"validate": "list", "source": OUTCOMES})
    for cat, colr in (("LIFR", "#E3B7E8"), ("IFR", "#F8C9C4"), ("MVFR", "#C9DDF5")):
        FS.conditional_format(1, CAT, last - 1, CAT, {"type": "cell", "criteria": "==", "value": f'"{cat}"', "format": wb.add_format({"bg_color": colr})})
    FS.conditional_format(1, BM, last - 1, BM, {"type": "cell", "criteria": "==", "value": '"Yes"', "format": wb.add_format({"bg_color": "#F8C9C4", "bold": True})})
    R = lambda i: f"Flights!${L(i)}$2:${L(i)}${last}"

    # ---- Minimums
    Q.set_column(0, 0, 50); Q.set_column(1, 1, 12); Q.set_column(2, 2, 105)
    Q.write(0, 0, "Weather minimums", title)
    Q.write(1, 0, "Change a yellow cell and the Below minimums columns recalculate on every tab.", sub)
    Q.write_row(3, 0, ["A flight is below minimums when...", "Setting", "How it is measured"], head)
    for i, (nm, label, v, how) in enumerate([
        ("min_ceiling", "Ceiling is below (ft above ground)", MIN_CEILING_FT, "Lowest broken, overcast or obscured layer reported during the flight."),
        ("min_visibility", "Visibility is below (statute miles)", MIN_VIS_SM, "Lowest visibility reported during the flight."),
        ("min_airports", "Airports that must be below either one", MIN_SITES, "Only used when the last setting below is Any airport. 1 = any of ABQ, Double Eagle or Belen; 3 = all three."),
        ("min_icing", "Icing above trace that reaches the ground", "Yes", "Estimate: freezing rain, drizzle or fog reported, or a balloon icing layer near the ground with a ceiling at or below 2,000 ft and ABQ at or below 32 F. Intensity is not measured."),
        ("min_severe", "Severe weather", "Yes", f"NWS severe thunderstorm or tornado warning covering an airport, a funnel cloud or tornado report, or a gust of {SEVERE_GUST_KT} kt or more."),
        ("min_turbulence", "Severe or extreme turbulence reported", "Yes", f"Pilot reports only, within about 45 nm and 1 hour, at or below {PIREP_MAX_FT:,} ft or with no altitude given. Few flights have one, so a blank does not mean smooth."),
        ("min_moderate", "Also count moderate turbulence reports", "No", "Moderate in a heavier aircraft can be severe for a Category I aircraft. Set to Yes for a stricter count."),
        ("min_thunderstorm", "Thunderstorm overhead at an airport", "Yes" if COUNT_THUNDERSTORMS else "No", "Overhead (TS) at any of the three airports. A storm only in the vicinity (VCTS) is shown on the Flights tab as Nearby but does not count."),
        ("min_estimate", "Also count estimated severe turbulence", "No", f"Estimate from wind alone: above {RIDGE_SEV_KT} kt near 10,000 ft on the balloon, or a surface gust above {SFC_SEV_KT} kt."),
        ("min_where", "Where ceiling and visibility are judged", MIN_WHERE, "Any airport, ABQ only (whole flight), or ABQ at takeoff (last ABQ report before takeoff)."),
    ]):
        Q.write(4 + i, 0, label, lab); Q.write(4 + i, 1, v, edit); Q.write(4 + i, 2, how, lab)
        wb.define_name(nm, f"=Minimums!$B${5 + i}")
        if v in ("Yes", "No"):
            Q.data_validation(4 + i, 1, 4 + i, 1, {"validate": "list", "source": ["Yes", "No"]})
    Q.data_validation(13, 1, 13, 1, {"validate": "list", "source": ["Any airport", "ABQ only", "ABQ at takeoff"]}); Q.set_column(1, 1, 16)
    Q.write(16, 0, "What puts flights below minimums", bold)
    Q.write_row(17, 0, ["Reason", "Flights"], head)
    for i, nm in enumerate(("Ceiling/visibility", "Icing", "Severe weather", "Turbulence", "Thunderstorm")):
        Q.write(18 + i, 0, nm, lab); Q.write_formula(18 + i, 1, f'=COUNTIFS({R(WHY)},"*"&A{19 + i}&"*")', n0, sum(nm in z["why"] for z in rows))
    Q.write(23, 0, "Any reason", bold); Q.write_formula(23, 1, f'=COUNTIFS({R(BM)},"Yes")', n0, sum(z["bm"] == "Yes" for z in rows))
    Q.write(24, 0, "Share of flights with weather", bold)
    Q.write_formula(24, 1, f'=IF(COUNTIFS({R(BM)},"?*")=0,"",B24/COUNTIFS({R(BM)},"?*"))', F(num_format="0.0%", align="center"), (lambda k: sum(k) / len(k) if k else "")([z["bm"] == "Yes" for z in rows if z["bm"]]))

    # ---- By month
    M.set_column(0, 0, 11); M.set_column(1, 11, 13)
    M.write(0, 0, "Weather by month", title)
    M.write(1, 0, f"{start:%b %d, %Y} to {end:%b %d, %Y}. Uses the worst report from the three airports during each flight.", sub)
    M.write(3, 0, "Flight", bold); M.write(3, 1, "All", edit); M.write(3, 2, "Pick All, Morning, Afternoon or Night in the yellow cell.", sub)
    M.data_validation(3, 1, 3, 1, {"validate": "list", "source": ["All"] + FL})
    M.write_row(5, 0, ["Month", "Flights with weather", "Below minimums", "MVFR or worse", "IFR or worse", "T-storm reported", "Icing layer below 10,000 ft",
                       "Average highest wind (kt)", "Average highest gust (kt)", "Average freezing level (ft MSL)",
                       "Outcomes filled in", "Weather cancel rate"], head)
    M.set_row(5, 45)
    fl = f'{R(4)},IF($B$4="All","*",$B$4)'
    share = lambda q, t: sum(map(t, q)) / len(q) if q else ""
    avg = lambda v: sum(v) / len(v) if v else ""
    for m in range(1, 13):
        r = 5 + m; x = r + 1; M.write(r, 0, MONTHS[m - 1], lab)
        q = [z for z in rows if z["date"].month == m]; k = [z for z in q if z["worst"]["cat"]]
        b = f"{R(2)},{m},{fl}"
        cc = lambda *cats: "(" + "+".join(f'COUNTIFS({b},{R(CAT)},"{c}")' for c in cats) + ")"
        M.write_formula(r, 1, "=" + cc("VFR", "MVFR", "IFR", "LIFR")[1:-1], n0, len(k))
        for j, cats in ((3, ("MVFR", "IFR", "LIFR")), (4, ("IFR", "LIFR"))):
            M.write_formula(r, j, f'=IF($B{x}=0,"",{cc(*cats)}/$B{x})', pct, share(k, lambda z: z["worst"]["cat"] in cats))
        M.write_formula(r, 2, f'=IF($B{x}=0,"",COUNTIFS({b},{R(BM)},"Yes")/$B{x})', F(num_format="0.0%", align="center"), share(k, lambda z: z["bm"] == "Yes"))
        M.write_formula(r, 5, f'=IF($B{x}=0,"",COUNTIFS({b},{R(CAT)},"?*",{R(WXC)},"*TS*")/$B{x})', pct, share(k, lambda z: "TS" in z["worst"]["wx"]))
        s = [z["snd"][1] for z in q if z["snd"]]; ns = f'COUNTIFS({b},{R(SND)},">0")'
        M.write_formula(r, 6, f'=IF({ns}=0,"",COUNTIFS({b},{R(ICE)},"<10000")/{ns})', pct, share(s, lambda z: z["base"] is not None and z["base"] < 10000))
        for j, ci, v in ((7, CE + 2, [z["worst"]["wind"] for z in q]), (8, CE + 3, [z["worst"]["gust"] for z in q]), (9, FZL, [z["fz"] for z in s])):
            M.write_formula(r, j, f'=IFERROR(AVERAGEIFS({R(ci)},{b}),"")', n0, avg([z for z in v if z is not None]))
        done = [z["out"] == "Weather cancel" for z in q if z["out"]]
        M.write_formula(r, 10, f'=COUNTIFS({b},{R(OUT)},"?*")', n0, len(done))
        M.write_formula(r, 11, f'=IF(K{x}=0,"",COUNTIFS({b},{R(OUT)},"Weather cancel")/K{x})', pct, avg(done))
    for j in (2, 3, 4, 5, 6, 11):
        M.conditional_format(6, j, 17, j, {"type": "2_color_scale", "min_color": "#FFFFFF", "max_color": "#F4A582"})
    M.write(19, 0, "The last two columns stay empty until outcomes are entered on the Flights tab.", sub)

    # ---- By pattern
    P.set_column(0, 0, 20); P.set_column(1, 12, 11)
    P.write(0, 0, "Weather by pattern", title)
    P.write(1, 0, "What the NOAA surface analysis showed near ABQ in the middle of each flight, and the conditions that came with it.", sub)
    P.write_row(3, 0, ["Weather pattern", "Flights", "Share of flights", "Below minimums", "MVFR or worse", "IFR or worse", "T-storm reported",
                       "Average highest wind (kt)", "Average highest gust (kt)", "Outcomes filled in", "Weather cancel rate"], head)
    P.set_row(3, 45)
    named = [z for z in rows if z["pat"]]
    for i, name in enumerate(PATTERNS):
        r, x = 4 + i, 5 + i
        P.write(r, 0, name, lab)
        q = [z for z in named if z["pat"][0] == name]; k = [z for z in q if z["worst"]["cat"]]; b = f"{R(PAT)},$A{x}"
        P.write_formula(r, 1, f"=COUNTIFS({b})", n0, len(q))
        P.write_formula(r, 2, f'=IF(SUM($B$5:$B${4 + len(PATTERNS)})=0,"",B{x}/SUM($B$5:$B${4 + len(PATTERNS)}))', pct, len(q) / len(named) if named else "")
        seen = f'COUNTIFS({b},{R(CAT)},"?*")'
        for j, cats in ((4, ("MVFR", "IFR", "LIFR")), (5, ("IFR", "LIFR"))):
            top = "+".join(f'COUNTIFS({b},{R(CAT)},"{c}")' for c in cats)
            P.write_formula(r, j, f'=IF({seen}=0,"",({top})/{seen})', pct, share(k, lambda z: z["worst"]["cat"] in cats))
        P.write_formula(r, 3, f'=IF({seen}=0,"",COUNTIFS({b},{R(CAT)},"?*",{R(BM)},"Yes")/{seen})', F(num_format="0.0%", align="center"), share(k, lambda z: z["bm"] == "Yes"))
        P.write_formula(r, 6, f'=IF({seen}=0,"",COUNTIFS({b},{R(CAT)},"?*",{R(WXC)},"*TS*")/{seen})', pct, share(k, lambda z: "TS" in z["worst"]["wx"]))
        for j, ci, key in ((7, CE + 2, "wind"), (8, CE + 3, "gust")):
            P.write_formula(r, j, f'=IFERROR(AVERAGEIFS({R(ci)},{b}),"")', n0, avg([z["worst"][key] for z in q if z["worst"][key] is not None]))
        done = [z["out"] == "Weather cancel" for z in q if z["out"]]
        P.write_formula(r, 9, f'=COUNTIFS({b},{R(OUT)},"?*")', n0, len(done))
        P.write_formula(r, 10, f'=IF(J{x}=0,"",COUNTIFS({b},{R(OUT)},"Weather cancel")/J{x})', pct, avg(done))
    e = 3 + len(PATTERNS); shade = {"type": "2_color_scale", "min_color": "#FFFFFF", "max_color": "#F4A582"}
    for j in (3, 4, 5, 6, 8, 10):
        P.conditional_format(4, j, e, j, shade)
    t = e + 4
    P.write(t - 1, 0, "How often each pattern shows up, by month", F(bold=True, font_size=12))
    P.write_row(t, 0, ["Weather pattern"] + MONTHS, head)
    for i, name in enumerate(PATTERNS):
        P.write(t + 1 + i, 0, name, lab)
        for m in range(1, 13):
            q = [z for z in named if z["date"].month == m]; tot = f'COUNTIFS({R(2)},{m},{R(PAT)},"?*")'
            P.write_formula(t + 1 + i, m, f'=IF({tot}=0,"",COUNTIFS({R(2)},{m},{R(PAT)},$A{t + 2 + i})/{tot})', pct, share(q, lambda z: z["pat"][0] == name))
    P.conditional_format(t + 1, 1, t + len(PATTERNS), 12, {**shade, "max_color": "#8DB8E2"})

    # ---- Cutoffs
    K.set_column(0, 0, 46); K.set_column(1, 8, 13); h2 = F(bold=True, font_size=12)
    K.write(0, 0, "Finding cutoffs", title)
    K.write(1, 0, "Change any yellow cutoff to test another value. The last three columns fill in once outcomes are entered on the Flights tab.", sub)
    K.write_row(3, 0, ["Condition", "Cutoff", "Morning flights affected", "Afternoon flights affected", "Night flights affected", "All flights affected",
                       "Outcomes past cutoff", "Weather cancel rate past cutoff", "Weather cancel rate otherwise"], head)
    K.set_row(3, 45); r = 4; blocks = []
    for name, key, op, cuts, _, _ in MEASURES:
        rng = R(CE + ("ceil", "vis", "wind", "gust").index(key)); r0 = r
        for c in cuts:
            x = r + 1; K.write(r, 0, name, lab); K.write(r, 1, c, edit)
            past = lambda z: z["worst"][key] is not None and (z["worst"][key] > c if op == ">" else z["worst"][key] < c)
            for j, f in enumerate(FL + [None]):
                q = [z for z in rows if z["worst"][key] is not None and f in (None, z["flight"])]
                cond = f',{R(4)},"{f}"' if f else ""
                den = f'COUNTIFS({rng},">=0"{cond})'
                K.write_formula(r, 2 + j, f'=IF({den}=0,"",COUNTIFS({rng},"{op}"&$B{x}{cond})/{den})', F(num_format="0.0%", align="center"), share(q, past))
            done = [z for z in rows if z["out"] and z["worst"][key] is not None]
            a_, b_ = [z for z in done if past(z)], [z for z in done if not past(z)]
            canc = lambda z: z["out"] == "Weather cancel"; other = {">": "<=", "<": ">="}[op]
            K.write_formula(r, 6, f'=COUNTIFS({rng},"{op}"&$B{x},{R(OUT)},"?*")', n0, len(a_))
            K.write_formula(r, 7, f'=IF(G{x}=0,"",COUNTIFS({rng},"{op}"&$B{x},{R(OUT)},"Weather cancel")/G{x})', pct, share(a_, canc))
            den = f'COUNTIFS({rng},"{other}"&$B{x},{R(OUT)},"?*")'
            K.write_formula(r, 8, f'=IF({den}=0,"",COUNTIFS({rng},"{other}"&$B{x},{R(OUT)},"Weather cancel")/{den})', pct, share(b_, canc))
            r += 1
        blocks.append((r0, r - 1)); r += 1
    for r0, r1 in blocks:
        K.conditional_format(r0, 2, r1, 5, {"type": "2_color_scale", "min_color": "#FFFFFF", "max_color": "#F4A582"})
    r += 1; K.write(r, 0, "Suggested cutoffs from actual cancels", h2); sug = suggest_cutoffs(rows)
    if sug:
        K.write(r + 1, 0, "Calculated when this file was built. Each measure is judged by itself. Not a replacement for published minimums.", sub)
        K.write_row(r + 2, 0, ["Measure", "Flights", "Suggested cutoff", "Weather cancels caught", "Flown flights wrongly flagged", "Weather cancels used", "Flown flights used", "Fit"], head)
        K.set_row(r + 2, 45)
        for z in sug:
            K.write(r + 3, 0, z["name"], lab); K.write(r + 3, 1, z["when"], ctr); K.write(r + 3, 2, z["cut"], F(num_format="#,##0.##", align="center"))
            K.write(r + 3, 3, z["hit"], pct); K.write(r + 3, 4, z["fa"], pct); K.write(r + 3, 5, z["n"], n0); K.write(r + 3, 6, z["m"], n0); K.write(r + 3, 7, z["fit"], ctr)
            r += 1
        r += 3
    else:
        K.write(r + 1, 0, f"Needs at least {MIN_EACH} weather cancels and {MIN_EACH} flown flights. Upload a filled-in copy to GitHub as {OUTCOME_FILE} and run again.", sub); r += 2
    r += 1; K.write(r, 0, "When each hazard is most common", h2)
    K.write(r + 1, 0, "Hazard", head); K.write(r + 1, 1, "All flights", head)
    K.merge_range(r + 1, 2, r + 1, 5, "Worst months and flights", head); K.merge_range(r + 1, 6, r + 1, 8, "Worst weather patterns", head)
    wl = F(text_wrap=True)
    for i, (a_, b_, c_, d_) in enumerate(hazard_patterns(rows)):
        K.write(r + 2 + i, 0, a_, wl); K.write(r + 2 + i, 1, b_, F(num_format="0.0%", align="center"))
        K.merge_range(r + 2 + i, 2, r + 2 + i, 5, c_, wl); K.merge_range(r + 2 + i, 6, r + 2 + i, 8, d_, wl); K.set_row(r + 2 + i, 28)

    # ---- Coverage
    years = sorted({q["date"].year for q in rows})
    C.set_column(0, 5, 15); C.write(0, 0, "Data coverage", title)
    C.write(1, 0, "Share of flights with at least one report from each source.", sub)
    C.write_row(3, 0, ["Year"] + list(SITES) + ["ABQ balloon", "Surface analysis"], head)
    for i, y in enumerate(years):
        C.write(4 + i, 0, y, ctr); yr = [q for q in rows if q["date"].year == y]
        C.write_formula(4 + i, 5, f'=COUNTIFS({R(3)},{y},{R(PAT)},"?*")/COUNTIFS({R(3)},{y})', pct, sum(bool(q["pat"]) for q in yr) / len(yr))
        for j, s in enumerate(list(SITES) + ["snd"]):
            ci = SND if s == "snd" else SI + 6 * j + 5
            v = sum(bool(q["snd"]) if s == "snd" else q["sites"][s]["n"] > 0 for q in yr) / len(yr)
            C.write_formula(4 + i, 1 + j, f'=COUNTIFS({R(3)},{y},{R(ci)},">0")/COUNTIFS({R(3)},{y})', pct, v)
    if problems:
        C.write(6 + len(years), 0, "Downloads that failed (the next run tries them again)", bold)
        for i, p in enumerate(problems):
            C.write(7 + len(years) + i, 0, p, lab)

    # ---- Notes
    N.set_column(0, 0, 24); N.set_column(1, 1, 105); N.write(0, 0, "Notes", title)
    for i, (a, b) in enumerate([
        ("Built", f"{datetime.now(TZ):%Y-%m-%d %H:%M} Mountain time"),
        ("How to compare", "In the yellow Outcome column on the Flights tab, choose or paste Flew, Weather cancel or Other cancel. The By month tab then shows the actual weather cancel rate. To keep the entries in future builds and get suggested cutoffs, upload the filled-in copy to GitHub as outcomes.xlsx."),
        ("Below minimums", "Compares each flight with the Minimums tab. One bad report counts, so this can overstate real cancels. Turbulence and icing are harder to see in this data, so it can also miss some."),
        ("Severe weather", "NWS severe thunderstorm and tornado warnings whose area covered an airport during the flight, funnel cloud or tornado reports, and gusts of 50 kt or more."),
        ("Turbulence, icing reports", f"Pilot reports within about 45 nm and 1 hour of the flight, at or below {PIREP_MAX_FT:,} ft or with no altitude given, with aircraft type. The same air feels rougher in a Category I aircraft than in a heavier one. The archive is incomplete."),
        ("Flights", schedule_text()),
        ("Reports used", window_text() + " The worst value counts. The dark blue columns use the worst of the three airports; the grey columns show each airport."),
        ("Flight category", "VFR, MVFR (ceiling 1,000-3,000 ft or visibility 3-5 miles), IFR (below 1,000 ft or 3 miles), LIFR (below 500 ft or 1 mile)."),
        ("Weather pattern", f"From NOAA's surface analysis nearest the middle of the flight, issued every 3 hours. The first match wins: cold front that crossed ABQ in the last 12 hours (Behind cold front); cold front within {COLD_NM} nm or other front within {FRONT_NM} nm; low within {LOW_NM} nm; surface trough within {TROUGH_NM} nm; then whichever of the nearest high or low is closer, within {HIGH_NM} nm. It is an automatic label, so check the linked chart for days that matter."),
        ("Upper-level flow", "Wind near 18,000 ft (500 mb) from the ABQ balloon. Southwest flow often means an upper trough to the west; northwest flow often means it has passed or a ridge is to the west."),
        ("Turbulence estimate", f"From wind alone, based on National Weather Service training rules of thumb, with a lower surface cutoff for severe. Moderate likely: {RIDGE_MOD_KT} kt or more near 10,000 ft on the nearest balloon, or sustained surface wind above {SFC_MOD_KT} kt. Severe possible: above {RIDGE_SEV_KT} kt near 10,000 ft, or a surface gust above {SFC_SEV_KT} kt. It is not an observation and does not count against minimums unless turned on."),
        ("Blowing dust", "Reported: a dust or sand code at an airport. Likely: visibility under 7 miles with 25 kt or more, very dry air, and no code other than haze. Automated sites often cannot report dust."),
        ("Airports", "ABQ (Sunport), AEG (Double Eagle II) and Belen. Belen reported as E80 through early November 2018 and as BRG from January 11, 2019, so it has no reports in between."),
        ("Ceiling", "'none' (stored as 99999) means no broken or overcast layer was reported. Automated stations do not see cloud above about 12,000 ft."),
        ("Freezing level, icing", "From the Albuquerque balloon, normally launched twice a day (00 and 12 UTC); the launch nearest takeoff is used. Freezing level is the lowest height at or below 0 C, so on cold mornings it is ground level. The icing layer is an estimate: 0 to -20 C with the dewpoint within 3 C. Blank means none found or no sounding."),
        ("Gust", "Uses the sustained wind when no gust was reported."),
        ("Thunderstorms, hail", "A thunderstorm counts against minimums only when an airport reports it overhead (TS) during the flight window. Nearby (VCTS) is shown but not counted. Automated sites can miss these. Treat AEG and Belen as low."),
        ("Weather data", "Iowa Environmental Mesonet, Iowa State University: https://mesonet.agron.iastate.edu/request/download.phtml?network=NM_ASOS"),
        ("Balloon data", "Iowa Environmental Mesonet: https://mesonet.agron.iastate.edu/archive/raob/"),
        ("Warnings, pilot reports", "Iowa Environmental Mesonet: https://mesonet.agron.iastate.edu/json/sbw_by_point.py?help and https://mesonet.agron.iastate.edu/request/gis/pireps.php"),
        ("Fronts, highs, lows", "NOAA Weather Prediction Center coded surface analysis (CODSUS), archived by the Iowa Environmental Mesonet"),
        ("Surface charts", "NOAA Weather Prediction Center: https://www.wpc.ncep.noaa.gov/archives/web_pages/sfc/sfc_archive.php")]):
        N.write_string(2 + i, 0, a, F(bold=True, valign="top")); N.write_string(2 + i, 1, b, F(text_wrap=True, valign="top"))
        N.set_row(2 + i, 15 * max(1, math.ceil(len(b) / 100)))
    wb.close()


# ------------------------------------------------------------------ WEB PAGE
def web_bits(q, why):
    """Flags the page combines when the viewer changes what counts as a weather cancel."""
    hz = q["hz"]
    return sum(1 << k for k, t in enumerate((*low_places(q), "Icing" in why, "Severe weather" in why,
                                             "Turbulence" in why, hz["ts"] == "Overhead", hz["est"].startswith("Severe"), bool(hz["dust"]))) if t)


def go_flags(q):
    """[has reports, criteria flags, ABQ takeoff wind, gust] for the early or the normal morning flight."""
    seen = any(w["ceil"] is not None or w["vis"] is not None for w in q["sites"].values())
    tk = q["tk"] or {}
    return [int(seen), web_bits(q, minimum_reasons(q)), tk.get("wind"), tk.get("gust")]


def write_dashboard(rows, path, note="", findings="", hosted=False, covered=None):
    """One self-contained web page. Download it and open it in any browser."""
    out = []
    for q in sorted(rows, key=lambda q: (q["date"], FL.index(q["flight"]))):
        w = list(q["sites"].values())
        v = lambda k, fn: fn([x[k] for x in w if x[k] is not None], default=None)
        ce, vi, wi, gu = v("ceil", min), v("vis", min), v("wind", max), v("gust", max)
        i = lambda z: None if z is None else int(z)
        cat, why, hz = category(ce, vi), minimum_reasons(q), q["hz"]
        m = q["mid"]
        out.append([q["date"].isoformat(), FL.index(q["flight"]), f"{q['a']:%H:%M}", 1 if why else 0 if cat else -1, i(ce), vi, i(wi), i(gu),
                    cat, PATTERNS.index(q["pat"][0]) if q["pat"] else -1, q["pat"][1] if q["pat"] else "",
                    " ".join(dict.fromkeys(" ".join(x["wx"] for x in w).split())), i(q["snd"][1]["fz"]) if q["snd"] else None,
                    ", ".join(why), hz["tb"], hz["sev"], ("", "Nearby", "Overhead").index(hz["ts"]), f"{m:%Y%m%d}{m.hour // 3 * 3:02d}",
                    f"{q['b']:%H:%M}", *([i(q["snd"][1]["base"]), i(q["snd"][1]["top"]), i(q["snd"][1]["w700"]), q["snd"][1]["up"] or ""] if q["snd"] else [None, None, None, ""]),
                    i(q["sites"]["ABQ"]["da"]), i(q["sites"]["ABQ"]["temp"]), int(hz["ice"]), hz["ic"],
                    [[i(x["ceil"]), x["vis"], i(x["wind"]), i(x["gust"]), x["wx"], x["n"]] for x in w],
                    web_bits(q, why), [q["tk"]["time"], i(q["tk"]["dir"]), i(q["tk"]["wind"]), i(q["tk"]["gust"]), q["tk"]["vis"], i(q["tk"]["ceil"])] if q["tk"] else None,
                    hz["est"], hz["dust"]])
    if not out:
        return
    nice = lambda d: f"{d:%b} {d.day}, {d.year}"
    now = datetime.now(TZ)
    covered = covered or max(q["date"] for q in rows)
    data = {"rows": out, "flights": FL, "patterns": PATTERNS, "note": note,
            "built": f"{nice(now)} at {now:%H:%M} Mountain time", "stamp": now.isoformat(timespec="seconds"),
            "findings": findings, "hosted": hosted, "sites": list(SITES), "xlsx": OUTPUT,
            "from": min(q["date"] for q in rows).replace(day=1).isoformat(), "today": now.date().isoformat(), "to": covered.isoformat(),
            "goes": [[q["date"].isoformat()] + [go_flags(g) for g in q["goes"]] for q in rows if q.get("goes")],
            "gotimes": [[f"{x // 60:02d}:{x % 60:02d}" for x in g] for g in morning_goes()], "gap": GO_GAP_MIN,
            "limits": [MIN_CEILING_FT, MIN_VIS_SM], "top": PIREP_MAX_FT, "ts": COUNT_THUNDERSTORMS, "where": WHERE.index(MIN_WHERE), "turb": [RIDGE_SEV_KT, SFC_SEV_KT],
            "off": [d.isoformat() for d in (date(now.year, 1, 1) + timedelta(days=i) for i in range(366 * 5)) if d.weekday() < 5 and day_off(d)], "fri": [int(4 in SCHEDULE[f]["days"]) for f in FL], "pad": [pad(f) for f in FL], "window": window_text(),
            "start": nice(min(q["date"] for q in rows)), "end": nice(max(q["date"] for q in rows)),
            "mins": f"a ceiling below {MIN_CEILING_FT:,} ft, visibility below {MIN_VIS_SM} miles, icing to the ground, severe weather, or severe turbulence reported"}
    Path(path).write_text(PAGE.replace("__DATA__", json.dumps(data, separators=(",", ":")).replace("</", "<\\/")), encoding="utf-8")
    if hosted:
        (Path(path).parent / "build.txt").write_text(data["stamp"])


def write_reports(folder, start, end):
    """Every airport report, one small file per local month, for the day view."""
    folder.mkdir(parents=True, exist_ok=True)
    months = {}
    dash = lambda v: None if v in ("M", "", None) else v
    for k, site in enumerate(SITES):
        for stid, y0, y1 in SITES[site]:
            for y in range(max(start.year, y0), min(end.year + 1, y1, datetime.now(UTC).year) + 1):
                for r in csv.DictReader(io.StringIO(cached(stid, y, lambda: fetch_metar(stid, y)))):
                    u = datetime.fromisoformat(r["valid"])
                    if u.year != y:
                        continue
                    t = u.replace(tzinfo=UTC).astimezone(TZ)
                    if not start <= t.date() <= end:
                        continue
                    sky = " ".join(r["skyc" + i] + (f"{num(r['skyl' + i]) / 100:03.0f}" if num(r["skyl" + i]) is not None else "")
                                   for i in "1234" if dash(r["skyc" + i]))
                    n = [num(r[c]) for c in ("drct", "sknt", "gust", "vsby")]
                    c = ceiling(r)
                    months.setdefault(f"{t:%Y-%m}", []).append(
                        [t.day, f"{t:%H:%M}", k, *(None if v is None else int(v) for v in n[:3]), n[3], None if c is None else int(c), sky,
                         dash(r["wxcodes"]) or "", *(None if num(r[c]) is None else round(num(r[c])) for c in ("tmpf", "dwpf")), num(r["alti"])])
    for key, rows in months.items():
        rows.sort(key=lambda r: r[:3])
        (folder / f"{key}.json").write_text(json.dumps(rows, separators=(",", ":")))


def write_site(rows, start, end, password=None):
    """Files for the live web page. Cancellation outcomes are always left out.
    With a password, everything is encrypted and only a sign-in page is readable."""
    kept = [q["out"] for q in rows]
    for q in rows:
        q["out"] = ""
    if SITE.exists():
        shutil.rmtree(SITE)
    SITE.mkdir()
    write_reports(SITE / "reports", start, end)
    write_weather_workbook(rows, SITE / OUTPUT, start, end)
    write_findings(rows, SITE / FINDINGS, start, end)
    write_dashboard(rows, SITE / "index.html", findings=(SITE / FINDINGS).read_text(encoding="utf-8"), hosted=True, covered=end)
    for q, o in zip(rows, kept):
        q["out"] = o
    if password is not None:
        lock_site(password)


def lock_site(password):
    """AES-256-GCM, with the key made from the password by 600,000 rounds of PBKDF2."""
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    salt, rounds = os.urandom(16), 600_000
    box = AESGCM(hashlib.pbkdf2_hmac("sha256", password.encode(), salt, rounds, 32))
    for f in [p for p in SITE.rglob("*") if p.is_file() and p.name != "build.txt"]:
        name = f.relative_to(SITE).as_posix()
        nonce = os.urandom(12)
        (SITE / (name + ".bin")).write_bytes(nonce + box.encrypt(nonce, gzip.compress(f.read_bytes(), mtime=0), name.encode()))
        f.unlink()
    (SITE / "index.html").write_text(SIGNIN.replace("__SALT__", salt.hex()).replace("__ROUNDS__", str(rounds)), encoding="utf-8")


SIGNIN = r'''<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="robots" content="noindex,nofollow">
<title>Sign in</title><style>:root{color-scheme:light dark}*{box-sizing:border-box}body{margin:0;min-height:100vh;display:grid;place-items:center;padding:16px;background:light-dark(#e7e4df,#171513);color:light-dark(#161412,#f3efe9);font:16px/1.5 "Helvetica Neue",Arial,sans-serif}form{background:light-dark(#fff,#22201d);padding:28px;border-radius:8px;width:min(100%,380px)}h1{font-size:26px;margin:0 0 14px}input,button{width:100%;min-height:46px;font:inherit;padding:8px 12px;border-radius:6px;border:1px solid #8a837b;margin-top:6px}button{background:#b52f18;border-color:#b52f18;color:#fff;font-weight:700;margin-top:14px;cursor:pointer}:focus-visible{outline:3px solid #c8371e;outline-offset:2px}#msg{min-height:1.5em;margin:12px 0 0}</style></head>
<body><form id="f"><h1>This page is locked</h1><label for="pw">Password</label><input type="password" id="pw" autocomplete="off" data-1p-ignore data-lpignore="true" required autofocus><button id="go">Open</button><p id="msg" role="status"></p></form>
<script>{
const salt=Uint8Array.from("__SALT__".match(/../g),h=>parseInt(h,16)),msg=document.getElementById("msg"),go=document.getElementById("go"),pw=document.getElementById("pw");
const open=async(key,name)=>{const r=await fetch(name+".bin",{cache:"no-cache"});if(!r.ok)throw new Error("load");const b=new Uint8Array(await r.arrayBuffer());
 const p=await crypto.subtle.decrypt({name:"AES-GCM",iv:b.slice(0,12),additionalData:new TextEncoder().encode(name)},key,b.slice(12));
 return new Response(new Blob([p]).stream().pipeThrough(new DecompressionStream("gzip")))};
document.getElementById("f").onsubmit=async e=>{e.preventDefault();go.disabled=true;msg.textContent="Opening...";
 try{
  const base=await crypto.subtle.importKey("raw",new TextEncoder().encode(pw.value),"PBKDF2",false,["deriveKey"]);
  const key=await crypto.subtle.deriveKey({name:"PBKDF2",hash:"SHA-256",salt,iterations:__ROUNDS__},base,{name:"AES-GCM",length:256},false,["decrypt"]);
  const page=await(await open(key,"index.html")).text();
  window.lockedGet=n=>open(key,n);document.open();document.write(page);document.close();
 }catch(x){msg.textContent=x.name=="OperationError"?"That password did not work.":"The page could not load. Refresh and try again.";go.disabled=false;pw.select()}};
}</script></body></html>'''


PAGE = r'''<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>ABQ flight weather</title>
<style>
:root{color-scheme:light dark;--bg:light-dark(#e7e4df,#171513);--panel:light-dark(#fff,#22201d);--ink:light-dark(#161412,#f3efe9);--dim:light-dark(#5d5751,#b3aba1);--line:light-dark(#d5d0c8,#3b3732);--hot:light-dark(#c8371e,#e8664c)}
*{box-sizing:border-box;min-width:0}
body{margin:0;background:var(--bg);color:var(--ink);font:16px/1.5 "Schibsted Grotesk","Helvetica Neue",Arial,sans-serif;overflow-x:clip}
header,main{max-width:1240px;margin:auto;padding:28px max(4vw,16px)}header{padding-bottom:0}main{padding-top:20px}
h1{font-size:clamp(30px,4.6vw,50px);line-height:1.06;margin:0 0 10px;max-width:22ch;text-wrap:balance}h2{font-size:21px;line-height:1.2;margin:0 0 4px}
p{margin:0 0 12px;max-width:70ch}.dim{color:var(--dim)}
.note{background:var(--ink);color:var(--bg);padding:10px 14px;border-radius:6px;max-width:none}
.bar{display:flex;flex-wrap:wrap;gap:12px;margin:18px 0}
label{display:grid;gap:4px;font-size:14px;color:var(--dim)}
select,input,button{font:inherit;font-size:16px;min-height:44px;padding:6px 12px;border:1px solid var(--line);border-radius:6px;background:var(--panel);color:var(--ink)}
select{appearance:none;-webkit-appearance:none;padding-right:34px;background-image:linear-gradient(45deg,transparent 50%,currentColor 50%),linear-gradient(135deg,currentColor 50%,transparent 50%);background-size:6px 6px;background-position:right 18px center,right 12px center;background-repeat:no-repeat}button{cursor:pointer}:focus-visible{outline:3px solid var(--hot);outline-offset:2px}
section{background:var(--panel);border-radius:8px;padding:22px;margin-bottom:18px}
.two{display:grid;grid-template-columns:minmax(0,3fr) minmax(0,2fr);gap:18px}
.cols{display:grid;grid-template-columns:repeat(12,minmax(0,1fr));gap:2px 6px;height:270px;margin-top:18px}
.cols div{display:flex;flex-direction:column;justify-content:flex-end;text-align:center;font-size:13px}
.cols i{display:block;background:var(--hot);border-radius:4px 4px 0 0;min-height:1px}.cols span{color:var(--dim);border-top:1px solid var(--line);padding-top:4px}
.row{display:grid;grid-template-columns:9.5em minmax(0,1fr) 7.5em;gap:10px;align-items:center;margin:9px 0;font-size:15px}
.row i{display:block;height:16px;background:var(--hot);border-radius:0 4px 4px 0;min-width:1px}.row small{color:var(--dim);font-size:13px}
.scroll{overflow-x:auto}table{border-collapse:separate;border-spacing:2px;width:100%;font-variant-numeric:tabular-nums}
.heat{min-width:680px;font-size:14px;margin-top:10px}.heat td{text-align:center;padding:5px 2px;border-radius:3px}.heat .avg td{font-weight:700;border-bottom:3px solid var(--ink);border-radius:3px 3px 0 0}.heat .avg th{color:var(--ink);font-weight:700}.heat th{font-weight:600;font-size:13px;color:var(--dim);padding:3px}
.day{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,280px),1fr));gap:14px}
.f{border:1px solid var(--line);border-radius:8px;padding:16px}.f h3{margin:0 0 2px;font-size:18px}.f dl{display:grid;grid-template-columns:auto 1fr;gap:3px 14px;margin:10px 0;font-size:15px}.f dt{color:var(--dim)}.f dd{margin:0;text-align:right;overflow-wrap:anywhere}
.tag{display:inline-block;font-weight:700;padding:2px 9px;border-radius:4px;border:1px solid var(--line);font-size:14px}.tag.bad{background:#b52f18;border-color:#b52f18;color:#fff}a{color:inherit}
#tip{position:fixed;pointer-events:none;background:var(--ink);color:var(--bg);padding:6px 10px;border-radius:5px;font-size:14px;display:none;z-index:5;max-width:240px}
.checks{display:flex;flex-wrap:wrap;gap:6px 22px;margin:4px 0 8px}.checks label{display:flex;align-items:center;gap:8px;min-height:44px;color:var(--ink);font-size:16px}.checks input{width:20px;min-height:20px;accent-color:#b52f18}input[type=number]{width:9.5em}.big{font-size:clamp(22px,3vw,30px);line-height:1.2;font-weight:700;margin:14px 0 6px;max-width:34ch}.flat h3{font-size:16px;margin:12px 0 6px}.cols.wk{grid-template-columns:repeat(52,minmax(0,1fr));gap:1px 2px;height:150px}.cols.wk span{border:0;font-size:12px;height:20px;white-space:nowrap;overflow:visible;width:0}.cols.wk i.sel{background:var(--ink)}[hidden]{display:none!important}
.lead h2{font-size:clamp(25px,3.4vw,36px);line-height:1.1;max-width:26ch;margin:26px 0 8px}.bar{align-items:end}.go{background:#b52f18;border-color:#b52f18;color:#fff;font-weight:700}
textarea{width:100%;font:inherit;font-size:16px;padding:10px;border:1px solid var(--line);border-radius:6px;background:var(--bg);color:var(--ink)}summary{cursor:pointer;min-height:32px}
.grid{border-spacing:0;font-size:14px;margin:10px 0 18px}.grid th,.grid td{text-align:left;padding:6px 10px;border-bottom:1px solid var(--line);white-space:nowrap}.grid th{color:var(--dim);font-size:13px}.grid tr.on td{background:color-mix(in oklab,#b52f18 13%,var(--panel))}.grid input{width:6em;min-height:36px;padding:3px 8px}.grid tfoot td{border-top:2px solid var(--ink)}.grid button{min-height:32px;padding:2px 8px;font-size:14px}.grid .grp{border-left:3px solid var(--panel);border-bottom:2px solid var(--ink);color:var(--ink)}.plan .ln{width:4.8em}.plan th,#rtab th{white-space:normal;vertical-align:bottom}.ap{border-top:1px solid var(--line);padding:6px 0}.ap summary{font-weight:700;padding:6px 0}.ap summary span{font-weight:400;color:var(--dim)}.sub{font-size:17px;margin:20px 0 0}
@media(max-width:820px){.two{grid-template-columns:minmax(0,1fr)}section{padding:16px}.cols{gap:2px 3px}.row{grid-template-columns:8em minmax(0,1fr) 5.5em}}
</style></head><body>
<header><p id="note" class="note" hidden></p><h1>ABQ flight weather</h1><p class="dim" id="when"></p>
<div class="bar"><button id="dx" hidden>Download full Excel workbook</button><button id="df">Download findings</button></div></header>
<main>
<section><h2>Weather criteria</h2><p class="dim">A flight that breaks any of these may have been cancelled. These settings change everything on the page, including downloads made with "Download these days in Excel". Icing, severe weather and reported severe turbulence always count.</p>
<div class="bar"><label>Judge ceiling and visibility at<select id="swhere"><option value="0">Any of the three airports</option><option value="1">ABQ, whole flight</option><option value="2">ABQ, at takeoff</option></select></label><label>ABQ wind at takeoff above (kt)<input type="number" id="swind" min="1" max="99" placeholder="Off"></label><label>ABQ gust at takeoff above (kt)<input type="number" id="sgust" min="1" max="120" placeholder="Off"></label></div>
<div class="checks"><label><input type="checkbox" id="sts"> Thunderstorms overhead at an airport</label><label><input type="checkbox" id="sest"> Estimated severe turbulence</label><label><input type="checkbox" id="sdust"> Blowing dust</label></div></section>
<section><h2>Flights that may have been cancelled</h2><p class="dim">The share of past flights that broke at least one of the weather criteria above.</p>
<div class="bar"><label>Time of year<select id="per"></select></label><label class="cust" hidden>From<input type="date" id="cf"></label><label class="cust" hidden>To<input type="date" id="ct"></label><label>Days<select id="pd"><option value="5">Monday to Friday</option><option value="4">Monday to Thursday</option></select></label></div>
<div class="checks" id="pf"></div>
<p class="big" id="pout" role="status"></p><p id="pmore"></p>
<div class="two flat"><div><h3>By year</h3><p class="dim">0% means no flight with reports broke the criteria.</p><div id="pyears"></div></div><div><h3>By reason</h3><p class="dim">A flight can have more than one reason, so these can add to more than the total.</p><div id="pwhy"></div></div></div>
<h3 class="sub">Every month</h3><p class="dim">All years together, for the days and flights chosen above.</p>
<div class="scroll"><table class="grid" id="mt"></table></div>
<h3 class="sub">Every week of the year</h3><p class="dim">All years together. Hover or tap a bar for the count.</p><div class="cols wk" id="pweeks"></div>
<div class="bar"><button id="mx">Download these percentages in Excel</button></div></section>
<section id="rec"><h2>Best recommendation from the data</h2><p class="big" id="rout" role="status"></p><p id="rmore"></p><div class="scroll"><table class="grid" id="rtab"></table></div><p class="dim" id="rnote"></p></section>
<section><h2>Pick a start date and length</h2><p class="dim">The same dates in past years, for the days and flight times chosen in the section above.</p>
<div class="bar"><label>Start date<input type="date" id="ps"></label><label>Weeks<input type="number" id="pw" min="1" max="26" value="4"></label></div>
<p class="big" id="vout" role="status"></p><p id="vmore"></p>
<div class="two flat"><div><h3>By year</h3><p class="dim">0% means no flight with reports broke the criteria.</p><div id="vyears"></div></div><div><h3>Starting at other times of year</h3><p class="dim" id="vrank"></p><div class="cols wk" id="vweeks"></div><p class="dim" id="vbest"></p></div></div></section>
<section><h2>Plan by month</h2><p class="dim">A <b>flight line</b> is one launch time: early morning, morning, afternoon or night. <b>Flights per line</b> is how many flights go on that line. For each month, enter the flights per line, or 0 if you are not flying that line. Uses the days (Monday to Friday or Monday to Thursday) chosen under "Flights that may have been cancelled".</p>
<div class="bar"><label>Year<select id="my"></select></label><label>Flights needed each month<input type="number" id="mg" min="0" max="5000" value="40"></label><button id="px">Download plan in Excel</button></div>
<p class="big" id="mout" role="status"></p><p id="mnote"></p><div class="scroll"><table class="grid plan" id="pt"></table></div><p class="dim">"Should get done" would have held up in at least 8 of every 10 past years. Federal holidays are left out. <span id="pnote"></span></p></section>
<section><h2>Would an extra flight line help?</h2><p class="dim">Pick dates, enter the flights per line you fly now, then what you would change it to. Enter 0 for a line you are not flying. It compares the two using past weather on the same dates.</p>
<div class="bar"><label>From<input type="date" id="xf"></label><label>To<input type="date" id="xt"></label></div><div class="scroll"><table class="grid plan" id="xin"></table></div>
<p class="big" id="xout" role="status"></p><p id="xmore"></p><div class="scroll"><table class="grid" id="xtab"></table></div>
<p class="dim" id="goes"></p></section>
<section><h2>Look up days</h2><p class="dim">Pick one day to see everything about it, or a range to compare flights.</p>
<div class="bar"><label>From<input type="date" id="from"></label><label>To<input type="date" id="to"></label><label>Flights<select id="dflt"><option value="-1">All flights</option></select></label><button id="prev">Previous day</button><button id="next">Next day</button></div>
<details id="listbox"><summary>Use a list of dates instead</summary><label for="list">Paste dates, such as 12/14/2015 or 2015-12-14, one per line or separated by commas</label><textarea id="list" rows="4"></textarea><div class="bar"><button id="uselist">Show these dates</button><button id="clearlist">Clear list</button></div></details>
<div class="bar"><button id="xl" class="go">Download these days in Excel</button><span id="msg" role="status" class="dim"></span></div>
<p id="picked"></p><div id="day"></div></section>
<div class="lead"><h2 id="head"></h2><p class="dim" id="sub"></p><div class="bar"><label>Show<select id="measure"></select></label><label>Flights<select id="flight"><option value="-1">All flights</option></select></label></div></div>
<div class="two"><section><h2 id="t1">By month</h2><p class="dim">Share of flights, all years together</p><div class="cols" id="months"></div></section>
<section><h2>By weather pattern</h2><p class="dim">Share of flights under each pattern</p><div id="pats"></div></section></div>
<section><h2>Bad-weather streaks</h2><p id="stext"></p><div class="two flat"><div><h3>What tends to follow</h3><div id="snext"></div></div><div><h3>How long streaks last</h3><div id="sruns"></div></div></div><p class="dim" id="slong"></p></section>
<section><h2>Every month, year by year</h2><p class="dim">The average row covers all years together. Darker means more flights affected. Hover or tap a cell for the count.</p><div class="scroll"><table class="heat" id="heat"></table></div></section>
<section><h2>How to read this</h2><p>Each flight uses the worst report from ABQ, Double Eagle and Belen during its window, so one bad report counts. <span id="win"></span> Below minimums means <span id="mins"></span>. The turbulence estimate comes from wind alone: severe is possible above <span id="trk"></span> kt near 10,000 ft or with surface gusts above <span id="tsk"></span> kt. It is not an observation. Pilot reports from above <span id="topft"></span> ft are ignored. Mountain-top wind near 10,000 ft still counts because it stirs up the air below. Airport reports may not match conditions at remote landing sites. Turbulence is undercounted because few pilots file reports, and icing is an estimate. This is weather history, not a record of actual cancellations.</p></section>
</main><div id="tip"></div>
<script>{
const D=__DATA__;
const M="Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split(" "),LONG="January February March April May June July August September October November December".split(" "),$=id=>document.getElementById(id);
const esc=s=>String(s??"").replace(/[&<>"']/g,c=>"&#"+c.charCodeAt(0)+";");
// row: date,flight,takeoff,below,ceil,vis,wind,gust,category,pattern,detail,codes,freezing,why,turbulence,severe,ts,chart
const R=D.rows,by=new Map();for(const r of R){if(!by.has(r[0]))by.set(r[0],[]);by.get(r[0]).push(r)}
const days=[...by.keys()].sort(),years=[...new Set(days.map(d=>+d.slice(0,4)))].sort((a,b)=>b-a);
const GO=new Map,N0=R.map(r=>r[3]<0),ON=id=>$(id).checked,LIM=id=>$(id).value===""?null:+$(id).value;
function judge(){const w=+$("swhere").value,wl=LIM("swind"),gl=LIM("sgust"),ts=ON("sts"),es=ON("sest"),du=ON("sdust");
 const why=(b,wd,gs)=>{const y=[];if(b&1<<w)y.push("Ceiling/visibility");if(b&8)y.push("Icing");if(b&16)y.push("Severe weather");if(b&32||es&&b&128)y.push("Turbulence");if(ts&&b&64)y.push("Thunderstorm");if(du&&b&256)y.push("Blowing dust");
  if(wl!=null&&wd!=null&&wd>wl||gl!=null&&(wd!=null||gs!=null)&&Math.max(gs??0,wd??0)>gl)y.push("ABQ takeoff wind");return y};
 R.forEach((r,i)=>{const k=r[29],y=why(r[28],k?.[2],k?.[3]);r[13]=y.join(", ");r[3]=y.length?1:N0[i]?-1:0});
 for(const[d,...g]of D.goes)GO.set(d,g.map(x=>why(x[1],x[2],x[3]).length?1:x[0]?0:-1));
 const x=[ts&&"a thunderstorm overhead at an airport",es&&"estimated severe turbulence",du&&"blowing dust",wl!=null&&`ABQ takeoff wind above ${wl} kt`,gl!=null&&`ABQ takeoff gust above ${gl} kt`].filter(Boolean);
 D.mins=`a ceiling below ${D.limits[0]} ft or visibility below ${D.limits[1]} miles (${["any of the three airports","ABQ, whole flight","ABQ at takeoff"][w]}), icing to the ground, severe weather, or severe turbulence reported`+(x.length?", plus "+x.join(", "):"");$("mins").textContent=D.mins;$("win").textContent=D.window}
const T=[["Below minimums","below minimums",r=>r[3]],["Gusts above 35 kt","with gusts above 35 kt",r=>r[7]>35?1:0],["Ceiling below 1,000 ft or visibility below 3 miles","with low ceilings or visibility",r=>/IFR/.test(r[8])&&r[8]!="MVFR"?1:0],["Thunderstorm overhead or nearby","with a thunderstorm overhead or nearby",r=>r[16]?1:0],["Thunderstorm overhead","with a thunderstorm overhead",r=>r[16]>1?1:0],["Blowing dust, reported or likely","with blowing dust",r=>r[31]?1:0],["Severe turbulence possible (estimate)","windy enough for severe turbulence",r=>/^Sev/.test(r[30])?1:0]];
$("measure").innerHTML=T.map((t,i)=>`<option value="${i}">${t[0]}</option>`).join("");
for(const id of["flight","dflt"])$(id).innerHTML+=D.flights.map((f,i)=>`<option value="${i}">${esc(f)}</option>`).join("");$("when").textContent=`${R.length.toLocaleString()} scheduled flights, ${D.start} to ${D.end}. Updated ${D.built}.`;
$("topft").textContent=D.top.toLocaleString();$("trk").textContent=D.turb[0];$("tsk").textContent=D.turb[1];if(D.note){$("note").textContent=D.note;$("note").hidden=false}
const pc=v=>v==null?"":v>0&&v<.0995?(v*100).toFixed(1)+"%":Math.round(v*100)+"%";
const rate=a=>a[1]?a[0]/a[1]:null;
function draw(){
 const t=T[+$("measure").value],f=+$("flight").value,mo=M.map(()=>[0,0]),pa=D.patterns.map(()=>[0,0]),ym={},slot={};
 for(const r of R){if(r[3]<0)continue;const v=t[2](r),m=+r[0].slice(5,7)-1,y=r[0].slice(0,4);
  const s=slot[m+"|"+r[1]]??=[0,0];s[0]+=v;s[1]++;
  if(f>=0&&r[1]!=f)continue;for(const a of [mo[m],r[9]>=0?pa[r[9]]:[0,0],ym[y+"|"+m]??=[0,0]]){a[0]+=v;a[1]++}}
 const best=Object.entries(slot).filter(([k,a])=>a[1]>=20&&(f<0||k.endsWith("|"+f))).sort((a,b)=>rate(b[1])-rate(a[1]))[0];
 if(best&&best[1][0]){const [m,g]=best[0].split("|");$("head").textContent=`${LONG[m]} ${D.flights[g].toLowerCase()} flights are most often ${t[1]}: ${pc(rate(best[1]))}`}else $("head").textContent="No flights "+t[1]+" in this data";
 const tot=mo.reduce((a,b)=>[a[0]+b[0],a[1]+b[1]],[0,0]);
 $("sub").textContent=`${tot[0].toLocaleString()} of ${tot[1].toLocaleString()} flights (${pc(rate(tot))||"0%"}), ${D.start} to ${D.end}`;
 const mx=Math.max(.001,...mo.map(a=>rate(a)||0));
 $("months").innerHTML=mo.map((a,i)=>`<div data-t="${LONG[i]}: ${a[0]} of ${a[1]} flights"><b>${pc(rate(a))}</b><i style="height:${(rate(a)||0)/mx*205}px"></i><span>${M[i]}</span></div>`).join("");
 const px=Math.max(.001,...pa.map(a=>rate(a)||0));
 $("pats").innerHTML=D.patterns.map((p,i)=>pa[i][1]?`<div class="row" data-t="${esc(p)}: ${pa[i][0]} of ${pa[i][1]} flights"><span>${esc(p)}</span><i style="width:${rate(pa[i])/px*100}%"></i><span><b>${pc(rate(pa[i]))}</b> <small>of ${pa[i][1].toLocaleString()}</small></span></div>`:"").join("");
 const hx=Math.max(.001,...Object.values(ym).filter(a=>a[1]>9).map(rate));
 const cell=(a,i,y)=>{if(!a||!a[1])return"<td></td>";const p=Math.min(1,rate(a)/hx);return`<td data-t="${LONG[i]} ${y}: ${a[0].toLocaleString()} of ${a[1].toLocaleString()} flights" style="background:color-mix(in oklab,#b52f18 ${Math.round(p*100)}%,var(--panel));${p>.72?"color:#fff":""}">${pc(rate(a))}</td>`};
 $("heat").innerHTML="<thead><tr><th>Year</th>"+M.map(m=>`<th>${m}</th>`).join("")+`</tr></thead><tbody><tr class="avg"><th>Average</th>${mo.map((a,i)=>cell(a,i,"average, all years")).join("")}</tr>`+years.map(y=>`<tr><th>${y}</th>`+M.map((m,i)=>cell(ym[y+"|"+i],i,y)).join("")+"</tr>").join("")+"</tbody>";
}
// row extras: 18 land,19 icing base,20 icing top,21 10k wind,22 upper flow,23 density alt,24 temp,25 icing to ground,26 icing report,27 per airport
const first=days[0],lastDay=days[days.length-1],W=["Sun","Mon","Tue","Wed","Thu","Fri","Sat"],dow=d=>W[new Date(d+"T12:00:00Z").getUTCDay()];
const shift=(d,n)=>{const t=new Date(d+"T12:00:00Z");t.setUTCDate(t.getUTCDate()+n);return t.toISOString().slice(0,10)};
const ce=v=>v==null?"":v>=99999?"none":v.toLocaleString()+" ft",kt=v=>v==null?"":v+" kt",ft=v=>v==null?"":v.toLocaleString()+" ft",yn=v=>["No data","No","Yes"][v+1];
const tk=k=>!k?"No report":[k[2]==null?"":k[2]==0?"calm":(k[1]==null?"variable ":String(k[1]).padStart(3,"0")+"\u00b0 ")+k[2]+" kt"+(k[3]?" gusting "+k[3]:""),k[4]==null?"":k[4]+" SM",k[5]==null?"":k[5]>=99999?"no ceiling":"ceiling "+ce(k[5])].filter(Boolean).join(", ")+` (${k[0]})`;
const chart=r=>`https://www.wpc.ncep.noaa.gov/archives/web_pages/sfc/sfc_archive_maps.php?arcdate=${r[17].slice(4,6)}/${r[17].slice(6,8)}/${r[17].slice(0,4)}&selmap=${r[17]}&maptype=namussfc`;
let list=null,from=lastDay,to=lastDay,turn=0;const cache={};
const month=k=>cache[k]??=(window.lockedGet?window.lockedGet("reports/"+k+".json"):fetch("reports/"+k+".json")).then(r=>{if(!r.ok)throw 0;return r.json()}).catch(()=>{delete cache[k];return null});
const span=()=>{if(list)return list;const o=[];for(let d=from;d<=to;d=shift(d,1))o.push(d);return o};
const picked=()=>{const f=+$("dflt").value;return span().flatMap(d=>by.get(d)||[]).filter(r=>f<0||r[1]==f)};
const HR=["Time","Wind from","Wind","Gust","Visibility","Ceiling","Sky","Weather","Temp","Dewpoint","Altimeter"];
const mins=t=>+t.slice(0,2)*60+ +t.slice(3),clock=m=>String(Math.floor(m/60)).padStart(2,"0")+":"+String(m%60).padStart(2,"0");
const wd=x=>x[3]==null?"":String(x[3]).padStart(3,"0")+"\u00b0";
const openAp=new Set;
async function show(){
 const me=++turn,ds=span(),L=picked(),one=ds.length==1;$("from").value=list?"":from;$("to").value=list?"":to;$("msg").textContent="";
 $("prev").disabled=!!list||from<=first;$("next").disabled=!!list||to>=lastDay;
 const low=L.filter(r=>r[3]==1).length;
 $("picked").innerHTML=`<b>${one?dow(ds[0])+", "+LONG[+ds[0].slice(5,7)-1]+" "+ +ds[0].slice(8)+", "+ds[0].slice(0,4):ds.length.toLocaleString()+" days"}</b>: ${L.length.toLocaleString()} scheduled flight${L.length==1?"":"s"}, ${low} below minimums`;
 if(!one){
  $("day").innerHTML=L.length?`<div class="scroll"><table class="grid"><thead><tr><th>Date</th><th>Flight</th><th>Below minimums</th><th>Ceiling</th><th>Visibility</th><th>Wind</th><th>Gust</th><th>Weather</th><th>Pattern</th><th>Freezing level</th></tr></thead><tbody>${L.slice(0,300).map(r=>`<tr class="${r[3]==1?"on":""}"><td><button data-d="${r[0]}">${dow(r[0])} ${r[0]}</button></td><td>${esc(D.flights[r[1]])} ${r[2]}</td><td>${yn(r[3])}${r[13]?": "+esc(r[13]):""}</td><td>${ce(r[4])}</td><td>${r[5]==null?"":r[5]+" SM"}</td><td>${kt(r[6])}</td><td>${kt(r[7])}</td><td>${esc(r[11])}</td><td>${esc(r[10])}</td><td>${ft(r[12])}</td></tr>`).join("")}</tbody></table></div>${L.length>300?`<p class="dim">Showing the first 300. The Excel download has all ${L.length.toLocaleString()}.</p>`:""}<p class="dim">Click a date to see everything for that day.</p>`:"<p>No scheduled flights on these dates.</p>";
  return;
 }
 const cards=L.map(r=>{const q=[["Weather checked",D.pad[r[1]].some(Boolean)?clock(mins(r[2])-D.pad[r[1]][0])+" to "+clock(mins(r[18])+D.pad[r[1]][1]):""],["Category",r[8]],["Pattern",r[10]],["Upper-level flow",r[22]],["ABQ at takeoff",tk(r[29])],["Ceiling",r[4]==null?"No data":ce(r[4])],["Visibility",r[5]==null?"No data":r[5]+" SM"],["Wind",kt(r[6])],["Gust",kt(r[7])],["Weather codes",r[11]],["Thunderstorm",["None","Nearby","Overhead"][r[16]]],["Freezing level",ft(r[12])],["Icing layer",r[19]==null?"None found":r[19]>D.top?"Only above "+ft(D.top):ft(r[19])+" to "+ft(r[20])],["Icing to the ground (est.)",r[25]?"Yes":"No"],["Icing pilot report",r[26]||"None"],["Turbulence pilot report",r[14]||"None"],["Turbulence estimate",r[30]||"Below moderate"],["Blowing dust",r[31]||"None"],["Severe weather",r[15]||"None"],["Wind near 10,000 ft",kt(r[21])],["Density altitude at ABQ",ft(r[23])],["High temp at ABQ",r[24]==null?"":r[24]+"\u00b0F"]].filter(x=>x[1]);
  return`<div class="f"><h3>${esc(D.flights[r[1]])}, ${r[2]} to ${r[18]}</h3><span class="tag ${r[3]==1?"bad":""}">${r[3]==1?"Below minimums: "+esc(r[13]):r[3]==0?"Within minimums":"No data"}</span><dl>${q.map(x=>`<dt>${x[0]}</dt><dd>${esc(x[1])}</dd>`).join("")}</dl><div class="scroll"><table class="grid"><thead><tr><th>Airport</th><th>Ceiling</th><th>Vis</th><th>Wind</th><th>Gust</th></tr></thead><tbody>${r[27].map((a,i)=>`<tr><td>${esc(D.sites[i])}</td><td>${a[5]?ce(a[0]):"No data"}</td><td>${a[1]??""}</td><td>${a[2]??""}</td><td>${a[3]??""}</td></tr>`).join("")}</tbody></table></div><a target="_blank" rel="noopener" href="${chart(r)}">Surface analysis chart</a></div>`}).join("");
 const top=cards?`<div class="day">${cards}</div>`:"<p>No scheduled flights on this day.</p>";
 if(!D.hosted){$("day").innerHTML=top+'<p class="dim">The live web page also lists every airport report for the day.</p>';return}
 $("day").innerHTML=top+'<p class="dim">Loading airport reports...</p>';
 const m=await month(ds[0].slice(0,7));if(me!=turn)return;
 const H=(m||[]).filter(x=>x[0]==+ds[0].slice(8));
 const inW=x=>L.some(r=>mins(x[1])>=mins(r[2])-D.pad[r[1]][0]&&mins(x[1])<=mins(r[18])+D.pad[r[1]][1]);
 $("day").innerHTML=top+(H.length?`<h3 class="sub">Every airport report that day</h3><p class="dim">Click an airport to open it. Local time. Shaded rows fall in a flight's weather window.</p>`+D.sites.map((n,k)=>{const Q=H.filter(x=>x[2]==k);
  return Q.length?`<details class="ap" data-k="${k}"${openAp.has(k)?" open":""}><summary>${esc(n)} <span>${Q.length} report${Q.length==1?"":"s"}</span></summary><div class="scroll"><table class="grid"><thead><tr>${HR.map(h=>`<th>${h}</th>`).join("")}</tr></thead><tbody>${Q.map(x=>`<tr class="${inW(x)?"on":""}"><td>${x[1]}</td><td>${wd(x)}</td><td>${kt(x[4])}</td><td>${kt(x[5])}</td><td>${x[6]==null?"":x[6]+" SM"}</td><td>${ce(x[7])}</td><td>${esc(x[8])}</td><td>${esc(x[9])}</td><td>${x[10]==null?"":x[10]+"\u00b0F"}</td><td>${x[11]==null?"":x[11]+"\u00b0F"}</td><td>${x[12]==null?"":x[12].toFixed(2)}</td></tr>`).join("")}</tbody></table></div></details>`:`<p class="ap"><b>${esc(n)}</b> <span class="dim">No reports on this day</span></p>`}).join(""):`<p class="dim">${m?"No airport reports on this day.":"The airport reports did not load. Refresh the page to try again."}</p>`);
 for(const e of $("day").querySelectorAll("details.ap"))e.ontoggle=()=>openAp[e.open?"add":"delete"](+e.dataset.k);
}
// ---- Excel writer (no outside library): sheets = [{name,widths,rows}], first row is the header
const X=v=>String(v).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,"").replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");
const colName=n=>{let s="";for(n++;n;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s};
const serial=d=>Math.round((Date.parse(d+"T00:00:00Z")-Date.UTC(1899,11,30))/864e5);
const crcT=Uint32Array.from({length:256},(_,n)=>{for(let k=0;k<8;k++)n=n&1?0xEDB88320^(n>>>1):n>>>1;return n>>>0});
const crc=b=>{let c=~0;for(let i=0;i<b.length;i++)c=crcT[(c^b[i])&255]^(c>>>8);return~c>>>0};
async function zip(files){
 const enc=new TextEncoder,parts=[],cen=[];let off=0,csz=0;
 for(const[n,t]of files){const name=enc.encode(n),raw=enc.encode(t),c=crc(raw);let body=raw,mth=0;
  if(window.CompressionStream)try{body=new Uint8Array(await new Response(new Blob([raw]).stream().pipeThrough(new CompressionStream("deflate-raw"))).arrayBuffer());mth=8}catch{body=raw;mth=0}
  const h=(sig,extra)=>{const b=new DataView(new ArrayBuffer(extra?46:30));let p=0;const w2=v=>{b.setUint16(p,v,true);p+=2},w4=v=>{b.setUint32(p,v,true);p+=4};w4(sig);if(extra)w2(20);w2(20);w2(0x800);w2(mth);w2(0);w2(33);w4(c);w4(body.length);w4(raw.length);w2(name.length);w2(0);if(extra){w2(0);w2(0);w2(0);w4(0);w4(off)}return new Uint8Array(b.buffer)};
  const lh=h(0x04034b50),ch=h(0x02014b50,true);parts.push(lh,name,body);cen.push(ch,name);csz+=ch.length+name.length;off+=lh.length+name.length+body.length}
 const e=new DataView(new ArrayBuffer(22));e.setUint32(0,0x06054b50,true);e.setUint16(8,files.length,true);e.setUint16(10,files.length,true);e.setUint32(12,csz,true);e.setUint32(16,off,true);
 return new Blob([...parts,...cen,new Uint8Array(e.buffer)],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
}
function sheet(s,sel){
 const out=s.rows.map((r,i)=>`<row r="${i+1}">`+r.map((v,j)=>{const a=colName(j)+(i+1);if(v==null||v==="")return"";if(i==0)return`<c r="${a}" s="1" t="inlineStr"><is><t>${X(v)}</t></is></c>`;if(v.date)return`<c r="${a}" s="2"><v>${serial(v.date)}</v></c>`;return typeof v=="number"?`<c r="${a}"${s.none&&s.none.includes(j)?' s="3"':""}><v>${v}</v></c>`:`<c r="${a}" t="inlineStr"><is><t xml:space="preserve">${X(v)}</t></is></c>`}).join("")+"</row>").join("");
 const end=colName(s.rows[0].length-1)+s.rows.length;
 return`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"${sel?' tabSelected="1"':""}><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${s.rows[0].map((_,j)=>`<col min="${j+1}" max="${j+1}" width="${s.widths[j]||12}" customWidth="1"/>`).join("")}</cols><sheetData>${out}</sheetData>${s.rows.length>1?`<autoFilter ref="A1:${end}"/>`:""}</worksheet>`;
}
function book(S){
 const R0='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',N="http://schemas.openxmlformats.org/",O=N+"officeDocument/2006/relationships",F='<font><sz val="10"/><name val="Arial"/></font>';
 return zip([["[Content_Types].xml",R0+`<Types xmlns="${N}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${S.map((_,i)=>`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")}</Types>`],
 ["_rels/.rels",R0+`<Relationships xmlns="${N}package/2006/relationships"><Relationship Id="rId1" Type="${O}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
 ["xl/workbook.xml",R0+`<workbook xmlns="${N}spreadsheetml/2006/main" xmlns:r="${O}"><sheets>${S.map((s,i)=>`<sheet name="${X(s.name)}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join("")}</sheets></workbook>`],
 ["xl/_rels/workbook.xml.rels",R0+`<Relationships xmlns="${N}package/2006/relationships">${S.map((_,i)=>`<Relationship Id="rId${i+1}" Type="${O}/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join("")}<Relationship Id="rId99" Type="${O}/styles" Target="styles.xml"/></Relationships>`],
 ["xl/styles.xml",R0+`<styleSheet xmlns="${N}spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="[&gt;=99999]&quot;none&quot;;#,##0"/></numFmts><fonts count="2">${F}<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Arial"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F3A5F"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment wrapText="1" vertical="center"/></xf><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`],
 ...S.map((s,i)=>[`xl/worksheets/sheet${i+1}.xml`,sheet(s,i==0)])]);
}
const MAXDAYS=732;
$("xl").onclick=async()=>{
 const ds=span(),L=picked(),b=$("xl"),say=t=>$("msg").textContent=t;if(!ds.length)return;b.disabled=true;
 try{
  say("Building the spreadsheet...");
  const fl={name:"Flights",widths:[11,6,11,9,9,11,24,11,18,30,14,10,10,9,9,16,12,12,12,12,12,12,14,28,28,28,12,12],none:[11],rows:[["Date","Day","Flight","Takeoff","Land","Below minimums","Which minimum","Flight category","Weather pattern","Pattern detail","Upper-level flow (500 mb)","Lowest ceiling (ft AGL)","Lowest visibility (SM)","Highest wind (kt)","Highest gust (kt)","Weather codes","Thunderstorm","Freezing level (ft MSL)","Icing layer base (ft MSL)","Icing layer top (ft MSL)","Wind near 10,000 ft (kt)","Icing to the ground (estimate)","Density altitude at ABQ (ft)","Worst turbulence pilot report","Worst icing pilot report","Severe weather","High temp at ABQ (F)",...D.sites.flatMap(n=>["ceiling (ft)","visibility (SM)","wind (kt)","gust (kt)","weather","reports used"].map(h=>n+" "+h)),"ABQ takeoff report time","ABQ takeoff wind from (deg)","ABQ takeoff wind (kt)","ABQ takeoff gust (kt)","ABQ takeoff visibility (SM)","ABQ takeoff ceiling (ft)","Turbulence estimate (from wind)","Blowing dust","Surface chart"]]};
  D.sites.forEach((_,i)=>fl.none.push(27+6*i));fl.none.push(27+6*D.sites.length+5);
  for(const r of L)fl.rows.push([{date:r[0]},dow(r[0]),D.flights[r[1]],r[2],r[18],yn(r[3]),r[13],r[8],D.patterns[r[9]]||"",r[10],r[22],r[4],r[5],r[6],r[7],r[11],["None","Nearby","Overhead"][r[16]],r[12],r[19],r[20],r[21],r[25]?"Yes":"No",r[23],r[14],r[26],r[15],r[24],...r[27].flat(),...(r[29]||["","","","","",""]),r[30]||"Below moderate",r[31]||"None",chart(r)]);
  const S=[fl];let note="";
  if(D.hosted&&ds.length<=MAXDAYS){
   const want=new Set(ds),hr={name:"Airport reports",widths:[11,8,9,11,9,9,11,11,30,12,9,10,10],none:[7],rows:[["Date","Time (local)","Airport","Wind from (deg)","Wind (kt)","Gust (kt)","Visibility (SM)","Ceiling (ft AGL)","Sky (hundreds of ft)","Weather","Temp (F)","Dewpoint (F)","Altimeter (in)"]]},ks=[...new Set(ds.map(d=>d.slice(0,7)))].filter(k=>k>=first.slice(0,7)&&k<=lastDay.slice(0,7));let miss=0;
   for(let i=0;i<ks.length;i+=6){say(`Loading airport reports, ${Math.min(i+6,ks.length)} of ${ks.length} months...`);const got=await Promise.all(ks.slice(i,i+6).map(month));got.forEach((m,n)=>{if(!m){miss++;return}for(const x of m){const d=ks[i+n]+"-"+String(x[0]).padStart(2,"0");if(want.has(d))hr.rows.push([{date:d},x[1],D.sites[x[2]],...x.slice(3)])}})}
   S.push(hr);if(miss)note=` ${miss} month${miss>1?"s":""} of airport reports did not load, so try again.`;
  }else note=D.hosted?" Airport reports are included for up to two years at a time.":" Airport reports are only included on the live web page.";
  S.push({name:"Notes",widths:[26,110],rows:[["Item","Detail"],["Days",ds.length==1?ds[0]:list?ds.length+" listed dates":ds[0]+" to "+ds[ds.length-1]],["Built from data updated",D.built],["Below minimums",D.mins],["Values","Flight values are the worst report from "+D.sites.join(", ")+". "+D.window+" Times are local."],["Turbulence and icing","Turbulence comes from pilot reports, so blanks do not mean smooth. Icing is an estimate."],["Sources","Iowa Environmental Mesonet and NOAA Weather Prediction Center"]]});
  const blob=await book(S),a=document.createElement("a");a.href=URL.createObjectURL(blob);a.download="ABQ_flight_weather_"+(ds.length==1?ds[0]:list?"selected_dates":ds[0]+"_to_"+ds[ds.length-1])+".xlsx";a.click();setTimeout(()=>URL.revokeObjectURL(a.href),3e4);
  say(`Downloaded ${L.length.toLocaleString()} flight${L.length==1?"":"s"}${S.length>2?" and "+(S[1].rows.length-1).toLocaleString()+" airport reports":""}.${note}`);
 }catch(e){say("The spreadsheet could not be built. Try fewer days.")}
 b.disabled=false;
};
const clamp=d=>d<first?first:d>lastDay?lastDay:d;
$("measure").onchange=$("flight").onchange=draw;$("dflt").onchange=show;
$("from").onchange=e=>{if(!e.target.value)return;const one=from==to||list;list=null;from=clamp(e.target.value);if(one||to<from)to=from;show()};
$("to").onchange=e=>{if(!e.target.value)return;if(list){list=null;from=clamp(e.target.value)}to=clamp(e.target.value);if(from>to)from=to;show()};
const go=d=>{list=null;from=to=clamp(d);show()};
$("prev").onclick=()=>go(shift(from,-1));$("next").onclick=()=>go(shift(to,1));
$("day").onclick=e=>{const d=e.target.dataset.d;if(d){go(d);$("picked").scrollIntoView({block:"center"})}};
$("uselist").onclick=()=>{const ok=new Set,bad=[];for(const t of $("list").value.split(/[\n,;]+/).map(x=>x.trim()).filter(Boolean)){let m=t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/),y,a,b;if(m)[,y,a,b]=m;else if(m=t.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4}|\d{2})$/)){[,a,b,y]=m;if(y.length==2)y="20"+y}
  const d=m&&`${y}-${a.padStart(2,"0")}-${b.padStart(2,"0")}`,v=d&&new Date(d+"T12:00:00Z");v&&!isNaN(v)&&v.toISOString().slice(0,10)==d&&d>=first&&d<=lastDay?ok.add(d):bad.push(t)}
 if(ok.size){list=[...ok].sort();show()}$("msg").textContent=bad.length?`Skipped ${bad.length} that are not dates in the data: ${bad.slice(0,4).join(", ")}`:ok.size?"":"Paste at least one date."};
$("clearlist").onclick=()=>{$("list").value="";if(list){list=null;show()}};
for(const id of["from","to"]){$(id).min=first;$(id).max=lastDay}
const tip=$("tip");document.addEventListener("pointermove",e=>{const x=e.target.closest?.("[data-t]");tip.style.display=x?"block":"none";if(x){tip.textContent=x.dataset.t;tip.style.left=Math.min(e.clientX+12,innerWidth-tip.offsetWidth-8)+"px";tip.style.top=Math.max(8,e.clientY-44)+"px"}});
document.addEventListener("pointerdown",e=>e.target.closest?.("[data-t]")||(tip.style.display="none"));
const save=(name,text,type)=>{const a=document.createElement("a");a.href=URL.createObjectURL(new Blob([text],{type}));a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),9e3)};
$("df").hidden=!D.findings;$("df").onclick=()=>save("ABQ_flight_weather_findings.txt",D.findings,"text/plain");
if(D.hosted&&location.protocol.startsWith("http")){
 $("dx").hidden=false;$("dx").onclick=async()=>{const a=document.createElement("a");a.download=D.xlsx;if(!window.lockedGet){a.href=D.xlsx;a.click();return}
  $("dx").disabled=true;try{const b=await(await window.lockedGet(D.xlsx)).arrayBuffer();a.href=URL.createObjectURL(new Blob([b],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}));a.click();setTimeout(()=>URL.revokeObjectURL(a.href),3e4)}catch{alert("The workbook did not load. Refresh the page and try again.")}$("dx").disabled=false};
 setInterval(async()=>{try{const r=await fetch("build.txt?"+Date.now(),{cache:"no-store"});if(r.ok&&(await r.text()).trim()!==D.stamp){if(window.lockedGet){$("note").textContent="Newer data is available. Refresh the page and sign in again to see it.";$("note").hidden=false}else location.reload()}}catch{}},3e5);
}
// ---- share of flights that may have been cancelled
$("pf").innerHTML=D.flights.map((f,i)=>`<label><input type="checkbox" id="pf${i}" checked> ${esc(f)}</label>`).join("");
$("per").innerHTML='<option value="all">All year</option>'+LONG.map((m,i)=>`<option value="${i}">${m}</option>`).join("")+'<option value="custom">Choose dates</option>';
$("cf").value=lastDay.slice(0,4)+"-01-01";$("ct").value=lastDay.slice(0,4)+"-01-31";
const bars=(a,mx)=>a.map(([n,v,t,k])=>`<div class="row" data-t="${esc(t)}"><span>${esc(n)}</span><i style="width:${v/mx*100}%"></i><span><b>${pc(v)||"0%"}</b> <small>${esc(k||"")}</small></span></div>`).join("");
const REASONS=["Ceiling/visibility","Icing","Severe weather","Turbulence","Thunderstorm","Blowing dust","ABQ takeoff wind"];
const add=(a,r)=>{a[0]+=r[3];a[1]++},of=a=>`${a[0].toLocaleString()} of ${a[1].toLocaleString()}`;
const weekNo=d=>Math.min(51,Math.floor((Date.parse(d)-Date.parse(d.slice(0,4)+"-01-01"))/6048e5));
const chosen=()=>{const F=D.flights.map((_,i)=>ON("pf"+i)),n=+$("pd").value;return R.filter(r=>r[3]>=0&&F[r[1]]&&(n>4||dow(r[0])!="Fri"))};
function monthTable(L){return LONG.map((_,m)=>{const q=L.filter(r=>+r[0].slice(5,7)==m+1),t=[0,0],f=D.flights.map(()=>[0,0]),y={},w=REASONS.map(()=>0);
 for(const r of q){add(t,r);add(f[r[1]],r);add(y[r[0].slice(0,4)]??=[0,0],r);if(r[3])REASONS.forEach((n,i)=>{if(r[13].includes(n))w[i]++})}
 const s=Object.entries(y).filter(([k])=>k+"-"+String(m+1).padStart(2,"0")<D.to.slice(0,7)).sort((a,b)=>rate(a[1])-rate(b[1])),top=Math.max(...w);
 return{t,f,y,w,lo:s[0],hi:s[s.length-1],why:top?REASONS.filter((_,i)=>w[i]==top).join(", "):""}})}
function share(){
 const L=chosen(),p=$("per").value,cu=p=="custom",a=$("cf").value.slice(5),b=$("ct").value.slice(5);
 for(const x of document.querySelectorAll(".cust"))x.hidden=!cu;
 for(const id of["pmore","pyears","pwhy","mt","pweeks"])$(id).textContent="";
 $("mx").disabled=!L.length;
 if(!L.length){$("pout").textContent="Pick at least one flight time.";return}
 if(cu&&!(a&&b)){$("pout").textContent="Pick a From and a To date.";return}
 const wrap=cu&&a>b,inP=r=>{if(p=="all")return true;const k=r[0].slice(5);return cu?(wrap?k>=a||k<=b:k>=a&&k<=b):+k.slice(0,2)==+p+1};
 const Y={},t=[0,0],w=REASONS.map(()=>0);
 for(const r of L)if(inP(r)){const y=+r[0].slice(0,4)-(wrap&&r[0].slice(5)<=b?1:0);add(t,r);add(Y[y]??=[0,0],r);if(r[3])REASONS.forEach((n,i)=>{if(r[13].includes(n))w[i]++})}
 if(!t[1]){$("pout").textContent="There are no flights on those dates.";return}
 const lb=y=>wrap?y+"-"+String(+y+1).slice(2):String(y),md=k=>LONG[+k.slice(0,2)-1]+" "+ +k.slice(3),K=Object.entries(Y),big=Math.max(...K.map(x=>x[1][1])),full=K.filter(x=>x[1][1]>=.8*big).sort((x,y)=>rate(x[1])-rate(y[1])),lo=full[0],hi=full[full.length-1];
 $("pout").textContent=`${pc(rate(t))} of flights ${p=="all"?"":cu?(a==b?"on "+md(a):"from "+md(a)+" to "+md(b))+" ":"in "+LONG[p]+" "}may have been cancelled by weather`;
 $("pmore").textContent=`That is ${of(t)} flights. By year, it ranged from ${pc(rate(lo[1]))} (${lb(lo[0])}) to ${pc(rate(hi[1]))} (${lb(hi[0])}). Federal holidays are left out.`;
 $("pyears").innerHTML=bars(K.reverse().map(([y,v])=>[lb(y),rate(v),`${lb(y)}: ${of(v)} flights`,of(v)]),Math.max(.001,...K.map(x=>rate(x[1]))));
 const W=REASONS.map((n,i)=>[n,w[i]/t[1],`${n}: ${w[i].toLocaleString()} of ${t[1].toLocaleString()} flights`,w[i].toLocaleString()+(w[i]==1?" flight":" flights")]).filter(x=>x[1]>0).sort((x,y)=>y[1]-x[1]);
 $("pwhy").innerHTML=W.length?bars(W,W[0][1]):"<p>No flights broke the criteria.</p>";
 const T=monthTable(L),mx=Math.max(.001,...T.flatMap(r=>[r.t,...r.f]).filter(v=>v[1]).map(rate)),c=v=>{if(!v[1])return"<td></td>";const q=rate(v)/mx;return`<td data-t="${of(v)} flights" style="background:color-mix(in oklab,#b52f18 ${Math.round(q*100)}%,var(--panel));${q>.72?"color:#fff":""}">${pc(rate(v))}</td>`};
 const all=T.reduce((x,r)=>[x[0]+r.t[0],x[1]+r.t[1]],[0,0]),ff=D.flights.map((_,i)=>T.reduce((x,r)=>[x[0]+r.f[i][0],x[1]+r.f[i][1]],[0,0]));
 $("mt").innerHTML=`<thead><tr>${["Month",...D.flights,"All flights","Flights","Lowest year","Highest year","Most common reason"].map(h=>`<th>${esc(h)}</th>`).join("")}</tr></thead><tbody>${T.map((r,m)=>`<tr><td>${LONG[m]}</td>${r.f.map(c).join("")}${c(r.t)}<td>${of(r.t)}</td><td>${r.lo?pc(rate(r.lo[1]))+" ("+r.lo[0]+")":""}</td><td>${r.hi?pc(rate(r.hi[1]))+" ("+r.hi[0]+")":""}</td><td>${esc(r.why)}</td></tr>`).join("")}</tbody><tfoot><tr>${["Year",...ff.map(v=>pc(rate(v))),pc(rate(all)),of(all),"","",""].map(x=>`<td><b>${x}</b></td>`).join("")}</tr></tfoot>`;
 const Z=Array.from({length:52},()=>[0,0]);for(const r of L)add(Z[weekNo(r[0])],r);const zx=Math.max(.001,...Z.map(v=>rate(v)||0));
 $("pweeks").innerHTML=Z.map((v,i)=>{const d=shift("2025-01-01",i*7),e=i==51?"2025-12-31":shift(d,6),n=k=>M[+k.slice(5,7)-1]+" "+ +k.slice(8);return`<div data-t="${n(d)} to ${n(e)}: ${pc(rate(v))}, ${of(v)} flights"><i style="height:${(rate(v)||0)/zx*120}px"></i><span>${i%9==0?M[+d.slice(5,7)-1]:""}</span></div>`}).join("");
}
$("mx").onclick=async()=>{
 const L=chosen();if(!L.length)return;const r1=v=>v[1]?Math.round(v[0]/v[1]*1000)/10:"",T=monthTable(L),ys=[...new Set(L.map(r=>r[0].slice(0,4)))].sort(),sum=k=>T.reduce((x,r)=>{const v=k(r);return v?[x[0]+v[0],x[1]+v[1]]:x},[0,0]),all=sum(r=>r.t);
 const S=[{name:"By month",widths:[12,...D.flights.map(()=>14),14,16,12,30],rows:[["Month",...D.flights.map(f=>f+" (%)"),"All flights (%)","May have been cancelled","Flights","Most common reason"],...T.map((r,m)=>[LONG[m],...r.f.map(r1),r1(r.t),r.t[0],r.t[1],r.why]),["Year",...D.flights.map((_,i)=>r1(sum(r=>r.f[i]))),r1(all),all[0],all[1],""]]},
 {name:"By year and month",widths:[10],rows:[["Year (%)",...M,"Year"],...ys.map(y=>[+y,...T.map(r=>r.y[y]?r1(r.y[y]):""),r1(sum(r=>r.y[y]))])]},
 {name:"By reason",widths:[12,...REASONS.map(()=>18)],rows:[["Month (%)",...REASONS],...T.map((r,m)=>[LONG[m],...r.w.map(n=>r1([n,r.t[1]]))]),["Year",...REASONS.map((_,i)=>r1([T.reduce((x,r)=>x+r.w[i],0),all[1]]))]]},
 {name:"Notes",widths:[24,110],rows:[["Item","Detail"],["What this shows","The share of past flights that broke at least one weather criterion. It is not a record of actual cancellations."],["Weather criteria",D.mins],["Flights",D.flights.filter((_,i)=>ON("pf"+i)).join(", ")+", "+($("pd").value=="4"?"Monday to Thursday":"Monday to Friday")+", federal holidays left out"],["Dates",`${D.start} to ${D.end}`],["Reasons","A flight can have more than one reason."],["Sources","Iowa Environmental Mesonet and NOAA Weather Prediction Center"]]}];
 const a=document.createElement("a");a.href=URL.createObjectURL(await book(S));a.download="ABQ_weather_cancel_percentages.xlsx";a.click();setTimeout(()=>URL.revokeObjectURL(a.href),3e4)};
// ---- chosen start date and number of weeks, compared across years
{let d=D.today;while(dow(d)!="Mon")d=shift(d,1);$("ps").value=d}
function period(){
 const st=$("ps").value,w=Math.round(+$("pw").value),L=chosen(),by1={};
 for(const id of["vmore","vyears","vrank","vweeks","vbest"])$(id).textContent="";
 if(!L.length){$("vout").textContent="Pick at least one flight time in the section above.";return}
 if(!st||!(w>=1&&w<=26)){$("vout").textContent="Pick a start date and 1 to 26 weeks.";return}
 for(const r of L)add(by1[r[0]]??=[0,0],r);
 const len=w*7,y0=+D.from.slice(0,4),y1=+D.to.slice(0,4),sum=a=>a.reduce((x,v)=>[x[0]+v[1][0],x[1]+v[1][1]],[0,0]);
 const past=md=>{const o=[];for(let y=y0;y<=y1;y++){let d=y+"-"+(md=="02-29"?"02-28":md);const e=shift(d,len-1);if(d<D.from||e>D.to)continue;const t=[0,0];for(;d<=e;d=shift(d,1)){const v=by1[d];if(v){t[0]+=v[0];t[1]+=v[1]}}if(t[1])o.push([y,t])}return o};
 const Y=past(st.slice(5)),nm=d=>M[+d.slice(5,7)-1]+" "+ +d.slice(8),lg=d=>LONG[+d.slice(5,7)-1]+" "+ +d.slice(8),en=shift(st,len-1);
 if(!Y.length){$("vout").textContent="There is not enough past data for these dates.";return}
 const sp=en.slice(0,4)>st.slice(0,4),lb=y=>sp?y+"-"+String(y+1).slice(2):String(y),t=sum(Y),o=[...Y].sort((a,b)=>rate(a[1])-rate(b[1])),lo=o[0],hi=o[o.length-1];
 $("vout").textContent=`${pc(rate(t))} of flights from ${lg(st)} to ${lg(en)} may have been cancelled by weather`;
 $("vmore").textContent=`That is ${of(t)} flights over ${Y.length} years. By year, it ranged from ${pc(rate(lo[1]))} (${lb(lo[0])}) to ${pc(rate(hi[1]))} (${lb(hi[0])}). Federal holidays are left out.`;
 $("vyears").innerHTML=bars([...Y].reverse().map(([y,v])=>[lb(y),rate(v),`${lb(y)}: ${of(v)} flights`,of(v)]),Math.max(.001,rate(hi[1])));
 const K=Array.from({length:52},(_,i)=>{const d=shift("2025-01-01",i*7),q=past(d.slice(5)),v=sum(q);return{d,v,p:rate(v)||0,h:Math.max(0,...q.map(x=>rate(x[1])))}}),mx=Math.max(.001,...K.map(k=>k.p));
 const day=Math.round((Date.parse("2025-"+(st.slice(5)=="02-29"?"02-28":st.slice(5)))-Date.parse("2025-01-01"))/864e5),sel=Math.min(51,Math.round(day/7));
 $("vrank").textContent=`Share of flights that may have been cancelled in a ${w}-week period, by the week it starts. The dark bar is nearest your start date.`;
 $("vweeks").innerHTML=K.map((k,i)=>`<div data-t="Starting ${nm(k.d)}: ${pc(k.p)}, ${of(k.v)} flights. Highest year ${pc(k.h)}"><i class="${i==sel?"sel":""}" style="height:${k.p/mx*120}px"></i><span>${i%9==0?M[+k.d.slice(5,7)-1]:""}</span></div>`).join("");
 const z=[...K].sort((a,b)=>a.p-b.p),li=a=>a.map(k=>`${nm(k.d)} (${pc(k.p)})`).join(", ");
 $("vbest").textContent=`Lowest when starting: ${li(z.slice(0,4))}. Highest: ${li(z.slice(-4).reverse())}.`;
}
// ---- plan by month
const OFF=new Set(D.off),nd=d=>{const w=new Date(d+"T12:00:00Z").getUTCDay();return w>0&&w<=+$("pd").value&&!OFF.has(d)};
{const y=+D.today.slice(0,4),n=+D.today.slice(5,7)>9?y+1:y;$("my").innerHTML=[0,1,2,3].map(i=>`<option${y+i==n?" selected":""}>${y+i}</option>`).join("")}
const goals=Array(12).fill(40);let planRows=[];
const two=D.gotimes.length==2,SL=[...(two?[-1]:[]),...D.flights.keys()],sn=k=>k<0?"Early morning":D.flights[k],ln=k=>sn(k)+" line",count=Q=>Q.filter(Boolean).length,flies=(k,d)=>D.fri[Math.max(k,0)]||dow(d)!="Fri";
// one time of day on one past day: [cancelled, judged]
function dayLine(d,k,n){const v=k<0?GO.get(d)?.[0]??-1:(by.get(d)||[]).find(x=>x[1]==k)?.[3]??-1;return v<0?[0,0]:[n*v,n]}
const lines=LONG.map(()=>SL.map(k=>k<0?0:1));
const slotsIn=(d,e,Q)=>{let n=0;for(;d<=e;d=shift(d,1))if(nd(d))Q.forEach((c,i)=>{if(flies(SL[i],d))n+=c});return n};
const last=(y,m)=>shift(m==11?(+y+1)+"-01-01":y+"-"+String(m+2).padStart(2,"0")+"-01",-1),p2=n=>String(n).padStart(2,"0");
function monthly(){
 const y=$("my").value;planRows=[];
 const past=LONG.map(()=>({}));
 for(const d of days){if(!nd(d)||d.slice(0,7)>=D.to.slice(0,7))continue;const m=+d.slice(5,7)-1,a=past[m][d.slice(0,4)]??=[0,0];lines[m].forEach((n,i)=>{if(n){const v=dayLine(d,SL[i],n);a[0]+=v[0];a[1]+=v[1]}})}
 for(let m=0;m<12;m++){
  const h=Object.entries(past[m]).filter(x=>x[1][1]).map(([k,v])=>[k,rate(v),v[0],v[1]]);
  const s=h.map(x=>x[1]).sort((a,b)=>a-b),t=h.reduce((a,x)=>[a[0]+x[2],a[1]+x[3]],[0,0]);
  const avg=t[1]?t[0]/t[1]:0,p80=s.length?s[Math.ceil(.8*s.length)-1]:0,wst=s.length?s[s.length-1]:0,g=goals[m],up=p=>p>=1?Infinity:Math.ceil(g/(1-p)-1e-9);
  const sl=slotsIn(y+"-"+p2(m+1)+"-01",last(y,m),lines[m]);planRows.push({m,g,L:lines[m],sl,avg,p80,wst,need:up(p80),bad:up(wst),can:Math.floor(sl*(1-p80)+1e-9)})}
 const fits=r=>r.need<=r.sl,cells=r=>[count(r.L),fits(r)?`<b>${r.need}</b>`:r.sl?`<b>All ${r.sl}</b>`:"<b>0</b>",fits(r)?String(r.g):`<b>${r.can} (${r.g-r.can} short)</b>`,r.sl,r.sl?pc(r.avg)||"0%":""];
 if(!$("g0"))$("pt").innerHTML=`<thead><tr><th colspan="2"></th><th colspan="${SL.length}" class="grp">Flights per line (0 = no line)</th><th></th><th colspan="3" class="grp">Total flights in the month</th><th></th></tr><tr>${["Month","Flights needed",...SL.map(ln),"Lines a day","Flights to schedule","Should get done","Room for","Usual weather loss"].map(h=>`<th>${esc(h)}</th>`).join("")}</tr></thead><tbody>${planRows.map(r=>`<tr class="${fits(r)?"":"on"}"><td>${LONG[r.m]}</td><td><input type="number" class="goal" id="g${r.m}" aria-label="Flights needed in ${LONG[r.m]}" min="0" max="5000" value="${r.g}"></td>${r.L.map((n,k)=>`<td><input type="number" class="ln" id="L${r.m}_${k}" aria-label="Flights per line, ${esc(ln(SL[k]).toLowerCase())}, in ${LONG[r.m]}" min="0" max="10" value="${n}"></td>`).join("")}${cells(r).map(c=>`<td>${c}</td>`).join("")}</tr>`).join("")}</tbody><tfoot><tr></tr></tfoot>`;
 else planRows.forEach(r=>{const q=$("g"+r.m),tr=q.closest("tr");if(q!==document.activeElement)q.value=r.g;r.L.forEach((n,k)=>{const e=$(`L${r.m}_${k}`);if(e!==document.activeElement)e.value=n});tr.className=fits(r)?"":"on";cells(r).forEach((c,i)=>tr.cells[i+2+r.L.length].innerHTML=c)});
 const sum=f=>planRows.reduce((a,r)=>a+f(r),0),G=sum(r=>r.g),N=sum(r=>fits(r)?r.need:r.sl),done=sum(r=>fits(r)?r.g:r.can),short=planRows.filter(r=>!fits(r));
 $("pt").tFoot.rows[0].innerHTML=["Year",G,...SL.map(()=>""),"",N,done,sum(r=>r.sl),""].map(c=>`<td><b>${c.toLocaleString()}</b></td>`).join("");
 $("mout").textContent=short.length?`Your ${y} goal is ${G.toLocaleString()} flights. Expect to finish about ${done.toLocaleString()}.`:`Schedule ${N.toLocaleString()} flights in ${y} to finish ${G.toLocaleString()}.`;
 $("mnote").textContent=short.length?`${short.length==12?"No month has":short.length==1?LONG[short[0].m]+" does not have":short.length+" months (shaded) do not have"} enough room for the goal${short.length==12?"":", even flying every one"}. Lower the goal, add a line, or add flights per line.`:"Every month has enough room.";
}
$("my").onchange=()=>monthly();
$("mg").onchange=()=>{const v=Math.round(+$("mg").value);if($("mg").value!==""&&v>=0&&v<=5000){goals.fill(v);monthly()}};
$("pt").onchange=e=>{const q=e.target,v=Math.round(+q.value),ok=q.value!==""&&v>=0;
 if(q.classList.contains("goal")){const m=+q.id.slice(1);if(ok&&v<=5000)goals[m]=v;q.value=goals[m]}
 else if(q.classList.contains("ln")){const[m,k]=q.id.slice(1).split("_").map(Number);if(ok&&v<=10)lines[m][k]=v;q.value=lines[m][k]}else return;monthly()};
$("px").onclick=async()=>{if(!planRows.length)return;const y=$("my").value,r2=v=>Math.round(v*1000)/10;
 const ok=r=>r.need<=r.sl,T=f=>planRows.reduce((a,r)=>a+f(r),0),nd2=r=>ok(r)?r.need:r.sl,dn=r=>ok(r)?r.g:r.can;
 const S=[{name:"Monthly plan",widths:[12,12,...SL.map(()=>16),12,12,12,10,12,14,18],rows:[["Month","Flights needed",...SL.map(k=>ln(k)+": flights per line"),"Lines a day","Flights to schedule","Should get done","Short by","Room for","Usual weather loss (%)","Worst year loss (%)"],...planRows.map(r=>[LONG[r.m],r.g,...r.L,count(r.L),nd2(r),dn(r),r.g-dn(r),r.sl,r2(r.avg),r2(r.wst)]),["Year",T(r=>r.g),...SL.map(()=>""),"",T(nd2),T(dn),T(r=>r.g-dn(r)),T(r=>r.sl)]]},
 {name:"Notes",widths:[24,110],rows:[["Item","Detail"],["Year planned",y],["Flight line","One launch time: early morning, morning, afternoon or night"],["Flights per line","How many flights go on that line. 0 means the line is not flown."],["Days and times",`${$("pd").value=="4"?"Monday to Thursday":"Monday to Friday"}. ${$("pnote").textContent}`],["Flights to schedule","Enough to finish the flights needed in at least 8 of every 10 past years, or every open flight time if there is not enough room"],["Should get done","Held up in at least 8 of every 10 past years"],["Lost to weather",D.mins],["Left out","Federal holidays. Maintenance and crew limits are not counted."],["Past data",`${D.start} to ${D.end}`]]}];
 const a=document.createElement("a");a.href=URL.createObjectURL(await book(S));a.download=`ABQ_flight_plan_${y}.xlsx`;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),3e4)};
// ---- would an extra flight line help?
{const y=+D.today.slice(0,4)+(D.today.slice(5)>"09-15"?1:0);$("xf").value=y+"-07-01";$("xt").value=y+"-09-15"}
const early=two?`The early morning line is ${D.gotimes[0].join(" to ")}, landing ${D.gap} minutes before the normal ${D.gotimes[1][0]} takeoff. `:"";
$("goes").textContent=early+"Flights on the same line share the same weather, so they are usually cancelled together. Night lines are Monday to Thursday. Federal holidays are left out. Crews, maintenance and turnaround time are not counted.";
$("pnote").textContent=early+"Flights on the same line share the same weather, so they are usually cancelled together. Night lines are Monday to Thursday.";
$("xin").innerHTML=`<thead><tr><th>Flights per line</th>${SL.map(k=>`<th>${esc(ln(k))}</th>`).join("")}</tr></thead><tbody>${[["Now","xa"],["Change to","xb"]].map(([t,p])=>`<tr><td><b>${t}</b></td>${SL.map((k,i)=>`<td><input type="number" class="ln" id="${p}${i}" aria-label="${t}: flights per line, ${esc(ln(k).toLowerCase())}" min="0" max="10" value="${k<0&&p=="xa"?0:1}"></td>`).join("")}</tr>`).join("")}</tbody>`;
function lineup(){
 const a=$("xf").value,b=$("xt").value,get=p=>SL.map((_,i)=>{const v=$(p+i).value,n=+v;return v!==""&&Number.isInteger(n)&&n>=0&&n<=10?n:-1}),U=get("xa"),L=get("xb");
 $("xmore").textContent=$("xtab").innerHTML="";
 if(!a||!b||a>b||shift(a,365)<b){$("xout").textContent="Pick a From date and a later To date, up to a year apart.";return}
 if(U.includes(-1)||L.includes(-1)){$("xout").textContent="Enter 0 to 10 flights per line.";return}
 const sp=b.slice(0,4)-a.slice(0,4),t=SL.map(()=>[0,0]);let yrs=0;
 const fix=(y,d)=>y+"-"+(d.slice(5)=="02-29"?"02-28":d.slice(5));
 for(let y=+D.from.slice(0,4);y<=+D.to.slice(0,4);y++){let d=fix(y,a);const e=fix(y+sp,b);if(d<D.from||e>D.to)continue;yrs++;
  for(;d<=e;d=shift(d,1))if(by.has(d)&&nd(d))SL.forEach((k,i)=>{const v=dayLine(d,k,1);t[i][0]+=v[0];t[i][1]+=v[1]})}
 const p=t.map(x=>rate(x)||0),dayN=SL.map(()=>0);
 for(let d=a;d<=b;d=shift(d,1))if(nd(d))SL.forEach((k,i)=>{if(flies(k,d))dayN[i]++});
 if(!yrs||!dayN.some(Boolean)){$("xout").textContent="There are no past flights to compare on those dates.";return}
 const tot=Q=>Q.reduce((s,n,i)=>[s[0]+n*dayN[i],s[1]+n*dayN[i]*(1-p[i])],[0,0]),A=tot(U),B=tot(L),da=Math.round(A[1]),dbn=Math.round(B[1]),df=dbn-da,md=d=>LONG[+d.slice(5,7)-1]+" "+ +d.slice(8);
 $("xout").textContent=String(L)==String(U)?"Both lineups are the same. Change a number to compare.":df==0?`About the same number of flights would get done from ${md(a)} to ${md(b)}`:`About ${Math.abs(df).toLocaleString()} ${df>0?"more":"fewer"} flights would get done from ${md(a)} to ${md(b)}`;
 $("xmore").textContent=`Based on ${yrs} past years.`;
 const c=(n,i)=>n?`${n} flight${n==1?"":"s"} per line, ${pc(p[i])||"0%"} cancelled`:"No line",lost=(x,d)=>`${(x[0]-d).toLocaleString()} (${x[0]?pc((x[0]-x[1])/x[0])||"0%":"0%"})`;
 $("xtab").innerHTML=`<thead><tr><th></th><th>Now</th><th>Change to</th></tr></thead><tbody>${SL.map((k,i)=>`<tr><td>${esc(ln(k))}</td><td>${c(U[i],i)}</td><td>${c(L[i],i)}</td></tr>`).join("")}<tr><td>Lines a day</td><td>${count(U)}</td><td>${count(L)}</td></tr><tr><td>Total flights scheduled</td><td>${A[0].toLocaleString()}</td><td>${B[0].toLocaleString()}</td></tr><tr><td>May be cancelled by weather</td><td>${lost(A,da)}</td><td>${lost(B,dbn)}</td></tr><tr><td><b>Likely to get done</b></td><td><b>${da.toLocaleString()}</b></td><td><b>${dbn.toLocaleString()}</b></td></tr></tbody>`;
}
$("xf").onchange=$("xt").onchange=$("xin").onchange=lineup;
// ---- best recommendation: is an early morning flight better than the afternoon flight?
const words=a=>a.length<2?a.join(""):a.slice(0,-1).join(", ")+" and "+a[a.length-1];
function recommend(){
 const M=LONG.map(()=>({t:D.flights.map(()=>[0,0]),two:[0,0],y:{}})),add=(a,v)=>{a[0]+=v[0];a[1]+=v[1]};
 for(const d of days){if(!nd(d)||d.slice(0,7)>=D.to.slice(0,7))continue;const m=M[+d.slice(5,7)-1],v=D.flights.map((_,k)=>dayLine(d,k,1));v.forEach((x,k)=>add(m.t[k],x));
  if(!two)continue;const e=GO.get(d)?.[0]??-1;if(e<0)continue;add(m.two,[e,1]);if(v[1][1])m.y[d.slice(0,4)]=(m.y[d.slice(0,4)]||0)+v[1][0]-e}
 const R=M.map((m,i)=>{const Y=Object.values(m.y),gain=Y.length?Y.reduce((a,b)=>a+b,0)/Y.length:0,won=Y.filter(x=>x>0).length,p=m.t.map(rate),ok=p.filter(x=>x!=null),lo=Math.min(...ok),b=D.flights.filter((_,k)=>p[k]!=null&&p[k]<=lo+.01+1e-9);
  return{i,p,two:rate(m.two),gain,won,n:Y.length,mv:Y.length>=5&&gain>=1-1e-9&&won>=Y.length*2/3-1e-9,best:!ok.length?"No data":b.length==ok.length?"Any, about the same":words(b.map((x,j)=>j?x.toLowerCase():x))}});
 const mv=R.filter(r=>r.mv),yr=D.flights.map((f,k)=>[f,rate(M.reduce((a,m)=>[a[0]+m.t[k][0],a[1]+m.t[k][1]],[0,0]))]).filter(x=>x[1]!=null).sort((a,b)=>a[1]-b[1]),n1=x=>(x>0?"+":"")+(Math.round(x*10)/10||0).toFixed(1);
 $("rout").textContent=mv.length==12?"Fly an early morning line instead of the afternoon line all year.":mv.length?`In ${words(mv.map(r=>LONG[r.i]))}, fly an early morning line instead of the afternoon line. Keep the usual lines the rest of the year.`:"Keep the usual lines all year.";
 $("rmore").textContent=(mv.length?`That is the same number of lines a day. With 1 flight per line, weather would have cancelled about ${Math.round(mv.reduce((a,r)=>a+r.gain,0))} fewer flights a year. With 2 or 3 flights per line, multiply that by 2 or 3.`:two?"No month would reliably save a flight by trading the afternoon line for an early morning line.":"")+(yr.length?` Over the whole year, weather may have cancelled ${words(yr.map(([f,p])=>`${pc(p)} of ${f.toLowerCase()} flights`))}.`:"");
 $("rtab").innerHTML=`<thead><tr>${["Month","Recommendation","Best time for must-fly flights",...(two?["Early morning cancelled"]:[]),...D.flights.map(f=>f+" cancelled"),...(two?["Flights saved (1 flight per line)","Years it helped"]:[])].map(h=>`<th>${esc(h)}</th>`).join("")}</tr></thead><tbody>${R.map(r=>`<tr class="${r.mv?"on":""}"><td>${LONG[r.i]}</td><td>${r.mv?"<b>Early morning line, no afternoon line</b>":"Usual lines"}</td><td>${esc(r.best)}</td>${two?`<td>${pc(r.two)}</td>`:""}${r.p.map(p=>`<td>${pc(p)}</td>`).join("")}${two?`<td>${r.n?n1(r.gain):""}</td><td>${r.won} of ${r.n}</td>`:""}</tr>`).join("")}</tbody>`;
 $("rnote").textContent=(two?`The early morning line is ${D.gotimes[0].join(" to ")}, before the normal ${D.gotimes[1].join(" to ")} line. A month is recommended for the trade only if it would have saved at least 1 flight a month (with 1 flight per line) on average and helped in at least 2 of every 3 past years. `:"")+"This changes with the weather criteria and days you choose. It looks only at past weather, not crews, maintenance or training needs, and is not a forecast.";
}
// ---- streaks: a bad day has at least one flight that may have been cancelled
function streaks(){
 const B=new Map;for(const d of days){const v=by.get(d).filter(r=>r[3]>=0);if(v.length)B.set(d,v.some(r=>r[3]==1))}
 const ds=[...B.keys()],bad=ds.filter(d=>B.get(d)),base=bad.length/ds.length,rt=a=>a.length?a.filter(Boolean).length/a.length:0;
 const after=d=>shift(d,1),nx=ds.filter(d=>B.has(after(d))),A=nx.filter(d=>B.get(d)).map(d=>B.get(after(d))),G=nx.filter(d=>!B.get(d)).map(d=>B.get(after(d)));
 const pair=(i,j)=>{const o=[];for(const d of days){const L=by.get(d),a=L.find(r=>r[1]==i),b=L.find(r=>r[1]==j);if(a&&b&&a[3]==1&&b[3]>=0)o.push(b[3]==1)}return o};
 $("stext").textContent=bad.length?`A bad day has at least one flight that may have been cancelled by weather. That is ${pc(base)} of flying days. After a bad day, the next day was also bad ${pc(rt(A))||"0%"} of the time, compared with ${pc(rt(G))||"0%"} after a good day.`:"No flights broke the criteria with these settings.";
 const X=[["Next day, after a bad day",A],["Next day, after a good day",G],["Afternoon, after a bad morning",pair(0,1)],["Night, after a bad afternoon",pair(1,2)]];
 $("snext").innerHTML=bars(X.map(([n,a])=>[n,rt(a),`${a.filter(Boolean).length} of ${a.length} times`,`of ${a.length.toLocaleString()}`]),Math.max(.001,...X.map(x=>rt(x[1]))));
 const runs=[];let c=[];for(const d of[...ds,null])if(d&&B.get(d))c.push(d);else{if(c.length)runs.push(c);c=[]}
 const H=[1,2,3,4].map(n=>runs.filter(r=>n<4?r.length==n:r.length>3).length),tot=runs.length||1;
 $("sruns").innerHTML=bars(H.map((h,i)=>[["1 flying day","2 in a row","3 in a row","4 or more"][i],h/tot,`${h} of ${runs.length} streaks`,h+" times"]),Math.max(.001,...H.map(h=>h/tot)));
 runs.sort((a,b)=>b.length-a.length);$("slong").textContent=runs.length?`Longest: ${runs.slice(0,3).map(r=>r.length==1?r[0]:`${r.length} flying days, ${r[0]} to ${r[r.length-1]}`).join("; ")}. Weekends do not break a streak.`:"";
}
if(window.lockedGet)addEventListener("pageshow",e=>{if(e.persisted)location.reload()});
$("sts").checked=D.ts;$("swhere").value=D.where;
const all=()=>{judge();draw();show();share();period();monthly();recommend();lineup();streaks()};
for(const id of["swhere","swind","sgust","sts","sest","sdust"])$(id).onchange=all;
for(const id of["per","cf","ct","pd",...D.flights.map((_,i)=>"pf"+i)])$(id).onchange=()=>{share();period();monthly();recommend();lineup()};
for(const id of["ps","pw"])$(id).onchange=period;
all();
}</script></body></html>
'''


def main():
    p = argparse.ArgumentParser(description="ABQ flight weather history")
    p.add_argument("--start", type=date.fromisoformat, default=START)
    p.add_argument("--end", type=date.fromisoformat, default=datetime.now(TZ).date() - timedelta(days=1))
    p.add_argument("--output", default=OUTPUT)
    p.add_argument("--backfill", action="store_true", help="go one year at a time, newest first, and write PROGRESS.md")
    p.add_argument("--push", action="store_true", help="with --backfill, save each year to GitHub as it finishes")
    p.add_argument("--refresh", action="store_true", help="download years that are already saved again")
    a = p.parse_args()
    publish, password = os.environ.get("PUBLISH_SITE", "").strip().lower(), os.environ.get("SITE_PASSWORD", "")
    if publish not in ("", "no", "yes", "locked"):
        sys.exit("The PUBLISH_SITE variable must be yes, locked or no.")
    if publish == "locked" and len(password) < 14:
        sys.exit("PUBLISH_SITE is locked, but the SITE_PASSWORD secret is missing or shorter than 14 characters. Nothing was published.")
    locked, settings = publish == "locked", os.environ.get("FLIGHT_SETTINGS", "")
    if settings.strip():
        apply_settings(settings)
    elif locked:
        sys.exit("The FLIGHT_SETTINGS secret is missing. Nothing was published.")
    else:
        print("Using the SAMPLE flight times and minimums. Set FLIGHT_SETTINGS to use real ones.")
    if locked and Path(OUTCOME_FILE).exists():
        sys.exit(f"{OUTCOME_FILE} is in this public repository, where anyone can read it. Delete it, then run again. Nothing was published.")
    global refresh
    refresh = a.refresh
    if a.end < a.start:
        sys.exit("The end date is before the start date.")
    if a.backfill:
        backfill(a.start, a.end, a.push, locked)
        print("\n===== Building the workbook =====", flush=True)
    rows = build_rows(a.start, a.end)
    if not any(w["n"] for q in rows for w in q["sites"].values()):
        sys.exit("No weather reports were downloaded, so no workbook was written. Try again later.")
    print("Writing results")
    load_outcomes(rows)
    if locked:          # nothing readable is written outside the encrypted page
        write_site(rows, a.start, a.end, password)
    else:
        write_weather_workbook(rows, a.output, a.start, a.end)
        write_findings(rows, FINDINGS, a.start, a.end)
        write_dashboard(rows, DASHBOARD, findings=Path(FINDINGS).read_text(encoding="utf-8"), covered=a.end)
        if publish == "yes":
            write_site(rows, a.start, a.end)
    for q in problems:
        print("WARNING, missing:", q)
    print("Done. The locked page is ready to publish." if locked else f"Done: {a.output}")


if __name__ == "__main__":
    main()
