#!/usr/bin/env python3
"""
ABQ-area helicopter flight weather history -> Excel

Downloads archived airport reports (ABQ, Double Eagle, Belen) and Albuquerque
weather-balloon soundings from the Iowa Environmental Mesonet, finds the worst
conditions during every scheduled flight window, and writes one workbook.

    pip install xlsxwriter openpyxl tzdata
    python abq_flight_weather.py                     full history to yesterday
    python abq_flight_weather.py --backfill          one year at a time, newest first
    python abq_flight_weather.py --start 2025-01-01 --end 2025-03-31

Downloads are kept in data/ so later runs only fetch the current year.
"""
import argparse, bisect, csv, functools, gzip, io, json, math, os, re, subprocess, sys, time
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

# Weekday numbers: Monday=0 ... Friday=4
SCHEDULE = {
    "Morning":   {"days": [0, 1, 2, 3, 4], "start": (10, 0), "end": (12, 30)},
    "Afternoon": {"days": [0, 1, 2, 3, 4], "start": (14, 0), "end": (16, 30)},
    "Night":     {"days": [0, 1, 2, 3], "minutes_after_sunset": 30, "hours": 2.5},
}
LOOKBACK_MIN = 15    # also use a report issued up to 15 min before takeoff

# The unit's weather minimums. These are starting values for the Minimums tab.
MIN_CEILING_FT, MIN_VIS_SM = 500, 2     # cancel when below either one
MIN_SITES = 1                           # airports that must be below them
SEVERE_GUST_KT = 50                     # counted as severe weather
PIREP_DEGREES = 0.75                    # pilot reports within about 45 nm of ABQ
PIREP_MAX_FT = 18000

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


def hazards(row, warns, pireps, ua, ub):
    """Conditions the minimums refer to that are not a simple number in a report."""
    w = list(row["sites"].values())
    wx = " ".join(x["wx"] for x in w); gust = max([x["gust"] for x in w if x["gust"] is not None], default=0)
    sev = sorted({f"{n} ({s})" for a, b, n, s in warns if a < ub and b > ua}, reverse=True)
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
    return {"ts": "TS" in wx, "ice": ice, "sev": ", ".join(sev),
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
                            num(r["tmpf"]), num(r["alti"]), pk if pt else None, pt))
    obs.sort(key=lambda o: o[0])
    return [o[0] for o in obs], obs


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
    return {"ceil": min(col(1), default=None), "vis": min(col(2), default=None),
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


def flights(start, end):
    d = start
    while d <= end:
        for name, s in SCHEDULE.items():
            if d.weekday() not in s["days"]:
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


def build_rows(start, end):
    years = range(start.year, end.year + 1)
    ob_years = range(start.year, end.year + 1 + (end.month == 12 and end.day == 31))
    ob_years = [y for y in ob_years if y <= datetime.now(UTC).year]
    print("Airport reports"); data = {s: load_metar(s, ob_years) for s in SITES}
    print("Weather-balloon soundings"); sdg = load_raob(ob_years)
    print("Surface analyses (fronts, highs, lows)"); maps = load_fronts(ob_years)
    print("Pilot reports"); pireps = load_pireps(ob_years)
    print("Severe weather warnings"); warns = load_warnings(min(START, start))
    rows = []
    for d, name, a, b in flights(start, end):
        ua, ub = (x.astimezone(UTC).replace(tzinfo=None) for x in (a, b))
        w = {s: window(data[s], ua, ub) for s in SITES}
        rows.append({"date": d, "flight": name, "a": a, "b": b, "sites": w,
                     "snd": nearest_sounding(sdg, ua), "pat": pattern(maps, ua + (ub - ua) / 2), "mid": ua + (ub - ua) / 2})
        rows[-1]["hz"] = hazards(rows[-1], warns, pireps, ua, ub)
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
    tests = [("Below the unit's minimums", None), ("Gusts above 35 kt", lambda w: w["gust"] is not None and w["gust"] > 35),
             ("Ceiling below 1,000 ft or visibility below 3 SM", lambda w: w["cat"] in ("IFR", "LIFR")),
             ("Ceiling 3,000 ft or lower, or visibility 5 SM or less", lambda w: w["cat"] != "VFR"),
             ("Thunderstorm reported", lambda w: "TS" in w["wx"]),
             ("Freezing rain, ice pellets or hail", lambda w: any(c in w["wx"] for c in FZ_CODES))]
    out = []
    for name, tw in tests:
        t = (lambda q: q["bm"] == "Yes") if tw is None else (lambda q: tw(q["worst"]))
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


def write_findings(rows, path, start, end):
    """Plain-language review that GitHub shows as a page."""
    n = sum(q["out"] in ("Weather cancel", "Flew") for q in rows)
    L_ = ["# What the data shows", "", f"{len(rows):,} scheduled flights, {start:%b} {start.day}, {start.year} to {end:%b} {end.day}, {end.year}. "
          "Each uses the worst report from ABQ, Double Eagle and Belen. Rebuilt on every run.", "",
          "## When each hazard is most common", "", "| Hazard | All flights | Worst months and flights | Worst weather patterns |", "|---|---|---|---|"]
    L_ += [f"| {a} | {b:.1%} | {c} | {d} |" for a, b, c, d in hazard_patterns(rows)]
    yes = [q for q in rows if q["bm"] == "Yes"]
    L_ += ["", "## Flights below minimums", "", f"Minimums used: ceiling below {MIN_CEILING_FT} ft, visibility below {MIN_VIS_SM} SM, icing to the ground, "
           f"severe weather, or severe turbulence reported. {len(yes):,} flights were below. Turbulence is undercounted because few pilots file reports.", "",
           "| Month | " + " | ".join(FL) + " |", "|---|" + "---|" * len(FL)]
    for m in range(1, 13):
        cell = []
        for f in FL:
            k = [q["bm"] == "Yes" for q in rows if q["bm"] and q["flight"] == f and q["date"].month == m]
            cell.append(f"{sum(k) / len(k):.1%}" if k else "")
        L_.append(f"| {MONTHS[m - 1]} | " + " | ".join(cell) + " |")
    L_ += ["", "Reasons: " + ", ".join(f"{r_} {sum(r_ in q['why'] for q in rows):,}" for r_ in ("Ceiling/visibility", "Icing", "Severe weather", "Turbulence")) + ". A flight can have more than one."]
    for o, txt in (("Weather cancel", "actual weather cancels"), ("Flew", "flown flights")):
        k = [q["bm"] == "Yes" for q in rows if q["out"] == o and q["bm"]]
        if k:
            L_ += ["", f"Of {len(k):,} {txt}, {sum(k) / len(k):.0%} were below these minimums."]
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
        L_ += ["", "Each measure is judged by itself. These describe past decisions. They are not a replacement for the unit's published minimums."]
    else:
        L_ += [f"Not available yet. This needs at least {MIN_EACH} weather cancels and {MIN_EACH} flown flights, for day or night, in `{OUTCOME_FILE}`. "
               f"Flown flights and weather cancels entered so far: {n:,}."]
    if problems:
        L_ += ["", "## Problems in this run", ""] + [f"- {p}" for p in problems]
    Path(path).write_text("\n".join(L_) + "\n", encoding="utf-8")


def minimum_reasons(row):
    """Which of the unit's minimums a flight broke, at the starting settings."""
    hz, sv = row["hz"], row["sites"].values()
    n_low = sum((w["ceil"] is not None and w["ceil"] < MIN_CEILING_FT) or (w["vis"] is not None and w["vis"] < MIN_VIS_SM) for w in sv)
    return [n for n, t in (("Ceiling/visibility", n_low >= MIN_SITES), ("Icing", hz["ice"]), ("Severe weather", bool(hz["sev"])),
                           ("Turbulence", hz["tb"].startswith(("Severe", "Extreme")))) if t]


# ------------------------------------------------------------------ BACKFILL
def write_progress(years, done, working, start, end, finished=False):
    n = len(done)
    bar = "#" * round(20 * n / len(years)) + "-" * (20 - round(20 * n / len(years)))
    L_ = ["# Backfill progress", "", f"`[{bar}]` **{n} of {len(years)} years**", "",
          f"Updated {datetime.now(TZ):%b %d, %Y at %H:%M} Mountain time. "
          + ("Finished. The workbook covers " + f"{start} to {end}." if finished else "Refresh this page to see new years."), "",
          "| Year | Status | Flights | ABQ | Double Eagle | Belen | Balloon | Surface analysis | Highest gust | Below minimums |",
          "|---|---|---|---|---|---|---|---|---|---|"]
    for y in years:
        d = done.get(y)
        L_.append(f"| {y} | Done | {d['n']:,} | " + " | ".join(f"{v:.0%}" for v in d["cover"]) + f" | {d['gust']} | {d['low']} |" if d
                  else f"| {y} | {'Downloading' if y == working else 'Waiting'} | | | | | | | | |")
    L_ += ["", "The airport, balloon and surface analysis columns show the share of flights with data. Belen is low for 2018 because it has no reports from early November 2018 to January 11, 2019."]
    if problems:
        L_ += ["", "## Downloads that failed", "", "Run the workflow again to retry these.", ""] + [f"- {p}" for p in problems]
    Path(PROGRESS).write_text("\n".join(L_) + "\n", encoding="utf-8")


def publish(message):
    """Commit and push what has arrived so far. A failed push never stops the backfill."""
    git = lambda *a: subprocess.run(["git", *a], capture_output=True, text=True)
    git("add", PROGRESS, *([DASHBOARD] if Path(DASHBOARD).exists() else []), *([str(CACHE)] if CACHE.exists() else []))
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


def backfill(start, end, push):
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
        write_dashboard(so_far, DASHBOARD, f"Backfill in progress: {len(done) + 1} of {len(years)} years are in. Numbers will change as more years arrive." if left else "")
        gust = max((w["gust"] for q in rows for w in q["sites"].values() if w["gust"] is not None), default=None)
        low = sum(bool(minimum_reasons(q)) for q in rows)
        done[y] = {"n": len(rows), "gust": f"{gust:.0f} kt" if gust is not None else "", "low": low,
                   "cover": [sum(q["sites"][s]["n"] > 0 for q in rows) / n for s in SITES]
                   + [sum(bool(q["snd"]) for q in rows) / n, sum(bool(q["pat"]) for q in rows) / n]}
        print(f"  {y} done: {len(rows):,} flights, highest gust {done[y]['gust'] or 'n/a'}, {low} below minimums", flush=True)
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
                 "Freezing level (ft MSL)", "Icing layer base (ft MSL)", "Icing layer top (ft MSL)", "Wind near 10,000 ft (kt)",
                 "Density altitude at ABQ (ft)", "High temp at ABQ (F)"]
    SI, OUT, BM, WHY, CAT, PAT, CE = len(main_cols), 7, 8, 9, 10, 11, 14
    WXC, HZ, FZL, ICE, DA = CE + 4, CE + 5, CE + 10, CE + 11, CE + 14
    cols = main_cols + [f"{s} {x}" for s in SITES for x in ("ceiling (ft)", "visibility (SM)", "wind (kt)", "gust (kt)", "weather", "reports used")]
    cols += ["Sounding used (UTC)", "Surface chart"]
    SND = SI + 6 * len(SITES)
    for i, n in enumerate(cols):
        FS.write(0, i, n, head if i < SI else head2)
    FS.set_row(0, 45); FS.freeze_panes(1, 5)
    FS.set_column(0, 0, 11); FS.set_column(1, 3, 7); FS.set_column(4, 4, 10); FS.set_column(5, 6, 8); FS.set_column(OUT, OUT, 15)
    FS.set_column(BM, BM, 11); FS.set_column(WHY, WHY, 28); FS.set_column(CAT, CAT, 11); FS.set_column(PAT, PAT, 18); FS.set_column(PAT + 1, PAT + 1, 32); FS.set_column(PAT + 2, PAT + 2, 13)
    FS.set_column(CE, CE + 3, 11); FS.set_column(WXC, WXC, 16); FS.set_column(HZ, HZ + 1, 14); FS.set_column(HZ + 2, HZ + 4, 32); FS.set_column(FZL, SI - 1, 12); FS.set_column(SI, SND - 1, 10)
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
        for j, v in enumerate(("Yes" if hz["ts"] else "", "Yes" if hz["ice"] else "", hz["sev"], hz["tb"], hz["ic"])):
            if v:
                FS.write_string(r, HZ + j, v, ctr if j < 2 else lab)
        low = "+".join(f"IF(OR(AND(ISNUMBER({a}),{a}<min_ceiling),AND(ISNUMBER({b}),{b}<min_visibility)),1,0)"
                       for a, b in ((f"{L(SI + 6 * k)}{x}", f"{L(SI + 6 * k + 1)}{x}") for k in range(len(sv))))
        tsc, icc, svc, tbc = (f"{L(HZ + k)}{x}" for k in range(4))
        why = minimum_reasons(row)
        FS.write_formula(r, WHY, f'=MID(IF({low}>=min_airports,", Ceiling/visibility","")&IF(AND(min_icing="Yes",{icc}="Yes"),", Icing","")'
                         f'&IF(AND(min_severe="Yes",{svc}<>""),", Severe weather","")'
                         f'&IF(OR(AND(min_turbulence="Yes",OR(LEFT({tbc},3)="Sev",LEFT({tbc},3)="Ext")),AND(min_moderate="Yes",LEFT({tbc},3)="Mod")),", Turbulence","")'
                         f'&IF(AND(min_thunderstorm="Yes",{tsc}="Yes"),", Thunderstorm",""),3,99)', lab, ", ".join(why))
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
        ("min_airports", "Airports that must be below either one", MIN_SITES, "1 = any of ABQ, Double Eagle or Belen. Use 3 to require all three."),
        ("min_icing", "Icing above trace that reaches the ground", "Yes", "Estimate: freezing rain, drizzle or fog reported, or a balloon icing layer near the ground with a ceiling at or below 2,000 ft and ABQ at or below 32 F. Intensity is not measured."),
        ("min_severe", "Severe weather", "Yes", f"NWS severe thunderstorm or tornado warning covering an airport, a funnel cloud or tornado report, or a gust of {SEVERE_GUST_KT} kt or more."),
        ("min_turbulence", "Severe or extreme turbulence reported", "Yes", "Pilot reports only, within about 45 nm and 1 hour, at or below 18,000 ft. Few flights have one, so a blank does not mean smooth."),
        ("min_moderate", "Also count moderate turbulence reports", "No", "Moderate in a heavier aircraft can be severe for a Category I aircraft. Set to Yes for a stricter count."),
        ("min_thunderstorm", "Thunderstorm reported at an airport", "No", "Left out because it depends on the aircraft commander. Always shown in its own column."),
    ]):
        Q.write(4 + i, 0, label, lab); Q.write(4 + i, 1, v, edit); Q.write(4 + i, 2, how, lab)
        wb.define_name(nm, f"=Minimums!$B${5 + i}")
        if v in ("Yes", "No"):
            Q.data_validation(4 + i, 1, 4 + i, 1, {"validate": "list", "source": ["Yes", "No"]})
    Q.write(14, 0, "What puts flights below minimums", bold)
    Q.write_row(15, 0, ["Reason", "Flights"], head)
    for i, nm in enumerate(("Ceiling/visibility", "Icing", "Severe weather", "Turbulence", "Thunderstorm")):
        Q.write(16 + i, 0, nm, lab); Q.write_formula(16 + i, 1, f'=COUNTIFS({R(WHY)},"*"&A{17 + i}&"*")', n0, sum(nm in z["why"] for z in rows))
    Q.write(21, 0, "Any reason", bold); Q.write_formula(21, 1, f'=COUNTIFS({R(BM)},"Yes")', n0, sum(z["bm"] == "Yes" for z in rows))
    Q.write(22, 0, "Share of flights with weather", bold)
    Q.write_formula(22, 1, f'=IF(COUNTIFS({R(BM)},"?*")=0,"",B22/COUNTIFS({R(BM)},"?*"))', F(num_format="0.0%", align="center"), (lambda k: sum(k) / len(k) if k else "")([z["bm"] == "Yes" for z in rows if z["bm"]]))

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
        ("Turbulence, icing reports", "Pilot reports within about 45 nm and 1 hour of the flight, at or below 18,000 ft, with aircraft type. The same air feels rougher in a Category I aircraft than in a heavier one. The archive is incomplete."),
        ("Flights", "Morning 1000-1230 and afternoon 1400-1630, Monday to Friday. Night Monday to Thursday, taking off at the first :00 or :30 that is at least 30 minutes after sunset; a 2.5 hour length is assumed. Local time. These are scheduled windows, so Fridays and holidays may include flights that were never planned."),
        ("Reports used", f"The worst value in hourly and special reports from {LOOKBACK_MIN} minutes before takeoff through landing. The dark blue columns use the worst of the three airports; the grey columns show each airport."),
        ("Flight category", "VFR, MVFR (ceiling 1,000-3,000 ft or visibility 3-5 miles), IFR (below 1,000 ft or 3 miles), LIFR (below 500 ft or 1 mile)."),
        ("Weather pattern", f"From NOAA's surface analysis nearest the middle of the flight, issued every 3 hours. The first match wins: cold front that crossed ABQ in the last 12 hours (Behind cold front); cold front within {COLD_NM} nm or other front within {FRONT_NM} nm; low within {LOW_NM} nm; surface trough within {TROUGH_NM} nm; then whichever of the nearest high or low is closer, within {HIGH_NM} nm. It is an automatic label, so check the linked chart for days that matter."),
        ("Upper-level flow", "Wind near 18,000 ft (500 mb) from the ABQ balloon. Southwest flow often means an upper trough to the west; northwest flow often means it has passed or a ridge is to the west."),
        ("Airports", "ABQ (Sunport), AEG (Double Eagle II) and Belen. Belen reported as E80 through early November 2018 and as BRG from January 11, 2019, so it has no reports in between."),
        ("Ceiling", "'none' (stored as 99999) means no broken or overcast layer was reported. Automated stations do not see cloud above about 12,000 ft."),
        ("Freezing level, icing", "From the Albuquerque balloon, normally launched twice a day (00 and 12 UTC); the launch nearest takeoff is used. Freezing level is the lowest height at or below 0 C, so on cold mornings it is ground level. The icing layer is an estimate: 0 to -20 C with the dewpoint within 3 C. Blank means none found or no sounding."),
        ("Gust", "Uses the sustained wind when no gust was reported."),
        ("Thunderstorms, hail", "Automated sites can miss these. Treat AEG and Belen as low."),
        ("Weather data", "Iowa Environmental Mesonet, Iowa State University: https://mesonet.agron.iastate.edu/request/download.phtml?network=NM_ASOS"),
        ("Balloon data", "Iowa Environmental Mesonet: https://mesonet.agron.iastate.edu/archive/raob/"),
        ("Warnings, pilot reports", "Iowa Environmental Mesonet: https://mesonet.agron.iastate.edu/json/sbw_by_point.py?help and https://mesonet.agron.iastate.edu/request/gis/pireps.php"),
        ("Fronts, highs, lows", "NOAA Weather Prediction Center coded surface analysis (CODSUS), archived by the Iowa Environmental Mesonet"),
        ("Surface charts", "NOAA Weather Prediction Center: https://www.wpc.ncep.noaa.gov/archives/web_pages/sfc/sfc_archive.php")]):
        N.write_string(2 + i, 0, a, F(bold=True, valign="top")); N.write_string(2 + i, 1, b, F(text_wrap=True, valign="top"))
        N.set_row(2 + i, 15 * max(1, math.ceil(len(b) / 100)))
    wb.close()


# ------------------------------------------------------------------ WEB PAGE
def write_dashboard(rows, path, note="", findings="", hosted=False):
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
                    ", ".join(why), hz["tb"], hz["sev"], int(hz["ts"]), f"{m:%Y%m%d}{m.hour // 3 * 3:02d}"])
    if not out:
        return
    nice = lambda d: f"{d:%b} {d.day}, {d.year}"
    now = datetime.now(TZ)
    data = {"rows": out, "flights": FL, "patterns": PATTERNS, "note": note,
            "built": f"{nice(now)} at {now:%H:%M} Mountain time", "stamp": now.isoformat(timespec="seconds"),
            "findings": findings, "hosted": hosted, "xlsx": OUTPUT,
            "start": nice(min(q["date"] for q in rows)), "end": nice(max(q["date"] for q in rows)),
            "mins": f"a ceiling below {MIN_CEILING_FT:,} ft, visibility below {MIN_VIS_SM} miles, icing to the ground, severe weather, or severe turbulence reported"}
    Path(path).write_text(PAGE.replace("__DATA__", json.dumps(data, separators=(",", ":")).replace("</", "<\\/")), encoding="utf-8")
    if hosted:
        (Path(path).parent / "build.txt").write_text(data["stamp"])


def write_site(rows, start, end):
    """Files for a public web page. Cancellation outcomes are always left out."""
    kept = [q["out"] for q in rows]
    for q in rows:
        q["out"] = ""
    SITE.mkdir(exist_ok=True)
    write_weather_workbook(rows, SITE / OUTPUT, start, end)
    write_findings(rows, SITE / FINDINGS, start, end)
    write_dashboard(rows, SITE / "index.html", findings=(SITE / FINDINGS).read_text(encoding="utf-8"), hosted=True)
    for q, o in zip(rows, kept):
        q["out"] = o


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
button{cursor:pointer}:focus-visible{outline:3px solid var(--hot);outline-offset:2px}
section{background:var(--panel);border-radius:8px;padding:22px;margin-bottom:18px}
.two{display:grid;grid-template-columns:minmax(0,3fr) minmax(0,2fr);gap:18px}
.cols{display:grid;grid-template-columns:repeat(12,minmax(0,1fr));gap:2px 6px;height:270px;margin-top:18px}
.cols div{display:flex;flex-direction:column;justify-content:flex-end;text-align:center;font-size:13px}
.cols i{display:block;background:var(--hot);border-radius:4px 4px 0 0;min-height:1px}.cols span{color:var(--dim);border-top:1px solid var(--line);padding-top:4px}
.row{display:grid;grid-template-columns:9.5em minmax(0,1fr) 7.5em;gap:10px;align-items:center;margin:9px 0;font-size:15px}
.row i{display:block;height:16px;background:var(--hot);border-radius:0 4px 4px 0;min-width:1px}.row small{color:var(--dim);font-size:13px}
.scroll{overflow-x:auto}table{border-collapse:separate;border-spacing:2px;width:100%;font-variant-numeric:tabular-nums}
.heat{min-width:680px;font-size:14px;margin-top:10px}.heat td{text-align:center;padding:5px 2px;border-radius:3px}.heat th{font-weight:600;font-size:13px;color:var(--dim);padding:3px}
.day{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,280px),1fr));gap:14px}
.f{border:1px solid var(--line);border-radius:8px;padding:16px}.f h3{margin:0 0 2px;font-size:18px}.f dl{display:grid;grid-template-columns:auto 1fr;gap:3px 14px;margin:10px 0;font-size:15px}.f dt{color:var(--dim)}.f dd{margin:0;text-align:right;overflow-wrap:anywhere}
.tag{display:inline-block;font-weight:700;padding:2px 9px;border-radius:4px;border:1px solid var(--line);font-size:14px}.tag.bad{background:#b52f18;border-color:#b52f18;color:#fff}a{color:inherit}
#tip{position:fixed;pointer-events:none;background:var(--ink);color:var(--bg);padding:6px 10px;border-radius:5px;font-size:14px;display:none;z-index:5;max-width:240px}
@media(max-width:820px){.two{grid-template-columns:minmax(0,1fr)}section{padding:16px}.cols{gap:2px 3px}.row{grid-template-columns:8em minmax(0,1fr) 5.5em}}
</style></head><body>
<header><p id="note" class="note" hidden></p><h1 id="head"></h1><p class="dim" id="sub"></p>
<div class="bar"><label>Show<select id="measure"></select></label><label>Flights<select id="flight"><option value="-1">All flights</option></select></label></div>
<div class="bar"><button id="dx" hidden>Download Excel workbook</button><button id="df">Download findings</button><button id="dc">Download flights (CSV)</button></div></header>
<main>
<div class="two"><section><h2 id="t1">By month</h2><p class="dim">Share of flights, all years together</p><div class="cols" id="months"></div></section>
<section><h2>By weather pattern</h2><p class="dim">Share of flights under each pattern</p><div id="pats"></div></section></div>
<section><h2>Every month, year by year</h2><p class="dim">Darker means more flights affected. Hover or tap a cell for the count.</p><div class="scroll"><table class="heat" id="heat"></table></div></section>
<section><h2>Look up a day</h2><div class="bar"><label>Date<input type="date" id="date"></label><label>&nbsp;<button id="prev">Previous flying day</button></label><label>&nbsp;<button id="next">Next flying day</button></label></div><div class="day" id="day"></div></section>
<section><h2>How to read this</h2><p>Each flight uses the worst report from ABQ, Double Eagle and Belen during its window, so one bad report counts. Below minimums means <span id="mins"></span>. Turbulence is undercounted because few pilots file reports, and icing is an estimate. This is weather history, not a record of actual cancellations.</p></section>
</main><div id="tip"></div>
<script>{
const D=__DATA__;
const M="Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split(" "),LONG="January February March April May June July August September October November December".split(" "),$=id=>document.getElementById(id);
const esc=s=>String(s??"").replace(/[&<>"']/g,c=>"&#"+c.charCodeAt(0)+";");
// row: date,flight,takeoff,below,ceil,vis,wind,gust,category,pattern,detail,codes,freezing,why,turbulence,severe,ts,chart
const R=D.rows,by=new Map();for(const r of R){if(!by.has(r[0]))by.set(r[0],[]);by.get(r[0]).push(r)}
const days=[...by.keys()].sort(),years=[...new Set(days.map(d=>+d.slice(0,4)))].sort((a,b)=>b-a);
const T=[["Below minimums","below minimums",r=>r[3]],["Gusts above 35 kt","with gusts above 35 kt",r=>r[7]>35?1:0],["Ceiling below 1,000 ft or visibility below 3 miles","with low ceilings or visibility",r=>/IFR/.test(r[8])&&r[8]!="MVFR"?1:0],["Thunderstorm reported","with a thunderstorm reported",r=>r[16]]];
$("measure").innerHTML=T.map((t,i)=>`<option value="${i}">${t[0]}</option>`).join("");
$("flight").innerHTML+=D.flights.map((f,i)=>`<option value="${i}">${esc(f)}</option>`).join("");
$("mins").textContent=D.mins;if(D.note){$("note").textContent=D.note;$("note").hidden=false}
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
 $("sub").textContent=`Updated ${D.built}. `+`${tot[0].toLocaleString()} of ${tot[1].toLocaleString()} flights (${pc(rate(tot))||"0%"}), ${D.start} to ${D.end}`;
 const mx=Math.max(.001,...mo.map(a=>rate(a)||0));
 $("months").innerHTML=mo.map((a,i)=>`<div data-t="${LONG[i]}: ${a[0]} of ${a[1]} flights"><b>${pc(rate(a))}</b><i style="height:${(rate(a)||0)/mx*205}px"></i><span>${M[i]}</span></div>`).join("");
 const px=Math.max(.001,...pa.map(a=>rate(a)||0));
 $("pats").innerHTML=D.patterns.map((p,i)=>pa[i][1]?`<div class="row" data-t="${esc(p)}: ${pa[i][0]} of ${pa[i][1]} flights"><span>${esc(p)}</span><i style="width:${rate(pa[i])/px*100}%"></i><span><b>${pc(rate(pa[i]))}</b> <small>of ${pa[i][1].toLocaleString()}</small></span></div>`:"").join("");
 const hx=Math.max(.001,...Object.values(ym).filter(a=>a[1]>9).map(rate));
 $("heat").innerHTML="<thead><tr><th>Year</th>"+M.map(m=>`<th>${m}</th>`).join("")+"</tr></thead><tbody>"+years.map(y=>`<tr><th>${y}</th>`+M.map((m,i)=>{const a=ym[y+"|"+i];if(!a)return"<td></td>";const p=Math.min(1,rate(a)/hx);return`<td data-t="${LONG[i]} ${y}: ${a[0]} of ${a[1]} flights" style="background:color-mix(in oklab,#b52f18 ${Math.round(p*100)}%,var(--panel));${p>.72?"color:#fff":""}">${pc(rate(a))}</td>`}).join("")+"</tr>").join("")+"</tbody>";
}
let cur=days[days.length-1];
function show(d){
 cur=d;$("date").value=d;const L=by.get(d);
 $("prev").disabled=d<=days[0];$("next").disabled=d>=days[days.length-1];
 $("day").innerHTML=L?L.map(r=>{const q=[["Ceiling",r[4]==null?"No data":r[4]>=99999?"None reported":r[4].toLocaleString()+" ft"],["Visibility",r[5]==null?"No data":r[5]+" SM"],["Wind",r[6]==null?"No data":r[6]+" kt"+(r[7]>r[6]?", gusts "+r[7]+" kt":"")],["Category",r[8]],["Pattern",r[10]],["Weather codes",r[11]],["Freezing level",r[12]==null?"":r[12].toLocaleString()+" ft MSL"],["Turbulence report",r[14]],["Severe weather",r[15]]].filter(x=>x[1]);
  return`<div class="f"><h3>${esc(D.flights[r[1]])}, ${esc(r[2])}</h3><span class="tag ${r[3]==1?"bad":""}">${r[3]==1?"Below minimums: "+esc(r[13]):r[3]==0?"Within minimums":"No data"}</span><dl>${q.map(x=>`<dt>${x[0]}</dt><dd>${esc(x[1])}</dd>`).join("")}</dl><a target="_blank" rel="noopener" href="https://www.wpc.ncep.noaa.gov/archives/web_pages/sfc/sfc_archive_maps.php?arcdate=${r[17].slice(4,6)}/${r[17].slice(6,8)}/${r[17].slice(0,4)}&selmap=${r[17]}&maptype=namussfc">Surface analysis chart</a></div>`}).join(""):"<p>No scheduled flights in the data for this date. Pick a weekday, or use the buttons.</p>";
}
$("measure").onchange=$("flight").onchange=draw;$("date").onchange=e=>e.target.value&&show(e.target.value);
$("prev").onclick=()=>{const p=days.filter(d=>d<cur).pop();p&&show(p)};$("next").onclick=()=>{const n=days.find(d=>d>cur);n&&show(n)};
$("date").min=days[0];$("date").max=days[days.length-1];
const tip=$("tip");document.addEventListener("pointermove",e=>{const x=e.target.closest?.("[data-t]");tip.style.display=x?"block":"none";if(x){tip.textContent=x.dataset.t;tip.style.left=Math.min(e.clientX+12,innerWidth-tip.offsetWidth-8)+"px";tip.style.top=Math.max(8,e.clientY-44)+"px"}});
document.addEventListener("pointerdown",e=>e.target.closest?.("[data-t]")||(tip.style.display="none"));
const save=(name,text,type)=>{const a=document.createElement("a");a.href=URL.createObjectURL(new Blob([text],{type}));a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),9e3)};
const cell=v=>{v=String(v??"");return/[",\n]/.test(v)?'"'+v.replace(/"/g,'""')+'"':v};
$("df").hidden=!D.findings;$("df").onclick=()=>save("ABQ_flight_weather_findings.txt",D.findings,"text/plain");
$("dc").onclick=()=>save("ABQ_flight_weather_flights.csv","\ufeff"+[["Date","Flight","Takeoff","Below minimums","Which minimum","Lowest ceiling (ft)","Lowest visibility (SM)","Highest wind (kt)","Highest gust (kt)","Flight category","Weather pattern","Pattern detail","Weather codes","Freezing level (ft MSL)","Thunderstorm","Turbulence report","Severe weather"],...R.map(r=>[r[0],D.flights[r[1]],r[2],["No data","No","Yes"][r[3]+1],r[13],r[4]>=99999?"none":r[4],r[5],r[6],r[7],r[8],D.patterns[r[9]],r[10],r[11],r[12],r[16]?"Yes":"",r[14],r[15]])].map(x=>x.map(cell).join(",")).join("\r\n"),"text/csv");
if(D.hosted&&location.protocol.startsWith("http")){
 $("dx").hidden=false;$("dx").onclick=()=>{const a=document.createElement("a");a.href=D.xlsx;a.download=D.xlsx;a.click()};
 setInterval(async()=>{try{const r=await fetch("build.txt?"+Date.now(),{cache:"no-store"});if(r.ok&&(await r.text()).trim()!==D.stamp)location.reload()}catch{}},3e5);
}
draw();show(cur);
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
    global refresh
    refresh = a.refresh
    if a.end < a.start:
        sys.exit("The end date is before the start date.")
    if a.backfill:
        backfill(a.start, a.end, a.push)
        print("\n===== Building the workbook =====", flush=True)
    rows = build_rows(a.start, a.end)
    if not any(w["n"] for q in rows for w in q["sites"].values()):
        sys.exit("No weather reports were downloaded, so no workbook was written. Try again later.")
    print(f"Writing {len(rows):,} flights")
    load_outcomes(rows)
    write_weather_workbook(rows, a.output, a.start, a.end)
    write_findings(rows, FINDINGS, a.start, a.end)
    write_dashboard(rows, DASHBOARD, findings=Path(FINDINGS).read_text(encoding="utf-8"))
    if os.environ.get("PUBLISH_SITE", "").lower() == "yes":
        write_site(rows, a.start, a.end)
    if os.environ.get("GITHUB_ACTIONS"):      # the workflow's last step commits it
        subprocess.run(["git", "add", DASHBOARD])
    for q in problems:
        print("WARNING, missing:", q)
    print("Done:", a.output)


if __name__ == "__main__":
    main()
