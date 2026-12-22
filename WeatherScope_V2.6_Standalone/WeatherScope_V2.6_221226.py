#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# ======================================================================
#  WeatherScope V2.6  (221226)   -   BETA
#  Analysis of a home weather station's daily records
#  Andrew Thornett - astronomy.me.uk
#  Copyright (c) 2026 Andrew Thornett. Free software under the GNU Affero
#  General Public License version 3 (AGPL-3.0), with NO WARRANTY.
#
#  This ONE file is the stand-alone program (python <this file>), the GNU
#  Radio Embedded Python Block (class blk) and the shared Python Module of
#  the small-blocks flowgraph.
#  Needs: Python 3.8+, numpy, pandas, scipy, matplotlib, pyqt5 (all in
#  radioconda) and xlrd for old .xls workbooks; optional python-docx,
#  python-pptx, openpyxl, pillow.
#
#  BETA SOFTWARE - amateur-produced, permanently in BETA, no guarantees of
#  any kind (including accuracy and security), no liability for any loss or
#  damage. Use at your own risk. Please report problems via astronomy.me.uk
# ======================================================================
# ======================================================================
#  PART A - ENGINE: reading the station's files, checks, derived values
#  Pure Python + numpy/pandas.  No GNU Radio or Qt needed in this part.
# ======================================================================
import os, sys, io, re, json, math, glob, time, zlib, base64, types, threading, traceback
import datetime as _dt
import urllib.request, urllib.parse, urllib.error
from collections import OrderedDict

import numpy as np
try:
    import pandas as pd
    HAVE_PANDAS = True
except Exception:                                   # pragma: no cover
    pd = None
    HAVE_PANDAS = False
try:
    from scipy import stats as _st
    HAVE_SCIPY = True
except Exception:                                   # pragma: no cover
    _st = None
    HAVE_SCIPY = False

APP_NAME = "WeatherScope"
APP_VERSION = "V2.6"
APP_DATE = "221226"
APP_TITLE = APP_NAME + " " + APP_VERSION + " " + APP_DATE + " (BETA)"
APP_AUTHOR = "Andrew Thornett - astronomy.me.uk"
FEEDBACK_EMAIL = "contact@astronomy.me.uk"          # where feedback from the Send feedback button goes (in the user's own email program)
APP_LICENCE = ("Free software under the GNU Affero General Public License version 3 (AGPL-3.0). "
               "Third-party libraries keep their own licences.")
APP_DISCLAIMER = ("BETA SOFTWARE - amateur-produced and permanently in BETA. Provided as it is, with no "
                  "guarantees of any kind, including no guarantee of accuracy or of security. The author "
                  "accepts no liability for any loss or damage arising from its use. Use it entirely at your "
                  "own risk. Please report any problems via astronomy.me.uk.")
HTTP_AGENT = "WeatherScope/1.0"

MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
SEASONS = {12: "Winter", 1: "Winter", 2: "Winter", 3: "Spring", 4: "Spring", 5: "Spring",
           6: "Summer", 7: "Summer", 8: "Summer", 9: "Autumn", 10: "Autumn", 11: "Autumn"}
COMPASS = ["N", "NNE", "NE", "ENE", "E", "ESE", "SE", "SSE", "S", "SSW", "SW", "WSW", "W", "WNW", "NW", "NNW"]
BFT_KMH = [0.5, 3, 9, 16, 24, 34, 44, 56, 68, 82, 96, 110, 125]       # middle of each Beaufort force
BFT_TOP = [1, 5, 11, 19, 28, 38, 49, 61, 74, 88, 102, 117]            # top km/h of forces 0..11
CLOUD_TYPES = OrderedDict([("c", "Clear"), ("ci", "Cirrus"), ("cc", "Cirrocumulus"), ("cs", "Cirrostratus"),
                           ("ac", "Altocumulus"), ("as", "Altostratus"), ("ns", "Nimbostratus"),
                           ("sc", "Stratocumulus"), ("st", "Stratus"), ("cu", "Cumulus"),
                           ("cb", "Cumulonimbus"), ("cl", "Clear")])

# key: (label, unit, how a month is summarised, colour)
VARS = OrderedDict([
    ("tmax", ("Maximum temperature", "°C", "mean", "#d62728")),
    ("tmin", ("Minimum temperature", "°C", "mean", "#1f77b4")),
    ("tmean", ("Mean temperature (max+min)/2", "°C", "mean", "#ff7f0e")),
    ("tdry", ("Dry-bulb temperature at observation", "°C", "mean", "#8c564b")),
    ("twet", ("Wet-bulb temperature at observation", "°C", "mean", "#17becf")),
    ("dew", ("Dew point (calculated)", "°C", "mean", "#2ca02c")),
    ("dtr", ("Daily temperature range", "°C", "mean", "#9467bd")),
    ("grass", ("Grass minimum temperature", "°C", "mean", "#7f7f7f")),
    ("grass_diff", ("Air minimum minus grass minimum", "°C", "mean", "#bcbd22")),
    ("soil50", ("Soil temperature at 50 cm", "°C", "mean", "#a0522d")),
    ("soil100", ("Soil temperature at 100 cm", "°C", "mean", "#5c3317")),
    ("hum", ("Relative humidity", "%", "mean", "#1f9e89")),
    ("rh_calc", ("Humidity calculated from dry and wet bulb", "%", "mean", "#66c2a5")),
    ("pres", ("Air pressure", "hPa", "mean", "#6a3d9a")),
    ("pres_change", ("Pressure change since the day before", "hPa", "mean", "#cab2d6")),
    ("rain", ("Rainfall", "mm", "sum", "#1565c0")),
    ("snow", ("Snow", "cm", "sum", "#90caf9")),
    ("wind_bft", ("Wind strength (Beaufort force)", "force", "mean", "#33a02c")),
    ("wind_kmh", ("Wind speed", "km/h", "mean", "#006d2c")),
    ("cloud", ("Cloud amount", "oktas", "mean", "#555555")),
    ("solar", ("Solar energy (daily total, station units)", "units", "sum", "#f9a825")),
    ("uv", ("UV dose (daily total, station units)", "units", "sum", "#ab47bc")),
    ("hdd", ("Heating degree days (base 15.5 °C)", "°C·day", "sum", "#e6550d")),
    ("cdd", ("Cooling degree days (base 22 °C)", "°C·day", "sum", "#3182bd")),
    ("gdd", ("Growing degree days (base 5.5 °C)", "°C·day", "sum", "#31a354")),
])


def var_label(k, unit=True):
    v = VARS.get(k) or EXTRA_VARS.get(k)
    if not v:
        return k
    return "%s (%s)" % (v[0], v[1]) if unit and v[1] else v[0]


def var_unit(k):
    v = VARS.get(k) or EXTRA_VARS.get(k)
    return v[1] if v else ""


def var_colour(k):
    v = VARS.get(k) or EXTRA_VARS.get(k)
    return v[3] if v else None


def var_agg(k):
    v = VARS.get(k) or EXTRA_VARS.get(k)
    return v[2] if v else "mean"


# series that come from downloads (reference weather, neutron monitor, other files)
EXTRA_VARS = OrderedDict([
    ("ref_tmax", ("Reference maximum temperature (ERA5)", "°C", "mean", "#f4a3a3")),
    ("ref_tmin", ("Reference minimum temperature (ERA5)", "°C", "mean", "#9ecae1")),
    ("ref_tmean", ("Reference mean temperature (ERA5)", "°C", "mean", "#fdbe85")),
    ("ref_rain", ("Reference rainfall (ERA5)", "mm", "sum", "#6baed6")),
    ("ref_pres", ("Reference sea-level pressure at observation hour (ERA5)", "hPa", "mean", "#b39ddb")),
    ("ref_hum", ("Reference humidity at observation hour (ERA5)", "%", "mean", "#99d8c9")),
    ("ref_cloud", ("Reference cloud cover at observation hour (ERA5)", "oktas", "mean", "#aaaaaa")),
    ("ref_wind", ("Reference maximum wind speed (ERA5)", "km/h", "mean", "#74c476")),
    ("ref_solar", ("Reference solar radiation (ERA5)", "MJ/m²", "sum", "#fdd835")),
    ("neutron", ("Neutron monitor count rate", "counts/s", "mean", "#000000")),
    ("external", ("Other series (loaded file)", "", "mean", "#e7298a")),
])


# ----------------------------------------------------------------------
#  Settings (kept in the user's home folder - the data files are never changed)
# ----------------------------------------------------------------------
def app_dir():
    d = os.path.join(os.path.expanduser("~"), ".weatherscope")
    try:
        os.makedirs(os.path.join(d, "cache"), exist_ok=True)
    except Exception:
        pass
    return d


def default_output_dir():
    """D:\\ drive on Windows if present, otherwise Documents."""
    if os.name == "nt" and os.path.isdir("D:\\"):
        return "D:\\WeatherScope_Output"
    return os.path.join(os.path.expanduser("~"), "Documents", "WeatherScope_Output")


DEFAULT_SETTINGS = {
    "station_name": "My weather station", "observers": "The station observers", "lat": 52.5, "lon": -1.5,
    "altitude_m": 70.0, "obs_hour": 9, "throwback": False, "pressure_is_msl": True,
    "data_folder": "", "output_folder": "", "rain_day_mm": 0.2, "wet_day_mm": 1.0,
    "wind_kmh_from": "auto", "exclude_flagged": True, "nm_station": "OULU",
    "metoffice_station": "suttonbonington", "baseline": "station",
}


def load_settings():
    s = dict(DEFAULT_SETTINGS)
    try:
        with open(os.path.join(app_dir(), "settings.json"), "r", encoding="utf-8") as f:
            s.update(json.load(f))
    except Exception:
        pass
    return s


def save_settings(s):
    try:
        with open(os.path.join(app_dir(), "settings.json"), "w", encoding="utf-8") as f:
            json.dump(s, f, indent=1)
    except Exception:
        pass


# ----------------------------------------------------------------------
#  Small meteorological formulae
# ----------------------------------------------------------------------
def sat_vp(t):
    """Saturation vapour pressure over water, hPa (Magnus, WMO 2008)."""
    t = np.asarray(t, float)
    return 6.112 * np.exp(17.62 * t / (243.12 + t))


def dew_from_vp(e):
    e = np.where(np.asarray(e, float) > 0, e, np.nan)
    x = np.log(e / 6.112)
    return 243.12 * x / (17.62 - x)


def rh_from_wet_bulb(tdry, twet, pres=1013.0):
    """Relative humidity (%) from screen dry and wet bulb (psychrometer formula, naturally
    ventilated screen: A = 0.000799 per °C, 0.000720 when the wet bulb is frozen)."""
    tdry, twet = np.asarray(tdry, float), np.asarray(twet, float)
    p = np.where(np.isfinite(np.asarray(pres, float)), pres, 1013.0)
    a = np.where(twet < 0, 0.000720, 0.000799)
    e = sat_vp(twet) - a * p * (tdry - twet)
    return np.clip(100.0 * e / sat_vp(tdry), 0, 110)


def dew_point(tdry, rh):
    return dew_from_vp(sat_vp(tdry) * np.asarray(rh, float) / 100.0)


def msl_pressure(p, alt_m, t_c):
    """Station pressure reduced to mean sea level (hypsometric formula)."""
    t = np.where(np.isfinite(t_c), t_c, 10.0) + 273.15
    return p * np.exp(9.80665 * alt_m / (287.05 * (t + 0.00325 * alt_m)))


def kmh_to_beaufort(v):
    v = np.asarray(v, float)
    out = np.full(v.shape, np.nan)
    ok = np.isfinite(v)
    out[ok] = np.searchsorted(BFT_TOP, v[ok], side="left")
    return out


def beaufort_to_kmh(b):
    b = np.asarray(b, float)
    out = np.full(b.shape, np.nan)
    ok = np.isfinite(b)
    out[ok] = np.array(BFT_KMH)[np.clip(b[ok].round().astype(int), 0, 12)]
    return out


def compass_deg(s):
    try:
        return COMPASS.index(str(s).strip().upper()) * 22.5
    except ValueError:
        return np.nan


def wind_chill(t, kmh):
    t, v = np.asarray(t, float), np.asarray(kmh, float)
    wc = 13.12 + 0.6215 * t - 11.37 * v ** 0.16 + 0.3965 * t * v ** 0.16
    return np.where((t <= 10) & (v > 4.8), wc, t)


# ----------------------------------------------------------------------
#  Reading the monthly workbooks (the station's register layout)
# ----------------------------------------------------------------------
REGISTER_COLS = [  # (canonical name, words looked for in the heading)
    ("tmax", ("max",)), ("tmin", ("min",)), ("tdry", ("dry",)), ("twet", ("wet",)), ("hum", ("hum",)),
    ("pres", ("press",)), ("wdir", ("wind d",)), ("wind", ("wind st",)), ("cloud", ("c. am", "cl. am", "cloud am")),
    ("cloud_type", ("cl. ty", "cloud ty")), ("rain", ("rain",)), ("snow", ("snow",)),
]
MONTH_WORDS = {"jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6, "jul": 7, "aug": 8, "sep": 9,
               "oct": 10, "nov": 11, "dec": 12}


def month_from_name(name, a1=""):
    """Year and month from a file name such as 2024_Sept_1.xls, else from cell A1 (e.g. '01.24')."""
    base = os.path.basename(str(name)).lower()
    y = re.search(r"(19|20)\d\d", base)
    m = None
    for w, k in MONTH_WORDS.items():
        if re.search(r"(?<![a-z])" + w, base):
            m = k
            break
    if y and not m:
        mm = re.search(r"(?:19|20)\d\d[ _\-.]?(\d{1,2})(?!\d)", base)
        if mm and 1 <= int(mm.group(1)) <= 12:
            m = int(mm.group(1))
    if y and m:
        return int(y.group(0)), m
    a = str(a1).strip().lower()
    mm = re.match(r"^(\d{1,2})[.\-/ ](\d{2,4})$", a)
    if mm and 1 <= int(mm.group(1)) <= 12:
        yy = int(mm.group(2))
        return (yy + 2000 if yy < 80 else yy + 1900 if yy < 100 else yy), int(mm.group(1))
    for w, k in MONTH_WORDS.items():
        if a.startswith(w):
            yy = re.search(r"(\d{2,4})\s*$", a)
            if yy:
                yy = int(yy.group(1))
                return (yy + 2000 if yy < 80 else yy + 1900 if yy < 100 else yy), k
    return None, None


def _sheet_rows(path):
    """First worksheet of an .xls / .xlsx / .csv file as a list of rows of plain values."""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xls":
        try:
            import xlrd
        except ImportError:
            raise RuntimeError("Reading old Excel .xls files needs the 'xlrd' package. Press 'Install missing "
                               "packages' on the Data tab, or type:  pip install xlrd")
        s = xlrd.open_workbook(path).sheet_by_index(0)
        return [[(s.cell_value(r, c) if s.cell_type(r, c) not in (0, 5, 6) else None)
                 for c in range(s.ncols)] for r in range(s.nrows)]
    if ext in (".xlsx", ".xlsm"):
        try:
            import openpyxl
        except ImportError:
            raise RuntimeError("Reading .xlsx files needs the 'openpyxl' package:  pip install openpyxl")
        ws = openpyxl.load_workbook(path, data_only=True, read_only=True).worksheets[0]
        return [list(r) for r in ws.iter_rows(values_only=True)]
    import csv
    with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
        txt = f.read()
    delim = max(",;\t", key=lambda ch: txt[:4000].count(ch))
    rows = []
    for r in csv.reader(io.StringIO(txt), delimiter=delim):
        rows.append([_num_or_text(x) for x in r])
    return rows


def _num_or_text(x):
    if x is None:
        return None
    s = str(x).strip()
    if s == "":
        return None
    try:
        return float(s)
    except ValueError:
        try:
            return float(s.replace(",", "."))
        except ValueError:
            return s


def _cell(rows, r, c):
    try:
        v = rows[r][c]
    except IndexError:
        return None
    if isinstance(v, str):
        v = v.strip()
        return v if v else None
    return v


def is_register(rows):
    """True if the sheet looks like the monthly register: headings in row 1, day numbers down column A."""
    if len(rows) < 20:
        return False
    head = " ".join(str(x).lower() for x in rows[0][:19] if x is not None)
    days = [r for r in range(1, min(len(rows), 34)) if isinstance(_cell(rows, r, 0), (int, float))]
    return ("max" in head and "min" in head and len(days) >= 20)


def read_register(path):
    """One monthly workbook -> (daily DataFrame, list of notes, {'solar': table, 'uv': table}).
    Layout: row 1 headings (Max. T., Min. T., Dry T., Wet T., Hum., Press., Wind D., Wind St., C. am,
    Cl. Ty., Rain, Snow, Soil Temps. (50 cm, 100 cm), GrassM); day of month down column A; the
    summaries and side tables the observers keep on the same sheet are not read as data."""
    rows = _sheet_rows(path)
    fn = os.path.basename(path)
    notes = []
    if not is_register(rows):
        raise ValueError("not a monthly register sheet")
    year, month = month_from_name(fn, _cell(rows, 0, 0))
    if not year:
        raise ValueError("cannot tell the month and year from the file name or cell A1")
    head = [str(x).strip().lower() if x is not None else "" for x in rows[0][:19]]
    col = {}
    for name, words in REGISTER_COLS:
        for c in range(1, len(head)):
            if c in col.values():
                continue
            if any(head[c].startswith(w) for w in words):
                col[name] = c
                break
    # the two soil columns and the grass minimum follow the snow column
    if "snow" in col:
        col.setdefault("soil50", col["snow"] + 1)
        col.setdefault("soil100", col["snow"] + 2)
    for c in range(1, len(head)):
        if head[c].startswith("grass"):
            col["grass"] = c
    ndays = (_dt.date(year + (month == 12), month % 12 + 1, 1) - _dt.timedelta(days=1)).day
    rec = []
    nums = [(r, _cell(rows, r, 0)) for r in range(1, min(len(rows), 34))]
    nums = [(r, v) for r, v in nums if isinstance(v, (int, float)) and 1 <= v <= 31 and v == int(v)]
    by_row = sum(1 for r, v in nums if r == v) >= 0.8 * max(1, len(nums))
    for r in range(1, min(len(rows), 34)):
        dnum = _cell(rows, r, 0)
        if not isinstance(dnum, (int, float)) or not (1 <= dnum <= 31) or dnum != int(dnum):
            continue
        if by_row and dnum != r and r <= ndays:
            notes.append(dict(date=_dt.date(year, month, r), var="", value=dnum, level="check", file=fn,
                              problem="day number typed as %d on the row for day %d - taken as day %d"
                              % (dnum, r, r)))
            dnum = r
        if dnum > ndays:
            notes.append(dict(date=None, var="", value=dnum, problem="row for day %d, which %s %d does not "
                              "have - ignored" % (dnum, MONTHS[month - 1], year), level="check", file=fn))
            continue
        date = _dt.date(year, month, int(dnum))
        d = {"date": date, "file": fn}
        for name, c in col.items():
            v = _cell(rows, r, c)
            if name in ("wdir", "cloud_type"):
                d[name] = str(v).strip() if v is not None else None
                continue
            if isinstance(v, str):
                fixed = None
                t = v.replace("..", ".").replace(",", ".")
                if t != v:
                    try:
                        fixed = float(t)
                    except ValueError:
                        pass
                low = v.lower()
                if fixed is not None:
                    notes.append(dict(date=date, var=name, value=v, level="check", file=fn,
                                      problem="typing slip '%s' read as %g" % (v, fixed)))
                    v = fixed
                elif low in ("-", "--", "away", "n/a", "na", "x", "?"):
                    notes.append(dict(date=date, var=name, value=v, level="info", file=fn,
                                      problem="no reading ('%s')" % v))
                    v = None
                elif low in ("tr", "tr.", "trace"):
                    notes.append(dict(date=date, var=name, value=v, level="info", file=fn,
                                      problem="trace - counted as 0"))
                    v = 0.0
                else:
                    notes.append(dict(date=date, var=name, value=v, level="check", file=fn,
                                      problem="text '%s' where a number is expected - left out" % v))
                    v = None
            d[name] = float(v) if v is not None else np.nan
        rec.append(d)
    if not rec:
        raise ValueError("no daily rows found")
    df = pd.DataFrame(rec).set_index("date")
    df.index = pd.to_datetime(df.index)
    # the summary title on the sheet is sometimes left over from another month - mention it once
    for r in range(28, min(len(rows), 46)):
        if str(_cell(rows, r, 0) or "").lower().startswith("weather data"):
            words = " ".join(str(x) for x in rows[r][:9] if x is not None).lower()
            mm = [k for w, k in MONTH_WORDS.items() if re.search(r"(?<![a-z])" + w, words)]
            if mm and mm[0] != month:
                notes.append(dict(date=None, var="", value="", level="info", file=fn,
                                  problem="the summary title on the sheet says %s but the file is for %s "
                                  "(file name used)" % (MONTHS[mm[0] - 1], MONTHS[month - 1])))
            break
    hourly = {}
    for key, w1, w2 in (("solar", "solar", "energy"), ("uv", "uv", "dose")):
        t = _hour_table(rows, w1, w2, year, month, ndays)
        if t is not None:
            hourly[key] = t
            tot = t.sum(axis=1, min_count=1)
            df[key] = tot.reindex(df.index)
    return df, notes, hourly


def _hour_table(rows, w1, w2, year, month, ndays):
    """The 'Solar Energy' and 'UV Dose' tables (one row a day, one column an hour) lower on the sheet."""
    for r in range(30, len(rows)):
        for c in range(len(rows[r]) - 1):
            a, b = _cell(rows, r, c), _cell(rows, r, c + 1)
            if isinstance(a, str) and isinstance(b, str) and a.lower() == w1 and b.lower() == w2:
                hr = r + 1
                dc = None
                for cc in range(max(0, c - 2), min(len(rows[hr]), c + 3)):
                    if str(_cell(rows, hr, cc) or "").upper() == "DATE":
                        dc = cc
                if dc is None:
                    return None
                hours = {}
                for cc in range(dc + 1, len(rows[hr])):
                    v = _cell(rows, hr, cc)
                    if isinstance(v, (int, float)) and 0 <= v <= 23:
                        hours[cc] = int(v)
                data = {}
                for rr in range(hr + 1, min(len(rows), hr + 33)):
                    dn = _cell(rows, rr, dc)
                    if not isinstance(dn, (int, float)) or not 1 <= dn <= ndays:
                        continue
                    vals = {h: _cell(rows, rr, cc) for cc, h in hours.items()}
                    vals = {h: float(v) for h, v in vals.items() if isinstance(v, (int, float))}
                    if vals:
                        data[pd.Timestamp(year, month, int(dn))] = vals
                if not data:
                    return None
                return pd.DataFrame.from_dict(data, orient="index").sort_index().reindex(
                    columns=sorted(set(hours.values())))
    return None


# ----------------------------------------------------------------------
#  Reading any other table (CSV or Excel with one heading row)
# ----------------------------------------------------------------------
ALIASES = OrderedDict([
    ("tmax", ("max t", "tmax", "temp max", "maximum temp", "high temp", "hi temp", "temperature_max", "max temp")),
    ("tmin", ("min t", "tmin", "temp min", "minimum temp", "low temp", "temperature_min", "min temp")),
    ("grass", ("grass",)),
    ("soil100", ("soil 100", "soil100", "1ms", "1 m soil")), ("soil50", ("soil 50", "soil50", "50 s", "soil")),
    ("twet", ("wet",)), ("dew", ("dew",)),
    ("tdry", ("dry", "temp", "outdoor temp", "out temp", "temperature")),
    ("hum", ("hum", "rh")), ("pres", ("press", "baro", "mslp", "hpa", "mb")),
    ("wdir", ("wind d", "wdir", "bearing", "direction")), ("gust", ("gust",)),
    ("wind", ("wind st", "wind sp", "wind", "avg wind")),
    ("cloud_type", ("cl. ty", "cloud ty")), ("cloud", ("c. am", "cl. am", "cloud", "okta")),
    ("rain", ("rain", "precip")), ("snow", ("snow",)), ("solar", ("solar", "radiation")), ("uv", ("uv",)),
    ("sun", ("sun",)),
])


def guess_columns(headings):
    """Match each heading to a quantity. Returns {heading: canonical name or ''}."""
    out, used = {}, set()
    for h in headings:
        low = str(h).strip().lower()
        hit = ""
        for name, words in ALIASES.items():
            if name in used:
                continue
            if any(w in low for w in words):
                hit = name
                break
        if any(w in low for w in ("date", "time", "day")) and not hit:
            hit = "date"
        if hit and hit != "date":
            used.add(hit)
        out[h] = hit
    return out


def _parse_dates(stamp):
    """Dates written in a table. Year-first dates (2024-03-05, 2024/03/05, with or without a time) are read
    year-month-day; Excel serial day numbers are converted; every other date is read day-month-year (the
    British order). Returns (DatetimeIndex, number of rows whose date could not be read)."""
    s = pd.Series(list(stamp), dtype=object).map(lambda x: "" if x is None else str(x).strip())
    s = s.where(~s.str.lower().isin(["", "nan", "none", "nat"]))
    out = pd.Series(pd.NaT, index=s.index, dtype="datetime64[ns]")

    def conv(v, **kw):
        try:
            return pd.to_datetime(v, errors="coerce", format="mixed", **kw)
        except (TypeError, ValueError):
            return pd.to_datetime(v, errors="coerce", **kw)
    num = pd.to_numeric(s, errors="coerce")
    serial = num.between(20000, 80000) & s.str.match(r"^\d+(\.\d+)?$", na=False)
    if serial.any():
        out[serial] = pd.to_datetime(num[serial], unit="D", origin="1899-12-30")
    iso = s.str.match(r"^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}", na=False) & ~serial
    if iso.any():
        out[iso] = conv(s[iso].str.replace(r"^(\d{4})[/.](\d{1,2})[/.](\d{1,2})", r"\1-\2-\3", regex=True), dayfirst=False, yearfirst=True)
    rest = s.notna() & ~iso & ~serial
    if rest.any():
        out[rest] = conv(s[rest], dayfirst=True)
    return pd.DatetimeIndex(out), int((s.notna() & out.isna()).sum())


def _daily_rain(s, mode="auto"):
    """Rainfall readings taken more often than daily -> daily totals. mode: 'interval' (each reading is the
    rain since the one before), 'daily_cumulative' (a running total that goes back to 0 each day),
    'cumulative' (a running total that keeps rising) or 'auto' (worked out from the readings).
    Returns (daily totals, the mode used)."""
    s = s.dropna().sort_index()
    if not len(s):
        return pd.Series(dtype=float), "interval"
    day = pd.Series(s.index.normalize(), index=s.index)
    dif = s.diff()
    first = day != day.shift()
    if mode == "auto":
        d_all = dif.dropna()
        within = dif[~first].dropna()
        falls = dif < -0.05
        multi = (s.groupby(day).size() > 1).any()
        if multi and len(d_all) and (d_all >= -1e-9).mean() > 0.97 and s.max() > 0:
            mode = "cumulative"
        elif (multi and len(within) and (within >= -1e-9).mean() > 0.97 and falls.sum() >= 1
              and falls[first].sum() >= 0.8 * falls.sum()):
            mode = "daily_cumulative"
        else:
            mode = "interval"
    g = s.groupby(day)
    if mode == "daily_cumulative":
        tot = g.max()
    elif mode == "cumulative":
        inc = pd.Series(np.where(dif < -0.05, s, dif), index=s.index)    # a fall is a counter reset
        tot = inc.groupby(day).sum(min_count=1)
    else:
        tot = g.sum(min_count=1)
    tot.index = pd.DatetimeIndex(tot.index)
    return tot, mode


def read_table(path, mapping=None, rain_mode="auto"):
    """A general table: one heading row, a date (or date-time) column, one row per reading.
    Readings more often than daily are combined into days. Units: °C, mm, hPa; °F, inches,
    inHg, mph, knots and m/s are converted when the heading says so."""
    rows = [r for r in _sheet_rows(path) if r and any(x is not None for x in r)]
    fn = os.path.basename(path)
    hr = next((i for i, r in enumerate(rows[:15]) if sum(isinstance(x, str) for x in r) >= max(2, len(r) // 2)), 0)
    heads = [str(x).strip() if x is not None else "col%d" % i for i, x in enumerate(rows[hr])]
    body = rows[hr + 1:]
    if not body:
        raise ValueError("no rows of data")
    width = len(heads)
    t = pd.DataFrame([(list(r) + [None] * width)[:width] for r in body], columns=heads)
    mp = dict(guess_columns(heads))
    mp.update(mapping or {})
    dcols = [h for h in heads if mp.get(h) == "date"]
    if not dcols:
        raise ValueError("no date column found (a heading containing 'date', 'time' or 'day' is needed)")
    stamp = t[dcols[0]].astype(str)
    for h in dcols[1:2]:
        stamp = stamp + " " + t[h].astype(str)
    when, nbad = _parse_dates(stamp.values)
    notes = []
    if nbad:
        notes.append(dict(date=None, var="", value="", level="check", file=fn,
                          problem="%d rows have a date that could not be read - they are left out" % nbad))
    out = pd.DataFrame(index=when)
    for h in heads:
        name = mp.get(h)
        if not name or name == "date":
            continue
        if name in ("wdir", "cloud_type"):
            out[name] = t[h].values
            continue
        v = pd.to_numeric(t[h], errors="coerce").values.astype(float)
        low = h.lower()
        if name in ("tmax", "tmin", "tdry", "twet", "dew", "grass", "soil50", "soil100") and ("°f" in low or "(f)" in low or "degf" in low):
            v = (v - 32) / 1.8
        if name == "rain" and ("(in" in low or "inch" in low):
            v = v * 25.4                                   # inches of rain -> mm
        if name == "snow" and ("(in" in low or "inch" in low):
            v = v * 2.54                                   # inches of snow -> cm
        if name == "snow" and "mm" in low:
            v = v / 10.0
        if name == "pres" and np.isfinite(v).any() and ("inhg" in low or np.nanmedian(v) < 40):
            v = v * 33.8639
        if name in ("wind", "gust"):
            unit = ("mph" if "mph" in low else "kt" if ("kt" in low or "knot" in low) else "m/s" if ("m/s" in low or "ms-1" in low)
                    else "km/h" if ("km/h" in low or "kmh" in low or "kph" in low or "km/hr" in low) else
                    "bft" if ("beaufort" in low or "force" in low or "bft" in low) else "")
            v = v * {"mph": 1.609344, "kt": 1.852, "m/s": 3.6}.get(unit, 1.0)
            if name == "wind" and unit == "bft":
                name = "wind_bft_in"          # stated as Beaufort force
            elif name == "wind" and unit:
                name = "wind_kmh_in"          # a stated speed unit - never taken for Beaufort force
        out[name] = v
    out = out[out.index.notna()].sort_index()
    if not len(out):
        raise ValueError("no dates could be read")
    if "wdir" in out and pd.to_numeric(out["wdir"], errors="coerce").notna().mean() > 0.8:
        deg = pd.to_numeric(out["wdir"], errors="coerce")
        out["wdir"] = [COMPASS[int(((x % 360) + 11.25) // 22.5) % 16] if np.isfinite(x) else None for x in deg]
    per_day = out.groupby(out.index.normalize()).size()
    if len(per_day) and per_day.median() > 1.5:               # sub-daily readings -> days
        g = out.groupby(out.index.normalize())
        day = pd.DataFrame(index=per_day.index)
        num = [c for c in out.columns if c not in ("wdir", "cloud_type")]
        for c in num:
            if c == "rain":
                tot, how = _daily_rain(out[c], rain_mode)
                day[c] = tot.reindex(day.index)
                notes.append(dict(date=None, var="rain", value="", level="info", file=fn, problem="rain readings taken as %s" % {
                    "interval": "the rain since the reading before (added up for each day)",
                    "daily_cumulative": "a running total that goes back to 0 each day (the day's highest value used)",
                    "cumulative": "a running total that keeps rising (the rises added up for each day)"}[how]))
            elif c in ("snow", "solar", "uv", "sun"):
                day[c] = g[c].sum(min_count=1)
            elif c in ("gust", "tmax"):
                day[c] = g[c].max()                  # the highest of the day's maxima
            elif c in ("tmin", "grass"):
                day[c] = g[c].min()                  # the lowest of the day's minima
            else:
                day[c] = g[c].mean()
        if "tdry" in out:
            if "tmax" not in out:
                day["tmax"] = g["tdry"].max()
            if "tmin" not in out:
                day["tmin"] = g["tdry"].min()
        for c in ("wdir", "cloud_type"):
            if c in out:
                day[c] = g[c].agg(lambda x: x.dropna().mode().iloc[0] if len(x.dropna()) else None)
        notes.append(dict(date=None, var="", value="", level="info", file=fn,
                          problem="%d readings combined into %d days" % (len(out), len(day))))
        out = day
    else:
        out.index = out.index.normalize()
    out["file"] = fn
    return out, notes, {}


# ----------------------------------------------------------------------
#  The data set
# ----------------------------------------------------------------------
class Dataset(object):
    """Everything read from the station's files, plus anything downloaded."""

    def __init__(self, settings=None):
        self.settings = dict(settings or load_settings())
        self.raw = None            # daily values exactly as read
        self.daily = None          # checked daily values with the derived columns
        self.files = []            # one dict per file read
        self.issues = []           # quality-control list
        self.hourly = {}           # 'solar' / 'uv' day-by-hour tables
        self.ref = None            # reference daily weather (Open-Meteo ERA5)
        self.ref_long = None       # the same, for the whole 1991-2020 period (monthly)
        self.metoffice = None      # Met Office historic station monthly table
        self.neutron = None        # neutron-monitor daily series
        self.external = None       # any other daily series
        self.forecast = None       # on-line forecast table
        self.extra_info = {}
        self.excluded = 0
        self._read_notes = []
        self._cache = {}

    # ---- loading
    def load_folder(self, folder, progress=None):
        pats = ("*.xls", "*.xlsx", "*.xlsm", "*.csv", "*.txt")
        files = sorted(set(f for p in pats for f in glob.glob(os.path.join(folder, p))
                           if not os.path.basename(f).startswith("~$")))
        if not files:
            raise RuntimeError("No .xls, .xlsx or .csv files in " + folder)
        return self.load_files(files, progress)

    def load_files(self, files, progress=None, process=True):
        frames, self.files, notes, hourly = [], [], [], {"solar": [], "uv": []}
        for i, f in enumerate(files):
            if progress:
                progress(i, len(files), os.path.basename(f))
            info = {"file": os.path.basename(f), "path": f, "kind": "", "days": 0, "first": "", "last": "",
                    "status": "ok"}
            try:
                try:
                    df, n, h = read_register(f)
                    info["kind"] = "monthly register"
                except ValueError:
                    df, n, h = read_table(f, self.settings.get("mapping"), self.settings.get("rain_mode", "auto"))
                    info["kind"] = "table"
                frames.append(df)
                notes.extend(n)
                for k in h:
                    hourly[k].append(h[k])
                info.update(days=len(df), first=str(df.index.min().date()), last=str(df.index.max().date()))
            except Exception as e:
                info["status"] = "NOT READ: %s" % e
            self.files.append(info)
        # list the files in date order (files that could not be read go last)
        self.files.sort(key=lambda x: (x["first"] == "", x["first"], x["file"].lower()))
        if not frames:
            reasons = sorted(set(x["status"].replace("NOT READ: ", "") for x in self.files))
            raise RuntimeError("None of the %d files could be read.\n\n%s" % (len(self.files), "\n".join(reasons[:3])))
        raw = pd.concat(frames, sort=False)
        dup = raw.index.duplicated(keep="last")
        for d in raw.index[dup].unique():
            notes.append(dict(date=d.date(), var="", value="", level="check", file="",
                              problem="this date is in more than one file - the later file is used"))
        raw = raw[~raw.index.duplicated(keep="last")].sort_index()
        self.raw = raw
        self.hourly = {k: pd.concat(v).sort_index() for k, v in hourly.items() if v}
        self._read_notes = notes
        if process:
            self.process()
        return self

    # ---- checks and derived values
    def process(self):
        s = self.settings
        raw = self.raw
        full = pd.date_range(raw.index.min(), raw.index.max(), freq="D")
        d = raw.reindex(full)
        issues = list(self._read_notes)
        self.extra_info = {}

        def flag(date, var, value, problem, level="check"):
            issues.append(dict(date=date.date() if hasattr(date, "date") else date, var=var, value=value,
                               problem=problem, level=level, file=""))

        missing = d.index[d.drop(columns=["file"], errors="ignore").isna().all(axis=1)]
        for run in _runs(missing):
            flag(run[0], "", "", "no record for %s" % ("this day" if len(run) == 1 else "%d days to %s" %
                                                         (len(run), run[-1].date())), "missing")
        for c in VARS:
            if c not in d:
                d[c] = np.nan
        # --- wind: Beaufort force in the older files, km/h in the newer ones
        d["wind_bft"], d["wind_kmh"] = np.nan, np.nan
        if "wind" in d:
            w = d["wind"]
            kmh_month = {}
            for (y, m), g in w.groupby([w.index.year, w.index.month]):
                v = g.dropna()
                kmh_month[(y, m)] = bool(len(v) and ((np.abs(v - v.round()) > 0.01).any() or v.max() > 12))
            if str(s.get("wind_kmh_from", "auto")).lower() != "auto":
                try:
                    y0, m0 = [int(x) for x in str(s["wind_kmh_from"]).split("-")[:2]]
                    kmh_month = {k: k >= (y0, m0) for k in kmh_month}
                except Exception:
                    pass
            is_kmh = pd.Series([kmh_month.get((t.year, t.month), False) for t in d.index], index=d.index)
            d.loc[is_kmh, "wind_kmh"] = w[is_kmh]
            d.loc[is_kmh, "wind_bft"] = kmh_to_beaufort(w[is_kmh].values)
            d.loc[~is_kmh, "wind_bft"] = w[~is_kmh]
            ks = sorted(k for k, v in kmh_month.items() if v)
            if ks and not all(kmh_month.values()):
                self.extra_info["wind_change"] = "%s %d" % (MONTHS[ks[0][1] - 1], ks[0][0])
                issues.append(dict(date=_dt.date(ks[0][0], ks[0][1], 1), var="wind", value="", level="info", file="",
                                   problem="wind strength changes from Beaufort force to km/h from this month "
                                   "(km/h values are also turned into Beaufort force so the whole record can "
                                   "be compared)"))
                odd = d.index[is_kmh & w.isin([1.0, 2.0, 3.0, 4.0])]
                for t in odd:
                    flag(t, "wind", w[t], "whole number in a km/h month - may be a Beaufort force (taken as km/h)")
        for c, kind in (("wind_kmh_in", "kmh"), ("wind_bft_in", "bft")):      # units stated in a table heading
            if c in d and pd.to_numeric(d[c], errors="coerce").notna().any():
                v = pd.to_numeric(d[c], errors="coerce")
                m = v.notna()
                if kind == "kmh":
                    d.loc[m, "wind_kmh"] = v[m]
                    d.loc[m, "wind_bft"] = kmh_to_beaufort(v[m].values)
                else:
                    d.loc[m, "wind_bft"] = v[m]
                    d.loc[m, "wind_kmh"] = np.nan
        # --- wind direction and cloud type
        if "wdir" not in d:
            d["wdir"] = None
        wd = d["wdir"].map(lambda x: str(x).strip().upper() if isinstance(x, str) and x.strip() else None)
        wd = wd.replace({"CALM": "C", "0": "C", "0.0": "C", "VAR": None, "-": None})
        bad = wd[~wd.isin(COMPASS + ["C"]) & wd.notna()]
        for t, v in bad.items():
            flag(t, "wdir", v, "wind direction not recognised - left out")
        d["wdir"] = wd.where(wd.isin(COMPASS + ["C"]))
        d["wdir_deg"] = d["wdir"].map(compass_deg)
        if "cloud_type" not in d:
            d["cloud_type"] = None
        ct = d["cloud_type"].map(lambda x: str(x).strip().lower().rstrip(".") if isinstance(x, str) and x.strip() else None)
        bad = ct[~ct.isin(list(CLOUD_TYPES)) & ct.notna()]
        for t, v in bad.items():
            flag(t, "cloud_type", v, "cloud type not recognised", "info")
        d["cloud_type"] = ct.where(ct.isin(list(CLOUD_TYPES))).replace({"cl": "c"})
        # --- pressure to sea level if the station values are not already
        if not s.get("pressure_is_msl", True):
            d["pres"] = msl_pressure(d["pres"].values, float(s.get("altitude_m", 0)), d["tdry"].values)
        # --- limits
        limits = {"tmax": (-25, 42), "tmin": (-30, 30), "tdry": (-30, 42), "twet": (-30, 35), "hum": (5, 100),
                  "pres": (925, 1060), "rain": (0, 200), "snow": (0, 200), "cloud": (0, 9), "grass": (-35, 30),
                  "soil50": (-5, 30), "soil100": (-2, 26), "wind_bft": (0, 12), "wind_kmh": (0, 200)}
        bad_cells = []
        for c, (lo, hi) in limits.items():
            v = d[c]
            for t in v.index[(v < lo) | (v > hi)]:
                flag(t, c, v[t], "outside the possible range %g to %g" % (lo, hi), "error")
                bad_cells.append((t, c))
        chk = [("tmax", "tmin", "maximum is below the minimum"), ("tmax", "tdry", "maximum is below the dry bulb"),
               ("tdry", "tmin", "dry bulb is below the minimum"), ("tdry", "twet", "wet bulb is above the dry bulb")]
        for a, b, msg in chk:
            m = d[a] < d[b] - 0.05
            for t in d.index[m]:
                flag(t, a, "%g / %g" % (d[a][t], d[b][t]), msg, "error" if a == "tmax" and b == "tmin" else "check")
                if a == "tmax" and b == "tmin":
                    bad_cells += [(t, a), (t, b)]
        m = d["grass"] > d["tmin"] + 3
        for t in d.index[m]:
            flag(t, "grass", "%g / %g" % (d["grass"][t], d["tmin"][t]), "grass minimum well above the air minimum")
        # --- spikes: a jump away from both neighbours far beyond what is normal for that element
        for c, k in (("tmax", 6), ("tmin", 6), ("pres", 6), ("soil50", 8), ("soil100", 8), ("hum", 6)):
            v = d[c]
            dev = v - (v.shift(1) + v.shift(-1)) / 2
            if not dev.notna().any():
                continue
            mad = np.nanmedian(np.abs(dev - np.nanmedian(dev)))
            floor = {"tmax": 6.0, "tmin": 6.0, "pres": 22.0, "soil50": 1.5, "soil100": 1.0, "hum": 30.0}[c]
            if np.isfinite(mad) and mad > 0:
                for t in d.index[np.abs(dev) > max(k * 1.4826 * mad, floor)]:
                    flag(t, c, v[t], "sudden jump: %+.1f %s away from the days either side" % (dev[t], var_unit(c)))
        # --- the same value day after day
        for c, n in (("tmax", 4), ("tmin", 4), ("pres", 4), ("hum", 7), ("soil50", 8), ("soil100", 12), ("grass", 4)):
            v = d[c]
            grp = (v != v.shift()).cumsum()
            for _, g in v.groupby(grp):
                if len(g) >= n and g.notna().all():
                    flag(g.index[0], c, g.iloc[0], "the same value for %d days running (to %s)" %
                         (len(g), g.index[-1].date()))
        # --- humidity against the wet and dry bulb
        d["rh_calc"] = rh_from_wet_bulb(d["tdry"].values, d["twet"].values, d["pres"].values)
        d.loc[d["tdry"].isna() | d["twet"].isna(), "rh_calc"] = np.nan
        diff = d["hum"] - d["rh_calc"]
        self.extra_info["rh_check"] = (float(np.nanmedian(diff)), float(np.nanmedian(np.abs(diff)))) if diff.notna().any() else None
        for t in d.index[np.abs(diff) > 15]:
            flag(t, "hum", "%g / %.0f" % (d["hum"][t], d["rh_calc"][t]),
                 "humidity differs by more than 15 % from the value worked out from the dry and wet bulb")
        # --- leave the impossible values out of the analysis (the files themselves are never changed)
        self.excluded = 0
        if s.get("exclude_flagged", True):
            for t, c in set(bad_cells):
                d.loc[t, c] = np.nan
            self.excluded = len(set(bad_cells))
        for item in s.get("excluded_cells", []):          # values the observers chose to leave out
            try:
                t, c = pd.Timestamp(item[0]), item[1]
                if t in d.index and c in d:
                    d.loc[t, c] = np.nan
                    self.excluded += 1
                    if c == "wind":
                        d.loc[t, ["wind_bft", "wind_kmh"]] = np.nan
            except Exception:
                pass
        # derived values follow their sources: a left-out km/h reading also removes the force made from it,
        # and the humidity from the wet and dry bulb is worked out again from the checked readings
        gone = set(bad_cells) if s.get("exclude_flagged", True) else set()
        for item in s.get("excluded_cells", []):
            try:
                gone.add((pd.Timestamp(item[0]), item[1]))
            except Exception:
                pass
        for tt, c in gone:
            if c == "wind_kmh" and tt in d.index:
                d.loc[tt, "wind_bft"] = np.nan
        d["rh_calc"] = rh_from_wet_bulb(d["tdry"].values, d["twet"].values, d["pres"].values)
        d.loc[d["tdry"].isna() | d["twet"].isna(), "rh_calc"] = np.nan
        d.loc[d["rh_calc"] > 100, "rh_calc"] = np.where(d.loc[d["rh_calc"] > 100, "rh_calc"] > 103, np.nan, 100.0)
        # --- observation-day convention
        if s.get("throwback"):
            for c in ("tmax", "rain", "snow"):
                d[c] = d[c].shift(-1)
        # --- derived values
        d["tmean"] = (d["tmax"] + d["tmin"]) / 2
        d["dtr"] = d["tmax"] - d["tmin"]
        hum_use = d["hum"].where(d["hum"].notna(), d["rh_calc"])
        d["dew"] = dew_point(d["tdry"].values, hum_use.values)
        d["grass_diff"] = d["tmin"] - d["grass"]
        gap = pd.Series(d.index, index=d.index).diff().dt.days
        d["pres_change"] = d["pres"].diff().where(gap == 1)
        d["hdd"] = (15.5 - d["tmean"]).clip(lower=0)
        d["cdd"] = (d["tmean"] - 22).clip(lower=0)
        d["gdd"] = (d["tmean"] - 5.5).clip(lower=0)
        d["wind_est_kmh"] = d["wind_kmh"].where(d["wind_kmh"].notna(),
                                                pd.Series(beaufort_to_kmh(d["wind_bft"].values), index=d.index))
        self.daily = d
        self.issues = sorted(issues, key=lambda x: (str(x["date"] or "0000"), x["var"]))
        self._attach_extras()
        return self

    def _attach_extras(self):
        """Put downloaded series beside the station's own columns so any of them can be charted together."""
        d = self.daily
        if d is None:
            return
        for c in list(EXTRA_VARS):
            if c in d:
                del d[c]
        if self.ref is not None:
            for c in self.ref.columns:
                d[c] = self.ref[c].reindex(d.index)
        if self.neutron is not None:
            d["neutron"] = self.neutron.reindex(d.index)
        if self.external is not None:
            d["external"] = self.external.reindex(d.index)
        self._cache = {}

    def available(self, extras=True):
        """Names of the quantities that actually hold data."""
        d = self.daily
        keys = list(VARS) + (list(EXTRA_VARS) if extras else [])
        return [k for k in keys if k in d and d[k].notna().sum() > 0]

    def period(self, start=None, end=None):
        d = self.daily
        if start is not None:
            d = d[d.index >= pd.Timestamp(start)]
        if end is not None:
            d = d[d.index <= pd.Timestamp(end)]
        return d

    def span(self):
        return self.daily.index.min(), self.daily.index.max()

    def n_years(self):
        a, b = self.span()
        return (b - a).days / 365.25

    def issues_frame(self):
        if not self.issues:
            return pd.DataFrame(columns=["Date", "Element", "Value", "Problem", "Level", "File"])
        return pd.DataFrame([{"Date": str(x["date"] or ""),
                              "Element": var_label(x["var"], False) if x["var"] in VARS else x["var"],
                              "Value": x["value"], "Problem": x["problem"], "Level": x["level"],
                              "File": x.get("file", "")} for x in self.issues])

    def export_clean(self, path):
        """Checked daily data (with derived columns) to .xlsx or .csv - a new file, never the originals."""
        mine = {os.path.normcase(os.path.abspath(f.get("path", ""))) for f in self.files if f.get("path")}
        if os.path.normcase(os.path.abspath(path)) in mine:
            raise ValueError("%s is one of the station's own files - it is never written to. Choose another name." % os.path.basename(path))
        cols = [c for c in list(VARS) + ["wdir", "cloud_type"] if c in self.daily and self.daily[c].notna().any()]
        out = self.daily[cols].copy()
        out.columns = [var_label(c) if c in VARS else {"wdir": "Wind direction", "cloud_type": "Cloud type"}[c]
                       for c in cols]
        out.index.name = "Date"
        if path.lower().endswith(".xlsx"):
            with pd.ExcelWriter(path) as xw:
                out.to_excel(xw, sheet_name="Daily")
                monthly_table(self.daily, self.settings).to_excel(xw, sheet_name="Monthly")
                _safe_cells(self.issues_frame()).to_excel(xw, sheet_name="Checks", index=False)
        else:
            out.to_csv(path, float_format="%.3f")
        return path


def _safe_cells(df):
    """Text copied from the station's files that starts like a spreadsheet formula (=, +, @) is written with a
    leading apostrophe so Excel shows it as text instead of running it."""
    df = df.copy()
    for c in df.columns:
        if df[c].dtype == object:
            df[c] = df[c].map(lambda x: "'" + x if isinstance(x, str) and x[:1] in ("=", "+", "@") else x)
    return df


def _runs(index):
    """Split a DatetimeIndex into runs of consecutive days."""
    runs, cur = [], []
    for t in index:
        if cur and (t - cur[-1]).days != 1:
            runs.append(cur)
            cur = []
        cur.append(t)
    if cur:
        runs.append(cur)
    return runs


# ======================================================================
#  PART B - ANALYSIS: summaries, records, rainfall, pressure, statistics,
#  forecasting tools and the internet downloads
# ======================================================================
def _ym(d):
    return [d.index.year, d.index.month]


def _first_date(s, value):
    hit = s.index[s == value]
    return hit[0].strftime("%d %b %Y") if len(hit) else ""


def _dated(s, how):
    """(value, 'dd Mon yyyy') of the highest or lowest value in a series."""
    s = s.dropna()
    if not len(s):
        return np.nan, ""
    v = s.max() if how == "max" else s.min()
    return v, _first_date(s, v)


def summarise(g, s=None):
    """One row of the station summary for any block of days (a month, a year, a season)."""
    s = s or DEFAULT_SETTINGS
    rd, wd = float(s.get("rain_day_mm", 0.2)), float(s.get("wet_day_mm", 1.0))
    o = OrderedDict()
    o["Days with data"] = int(g["tmax"].notna().sum() if g["tmax"].notna().any() else g["rain"].notna().sum())
    o["Mean max °C"] = g["tmax"].mean()
    o["Mean min °C"] = g["tmin"].mean()
    o["Mean temp °C"] = g["tmean"].mean()
    o["Highest max °C"], o["on (max)"] = _dated(g["tmax"], "max")
    o["Lowest min °C"], o["on (min)"] = _dated(g["tmin"], "min")
    o["Lowest max °C"] = g["tmax"].min()
    o["Highest min °C"] = g["tmin"].max()
    o["Lowest grass min °C"] = g["grass"].min()
    o["Rain total mm"] = g["rain"].sum(min_count=1)
    o["Days with rain data"] = int(g["rain"].notna().sum())
    o["Rain days (>=%g mm)" % rd] = int((g["rain"] >= rd).sum())
    o["Wet days (>=%g mm)" % wd] = int((g["rain"] >= wd).sum())
    o["Wettest day mm"], o["on (rain)"] = _dated(g["rain"], "max")
    o["Mean pressure hPa"] = g["pres"].mean()
    o["Highest pressure hPa"] = g["pres"].max()
    o["Lowest pressure hPa"] = g["pres"].min()
    o["Mean humidity %"] = g["hum"].mean()
    o["Mean cloud oktas"] = g["cloud"].mean()
    o["Mean wind force"] = g["wind_bft"].mean()
    o["Air frosts"] = int((g["tmin"] < 0).sum())
    o["Ground frosts"] = int((g["grass"] < 0).sum())
    o["Days >=20 °C"] = int((g["tmax"] >= 20).sum())
    o["Days >=25 °C"] = int((g["tmax"] >= 25).sum())
    o["Days >=30 °C"] = int((g["tmax"] >= 30).sum())
    o["Snow days"] = int((g["snow"] > 0).sum())
    o["Mean soil 50 cm °C"] = g["soil50"].mean()
    o["Mean soil 100 cm °C"] = g["soil100"].mean()
    o["Heating degree days"] = g["hdd"].sum(min_count=1)
    o["Growing degree days"] = g["gdd"].sum(min_count=1)
    return o


def monthly_table(d, s=None):
    rows = []
    for (y, m), g in d.groupby(_ym(d)):
        o = OrderedDict([("Year", int(y)), ("Month", MONTHS[m - 1])])
        o.update(summarise(g, s))
        rows.append(o)
    return pd.DataFrame(rows)


def annual_table(d, s=None):
    rows = []
    for y, g in d.groupby(d.index.year):
        o = OrderedDict([("Year", int(y))])
        o.update(summarise(g, s))
        o["Days missing"] = int(g["tmax"].isna().sum())
        rows.append(o)
    return pd.DataFrame(rows)


def season_table(d, s=None):
    """Meteorological seasons; winter takes December into the following year's winter."""
    rows = []
    sy = np.where(d.index.month == 12, d.index.year + 1, d.index.year)
    sn = [SEASONS[m] for m in d.index.month]
    for (y, n), g in d.groupby([sy, sn]):
        if len(g) < 60:
            continue
        o = OrderedDict([("Season", "%s %d" % (n, y)), ("_o", y * 10 + ["Winter", "Spring", "Summer", "Autumn"].index(n))])
        o.update(summarise(g, s))
        rows.append(o)
    t = pd.DataFrame(rows)
    return t.sort_values("_o").drop(columns="_o").reset_index(drop=True) if len(t) else t


def monthly_series(d, var, min_days=20):
    """One value a month (mean or total, as suits the element). A monthly mean needs at least min_days
    readings; a monthly TOTAL (rain, snow, sun, degree days) needs every day of the month, because a total
    with days missing is not a full month's total."""
    g = d[var].groupby(_ym(d))
    if var_agg(var) == "sum":
        full = pd.Series([pd.Period("%d-%02d" % (y, m)).days_in_month for y, m in g.count().index], index=g.count().index)
        v = g.sum(min_count=1).where(g.count() >= full)
    else:
        v = g.mean().where(g.count() >= min_days)
    v.index = pd.to_datetime(["%d-%02d-01" % (y, m) for y, m in v.index])
    return v


def climatology(d, var):
    """The station's own average for each calendar month (all the years loaded)."""
    ms = monthly_series(d, var)
    g = ms.groupby(ms.index.month)
    return pd.DataFrame({"normal": g.mean(), "years": g.count(), "lowest": g.min(), "highest": g.max()}).reindex(range(1, 13))


def reference_normals(ds, var):
    """1991-2020 monthly averages from the downloaded reference (ERA5), if there is one."""
    key = {"tmax": "ref_tmax", "tmin": "ref_tmin", "tmean": "ref_tmean", "rain": "ref_rain"}.get(var)
    if ds.ref_long is None or key not in ds.ref_long:
        return None
    r = ds.ref_long[key]
    r = r[(r.index.year >= 1991) & (r.index.year <= 2020)]
    g = r.groupby([r.index.year, r.index.month])
    ms = g.sum() if var == "rain" else g.mean()
    return ms.groupby(level=1).mean().reindex(range(1, 13))


def anomalies(ds, var, d=None):
    """Each month against normal. Normal = the station's own average, or the 1991-2020 reference."""
    d = ds.daily if d is None else d
    ms = monthly_series(d, var)
    base = "station"
    norm = climatology(ds.daily, var)["normal"]
    if ds.settings.get("baseline") == "reference" or ds.n_years() < 5:
        rn = reference_normals(ds, var)
        if rn is not None:
            norm, base = rn, "reference"
    n = pd.Series([norm.get(t.month, np.nan) for t in ms.index], index=ms.index)
    out = pd.DataFrame({"value": ms, "normal": n, "anomaly": ms - n})
    out["percent"] = 100.0 * ms / n.where(n > 0)
    out.attrs["base"] = ("the station's own %d-year average" % max(1, round(ds.n_years())) if base == "station"
                         else "the 1991-2020 average of the reference data (ERA5) for this place")
    return out


def records(d):
    rows = []
    for k in ("tmax", "tmin", "tmean", "tdry", "dew", "dtr", "grass", "soil50", "soil100", "hum", "pres",
              "pres_change", "rain", "snow", "wind_bft", "wind_kmh", "solar"):
        if k not in d or not d[k].notna().any():
            continue
        hi, hd = _dated(d[k], "max")
        lo, ld = _dated(d[k], "min")
        rows.append(OrderedDict([("Element", var_label(k)), ("Highest", hi), ("Date of highest", hd),
                                 ("Lowest", lo), ("Date of lowest", ld)]))
    ms = monthly_series(d, "rain")
    if ms.notna().any():
        rows.append(OrderedDict([("Element", "Monthly rainfall (mm)"), ("Highest", ms.max()),
                                 ("Date of highest", ms.idxmax().strftime("%b %Y")), ("Lowest", ms.min()),
                                 ("Date of lowest", ms.idxmin().strftime("%b %Y"))]))
    for k, lab in (("tmean", "Monthly mean temperature (°C)"),):
        m2 = monthly_series(d, k)
        if m2.notna().any():
            rows.append(OrderedDict([("Element", lab), ("Highest", m2.max()), ("Date of highest", m2.idxmax().strftime("%b %Y")),
                                     ("Lowest", m2.min()), ("Date of lowest", m2.idxmin().strftime("%b %Y"))]))
    return pd.DataFrame(rows)


def records_by_month(d, var):
    rows = []
    for m in range(1, 13):
        g = d[var][d.index.month == m]
        hi, hd = _dated(g, "max")
        lo, ld = _dated(g, "min")
        rows.append(OrderedDict([("Month", MONTHS[m - 1]), ("Highest", hi), ("Date of highest", hd),
                                 ("Lowest", lo), ("Date of lowest", ld)]))
    return pd.DataFrame(rows)


def top_n(d, var, n=10, highest=True):
    s = d[var].dropna().sort_values(ascending=not highest).head(n)
    return pd.DataFrame({"Rank": range(1, len(s) + 1), "Date": [t.strftime("%d %b %Y") for t in s.index],
                         var_label(var): s.values})


def on_this_day(d, month, day):
    g = d[(d.index.month == month) & (d.index.day == day)]
    cols = [c for c in ("tmax", "tmin", "rain", "pres", "hum", "cloud", "wind_bft", "wdir", "cloud_type", "snow") if c in g]
    t = g[cols].copy()
    t.insert(0, "Year", g.index.year)
    return t.rename(columns={c: var_label(c) for c in cols if c in VARS}).rename(
        columns={"wdir": "Wind direction", "cloud_type": "Cloud type"}).reset_index(drop=True)


def spells(cond, values=None, min_len=2):
    """Runs of days on which a condition holds. cond: True/False a day (missing days end a spell)."""
    out = []
    c = cond.fillna(False).astype(bool)
    grp = (c != c.shift()).cumsum()
    for _, g in c.groupby(grp):
        if g.iloc[0] and len(g) >= min_len:
            row = OrderedDict([("Start", g.index[0].strftime("%d %b %Y")), ("End", g.index[-1].strftime("%d %b %Y")),
                               ("Days", len(g))])
            if values is not None:
                row["Total"] = float(values[g.index].sum())
            out.append(row)
    t = pd.DataFrame(out, columns=["Start", "End", "Days"] + (["Total"] if values is not None else []))
    return t.sort_values("Days", ascending=False).reset_index(drop=True)


def rain_by_wind(d, s=None):
    """Rainfall against the wind direction written down on the same day."""
    rd = float((s or DEFAULT_SETTINGS).get("rain_day_mm", 0.2))
    rows = []
    for w in COMPASS + ["C"]:
        g = d[d["wdir"] == w]
        if not len(g):
            rows.append(OrderedDict([("Direction", w), ("Days", 0), ("Rain total mm", 0.0), ("Share of rain %", 0.0),
                                     ("Mean per day mm", np.nan), ("Rain days %", np.nan)]))
            continue
        rows.append(OrderedDict([("Direction", w if w != "C" else "Calm"), ("Days", len(g)),
                                 ("Rain total mm", g["rain"].sum()), ("Share of rain %", 0.0),
                                 ("Mean per day mm", g["rain"].mean()), ("Rain days %", 100.0 * (g["rain"] >= rd).mean())]))
    t = pd.DataFrame(rows)
    tot = t["Rain total mm"].sum()
    t["Share of rain %"] = 100.0 * t["Rain total mm"] / tot if tot else 0.0
    return t


def wind_rose_table(d):
    """Days from each direction, split by Beaufort force."""
    bands = [("0-1", 0, 1), ("2", 2, 2), ("3", 3, 3), ("4", 4, 4), ("5+", 5, 12)]
    t = pd.DataFrame(0, index=COMPASS, columns=[b[0] for b in bands])
    for name, lo, hi in bands:
        m = (d["wind_bft"] >= lo) & (d["wind_bft"] <= hi)
        c = d.loc[m, "wdir"].value_counts()
        for w in COMPASS:
            t.loc[w, name] = int(c.get(w, 0))
    return t


def cloud_type_table(d):
    c = d["cloud_type"].value_counts()
    t = pd.DataFrame({"Cloud type": [CLOUD_TYPES.get(k, k) for k in c.index], "Days": c.values})
    t["% of days"] = 100.0 * t["Days"] / max(1, t["Days"].sum())
    rain = [d.loc[d["cloud_type"] == k, "rain"].mean() for k in c.index]
    t["Mean rain that day mm"] = rain
    return t


def growing_season(d):
    """Thermal growing season: from the first run of 5 days with mean above 5 °C (after 1 Jan)
    to the first run of 5 days below 5 °C after 1 July."""
    rows = []
    for y, g in d.groupby(d.index.year):
        tm = g["tmean"]
        if tm.notna().sum() < 300:
            continue
        warm = (tm > 5).astype(int).rolling(5).sum() == 5
        cold = (tm < 5).astype(int).rolling(5).sum() == 5
        st = warm[warm].index.min()
        en = cold[(cold) & (cold.index >= pd.Timestamp(y, 7, 1))].index.min()
        st = st - pd.Timedelta(days=4) if pd.notna(st) else None
        en = en - pd.Timedelta(days=4) if pd.notna(en) else pd.Timestamp(y, 12, 31)
        rows.append(OrderedDict([("Year", y), ("Start", st.strftime("%d %b") if st is not None else ""),
                                 ("End", en.strftime("%d %b")), ("Length days", (en - st).days if st is not None else np.nan),
                                 ("Last air frost (spring)", _edge_frost(g, True)), ("First air frost (autumn)", _edge_frost(g, False)),
                                 ("Growing degree days", g["gdd"].sum())]))
    return pd.DataFrame(rows)


def _edge_frost(g, spring):
    y = g.index[0].year
    f = g.index[(g["tmin"] < 0)]
    f = f[f < pd.Timestamp(y, 7, 1)] if spring else f[f >= pd.Timestamp(y, 7, 1)]
    return (f.max() if spring else f.min()).strftime("%d %b") if len(f) else "none"


def spi(ds, scale=3):
    """Standardised Precipitation Index (McKee et al. 1993): k-month rainfall totals turned into a
    standard normal score through a gamma distribution. With fewer than 10 years the fit pools all
    calendar months (provisional); with a downloaded reference it uses the 1991-2020 reference."""
    ms = monthly_series(ds.daily, "rain")
    tot = ms.rolling(scale).sum()
    how = "pooled"
    refs = None
    if ds.ref_long is not None and "ref_rain" in ds.ref_long:
        r = ds.ref_long["ref_rain"]
        g = r.groupby([r.index.year, r.index.month]).sum()
        g.index = pd.to_datetime(["%d-%02d-01" % (y, m) for y, m in g.index])
        refs = g.rolling(scale).sum().dropna()
        how = "reference"
    elif ds.n_years() >= 10:
        refs, how = tot.dropna(), "station"
    out = pd.Series(np.nan, index=tot.index)
    if not HAVE_SCIPY or tot.notna().sum() < 6:
        return out, "not enough data"
    for m in range(1, 13):
        sel = tot.index.month == m
        sample = (refs[refs.index.month == m] if refs is not None else tot.dropna()).values
        sample = sample[np.isfinite(sample)]
        if len(sample) < 6:
            continue
        pos = sample[sample > 0]
        q = 1.0 - len(pos) / float(len(sample))
        if len(pos) < 4 or np.std(pos) < 1e-6 * max(1.0, np.mean(pos)):
            continue                                    # no spread in the totals: no distribution can be fitted
        try:
            a, _, sc = _st.gamma.fit(pos, floc=0)
        except Exception:
            continue
        if not (np.isfinite(a) and np.isfinite(sc) and a > 0 and sc > 0):
            continue
        x = tot[sel]
        p = q + (1 - q) * _st.gamma.cdf(x.clip(lower=0), a, loc=0, scale=sc)
        out[sel] = _st.norm.ppf(np.clip(p, 0.001, 0.999))
    out[tot.isna()] = np.nan
    if tot.notna().any() and not out.notna().any():
        return out, "the monthly totals do not vary enough (or are too few) to fit a distribution"
    note = {"pooled": "PROVISIONAL: fewer than 10 years, so all months are pooled to fit the distribution",
            "station": "fitted to the station's own record, month by month",
            "reference": "fitted to the 1991-2020 reference rainfall (ERA5) for this place, month by month"}[how]
    return out, note


def spi_class(v):
    if not np.isfinite(v):
        return ""
    for lim, name in ((2, "extremely wet"), (1.5, "very wet"), (1, "moderately wet"), (-1, "near normal"),
                      (-1.5, "moderately dry"), (-2, "severely dry")):
        if v >= lim:
            return name
    return "extremely dry"


def pressure_events(d):
    """Deep lows, high pressure and the biggest day-to-day changes."""
    rows = []
    for t in d.index[d["pres"] < 985]:
        rows.append(("Deep low (<985 hPa)", t, d["pres"][t], d["pres_change"][t]))
    for t in d.index[d["pres"] > 1040]:
        rows.append(("Very high (>1040 hPa)", t, d["pres"][t], d["pres_change"][t]))
    for t in d.index[d["pres_change"] <= -15]:
        rows.append(("Rapid fall (15 hPa or more in a day)", t, d["pres"][t], d["pres_change"][t]))
    for t in d.index[d["pres_change"] >= 15]:
        rows.append(("Rapid rise (15 hPa or more in a day)", t, d["pres"][t], d["pres_change"][t]))
    out = []
    for kind, t, p, ch in sorted(rows, key=lambda x: x[1]):
        nxt = t + pd.Timedelta(days=1)
        out.append(OrderedDict([("Event", kind), ("Date", t.strftime("%d %b %Y")), ("Pressure hPa", p),
                                ("Change in a day hPa", ch), ("Rain that day mm", d["rain"].get(t, np.nan)),
                                ("Rain next day mm", d["rain"].get(nxt, np.nan)), ("Wind force", d["wind_bft"].get(t, np.nan)),
                                ("Wind from", d["wdir"].get(t, ""))]))
    return pd.DataFrame(out, columns=["Event", "Date", "Pressure hPa", "Change in a day hPa", "Rain that day mm",
                                      "Rain next day mm", "Wind force", "Wind from"])


def pressure_bands(d, s=None):
    """How rain, wind and cloud go with the pressure and with its change."""
    rd = float((s or DEFAULT_SETTINGS).get("rain_day_mm", 0.2))
    rows = []
    for lab, m in (("below 1000 hPa", d["pres"] < 1000), ("1000 to 1010", (d["pres"] >= 1000) & (d["pres"] < 1010)),
                   ("1010 to 1020", (d["pres"] >= 1010) & (d["pres"] < 1020)), ("1020 to 1030", (d["pres"] >= 1020) & (d["pres"] < 1030)),
                   ("1030 hPa and above", d["pres"] >= 1030), ("falling 5 hPa or more", d["pres_change"] <= -5),
                   ("steady (within 2 hPa)", d["pres_change"].abs() < 2), ("rising 5 hPa or more", d["pres_change"] >= 5)):
        g = d[m.fillna(False)]
        nx = d["rain"].shift(-1)[g.index]
        rows.append(OrderedDict([("Pressure", lab), ("Days", len(g)), ("Rain days %", 100 * (g["rain"] >= rd).mean() if len(g) else np.nan),
                                 ("Mean rain mm", g["rain"].mean()), ("Rain next day %", 100 * (nx >= rd).mean() if len(g) else np.nan),
                                 ("Mean wind force", g["wind_bft"].mean()), ("Mean cloud oktas", g["cloud"].mean())]))
    return pd.DataFrame(rows)


# ----------------------------------------------------------------------
#  Statistics
# ----------------------------------------------------------------------
def deseasonalised(d, var):
    """Monthly values with the average seasonal cycle taken away (needs 2 or more years)."""
    ms = monthly_series(d, var)
    return (ms - ms.groupby(ms.index.month).transform("mean")).dropna()


def mann_kendall(y):
    """Mann-Kendall trend test (no ties correction beyond the standard variance term). Returns (S, z, p)."""
    y = np.asarray(y, float)
    n = len(y)
    s = sum(np.sign(y[j] - y[i]) for i in range(n - 1) for j in range(i + 1, n))
    _, counts = np.unique(y, return_counts=True)
    var = (n * (n - 1) * (2 * n + 5) - sum(c * (c - 1) * (2 * c + 5) for c in counts)) / 18.0
    z = 0.0 if var <= 0 or s == 0 else (s - np.sign(s)) / math.sqrt(var)
    p = 2 * (1 - _st.norm.cdf(abs(z))) if HAVE_SCIPY else np.nan
    return s, z, p


def trend(series, per="year"):
    """Straight-line trend of a monthly series, per year or per decade, with honest uncertainty."""
    s = series.dropna()
    out = OrderedDict(n=len(s))
    if len(s) < 8 or not HAVE_SCIPY:
        out["text"] = "Too few values for a trend."
        return out
    x = np.asarray((s.index - s.index[0]).days, float) / 365.25
    k = 10.0 if per == "decade" else 1.0
    lr = _st.linregress(x, s.values)
    r1 = np.corrcoef(s.values[:-1] - np.polyval([lr.slope, lr.intercept], x[:-1]),
                     s.values[1:] - np.polyval([lr.slope, lr.intercept], x[1:]))[0, 1] if len(s) > 4 else 0
    r1 = 0 if not np.isfinite(r1) else max(0.0, r1)
    neff = max(3.0, len(s) * (1 - r1) / (1 + r1))                 # fewer independent values when months resemble their neighbours
    se = lr.stderr * math.sqrt((len(s) - 2) / max(1.0, neff - 2))
    tcrit = _st.t.ppf(0.975, max(1, neff - 2))
    sen = _st.theilslopes(s.values, x)
    S, z, pmk = mann_kendall(s.values)
    out.update(slope=lr.slope * k, lo=(lr.slope - tcrit * se) * k, hi=(lr.slope + tcrit * se) * k,
               p_ols=2 * (1 - _st.t.cdf(abs(lr.slope / se), max(1, neff - 2))) if se > 0 else np.nan,
               sen=sen[0] * k, sen_lo=sen[2] * k, sen_hi=sen[3] * k, mk_z=z, mk_p=pmk, r1=r1, neff=neff,
               intercept=lr.intercept, slope_raw=lr.slope, years=float(x[-1]))
    return out


def trend_sentence(tr, unit, n_years):
    if "slope" not in tr:
        return tr.get("text", "")
    sig = tr["lo"] > 0 or tr["hi"] < 0
    txt = ("Trend %+.2f %s per year (95%% range %+.2f to %+.2f; Theil-Sen %+.2f; Mann-Kendall p = %.2f). " %
           (tr["slope"], unit, tr["lo"], tr["hi"], tr["sen"], tr["mk_p"]))
    if n_years < 10:
        txt += ("The record is only %.1f years long: this line describes these years and says nothing reliable "
                "about climate change - at least 10 years, and preferably 30, are needed." % n_years)
    elif sig:
        txt += "The range does not include zero, so the trend is statistically significant at the 5% level."
    else:
        txt += "The range includes zero: no significant trend."
    return txt


def describe(d, keys):
    rows = []
    for k in keys:
        s = d[k].dropna()
        if len(s) < 3:
            continue
        q = s.quantile([0.05, 0.25, 0.5, 0.75, 0.95])
        row = OrderedDict([("Element", var_label(k)), ("Days", len(s)), ("Mean", s.mean()), ("Std dev", s.std()),
                           ("Min", s.min()), ("5%", q[0.05]), ("25%", q[0.25]), ("Median", q[0.5]), ("75%", q[0.75]),
                           ("95%", q[0.95]), ("Max", s.max()), ("Skew", s.skew())])
        if HAVE_SCIPY and len(s) >= 8:
            row["Normal? (Shapiro p)"] = _st.shapiro(s.values[:5000])[1]
        rows.append(row)
    return pd.DataFrame(rows)


def compare_samples(a, b):
    """Is one set of days different from another? Welch t, Mann-Whitney and Kolmogorov-Smirnov."""
    a, b = a.dropna().values, b.dropna().values
    o = OrderedDict(n1=len(a), n2=len(b))
    if len(a) < 3 or len(b) < 3 or not HAVE_SCIPY:
        return o
    o.update(mean1=a.mean(), mean2=b.mean(), diff=b.mean() - a.mean(), median1=np.median(a), median2=np.median(b))
    se = math.sqrt(a.var(ddof=1) / len(a) + b.var(ddof=1) / len(b))
    o["ci"] = (o["diff"] - 1.96 * se, o["diff"] + 1.96 * se)
    o["welch_p"] = _st.ttest_ind(a, b, equal_var=False)[1]
    o["mw_p"] = _st.mannwhitneyu(a, b, alternative="two-sided")[1]
    o["ks_p"] = _st.ks_2samp(a, b)[1]
    sd = math.sqrt((a.var(ddof=1) + b.var(ddof=1)) / 2)
    o["cohen_d"] = o["diff"] / sd if sd > 0 else np.nan
    return o


def pettitt(series):
    """Pettitt change-point test: the most likely date at which the level of a series shifted."""
    s = series.dropna()
    n = len(s)
    if n < 12:
        return None
    r = _st.rankdata(s.values) if HAVE_SCIPY else np.argsort(np.argsort(s.values)) + 1
    u = 2 * np.cumsum(r) - np.arange(1, n + 1) * (n + 1)
    k = int(np.argmax(np.abs(u[:-1])))
    K = abs(u[k])
    p = min(1.0, 2 * math.exp(-6.0 * K * K / (n ** 3 + n ** 2)))
    return OrderedDict(date=s.index[k], p=p, before=s.iloc[:k + 1].mean(), after=s.iloc[k + 1:].mean())


def periodogram(series):
    """Lomb-style spectrum of a daily series (gaps filled by the mean). Returns periods in days and power."""
    s = series.dropna()
    full = series.reindex(pd.date_range(s.index.min(), s.index.max(), freq="D"))
    y = (full - full.mean()).fillna(0).values
    y = y - np.polyval(np.polyfit(np.arange(len(y)), y, 1), np.arange(len(y)))
    f = np.fft.rfftfreq(len(y), 1.0)[1:]
    p = np.abs(np.fft.rfft(y * np.hanning(len(y))))[1:] ** 2
    return 1.0 / f, p / p.max() if p.max() > 0 else p


def return_levels(annual_max):
    """Gumbel fit to the yearly maxima (complete years only): the value expected once in T years, with a
    90 % bootstrap range. Return periods longer than twice the record are not given."""
    a = annual_max.dropna().values
    if len(a) < 8 or not HAVE_SCIPY:
        return None
    loc, sc = _st.gumbel_r.fit(a)
    T = np.array([t for t in (2, 5, 10, 20, 50, 100) if t <= 2 * len(a)])
    rng = np.random.default_rng(1)
    boot = []
    for _ in range(300):
        try:
            l2, s2 = _st.gumbel_r.fit(rng.choice(a, len(a), replace=True))
            boot.append(_st.gumbel_r.ppf(1 - 1.0 / T, l2, s2))
        except Exception:
            pass
    boot = np.array(boot) if boot else np.full((1, len(T)), np.nan)
    return pd.DataFrame({"Return period (years)": T, "Value": _st.gumbel_r.ppf(1 - 1.0 / T, loc, sc),
                         "Low (5%)": np.nanpercentile(boot, 5, axis=0), "High (95%)": np.nanpercentile(boot, 95, axis=0)})


# ----------------------------------------------------------------------
#  Forecasting tools (local, from the station's own readings)
# ----------------------------------------------------------------------
ZAMBRETTI = {1: "Settled fine", 2: "Fine weather", 3: "Fine, becoming less settled", 4: "Fairly fine, showery later",
             5: "Showery, becoming more unsettled", 6: "Unsettled, rain later", 7: "Rain at times, worse later",
             8: "Rain at times, becoming very unsettled", 9: "Very unsettled, rain",
             10: "Settled fine", 11: "Fine weather", 12: "Fine, possibly showers", 13: "Fairly fine, showers likely",
             14: "Showery, bright intervals", 15: "Changeable, some rain", 16: "Unsettled, rain at times",
             17: "Rain at frequent intervals", 18: "Very unsettled, rain", 19: "Stormy, much rain",
             20: "Settled fine", 21: "Fine weather", 22: "Becoming fine", 23: "Fairly fine, improving",
             24: "Fairly fine, possibly showers early", 25: "Showery early, improving", 26: "Changeable, mending",
             27: "Rather unsettled, clearing later", 28: "Unsettled, probably improving",
             29: "Unsettled, short fine intervals", 30: "Very unsettled, finer at times",
             31: "Stormy, possibly improving", 32: "Stormy, much rain"}
ZAMBRETTI_WET = {4, 5, 6, 7, 8, 9, 13, 14, 15, 16, 17, 18, 19, 25, 26, 27, 28, 29, 30, 31, 32}


def zambretti(p_msl, change, threshold=2.0):
    """Simplified Zambretti forecaster (after Negretti & Zambra's 1915 disc): sea-level pressure and
    whether it is falling, steady or rising. The change used here is since the previous day's reading
    (the instrument assumed about 3 hours), so 'falling' and 'rising' need a change of 2 hPa or more."""
    if not np.isfinite(p_msl):
        return None, "", ""
    if np.isfinite(change) and change <= -threshold:
        z, lo, hi, tr = 127 - 0.12 * p_msl, 1, 9, "falling"
    elif np.isfinite(change) and change >= threshold:
        z, lo, hi, tr = 185 - 0.16 * p_msl, 20, 32, "rising"
    else:
        z, lo, hi, tr = 144 - 0.13 * p_msl, 10, 19, "steady"
    z = int(min(hi, max(lo, math.floor(z))))
    return z, ZAMBRETTI[z], tr


def zambretti_verify(d, s=None):
    """How often the Zambretti wording (dry or wet) matched the next day's rain gauge, against two
    simple yardsticks: 'tomorrow same as today' and 'always the commoner outcome'."""
    rd = float((s or DEFAULT_SETTINGS).get("rain_day_mm", 0.2))
    z = [zambretti(p, c)[0] for p, c in zip(d["pres"].values, d["pres_change"].values)]
    f = pd.Series([np.nan if v is None else float(v in ZAMBRETTI_WET) for v in z], index=d.index)
    today = (d["rain"] >= rd).astype(float).where(d["rain"].notna())
    nxt = today.shift(-1)
    ok = f.notna() & nxt.notna() & today.notna() & d["pres_change"].notna()     # only days whose pressure change is known
    if ok.sum() < 30:
        return None
    f, nxt, today = f[ok], nxt[ok], today[ok]
    hit = lambda a: 100.0 * float((a == nxt).mean())
    hss_den = lambda: None
    a = float(((f == 1) & (nxt == 1)).sum())
    b = float(((f == 1) & (nxt == 0)).sum())
    c = float(((f == 0) & (nxt == 1)).sum())
    dd = float(((f == 0) & (nxt == 0)).sum())
    n = a + b + c + dd
    exp = ((a + b) * (a + c) + (c + dd) * (b + dd)) / n
    return OrderedDict(days=int(n), zambretti=hit(f), persistence=hit(today),
                       climatology=100.0 * max(nxt.mean(), 1 - nxt.mean()), wet_share=100.0 * nxt.mean(),
                       hits=a, false_alarms=b, misses=c, correct_dry=dd,
                       heidke=(a + dd - exp) / (n - exp) if n != exp else np.nan)


def markov_rain(d, s=None):
    """Chance of rain tomorrow given rain or no rain today, for each season (first-order Markov chain)."""
    rd = float((s or DEFAULT_SETTINGS).get("rain_day_mm", 0.2))
    wet = (d["rain"] >= rd).astype(float).where(d["rain"].notna())
    nxt = wet.shift(-1)
    rows = []
    for name in ("Winter", "Spring", "Summer", "Autumn", "All year"):
        m = pd.Series(True, index=d.index) if name == "All year" else pd.Series([SEASONS[x] == name for x in d.index.month], index=d.index)
        ok = m & wet.notna() & nxt.notna()
        w, dr = ok & (wet == 1), ok & (wet == 0)
        pw = nxt[w].mean() if w.sum() else np.nan
        pdry = nxt[dr].mean() if dr.sum() else np.nan
        rows.append(OrderedDict([("Season", name), ("Days", int(ok.sum())), ("Rain days %", 100 * wet[ok].mean() if ok.sum() else np.nan),
                                 ("Rain tomorrow after a rain day %", 100 * pw), ("Rain tomorrow after a dry day %", 100 * pdry),
                                 ("Mean wet spell days", 1 / (1 - pw) if pw == pw and pw < 1 else np.nan),
                                 ("Mean dry spell days", 1 / pdry if pdry == pdry and pdry > 0 else np.nan)]))
    return pd.DataFrame(rows)


ANALOGUE_KEYS = ("pres", "pres_change", "tdry", "hum", "cloud", "wsin", "wcos", "wet")


def _analogue_matrix(d, s=None):
    rd = float((s or DEFAULT_SETTINGS).get("rain_day_mm", 0.2))
    f = pd.DataFrame(index=d.index)
    doy = d.index.dayofyear.values
    season = d["tdry"].groupby(d.index.dayofyear).transform("mean").rolling(31, center=True, min_periods=5).mean()
    f["pres"], f["pres_change"] = d["pres"], d["pres_change"]
    f["tdry"] = d["tdry"] - season
    f["hum"], f["cloud"] = d["hum"], d["cloud"]
    rad = np.deg2rad(d["wdir_deg"])
    f["wsin"], f["wcos"] = np.sin(rad).fillna(0), np.cos(rad).fillna(0)
    f["wet"] = (d["rain"] >= rd).astype(float)
    z = (f - f.mean()) / f.std(ddof=0).replace(0, 1)
    return z, doy


def analogue(d, date, k=15, window=45, s=None, _pre=None, past_only=False):
    """Analogue forecast: the k past days most like 'date' (same time of year, similar pressure,
    pressure change, temperature for the season, humidity, cloud, wind direction and rain) and
    what the station recorded on the day after each of them."""
    rd = float((s or DEFAULT_SETTINGS).get("rain_day_mm", 0.2))
    z, doy = _pre or _analogue_matrix(d, s)
    date = pd.Timestamp(date)
    if date not in z.index:
        return None
    x = z.loc[date]
    if x.isna().sum() > 2:
        return None
    dd = np.abs(doy - date.dayofyear)
    dd = np.minimum(dd, 366 - dd)
    cand = (dd <= window) & (np.abs((z.index - date).days) > 3)
    if past_only:                       # a fair test: only days whose next day was already known before 'date'
        cand &= np.asarray((z.index - date).days) <= -2
    nxt_ok = d["tmax"].shift(-1).notna().values & d["rain"].shift(-1).notna().values & d["tmin"].shift(-1).notna().values
    cand &= nxt_ok
    zc = z[cand]
    if len(zc) < max(5, k // 2):
        return None
    dist = np.sqrt(((zc - x) ** 2).mean(axis=1, skipna=True))
    best = dist.nsmallest(k)
    nxt = [t + pd.Timedelta(days=1) for t in best.index]
    r, tx, tn = d["rain"].reindex(nxt).values, d["tmax"].reindex(nxt).values, d["tmin"].reindex(nxt).values
    rain_yes = np.where(np.isfinite(r), r >= rd, np.nan)            # a missing reading is not counted as 'no rain'
    frost_yes = np.where(np.isfinite(tn), tn < 0, np.nan)          # ... or as 'no frost'
    return OrderedDict(date=date, k=len(best), p_rain=float(np.nanmean(rain_yes)), rain_median=float(np.nanmedian(r)),
                       rain_p90=float(np.nanpercentile(r, 90)), tmax=np.nanpercentile(tx, [10, 50, 90]),
                       tmin=np.nanpercentile(tn, [10, 50, 90]), p_frost=float(np.nanmean(frost_yes)),
                       analogues=pd.DataFrame({"Similar day": [t.strftime("%d %b %Y") for t in best.index],
                                               "Likeness (0 = same)": best.values, "Rain next day mm": r,
                                               "Max next day °C": tx, "Min next day °C": tn}))


def analogue_skill(d, s=None, k=15):
    """Every day forecast in turn as it could have been at the time (hindcast): only EARLIER days are used
    as analogues, and the climatology yardstick is also built only from earlier days. Is the analogue
    method better than climatology (the seasonal average) and persistence (tomorrow = today)?"""
    rd = float((s or DEFAULT_SETTINGS).get("rain_day_mm", 0.2))
    pre = _analogue_matrix(d, s)
    wet = (d["rain"] >= rd).astype(float).where(d["rain"].notna())
    past = lambda v: v.groupby(d.index.month).transform(lambda x: x.expanding().mean().shift(1))
    clim_p, clim_tx, clim_tn = past(wet), past(d["tmax"]), past(d["tmin"])
    rows = []
    for t in d.index[:-1]:
        a = analogue(d, t, k=k, s=s, _pre=pre, past_only=True)
        nx = t + pd.Timedelta(days=1)
        if a is None or nx not in d.index or not np.isfinite(wet.get(nx, np.nan)) or not np.isfinite(d["tmax"].get(nx, np.nan)):
            continue
        rows.append((wet[nx], a["p_rain"], clim_p[nx], wet.get(t, np.nan), d["tmax"][nx], a["tmax"][1], clim_tx[nx],
                     d["tmax"][t], d["tmin"][nx], a["tmin"][1], clim_tn[nx], d["tmin"][t]))
    if len(rows) < 40:
        return None
    r = np.array(rows, float)
    bs = lambda p: float(np.nanmean((p - r[:, 0]) ** 2))
    mae = lambda a, b: float(np.nanmean(np.abs(a - b)))
    o = OrderedDict(days=len(r), brier_analogue=bs(r[:, 1]), brier_climatology=bs(r[:, 2]), brier_persistence=bs(r[:, 3]))
    o["brier_skill"] = 1 - o["brier_analogue"] / o["brier_climatology"] if o["brier_climatology"] > 0 else np.nan
    o.update(tmax_mae_analogue=mae(r[:, 5], r[:, 4]), tmax_mae_climatology=mae(r[:, 6], r[:, 4]), tmax_mae_persistence=mae(r[:, 7], r[:, 4]),
             tmin_mae_analogue=mae(r[:, 9], r[:, 8]), tmin_mae_climatology=mae(r[:, 10], r[:, 8]), tmin_mae_persistence=mae(r[:, 11], r[:, 8]))
    return o


def regression_forecast(d, target="tmin", folds=5):
    """Next day's minimum (or maximum) from today's readings by least squares, tested the way it would
    have been used: the equation is fitted on earlier days only and tested on the later days that follow
    (rolling origin, 'folds' test blocks), against persistence."""
    doy = 2 * np.pi * d.index.dayofyear.values / 365.25
    X = pd.DataFrame({"tmax": d["tmax"], "tmin": d["tmin"], "tdry": d["tdry"], "dew": d["dew"], "cloud": d["cloud"],
                      "pres": d["pres"] - 1013, "pres_change": d["pres_change"], "sin": np.sin(doy), "cos": np.cos(doy)},
                     index=d.index)
    y = d[target].shift(-1)
    ok = X.notna().all(axis=1) & y.notna()
    Xo, yo = X[ok], y[ok]
    if len(yo) < 60:
        return None
    A = np.column_stack([np.ones(len(Xo)), Xo.values])
    idx = np.arange(len(yo))
    err, perr = [], []
    edges = np.linspace(0, len(yo), folds + 2).astype(int)
    for f in range(1, folds + 1):
        tr = idx < edges[f] - 1                         # one day's gap: the last training label is not a test day
        te = (idx >= edges[f]) & (idx < edges[f + 1])
        if tr.sum() < 30 or not te.any():
            continue
        coef = np.linalg.lstsq(A[tr], yo.values[tr], rcond=None)[0]
        err.extend(np.abs(A[te] @ coef - yo.values[te]))
        perr.extend(np.abs(Xo[target].values[te] - yo.values[te]))
    if not err:
        return None
    coef = np.linalg.lstsq(A, yo.values, rcond=None)[0]
    last = X.dropna().iloc[-1]
    pred = float(coef[0] + (last.values * coef[1:]).sum())
    return OrderedDict(n=len(yo), mae=float(np.mean(err)), mae_persistence=float(np.mean(perr)), last_date=last.name,
                       prediction=pred, coef=pd.DataFrame({"Term": ["constant"] + list(X.columns), "Coefficient": coef}),
                       fitted=pd.Series(A @ coef, index=yo.index), actual=yo)


# ----------------------------------------------------------------------
#  Internet downloads (each is cached; nothing is ever sent except the place and dates)
# ----------------------------------------------------------------------
def http_get(url, timeout=90):
    req = urllib.request.Request(url, headers={"User-Agent": HTTP_AGENT})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def _cache_file(name):
    return os.path.join(app_dir(), "cache", name)


def _place_tag(s):
    """Part of a saved-download file name that ties it to the station's position."""
    return ("%.3f_%.3f" % (float(s.get("lat", 0)), float(s.get("lon", 0)))).replace("-", "m").replace(".", "p")


def _save_csv(df, path, **kw):
    """Write a CSV completely before it replaces the old one, so a failed write never leaves half a file."""
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = path + ".part"
    df.to_csv(tmp, **kw)
    os.replace(tmp, path)


OPENMETEO_DAILY = "temperature_2m_max,temperature_2m_min,temperature_2m_mean,precipitation_sum,wind_speed_10m_max,shortwave_radiation_sum"


def parse_openmeteo_daily(js):
    dd = js.get("daily") or {}
    t = pd.to_datetime(dd.get("time") or [])
    names = {"temperature_2m_max": "ref_tmax", "temperature_2m_min": "ref_tmin", "temperature_2m_mean": "ref_tmean",
             "precipitation_sum": "ref_rain", "wind_speed_10m_max": "ref_wind", "shortwave_radiation_sum": "ref_solar"}
    out = pd.DataFrame(index=t)
    for k, n in names.items():
        if k in dd:
            out[n] = pd.to_numeric(pd.Series(dd[k], index=t), errors="coerce")
    return out


def parse_openmeteo_hourly(js, hour):
    hh = js.get("hourly") or {}
    t = pd.to_datetime(hh.get("time") or [])
    out = pd.DataFrame(index=t)
    for k, n in (("pressure_msl", "ref_pres"), ("relative_humidity_2m", "ref_hum"), ("cloud_cover", "ref_cloud")):
        if k in hh:
            out[n] = pd.to_numeric(pd.Series(hh[k], index=t), errors="coerce")
    out = out[out.index.hour == int(hour)]
    out.index = out.index.normalize()
    if "ref_cloud" in out:
        out["ref_cloud"] = out["ref_cloud"] / 12.5
    return out


def fetch_reference(ds, long_normals=True, progress=None):
    """Reference weather for the station's place from Open-Meteo's ERA5 reanalysis archive: daily max, min,
    mean, rain, wind and sun for the station's dates, the 09:00 (observation hour) pressure, humidity and
    cloud, and (optionally) daily values for 1991-2020 to give long-term normals."""
    s = ds.settings
    a, b = ds.span()
    b = min(b, pd.Timestamp(_dt.date.today() - _dt.timedelta(days=6)))
    base = "https://archive-api.open-meteo.com/v1/archive?latitude=%.4f&longitude=%.4f" % (float(s["lat"]), float(s["lon"]))
    say = progress or (lambda *x: None)
    say("Reference weather: daily values for the station's dates")
    js = json.loads(http_get("%s&start_date=%s&end_date=%s&daily=%s&timezone=GMT" % (base, a.date(), b.date(), OPENMETEO_DAILY)).decode("utf-8"))
    ref = parse_openmeteo_daily(js)
    say("Reference weather: %02d:00 pressure, humidity and cloud" % int(s.get("obs_hour", 9)))
    try:
        js = json.loads(http_get("%s&start_date=%s&end_date=%s&hourly=pressure_msl,relative_humidity_2m,cloud_cover&timezone=GMT"
                                 % (base, a.date(), b.date())).decode("utf-8"))
        ref = ref.join(parse_openmeteo_hourly(js, s.get("obs_hour", 9)), how="left")
    except Exception as e:
        say("(hourly values not available: %s)" % e)
    ds.ref = ref
    _save_csv(ref, _cache_file("reference_daily_%s.csv" % _place_tag(s)))
    if long_normals:
        say("Reference weather: 1991-2020 for long-term normals")
        js = json.loads(http_get("%s&start_date=1991-01-01&end_date=2020-12-31&daily=temperature_2m_max,temperature_2m_min,"
                                 "temperature_2m_mean,precipitation_sum&timezone=GMT" % base, timeout=180).decode("utf-8"))
        ds.ref_long = parse_openmeteo_daily(js)
        _save_csv(ds.ref_long, _cache_file("reference_1991_2020_%s.csv" % _place_tag(s)))
    ds._attach_extras()
    return ref


def fetch_forecast(ds):
    """Seven-day forecast for the station's place from Open-Meteo (a blend of national weather models)."""
    s = ds.settings
    url = ("https://api.open-meteo.com/v1/forecast?latitude=%.4f&longitude=%.4f&daily=temperature_2m_max,"
           "temperature_2m_min,precipitation_sum,precipitation_probability_max,wind_speed_10m_max,"
           "wind_direction_10m_dominant,pressure_msl_mean,weather_code&forecast_days=7&timezone=Europe%%2FLondon"
           % (float(s["lat"]), float(s["lon"])))
    try:
        js = json.loads(http_get(url).decode("utf-8"))
    except Exception:
        js = json.loads(http_get(url.replace("pressure_msl_mean,", "")).decode("utf-8"))
    dd = js["daily"]
    t = pd.DataFrame({"Max °C": dd["temperature_2m_max"], "Min °C": dd["temperature_2m_min"],
                      "Rain mm": dd["precipitation_sum"], "Chance of rain %": dd.get("precipitation_probability_max"),
                      "Max wind km/h": dd["wind_speed_10m_max"],
                      "Wind from": [COMPASS[int(((x % 360) + 11.25) // 22.5) % 16] if x is not None else "" for x in dd["wind_direction_10m_dominant"]],
                      "Weather": [WMO_CODES.get(c, str(c)) for c in dd["weather_code"]]}, index=pd.to_datetime(dd["time"]))
    if "pressure_msl_mean" in dd:
        t.insert(5, "Pressure hPa", dd["pressure_msl_mean"])
    ds.forecast = t
    return t


WMO_CODES = {0: "Clear sky", 1: "Mainly clear", 2: "Partly cloudy", 3: "Overcast", 45: "Fog", 48: "Rime fog",
             51: "Light drizzle", 53: "Drizzle", 55: "Dense drizzle", 56: "Freezing drizzle", 57: "Freezing drizzle",
             61: "Slight rain", 63: "Rain", 65: "Heavy rain", 66: "Freezing rain", 67: "Freezing rain",
             71: "Slight snow", 73: "Snow", 75: "Heavy snow", 77: "Snow grains", 80: "Slight showers",
             81: "Showers", 82: "Violent showers", 85: "Snow showers", 86: "Heavy snow showers",
             95: "Thunderstorm", 96: "Thunderstorm with hail", 99: "Thunderstorm with hail"}

NM_STATIONS = (("OULU", "Oulu, Finland"), ("KIEL2", "Kiel, Germany"), ("JUNG1", "Jungfraujoch, Switzerland"),
               ("DRBS", "Dourbes, Belgium"), ("LMKS", "Lomnicky Stit, Slovakia"), ("ROME", "Rome, Italy"),
               ("APTY", "Apatity, Russia"), ("NEWK", "Newark, USA"), ("THUL", "Thule, Greenland"),
               ("KERG", "Kerguelen"), ("MXCO", "Mexico City"))


def parse_neutron_text(txt, positive_only=True):
    """Date-time and count rate from NMDB 'NEST' ASCII output (or any text with a date-time then a number).
    positive_only: leave out zero and negative values (right for count rates, not for other series)."""
    t, r = [], []
    for m in re.finditer(r"(?m)^\s*(\d{4}-\d{2}-\d{2})[ T](\d{2}:\d{2})(?::\d{2})?\s*[;,\t ]\s*([-+]?\d+(?:\.\d+)?)", txt):
        v = float(m.group(3))
        if v > 0 or not positive_only:
            t.append(m.group(1) + " " + m.group(2))
            r.append(v)
    if len(t) < 3:
        return None
    s = pd.Series(r, index=pd.to_datetime(t)).sort_index()
    return s.groupby(s.index.normalize()).mean()


def fetch_neutron(ds, station=None, progress=None):
    """Pressure-corrected count rate of a neutron monitor (default Oulu, Finland) from the Neutron
    Monitor Database (NMDB, nmdb.eu), averaged to days, for the station's dates."""
    station = (station or ds.settings.get("nm_station") or "OULU").upper()
    a, b = ds.span()
    b = min(b, pd.Timestamp(_dt.date.today()))
    got = None
    for tres in (1440, 60):
        url = ("https://www.nmdb.eu/nest/draw_graph.php?wget=1&stations[]=%s&tabchoice=revori&dtype=corr_for_pressure"
               "&tresolution=%d&force=1&yunits=0&date_choice=bydate&start_day=%d&start_month=%d&start_year=%d"
               "&start_hour=0&start_min=0&end_day=%d&end_month=%d&end_year=%d&end_hour=23&end_min=59&output=ascii"
               % (station, tres, a.day, a.month, a.year, b.day, b.month, b.year))
        if progress:
            progress("Neutron monitor %s from NMDB (%s values)" % (station, "daily" if tres == 1440 else "hourly"))
        try:
            got = parse_neutron_text(http_get(url, timeout=180).decode("latin-1", "replace"))
        except Exception:
            got = None
        if got is not None and len(got) > 5:
            break
    if got is None:
        raise RuntimeError("No neutron-monitor data could be downloaded for %s (no internet connection, NMDB busy, "
                           "or no data for these dates). A file saved from nmdb.eu can be loaded instead." % station)
    ds.neutron = got
    ds.extra_info["neutron_source"] = "NMDB (nmdb.eu), station %s, pressure-corrected, daily means" % station
    _save_csv(got, _cache_file("neutron_%s.csv" % station), header=["counts_per_s"])
    ds._attach_extras()
    return got


def load_series_file(path):
    """Any file with a date-time and a number on each line (NMDB ASCII, a PicoMuon rate table, a CSV
    with a date column and a value column) -> one value a day."""
    with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
        txt = f.read()
    s = parse_neutron_text(txt, positive_only=False)
    if s is not None:
        return s
    rows = [r for r in _sheet_rows(path) if r and any(x is not None for x in r)]
    best = None
    for start in (1, 0):
        t = pd.Series(_parse_dates([r[0] for r in rows[start:]])[0])
        for c in range(1, max(len(r) for r in rows)):
            v = pd.to_numeric(pd.Series([(r[c] if c < len(r) else None) for r in rows[start:]]), errors="coerce")
            ok = t.notna() & v.notna()
            if ok.sum() >= 3 and (best is None or ok.sum() > best[0]):
                best = (ok.sum(), pd.Series(v[ok].values, index=pd.DatetimeIndex(t[ok])))
        if best:
            break
    if not best:
        raise ValueError("No usable rows: the file needs a date (or date and time) in the first column and a number in another.")
    s = best[1].sort_index()
    return s.groupby(s.index.normalize()).mean()


METOFFICE_STATIONS = OrderedDict([("suttonbonington", "Sutton Bonington (Notts, 48 m)"), ("shawbury", "Shawbury (Shropshire, 72 m)"),
                                  ("rossonwye", "Ross-on-Wye (Herefordshire, 67 m)"), ("waddington", "Waddington (Lincs, 68 m)"),
                                  ("oxford", "Oxford (63 m)"), ("sheffield", "Sheffield (131 m)"), ("bradford", "Bradford (134 m)"),
                                  ("cambridge", "Cambridge NIAB (26 m)")])


def parse_metoffice(txt):
    """Met Office 'historic station data' text file: yyyy mm tmax tmin af rain sun (monthly)."""
    rows = []
    for line in txt.splitlines():
        p = line.replace("*", "").replace("#", "").split()
        if len(p) >= 6 and re.match(r"^(18|19|20)\d\d$", p[0]) and p[1].isdigit():
            f = lambda x: float(x) if re.match(r"^-?\d+(\.\d+)?$", x) else np.nan
            rows.append((pd.Timestamp(int(p[0]), int(p[1]), 1), f(p[2]), f(p[3]), f(p[4]), f(p[5]), f(p[6]) if len(p) > 6 else np.nan))
    if not rows:
        raise ValueError("no monthly rows found - is this a Met Office historic station data file?")
    t = pd.DataFrame(rows, columns=["date", "tmax", "tmin", "air_frost", "rain", "sun"]).set_index("date")
    return t[~t.index.duplicated()]


def fetch_metoffice(ds, station=None):
    station = station or ds.settings.get("metoffice_station", "suttonbonington")
    txt = http_get("https://www.metoffice.gov.uk/pub/data/weather/uk/climate/stationdata/%sdata.txt" % station).decode("latin-1", "replace")
    ds.metoffice = parse_metoffice(txt)
    ds.extra_info["metoffice_name"] = METOFFICE_STATIONS.get(station, station)
    with open(_cache_file("metoffice_%s.txt" % station), "w", encoding="utf-8") as f:
        f.write(txt)
    return ds.metoffice


def load_cached_downloads(ds):
    """Bring back whatever was downloaded last time, so the program also works without the internet."""
    try:
        p = _cache_file("reference_daily_%s.csv" % _place_tag(ds.settings))     # only a download made for THIS place
        if os.path.isfile(p):
            ds.ref = pd.read_csv(p, index_col=0, parse_dates=True)
        p = _cache_file("reference_1991_2020_%s.csv" % _place_tag(ds.settings))
        if os.path.isfile(p):
            ds.ref_long = pd.read_csv(p, index_col=0, parse_dates=True)
        st = (ds.settings.get("nm_station") or "OULU").upper()
        p = _cache_file("neutron_%s.csv" % st)
        if os.path.isfile(p):
            ds.neutron = pd.read_csv(p, index_col=0, parse_dates=True).iloc[:, 0]
            ds.extra_info["neutron_source"] = "NMDB (nmdb.eu), station %s, pressure-corrected, daily means (saved copy)" % st
        st = ds.settings.get("metoffice_station", "suttonbonington")
        p = _cache_file("metoffice_%s.txt" % st)
        if os.path.isfile(p):
            with open(p, "r", encoding="utf-8") as f:
                ds.metoffice = parse_metoffice(f.read())
            ds.extra_info["metoffice_name"] = METOFFICE_STATIONS.get(st, st)
    except Exception:
        pass
    ds._attach_extras()


def compare_table(ds):
    """Station against the reference, element by element: bias, scatter, correlation and drift."""
    d = ds.daily
    rows = []
    for a, b in (("tmax", "ref_tmax"), ("tmin", "ref_tmin"), ("tmean", "ref_tmean"), ("rain", "ref_rain"), ("pres", "ref_pres"),
                 ("hum", "ref_hum"), ("cloud", "ref_cloud"), ("wind_est_kmh", "ref_wind")):
        if a not in d or b not in d:
            continue
        ok = d[a].notna() & d[b].notna()
        if ok.sum() < 20:
            continue
        x, y = d.loc[ok, b], d.loc[ok, a]
        diff = y - x
        dm = diff.groupby([diff.index.year, diff.index.month]).mean()
        drift = np.polyfit(np.arange(len(dm)), dm.values, 1)[0] * 12 if len(dm) >= 6 else np.nan
        rows.append(OrderedDict([("Element", var_label(a) if a in VARS else "Wind speed (km/h; station value estimated from force)"),
                                 ("Days", int(ok.sum())), ("Station mean", y.mean()), ("Reference mean", x.mean()),
                                 ("Station minus reference", diff.mean()), ("Typical difference (MAE)", diff.abs().mean()),
                                 ("Correlation r", np.corrcoef(x, y)[0, 1]), ("Drift per year", drift)]))
    return pd.DataFrame(rows)


# ======================================================================
#  PART C - THE ANALYSES: each one draws its graph (always with a key),
#  writes a few plain sentences and, where useful, returns a table.
#  They are used by the window, by the reports and by the GRC blocks.
# ======================================================================
try:
    import matplotlib
    from matplotlib.figure import Figure
    import matplotlib.dates as mdates
    HAVE_MPL = True
except Exception:                                   # pragma: no cover
    HAVE_MPL = False

ANALYSES = OrderedDict()          # name -> dict(group, fn, uses, about)
NO_PERIOD = ("One month in detail", "On this day", "Drought index (SPI)", "On-line 7-day forecast")     # From / to have no effect on these
YEAR_COLOURS = ["#1f77b4", "#d62728", "#2ca02c", "#ff7f0e", "#9467bd", "#8c564b", "#e377c2", "#17becf",
                "#bcbd22", "#7f7f7f"]


def analysis(group, name, uses="", about=""):
    def deco(fn):
        ANALYSES[name] = dict(group=group, fn=fn, uses=uses.split(), about=about or (fn.__doc__ or "").strip())
        return fn
    return deco


class Ctx(object):
    """What an analysis is given: the data set, the days chosen, a blank figure and the options."""

    def __init__(self, ds, fig, start=None, end=None, **o):
        self.ds, self.fig, self.s = ds, fig, ds.settings
        self.d = ds.period(start, end)
        self.o = dict(var="tmax", var2="pres", year=None, month=None, day=None, n=10, date=None)
        self.o.update({k: v for k, v in o.items() if v is not None})
        self.given = {k for k, v in o.items() if v is not None}       # the options really asked for (the rest are defaults)
        for k in ("var", "var2"):
            if self.o[k] not in self.d or not self.d[self.o[k]].notna().any():
                self.o[k] = "tmax" if k == "var" else "pres"

    def axes(self, rows=1, cols=1, **kw):
        self.fig.clear()
        return self.fig.subplots(rows, cols, **kw)

    def polar(self):
        self.fig.clear()
        return self.fig.add_subplot(111, projection="polar")

    def where(self):
        a, b = self.d.index.min(), self.d.index.max()
        return "%s, %s to %s" % (self.s.get("station_name", "Station"), a.strftime("%d %b %Y"), b.strftime("%d %b %Y"))


def run_analysis(name, ds, fig=None, **o):
    """Run one analysis. Returns dict(text, table, fig, name). Errors come back as text, not as a crash."""
    fig = fig if fig is not None else Figure(figsize=(10, 6), dpi=100)
    try:
        c = Ctx(ds, fig, **o)
        if len(c.d) < 3:
            raise ValueError("there are no days in the chosen period")
        for k in ("var", "var2"):              # never draw another element in place of the one asked for
            if k in ANALYSES[name]["uses"] and o.get(k) and c.o[k] != o[k]:
                raise ValueError("there are no readings of '%s' in the chosen days - choose other dates or another element" % var_label(o[k]))
        r = ANALYSES[name]["fn"](c) or {}
        _tidy(fig)
    except Exception as e:
        fig.clear()
        fig.text(0.5, 0.5, "This analysis could not be made:\n%s" % e, ha="center", va="center", wrap=True)
        r = {"text": "This analysis could not be made: %s" % e, "error": traceback.format_exc()}
    r.setdefault("text", "")
    r.setdefault("table", None)
    r.update(fig=fig, name=name)
    return r


def _tidy(fig):
    for ax in fig.axes:
        if ax.get_legend() is None and getattr(ax, "_ws_key", True):
            h, l = ax.get_legend_handles_labels()
            if h:
                ax.legend(fontsize=8, framealpha=0.85)
        ax.grid(True, alpha=0.25)
    try:
        fig.tight_layout()
    except Exception:
        pass


def _dates(ax):
    loc = mdates.AutoDateLocator()
    ax.xaxis.set_major_locator(loc)
    ax.xaxis.set_major_formatter(mdates.ConciseDateFormatter(loc))


def _month_ticks(ax):
    ax.set_xticks(range(1, 13))
    ax.set_xticklabels(MONTHS)


def _mlabels(index):
    return [t.strftime("%b\n%Y") if t.month == 1 or i == 0 else t.strftime("%b") for i, t in enumerate(index)]


def _bar_months(ax, ms, **kw):
    x = np.arange(len(ms))
    ax.bar(x, ms.values, **kw)
    step = max(1, len(ms) // 24)
    ax.set_xticks(x[::step])
    ax.set_xticklabels(_mlabels(ms.index)[::step], fontsize=8)
    return x


def _fmt(v, nd=1, unit=""):
    return "n/a" if v is None or not np.isfinite(v) else ("%.*f%s" % (nd, v, (" " + unit) if unit else ""))


def _short_record(c):
    n = c.ds.n_years()
    return ("" if n >= 10 else " Note: the record loaded is %.1f years long, so 'normal' here means the average of "
            "these years only." % n)


# ---------------------------------------------------------------- overview
@analysis("Overview", "Station overview")
def a_overview(c):
    """The whole record at a glance: temperature, rainfall, pressure and cloud."""
    d = c.d
    ax = c.axes(4, 1, sharex=True)
    ax[0].fill_between(d.index, d["tmin"], d["tmax"], color="#ff7f0e", alpha=0.35, label="Daily range (min to max)")
    ax[0].plot(d.index, d["tmean"].rolling(30, center=True, min_periods=10).mean(), color="#d62728", label="30-day mean temperature")
    ax[0].axhline(0, color="#1f77b4", lw=0.8, ls=":", label="0 °C")
    ax[0].set_ylabel("°C")
    ax[0].set_title("%s" % c.where())
    ax[1].bar(d.index, d["rain"], width=1.0, color=var_colour("rain"), label="Daily rainfall")
    ax[1].set_ylabel("mm")
    ax1b = ax[1].twinx()
    ax1b.plot(d.index, d["rain"].fillna(0).groupby(d.index.year).cumsum(), color="#0d47a1", lw=1.2, label="Cumulative for the year (right)")
    ax1b.set_ylabel("mm in year")
    h1, l1 = ax[1].get_legend_handles_labels()
    h2, l2 = ax1b.get_legend_handles_labels()
    ax[1].legend(h1 + h2, l1 + l2, fontsize=8, loc="upper left")
    ax1b._ws_key = False
    ax[2].plot(d.index, d["pres"], color=var_colour("pres"), lw=0.8, label="Pressure at observation")
    ax[2].set_ylabel("hPa")
    ax[3].plot(d.index, d["cloud"].rolling(30, center=True, min_periods=10).mean(), color="#555555", label="30-day mean cloud (oktas)")
    ax[3].plot(d.index, d["wind_bft"].rolling(30, center=True, min_periods=10).mean(), color="#33a02c", label="30-day mean wind force")
    ax[3].set_ylabel("oktas / force")
    _dates(ax[3])
    t = annual_table(d, c.s)
    hi, hd = _dated(d["tmax"], "max")
    lo, ld = _dated(d["tmin"], "min")
    wr, wd = _dated(d["rain"], "max")
    txt = ("%d days of readings from %s to %s (%.1f years); %d days lack a maximum temperature. Mean temperature %s; highest maximum "
           "%s on %s; lowest minimum %s on %s. Total rainfall %s on %d rain days; wettest day %s on %s. Mean pressure %s. "
           "%d air frosts and %d ground frosts." %
           (d["tmax"].notna().sum(), d.index.min().strftime("%d %b %Y"), d.index.max().strftime("%d %b %Y"), len(d) / 365.25,
            int(d["tmax"].isna().sum()), _fmt(d["tmean"].mean(), 1, "°C"), _fmt(hi, 1, "°C"), hd, _fmt(lo, 1, "°C"), ld,
            _fmt(d["rain"].sum(), 1, "mm"), int((d["rain"] >= c.s.get("rain_day_mm", 0.2)).sum()), _fmt(wr, 1, "mm"), wd,
            _fmt(d["pres"].mean(), 1, "hPa"), int((d["tmin"] < 0).sum()), int((d["grass"] < 0).sum())))
    return dict(text=txt, table=t)


@analysis("Overview", "What has been recorded")
def a_coverage(c):
    """How complete each element is, month by month (percentage of days with a reading)."""
    d = c.d
    keys = [k for k in ("tmax", "tmin", "tdry", "twet", "hum", "pres", "wind_bft", "wind_kmh", "cloud", "rain", "snow",
                        "soil50", "soil100", "grass", "solar", "uv") if k in d]
    g = d[keys].notna().groupby(_ym(d)).mean() * 100
    ax = c.axes()
    im = ax.imshow(g.T.values, aspect="auto", cmap="RdYlGn", vmin=0, vmax=100, interpolation="nearest")
    ax.set_yticks(range(len(keys)))
    ax.set_yticklabels([var_label(k, False) for k in keys], fontsize=8)
    idx = pd.to_datetime(["%d-%02d-01" % i for i in g.index])
    step = max(1, len(idx) // 24)
    ax.set_xticks(range(0, len(idx), step))
    ax.set_xticklabels(_mlabels(idx)[::step], fontsize=8)
    cb = c.fig.colorbar(im, ax=ax)
    cb.set_label("Key: % of days in the month with a reading")
    ax.set_title("Completeness of the record - %s" % c.s.get("station_name", ""))
    ax.grid(False)
    ax._ws_key = False
    t = pd.DataFrame({"Element": [var_label(k) for k in keys], "Days with a reading": [int(d[k].notna().sum()) for k in keys],
                      "% complete": [100.0 * d[k].notna().mean() for k in keys]})
    return dict(text="Green months are complete; red months have few or no readings of that element. " +
                ("Wind strength was recorded as Beaufort force until %s and in km/h from then on." % c.ds.extra_info["wind_change"]
                 if c.ds.extra_info.get("wind_change") else ""), table=t)


# ---------------------------------------------------------------- summaries
@analysis("Summaries", "Monthly summary", uses="var var2")
def a_monthly(c):
    """Every month. Top graph: the Element. Lower graph: the Second element (rainfall to start with). Any temperature shows maximum and minimum together."""
    t = monthly_table(c.d, c.s)
    idx = pd.to_datetime(["%d-%02d-01" % (y, MONTHS.index(m) + 1) for y, m in zip(t["Year"], t["Month"])])
    ax = c.axes(2, 1, sharex=True)
    x = np.arange(len(t))
    # reports ask for no second element, and get rainfall
    k1, k2 = c.o.get("var") or "tmax", c.o["var2"] if "var2" in c.given else "rain"
    added = {}
    for a, k in zip(ax, (k1, k2)):
        if k in ("tmax", "tmin", "tmean"):
            a.plot(x, t["Mean max °C"], "o-", color=var_colour("tmax"), label="Mean maximum")
            a.plot(x, t["Mean min °C"], "o-", color=var_colour("tmin"), label="Mean minimum")
            a.plot(x, t["Highest max °C"], "^", color=var_colour("tmax"), alpha=0.5, label="Highest maximum")
            a.plot(x, t["Lowest min °C"], "v", color=var_colour("tmin"), alpha=0.5, label="Lowest minimum")
            a.set_ylabel("°C")
        elif k == "rain" and a is ax[1]:
            a.bar(x, t["Rain total mm"], color=var_colour("rain"), label="Rain total (mm)")
            ax2 = a.twinx()
            ax2.plot(x, t.iloc[:, [i for i, n in enumerate(t.columns) if n.startswith("Rain days")][0]], "ks-", ms=4, label="Rain days (right)")
            ax2.set_ylabel("days")
            h1, l1 = a.get_legend_handles_labels()
            h2, l2 = ax2.get_legend_handles_labels()
            a.legend(h1 + h2, l1 + l2, fontsize=8)
            ax2._ws_key = False
            a.set_ylabel("mm")
        else:
            if k not in added:                       # the same element twice adds its columns once
                t, added[k] = _element_by_period(c.d, k, t, ["Year", "Month"], lambda d: [d.index.year, [MONTHS[m - 1] for m in d.index.month]])
            _element_panel(a, x, t, k, added[k])
    ax[0].set_title("Monthly summary - %s" % c.s.get("station_name", ""))
    step = max(1, len(t) // 24)
    ax[1].set_xticks(x[::step])
    ax[1].set_xticklabels(_mlabels(idx)[::step], fontsize=8)
    return dict(text="One row for each month. Rain days have %g mm or more; wet days %g mm or more. Air frost: minimum below "
                "0 °C; ground frost: grass minimum below 0 °C. The Element (top of the page) is drawn in the top graph and "
                "the Second element in the lower one; their columns are added at the end of the table."
                % (c.s.get("rain_day_mm", 0.2), c.s.get("wet_day_mm", 1.0)), table=t)


def _element_by_period(d, k, t, keys, grouper):
    """Add the chosen element's mean or total and its highest and lowest day to a summary table, matched on 'keys'."""
    if k not in d or not d[k].notna().any():
        return t, None
    lab, unit = var_label(k, False), var_unit(k)
    g = d[k].groupby(grouper(d))
    if var_agg(k) == "sum":
        e = pd.DataFrame({"%s total %s" % (lab, unit): g.sum(min_count=1), "%s highest day %s" % (lab, unit): g.max(),
                          "%s days with data" % lab: g.count()})
    else:
        e = pd.DataFrame({"%s mean %s" % (lab, unit): g.mean(), "%s highest %s" % (lab, unit): g.max(),
                          "%s lowest %s" % (lab, unit): g.min(), "%s days with data" % lab: g.count()})
    e.index.names = keys
    e = e.reset_index()
    return t.merge(e, on=keys, how="left"), list(e.columns[len(keys):])


def _element_panel(ax, x, t, k, cols):
    col = var_colour(k)
    if not cols:
        ax.text(0.5, 0.5, "No %s readings in these dates" % var_label(k, False), transform=ax.transAxes, ha="center")
        return
    if var_agg(k) == "sum":
        ax.bar(x, t[cols[0]], color=col, alpha=0.8, label="Total")
        ax.plot(x, t[cols[1]], "^", color="k", alpha=0.6, label="Highest day")
    else:
        ax.plot(x, t[cols[0]], "o-", color=col, label="Mean")
        ax.plot(x, t[cols[1]], "^", color=col, alpha=0.5, label="Highest")
        ax.plot(x, t[cols[2]], "v", color=col, alpha=0.5, label="Lowest")
    ax.set_ylabel(var_label(k))


@analysis("Summaries", "Annual and seasonal summary", uses="var var2")
def a_annual(c):
    """Years and seasons (winter = December to February). Left graph: the Element. Right graph: the Second element (rainfall to start with). Any temperature shows the mean."""
    t, st = annual_table(c.d, c.s), season_table(c.d, c.s)
    # reports ask for no second element, and get rainfall
    k1, k2 = c.o.get("var") or "tmax", c.o["var2"] if "var2" in c.given else "rain"
    temps = ("tmax", "tmin", "tmean")

    def sk(d):
        sy = np.where(d.index.month == 12, d.index.year + 1, d.index.year)
        return ["%s %d" % (SEASONS[m], y) for m, y in zip(d.index.month, sy)]
    column = {}                                      # the season-table column drawn for each element
    for i, k in enumerate((k1, k2)):
        if k in temps:
            column[i] = "Mean temp °C"
        elif k == "rain" and i == 1:
            column[i] = "Rain total mm"
        elif i == 1 and k == k1:                     # the same element twice adds its columns once
            column[i] = column[0]
        else:
            scols = None
            if len(st):
                st, scols = _element_by_period(c.d, k, st, ["Season"], sk)
            t, _ = _element_by_period(c.d, k, t, ["Year"], lambda d: d.index.year)
            column[i] = scols[0] if scols else None
    ax = c.axes(1, 2)
    if len(st):
        col = {"Winter": "#1f77b4", "Spring": "#2ca02c", "Summer": "#d62728", "Autumn": "#ff7f0e"}
        names = [x.split()[0] for x in st["Season"]]
        x = np.arange(len(st))
        close = {}                                   # means all much alike (air pressure): bars from zero would hide the differences
        for i, k in enumerate((k1, k2)):
            v = st[column[i]].dropna() if column[i] else []
            close[i] = k not in temps and var_agg(k) != "sum" and len(v) > 0 and v.min() > 0.9 * v.max() > 0
        for n in col:
            m = [i for i, v in enumerate(names) if v == n]
            for i, a in enumerate(ax):
                if column[i] and close[i]:
                    a.plot(x[m], st[column[i]].values[m], "o", ms=10, color=col[n], label=n)
                elif column[i]:
                    a.bar(x[m], st[column[i]].values[m], color=col[n], label=n)
        for a in ax:
            a.set_xticks(x)
            a.set_xticklabels([s.replace(" ", "\n") for s in st["Season"]], fontsize=7)
    for i, (a, k) in enumerate(zip(ax, (k1, k2))):
        if k in temps:
            a.set_ylabel("Mean temperature °C")
            a.set_title("Seasons: temperature")
        elif k == "rain" and i == 1:
            a.set_ylabel("Rainfall mm")
            a.set_title("Seasons: rainfall")
        else:
            a.set_ylabel(("Total " if var_agg(k) == "sum" else "Mean ") + var_label(k))
            a.set_title("Seasons: %s" % var_label(k, False).lower())
    both = pd.concat([t.rename(columns={"Year": "Period"}).astype({"Period": str}), st.rename(columns={"Season": "Period"})], sort=False)
    return dict(text="Years first, then seasons. A year or season with many missing days is not comparable with a full one - "
                "see 'Days with data'. The Element (top of the page) is drawn on the left and the Second element "
                "on the right; their columns are added at the end of the table.", table=both)


@analysis("Summaries", "One month in detail", uses="year month")
def a_month_detail(c):
    """A single month day by day, as on the monthly sheet: max and min, rain, pressure, wind and cloud."""
    d = c.ds.daily
    y = c.o.get("year") or d.index.max().year
    m = c.o.get("month") or d.index.max().month
    g = d[(d.index.year == y) & (d.index.month == m)]
    if not len(g):
        raise ValueError("no data for %s %d" % (MONTHS[m - 1], y))
    ax = c.axes(3, 1, sharex=True)
    x = g.index.day
    ax[0].bar(x, (g["tmax"] - g["tmin"]).values, bottom=g["tmin"].values, color="#ffb74d", label="Minimum to maximum")
    ax[0].plot(x, g["tdry"], "k.-", lw=0.8, label="Dry bulb at observation")
    ax[0].plot(x, g["grass"], "g:", label="Grass minimum")
    ax[0].axhline(0, color="b", lw=0.6)
    ax[0].set_ylabel("°C")
    ax[0].set_title("%s %d - %s" % (MONTHS[m - 1], y, c.s.get("station_name", "")))
    ax[1].bar(x, g["rain"], color=var_colour("rain"), label="Rainfall (mm)")
    ax[1].set_ylabel("mm")
    for xi, w in zip(x, g["wdir"]):
        if isinstance(w, str):
            ax[1].annotate(w, (xi, 0), xytext=(0, -2), textcoords="offset points", ha="center", va="top", fontsize=6,
                           annotation_clip=False)
    ax[2].plot(x, g["pres"], "o-", color=var_colour("pres"), ms=3, label="Pressure (hPa)")
    ax[2].set_ylabel("hPa")
    a2 = ax[2].twinx()
    a2.step(x, g["cloud"], where="mid", color="#777777", lw=0.9, label="Cloud (oktas, right)")
    a2.plot(x, g["wind_bft"], "g^", ms=4, label="Wind force (right)")
    a2.set_ylim(0, 9)
    h1, l1 = ax[2].get_legend_handles_labels()
    h2, l2 = a2.get_legend_handles_labels()
    ax[2].legend(h1 + h2, l1 + l2, fontsize=8)
    a2._ws_key = False
    ax[2].set_xlabel("Day of month (letters under the rain bars: wind direction)")
    ax[2].set_xticks(list(x))
    o = summarise(g, c.s)
    t = pd.DataFrame({"Item": list(o.keys()), "Value": [("%.2f" % v if isinstance(v, float) else v) for v in o.values()]})
    an = []
    for k in ("tmean", "rain"):
        a = anomalies(c.ds, k)
        key = pd.Timestamp(y, m, 1)
        if key in a.index and np.isfinite(a.loc[key, "anomaly"]):
            an.append("%s %+.1f %s against %s" % (var_label(k, False).lower(), a.loc[key, "anomaly"], var_unit(k), a.attrs["base"]))
    return dict(text="%s %d: mean maximum %s, mean minimum %s, rain %s on %d rain days, %d air frosts. %s" %
                (MONTHS[m - 1], y, _fmt(o["Mean max °C"], 1, "°C"), _fmt(o["Mean min °C"], 1, "°C"), _fmt(o["Rain total mm"], 1, "mm"),
                 [v for k, v in o.items() if k.startswith("Rain days")][0], o["Air frosts"],
                 ("Compared with normal: " + "; ".join(an) + ".") if an else ""), table=t)


# ---------------------------------------------------------------- records
@analysis("Records", "Records")
def a_records(c):
    """Highest and lowest value of every element in the chosen period, with dates."""
    t = records(c.d)
    ax = c.axes()
    for k, lab in (("tmax", "Highest maximum of the month"), ("tmin", "Lowest minimum of the month")):
        g = c.d[k].groupby(_ym(c.d))
        v = g.max() if k == "tmax" else g.min()
        idx = pd.to_datetime(["%d-%02d-15" % i for i in v.index])
        ax.plot(idx, v.values, "o-", color=var_colour(k), label=lab)
    for k, how, mk in (("tmax", "max", "*"), ("tmin", "min", "*")):
        v, _ = _dated(c.d[k], how)
        t0 = c.d[k].idxmax() if how == "max" else c.d[k].idxmin()
        ax.plot([t0], [v], mk, ms=16, color="gold", mec="k", label="Record %s: %.1f °C on %s" % ("high" if how == "max" else "low", v, t0.strftime("%d %b %Y")))
    ax.set_ylabel("°C")
    ax.set_title("Monthly extremes of temperature and the records - %s" % c.s.get("station_name", ""))
    _dates(ax)
    return dict(text="Records for %s. A record is only as long as the data loaded: add earlier years to the folder and the "
                "records update themselves." % c.where(), table=t)


@analysis("Records", "Records for each month", uses="var")
def a_records_month(c):
    """Highest and lowest value of the chosen element for each calendar month."""
    k = c.o["var"]
    t = records_by_month(c.d, k)
    ax = c.axes()
    ax.bar(np.arange(12) - 0.2, t["Highest"], 0.4, color="#d62728", label="Highest")
    ax.bar(np.arange(12) + 0.2, t["Lowest"], 0.4, color="#1f77b4", label="Lowest")
    cm = climatology(c.d, k)["normal"]
    if var_agg(k) != "sum":
        ax.plot(range(12), cm.values, "k_-", ms=12, label="Average of the monthly means")
    ax.set_xticks(range(12))
    ax.set_xticklabels(MONTHS)
    ax.set_ylabel(var_label(k))
    ax.set_title("Extremes by month: %s" % var_label(k, False))
    return dict(text="Daily extremes of %s in each calendar month, %s." % (var_label(k, False).lower(), c.where()), table=t)


@analysis("Records", "Top ten", uses="var n")
def a_top(c):
    """The highest and lowest days of the chosen element."""
    k, n = c.o["var"], int(c.o.get("n") or 10)
    hi, lo = top_n(c.d, k, n, True), top_n(c.d, k, n, False)
    ax = c.axes(1, 2)
    for a, t, col, ttl in ((ax[0], hi, "#d62728", "Highest"), (ax[1], lo, "#1f77b4", "Lowest")):
        a.barh(range(len(t)), t.iloc[:, 2], color=col, label="%s %d days" % (ttl, len(t)))
        a.set_yticks(range(len(t)))
        a.set_yticklabels(t["Date"], fontsize=8)
        a.invert_yaxis()
        a.set_xlabel(var_label(k))
        a.set_title("%s %s" % (ttl, var_label(k, False).lower()))
    t = pd.concat([hi.assign(List="Highest"), lo.assign(List="Lowest")])
    return dict(text="Top %d highest and lowest days for %s, %s." % (n, var_label(k, False).lower(), c.where()), table=t)


@analysis("Records", "On this day", uses="month day")
def a_this_day(c):
    """What was recorded on the same calendar day in every year loaded."""
    today = _dt.date.today()
    m, dd = c.o.get("month") or today.month, c.o.get("day") or today.day
    t = on_this_day(c.ds.daily, m, dd)
    d = c.ds.daily
    doy = pd.Timestamp(2024, m, min(dd, 29 if m == 2 else 31)).dayofyear
    w = d[np.abs(d.index.dayofyear - doy) <= 7]
    ax = c.axes(1, 2)
    ax[0].hist([w["tmax"].dropna(), w["tmin"].dropna()], bins=15, color=[var_colour("tmax"), var_colour("tmin")],
               label=["Maximum, within a week of this date", "Minimum, within a week of this date"])
    for _, r in t.iterrows():
        ax[0].axvline(r.iloc[1], color=var_colour("tmax"), ls="--", lw=0.8)
        ax[0].axvline(r.iloc[2], color=var_colour("tmin"), ls="--", lw=0.8)
    ax[0].plot([], [], "k--", lw=0.8, label="Values on the day itself")
    ax[0].set_xlabel("°C")
    ax[0].set_title("%d %s: temperature" % (dd, MONTHS[m - 1]))
    ax[1].bar([str(y) for y in t["Year"]], t.iloc[:, 3] if len(t) else [], color=var_colour("rain"), label="Rain on %d %s" % (dd, MONTHS[m - 1]))
    ax[1].set_ylabel("mm")
    ax[1].set_title("Rainfall on this date")
    rd = c.s.get("rain_day_mm", 0.2)
    return dict(text="%d %s in each year. Within a week either side of this date the station has had a mean maximum of %s, a mean "
                "minimum of %s and rain on %s of days." % (dd, MONTHS[m - 1], _fmt(w["tmax"].mean(), 1, "°C"), _fmt(w["tmin"].mean(), 1, "°C"),
                                                           _fmt(100 * (w["rain"] >= rd).mean(), 0, "%")), table=t)


# ---------------------------------------------------------------- temperature & seasons
@analysis("Temperature and seasons", "Year on year", uses="var")
def a_year_on_year(c):
    """Each year drawn over the same January-to-December axis so years can be compared directly."""
    k = c.o["var"]
    ax = c.axes()
    cum = var_agg(k) == "sum"
    for i, (y, g) in enumerate(c.d.groupby(c.d.index.year)):
        v = g[k].fillna(0).cumsum() if cum else g[k].rolling(15, center=True, min_periods=5).mean()
        ax.plot(g.index.dayofyear, v, color=YEAR_COLOURS[i % 10], lw=1.6, label="%d%s" % (y, "" if cum else " (15-day mean)"))
    if not cum:
        g = c.ds.daily[k].groupby(c.ds.daily.index.dayofyear)
        lo, hi = g.min().rolling(15, center=True, min_periods=1).mean(), g.max().rolling(15, center=True, min_periods=1).mean()
        ax.fill_between(lo.index, lo, hi, color="#cccccc", alpha=0.5, label="Range of all years (smoothed)")
    ax.set_xticks([1, 32, 61, 92, 122, 153, 183, 214, 245, 275, 306, 336])
    ax.set_xticklabels(MONTHS)
    ax.set_ylabel(var_label(k) + (" - running total" if cum else ""))
    ax.set_title("Year on year: %s" % var_label(k, False))
    t = c.d[k].groupby(c.d.index.year).agg(["count", "mean", "min", "max", "sum"]).reset_index().rename(columns={"index": "Year"})
    t.columns = ["Year", "Days", "Mean", "Lowest", "Highest", "Total"]
    return dict(text="Each line is one year. %s" % ("Totals build up through the year." if cum else "Daily values are smoothed over 15 days so the years can be told apart."), table=t)


@analysis("Temperature and seasons", "Calendar heat map", uses="var")
def a_calendar(c):
    """Every day as a coloured square: months across, days down."""
    k = c.o["var"]
    d = c.d
    ms = sorted(set(zip(d.index.year, d.index.month)))
    grid = np.full((31, len(ms)), np.nan)
    for j, (y, m) in enumerate(ms):
        g = d[k][(d.index.year == y) & (d.index.month == m)]
        grid[g.index.day - 1, j] = g.values
    ax = c.axes()
    cmap = "Blues" if k in ("rain", "snow", "hum") else "RdYlBu_r" if var_unit(k) == "°C" else "viridis"
    im = ax.imshow(grid, aspect="auto", cmap=cmap, interpolation="nearest")
    idx = [pd.Timestamp(y, m, 1) for y, m in ms]
    step = max(1, len(ms) // 24)
    ax.set_xticks(range(0, len(ms), step))
    ax.set_xticklabels(_mlabels(idx)[::step], fontsize=8)
    ax.set_yticks(range(0, 31, 2))
    ax.set_yticklabels(range(1, 32, 2))
    ax.set_ylabel("Day of month")
    c.fig.colorbar(im, ax=ax).set_label("Key: " + var_label(k))
    ax.set_title("Calendar heat map: %s (white = no reading)" % var_label(k, False))
    ax.grid(False)
    ax._ws_key = False
    return dict(text="Each square is one day of %s; the colour key is on the right. White squares have no reading." % var_label(k, False).lower())


@analysis("Temperature and seasons", "Averages and anomalies", uses="var")
def a_anomaly(c):
    """Each month against normal: warmer or cooler, wetter or drier."""
    k = c.o["var"]
    a = anomalies(c.ds, k, c.d).dropna(subset=["value"])
    ax = c.axes(2, 1, sharex=True)
    x = _bar_months(ax[0], a["value"], color=var_colour(k), label="This month")
    ax[0].plot(x, a["normal"], "k_", ms=14, mew=2, label="Normal for the month")
    ax[0].set_ylabel(var_label(k))
    ax[0].set_title("%s against normal" % var_label(k, False))
    warm = var_unit(k) == "°C"
    up, dn = ("#d62728", "#1f77b4") if warm else ("#1565c0", "#b5651d") if k == "rain" else ("#2ca02c", "#9467bd")
    ax[1].bar(x[a["anomaly"] >= 0], a["anomaly"][a["anomaly"] >= 0], color=up, label="Above normal")
    ax[1].bar(x[a["anomaly"] < 0], a["anomaly"][a["anomaly"] < 0], color=dn, label="Below normal")
    ax[1].axhline(0, color="k", lw=0.8)
    ax[1].set_ylabel("Difference (%s)" % var_unit(k))
    t = a.copy()
    t.insert(0, "Month", [i.strftime("%b %Y") for i in a.index])
    t.columns = ["Month", "Value", "Normal", "Difference", "% of normal"]
    cl = climatology(c.ds.daily, k).reset_index()
    return dict(text="Normal here is %s.%s Largest positive difference: %s (%+.1f); largest negative: %s (%+.1f)." %
                (a.attrs["base"], _short_record(c) if "station" in a.attrs["base"] else "",
                 a["anomaly"].idxmax().strftime("%b %Y"), a["anomaly"].max(), a["anomaly"].idxmin().strftime("%b %Y"), a["anomaly"].min())
                if a["anomaly"].notna().any() else "No normal available.", table=t.reset_index(drop=True))


@analysis("Temperature and seasons", "Frost, warm days and degree days")
def a_frost(c):
    """Counts of frosts and warm days each month, degree days and the growing season."""
    d = c.d
    g = d.groupby(_ym(d))
    idx = pd.to_datetime(["%d-%02d-01" % i for i in g.size().index])
    ax = c.axes(2, 1, sharex=True)
    x = np.arange(len(idx))
    ax[0].bar(x - 0.3, g["tmin"].apply(lambda v: (v < 0).sum()).values, 0.2, color="#1f77b4", label="Air frosts (min < 0 °C)")
    ax[0].bar(x - 0.1, g["grass"].apply(lambda v: (v < 0).sum()).values, 0.2, color="#90caf9", label="Ground frosts (grass min < 0 °C)")
    ax[0].bar(x + 0.1, g["tmax"].apply(lambda v: (v >= 20).sum()).values, 0.2, color="#ffb74d", label="Warm days (max >= 20 °C)")
    ax[0].bar(x + 0.3, g["tmax"].apply(lambda v: (v >= 25).sum()).values, 0.2, color="#d62728", label="Summer days (max >= 25 °C)")
    ax[0].set_ylabel("Days in month")
    ax[0].set_title("Frosts, warm days and degree days")
    ax[1].bar(x - 0.2, g["hdd"].sum().values, 0.4, color=var_colour("hdd"), label="Heating degree days (base 15.5 °C)")
    ax[1].bar(x + 0.2, g["gdd"].sum().values, 0.4, color=var_colour("gdd"), label="Growing degree days (base 5.5 °C)")
    ax[1].set_ylabel("°C·day")
    step = max(1, len(idx) // 24)
    ax[1].set_xticks(x[::step])
    ax[1].set_xticklabels(_mlabels(idx)[::step], fontsize=8)
    t = growing_season(d)
    return dict(text="Degree days add up how far each day's mean temperature was below 15.5 °C (heating need) or above 5.5 °C "
                "(plant growth). The growing season runs from the first five days in a row with a mean above 5 °C to the first five "
                "in a row below 5 °C after 1 July (Met Office definition, simplified). Tropical days (max >= 30 °C): %d." %
                int((d["tmax"] >= 30).sum()), table=t)


@analysis("Temperature and seasons", "Soil and grass temperatures")
def a_ground(c):
    """Soil temperature at 50 cm and 100 cm against the air, and the grass minimum against the air minimum."""
    d = c.d
    ax = c.axes(2, 1)
    ax[0].plot(d.index, d["tmean"].rolling(7, center=True, min_periods=3).mean(), color=var_colour("tmean"), lw=1, label="Air mean (7-day)")
    ax[0].plot(d.index, d["soil50"], color=var_colour("soil50"), label="Soil 50 cm")
    ax[0].plot(d.index, d["soil100"], color=var_colour("soil100"), label="Soil 100 cm")
    ax[0].set_ylabel("°C")
    ax[0].set_title("Soil temperatures follow the air, later and smoother")
    _dates(ax[0])
    ax[1].scatter(d["tmin"], d["grass"], s=8, color="#2e7d32", alpha=0.6, label="One day")
    lim = [np.nanmin(d["grass"]) - 1, np.nanmax(d["tmin"]) + 1]
    ax[1].plot(lim, lim, "k--", lw=0.8, label="Grass minimum = air minimum")
    ax[1].set_xlabel("Air minimum °C")
    ax[1].set_ylabel("Grass minimum °C")
    rows = []
    for k in ("soil50", "soil100"):
        best = (None, -2)
        for lag in range(0, 61):
            r = d[k].corr(d["tmean"].shift(lag))
            if np.isfinite(r) and r > best[1]:
                best = (lag, r)
        rows.append(OrderedDict([("Depth", var_label(k, False)), ("Lags the air by (days)", best[0]), ("Correlation at that lag", best[1]),
                                 ("Yearly range °C", d[k].max() - d[k].min()), ("Mean °C", d[k].mean())]))
    gd = d["grass_diff"]
    return dict(text="The grass minimum averaged %s below the air minimum (largest difference %s). Ground frost occurred on %d nights "
                "and air frost on %d. The table shows how many days each soil depth lags behind the air temperature." %
                (_fmt(gd.mean(), 2, "°C"), _fmt(gd.max(), 1, "°C"), int((d["grass"] < 0).sum()), int((d["tmin"] < 0).sum())),
                table=pd.DataFrame(rows))


# ---------------------------------------------------------------- rainfall
@analysis("Rainfall", "Monthly rainfall and rain days")
def a_rain_month(c):
    """Rain total, rain days and the wettest day for every month, against normal."""
    a = anomalies(c.ds, "rain", c.d).dropna(subset=["value"])
    d = c.d
    ax = c.axes()
    x = _bar_months(ax, a["value"], color=var_colour("rain"), label="Monthly rainfall")
    ax.plot(x, a["normal"], "k_", ms=14, mew=2, label="Normal (%s)" % ("station average" if "station" in a.attrs["base"] else "1991-2020 reference"))
    wm = d["rain"].groupby(_ym(d)).max()
    ax.plot(x, wm.reindex([(t.year, t.month) for t in a.index]).values, "rv", ms=5, label="Wettest day in the month")
    ax.set_ylabel("mm")
    ax.set_title("Monthly rainfall - %s" % c.s.get("station_name", ""))
    rd, wd = c.s.get("rain_day_mm", 0.2), c.s.get("wet_day_mm", 1.0)
    g = d.groupby(_ym(d))["rain"]
    t = pd.DataFrame({"Month": [i.strftime("%b %Y") for i in a.index], "Rain mm": a["value"].values, "Normal mm": a["normal"].values,
                      "% of normal": a["percent"].values})
    key = [(i.year, i.month) for i in a.index]
    t["Rain days"] = g.apply(lambda v: (v >= rd).sum()).reindex(key).values
    t["Wet days"] = g.apply(lambda v: (v >= wd).sum()).reindex(key).values
    t["Days >=10 mm"] = g.apply(lambda v: (v >= 10).sum()).reindex(key).values
    t["Wettest day mm"] = g.max().reindex(key).values
    t["Mean per rain day mm"] = (a["value"].values / t["Rain days"].replace(0, np.nan)).values
    return dict(text="Wettest month %s (%s); driest %s (%s). Days with 10 mm or more: %d; with 25 mm or more: %d.%s" %
                (a["value"].idxmax().strftime("%b %Y"), _fmt(a["value"].max(), 1, "mm"), a["value"].idxmin().strftime("%b %Y"),
                 _fmt(a["value"].min(), 1, "mm"), int((d["rain"] >= 10).sum()), int((d["rain"] >= 25).sum()), _short_record(c)), table=t)


@analysis("Rainfall", "Cumulative rainfall")
def a_rain_cum(c):
    """Running total through each year - shows at a glance when a year ran wet or dry."""
    ax = c.axes()
    for i, (y, g) in enumerate(c.d.groupby(c.d.index.year)):
        ax.plot(g.index.dayofyear, g["rain"].fillna(0).cumsum(), color=YEAR_COLOURS[i % 10], lw=1.8, label="%d: %.0f mm" % (y, g["rain"].sum()))
    rn = reference_normals(c.ds, "rain")
    if rn is not None:
        ax.plot([15 + 30.4 * i for i in range(12)], rn.cumsum().values - rn.values / 2, "k--", label="1991-2020 reference normal")
    ax.set_xticks([1, 32, 61, 92, 122, 153, 183, 214, 245, 275, 306, 336])
    ax.set_xticklabels(MONTHS)
    ax.set_ylabel("Rainfall so far in the year (mm)")
    ax.set_title("Cumulative rainfall")
    t = c.d["rain"].groupby(c.d.index.year).agg(["sum", "max", "count"]).reset_index()
    t.columns = ["Year", "Total mm", "Wettest day mm", "Days with a reading"]
    return dict(text="A steep part of a line is a wet spell; a flat part is a dry spell.", table=t)


@analysis("Rainfall", "Wet and dry spells")
def a_spells(c):
    """Runs of rain days and of dry days: the longest, and how common each length is."""
    d, rd = c.d, c.s.get("rain_day_mm", 0.2)
    wet = spells((d["rain"] >= rd).where(d["rain"].notna()), d["rain"].fillna(0), 1)
    dry = spells((d["rain"] < rd).where(d["rain"].notna()), None, 1)
    ax = c.axes(1, 2)
    b = np.arange(1, max(wet["Days"].max() if len(wet) else 2, dry["Days"].max() if len(dry) else 2) + 2) - 0.5
    ax[0].hist([wet["Days"], dry["Days"]], bins=b, color=["#1565c0", "#b5651d"], label=["Wet spells", "Dry spells"])
    ax[0].set_xlabel("Length of spell (days)")
    ax[0].set_ylabel("Number of spells")
    ax[0].set_title("How long spells last")
    state = (d["rain"] >= rd).astype(float).where(d["rain"].notna())
    run = state.groupby((state != state.shift()).cumsum()).cumcount() + 1
    ax[1].fill_between(d.index, 0, run.where(state == 0), step="mid", color="#b5651d", label="Day number of a dry spell")
    ax[1].fill_between(d.index, 0, -run.where(state == 1), step="mid", color="#1565c0", label="Day number of a wet spell (drawn downwards)")
    ax[1].set_ylabel("Days into the spell (dry above, wet below)")
    from matplotlib.ticker import FuncFormatter
    ax[1].yaxis.set_major_formatter(FuncFormatter(lambda v, _p: "%g" % abs(v)))     # wet spells are drawn downwards but are still positive day counts
    ax[1].axhline(0, color="k", lw=0.6)
    ax[1].set_title("Spells through the record")
    _dates(ax[1])
    t = pd.concat([wet.head(10).assign(Kind="Wet spell"), dry.head(10).assign(Kind="Dry spell")], sort=False)
    t = t[["Kind", "Start", "End", "Days"] + (["Total"] if "Total" in t else [])].rename(columns={"Total": "Rain in spell mm"})
    d15 = dry[dry["Days"] >= 15]
    return dict(text="Longest dry spell: %s. Longest wet spell: %s. There were %d dry spells of 15 days or more (an 'absolute drought' "
                "in the traditional British definition)." %
                ("%d days from %s" % (dry["Days"].iloc[0], dry["Start"].iloc[0]) if len(dry) else "n/a",
                 "%d days from %s (%.1f mm)" % (wet["Days"].iloc[0], wet["Start"].iloc[0], wet["Total"].iloc[0]) if len(wet) else "n/a", len(d15)), table=t)


@analysis("Rainfall", "Daily rainfall and heavy falls")
def a_rain_dist(c):
    """How daily rainfall is distributed, heavy-fall days and (with 8+ years) return periods."""
    d, rd = c.d, c.s.get("rain_day_mm", 0.2)
    r = d["rain"].dropna()
    w = r[r >= rd]
    ax = c.axes(1, 2)
    bins = [rd, 1, 2, 5, 10, 15, 20, 25, 50, max(100, r.max() + 1)]
    cnt = np.histogram(w, bins)[0]
    ax[0].bar(range(len(cnt)), cnt, color=var_colour("rain"), label="Number of days")
    ax[0].set_xticks(range(len(cnt)))
    ax[0].set_xticklabels(["%g-%g" % (bins[i], bins[i + 1]) for i in range(len(cnt))], rotation=45, fontsize=8)
    ax[0].set_xlabel("Daily rainfall (mm)")
    ax[0].set_title("Rain days by amount")
    srt = np.sort(w.values)[::-1]
    ax[1].plot(100.0 * np.arange(1, len(srt) + 1) / len(srt), 100.0 * np.cumsum(srt) / srt.sum(), color="#0d47a1", label="Share of all rain")
    ax[1].plot([0, 100], [0, 100], "k:", label="If every rain day were equal")
    ax[1].set_xlabel("Wettest x % of rain days")
    ax[1].set_ylabel("% of total rainfall")
    ax[1].set_title("How much of the rain falls on the wettest days")
    k10 = int(np.ceil(len(srt) * 0.1))
    rows = [OrderedDict([("Threshold", ">= %g mm" % th), ("Days", int((r >= th).sum())), ("Days per year", (r >= th).sum() / max(0.1, len(r) / 365.25))])
            for th in (rd, 1, 5, 10, 15, 20, 25, 50)]
    t = pd.DataFrame(rows)
    yr = c.ds.daily["rain"].groupby(c.ds.daily.index.year)
    full_years = yr.count()[yr.count() >= 350].index           # only complete years give a fair yearly maximum
    am = yr.max()[full_years]
    rl = return_levels(am) if len(am) >= 8 else None
    extra = ("" if rl is None else " Return levels (Gumbel fit to the maxima of %d complete years; 90%% range in brackets): " % len(am) +
             ", ".join("%d-year %.0f mm (%.0f-%.0f)" % (a, b, lo, hi) for a, b, lo, hi in rl.values))
    return dict(text="Rain fell on %d of %d days (%.0f%%). Mean fall on a rain day %.1f mm; median %.1f mm. The wettest tenth of rain "
                "days gave %.0f%% of all the rain.%s%s" % (len(w), len(r), 100.0 * len(w) / len(r), w.mean(), w.median(),
                                                           100 * srt[:k10].sum() / srt.sum(), extra,
                                                           "" if rl is not None else " (Return periods need at least 8 complete years of data.)"), table=t)


@analysis("Rainfall", "Drought index (SPI)", uses="n")
def a_spi(c):
    """Standardised Precipitation Index over 1, 3, 6 or 12 months (set by Number; any other number gives 3), whole record: below -1 is dry, above +1 is wet."""
    n = int(c.o.get("n") or 3)
    n = n if n in (1, 3, 6, 12) else 3
    v, note = spi(c.ds, n)
    v = v.dropna()
    if not len(v):
        raise ValueError("not enough months for a %d-month index (%s)" % (n, note))
    ax = c.axes()
    x = np.arange(len(v))
    ax.bar(x[v >= 0], v[v >= 0], color="#1565c0", label="Wetter than usual")
    ax.bar(x[v < 0], v[v < 0], color="#b5651d", label="Drier than usual")
    for lim, lab in ((-1, "moderately dry / wet (±1)"), (-1.5, "severely dry / very wet (±1.5)"), (-2, "extreme (±2)")):
        ax.axhline(lim, color="k", lw=0.6, ls=":")
        ax.axhline(-lim, color="k", lw=0.6, ls=":")
    ax.plot([], [], "k:", label="Class limits at ±1, ±1.5, ±2")
    step = max(1, len(v) // 24)
    ax.set_xticks(x[::step])
    ax.set_xticklabels(_mlabels(v.index)[::step], fontsize=8)
    ax.set_ylabel("SPI-%d" % n)
    ax.set_title("Standardised Precipitation Index, %d-month" % n)
    t = pd.DataFrame({"Period ending": [i.strftime("%b %Y") for i in v.index], "SPI-%d" % n: v.values, "Class": [spi_class(x) for x in v.values]})
    return dict(text="SPI-%d turns each %d-month rainfall total into a score: 0 is normal, -1 or below is dry, +1 or above is wet "
                "(McKee et al., 1993). %s. Driest: %s (%.2f); wettest: %s (%.2f). Put 1, 3, 6 or 12 in the 'Number' box to change the scale." %
                (n, n, note, v.idxmin().strftime("%b %Y"), v.min(), v.idxmax().strftime("%b %Y"), v.max()), table=t)


@analysis("Rainfall", "Rain and wind direction")
def a_rain_wind(c):
    """Which wind directions bring the rain (the 'Relationship between Wind Direction & Rainfall' table on the sheets)."""
    t = rain_by_wind(c.d, c.s)
    ax = c.polar()
    th = np.deg2rad(np.arange(16) * 22.5)
    ax.set_theta_zero_location("N")
    ax.set_theta_direction(-1)
    ax.bar(th, t["Share of rain %"][:16], width=np.deg2rad(20), color=var_colour("rain"), alpha=0.8, label="Share of all rain (%)")
    ax.plot(np.append(th, th[0]), np.append(100.0 * t["Days"][:16] / max(1, t["Days"].sum()), 100.0 * t["Days"][0] / max(1, t["Days"].sum())),
            "o-", color="#33a02c", label="Share of all days (%)")
    ax.set_xticks(th)
    ax.set_xticklabels(COMPASS, fontsize=8)
    ax.set_title("Rainfall by wind direction - %s" % c.s.get("station_name", ""))
    ax.legend(loc="lower left", bbox_to_anchor=(-0.25, -0.1), fontsize=8)
    b = t.iloc[:16]
    top = b.sort_values("Rain total mm", ascending=False).iloc[0]
    wet = b[b["Days"] >= 10].sort_values("Mean per day mm", ascending=False)
    return dict(text="Where the blue bar reaches beyond the green line, that direction brings more than its share of rain. Most rain "
                "came with %s winds (%.0f%% of the total). Wettest direction per day (10 or more days): %s (%.1f mm a day); driest: %s "
                "(%.1f mm a day). The wind direction is the one written down at the observation, so it may not be the direction when the rain fell." %
                (top["Direction"], top["Share of rain %"], wet.iloc[0]["Direction"], wet.iloc[0]["Mean per day mm"],
                 wet.iloc[-1]["Direction"], wet.iloc[-1]["Mean per day mm"]) if len(wet) else "", table=t)


# ---------------------------------------------------------------- pressure and wind
@analysis("Pressure and wind", "Pressure record and events")
def a_pressure(c):
    """The barometer through the record with deep lows, very high pressure and rapid changes marked."""
    d = c.d
    ev = pressure_events(d)
    ax = c.axes(2, 1, sharex=True)
    ax[0].plot(d.index, d["pres"], color=var_colour("pres"), lw=0.9, label="Pressure at observation")
    ax[0].plot(d.index, d["pres"].rolling(30, center=True, min_periods=10).mean(), "k", lw=1.2, label="30-day mean")
    for kind, mk, col in (("Deep low", "v", "#d62728"), ("Very high", "^", "#2ca02c")):
        e = ev[ev["Event"].str.startswith(kind)]
        if len(e):
            ax[0].plot(pd.to_datetime(e["Date"], format="%d %b %Y"), e["Pressure hPa"], mk, color=col, label=kind + " pressure")
    ax[0].set_ylabel("hPa")
    ax[0].set_title("Pressure - %s" % c.s.get("station_name", ""))
    ch = d["pres_change"]
    ax[1].bar(d.index[ch < 0], ch[ch < 0], width=1, color="#d62728", label="Fall since the day before")
    ax[1].bar(d.index[ch >= 0], ch[ch >= 0], width=1, color="#1f77b4", label="Rise since the day before")
    ax[1].set_ylabel("hPa in a day")
    _dates(ax[1])
    lo, ld = _dated(d["pres"], "min")
    hi, hd = _dated(d["pres"], "max")
    return dict(text="Range %s (%s) to %s (%s); mean %s. %d days below 985 hPa and %d above 1040 hPa. %d falls and %d rises of 15 hPa "
                "or more between one day's reading and the next. Readings are one a day, so faster changes within a day are not seen." %
                (_fmt(lo, 1, "hPa"), ld, _fmt(hi, 1, "hPa"), hd, _fmt(d["pres"].mean(), 1, "hPa"), int((d["pres"] < 985).sum()),
                 int((d["pres"] > 1040).sum()), int((ch <= -15).sum()), int((ch >= 15).sum())), table=ev)


@analysis("Pressure and wind", "Pressure against rain, wind and cloud")
def a_pres_rel(c):
    """Does the weather follow the barometer? Rain, wind and cloud for each band of pressure and for falling and rising glass."""
    d = c.d
    t = pressure_bands(d, c.s)
    ax = c.axes(1, 2)
    b = t.iloc[:5]
    x = np.arange(5)
    ax[0].bar(x - 0.2, b["Rain days %"], 0.4, color=var_colour("rain"), label="Rain the same day (% of days)")
    ax[0].bar(x + 0.2, b["Rain next day %"], 0.4, color="#90caf9", label="Rain the next day (% of days)")
    ax[0].set_xticks(x)
    ax[0].set_xticklabels([s.replace(" hPa", "").replace(" and above", "+").replace("below ", "<") for s in b["Pressure"]], fontsize=8)
    ax[0].set_xlabel("Pressure (hPa)")
    ax[0].set_ylabel("% of days")
    ax[0].set_title("Chance of rain by pressure")
    ok = d["pres_change"].notna() & d["rain"].notna()
    ax[1].scatter(d["pres_change"][ok], d["pres"][ok], c=np.where(d["rain"][ok] >= c.s.get("rain_day_mm", 0.2), "#1565c0", "#ffb300"), s=10)
    ax[1].scatter([], [], c="#1565c0", s=10, label="Rain day")
    ax[1].scatter([], [], c="#ffb300", s=10, label="Dry day")
    ax[1].set_xlabel("Change since the day before (hPa)")
    ax[1].set_ylabel("Pressure (hPa)")
    ax[1].set_title("Rain days and dry days")
    r1 = d["pres"].corr(d["rain"], method="spearman")
    r2 = d["pres"].corr(d["cloud"], method="spearman")
    r3 = d["pres"].corr(d["wind_bft"], method="spearman")
    return dict(text="Rank correlation of pressure with rainfall %.2f, with cloud %.2f and with wind force %.2f (negative: the lower the "
                "glass, the more of it). Rain fell on %.0f%% of days below 1000 hPa and on %.0f%% of days at 1030 hPa or above." %
                (r1, r2, r3, t["Rain days %"][0], t["Rain days %"][4]), table=t)


@analysis("Pressure and wind", "Wind rose")
def a_rose(c):
    """How often the wind came from each direction, split by Beaufort force."""
    t = wind_rose_table(c.d)
    ax = c.polar()
    ax.set_theta_zero_location("N")
    ax.set_theta_direction(-1)
    th = np.deg2rad(np.arange(16) * 22.5)
    tot = max(1, t.values.sum())
    bottom = np.zeros(16)
    cols = ["#c6dbef", "#6baed6", "#2171b5", "#fd8d3c", "#d62728"]
    for i, name in enumerate(t.columns):
        v = 100.0 * t[name].values / tot
        ax.bar(th, v, width=np.deg2rad(20), bottom=bottom, color=cols[i], edgecolor="w", lw=0.3, label="Force %s" % name)
        bottom += v
    ax.set_xticks(th)
    ax.set_xticklabels(COMPASS, fontsize=8)
    ax.set_title("Wind rose (%% of days) - %s" % c.where())
    ax.legend(title="Key", loc="lower left", bbox_to_anchor=(-0.28, -0.1), fontsize=8)
    days = t.sum(axis=1)
    calm = int((c.d["wdir"] == "C").sum())
    out = t.copy()
    out.insert(0, "Direction", out.index)
    out["All forces"] = days.values
    out["% of days"] = 100.0 * days.values / tot
    return dict(text="Commonest direction: %s (%.0f%% of days); least common: %s. Calm was recorded on %d days. Mean wind force %.1f. "
                "Wind is the single reading at the observation hour, not a daily mean.%s" %
                (days.idxmax(), 100.0 * days.max() / tot, days.idxmin(), calm, c.d["wind_bft"].mean(),
                 (" From %s wind was recorded in km/h; those readings are placed in the matching Beaufort force." % c.ds.extra_info["wind_change"])
                 if c.ds.extra_info.get("wind_change") else ""), table=out.reset_index(drop=True))


@analysis("Pressure and wind", "Wind strength through the record")
def a_wind_time(c):
    """Monthly mean wind force, the windiest days and the change of units."""
    d = c.d
    ms = monthly_series(d, "wind_bft")
    ax = c.axes(2, 1)
    _bar_months(ax[0], ms.dropna(), color=var_colour("wind_bft"), label="Monthly mean Beaufort force")
    ax[0].set_ylabel("Force")
    ax[0].set_title("Wind strength at the observation hour")
    cnt = d["wind_bft"].round().value_counts().sort_index()
    ax[1].bar(cnt.index, cnt.values, color="#33a02c", label="Days at each force (all readings as Beaufort force)")
    if d["wind_kmh"].notna().any():
        a2 = ax[1].twiny()
        a2.hist(d["wind_kmh"].dropna(), bins=20, histtype="step", color="k", label="Days by speed in km/h (top axis)")
        a2.set_xlabel("km/h")
        h1, l1 = ax[1].get_legend_handles_labels()
        h2, l2 = a2.get_legend_handles_labels()
        ax[1].legend(h1 + h2, l1 + l2, fontsize=8)
        a2._ws_key = False
    ax[1].set_xlabel("Beaufort force")
    ax[1].set_ylabel("Days")
    t = top_n(d, "wind_bft", 10, True)
    pt = pettitt(deseasonalised(d, "wind_bft"))
    return dict(text="Mean force %.2f. %s%s" % (d["wind_bft"].mean(),
                ("The unit changes from Beaufort force to km/h in %s. Whole-number readings of 1 to 4 in the km/h months are listed on "
                 "the Data tab to check, because they could be Beaufort forces. " % c.ds.extra_info["wind_change"]) if c.ds.extra_info.get("wind_change") else "",
                ("A change-point test puts the most likely shift in level at %s (p = %.2f) - compare this with the date the unit or "
                 "instrument changed." % (pt["date"].strftime("%b %Y"), pt["p"])) if pt else ""), table=t)


# ---------------------------------------------------------------- sky
@analysis("Sky and sun", "Cloud amount and cloud types")
def a_cloud(c):
    """Cloud cover in oktas, how it varies through the year, and how often each cloud type was logged."""
    d = c.d
    ax = c.axes(1, 3)
    cnt = d["cloud"].round().value_counts().reindex(range(0, 9), fill_value=0)
    ax[0].bar(cnt.index, 100.0 * cnt.values / max(1, cnt.sum()), color="#777777", label="% of days")
    ax[0].set_xlabel("Cloud amount (oktas)")
    ax[0].set_ylabel("% of days")
    ax[0].set_title("Cloud amount")
    cm = d["cloud"].groupby(d.index.month).mean().reindex(range(1, 13))
    ax[1].bar(range(1, 13), cm.values, color="#9e9e9e", label="Mean cloud (oktas)")
    a2 = ax[1].twinx()
    cl = (d["cloud"] <= 1).groupby(d.index.month).mean().reindex(range(1, 13)) * 100
    ov = (d["cloud"] >= 8).groupby(d.index.month).mean().reindex(range(1, 13)) * 100
    a2.plot(range(1, 13), cl.values, "o-", color="#f9a825", label="Clear days, 0-1 oktas (%, right)")
    a2.plot(range(1, 13), ov.values, "s-", color="#37474f", label="Overcast days, 8 oktas (%, right)")
    h1, l1 = ax[1].get_legend_handles_labels()
    h2, l2 = a2.get_legend_handles_labels()
    ax[1].legend(h1 + h2, l1 + l2, fontsize=7)
    a2._ws_key = False
    _month_ticks(ax[1])
    ax[1].tick_params(axis="x", labelsize=7)
    ax[1].set_title("Cloud by month")
    t = cloud_type_table(d)
    ax[2].barh(t["Cloud type"][::-1], t["% of days"][::-1], color="#78909c", label="% of days logged")
    ax[2].set_title("Cloud type at observation")
    ax[2].tick_params(axis="y", labelsize=8)
    return dict(text="Mean cloud %.1f oktas; clear (0-1 oktas) on %.0f%% of days and overcast (8 oktas) on %.0f%%. Commonest type: %s." %
                (d["cloud"].mean(), 100 * (d["cloud"] <= 1).mean(), 100 * (d["cloud"] >= 8).mean(), t["Cloud type"].iloc[0] if len(t) else "n/a"), table=t)


@analysis("Sky and sun", "Solar energy and UV")
def a_solar(c):
    """The hour-by-hour solar energy and UV dose tables kept on some monthly sheets."""
    h = c.ds.hourly
    if "solar" not in h and "uv" not in h:
        raise ValueError("none of the files loaded has a filled-in 'Solar Energy' or 'UV Dose' table")
    a0, b0 = c.d.index.min(), c.d.index.max()
    h = {k: v[(v.index >= a0) & (v.index <= b0)] for k, v in h.items()}            # only the dates chosen
    h = {k: v for k, v in h.items() if len(v)}
    if not h:
        raise ValueError("no Solar Energy or UV Dose table entries between %s and %s" % (a0.strftime("%d %b %Y"), b0.strftime("%d %b %Y")))
    keys = [k for k in ("solar", "uv") if k in h and h[k].sum().sum() > 0] or list(h)
    ax = np.atleast_2d(c.axes(len(keys), 2, squeeze=False))
    rows = []
    for i, k in enumerate(keys):
        t = h[k]
        im = ax[i, 0].imshow(t.T.values, aspect="auto", origin="lower", cmap="inferno" if k == "solar" else "magma",
                             extent=[0, len(t), t.columns.min() - 0.5, t.columns.max() + 0.5], interpolation="nearest")
        ax[i, 0].set_ylabel("Hour of day")
        ax[i, 0].set_xticks(np.arange(len(t))[::max(1, len(t) // 8)] + 0.5)
        ax[i, 0].set_xticklabels([x.strftime("%d %b\n%Y") for x in t.index][::max(1, len(t) // 8)], fontsize=7)
        c.fig.colorbar(im, ax=ax[i, 0]).set_label("Key: %s per hour" % ("solar energy" if k == "solar" else "UV dose"))
        ax[i, 0].set_title("%s by hour (days with entries)" % ("Solar energy" if k == "solar" else "UV dose"))
        ax[i, 0].grid(False)
        ax[i, 0]._ws_key = False
        tot = t.sum(axis=1)
        ax[i, 1].bar(range(len(tot)), tot.values, color=var_colour(k), label="Daily total")
        ax[i, 1].set_xticks(range(len(tot))[::max(1, len(tot) // 8)])
        ax[i, 1].set_xticklabels([x.strftime("%d %b\n%Y") for x in tot.index][::max(1, len(tot) // 8)], fontsize=7)
        ax[i, 1].set_title("Daily totals")
        for dte, v in tot.items():
            rows.append(OrderedDict([("Table", "Solar energy" if k == "solar" else "UV dose"), ("Date", dte.strftime("%d %b %Y")),
                                     ("Daily total", v), ("Peak hour", int(t.loc[dte].idxmax()) if t.loc[dte].notna().any() else np.nan),
                                     ("Cloud oktas that day", c.ds.daily["cloud"].get(dte, np.nan))]))
    return dict(text="Solar and UV tables were found for %d days. Units are as written on the sheets. Only days with entries are "
                "shown - the tables are not filled in for most days." % sum(len(h[k]) for k in keys), table=pd.DataFrame(rows))


@analysis("Sky and sun", "Humidity check (wet and dry bulb)")
def a_humidity(c):
    """The humidity written down against the humidity worked out from the dry and wet bulb readings."""
    d = c.d
    ok = d["hum"].notna() & d["rh_calc"].notna()
    ax = c.axes(1, 2)
    ax[0].scatter(d["rh_calc"][ok], d["hum"][ok], s=8, color=var_colour("hum"), alpha=0.6, label="One day")
    ax[0].plot([20, 100], [20, 100], "k--", lw=0.8, label="Perfect agreement")
    ax[0].set_xlabel("Humidity from dry and wet bulb (%)")
    ax[0].set_ylabel("Humidity recorded (%)")
    ax[0].set_title("Recorded against calculated")
    diff = (d["hum"] - d["rh_calc"])[ok]
    ax[1].plot(diff.index, diff, ".", ms=3, color="#888888", label="Recorded minus calculated")
    ax[1].plot(diff.index, diff.rolling(30, center=True, min_periods=8).median(), "r", label="30-day median")
    ax[1].axhline(0, color="k", lw=0.6)
    ax[1].set_ylabel("% humidity")
    ax[1].set_title("Difference through the record")
    _dates(ax[1])
    big = diff[diff.abs() > 15]
    t = pd.DataFrame({"Date": [x.strftime("%d %b %Y") for x in big.index], "Recorded %": d["hum"][big.index].values,
                      "Calculated %": d["rh_calc"][big.index].values, "Dry bulb °C": d["tdry"][big.index].values,
                      "Wet bulb °C": d["twet"][big.index].values})
    return dict(text="On %d days both can be compared. Median difference %+.1f%%; half the days agree within %.1f%%. %d days differ by more "
                "than 15%% (listed) - usually a slip in the wet bulb, the dry bulb or the humidity. The calculation uses the standard "
                "psychrometer formula for a naturally ventilated screen. A slow drift of the red line would suggest a drying wick or an "
                "ageing humidity sensor." % (ok.sum(), diff.median(), diff.abs().median(), len(big)), table=t)


# ---------------------------------------------------------------- statistics
@analysis("Statistics", "Descriptive statistics", uses="var")
def a_describe(c):
    """Mean, spread, percentiles and shape for every element, with box plots by month for the chosen one."""
    k = c.o["var"]
    d = c.d
    keys = [x for x in c.ds.available(False) if x not in ("hdd", "cdd", "gdd")]
    t = describe(d, keys)
    ax = c.axes()
    data = [d[k][d.index.month == m].dropna().values for m in range(1, 13)]
    bp = ax.boxplot(data, positions=range(1, 13), patch_artist=True, showfliers=True, flierprops=dict(markersize=3))
    for b in bp["boxes"]:
        b.set_facecolor(var_colour(k) or "#cccccc")
        b.set_alpha(0.6)
    ax.plot([], [], "s", color=var_colour(k), alpha=0.6, label="Box: middle half of the days")
    ax.plot([], [], "-", color="orange", label="Line in box: median")
    ax.plot([], [], "k-", lw=0.8, label="Whiskers: up to 1.5 box-lengths; circles: days beyond")
    _month_ticks(ax)
    ax.set_ylabel(var_label(k))
    ax.set_title("Spread of %s in each calendar month" % var_label(k, False).lower())
    return dict(text="Shapiro p below 0.05 means the values are not normally distributed (rainfall never is), so medians and rank "
                "tests suit them better than means and t-tests.", table=t)


@analysis("Statistics", "Distribution", uses="var")
def a_dist(c):
    """Histogram with a fitted normal curve, and a normal probability plot."""
    k = c.o["var"]
    s = c.d[k].dropna()
    ax = c.axes(1, 2)
    ax[0].hist(s, bins=30, density=True, color=var_colour(k), alpha=0.7, label="Days")
    if HAVE_SCIPY and len(s) > 8:
        xx = np.linspace(s.min(), s.max(), 200)
        ax[0].plot(xx, _st.norm.pdf(xx, s.mean(), s.std()), "k--", label="Normal curve, same mean and spread")
        (osm, osr), (sl, ic, r) = _st.probplot(s.values)
        ax[1].plot(osm, osr, ".", color=var_colour(k), label="Days")
        ax[1].plot(osm, sl * osm + ic, "k--", label="Straight line = normal")
        ax[1].set_xlabel("Normal quantiles")
        ax[1].set_ylabel(var_label(k))
        ax[1].set_title("Normal probability plot")
    for q, ls in ((0.05, ":"), (0.5, "-"), (0.95, ":")):
        ax[0].axvline(s.quantile(q), color="r", ls=ls, lw=0.9)
    ax[0].plot([], [], "r-", label="Median; dotted: 5% and 95%")
    ax[0].set_xlabel(var_label(k))
    ax[0].set_title("Distribution of %s" % var_label(k, False).lower())
    return dict(text="%d days. Mean %.2f, median %.2f, standard deviation %.2f, skew %.2f. 90%% of days lie between %.1f and %.1f %s." %
                (len(s), s.mean(), s.median(), s.std(), s.skew(), s.quantile(0.05), s.quantile(0.95), var_unit(k)), table=describe(c.d, [k]))


@analysis("Statistics", "Correlation matrix")
def a_corr(c):
    """How strongly each element goes with each other one (Spearman rank correlation of daily values)."""
    keys = [k for k in ("tmax", "tmin", "tdry", "dew", "dtr", "hum", "pres", "pres_change", "rain", "wind_bft", "cloud", "soil50",
                        "soil100", "grass", "neutron", "external", "ref_tmax", "ref_rain") if k in c.d and c.d[k].notna().sum() > 30]
    m = c.d[keys].corr(method="spearman")
    ax = c.axes()
    im = ax.imshow(m.values, cmap="RdBu_r", vmin=-1, vmax=1)
    short = [var_label(k, False).replace(" temperature", "").replace("Reference ", "Ref. ")[:20] for k in keys]
    ax.set_xticks(range(len(keys)))
    ax.set_xticklabels(short, rotation=60, ha="right", fontsize=7)
    ax.set_yticks(range(len(keys)))
    ax.set_yticklabels(short, fontsize=7)
    for i in range(len(keys)):
        for j in range(len(keys)):
            ax.text(j, i, "%.2f" % m.values[i, j], ha="center", va="center", fontsize=6, color="w" if abs(m.values[i, j]) > 0.6 else "k")
    c.fig.colorbar(im, ax=ax).set_label("Key: rank correlation (+1 rise together, -1 opposite, 0 unrelated)")
    ax.set_title("Correlation between elements")
    ax.grid(False)
    ax._ws_key = False
    t = m.round(3)
    t.insert(0, "Element", short)
    return dict(text="Rank (Spearman) correlation is used because it does not assume straight-line relationships or normal "
                "distributions. Much of the correlation between temperatures is simply the shared seasons.", table=t.reset_index(drop=True))


@analysis("Statistics", "Scatter and regression", uses="var var2")
def a_scatter(c):
    """One element against another, with the best straight line and its uncertainty."""
    kx, ky = c.o["var2"], c.o["var"]
    ok = c.d[kx].notna() & c.d[ky].notna()
    x, y = c.d[kx][ok], c.d[ky][ok]
    if len(x) < 10:
        raise ValueError("fewer than 10 days have both readings")
    ax = c.axes()
    sc = ax.scatter(x, y, c=x.index.month, cmap="twilight", s=12)
    cb = c.fig.colorbar(sc, ax=ax, ticks=range(1, 13))
    cb.ax.set_yticklabels(MONTHS)
    cb.set_label("Key: month of the reading")
    txt = ""
    if HAVE_SCIPY:
        lr = _st.linregress(x, y)
        xx = np.array([x.min(), x.max()])
        ax.plot(xx, lr.intercept + lr.slope * xx, "r-", label="Best line: y = %.3g + %.3g x  (r = %.2f)" % (lr.intercept, lr.slope, lr.rvalue))
        rs = _st.spearmanr(x, y)
        txt = ("Slope %.3g ± %.2g %s per %s; r = %.2f (r² = %.2f), p = %.2g; Spearman rank correlation %.2f. Days are not independent "
               "of their neighbours, so the true uncertainty is larger than the ± shown." %
               (lr.slope, 1.96 * lr.stderr, var_unit(ky), var_unit(kx) or "unit", lr.rvalue, lr.rvalue ** 2, lr.pvalue, rs[0]))
        ax.legend(fontsize=8)
    ax.set_xlabel(var_label(kx))
    ax.set_ylabel(var_label(ky))
    ax.set_title("%s against %s (%d days)" % (var_label(ky, False), var_label(kx, False).lower(), len(x)))
    return dict(text=txt)


@analysis("Statistics", "Compare years", uses="var")
def a_compare_years(c):
    """Is one year really different from the others? Tests on the daily values of the chosen element."""
    k = c.o["var"]
    d = c.d
    years = sorted(set(d.index.year))
    ax = c.axes()
    data = [d[k][d.index.year == y].dropna().values for y in years]
    parts = ax.violinplot([x if len(x) > 1 else [0, 0] for x in data], positions=range(len(years)), showmedians=True)
    for i, b in enumerate(parts["bodies"]):
        b.set_facecolor(YEAR_COLOURS[i % 10])
        b.set_alpha(0.6)
    ax.plot([], [], "s", color="#888888", label="Shape: where the days of each year lie")
    ax.plot([], [], "-", color="C0", label="Bar: median")
    ax.set_xticks(range(len(years)))
    ax.set_xticklabels(years)
    ax.set_ylabel(var_label(k))
    ax.set_title("%s: years compared" % var_label(k, False))
    rows = []
    for y in years:
        r = compare_samples(d[k][d.index.year != y], d[k][d.index.year == y])
        if "diff" in r:
            rows.append(OrderedDict([("Year", y), ("Days", r["n2"]), ("Mean", r["mean2"]), ("Mean of other years", r["mean1"]),
                                     ("Difference", r["diff"]), ("95% low", r["ci"][0]), ("95% high", r["ci"][1]), ("Welch t p", r["welch_p"]),
                                     ("Mann-Whitney p", r["mw_p"]), ("K-S p", r["ks_p"]), ("Effect size d", r["cohen_d"])]))
    return dict(text="Each year is tested against all the other years together. p below 0.05 suggests a real difference, but daily "
                "values follow one another (a warm day tends to follow a warm day), which makes these tests too eager: treat p-values "
                "between 0.01 and 0.05 as 'possibly'. Effect size d: 0.2 small, 0.5 medium, 0.8 large.", table=pd.DataFrame(rows))


@analysis("Statistics", "Trend", uses="var")
def a_trend(c):
    """Is the chosen element changing over the years? Trend of the monthly values with the seasons removed."""
    k = c.o["var"]
    s = deseasonalised(c.d, k)
    if len(s) < 8:
        raise ValueError("at least 8 complete months are needed")
    tr = trend(s)
    ax = c.axes()
    ax.bar(s.index, s.values, width=25, color=np.where(s.values >= 0, "#d62728", "#1f77b4"), label="Monthly value minus the usual for that month")
    if "slope" in tr:
        x = np.asarray((s.index - s.index[0]).days, float) / 365.25
        ax.plot(s.index, tr["intercept"] + tr["slope_raw"] * x, "k-", lw=1.5, label="Trend %+.2f %s a year" % (tr["slope"], var_unit(k)))
        mid = x.mean()
        ax.fill_between(s.index, tr["intercept"] + tr["slope_raw"] * mid + tr["lo"] * (x - mid), tr["intercept"] + tr["slope_raw"] * mid + tr["hi"] * (x - mid),
                        color="k", alpha=0.12, label="95% range of the trend")
    pt = pettitt(s)
    if pt and pt["p"] < 0.1:
        ax.axvline(pt["date"], color="g", ls="--", label="Possible step change (%s, p = %.2f)" % (pt["date"].strftime("%b %Y"), pt["p"]))
    ax.set_ylabel("Difference (%s)" % var_unit(k))
    ax.set_title("Trend in %s" % var_label(k, False).lower())
    _dates(ax)
    t = pd.DataFrame({"Item": ["Months used", "Trend per year", "95% low", "95% high", "Theil-Sen slope per year", "Mann-Kendall p",
                               "Month-to-month persistence r1", "Effective number of independent months"],
                      "Value": [tr.get(x, np.nan) for x in ("n", "slope", "lo", "hi", "sen", "mk_p", "r1", "neff")]})
    return dict(text=trend_sentence(tr, var_unit(k), c.ds.n_years()) + " The seasonal cycle is removed first, and the uncertainty allows "
                "for neighbouring months resembling each other.", table=t)


@analysis("Statistics", "Cycles and lags", uses="var var2")
def a_cycles(c):
    """Repeating cycles in the chosen element (spectrum) and which of two elements leads the other (lag correlation)."""
    k, k2 = c.o["var"], c.o["var2"]
    ax = c.axes(1, 2)
    per, pw = periodogram(c.d[k])
    ax[0].semilogx(per, pw, color=var_colour(k), label="Strength of each cycle length")
    for p_, lab in ((365.25, "1 year"), (27.3, "27 days"), (7, "7 days")):
        ax[0].axvline(p_, color="k", ls=":", lw=0.7)
        ax[0].text(p_, 1.02, lab, ha="center", fontsize=7)
    ax[0].set_xlabel("Cycle length (days)")
    ax[0].set_ylabel("Relative strength")
    ax[0].set_title("Cycles in %s" % var_label(k, False).lower())
    a = c.d[k] - c.d[k].rolling(31, center=True, min_periods=10).mean()
    b = c.d[k2] - c.d[k2].rolling(31, center=True, min_periods=10).mean()
    lags = range(-15, 16)
    cc = [a.corr(b.shift(l)) for l in lags]
    ax[1].bar(list(lags), cc, color="#6a3d9a", label="Correlation at each lag")
    n = (a.notna() & b.notna()).sum()
    ax[1].axhline(2 / math.sqrt(max(4, n)), color="r", ls="--", lw=0.8, label="Beyond the red lines: unlikely to be chance")
    ax[1].axhline(-2 / math.sqrt(max(4, n)), color="r", ls="--", lw=0.8)
    ax[1].set_xlabel("Lag in days (positive: %s comes first)" % var_label(k2, False).lower())
    ax[1].set_title("%s against %s" % (var_label(k, False), var_label(k2, False).lower()))
    best = int(np.nanargmax(np.abs(cc)))
    top = per[np.argsort(pw)[::-1][:3]]
    return dict(text="Strongest cycles: %s days. For the lag chart the slow seasonal swing is removed first (31-day running mean), so it "
                "shows day-to-day links: the strongest is %.2f at a lag of %d days." % (", ".join("%.0f" % x for x in top), cc[best], list(lags)[best]))


# ---------------------------------------------------------------- forecasting
@analysis("Forecasting tools", "Zambretti barometer forecast", uses="date")
def a_zambretti(c):
    """The classic barometer-only forecast for the chosen day, and how well it has done against this station's rain gauge."""
    d = c.ds.daily
    date = pd.Timestamp(c.o.get("date") or d["pres"].last_valid_index())
    if date not in d.index:
        date = d["pres"].last_valid_index()
    z, text, tr = zambretti(d["pres"].get(date, np.nan), d["pres_change"].get(date, np.nan))
    v = zambretti_verify(c.d, c.s)
    ax = c.axes(1, 2)
    w = d.loc[date - pd.Timedelta(days=13):date]
    ax[0].plot(w.index, w["pres"], "o-", color=var_colour("pres"), label="Pressure, last 14 days")
    ax[0].plot([date], [d["pres"].get(date, np.nan)], "r*", ms=16, label="%s: %s" % (date.strftime("%d %b %Y"), text))
    ax[0].set_ylabel("hPa")
    ax[0].set_title("Barometer %s" % tr)
    _dates(ax[0])
    rows = []
    if v:
        names = ["Zambretti", "Tomorrow same\nas today", "Always the\ncommoner outcome"]
        vals = [v["zambretti"], v["persistence"], v["climatology"]]
        ax[1].bar(names, vals, color=["#6a3d9a", "#ff7f0e", "#999999"], label="% of days the wet-or-dry call was right")
        ax[1].set_ylim(0, 100)
        ax[1].set_ylabel("% correct")
        ax[1].set_title("Checked against the next day's rain (%d days)" % v["days"])
        rows = [("Days tested", v["days"]), ("Zambretti correct %", v["zambretti"]), ("Persistence correct %", v["persistence"]),
                ("Always-commoner correct %", v["climatology"]), ("Rain forecast and rain fell", v["hits"]),
                ("Rain forecast, stayed dry", v["false_alarms"]), ("Dry forecast, rain fell", v["misses"]),
                ("Dry forecast and stayed dry", v["correct_dry"]), ("Heidke skill score (0 = no skill, 1 = perfect)", v["heidke"])]
    return dict(text="Forecast from the reading of %s (%s hPa, %s): \"%s\" (Zambretti number %s). %s This is the simplified Zambretti "
                "method: sea-level pressure and its tendency only, without the wind and season corrections of the original 1915 disc, and "
                "using the change since yesterday because there is one reading a day. It is a curiosity, not a substitute for a real forecast." %
                (date.strftime("%d %b %Y"), _fmt(d["pres"].get(date, np.nan), 1), tr, text, z,
                 ("Over the record its wet-or-dry call was right on %.0f%% of days, against %.0f%% for 'tomorrow the same as today' and %.0f%% "
                  "for always forecasting the commoner outcome." % (v["zambretti"], v["persistence"], v["climatology"])) if v else ""),
                table=pd.DataFrame(rows, columns=["Item", "Value"]) if rows else None)


@analysis("Forecasting tools", "Rain chances (wet and dry day chains)")
def a_markov(c):
    """The chance of rain tomorrow given whether it rained today, season by season."""
    t = markov_rain(c.d, c.s)
    ax = c.axes()
    x = np.arange(len(t))
    ax.bar(x - 0.25, t["Rain tomorrow after a rain day %"], 0.25, color="#1565c0", label="After a rain day")
    ax.bar(x, t["Rain days %"], 0.25, color="#9e9e9e", label="Any day (climatology)")
    ax.bar(x + 0.25, t["Rain tomorrow after a dry day %"], 0.25, color="#ffb300", label="After a dry day")
    ax.set_xticks(x)
    ax.set_xticklabels(t["Season"])
    ax.set_ylabel("Chance of rain tomorrow (%)")
    ax.set_title("Rain tomorrow? It depends on today - %s" % c.s.get("station_name", ""))
    a = t.iloc[-1]
    return dict(text="Over the whole record rain followed a rain day %.0f%% of the time, but followed a dry day only %.0f%% of the time "
                "(any day: %.0f%%). Weather comes in spells: the average wet spell lasts %.1f days and the average dry spell %.1f days." %
                (a["Rain tomorrow after a rain day %"], a["Rain tomorrow after a dry day %"], a["Rain days %"], a["Mean wet spell days"], a["Mean dry spell days"]), table=t)


@analysis("Forecasting tools", "Analogue forecast (days like this one)", uses="date n")
def a_analogue(c):
    """Finds the past days most like the chosen day and shows what happened next at this station."""
    d = c.ds.daily
    date = pd.Timestamp(c.o.get("date") or d["tmax"].last_valid_index())
    k = int(c.o.get("n") or 15)
    k = max(5, min(60, k))
    a = analogue(d, date, k=k, s=c.s)
    if a is None:
        raise ValueError("the day chosen (%s) lacks too many readings, or there are too few similar days" % date.date())
    t = a["analogues"]
    ax = c.axes(1, 2)
    ax[0].hist([t["Max next day °C"].dropna(), t["Min next day °C"].dropna()], bins=10, color=[var_colour("tmax"), var_colour("tmin")],
               label=["Maximum on the following day", "Minimum on the following day"])
    ax[0].set_xlabel("°C")
    ax[0].set_ylabel("Number of similar days")
    ax[0].set_title("After the %d days most like %s" % (a["k"], date.strftime("%d %b %Y")))
    ax[1].bar(range(len(t)), t["Rain next day mm"], color=var_colour("rain"), label="Rain on the following day")
    ax[1].set_xticks(range(len(t)))
    ax[1].set_xticklabels(t["Similar day"], rotation=70, fontsize=7)
    ax[1].set_ylabel("mm")
    ax[1].set_title("Chance of rain %.0f%%" % (100 * a["p_rain"]))
    sk = analogue_skill(c.d, c.s, k) if len(c.d) <= 1500 else None
    return dict(text="For the day after %s the %d most similar past days suggest: rain on %.0f%% of occasions (typical fall %.1f mm, one in "
                "ten above %.1f mm); maximum most likely near %.1f °C (range %.1f to %.1f); minimum near %.1f °C (range %.1f to %.1f); "
                "air frost on %.0f%%. %s Put a different number in the 'Number' box to use more or fewer similar days." %
                (date.strftime("%d %b %Y"), a["k"], 100 * a["p_rain"], a["rain_median"], a["rain_p90"], a["tmax"][1], a["tmax"][0], a["tmax"][2],
                 a["tmin"][1], a["tmin"][0], a["tmin"][2], 100 * a["p_frost"],
                 ("Tested on every day of the record in turn, the method's rain probabilities score %.0f%% better than climatology "
                  "(Brier skill %.2f); its typical error for the maximum is %.1f °C (persistence %.1f, climatology %.1f) and for the "
                  "minimum %.1f °C (persistence %.1f, climatology %.1f)." %
                  (100 * sk["brier_skill"], sk["brier_skill"], sk["tmax_mae_analogue"], sk["tmax_mae_persistence"], sk["tmax_mae_climatology"],
                   sk["tmin_mae_analogue"], sk["tmin_mae_persistence"], sk["tmin_mae_climatology"])) if sk else ""), table=t)


@analysis("Forecasting tools", "Tomorrow's minimum and maximum (regression)")
def a_regress(c):
    """An equation fitted to the station's own record that estimates the next day's minimum and maximum from today's readings."""
    ax = c.axes(1, 2)
    rows, txt = [], []
    for i, k in enumerate(("tmin", "tmax")):
        r = regression_forecast(c.d, k)
        if r is None:
            raise ValueError("too few complete days")
        ax[i].scatter(r["actual"], r["fitted"], s=6, color=var_colour(k), alpha=0.5, label="One day")
        lim = [r["actual"].min(), r["actual"].max()]
        ax[i].plot(lim, lim, "k--", lw=0.8, label="Perfect forecast")
        ax[i].set_xlabel("What happened (°C)")
        ax[i].set_ylabel("Estimated the day before (°C)")
        ax[i].set_title("Next day's %s: typical error %.1f °C" % ("minimum" if k == "tmin" else "maximum", r["mae"]))
        txt.append("%s for the day after %s: %.1f °C (typical error %.1f °C on days not used in the fit; 'same as today' gives %.1f °C)" %
                   ("Minimum" if k == "tmin" else "Maximum", r["last_date"].strftime("%d %b %Y"), r["prediction"], r["mae"], r["mae_persistence"]))
        cf = r["coef"].copy()
        cf.insert(0, "Forecast of", "next minimum" if k == "tmin" else "next maximum")
        rows.append(cf)
    return dict(text="; ".join(txt) + ". The equation uses today's maximum, minimum, dry bulb, dew point, cloud, pressure, pressure "
                "change and the time of year. Remember the minimum on the sheet for a day may belong to the night before.", table=pd.concat(rows))


@analysis("Forecasting tools", "On-line 7-day forecast")
def a_online(c):
    """A seven-day model forecast for the station's location (press 'Download 7-day forecast' on the Downloads tab first)."""
    f = c.ds.forecast
    if f is None:
        raise ValueError("no forecast downloaded yet - use the Downloads tab (needs the internet)")
    d = c.ds.daily
    ax = c.axes(2, 1, sharex=True)
    x = np.arange(len(f))
    ax[0].plot(x, f["Max °C"], "o-", color=var_colour("tmax"), label="Forecast maximum")
    ax[0].plot(x, f["Min °C"], "o-", color=var_colour("tmin"), label="Forecast minimum")
    cm = [d[(np.abs(d.index.dayofyear - t.dayofyear) <= 7)][["tmax", "tmin"]].mean() for t in f.index]
    ax[0].plot(x, [v["tmax"] for v in cm], "--", color=var_colour("tmax"), alpha=0.6, label="Station average maximum for the date")
    ax[0].plot(x, [v["tmin"] for v in cm], "--", color=var_colour("tmin"), alpha=0.6, label="Station average minimum for the date")
    ax[0].set_ylabel("°C")
    ax[0].set_title("Seven-day forecast for %s (Open-Meteo)" % c.s.get("station_name", ""))
    ax[1].bar(x, f["Rain mm"], color=var_colour("rain"), label="Forecast rain (mm)")
    if f["Chance of rain %"].notna().any():
        a2 = ax[1].twinx()
        a2.plot(x, f["Chance of rain %"], "ks-", ms=4, label="Chance of rain (%, right)")
        a2.set_ylim(0, 100)
        h1, l1 = ax[1].get_legend_handles_labels()
        h2, l2 = a2.get_legend_handles_labels()
        ax[1].legend(h1 + h2, l1 + l2, fontsize=8)
        a2._ws_key = False
    ax[1].set_xticks(x)
    ax[1].set_xticklabels([t.strftime("%a\n%d %b") for t in f.index])
    t = f.copy()
    t.insert(0, "Day", [i.strftime("%a %d %b") for i in f.index])
    return dict(text="Model forecast from Open-Meteo (a blend of national weather-centre models) for latitude %.3f, longitude %.3f, with the "
                "station's own averages for the same dates as dashed lines." % (float(c.s["lat"]), float(c.s["lon"])), table=t.reset_index(drop=True))


# ---------------------------------------------------------------- comparisons
@analysis("Comparison with official data", "Station against reference (ERA5)", uses="var")
def a_reference(c):
    """The station's readings beside the ERA5 reanalysis for the same place and days: bias, scatter and drift."""
    if c.ds.ref is None:
        raise ValueError("no reference weather downloaded yet - use the Downloads tab (needs the internet)")
    pair = {"tmax": "ref_tmax", "tmin": "ref_tmin", "tmean": "ref_tmean", "rain": "ref_rain", "pres": "ref_pres", "hum": "ref_hum",
            "cloud": "ref_cloud", "tdry": "ref_tmean"}
    k = c.o["var"]
    if k not in pair:
        raise ValueError("the reference weather has nothing to compare with '%s' - choose one of: %s" % (var_label(k), ", ".join(var_label(x) for x in pair)))
    r = pair[k]
    d = c.d
    ok = d[k].notna() & d[r].notna()
    ax = c.axes(2, 2)
    ax[0, 0].plot(d.index, d[k], color=var_colour(k), lw=0.8, label="Station")
    ax[0, 0].plot(d.index, d[r], color="k", lw=0.6, alpha=0.7, label="Reference (ERA5)")
    ax[0, 0].set_ylabel(var_label(k))
    ax[0, 0].set_title("Station and reference")
    _dates(ax[0, 0])
    ax[0, 1].scatter(d[r][ok], d[k][ok], s=6, color=var_colour(k), alpha=0.5, label="One day")
    lim = [min(d[r][ok].min(), d[k][ok].min()), max(d[r][ok].max(), d[k][ok].max())]
    ax[0, 1].plot(lim, lim, "k--", lw=0.8, label="Equal")
    ax[0, 1].set_xlabel("Reference")
    ax[0, 1].set_ylabel("Station")
    ax[0, 1].set_title("Day by day")
    diff = (d[k] - d[r])[ok]
    ax[1, 0].plot(diff.index, diff, ".", ms=2, color="#999999", label="Station minus reference")
    ax[1, 0].plot(diff.index, diff.rolling(30, center=True, min_periods=10).mean(), "r", label="30-day mean difference")
    ax[1, 0].axhline(0, color="k", lw=0.6)
    ax[1, 0].set_title("Difference through time (a slope = drift)")
    _dates(ax[1, 0])
    mm = diff.groupby(diff.index.month).mean().reindex(range(1, 13))
    ax[1, 1].bar(range(1, 13), mm.values, color="#ef6c00", label="Mean difference by calendar month")
    _month_ticks(ax[1, 1])
    ax[1, 1].tick_params(axis="x", labelsize=7)
    ax[1, 1].set_title("Difference by season")
    t = compare_table(c.ds)
    big = diff[diff.abs() > diff.abs().quantile(0.99)].sort_values()
    return dict(text="%s: the station averages %+.2f %s against the reference, with a typical day-to-day difference of %.2f and correlation "
                "%.2f. ERA5 is a computer reconstruction for a grid square about 25 km across, not an instrument: a steady offset is "
                "expected (site, height, screen), but a difference that changes through the record or by season points to the instrument or "
                "its exposure. Days with the largest differences: %s. Choose another element in the 'Element' box." %
                (var_label(k, False), diff.mean(), var_unit(k), diff.abs().mean(), np.corrcoef(d[r][ok], d[k][ok])[0, 1],
                 ", ".join("%s (%+.1f)" % (i.strftime("%d %b %Y"), v) for i, v in list(big.head(2).items()) + list(big.tail(2).items()))), table=t)


@analysis("Comparison with official data", "Station against a Met Office station")
def a_metoffice(c):
    """Monthly means and totals beside a Met Office long-running station (historic station data)."""
    mo = c.ds.metoffice
    if mo is None:
        raise ValueError("no Met Office station file loaded yet - use the Downloads tab")
    d = c.d
    name = c.ds.extra_info.get("metoffice_name", "Met Office station")
    ax = c.axes(3, 1, sharex=True)
    rows = []
    for i, (k, col, lab) in enumerate((("tmax", "tmax", "Mean maximum °C"), ("tmin", "tmin", "Mean minimum °C"), ("rain", "rain", "Rainfall mm"))):
        ms = monthly_series(d, k)
        o = mo[col].reindex(ms.index)
        x = np.arange(len(ms))
        ax[i].bar(x - 0.2, ms.values, 0.4, color=var_colour(k), label=c.s.get("station_name", "Station"))
        ax[i].bar(x + 0.2, o.values, 0.4, color="#9e9e9e", label=name)
        ax[i].set_ylabel(lab)
        diff = (ms - o).dropna()
        if len(diff):
            rows.append(OrderedDict([("Element", lab), ("Months compared", len(diff)), ("Station mean", ms[diff.index].mean()),
                                     ("Met Office mean", o[diff.index].mean()), ("Mean difference", diff.mean()),
                                     ("Correlation of months", np.corrcoef(ms[diff.index], o[diff.index])[0, 1] if len(diff) > 2 else np.nan)]))
    step = max(1, len(ms) // 24)
    ax[2].set_xticks(x[::step])
    ax[2].set_xticklabels(_mlabels(ms.index)[::step], fontsize=8)
    ax[0].set_title("%s against %s" % (c.s.get("station_name", "Station"), name))
    lta = mo[(mo.index.year >= 1991) & (mo.index.year <= 2020)].groupby(lambda t: t.month)[["tmax", "tmin", "rain"]].mean()
    return dict(text="Monthly values from the Met Office 'historic station data' file for %s. The two sites are some distance apart, so "
                "expect an offset; what matters is whether the months rise and fall together (correlation) and whether the difference "
                "stays steady. Its 1991-2020 annual averages are: max %.1f °C, min %.1f °C, rain %.0f mm." %
                (name, lta["tmax"].mean(), lta["tmin"].mean(), lta["rain"].sum()), table=pd.DataFrame(rows))


# ---------------------------------------------------------------- cosmic rays
@analysis("Cosmic rays and other series", "Neutron monitor")
def a_neutron(c):
    """Cosmic-ray neutron counts from a ground-level neutron monitor beside the station's pressure."""
    if c.ds.neutron is None:
        raise ValueError("no neutron-monitor data yet - use the Downloads tab to download it from NMDB or load a file")
    n = c.ds.neutron
    n = n[(n.index >= c.d.index.min()) & (n.index <= c.d.index.max())]
    if len(n) < 5:
        raise ValueError("the neutron-monitor data does not cover the chosen period")
    base = n.rolling(27, center=True, min_periods=9).median()          # drawn for the eye only
    before = n.shift(3).rolling(27, min_periods=9).median()             # only days BEFORE: no look-ahead
    pc = 100.0 * (n - n.mean()) / n.mean()
    drop = 100.0 * (n - before) / before
    ev = drop[drop < -3]
    ax = c.axes(2, 1, sharex=True)
    ax[0].plot(pc.index, pc, color="k", lw=0.9, label="Neutron monitor, % from its mean")
    ax[0].plot(base.index, 100.0 * (base - n.mean()) / n.mean(), color="#ff7f0e", label="27-day median (one solar rotation)")
    if len(ev):
        ax[0].plot(ev.index, pc[ev.index], "rv", label="Sudden drop of 3% or more (possible Forbush decrease)")
    ax[0].set_ylabel("%")
    ax[0].set_title(c.ds.extra_info.get("neutron_source", "Neutron monitor"))
    ax[1].plot(c.d.index, c.d["pres"], color=var_colour("pres"), lw=0.8, label="%s pressure (hPa)" % c.s.get("station_name", "Station"))
    ax[1].set_ylabel("hPa")
    _dates(ax[1])
    j = pd.DataFrame({"n": n, "p": c.d["pres"]}).dropna()
    r = j["n"].corr(j["p"]) if len(j) > 10 else np.nan
    rows = [OrderedDict([("Date", t.strftime("%d %b %Y")), ("Drop %", v), ("Count rate", n[t]), ("Station pressure hPa", c.d["pres"].get(t, np.nan))])
            for t, v in ev.items()]
    return dict(text="Neutron monitors count particles made when cosmic rays strike the atmosphere. The counts are already corrected for the "
                "pressure at the monitor, so they should show no link with pressure here (correlation %.2f). Slow changes follow the "
                "11-year solar cycle; sudden drops of a few per cent lasting days are Forbush decreases, caused by eruptions from the Sun "
                "sweeping cosmic rays aside. %d days fell 3%% or more below the median of the 27 days ending three days earlier (a possible event, to be checked against other monitors). Range over the period: %.1f%%." %
                (r, len(ev), pc.max() - pc.min()), table=pd.DataFrame(rows) if rows else None)


@analysis("Cosmic rays and other series", "Other series against pressure (e.g. muon detector)")
def a_external(c):
    """Any daily series you load (such as a PicoMuon count rate) against the station's pressure, with the barometric correction."""
    if c.ds.external is None:
        raise ValueError("no other series loaded yet - use 'Load another series' on the Downloads tab")
    j = pd.DataFrame({"y": c.ds.external, "p": c.d["pres"], "n": c.d["neutron"] if "neutron" in c.d else np.nan}).dropna(subset=["y", "p"])
    if len(j) < 10 or not HAVE_SCIPY:
        raise ValueError("fewer than 10 days overlap with the station's pressure record")
    ly = np.log(j["y"].clip(lower=1e-9))
    lr = _st.linregress(j["p"] - j["p"].mean(), ly)
    corr = j["y"] * np.exp(-lr.slope * (j["p"] - j["p"].mean()))
    ax = c.axes(2, 1)
    ax[0].scatter(j["p"], j["y"], s=10, color="#e7298a", label="One day")
    xx = np.linspace(j["p"].min(), j["p"].max(), 50)
    ax[0].plot(xx, np.exp(lr.intercept + lr.slope * (xx - j["p"].mean())), "k-", label="Fit: %.3f %% per hPa" % (100 * lr.slope))
    ax[0].set_xlabel("Station pressure (hPa)")
    ax[0].set_ylabel("Loaded series")
    ax[0].set_title("Barometric effect")
    ax[1].plot(j.index, j["y"], color="#bbbbbb", label="As loaded")
    ax[1].plot(j.index, corr, color="#e7298a", label="Corrected to mean pressure")
    if j["n"].notna().sum() > 5:
        a2 = ax[1].twinx()
        a2.plot(j.index, j["n"], "k", lw=0.7, label="Neutron monitor (right)")
        h1, l1 = ax[1].get_legend_handles_labels()
        h2, l2 = a2.get_legend_handles_labels()
        ax[1].legend(h1 + h2, l1 + l2, fontsize=8)
        a2._ws_key = False
    _dates(ax[1])
    t = pd.DataFrame({"Date": [i.strftime("%d %b %Y") for i in j.index], "As loaded": j["y"].values, "Pressure hPa": j["p"].values,
                      "Corrected": corr.values})
    return dict(text="Barometric coefficient %.3f ± %.3f %% per hPa (r = %.2f, %d days). For a muon detector at ground level about -0.1 to "
                "-0.2 %% per hPa is usual: more air above means fewer muons reach the ground. The corrected series removes that effect "
                "using this station's pressure." % (100 * lr.slope, 196 * lr.stderr, lr.rvalue, len(j)), table=t)


# ---------------------------------------------------------------- free chart builder (overlays)
def overlay_chart(ds, fig, keys, start=None, end=None, step="Daily", kind="Line", smooth=0, mode="As measured",
                  years_overlaid=False, hold=False):
    """Any elements on one chart. Elements with different units get their own scale (left, right, far right).
    mode: 'As measured', 'Difference from average' or 'Standard score' (so unlike things can share one scale)."""
    d = ds.period(start, end)
    if not hold:
        fig.clear()
        fig._ws_axes = {}
        fig._ws_n = 0
    axes = getattr(fig, "_ws_axes", {})
    base = fig.axes[0] if fig.axes else fig.add_subplot(111)
    styles = ["-", "--", "-.", ":"]
    for k in keys:
        if k not in d or not d[k].notna().any():
            continue
        s = d[k]
        how = var_agg(k)
        if step != "Daily":
            key = {"Weekly": [s.index.isocalendar().year.values, s.index.isocalendar().week.values], "Monthly": [s.index.year, s.index.month],
                   "Yearly": [s.index.year]}[step]
            g = s.groupby(key)
            first = pd.Series(s.index, index=s.index).groupby(key).min()
            s = pd.Series((g.sum(min_count=1) if how == "sum" else g.mean()).values, index=pd.DatetimeIndex(first.values))
        if smooth and smooth > 1:
            s = s.rolling(int(smooth), center=True, min_periods=max(1, int(smooth) // 3)).mean()
        unit = var_unit(k)
        if mode == "Difference from average":
            s, unit = s - s.mean(), unit + " from average"
        elif mode == "Standard score":
            s, unit = (s - s.mean()) / (s.std() or 1), "standard score"
        if unit not in axes:
            if not axes:
                ax = base
            else:
                ax = base.twinx()
                ax._ws_key = False
                if len(axes) >= 2:
                    ax.spines["right"].set_position(("axes", 1.0 + 0.12 * (len(axes) - 1)))
            ax.set_ylabel(unit)
            axes[unit] = ax
        ax = axes[unit]
        n = fig._ws_n = getattr(fig, "_ws_n", 0) + 1
        col = var_colour(k) if not hold else None
        lab = var_label(k, False) + ("" if step == "Daily" else " (%s)" % step.lower()) + (" %d-pt mean" % smooth if smooth and smooth > 1 else "")
        if years_overlaid:
            for i, (y, g) in enumerate(s.groupby(s.index.year)):
                ax.plot(g.index.dayofyear, g.values, styles[(n - 1) % 4], color=YEAR_COLOURS[i % 10], label="%s %d" % (lab, y))
        elif kind == "Bars":
            w = {"Daily": 1, "Weekly": 6, "Monthly": 25, "Yearly": 300}[step]
            ax.bar(s.index, s.values, width=w, color=col, alpha=0.7, label=lab)
        elif kind == "Points":
            ax.plot(s.index, s.values, ".", color=col, label=lab)
        elif kind == "Steps":
            ax.step(s.index, s.values, where="mid", color=col, label=lab)
        else:
            ax.plot(s.index, s.values, "-", color=col, lw=1.1, label=lab)
    fig._ws_axes = axes
    if not axes:
        fig.text(0.5, 0.5, "Tick one or more elements on the left, then press Draw.", ha="center")
        return
    h, l = [], []
    for a in axes.values():
        hh, ll = a.get_legend_handles_labels()
        h += hh
        l += ll
    if base.get_legend():
        base.get_legend().remove()
    base.legend(h, l, fontsize=8, loc="best", title="Key", framealpha=0.85)
    base.grid(True, alpha=0.25)
    if years_overlaid:
        base.set_xticks([1, 32, 61, 92, 122, 153, 183, 214, 245, 275, 306, 336])
        base.set_xticklabels(MONTHS)
    else:
        _dates(base)
    base.set_title("%s - %s" % (ds.settings.get("station_name", ""), ", ".join(var_label(k, False) for k in keys[:4]) + (" ..." if len(keys) > 4 else "")), fontsize=10)
    try:
        fig.tight_layout()
    except Exception:
        pass


# ======================================================================
#  PART D - REPORTS: draft report, draft presentation and draft paper
#  HTML always works; Word (.docx) and PowerPoint (.pptx) need the small
#  python-docx and python-pptx packages (Tools > Install missing packages).
# ======================================================================
import html as _html


def cell_text(v, col=""):
    if v is None:
        return ""
    if isinstance(v, (float, np.floating)):
        if not np.isfinite(v):
            return ""
        if float(v).is_integer() and abs(v) < 1e7 and not any(u in col for u in ("°C", "mm", "hPa", "Mean", "%")):
            return "%d" % v
        a = abs(v)
        return "%.0f" % v if a >= 1000 and "hPa" not in col else "%.1f" % v if a >= 10 else "%.2f" % v if a >= 0.01 or a == 0 else "%.3g" % v
    if isinstance(v, (int, np.integer)):
        return "%d" % v
    if hasattr(v, "strftime"):
        return v.strftime("%d %b %Y")
    return str(v)


def table_strings(df, max_rows=40, max_cols=12):
    """A DataFrame as headings + rows of text, trimmed to fit a page."""
    if df is None or not len(df):
        return [], [], ""
    note = ""
    t = df
    if t.shape[1] > max_cols:
        t = t.iloc[:, :max_cols]
        note = "First %d of %d columns shown. " % (max_cols, df.shape[1])
    if len(t) > max_rows:
        t = t.iloc[:max_rows]
        note += "First %d of %d rows shown. " % (max_rows, len(df))
    if note:
        note += "The whole table can be saved from the Analysis tab (Save table)."
    heads = [str(c) for c in t.columns]
    return heads, [[cell_text(v, h) for v, h in zip(r, heads)] for r in t.values.tolist()], note


def fig_png(fig, dpi=130):
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi, facecolor="white")
    return buf.getvalue()


REPORT_KINDS = ["Monthly report", "Annual report", "Full station report", "Draft paper", "Draft presentation"]
_FULL = ["Station overview", "What has been recorded", "Monthly summary", "Annual and seasonal summary", "Records",
         "Averages and anomalies", "Frost, warm days and degree days", "Soil and grass temperatures", "Monthly rainfall and rain days",
         "Cumulative rainfall", "Wet and dry spells", "Daily rainfall and heavy falls", "Drought index (SPI)", "Rain and wind direction",
         "Pressure record and events", "Pressure against rain, wind and cloud", "Wind rose", "Wind strength through the record",
         "Cloud amount and cloud types", "Humidity check (wet and dry bulb)", "Correlation matrix", "Trend",
         "Rain chances (wet and dry day chains)", "Zambretti barometer forecast", "Station against reference (ERA5)",
         "Station against a Met Office station", "Neutron monitor"]
_ANNUAL = ["Station overview", "Monthly summary", "Averages and anomalies", "Monthly rainfall and rain days", "Cumulative rainfall",
           "Wet and dry spells", "Frost, warm days and degree days", "Pressure record and events", "Wind rose", "Rain and wind direction",
           "Cloud amount and cloud types", "Records"]
_MONTH = ["One month in detail", "Rain and wind direction", "Wind rose", "Cloud amount and cloud types", "Records"]
_TALK = ["Station overview", "Averages and anomalies", "Monthly rainfall and rain days", "Wet and dry spells", "Rain and wind direction",
         "Pressure against rain, wind and cloud", "Wind rose", "Cloud amount and cloud types", "Soil and grass temperatures",
         "Humidity check (wet and dry bulb)", "Station against reference (ERA5)", "Rain chances (wet and dry day chains)",
         "Analogue forecast (days like this one)", "Neutron monitor"]
_PAPER = ["Station overview", "Averages and anomalies", "Monthly rainfall and rain days", "Rain and wind direction",
          "Pressure against rain, wind and cloud", "Humidity check (wet and dry bulb)", "Station against reference (ERA5)", "Trend"]
_NEEDS = {"Station against reference (ERA5)": "ref", "Station against a Met Office station": "metoffice", "Neutron monitor": "neutron"}


def build_report(ds, kind="Full station report", year=None, month=None, progress=None, chosen=None):
    """Runs the analyses that suit the kind of document and gathers their graphs, sentences and tables."""
    s = ds.settings
    a, b = ds.span()
    year = year or b.year
    month = month or b.month
    start = end = None
    if kind == "Monthly report":
        names, title = _MONTH, "Weather report for %s %d" % (MONTHS[month - 1], year)
        start = pd.Timestamp(year, month, 1)
        end = start + pd.offsets.MonthEnd(0)
    elif kind == "Annual report":
        names, title = _ANNUAL, "Weather report for %d" % year
        start, end = pd.Timestamp(year, 1, 1), pd.Timestamp(year, 12, 31)
    elif kind == "Draft paper":
        names, title = _PAPER, "Daily weather observations at %s, %s to %s" % (s.get("station_name", "the station"), a.strftime("%B %Y"), b.strftime("%B %Y"))
    elif kind == "Draft presentation":
        names, title = _TALK, "The weather at %s, %d to %d" % (s.get("station_name", "the station"), a.year, b.year)
    else:
        names, title = _FULL, "Station report: %s to %s" % (a.strftime("%d %B %Y"), b.strftime("%d %B %Y"))
    if start is not None:
        per = ds.period(start, end)
        if not len(per) or not per.drop(columns=["file"], errors="ignore").select_dtypes("number").notna().any().any():
            raise ValueError("there are no observations from %s to %s - choose another year or month" %
                             (start.strftime("%d %b %Y"), end.strftime("%d %b %Y")))
    omitted = []
    want = [n for n in (chosen or names) if n in ANALYSES]
    for n in want:
        if _NEEDS.get(n) is not None and getattr(ds, _NEEDS[n]) is None:
            omitted.append((n, "needs data from the Downloads tab, not downloaded yet"))
    names = [n for n in want if _NEEDS.get(n) is None or getattr(ds, _NEEDS[n]) is not None]
    doc = OrderedDict(kind=kind, title=title, station=s.get("station_name", ""), observers=s.get("observers", ""),
                      made=_dt.date.today().strftime("%d %B %Y"), sections=[], start=start, end=end, year=year, month=month,
                      omitted=omitted)
    for i, n in enumerate(names):
        if progress:
            progress(i, len(names), n)
        o = dict(start=start, end=end, year=year, month=month)
        if kind == "Monthly report" and n == "One month in detail":
            o.update(start=None, end=None)
        if n in ("Averages and anomalies", "Trend"):
            o["var"] = "tmean"
        r = run_analysis(n, ds, Figure(figsize=(10, 5.8), dpi=100), **o)
        if "error" in r:
            omitted.append((n, r["text"].replace("This analysis could not be made: ", "")))
            continue
        doc["sections"].append(dict(heading=n, text=r["text"], table=r["table"], png=fig_png(r["fig"]), about=ANALYSES[n]["about"]))
    doc["facts"] = key_facts(ds, start, end)
    return doc


def key_facts(ds, start=None, end=None):
    d = ds.period(start, end)
    s = ds.settings
    if not len(d) or not d.drop(columns=["file"], errors="ignore").select_dtypes("number").notna().any().any():
        return ["No observations in this period."]
    hi, hd = _dated(d["tmax"], "max")
    lo, ld = _dated(d["tmin"], "min")
    wr, wd = _dated(d["rain"], "max")
    rd = float(s.get("rain_day_mm", 0.2))
    f = ["%d days of observations (%s to %s), %d days without a maximum temperature" % (d["tmax"].notna().sum(), d.index.min().strftime("%d %b %Y"),
                                                                    d.index.max().strftime("%d %b %Y"), d["tmax"].isna().sum()),
         "Mean temperature %.1f °C (mean maximum %.1f, mean minimum %.1f)" % (d["tmean"].mean(), d["tmax"].mean(), d["tmin"].mean()),
         "Highest maximum %.1f °C on %s; lowest minimum %.1f °C on %s" % (hi, hd, lo, ld),
         ("Rainfall %.1f mm on %d rain days; wettest day %.1f mm on %s%s" % (d["rain"].sum(), (d["rain"] >= rd).sum(), wr, wd,
          "" if d["rain"].notna().all() else " (%d days without a rain reading, so the total is incomplete)" % d["rain"].isna().sum())
          if d["rain"].notna().any() else "No rainfall readings in this period"),
         "%d air frosts and %d ground frosts; %d days reached 25 °C" % ((d["tmin"] < 0).sum(), (d["grass"] < 0).sum(), (d["tmax"] >= 25).sum()),
         "Mean pressure %.1f hPa (range %.1f to %.1f)" % (d["pres"].mean(), d["pres"].min(), d["pres"].max())]
    w = d["wdir"].value_counts()
    if len(w):
        f.append("Commonest wind direction %s; mean cloud %.1f oktas" % (w.index[0], d["cloud"].mean()))
    return f


def paper_text(ds, doc):
    """The words of the draft paper. Square brackets mark what the authors need to add or check."""
    s = ds.settings
    d = ds.daily
    a, b = ds.span()
    iss = ds.issues_frame()
    n_err = int((iss["Level"] == "error").sum()) if len(iss) else 0
    n_chk = int((iss["Level"] == "check").sum()) if len(iss) else 0
    facts = key_facts(ds)
    P = OrderedDict()
    P["Abstract"] = ["DRAFT. Daily observations of temperature, humidity, pressure, wind, cloud, rainfall, snow, soil and grass-minimum "
                     "temperature made at %s (%.3f° N, %.3f° %s, about %.0f m above sea level) between %s and %s are summarised. %s. %s. %s. "
                     "[Add one or two sentences on what is most notable, and how the period compares with the long-term average.]" %
                     (s.get("station_name", "the station"), float(s["lat"]), abs(float(s["lon"])), "W" if float(s["lon"]) < 0 else "E",
                      float(s.get("altitude_m", 0)), a.strftime("%B %Y"), b.strftime("%B %Y"), facts[1], facts[2], facts[3])]
    P["1. Introduction"] = ["[Say why the station is run, how long observations have been made, and what this paper sets out to show.]",
                            "Long, carefully kept records from private weather stations add local detail that national networks cannot "
                            "give, provided the instruments, exposure and methods are described and the data are checked (Burt, 2012; WMO, 2021)."]
    P["2. Site and instruments"] = ["Station: %s. Observers: %s. Position %.3f° N, %.3f° %s; height about %.0f m. Observations are made once a "
                                    "day at about %02d:00. [Describe the site: surroundings, shelter, ground cover.]" %
                                    (s.get("station_name", ""), s.get("observers", ""), float(s["lat"]), abs(float(s["lon"])),
                                     "W" if float(s["lon"]) < 0 else "E", float(s.get("altitude_m", 0)), int(s.get("obs_hour", 9))),
                                    "[List each instrument with make, model, height above ground and date installed: maximum and minimum "
                                    "thermometers or sensors, dry and wet bulb, barometer (and whether readings are reduced to sea level), "
                                    "wind vane and anemometer, rain gauge (rim height and diameter), soil thermometers at 50 cm and 100 cm, "
                                    "grass-minimum thermometer, solar and UV sensors.]" +
                                    (" Wind strength was recorded as Beaufort force until %s and in km/h afterwards." % ds.extra_info["wind_change"]
                                     if ds.extra_info.get("wind_change") else "")]
    rh = ds.extra_info.get("rh_check")
    P["3. Data and quality control"] = ["The record runs from %s to %s (%d days), read from %d monthly files. %d days lack a maximum temperature." %
                                        (a.strftime("%d %B %Y"), b.strftime("%d %B %Y"), len(d), len(ds.files), int(d["tmax"].isna().sum())),
                                        "Each value was tested against physical limits, against the other readings of the same day (maximum "
                                        "not below minimum or dry bulb; wet bulb not above dry bulb; grass minimum against air minimum), for "
                                        "sudden jumps away from both neighbouring days, and for unchanged values on successive days. %d values "
                                        "failed a limit or consistency test and were left out of the analysis; %d more were listed for the "
                                        "observers to check but kept. The original files were not altered." % (n_err, n_chk) +
                                        (" Recorded humidity was compared with humidity calculated from the dry and wet bulb: median "
                                         "difference %+.1f%%, median absolute difference %.1f%%." % rh if rh else "")]
    P["4. Methods"] = ["Daily mean temperature is (maximum + minimum)/2. A rain day has %g mm or more and a wet day %g mm or more. Air frost is a "
                       "minimum below 0 °C and ground frost a grass minimum below 0 °C. Dew point follows the Magnus formula (WMO, 2021). Monthly "
                       "anomalies are departures from %s. Drought is described with the Standardised Precipitation Index (McKee et al., 1993). "
                       "Trends are fitted to monthly values after removing the mean seasonal cycle, with the Theil-Sen slope (Sen, 1968) and "
                       "the Mann-Kendall test (Mann, 1945), allowing for month-to-month persistence; step changes are sought with the Pettitt "
                       "(1979) test. Relationships between elements use Spearman rank correlation (Wilks, 2019)." %
                       (s.get("rain_day_mm", 0.2), s.get("wet_day_mm", 1.0),
                        "the 1991-2020 mean of the ERA5 reanalysis (Hersbach et al., 2020) at the station's position" if ds.ref_long is not None
                        else "the station's own mean for each calendar month [a 30-year reference would be better]"),
                       "All calculations were made with WeatherScope %s (A. Thornett, astronomy.me.uk), free software under the GNU AGPL-3.0." % APP_VERSION]
    P["5. Results"] = []
    P["6. Discussion"] = ["[Which results are robust and which depend on a short record? Are any features of the site or instruments likely to "
                          "bias the readings - for example a sheltered gauge, a screen near a wall, or the change of wind units? How do the "
                          "figures compare with nearby official stations and with the long-term averages?]"]
    if ds.n_years() < 10:
        P["6. Discussion"].append("The record analysed here is %.1f years long. It describes the weather of these years well, but it is too "
                                  "short to estimate the climate or its trend; at least 10 and preferably 30 years are needed." % ds.n_years())
    P["7. Conclusions"] = ["[Three or four sentences: the main findings, what the station adds to knowledge of the local climate, and what will be done next.]"]
    P["Acknowledgements"] = ["[Thank anyone who helped.] Analysis and figures: WeatherScope by Andrew Thornett. " +
                             ("Reference data: Open-Meteo (ERA5, Copernicus Climate Change Service). " if ds.ref is not None else "") +
                             ("Neutron-monitor data: NMDB (www.nmdb.eu). " if ds.neutron is not None else "")]
    P["References"] = ["Burt, S. (2012) The Weather Observer's Handbook. Cambridge University Press.",
                       "Hersbach, H. and co-authors (2020) The ERA5 global reanalysis. Quarterly Journal of the Royal Meteorological Society, 146, 1999-2049.",
                       "Mann, H.B. (1945) Nonparametric tests against trend. Econometrica, 13, 245-259.",
                       "McKee, T.B., Doesken, N.J. and Kleist, J. (1993) The relationship of drought frequency and duration to time scales. "
                       "Proceedings of the 8th Conference on Applied Climatology, American Meteorological Society, 179-184.",
                       "Pettitt, A.N. (1979) A non-parametric approach to the change-point problem. Applied Statistics, 28, 126-135.",
                       "Sen, P.K. (1968) Estimates of the regression coefficient based on Kendall's tau. Journal of the American Statistical Association, 63, 1379-1389.",
                       "Wilks, D.S. (2019) Statistical Methods in the Atmospheric Sciences, 4th edition. Elsevier.",
                       "WMO (2021) Guide to Instruments and Methods of Observation (WMO-No. 8). World Meteorological Organization, Geneva.",
                       "[Check every reference against the original before submitting.]"]
    return P


DRAFT_NOTE = ("DRAFT produced automatically by %s. The numbers come straight from the station's files; the wording is a starting point "
              "for the authors to check and rewrite." % APP_TITLE)


def _blocks(ds, doc):
    """The document as a flat list of blocks: ('h1'|'h2'|'p'|'note'|'bullets'|'fig'|'table', content, extra)."""
    out = [("h1", doc["title"], None),
           ("p", "%s. Observers: %s. Prepared %s." % (doc["station"], doc["observers"], doc["made"]), None), ("note", DRAFT_NOTE, None)]
    if doc["kind"] == "Draft paper":
        if doc.get("omitted"):
            out.append(("note", "Sections left out of this draft: " + "; ".join("%s (%s)" % (a, b) for a, b in doc["omitted"]) + ".", None))
        P = paper_text(ds, doc)
        fn = 0
        for h, paras in P.items():
            out.append(("h2", h, None))
            for p in paras:
                out.append(("p", p, None))
            if h == "5. Results":
                for sec in doc["sections"]:
                    fn += 1
                    out.append(("p", sec["text"], None))
                    out.append(("fig", sec["png"], "Figure %d. %s: %s" % (fn, sec["heading"], sec["about"])))
                    if sec["heading"] in ("Averages and anomalies", "Pressure against rain, wind and cloud", "Station against reference (ERA5)"):
                        out.append(("table", sec["table"], "Table: %s" % sec["heading"]))
        return out
    out.append(("h2", "Summary", None))
    out.append(("bullets", doc["facts"], None))
    if doc.get("omitted"):
        out.append(("note", "Sections left out of this document: " + "; ".join("%s (%s)" % (a, b) for a, b in doc["omitted"]) + ".", None))
    for sec in doc["sections"]:
        out.append(("h2", sec["heading"], None))
        out.append(("p", sec["text"], None))
        out.append(("fig", sec["png"], sec["about"]))
        if sec["table"] is not None and len(sec["table"]):
            out.append(("table", sec["table"], sec["heading"]))
    out.append(("h2", "About this report", None))
    out.append(("p", "Made with %s by %s. %s" % (APP_TITLE, APP_AUTHOR, APP_LICENCE), None))
    out.append(("note", APP_DISCLAIMER, None))
    return out


CSS = ("body{font-family:Segoe UI,Arial,sans-serif;max-width:1000px;margin:20px auto;padding:0 16px;color:#222;line-height:1.45}"
       "h1{color:#0d47a1}h2{color:#1565c0;border-bottom:1px solid #bbb;margin-top:28px}img{max-width:100%;border:1px solid #ccc}"
       "table{border-collapse:collapse;font-size:12px;margin:8px 0}td,th{border:1px solid #999;padding:3px 6px;text-align:right}"
       "th{background:#e3f2fd}td:first-child,th:first-child{text-align:left}.note{background:#fff3cd;border:1px solid #e0b000;padding:8px;"
       "font-size:13px}.cap{font-size:12px;color:#555;margin-bottom:14px}.slide{page-break-after:always;border:1px solid #888;"
       "margin:18px 0;padding:18px 26px;min-height:560px;box-shadow:2px 2px 6px #bbb}.slide h2{border:0;margin-top:0}"
       ".foot{font-size:11px;color:#777;margin-top:10px}")


def _html_table(df):
    heads, rows, note = table_strings(df, 60, 14)
    if not heads:
        return ""
    h = "<table><tr>%s</tr>" % "".join("<th>%s</th>" % _html.escape(x) for x in heads)
    for r in rows:
        h += "<tr>%s</tr>" % "".join("<td>%s</td>" % _html.escape(x) for x in r)
    return h + "</table>" + ("<div class='cap'>%s</div>" % note if note else "")


def write_html(ds, doc, path):
    b = ["<!DOCTYPE html><html><head><meta charset='utf-8'><title>%s</title><style>%s</style></head><body>" % (_html.escape(doc["title"]), CSS)]
    if doc["kind"] == "Draft presentation":
        for i, sl in enumerate(slides(ds, doc)):
            b.append("<div class='slide'><h2>%s</h2>" % _html.escape(sl["title"]))
            if sl.get("png"):
                b.append("<img src='data:image/png;base64,%s'>" % base64.b64encode(sl["png"]).decode("ascii"))
            if sl.get("bullets"):
                b.append("<ul>%s</ul>" % "".join("<li>%s</li>" % _html.escape(x) for x in sl["bullets"]))
            b.append("<div class='foot'>%s &nbsp;|&nbsp; slide %d</div></div>" % (_html.escape(sl["footer"]), i + 1))
    else:
        for kind, c, extra in _blocks(ds, doc):
            if kind in ("h1", "h2"):
                b.append("<%s>%s</%s>" % (kind, _html.escape(c), kind))
            elif kind == "p":
                b.append("<p>%s</p>" % _html.escape(c))
            elif kind == "note":
                b.append("<p class='note'>%s</p>" % _html.escape(c))
            elif kind == "bullets":
                b.append("<ul>%s</ul>" % "".join("<li>%s</li>" % _html.escape(x) for x in c))
            elif kind == "fig":
                b.append("<img src='data:image/png;base64,%s'><div class='cap'>%s</div>" % (base64.b64encode(c).decode("ascii"), _html.escape(extra or "")))
            elif kind == "table":
                b.append(_html_table(c))
    b.append("</body></html>")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(b))
    return path


def write_docx(ds, doc, path):
    import docx
    from docx.shared import Inches, Pt, RGBColor
    D = docx.Document()
    for sec in D.sections:
        sec.left_margin = sec.right_margin = Inches(0.9)
    D.styles["Normal"].font.name = "Calibri"
    D.styles["Normal"].font.size = Pt(10.5)
    for kind, c, extra in _blocks(ds, doc):
        if kind == "h1":
            D.add_heading(c, 0)
        elif kind == "h2":
            D.add_heading(c, 1)
        elif kind == "p":
            D.add_paragraph(c)
        elif kind == "note":
            r = D.add_paragraph().add_run(c)
            r.italic = True
            r.font.size = Pt(9)
            r.font.color.rgb = RGBColor(0x8a, 0x5a, 0x00)
        elif kind == "bullets":
            for x in c:
                D.add_paragraph(x, style="List Bullet")
        elif kind == "fig":
            D.add_picture(io.BytesIO(c), width=Inches(6.6))
            if extra:
                r = D.add_paragraph().add_run(extra)
                r.italic = True
                r.font.size = Pt(9)
        elif kind == "table":
            heads, rows, note = table_strings(c, 35, 9)
            if heads:
                t = D.add_table(rows=1, cols=len(heads))
                t.style = "Light Grid Accent 1"
                for i, h in enumerate(heads):
                    t.rows[0].cells[i].text = h
                for r in rows:
                    cells = t.add_row().cells
                    for i, v in enumerate(r):
                        cells[i].text = v
                for row in t.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            for run in p.runs:
                                run.font.size = Pt(7.5)
                if note:
                    D.add_paragraph().add_run(note).font.size = Pt(8)
    D.save(path)
    return path


def slides(ds, doc):
    """The talk as a list of slides: title, picture, up to four short points."""
    foot = "%s weather station  |  draft made with %s  |  %s" % (doc["station"], APP_NAME, doc["made"])
    out = [dict(title=doc["title"], bullets=["Observers: %s" % doc["observers"], "Daily observations, %s" % doc["facts"][0].split("(")[1].split(")")[0],
                                             "DRAFT - check and edit before presenting"], footer=foot),
           dict(title="The record in brief", bullets=doc["facts"], footer=foot)]
    for sec in doc["sections"]:
        sents = [x.strip() for x in re.split(r"(?<=[.!?])\s+(?=[A-Z0-9])", sec["text"]) if len(x.strip()) > 12]
        out.append(dict(title=sec["heading"], png=sec["png"], bullets=[x if len(x) < 190 else x[:187] + "..." for x in sents[:3]], footer=foot))
    out.append(dict(title="Points to take away", bullets=["[Edit: the three things you most want the audience to remember]"] + doc["facts"][1:4], footer=foot))
    out.append(dict(title="Thank you - questions?", bullets=["Data: %s, %s" % (doc["observers"], doc["station"]),
                                                              "Analysis: WeatherScope by Andrew Thornett (astronomy.me.uk)"], footer=foot))
    return out


def write_pptx(ds, doc, path):
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    P = Presentation()
    P.slide_width, P.slide_height = Inches(13.333), Inches(7.5)
    blank = P.slide_layouts[6]

    def box(sl, x, y, w, h, lines, size, bold=False, colour=(0x22, 0x22, 0x22), bullet=False):
        tf = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)).text_frame
        tf.word_wrap = True
        for i, line in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            r = p.add_run()
            r.text = ("• " if bullet else "") + line
            r.font.size, r.font.bold = Pt(size), bold
            r.font.color.rgb = RGBColor(*colour)
            p.space_after = Pt(6)

    for i, s_ in enumerate(slides(ds, doc)):
        sl = P.slides.add_slide(blank)
        bar = sl.shapes.add_shape(1, 0, 0, P.slide_width, Inches(0.12))
        bar.fill.solid()
        bar.fill.fore_color.rgb = RGBColor(0x15, 0x65, 0xc0)
        bar.line.fill.background()
        if s_.get("png"):
            box(sl, 0.4, 0.2, 12.5, 0.8, [s_["title"]], 28, True, (0x0d, 0x47, 0xa1))
            sl.shapes.add_picture(io.BytesIO(s_["png"]), Inches(0.35), Inches(1.0), height=Inches(5.0))
            box(sl, 9.15, 1.0, 3.9, 5.2, s_["bullets"], 13, bullet=True)
        else:
            big = i == 0
            box(sl, 0.8, 1.2 if big else 0.4, 11.7, 1.6, [s_["title"]], 40 if big else 30, True, (0x0d, 0x47, 0xa1))
            box(sl, 0.9, 3.2 if big else 1.6, 11.5, 4.5, s_["bullets"], 20, bullet=not big)
        box(sl, 0.4, 6.95, 12.5, 0.4, [s_["footer"] + "  |  %d" % (i + 1)], 10, colour=(0x77, 0x77, 0x77))
    P.save(path)
    return path


def have_module(name):
    import importlib.util
    try:
        return importlib.util.find_spec(name) is not None
    except Exception:
        return False


def write_report(ds, doc, folder, fmt="auto"):
    """Writes the document. fmt: 'html', 'docx', 'pptx' or 'auto' (Word/PowerPoint when available, else HTML).
    Returns (path written, note)."""
    os.makedirs(folder, exist_ok=True)
    tag = {"Monthly report": "Monthly_Report_%d_%02d" % (doc["year"], doc["month"]), "Annual report": "Annual_Report_%d" % doc["year"],
           "Full station report": "Station_Report", "Draft paper": "Draft_Paper", "Draft presentation": "Draft_Presentation"}[doc["kind"]]
    stem = os.path.join(folder, "%s_%s_%s" % (re.sub(r"[^A-Za-z0-9]+", "_", doc["station"]).strip("_") or "Station", tag,
                                              _dt.date.today().strftime("%d%m%y")))
    base, k = stem, 1
    while any(os.path.exists(stem + e) for e in (".docx", ".pptx", ".html")):     # never replace an earlier document
        k += 1
        stem = "%s_%d" % (base, k)
    talk = doc["kind"] == "Draft presentation"
    want = fmt if fmt != "auto" else ("pptx" if talk else "docx")
    note = ""
    if want == "pptx":
        if talk and have_module("pptx"):
            return write_pptx(ds, doc, stem + ".pptx"), ""
        note = ("PowerPoint output is for the Draft presentation." if not talk else
                "PowerPoint needs the python-pptx package (Tools > Install missing packages); an HTML slide set was made instead.")
        want = "html"
    if want == "docx":
        if have_module("docx"):
            return write_docx(ds, doc, stem + ".docx"), ""
        note = "Word output needs the python-docx package (Tools > Install missing packages); an HTML copy was made instead - Word can open it."
    return write_html(ds, doc, stem + ".html"), note


def noaa_style_month(ds, year, month):
    """Plain-text monthly climatological summary in the layout used by Cumulus, WeeWX and WeatherLink ('NOAA report')."""
    d = ds.daily
    g = d[(d.index.year == year) & (d.index.month == month)]
    s = ds.settings
    L = ["MONTHLY CLIMATOLOGICAL SUMMARY for %s %d" % (MONTHS[month - 1].upper(), year), "",
         "NAME: %s   LAT: %.3f   LONG: %.3f   ELEV: %.0f m" % (s.get("station_name", ""), float(s["lat"]), float(s["lon"]), float(s.get("altitude_m", 0))), "",
         "               TEMPERATURE (C), RAIN (mm), PRESSURE (hPa), WIND (Beaufort force)", "",
         "DAY   MEAN    MAX    MIN  GRASS   RAIN   PRES   HUM  CLOUD  WIND  DIR   HDD",
         "-" * 76]
    for t, r in g.iterrows():
        f = lambda v, w, n=1: ("%*.*f" % (w, n, v)) if np.isfinite(v) else " " * (w - 1) + "-"
        L.append("%3d %s %s %s %s %s %s %s %s %s  %-4s %s" % (t.day, f(r["tmean"], 6), f(r["tmax"], 6), f(r["tmin"], 6), f(r["grass"], 6),
                                                              f(r["rain"], 6), f(r["pres"], 6), f(r["hum"], 5, 0), f(r["cloud"], 6, 0),
                                                              f(r["wind_bft"], 5, 0), r["wdir"] if isinstance(r["wdir"], str) else "-", f(r["hdd"], 5)))
    o = summarise(g, s)
    L += ["-" * 76, "    %6.1f %6.1f %6.1f %6.1f %6.1f %6.1f %5.0f %6.1f %5.1f        %5.0f" %
          (g["tmean"].mean(), g["tmax"].mean(), g["tmin"].mean(), g["grass"].mean(), g["rain"].sum(), g["pres"].mean(), g["hum"].mean(),
           g["cloud"].mean(), g["wind_bft"].mean(), g["hdd"].sum()), "",
          "Max >= 30.0: %d   Max >= 25.0: %d   Max <= 0.0: %d   Min <= 0.0: %d   Grass min <= 0.0: %d" %
          ((g["tmax"] >= 30).sum(), (g["tmax"] >= 25).sum(), (g["tmax"] <= 0).sum(), (g["tmin"] <= 0).sum(), (g["grass"] <= 0).sum()),
          "Highest max %s on %s   Lowest min %s on %s" % (_fmt(o["Highest max °C"]), o["on (max)"], _fmt(o["Lowest min °C"]), o["on (min)"]),
          "Max rain in a day %s on %s   Days of rain: %d (>= 0.2 mm) %d (>= 1 mm) %d (>= 10 mm)" %
          (_fmt(o["Wettest day mm"]), o["on (rain)"], (g["rain"] >= 0.2).sum(), (g["rain"] >= 1).sum(), (g["rain"] >= 10).sum()),
          "Heating degree days (base 15.5): %.0f   Growing degree days (base 5.5): %.0f" % (g["hdd"].sum(), g["gdd"].sum()), "",
          "Made with %s. %s" % (APP_TITLE, "BETA software - no guarantee of accuracy.")]
    return "\n".join(L)


# ======================================================================
#  PART E - THE WINDOW (PyQt5 + matplotlib). The same window is used by
#  the stand-alone program and by the GNU Radio blocks.
# ======================================================================
import webbrowser, subprocess
try:
    from PyQt5 import QtCore, QtGui, QtWidgets
    from PyQt5.QtCore import pyqtSignal, Qt
    from matplotlib.backends.backend_qt5agg import FigureCanvasQTAgg as FigureCanvas
    from matplotlib.backends.backend_qt5agg import NavigationToolbar2QT as NavToolbar
    HAVE_QT = True
except Exception as _qt_err:                         # pragma: no cover
    HAVE_QT = False
    QT_ERROR = str(_qt_err)

OPTIONAL_PACKAGES = [("xlrd", "xlrd", "read the old-format Excel .xls workbooks"),
                     ("openpyxl", "openpyxl", "read and write .xlsx workbooks"),
                     ("docx", "python-docx", "write Word reports and papers"),
                     ("pptx", "python-pptx", "write PowerPoint presentations"),
                     ("PIL", "pillow", "the Satellite tab"), ("scipy", "scipy", "statistics tests")]


def missing_packages():
    return [(pipname, why) for mod, pipname, why in OPTIONAL_PACKAGES if not have_module(mod)]


def find_file(name):
    """Look for a manual next to the program, in ./Manuals and ../Manuals."""
    here = [os.getcwd()]
    for src in (sys.argv[0] if sys.argv else "", globals().get("__file__", "")):
        try:
            if src:
                here.insert(0, os.path.dirname(os.path.abspath(src)))
        except Exception:
            pass
    for d in here:
        for sub in ("", "Manuals", os.path.join("..", "Manuals")):
            p = os.path.normpath(os.path.join(d, sub, name))
            if os.path.isfile(p):
                return p
    return None


def open_path(p):
    try:
        if os.name == "nt":
            os.startfile(p)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", p])
        else:
            subprocess.Popen(["xdg-open", p])
    except Exception:
        webbrowser.open("file://" + os.path.abspath(p))


_SATWX = {}


def satwx_module():
    """The Satellite Weather Viewer (same author) is carried inside this program and unpacked on first use."""
    if "m" not in _SATWX:
        src = zlib.decompress(base64.b64decode(SATWX_PACKED)).decode("utf-8")
        m = types.ModuleType("satwx_embedded")
        m.__dict__["__name__"] = "satwx_embedded"
        exec(compile(src, "Satellite_Weather_Viewer (embedded)", "exec"), m.__dict__)
        sys.modules["satwx_embedded"] = m
        _SATWX["m"] = m
    return _SATWX["m"]


if HAVE_QT:
    class _Bridge(QtCore.QObject):
        done = pyqtSignal(object, object, object)       # callback, result, error text
        say = pyqtSignal(str)

    def fill_table(tw, df, max_rows=3000):
        """Show a DataFrame in a QTableWidget."""
        tw.setSortingEnabled(False)
        tw.clear()
        if df is None or not len(df.columns):
            tw.setRowCount(0)
            tw.setColumnCount(0)
            return
        t = df.iloc[:max_rows]
        heads = [str(c) for c in t.columns]
        tw.setColumnCount(len(heads))
        tw.setRowCount(len(t))
        tw.setHorizontalHeaderLabels(heads)
        for i, row in enumerate(t.values.tolist()):
            for j, v in enumerate(row):
                it = QtWidgets.QTableWidgetItem(cell_text(v, heads[j]))
                if isinstance(v, (int, float, np.integer, np.floating)):
                    it.setTextAlignment(int(Qt.AlignRight | Qt.AlignVCenter))
                tw.setItem(i, j, it)
        tw.resizeColumnsToContents()

    def _combo(items, current=None):
        cb = QtWidgets.QComboBox()
        for it in items:
            if isinstance(it, tuple):
                cb.addItem(it[1], it[0])
            else:
                cb.addItem(str(it), it)
        if current is not None:
            i = cb.findData(current)
            if i >= 0:
                cb.setCurrentIndex(i)
        return cb

    def _btn(text, fn, tip=""):
        b = QtWidgets.QPushButton(text)
        b.clicked.connect(lambda _=False: fn())
        if tip:
            b.setToolTip(tip)
        return b

    class PlotPane(QtWidgets.QWidget):
        """A graph with the zoom / pan / save toolbar."""

        def __init__(self, parent=None):
            QtWidgets.QWidget.__init__(self, parent)
            self.fig = Figure(figsize=(9, 5.5), dpi=100)
            self.canvas = FigureCanvas(self.fig)
            self.canvas.setMinimumHeight(260)
            lay = QtWidgets.QVBoxLayout(self)
            lay.setContentsMargins(0, 0, 0, 0)
            lay.addWidget(NavToolbar(self.canvas, self))
            lay.addWidget(self.canvas, 1)

        def redraw(self):
            self.canvas.draw_idle()

    class WeatherScopeWindow(QtWidgets.QWidget):
        """The complete program window."""
        loaded = pyqtSignal(object)                   # summary dict after each load (GNU Radio output)
        adopt = pyqtSignal(object)                    # a data set prepared by other GNU Radio blocks

        def __init__(self, data_folder="", station_name="", lat=None, lon=None, altitude_m=None,
                     manual_html="", manual_docx=(), edition="Stand-alone", parent=None):
            QtWidgets.QWidget.__init__(self, parent)
            self.settings = load_settings()
            for k, v in (("data_folder", data_folder), ("station_name", station_name), ("lat", lat), ("lon", lon),
                         ("altitude_m", altitude_m)):
                if v not in (None, ""):
                    self.settings[k] = v
            self.ds = None
            self.edition = edition
            self.manual_html, self.manual_docx = manual_html, tuple(manual_docx)
            self.bridge = _Bridge()
            self.bridge.done.connect(self._job_done)
            self.bridge.say.connect(self._say)
            self.adopt.connect(self._adopt)
            self.last = None
            self.last_problem = ""
            self.sat = None
            self.setWindowTitle(APP_TITLE + " - " + edition)
            lay = QtWidgets.QVBoxLayout(self)
            lay.setContentsMargins(4, 4, 4, 4)
            banner = QtWidgets.QLabel("<b>%s</b> &nbsp; %s edition &nbsp;|&nbsp; %s &nbsp;|&nbsp; <span style='color:#a15c00'>BETA - "
                                      "amateur-produced, no guarantees, use at your own risk</span>" % (APP_TITLE, edition, APP_AUTHOR))
            top = QtWidgets.QHBoxLayout()
            top.addWidget(banner, 1)
            top.addWidget(_btn("Send feedback / report a problem...", self.feedback, "Write a problem report, suggestion or question to the author"))
            lay.addLayout(top)
            self.tabs = QtWidgets.QTabWidget()
            lay.addWidget(self.tabs, 1)
            self.status = QtWidgets.QLabel("Choose the folder holding the monthly files, then press Load.")
            self.status.setSizePolicy(QtWidgets.QSizePolicy.Ignored, QtWidgets.QSizePolicy.Preferred)   # long messages must not widen the window
            self.status.setMinimumWidth(100)
            self.progress = QtWidgets.QProgressBar()
            self.progress.setMaximumWidth(220)
            self.progress.hide()
            row = QtWidgets.QHBoxLayout()
            row.addWidget(self.status, 1)
            row.addWidget(self.progress)
            lay.addLayout(row)
            self._tab_data()
            self._tab_analysis()
            self._tab_builder()
            self._tab_downloads()
            self._tab_satellite()
            self._tab_reports()
            self._tab_manual()
            self.tabs.currentChanged.connect(self._tab_changed)
            self._enable(False)
            self.resize(1500, 950)

        # ------------------------------------------------------------ helpers
        def _say(self, text):
            self.status.setText(text)
            if hasattr(self, "dl_log"):
                self.dl_log.appendPlainText(text)

        def _enable(self, on):
            for i in (1, 2, 3, 5):
                self.tabs.setTabEnabled(i, on)

        def job(self, fn, callback, label="Working..."):
            """Run fn() off the screen thread; callback(result) is called on the screen thread. Only one job runs
            at a time, so a download cannot change the data while it is being reloaded (and the other way round)."""
            if getattr(self, "_busy", ""):
                QtWidgets.QMessageBox.information(self, APP_NAME, "Please wait - still busy: %s\n\nTry again when it has finished." % self._busy)
                return
            self._busy = label
            SHARED["busy"] = SHARED.get("busy", 0) + 1
            self.status.setText(label)
            self.progress.setRange(0, 0)
            self.progress.show()

            def run():
                try:
                    r, err = fn(), None
                except Exception as e:
                    r, err = None, "%s\n\n%s" % (e, traceback.format_exc()[-1500:])
                self.bridge.done.emit(callback, r, err)
            threading.Thread(target=run, daemon=True).start()

        def _job_done(self, callback, result, err):
            self._busy = ""
            SHARED["busy"] = max(0, SHARED.get("busy", 0) - 1)
            self.progress.hide()
            if err:
                self.last_problem = err
                self.status.setText("Problem: " + err.splitlines()[0][:200])
                QtWidgets.QMessageBox.warning(self, APP_NAME, err.split("\n\nTraceback")[0][:900])
                return
            try:
                callback(result)
            except Exception as e:
                self.status.setText("Problem: %s" % e)
                traceback.print_exc()

        def out_dir(self):
            d = self.ed_out.text().strip() if hasattr(self, "ed_out") else ""
            return d or self.settings.get("output_folder") or default_output_dir()

        # ------------------------------------------------------------ tab 1: data
        def _tab_data(self):
            w = QtWidgets.QWidget()
            self.tabs.addTab(w, "1  Data and checks")
            lay = QtWidgets.QVBoxLayout(w)
            row = QtWidgets.QHBoxLayout()
            self.ed_folder = QtWidgets.QLineEdit(self.settings.get("data_folder", ""))
            self.ed_folder.setPlaceholderText("Folder with the monthly weather files (.xls, .xlsx or .csv) - they are only read, never changed")
            row.addWidget(QtWidgets.QLabel("Data folder:"))
            row.addWidget(self.ed_folder, 1)
            row.addWidget(_btn("Browse...", self.browse_folder))
            b = _btn("Load", self.load, "Read every file in the folder and check the readings")
            b.setStyleSheet("font-weight:bold;padding:4px 18px")
            row.addWidget(b)
            row.addWidget(_btn("Install missing packages", self.install_packages,
                               "Adds the small extra Python packages for .xls files, Word and PowerPoint output"))
            lay.addLayout(row)
            box = QtWidgets.QGroupBox("Station (used in titles, reports and downloads)")
            g = QtWidgets.QGridLayout(box)
            s = self.settings
            self.ed_name = QtWidgets.QLineEdit(str(s.get("station_name", "")))
            self.ed_obs = QtWidgets.QLineEdit(str(s.get("observers", "")))
            self.sp_lat = QtWidgets.QDoubleSpinBox(decimals=4, minimum=-90, maximum=90, value=float(s.get("lat", 52.5)))
            self.sp_lon = QtWidgets.QDoubleSpinBox(decimals=4, minimum=-180, maximum=180, value=float(s.get("lon", -1.5)))
            self.sp_alt = QtWidgets.QDoubleSpinBox(decimals=0, minimum=-100, maximum=3000, value=float(s.get("altitude_m", 70)), suffix=" m")
            self.sp_hour = QtWidgets.QSpinBox(minimum=0, maximum=23, value=int(s.get("obs_hour", 9)), suffix=":00")
            self.ck_throw = QtWidgets.QCheckBox("Credit the maximum and the rain to the day before (09:00 'throw-back' convention)")
            self.ck_throw.setChecked(bool(s.get("throwback")))
            self.ck_msl = QtWidgets.QCheckBox("Pressure in the files is already reduced to sea level")
            self.ck_msl.setChecked(bool(s.get("pressure_is_msl", True)))
            self.ck_excl = QtWidgets.QCheckBox("Leave impossible values out of the analysis")
            self.ck_excl.setChecked(bool(s.get("exclude_flagged", True)))
            for i, (lab, wd) in enumerate((("Station name", self.ed_name), ("Observers", self.ed_obs), ("Latitude (N +)", self.sp_lat),
                                           ("Longitude (E +, W -)", self.sp_lon), ("Height", self.sp_alt), ("Observation hour", self.sp_hour))):
                g.addWidget(QtWidgets.QLabel(lab), i // 3, (i % 3) * 2)
                g.addWidget(wd, i // 3, (i % 3) * 2 + 1)
            g.addWidget(self.ck_throw, 2, 0, 1, 3)
            g.addWidget(self.ck_msl, 2, 3, 1, 2)
            g.addWidget(self.ck_excl, 2, 5, 1, 1)
            lay.addWidget(box)
            self.lb_summary = QtWidgets.QLabel("")
            self.lb_summary.setWordWrap(True)
            self.lb_summary.setStyleSheet("background:#eef5ff;border:1px solid #9bb8e0;padding:6px")
            lay.addWidget(self.lb_summary)
            split = QtWidgets.QSplitter(Qt.Horizontal)
            left = QtWidgets.QGroupBox("Files read")
            ll = QtWidgets.QVBoxLayout(left)
            self.tb_files = QtWidgets.QTableWidget()
            ll.addWidget(self.tb_files)
            right = QtWidgets.QGroupBox("Check list - readings for the observers to confirm or correct (the files are never changed)")
            rl = QtWidgets.QVBoxLayout(right)
            r2 = QtWidgets.QHBoxLayout()
            self.cb_level = _combo(["All", "error", "check", "info", "missing"])
            self.cb_level.currentIndexChanged.connect(lambda _=0: self.show_issues())
            r2.addWidget(QtWidgets.QLabel("Show:"))
            r2.addWidget(self.cb_level)
            r2.addWidget(_btn("Leave selected values out", self.exclude_selected, "The chosen readings are ignored in every analysis (kept in the files)"))
            r2.addWidget(_btn("Put all back", self.include_all))
            r2.addWidget(_btn("Save check list...", self.save_issues))
            r2.addWidget(_btn("Save checked data (Excel / CSV)...", self.save_clean))
            r2.addStretch(1)
            rl.addLayout(r2)
            self.tb_issues = QtWidgets.QTableWidget()
            self.tb_issues.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectRows)
            rl.addWidget(self.tb_issues)
            split.addWidget(left)
            split.addWidget(right)
            split.setSizes([450, 950])
            lay.addWidget(split, 1)

        def browse_folder(self):
            """Choose the data folder. Qt's own dialog is used, not the Windows folder picker, because the Windows
            picker shows folders only - here the weather files in each folder are listed too."""
            dlg = QtWidgets.QFileDialog(self, "Folder with the monthly weather files (the files in it are listed too)",
                                        self.ed_folder.text() or os.path.expanduser("~"))
            dlg.setOption(QtWidgets.QFileDialog.DontUseNativeDialog, True)
            dlg.setFileMode(QtWidgets.QFileDialog.Directory)
            dlg.setOption(QtWidgets.QFileDialog.ShowDirsOnly, False)
            dlg.setNameFilters(["Weather files (*.xls *.xlsx *.xlsm *.csv)", "All files (*)"])
            dlg.setViewMode(QtWidgets.QFileDialog.Detail)
            dlg.setLabelText(QtWidgets.QFileDialog.Accept, "Use this folder")
            dlg.resize(950, 600)
            d = ""
            if dlg.exec_() and dlg.selectedFiles():
                d = dlg.selectedFiles()[0]
                if os.path.isfile(d):
                    d = os.path.dirname(d)
            if d:
                self.ed_folder.setText(d)
                self.load()

        def read_station_form(self):
            s = self.settings
            s.update(station_name=self.ed_name.text().strip() or "Station", observers=self.ed_obs.text().strip(), lat=self.sp_lat.value(),
                     lon=self.sp_lon.value(), altitude_m=self.sp_alt.value(), obs_hour=self.sp_hour.value(), throwback=self.ck_throw.isChecked(),
                     pressure_is_msl=self.ck_msl.isChecked(), exclude_flagged=self.ck_excl.isChecked(), data_folder=self.ed_folder.text().strip())
            if hasattr(self, "ed_out"):
                s["output_folder"] = self.ed_out.text().strip()
                s["nm_station"] = self.cb_nm.currentData()
                s["metoffice_station"] = self.cb_mo.currentData()
            save_settings(s)
            return s

        def load(self):
            folder = self.ed_folder.text().strip()
            if not os.path.isdir(folder):
                QtWidgets.QMessageBox.information(self, APP_NAME, "Choose the folder that holds the monthly weather files first.")
                return
            s = dict(self.read_station_form())

            def work():
                ds = Dataset(s)
                ds.load_folder(folder, lambda i, n, name: self.bridge.say.emit("Reading %d of %d: %s" % (i + 1, n, name)))
                load_cached_downloads(ds)
                return ds
            self.job(work, self._loaded, "Reading the files...")

        def _loaded(self, ds):
            self._filling = True
            try:
                self._fill_from(ds)
            finally:
                self._filling = False
            self.run_selected()

        def _fill_from(self, ds):
            """Show a data set. The first one sets the starting options; a later one keeps the options chosen."""
            old = None
            if self.ds is not None:
                old = dict(var=self.cb_var.currentData(), var2=self.cb_var2.currentData(), year=self.cb_year.currentData(),
                           month=self.cb_month.currentIndex(), day=self.sp_day.value(),
                           dates={de: de.date() for de, lim in ((self.de_from, self.de_from.minimumDate()), (self.de_to, self.de_to.maximumDate()),
                                                                (self.de_date, self.de_date.maximumDate())) if de.date() != lim})
            self.ds = ds
            a, b = ds.span()
            d = ds.daily
            bad = [f for f in ds.files if f["status"] != "ok"]
            n = {k: sum(1 for x in ds.issues if x["level"] == k) for k in ("error", "check", "info", "missing")}
            rh = ds.extra_info.get("rh_check")
            self.lb_summary.setText(
                "<b>%s</b>: %d files read%s, %d days from %s to %s (%.1f years). %d days lack a maximum temperature. Check list: %d impossible values%s, "
                "%d to check, %d notes. %s%s" %
                (ds.settings["station_name"], len(ds.files) - len(bad), (" (<span style='color:red'>%d could not be read</span>)" % len(bad)) if bad else "",
                 len(d), a.strftime("%d %b %Y"), b.strftime("%d %b %Y"), ds.n_years(), int(d["tmax"].isna().sum()), n["error"],
                 " (left out of the analysis)" if ds.settings.get("exclude_flagged") else "", n["check"], n["info"],
                 ("Wind strength changes from Beaufort force to km/h in %s. " % ds.extra_info["wind_change"]) if ds.extra_info.get("wind_change") else "",
                 ("Recorded humidity agrees with the wet and dry bulb to within %.1f%% on half the days." % rh[1]) if rh else ""))
            fill_table(self.tb_files, pd.DataFrame(ds.files)[["file", "kind", "days", "first", "last", "status"]].rename(
                columns={"file": "File", "kind": "Layout", "days": "Days", "first": "First", "last": "Last", "status": "Status"}))
            self.show_issues()
            keys = ds.available()
            for cb, cur in ((self.cb_var, "tmax"), (self.cb_var2, "pres")):
                if old and old["var" if cb is self.cb_var else "var2"] in keys:
                    cur = old["var" if cb is self.cb_var else "var2"]
                cb.blockSignals(True)
                cb.clear()
                for k in keys:
                    cb.addItem(var_label(k), k)
                cb.setCurrentIndex(max(0, cb.findData(cur)))
                cb.blockSignals(False)
            for de, t in ((self.de_from, a), (self.de_to, b), (self.de_date, b)):
                de.setDateRange(QtCore.QDate(a.year, a.month, a.day), QtCore.QDate(b.year, b.month, b.day))
                de.setDate(QtCore.QDate(t.year, t.month, t.day))
            years = sorted(set(d.index.year))
            for cb in (self.cb_year, self.rp_year):
                cb.clear()
                for y in years:
                    cb.addItem(str(y), y)
                cb.setCurrentIndex(len(years) - 1)
            self.cb_month.setCurrentIndex(b.month - 1)
            self.rp_month.setCurrentIndex(b.month - 1)
            self.sp_day.setValue(b.day)
            if old:
                for de, t in old["dates"].items():
                    if de.minimumDate() <= t <= de.maximumDate():
                        de.setDate(t)
                if self.cb_year.findData(old["year"]) >= 0:
                    self.cb_year.setCurrentIndex(self.cb_year.findData(old["year"]))
                self.cb_month.setCurrentIndex(old["month"])
                self.sp_day.setValue(old["day"])
            self.fill_builder_list()
            self._enable(True)
            self.status.setText("Loaded %d days. Go to the Analysis tab." % len(d))
            self.loaded.emit(self.summary())

        def _adopt(self, ds):
            self.settings.update(ds.settings)
            self.ed_folder.setText(ds.settings.get("data_folder", ""))
            self._loaded(ds)

        def summary(self):
            if self.ds is None:
                return {}
            d = self.ds.daily
            a, b = self.ds.span()
            return {"station": self.ds.settings["station_name"], "days": int(len(d)), "first": str(a.date()), "last": str(b.date()),
                    "mean_temp_c": round(float(d["tmean"].mean()), 2), "rain_total_mm": round(float(d["rain"].sum()), 1),
                    "check_list": len(self.ds.issues), "files": len(self.ds.files)}

        def show_issues(self):
            if self.ds is None:
                return
            f = self.ds.issues_frame()
            lev = self.cb_level.currentData()
            if lev != "All" and len(f):
                f = f[f["Level"] == lev]
            self._issues_shown = f
            fill_table(self.tb_issues, f)

        def exclude_selected(self):
            if self.ds is None:
                return
            rows = sorted(set(i.row() for i in self.tb_issues.selectedIndexes()))
            want = set((r["Date"], r["Problem"]) for _, r in self._issues_shown.iloc[rows].iterrows())
            cells = self.settings.setdefault("excluded_cells", [])
            n = 0
            for x in self.ds.issues:
                if (str(x["date"] or ""), x["problem"]) in want and x["var"] and x["date"]:
                    if [str(x["date"]), x["var"]] not in cells:
                        cells.append([str(x["date"]), x["var"]])
                        n += 1
            if not n:
                QtWidgets.QMessageBox.information(self, APP_NAME, "Select one or more rows of the check list that name a date and an element.")
                return
            self.reprocess("%d values left out of the analysis." % n)

        def include_all(self):
            self.settings["excluded_cells"] = []
            if self.ds is not None:
                self.reprocess("All values chosen by hand are back in the analysis.")

        def reprocess(self, msg=""):
            self.ds.settings = dict(self.read_station_form())
            self.ds.process()
            self._loaded(self.ds)
            if msg:
                self.status.setText(msg)

        def save_issues(self):
            if self.ds is None:
                return
            os.makedirs(self.out_dir(), exist_ok=True)
            p, _ = QtWidgets.QFileDialog.getSaveFileName(self, "Save the check list", os.path.join(self.out_dir(), "Check_list_%s.csv" % _dt.date.today().strftime("%d%m%y")), "CSV (*.csv)")
            if p:
                _safe_cells(self.ds.issues_frame()).to_csv(p, index=False)
                open_path(p)

        def save_clean(self):
            if self.ds is None:
                return
            os.makedirs(self.out_dir(), exist_ok=True)
            ext = "xlsx" if have_module("openpyxl") else "csv"
            p, _ = QtWidgets.QFileDialog.getSaveFileName(self, "Save the checked daily data", os.path.join(
                self.out_dir(), "%s_checked_daily_data_%s.%s" % (self.ds.settings["station_name"], _dt.date.today().strftime("%d%m%y"), ext)),
                "Excel (*.xlsx);;CSV (*.csv)")
            if p:
                try:
                    self.ds.export_clean(p)
                except Exception as e:
                    QtWidgets.QMessageBox.warning(self, APP_NAME, str(e))
                    return
                self.status.setText("Saved " + p)
                open_path(p)

        def install_packages(self):
            miss = missing_packages()
            if not miss:
                QtWidgets.QMessageBox.information(self, APP_NAME, "Every optional package is already installed.")
                return
            txt = "\n".join("  %s - to %s" % m for m in miss)
            if QtWidgets.QMessageBox.question(self, APP_NAME, "These packages are missing:\n\n%s\n\nInstall them now from the Python Package Index "
                                              "(needs the internet)?" % txt) != QtWidgets.QMessageBox.Yes:
                return

            def work():
                exe = sys.executable
                if os.name == "nt" and os.path.basename(exe).lower().startswith("pythonw"):
                    exe = os.path.join(os.path.dirname(exe), "python.exe")
                cmd = [exe, "-m", "pip", "install"] + [m[0] for m in miss]
                r = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, universal_newlines=True)
                # make the new packages visible to this running program without a restart
                import importlib, site
                try:
                    for d in [site.getusersitepackages()] + list(site.getsitepackages()):
                        if os.path.isdir(d) and d not in sys.path:
                            sys.path.append(d)
                except Exception:
                    pass
                importlib.invalidate_caches()
                return r.returncode, r.stdout[-1500:], [m[0] for m in missing_packages()]

            def done(r):
                still = [x for x in r[2] if x in [m[0] for m in miss]]
                msg = ("pip reported a problem:" if r[0] != 0 else "Installed. Press Load." if not still else
                       "Installed, but this running program cannot see %s yet: close WeatherScope and start it again." % ", ".join(still))
                self.status.setText(msg.split(":")[0])
                QtWidgets.QMessageBox.information(self, APP_NAME, msg + "\n\n" + r[1][-700:])
            self.job(work, done, "Installing packages...")

        # ------------------------------------------------------------ tab 2: analysis
        def _tab_analysis(self):
            w = QtWidgets.QWidget()
            self.tabs.addTab(w, "2  Analysis")
            lay = QtWidgets.QHBoxLayout(w)
            self.tree = QtWidgets.QTreeWidget()
            self.tree.setHeaderLabel("Analyses - click one")
            self.tree.setMinimumWidth(270)
            self.tree.setMaximumWidth(330)
            groups = OrderedDict()
            for name, a in ANALYSES.items():
                if a["group"] not in groups:
                    groups[a["group"]] = QtWidgets.QTreeWidgetItem(self.tree, [a["group"]])
                    groups[a["group"]].setExpanded(True)
                    f = groups[a["group"]].font(0)
                    f.setBold(True)
                    groups[a["group"]].setFont(0, f)
                it = QtWidgets.QTreeWidgetItem(groups[a["group"]], [name])
                it.setData(0, Qt.UserRole, name)
                it.setToolTip(0, a["about"])
            self.tree.currentItemChanged.connect(lambda *_: self.run_selected())
            lay.addWidget(self.tree)
            right = QtWidgets.QVBoxLayout()
            lay.addLayout(right, 1)
            opt = QtWidgets.QHBoxLayout()
            self.de_from, self.de_to, self.de_date = (QtWidgets.QDateEdit(calendarPopup=True) for _ in range(3))
            for de in (self.de_from, self.de_to, self.de_date):
                de.setDisplayFormat("dd MMM yyyy")
            self.cb_var, self.cb_var2 = QtWidgets.QComboBox(), QtWidgets.QComboBox()
            for cb in (self.cb_var, self.cb_var2):
                cb.setMaximumWidth(230)
            self.cb_year = QtWidgets.QComboBox()
            self.cb_month = _combo([(i + 1, m) for i, m in enumerate(MONTHS)])
            self.sp_day = QtWidgets.QSpinBox(minimum=1, maximum=31)
            self.sp_n = QtWidgets.QSpinBox(minimum=1, maximum=60, value=10)
            self.opt_widgets = {"var": self.cb_var, "var2": self.cb_var2, "year": self.cb_year, "month": self.cb_month, "day": self.sp_day,
                                "n": self.sp_n, "date": self.de_date}
            self.opt_labels = {}
            self.var2_for, self.var2_kept = "others", {"Monthly summary": "rain", "Annual and seasonal summary": "rain", "others": "pres"}
            self._filling = False                         # True while the program itself fills the boxes
            self.redraw_timer = QtCore.QTimer(self)       # a short wait, so several quick changes give one new graph
            self.redraw_timer.setSingleShot(True)
            self.redraw_timer.setInterval(350)
            self.redraw_timer.timeout.connect(self.run_selected)
            for lab, wd in (("From", self.de_from), ("to", self.de_to), ("Element", self.cb_var), ("Second element", self.cb_var2),
                            ("Year", self.cb_year), ("Month", self.cb_month), ("Day", self.sp_day), ("Number", self.sp_n), ("Date", self.de_date)):
                self.opt_labels[wd] = QtWidgets.QLabel(lab)
                opt.addWidget(self.opt_labels[wd])
                opt.addWidget(wd)
                if isinstance(wd, QtWidgets.QComboBox):
                    wd.currentIndexChanged.connect(self.option_changed)
                elif isinstance(wd, QtWidgets.QDateEdit):
                    wd.setKeyboardTracking(False)         # a typed date counts when it is finished
                    wd.dateChanged.connect(self.option_changed)
                else:
                    wd.setKeyboardTracking(False)
                    wd.valueChanged.connect(self.option_changed)
            opt.addWidget(_btn("Whole record", self.whole_record))
            b = _btn("Draw", self.run_selected)
            b.setStyleSheet("font-weight:bold")
            opt.addWidget(b)
            opt.addStretch(1)
            right.addLayout(opt)
            self.lb_about = QtWidgets.QLabel("")
            self.lb_about.setSizePolicy(QtWidgets.QSizePolicy.Ignored, QtWidgets.QSizePolicy.Preferred)   # a long line must not widen the window
            self.lb_about.setStyleSheet("color:#555")
            right.addWidget(self.lb_about)
            split = QtWidgets.QSplitter(Qt.Vertical)
            self.plot = PlotPane()
            split.addWidget(self.plot)
            low = QtWidgets.QWidget()
            ll = QtWidgets.QVBoxLayout(low)
            ll.setContentsMargins(0, 0, 0, 0)
            self.tx_result = QtWidgets.QTextEdit(readOnly=True)
            self.tx_result.setMaximumHeight(110)
            ll.addWidget(self.tx_result)
            r3 = QtWidgets.QHBoxLayout()
            r3.addWidget(_btn("Save graph...", self.save_graph))
            r3.addWidget(_btn("Save table...", self.save_table))
            r3.addWidget(_btn("Copy text", lambda: QtWidgets.QApplication.clipboard().setText(self.tx_result.toPlainText())))
            r3.addWidget(_btn("Add this graph to the Chart builder (overlay)", self.send_to_builder,
                              "Draws the chosen element(s) in the Chart builder, where more can be laid over them"))
            r3.addStretch(1)
            ll.addLayout(r3)
            self.tb_result = QtWidgets.QTableWidget()
            ll.addWidget(self.tb_result, 1)
            split.addWidget(low)
            split.setSizes([560, 300])
            right.addWidget(split, 1)

        def whole_record(self):
            if self.ds is None:
                return
            a, b = self.ds.span()
            self.de_from.setDate(QtCore.QDate(a.year, a.month, a.day))
            self.de_to.setDate(QtCore.QDate(b.year, b.month, b.day))
            self.run_selected()

        def current_options(self):
            q = lambda de: pd.Timestamp(de.date().year(), de.date().month(), de.date().day())
            return dict(start=q(self.de_from), end=q(self.de_to), var=self.cb_var.currentData(), var2=self.cb_var2.currentData(),
                        year=self.cb_year.currentData(), month=self.cb_month.currentData(), day=self.sp_day.value(), n=self.sp_n.value(),
                        date=q(self.de_date))

        def option_changed(self, *_):
            """An option was changed by the user: draw the chosen analysis again after a short wait."""
            if self.ds is not None and not self._filling:
                self.redraw_timer.start()

        def run_selected(self):
            self.redraw_timer.stop()
            if self.ds is None:
                return
            it = self.tree.currentItem()
            name = it.data(0, Qt.UserRole) if it is not None else None
            if not name:
                name = "Station overview"
            a = ANALYSES[name]
            if "var2" in a["uses"]:
                own = name if name in self.var2_kept else "others"
                if own != self.var2_for:
                    self.var2_kept[self.var2_for] = self.cb_var2.currentData()
                    self.var2_for = own
                    i = self.cb_var2.findData(self.var2_kept.get(own))
                    if i >= 0:
                        self.cb_var2.blockSignals(True)
                        self.cb_var2.setCurrentIndex(i)
                        self.cb_var2.blockSignals(False)
            # only the options this analysis uses are shown (a greyed box with a value in it looks like a fixed setting)
            shown = {wd: k in a["uses"] for k, wd in self.opt_widgets.items()}
            shown[self.de_from] = shown[self.de_to] = name not in NO_PERIOD
            for wd, on in shown.items():
                wd.setEnabled(on)
                wd.setVisible(on)
                self.opt_labels[wd].setVisible(on)
            self.lb_about.setText("<b>%s</b> - %s%s" % (name, a["about"], "" if a["uses"] or name in NO_PERIOD else
                                  " <i>Always shows the same elements; From and to change the days. To choose elements: Monthly summary, "
                                  "Year on year, Scatter and regression, or the Chart builder.</i>"))
            self.lb_about.setToolTip(self.lb_about.text())
            QtWidgets.QApplication.setOverrideCursor(Qt.WaitCursor)
            try:
                r = run_analysis(name, self.ds, self.plot.fig, **self.current_options())
            finally:
                QtWidgets.QApplication.restoreOverrideCursor()
            self.last = r
            if r.get("error"):
                self.last_problem = "%s: %s" % (name, r.get("text", ""))
            self.plot.redraw()
            self.tx_result.setPlainText(r["text"])
            fill_table(self.tb_result, r["table"])
            self.status.setText(name)

        def save_graph(self):
            if self.last is None:
                return
            os.makedirs(self.out_dir(), exist_ok=True)
            stem = re.sub(r"[^A-Za-z0-9]+", "_", self.last["name"]).strip("_")
            p, _ = QtWidgets.QFileDialog.getSaveFileName(self, "Save the graph", os.path.join(self.out_dir(), "%s_%s.png" % (stem, _dt.date.today().strftime("%d%m%y"))),
                                                         "PNG (*.png);;PDF (*.pdf);;SVG (*.svg)")
            if p:
                self.plot.fig.savefig(p, dpi=160, facecolor="white")
                self.status.setText("Saved " + p)

        def save_table(self):
            if self.last is None or self.last["table"] is None:
                QtWidgets.QMessageBox.information(self, APP_NAME, "This analysis has no table.")
                return
            os.makedirs(self.out_dir(), exist_ok=True)
            stem = re.sub(r"[^A-Za-z0-9]+", "_", self.last["name"]).strip("_")
            p, _ = QtWidgets.QFileDialog.getSaveFileName(self, "Save the table", os.path.join(self.out_dir(), "%s_%s.csv" % (stem, _dt.date.today().strftime("%d%m%y"))),
                                                         "CSV (*.csv);;Excel (*.xlsx)")
            if p:
                if p.lower().endswith(".xlsx"):
                    self.last["table"].to_excel(p, index=False)
                else:
                    self.last["table"].to_csv(p, index=False)
                self.status.setText("Saved " + p)

        def send_to_builder(self):
            keys = [self.cb_var.currentData()] + ([self.cb_var2.currentData()] if self.cb_var2.isEnabled() else [])
            for i in range(self.ls_vars.count()):
                it = self.ls_vars.item(i)
                it.setCheckState(Qt.Checked if it.data(Qt.UserRole) in keys else Qt.Unchecked)
            self.tabs.setCurrentIndex(2)
            self.draw_builder()

        # ------------------------------------------------------------ tab 3: chart builder
        def _tab_builder(self):
            w = QtWidgets.QWidget()
            self.tabs.addTab(w, "3  Chart builder (overlays)")
            lay = QtWidgets.QHBoxLayout(w)
            left = QtWidgets.QVBoxLayout()
            lay.addLayout(left)
            left.addWidget(QtWidgets.QLabel("<b>Tick any elements to lay them on one chart.</b><br>Different units get their own scale."))
            self.ls_vars = QtWidgets.QListWidget()
            self.ls_vars.setMaximumWidth(330)
            left.addWidget(self.ls_vars, 1)
            f = QtWidgets.QFormLayout()
            self.cb_step = _combo(["Daily", "Weekly", "Monthly", "Yearly"], "Daily")
            self.cb_kind = _combo(["Line", "Bars", "Points", "Steps"])
            self.sp_smooth = QtWidgets.QSpinBox(minimum=0, maximum=365, value=0, suffix=" points")
            self.cb_mode = _combo(["As measured", "Difference from average", "Standard score"])
            self.ck_years = QtWidgets.QCheckBox("Lay the years over each other (Jan to Dec)")
            self.ck_hold = QtWidgets.QCheckBox("Keep what is drawn and add to it (overlay)")
            f.addRow("Each point is", self.cb_step)
            f.addRow("Drawn as", self.cb_kind)
            f.addRow("Running mean", self.sp_smooth)
            f.addRow("Values", self.cb_mode)
            left.addLayout(f)
            left.addWidget(self.ck_years)
            left.addWidget(self.ck_hold)
            r = QtWidgets.QHBoxLayout()
            b = _btn("Draw", self.draw_builder)
            b.setStyleSheet("font-weight:bold")
            r.addWidget(b)
            r.addWidget(_btn("Clear", self.clear_builder))
            r.addWidget(_btn("Save data...", self.save_builder_data))
            left.addLayout(r)
            left.addWidget(QtWidgets.QLabel("Dates: uses From / to on the Analysis tab.\nZoom, pan and save with the toolbar above the chart."))
            self.plot2 = PlotPane()
            lay.addWidget(self.plot2, 1)

        def fill_builder_list(self):
            self.ls_vars.clear()
            for k in self.ds.available():
                it = QtWidgets.QListWidgetItem(var_label(k))
                it.setData(Qt.UserRole, k)
                it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
                it.setCheckState(Qt.Checked if k in ("tmax", "tmin") else Qt.Unchecked)
                if k in EXTRA_VARS:
                    it.setForeground(QtGui.QColor("#6a1b9a"))
                self.ls_vars.addItem(it)

        def builder_keys(self):
            return [self.ls_vars.item(i).data(Qt.UserRole) for i in range(self.ls_vars.count())
                    if self.ls_vars.item(i).checkState() == Qt.Checked]

        def draw_builder(self):
            if self.ds is None:
                return
            o = self.current_options()
            overlay_chart(self.ds, self.plot2.fig, self.builder_keys(), o["start"], o["end"], self.cb_step.currentData(), self.cb_kind.currentData(),
                          self.sp_smooth.value(), self.cb_mode.currentData(), self.ck_years.isChecked(), self.ck_hold.isChecked())
            self.plot2.redraw()

        def clear_builder(self):
            self.plot2.fig.clear()
            self.plot2.fig._ws_axes = {}
            self.plot2.redraw()

        def save_builder_data(self):
            if self.ds is None or not self.builder_keys():
                return
            o = self.current_options()
            os.makedirs(self.out_dir(), exist_ok=True)
            p, _ = QtWidgets.QFileDialog.getSaveFileName(self, "Save the charted data", os.path.join(self.out_dir(), "Chart_data_%s.csv" % _dt.date.today().strftime("%d%m%y")), "CSV (*.csv)")
            if p:
                t = self.ds.period(o["start"], o["end"])[self.builder_keys()]
                t.columns = [var_label(k) for k in t.columns]
                t.to_csv(p, index_label="Date")

        # ------------------------------------------------------------ tab 4: downloads
        def _tab_downloads(self):
            w = QtWidgets.QWidget()
            self.tabs.addTab(w, "4  Downloads (reference, forecast, neutrons)")
            lay = QtWidgets.QVBoxLayout(w)
            lay.addWidget(QtWidgets.QLabel("These need the internet. Only the station's latitude, longitude and dates are sent. Whatever is downloaded is kept "
                                           "on this computer and loaded again next time, so the program also works off-line."))
            g = QtWidgets.QGridLayout()
            lay.addLayout(g)
            self.ck_long = QtWidgets.QCheckBox("also 1991-2020 for long-term normals (a larger download)")
            self.ck_long.setChecked(True)
            self.cb_nm = _combo(list(NM_STATIONS), self.settings.get("nm_station", "OULU"))
            self.cb_mo = _combo(list(METOFFICE_STATIONS.items()), self.settings.get("metoffice_station", "suttonbonington"))
            rows = [("Reference weather for this place (ERA5 reanalysis via Open-Meteo): compares the station with an independent record and gives normals",
                     [_btn("Download reference weather", self.dl_reference), self.ck_long]),
                    ("Seven-day forecast for this place (Open-Meteo)", [_btn("Download 7-day forecast", self.dl_forecast)]),
                    ("Neutron monitor (cosmic rays) from the Neutron Monitor Database", [self.cb_nm, _btn("Download", self.dl_neutron), _btn("Load a file...", self.load_neutron)]),
                    ("Met Office historic station data (monthly) for a nearby long-running station", [self.cb_mo, _btn("Download", self.dl_metoffice), _btn("Load a file...", self.load_metoffice)]),
                    ("Any other daily series, e.g. a PicoMuon count rate (date in the first column, a number in another)", [_btn("Load another series...", self.load_external)])]
            for i, (lab, ws) in enumerate(rows):
                l = QtWidgets.QLabel(lab)
                l.setWordWrap(True)
                g.addWidget(l, i, 0)
                h = QtWidgets.QHBoxLayout()
                for x in ws:
                    h.addWidget(x)
                h.addStretch(1)
                g.addLayout(h, i, 1)
            g.setColumnStretch(0, 1)
            g.setColumnStretch(1, 1)
            self.dl_log = QtWidgets.QPlainTextEdit(readOnly=True)
            lay.addWidget(self.dl_log, 1)

        def _after_download(self, what, go=None):
            def cb(_):
                self.ds._attach_extras()
                self.fill_builder_list()
                keys = self.ds.available()
                for combo in (self.cb_var, self.cb_var2):
                    cur = combo.currentData()
                    combo.blockSignals(True)
                    combo.clear()
                    for k in keys:
                        combo.addItem(var_label(k), k)
                    combo.setCurrentIndex(max(0, combo.findData(cur)))
                    combo.blockSignals(False)
                self._say(what + " - ready. See the Analysis tab" + (": '%s'." % go if go else "."))
                if go:
                    self.select_analysis(go)
            return cb

        def select_analysis(self, name):
            """Show an analysis on the Analysis tab and draw it again (also when it was already the one chosen,
            so a result made before a download is never left on the screen)."""
            for it in self.tree.findItems(name, Qt.MatchExactly | Qt.MatchRecursive):
                if self.tree.currentItem() is it:
                    self.run_selected()
                else:
                    self.tree.setCurrentItem(it)
                self.tabs.setCurrentIndex(1)
                break

        def dl_reference(self):
            if self.ds is None:
                return
            self.ds.settings.update(self.read_station_form())
            long_ = self.ck_long.isChecked()
            self.job(lambda: fetch_reference(self.ds, long_, self.bridge.say.emit), self._after_download("Reference weather", "Station against reference (ERA5)"),
                     "Downloading reference weather...")

        def dl_forecast(self):
            if self.ds is None:
                return
            self.ds.settings.update(self.read_station_form())
            self.job(lambda: fetch_forecast(self.ds), self._after_download("Seven-day forecast", "On-line 7-day forecast"), "Downloading the forecast...")

        def dl_neutron(self):
            if self.ds is None:
                return
            st = self.cb_nm.currentData()
            self.read_station_form()
            self.job(lambda: fetch_neutron(self.ds, st, self.bridge.say.emit), self._after_download("Neutron monitor " + st, "Neutron monitor"),
                     "Downloading neutron-monitor data...")

        def _pick(self, title, filt):
            p, _ = QtWidgets.QFileDialog.getOpenFileName(self, title, self.settings.get("data_folder", ""), filt)
            return p

        def load_neutron(self):
            p = self._pick("Neutron-monitor file (NMDB ASCII or CSV, times in UTC)", "Data (*.txt *.csv *.dat);;All files (*)")
            if p and self.ds is not None:
                self.ds.neutron = load_series_file(p)
                self.ds.extra_info["neutron_source"] = "Neutron monitor file: " + os.path.basename(p)
                self._after_download("Neutron-monitor file", "Neutron monitor")(None)

        def load_external(self):
            p = self._pick("Any daily series (date in the first column)", "Data (*.csv *.txt *.xls *.xlsx);;All files (*)")
            if p and self.ds is not None:
                try:
                    self.ds.external = load_series_file(p)
                except Exception as e:
                    QtWidgets.QMessageBox.warning(self, APP_NAME, str(e))
                    return
                EXTRA_VARS["external"] = (os.path.splitext(os.path.basename(p))[0][:40], "", "mean", "#e7298a")
                self._after_download("Series " + os.path.basename(p), "Other series against pressure (e.g. muon detector)")(None)

        def dl_metoffice(self):
            if self.ds is None:
                return
            st = self.cb_mo.currentData()
            self.read_station_form()
            self.job(lambda: fetch_metoffice(self.ds, st), self._after_download("Met Office station", "Station against a Met Office station"),
                     "Downloading Met Office station data...")

        def load_metoffice(self):
            p = self._pick("Met Office historic station data file", "Text (*.txt);;All files (*)")
            if p and self.ds is not None:
                with open(p, "r", encoding="latin-1") as f:
                    self.ds.metoffice = parse_metoffice(f.read())
                self.ds.extra_info["metoffice_name"] = os.path.splitext(os.path.basename(p))[0]
                self._after_download("Met Office file", "Station against a Met Office station")(None)

        # ------------------------------------------------------------ tab 5: satellite
        def _tab_satellite(self):
            self.sat_holder = QtWidgets.QWidget()
            self.sat_lay = QtWidgets.QVBoxLayout(self.sat_holder)
            self.sat_lay.setContentsMargins(0, 0, 0, 0)
            self.sat_msg = QtWidgets.QLabel("The Satellite Weather Viewer V1.3 opens here the first time this tab is chosen (Info buttons open the Satellite & Product Guide).")
            self.sat_msg.setAlignment(Qt.AlignCenter)
            self.sat_msg.setWordWrap(True)
            self.sat_lay.addWidget(self.sat_msg)
            self.tabs.addTab(self.sat_holder, "5  Satellite images")

        def _tab_changed(self, i):
            if self.tabs.widget(i) is self.sat_holder and self.sat is None:
                try:
                    m = satwx_module()
                    self.sat = m.SatWxViewer(self.sp_lat.value(), self.sp_lon.value(), self.ed_name.text() or "Home", "",
                                             manual_html=m.MANUAL_HTML, manual_docx=m.MANUAL_DOCX)
                    self.sat_msg.hide()
                    self.sat_lay.addWidget(self.sat)
                    QtCore.QTimer.singleShot(800, self.sat.fetch)
                except Exception as e:
                    self.sat = None
                    self.sat_msg.setText("The satellite viewer could not start: %s\n\nIt needs the 'pillow' package (press 'Install missing "
                                         "packages' on the Data tab) and the internet." % e)

        # ------------------------------------------------------------ tab 6: reports
        def _tab_reports(self):
            w = QtWidgets.QWidget()
            self.tabs.addTab(w, "6  Reports, paper, presentation")
            lay = QtWidgets.QVBoxLayout(w)
            f = QtWidgets.QFormLayout()
            self.rp_kind = _combo(REPORT_KINDS, "Full station report")
            self.rp_year = QtWidgets.QComboBox()
            self.rp_month = _combo([(i + 1, m) for i, m in enumerate(MONTHS)])
            self.rp_fmt = _combo([("auto", "Word for reports and paper, PowerPoint for the presentation"), ("html", "Web page (HTML) - opens in any browser and in Word"),
                                  ("docx", "Word (.docx)"), ("pptx", "PowerPoint (.pptx)")])
            self.ed_out = QtWidgets.QLineEdit(self.settings.get("output_folder") or default_output_dir())
            h = QtWidgets.QHBoxLayout()
            h.addWidget(self.ed_out, 1)
            h.addWidget(_btn("Browse...", lambda: self.ed_out.setText(QtWidgets.QFileDialog.getExistingDirectory(self, "Folder for reports", self.ed_out.text()) or self.ed_out.text())))
            h.addWidget(_btn("Open folder", lambda: (os.makedirs(self.out_dir(), exist_ok=True), open_path(self.out_dir()))))
            f.addRow("What to make", self.rp_kind)
            f.addRow("Year (monthly and annual reports)", self.rp_year)
            f.addRow("Month (monthly report)", self.rp_month)
            f.addRow("Format", self.rp_fmt)
            f.addRow("Save in", h)
            lay.addLayout(f)
            r = QtWidgets.QHBoxLayout()
            b = _btn("Make the document", self.make_report)
            b.setStyleSheet("font-weight:bold;padding:5px 20px")
            r.addWidget(b)
            r.addWidget(_btn("Monthly summary as plain text (NOAA style)", self.make_noaa))
            r.addStretch(1)
            lay.addLayout(r)
            note = QtWidgets.QLabel("Every document is a DRAFT: the numbers and graphs come straight from the data, the words are a starting point to check and "
                                    "rewrite. The draft paper has headings and prompts in [square brackets] for the parts only the observers can write. "
                                    "Reference, Met Office and neutron sections are included when those have been downloaded.")
            note.setWordWrap(True)
            note.setStyleSheet("background:#fff3cd;border:1px solid #e0b000;padding:6px")
            lay.addWidget(note)
            self.rp_log = QtWidgets.QPlainTextEdit(readOnly=True)
            lay.addWidget(self.rp_log, 1)

        def make_report(self):
            if self.ds is None:
                return
            self.read_station_form()
            self.ds.settings.update(self.settings)
            kind, y, m, fmt, folder = self.rp_kind.currentData(), self.rp_year.currentData(), self.rp_month.currentData(), self.rp_fmt.currentData(), self.out_dir()

            def work():
                doc = build_report(self.ds, kind, y, m, lambda i, n, name: self.bridge.say.emit("%s: %d of %d - %s" % (kind, i + 1, n, name)))
                return write_report(self.ds, doc, folder, fmt)

            def done(r):
                self.rp_log.appendPlainText("Made: %s%s" % (r[0], ("\n   " + r[1]) if r[1] else ""))
                self.status.setText("Made " + r[0])
                open_path(r[0])
            self.job(work, done, "Making the %s..." % kind.lower())

        def make_noaa(self):
            if self.ds is None:
                return
            y, m = self.rp_year.currentData(), self.rp_month.currentData()
            os.makedirs(self.out_dir(), exist_ok=True)
            p = os.path.join(self.out_dir(), "%s_Monthly_Summary_%d_%02d_%s.txt" % (re.sub(r"[^A-Za-z0-9]+", "_", self.ds.settings["station_name"]), y, m,
                                                                                  _dt.date.today().strftime("%d%m%y")))
            with open(p, "w", encoding="utf-8") as f:
                f.write(noaa_style_month(self.ds, y, m))
            self.rp_log.appendPlainText("Made: " + p)
            open_path(p)

        # ------------------------------------------------------------ tab 7: manual
        def _tab_manual(self):
            w = QtWidgets.QWidget()
            self.tabs.addTab(w, "7  Manual")
            lay = QtWidgets.QVBoxLayout(w)
            tb = QtWidgets.QTextBrowser()
            tb.setOpenExternalLinks(True)
            tb.setHtml(self.manual_html or "<p>Manual not found.</p>")
            lay.addWidget(tb, 1)
            row = QtWidgets.QHBoxLayout()
            for n in self.manual_docx:
                p = find_file(n)
                if p:
                    row.addWidget(_btn("Open the Word manual", lambda p=p: open_path(p)))
                    break
            row.addWidget(_btn("Save the manual as a web page...", self.save_manual))
            row.addWidget(_btn("Disclaimer", lambda: QtWidgets.QMessageBox.information(self, "Disclaimer", APP_DISCLAIMER)))
            row.addWidget(_btn("About", self.about))
            row.addWidget(_btn("Send feedback / report a problem...", self.feedback))
            row.addStretch(1)
            lay.addLayout(row)

        def save_manual(self):
            p, _ = QtWidgets.QFileDialog.getSaveFileName(self, "Save the manual", "%s_%s_%s_Manual.html" % (APP_NAME, APP_VERSION, APP_DATE), "HTML (*.html)")
            if p:
                with open(p, "w", encoding="utf-8") as f:
                    f.write(self.manual_html)
                open_path(p)

        def about(self):
            QtWidgets.QMessageBox.about(self, "About", "<b>%s</b><br>%s edition<br>%s<br><br>%s<br><br>Uses numpy, pandas, SciPy, Matplotlib and PyQt5; "
                                        "reference data from Open-Meteo (ERA5, Copernicus), NMDB and the Met Office; satellite images from NASA GIBS, "
                                        "EUMETSAT and NOAA.<br><br><i>%s</i>" % (APP_TITLE, self.edition, APP_AUTHOR, APP_LICENCE, APP_DISCLAIMER))

        def feedback(self):
            """Feedback or a problem report: written here, then sent from the user's own email program.
            WeatherScope itself sends nothing over the internet."""
            import urllib.parse
            dlg = QtWidgets.QDialog(self)
            dlg.setWindowTitle("Send feedback / report a problem - " + APP_TITLE)
            dlg.resize(800, 680)
            v = QtWidgets.QVBoxLayout(dlg)
            info = QtWidgets.QLabel(
                "Problems, suggestions and questions are welcome - WeatherScope is permanent BETA software and is improved from what users report.<br>"
                "Write your message and press <b>Open in my email program</b>: a new email to <b>%s</b> opens with everything filled in, "
                "ready for you to read and press Send. <b>Nothing is sent by WeatherScope itself.</b>" % FEEDBACK_EMAIL)
            info.setWordWrap(True)
            v.addWidget(info)
            form = QtWidgets.QFormLayout()
            cb_kind = QtWidgets.QComboBox()
            cb_kind.addItems(["Problem / bug", "Suggestion", "Question", "Other comment"])
            ed_name = QtWidgets.QLineEdit(self.settings.get("feedback_name", ""))
            form.addRow("Kind of message", cb_kind)
            form.addRow("Your name (optional)", ed_name)
            v.addLayout(form)
            v.addWidget(QtWidgets.QLabel("Your message - what you did, what happened, and what you expected to happen:"))
            msg = QtWidgets.QPlainTextEdit()
            v.addWidget(msg, 2)
            ck = QtWidgets.QCheckBox("Add these technical details (they help to find problems; no weather data or file contents are included):")
            ck.setChecked(True)
            v.addWidget(ck)
            det = QtWidgets.QPlainTextEdit(self.feedback_details())
            det.setReadOnly(True)
            v.addWidget(det, 1)
            ck.toggled.connect(det.setEnabled)

            def subject():
                return "%s %s %s - %s" % (APP_NAME, APP_VERSION, APP_DATE, cb_kind.currentText())

            def body():
                b = ["Kind: " + cb_kind.currentText()]
                if ed_name.text().strip():
                    b.append("From: " + ed_name.text().strip())
                b += ["", msg.toPlainText().strip() or "(no message written)", ""]
                if ck.isChecked():
                    b += ["---- technical details ----", det.toPlainText()]
                return "\n".join(b)

            def remember():
                self.settings["feedback_name"] = ed_name.text().strip()
                try:
                    save_settings(self.settings)
                except Exception:
                    pass

            def by_email():
                if not msg.toPlainText().strip():
                    QtWidgets.QMessageBox.information(dlg, APP_NAME, "Please write your message first.")
                    return
                remember()
                text = body()
                QtWidgets.QApplication.clipboard().setText(subject() + "\n\n" + text)
                short = text if len(text) <= 1600 else text[:1600] + "\n\n[Shortened to fit - the whole message is on the clipboard: paste it here.]"
                url = "mailto:%s?subject=%s&body=%s" % (FEEDBACK_EMAIL, urllib.parse.quote(subject()), urllib.parse.quote(short))
                if QtGui.QDesktopServices.openUrl(QtCore.QUrl.fromEncoded(url.encode("ascii"))):
                    self._say("Feedback: your email program has the message - press Send there. (It is also on the clipboard.)")
                    dlg.accept()
                else:
                    QtWidgets.QMessageBox.information(dlg, APP_NAME, "No email program answered. The message is on the clipboard: "
                                                      "paste it into an email to %s, or use 'Save as a text file' and attach the file." % FEEDBACK_EMAIL)

            def to_clipboard():
                remember()
                QtWidgets.QApplication.clipboard().setText("To: %s\nSubject: %s\n\n%s" % (FEEDBACK_EMAIL, subject(), body()))
                self._say("Feedback copied to the clipboard - paste it into an email to " + FEEDBACK_EMAIL)

            def to_file():
                remember()
                d = self.out_dir()
                try:
                    os.makedirs(d, exist_ok=True)
                except Exception:
                    d = os.path.expanduser("~")
                p, _ = QtWidgets.QFileDialog.getSaveFileName(dlg, "Save the feedback", os.path.join(d, "WeatherScope_feedback_%s.txt"
                                                             % _dt.datetime.now().strftime("%d%m%y_%H%M")), "Text (*.txt)")
                if p:
                    with open(p, "w", encoding="utf-8") as f:
                        f.write("To: %s\nSubject: %s\n\n%s\n" % (FEEDBACK_EMAIL, subject(), body()))
                    self._say("Feedback saved: %s - attach it to an email to %s" % (p, FEEDBACK_EMAIL))

            row = QtWidgets.QHBoxLayout()
            row.addWidget(_btn("Open in my email program", by_email))
            row.addWidget(_btn("Copy to the clipboard", to_clipboard))
            row.addWidget(_btn("Save as a text file...", to_file))
            row.addStretch(1)
            row.addWidget(_btn("Close", dlg.reject))
            v.addLayout(row)
            dlg.exec_()

        def feedback_details(self):
            """Technical facts for a problem report - never any weather data."""
            import platform
            out = ["Program: %s, %s edition" % (APP_TITLE, self.edition),
                   "Computer: %s %s (%s), Python %s" % (platform.system(), platform.release(), platform.machine(), platform.python_version())]
            vers = []
            for name in ("numpy", "pandas", "matplotlib", "scipy", "xlrd", "openpyxl", "PIL"):
                try:
                    m = __import__(name)
                    vers.append("%s %s" % (name, getattr(m, "__version__", "?")))
                except Exception:
                    vers.append("%s missing" % name)
            try:
                vers.append("PyQt5 %s / Qt %s" % (QtCore.PYQT_VERSION_STR, QtCore.QT_VERSION_STR))
            except Exception:
                pass
            try:
                from gnuradio import gr as _gr
                vers.append("GNU Radio %s" % _gr.version())
            except Exception:
                pass
            out.append("Packages: " + ", ".join(vers))
            if self.ds is not None:
                try:
                    a, b = self.ds.span()
                    out.append("Data loaded: %d files, %s to %s" % (len(self.ds.files), a.date(), b.date()))
                except Exception:
                    pass
            else:
                out.append("Data loaded: none")
            out.append("Tab open: " + self.tabs.tabText(self.tabs.currentIndex()).strip())
            if self.last is not None:
                out.append("Last analysis: " + str(self.last.get("name", "")))
            if getattr(self, "last_problem", ""):
                out.append("Last problem message:\n" + str(self.last_problem)[-1500:])
            return "\n".join(out)

        def show_manual(self):
            self.tabs.setCurrentIndex(self.tabs.count() - 1)

        def external_command(self, cmd):
            """Commands arriving from other GNU Radio blocks."""
            if cmd in ("load", "reload"):
                if os.path.isdir(self.ed_folder.text().strip()):
                    self.load()
            elif cmd.startswith("folder:"):
                self.ed_folder.setText(cmd[7:])
                self.load()
            elif cmd.startswith("report:") and self.ds is not None:
                i = self.rp_kind.findData(cmd[7:])
                if i >= 0:
                    self.rp_kind.setCurrentIndex(i)
                    self.make_report()

        def closeEvent(self, e):
            try:
                self.read_station_form()
                if self.sat is not None:
                    self.sat.closeEvent(e)
            except Exception:
                pass
            e.accept()

    class MainWindow(QtWidgets.QMainWindow):
        def __init__(self, folder=""):
            QtWidgets.QMainWindow.__init__(self)
            self.setWindowTitle(APP_TITLE + "  -  stand-alone")
            self.v = WeatherScopeWindow(data_folder=folder, manual_html=MANUAL_HTML, manual_docx=MANUAL_DOCX, edition="Stand-alone")
            self.setCentralWidget(self.v)
            mb = self.menuBar()
            m = mb.addMenu("&File")
            m.addAction("&Open data folder...", self.v.browse_folder, "Ctrl+O")
            m.addAction("&Load again", self.v.load, "F5")
            m.addAction("Save checked data...", self.v.save_clean)
            m.addSeparator()
            m.addAction("E&xit", self.close)
            t = mb.addMenu("&Tools")
            t.addAction("Install missing packages", self.v.install_packages)
            t.addAction("Open the output folder", lambda: (os.makedirs(self.v.out_dir(), exist_ok=True), open_path(self.v.out_dir())))
            t.addAction("Open the settings and downloads folder", lambda: open_path(app_dir()))
            h = mb.addMenu("&Help")
            h.addAction("&Manual", self.v.show_manual, "F1")
            h.addAction("&Disclaimer", lambda: QtWidgets.QMessageBox.information(self, "Disclaimer", APP_DISCLAIMER))
            h.addAction("&About", self.v.about)
            self.resize(1520, 960)
            if folder and os.path.isdir(folder):
                QtCore.QTimer.singleShot(300, self.v.load)
            elif os.path.isdir(self.v.ed_folder.text().strip()):
                QtCore.QTimer.singleShot(300, self.v.load)

        def closeEvent(self, e):
            self.v.closeEvent(e)


# ======================================================================
#  The built-in manual, and the Satellite Weather Viewer V1.3 (same author) packed for the Satellite tab.
#  Its readable source is in the Satellite Weather Viewer package; here it is compressed to save space.
# ======================================================================
MANUAL_HTML = '<html><head><meta charset=\'utf-8\'><title>WeatherScope V2.6 - Stand-alone edition - User manual</title><style>body{font-family:Arial,sans-serif;font-size:10.5pt;}h1{color:#1f3c6e;font-size:15pt;margin-top:16px}h2{color:#2c5a96;font-size:12.5pt}table{border-collapse:collapse;margin:6px 0}td,th{border:1px solid #999;padding:3px 6px;vertical-align:top}th{background:#dce6f2}.note{background:#fff6d5;padding:6px;border:1px solid #e0c060}pre{background:#f0f0f0;padding:6px;white-space:pre-wrap}</style></head><body><h1 style=\'font-size:22pt;color:#10284e\'>WeatherScope V2.6 221226</h1><h2>Stand-alone edition - User manual (BETA)</h2><p><i>Andrew Thornett - astronomy.me.uk &nbsp;|&nbsp; Version 2.6 - 22 December 2026 (221226)</i></p><p class=\'note\'><b>BETA software.</b> WeatherScope is amateur-produced software and is kept permanently in BETA. It is provided as it is, with no guarantees of any kind - no guarantee that it works correctly, that its results are right, or that it is secure. The author accepts no liability for any loss or damage, however caused, arising from its use. Use it entirely at your own risk. The forecasting tools are for interest and education only and must not be used for any decision that affects safety. Please report any problems via astronomy.me.uk so that they can be fixed.</p><p><b>Contents</b></p><ol><li><a href=\'#s1\'>Introduction</a></li><li><a href=\'#s2\'>What is in the ZIP file</a></li><li><a href=\'#s3\'>What you need</a></li><li><a href=\'#s4\'>Starting the stand-alone edition</a></li><li><a href=\'#s5\'>The data files</a></li><li><a href=\'#s6\'>Tab 1 - Data and checks</a></li><li><a href=\'#s7\'>Tab 2 - Analysis</a></li><li><a href=\'#s8\'>Tab 3 - Chart builder (overlays)</a></li><li><a href=\'#s9\'>Tab 4 - Downloads</a></li><li><a href=\'#s10\'>Tab 5 - Satellite images</a></li><li><a href=\'#s11\'>Tab 6 - Reports, paper and presentation</a></li><li><a href=\'#s12\'>The forecasting tools and what they are worth</a></li><li><a href=\'#s13\'>Methods</a></li><li><a href=\'#s14\'>Points to confirm with the observers</a></li><li><a href=\'#s15\'>Troubleshooting</a></li><li><a href=\'#s16\'>Development history and acknowledgements</a></li><li><a href=\'#s17\'>Licence and disclaimer</a></li><li><a href=\'#s18\'>Version history</a></li><li><a href=\'#s19\'>Index</a></li></ol><h1><a name=\'s1\'></a>1. Introduction</h1><p>WeatherScope turns the daily records of a home weather station into summaries, records, charts, statistics, simple forecasts and draft documents. It was written for a home weather station whose observations are kept as one Excel workbook a month, and it reads those workbooks exactly as they are: nothing in them is ever changed.</p><p>In one window it will:</p><ul><li>read every monthly workbook in a folder and join them into one continuous daily record;</li><li>check every reading and list anything doubtful for the observers to confirm or correct;</li><li>produce monthly, seasonal and annual summaries, records, top tens and \'on this day\';</li><li>draw 43 different analyses, each with a key, a few plain sentences and a table that can be saved;</li><li>lay any elements over one another on one chart (Chart builder);</li><li>compare the station with an independent reference record and a Met Office station;</li><li>apply statistical tests, trend analysis and several simple forecasting methods, each scored against the station\'s own record;</li><li>download and display weather-satellite images (the Satellite Weather Viewer, built in);</li><li>show cosmic-ray neutron-monitor data beside the station\'s pressure, and correct a muon detector\'s counts for pressure;</li><li>write a draft report, a draft paper and a draft presentation.</li></ul><p>It comes in three editions in one ZIP file, all giving the same results: the <b>stand-alone edition</b> (ordinary Python, no GNU Radio needed), the <b>GNU Radio edition</b> (the whole program as one block in a GNU Radio Companion flowgraph) and the <b>GNU Radio small blocks edition</b> (the work split into 30 single-job blocks joined by bold stream lines, for seeing how it works). This is the manual for the <b>stand-alone edition</b>.</p><p class=\'note\'><b>Note:</b> WeatherScope is amateur-produced software and is kept permanently in BETA. It is provided as it is, with no guarantees of any kind - no guarantee that it works correctly, that its results are right, or that it is secure. The author accepts no liability for any loss or damage, however caused, arising from its use. Use it entirely at your own risk. The forecasting tools are for interest and education only and must not be used for any decision that affects safety. Please report any problems via astronomy.me.uk so that they can be fixed.</p><h1><a name=\'s2\'></a>2. What is in the ZIP file</h1><table width=\'100%\'><tr><th>Folder / file</th><th>Contents</th></tr><tr><td>WeatherScope_V2.6_GRC</td><td>WeatherScope_V2.6_221226.grc - GNU Radio edition, and its manual</td></tr><tr><td>WeatherScope_V2.6_GRC_small_blocks</td><td>WeatherScope_V2.6_221226_small_blocks.grc - small blocks edition, and its manual</td></tr><tr><td>WeatherScope_V2.6_Standalone</td><td>WeatherScope_V2.6_221226.py with Install, Run, Make-offline-archive and Build-EXE batch files, and its manual</td></tr><tr><td>Manuals</td><td>The three Word manuals and web-page (HTML) copies. Each manual is also built into its program (Manual tab).</td></tr><tr><td>README, LICENSE, THIRD_PARTY_LICENCES, CHANGELOG</td><td>Quick start, the GNU AGPL-3.0 licence, the libraries used and the version history</td></tr></table><h1><a name=\'s3\'></a>3. What you need</h1><p>Windows 10 or 11 (it also runs on Linux and macOS). Python 3.8 or newer with numpy, pandas, SciPy, Matplotlib and PyQt5 - all of these come with radioconda (GNU Radio 3.10 for Windows). Four small extra packages are used when present:</p><table width=\'100%\'><tr><th>Package</th><th>Needed for</th></tr><tr><td>xlrd</td><td>reading old-format Excel .xls workbooks - <b>needed for .xls files</b></td></tr><tr><td>python-docx</td><td>Word reports and the draft paper (otherwise a web page is made, which Word can open)</td></tr><tr><td>python-pptx</td><td>PowerPoint presentations (otherwise a web-page slide set is made)</td></tr><tr><td>openpyxl, pillow</td><td>saving Excel files; the Satellite tab</td></tr></table><p>The quickest way to add them is the <b>Install missing packages</b> button on the Data tab (it needs the internet once).</p><h1><a name=\'s4\'></a>4. Starting the stand-alone edition</h1><ol><li>Unzip the package anywhere, for example D:\\WeatherScope by A Thornett.</li><li>First time only: double-click <b>Install_WeatherScope.bat</b> in the Standalone folder. It finds Python (radioconda first, then ordinary Python) and installs the packages listed above. If no Python is found it tells you where to get it (python.org - tick \'Add Python to PATH\').</li><li>Double-click <b>Run_WeatherScope_V2.6_221226.bat</b>. A folder of data dragged onto this file opens straight away.</li><li>On the Data tab press Browse, choose the folder holding the monthly files, and the program loads them. The folder is remembered.</li></ol><h2>No internet on the computer?</h2><p>On a computer that has the internet, double-click <b>Make_offline_install_archive.bat</b>. It downloads every package into a folder called offline_packages. Copy the whole Standalone folder to the other computer and run <b>Install_WeatherScope.bat</b> there: it installs from that folder when it is present. Only the Downloads and Satellite tabs then need the internet.</p><h2>A single program file</h2><p>Build_EXE.bat makes WeatherScope.exe with PyInstaller for computers with no Python at all.</p><h2>Without the window</h2><pre>python WeatherScope_V2.6_221226.py "D:\\Weather Data" --report "Full station report" --format docx --out D:\\WeatherScope_Output</pre><p>makes a document and exits - useful with Windows Task Scheduler for an automatic report each month.</p><h1><a name=\'s5\'></a>5. The data files</h1><p>WeatherScope reads every .xls, .xlsx and .csv file in the folder you choose. It recognises the monthly register layout automatically:</p><table width=\'100%\'><tr><th>Part of the sheet</th><th>How it is read</th></tr><tr><td>File name, e.g. 2024_Sept_1.xls</td><td>gives the year and month (cell A1, e.g. \'09.24\', is used if the name does not)</td></tr><tr><td>Row 1</td><td>headings: Max. T., Min. T., Dry T., Wet T., Hum., Press., Wind D., Wind St., C. am, Cl. Ty., Rain, Snow, Soil Temps. (50 cm and 100 cm), GrassM</td></tr><tr><td>Column A, rows 2 to 32</td><td>day of the month. A mistyped day number is corrected from its row and listed</td></tr><tr><td>\'-\', \'away\', blank</td><td>no reading. \'tr\' is a trace (0). A slip such as \'9..05\' is read as 9.05 and listed. Other text is left out and listed</td></tr><tr><td>Solar Energy and UV Dose tables</td><td>hour-by-hour tables lower on some sheets are read when filled in</td></tr><tr><td>Summary rows and side tables</td><td>the averages, totals, \'Other data\', wind and cloud counts kept on the sheet are <b>not</b> used: WeatherScope works everything out again from the daily rows</td></tr></table><h2>Other layouts</h2><p>Any other table with one heading row and a date column is also read (for example an export from Cumulus, WeatherLink, Ecowitt or WeeWX). Headings are matched by name (max, min, rain, press, hum, wind, gust, dew, solar, UV ...). Readings more often than daily are combined into days. Units in °F, inches, inHg, mph, knots or m/s are converted when the heading says so.</p><h2>Adding years</h2><p>Put more monthly files in the same folder and press Load: records, averages and trends all update. The longer the record, the more the averages, the drought index, the trend tests and the forecasting tools are worth.</p><h1><a name=\'s6\'></a>6. Tab 1 - Data and checks</h1><p><img src=\'data:image/jpeg;base64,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/wAco+za9/z/AGnf+Ar/APxytWigDK+za9/z/ad/4Cv/APHKPs2vf8/2nf8AgK//AMcrVooAyvs2vf8AP9p3/gK//wAco+za9/z/AGnf+Ar/APxytWigDK+za9/z/ad/4Cv/APHKPs2vf8/2nf8AgK//AMcrVooAyvs2vf8AP9p3/gK//wAco+za9/z/AGnf+Ar/APxytWigDK+za9/z/ad/4Cv/APHKPs2vf8/2nf8AgK//AMcrVooAyvs2vf8AP9p3/gK//wAco+za9/z/AGnf+Ar/APxytWigDK+za9/z/ad/4Cv/APHKPs2vf8/2nf8AgK//AMcrVooAyvs2vf8AP9p3/gK//wAco+za9/z/AGnf+Ar/APxytWigDK+za9/z/ad/4Cv/APHKPs2vf8/2nf8AgK//AMcrVooAyvs2vf8AP9p3/gK//wAco+za9/z/AGnf+Ar/APxytWigDK+za9/z/ad/4Cv/APHKPs2vf8/2nf8AgK//AMcrVooAyvs2vf8AP9p3/gK//wAco+za9/z/AGnf+Ar/APxytWigDK+za9/z/ad/4Cv/APHKPs2vf8/2nf8AgK//AMcrVooAyvs2vf8AP9p3/gK//wAco+za9/z/AGnf+Ar/APxytWigDK+za9/z/ad/4Cv/APHKPs2vf8/2nf8AgK//AMcrVooAyvs2vf8AP9p3/gK//wAco+za9/z/AGnf+Ar/APxytWigDK+za9/z/ad/4Cv/APHKPs2vf8/2nf8AgK//AMcrVooAyvs2vf8AP9p3/gK//wAco+za9/z/AGnf+Ar/APxytWigDK+za9/z/ad/4Cv/APHKPs2vf8/2nf8AgK//AMcrVooAyvs2vf8AP9p3/gK//wAco+za9/z/AGnf+Ar/APxytWigDK+za9/z/ad/4Cv/APHKPs2vf8/2nf8AgK//AMcrVooAyvs2vf8AP9p3/gK//wAco+za9/z/AGnf+Ar/APxytWigDK+za9/z/ad/4Cv/APHKPs2vf8/2nf8AgK//AMcrVooAyvs2vf8AP9p3/gK//wAco+za9/z/AGnf+Ar/APxytWigDK+za9/z/ad/4Cv/APHKPs2vf8/2nf8AgK//AMcrVooAyvs2vf8AP9p3/gK//wAco+za9/z/AGnf+Ar/APxytWigDK+za9/z/ad/4Cv/APHKPs2vf8/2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/wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAr6jq0V7pzW0Nre73ZMboGA4cHk/hViiigDgviH4I1LxdJC2mLpVpcxwtHDq7maO8sWJ+/E8ZG4Dg7GIBIGcisbUfhn4kktL6wsdW04Wdzqc1+wdZI3nEqMCsjJg/KxDAAgMMg4r1aigDyfS/hRq2n2lpZvqthMiQaR59yYmEzS2Xlhsf7LiMnk5Bx1qtH8G9QmjsrS+v9L+y6d5MUJit233sa6hBds1znhnxb7RjjMjt3xXsNFAHDT+AJZfht4g8LJfQx/2ld3F1E4i/dxiSXzAjLnlezAYyCa53UfhNrOq2l1dHV7DTNTv9QeW5WxibyY7SW3jt5oY8kHc6xK+48bwDjivW6KAPHL/AOCtxcahryQX1t9l1BL02sskku+1a4tmg2+WDtZVDcf7IAxkA10mq/DZbzxroep2F3b2Wl2qwi/09IcC5Nu/mWxXHC7XLE8c8eld/RQB47afBm+s7/S3k1K3vreGzsra4jkllh2tbOzq8YU8glgdpxgjOTnFLofwTudJ8e2mvSa9HNbRahLO9sISN1sozaQA54ETl2995xivYaKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigD//2Q==\' width=\'760\'><br><i>The Data and checks tab after loading two years of made-up example data</i></p><p>Choose the folder and press Load. The blue line summarises what was read. <b>Station</b> holds the name, observers, position, height and observation hour used in titles, reports and downloads.</p><table width=\'100%\'><tr><th>Setting</th><th>Meaning</th></tr><tr><td>Credit the maximum and the rain to the day before</td><td>At a 09:00 observation the maximum and the rain mostly belong to the previous day. Official stations \'throw them back\'. Tick this only if the sheets record them against the day of reading. Default: off (values are used as written).</td></tr><tr><td>Pressure is already reduced to sea level</td><td>Untick if the barometer readings are station-level; they are then reduced using the height.</td></tr><tr><td>Leave impossible values out</td><td>Readings that fail a physical limit, or a maximum below the minimum, are ignored in every analysis.</td></tr></table><h2>The check list</h2><table width=\'100%\'><tr><th>Check</th><th>Listed when</th></tr><tr><td>Limits</td><td>a value is outside what is physically possible (e.g. humidity above 100%, pressure outside 925-1060 hPa)</td></tr><tr><td>Consistency</td><td>maximum below minimum or below the dry bulb; dry bulb below the minimum; wet bulb above dry bulb; grass minimum well above the air minimum</td></tr><tr><td>Sudden jump</td><td>a value is far from both the day before and the day after, compared with what is usual for that element</td></tr><tr><td>Stuck value</td><td>exactly the same value for several days running</td></tr><tr><td>Humidity</td><td>the humidity written down differs by more than 15% from the value worked out from the dry and wet bulb</td></tr><tr><td>Wind</td><td>an unrecognised direction; a whole number 1-4 in a month recorded in km/h (it may be a Beaufort force)</td></tr><tr><td>Gaps and notes</td><td>days with no record, duplicated dates, \'away\', typing slips, a summary title left over from another month</td></tr></table><p>Levels: <b>error</b> (impossible), <b>check</b> (please look), <b>info</b> (note), <b>missing</b>. Select rows and press <b>Leave selected values out</b> to ignore those readings in the analysis; <b>Put all back</b> undoes it. <b>Save check list</b> writes a CSV to send to the observers. <b>Save checked data</b> writes one Excel workbook (daily values with derived columns, monthly summary, check list).</p><p class=\'note\'><b>Note:</b> A flagged reading is not necessarily wrong. A deep depression really can drop the barometer 30 hPa in a day. The list is for the observers to judge.</p><h1><a name=\'s7\'></a>7. Tab 2 - Analysis</h1><p><img src=\'data:image/jpeg;base64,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wNAHyb+1j4e8deLvEWoaT4BbXJ9as/DlteWVppd7JA25tQ2SuFVlDHywRzngcVQ+E/ww8cX9zokxt/Hvg7WtL8NFrnU9WvJpIJ9WE8ZXMTysssZQSBlwBg9jg12fx7tPE8PxZtL3StE8W3On3umWVlcXfh2GZpFjTURLOheIhkJiz3Gc4rD8RnSrCz0/UPAvh742rq1tqllOftS6pJG0C3CNOGWRyrAxhxtI5zigD6E+G3iq48bfCnRPFF5bR211eQZniiJKLIrFH25527lJGe2K6qvP/ghpuo6T8AvDljq1hcWF4sMjyW1ymySPdK7gMvY4Ycdq9AoAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAztc/5AUv+8n/AKGtQVPrn/ICl/3k/wDQ1qCgB2lf8ha+/wB2L/2ar9h/yEL/AP66J/6AKoaV/wAha+/3Yv8A2ar9h/yEL/8A66J/6AKAL9FFFABXkHi344L4V13xro8nh8z3eiQwPpqeft/tOR4o3dOnyeX50ZY8/Kc9q9frkNU+Hfg7V9U1O51OxSe91MvIZJCDJCTbLbM0PGUzGACfegCknxa8LKCLv7bCEicvcC3YwebHbm4khWTozrGGOO+0jqCKrS/GDRzdaZb2Oia3cTXt7FatA9qY5Y0lhkljm2nqrCMgfQ5xjFWJfhH4XmnlElxqZs5BKwsPPHkpNLbm2edRt3bzGzDk7QWJAyc1fvfhzod3qUWox3OoWl7D9mMVzbyrujNusiJgMpU5WaQHIOc9sUAcxb/Gi1n8HzX50e5g1JDI0UE8bJDcIl4ts7RyEfNtLqT9eMjmu00vxroOsaxDpVhPK93ItyxiMRBjFvKIpN/9352AGevJHSsq8+GfhJtGtra6a5jtrGGdFdpwu1JZ0uHLHH9+NeewzUvhXwSmieOvFHi25a3N5rdwhSO3LFIYUQKB838TEF2wAMkdcZIAsHxK8N3F1exoL0RWmoR6W9wYP3bXD3Atgg5z/rGAyQOORkc1T1f4veENFaYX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JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAH/8JBa/8+t//wCA7Uf8JBa/8+t//wCA7UyigB//AAkFr/z63/8A4DtR/wAJBa/8+t//AOA7UyigB/8AwkFr/wA+t/8A+A7Uf8JBa/8APrf/APgO1MooAf8A8JBa/wDPrf8A/gO1H/CQWv8Az63/AP4DtTKKAK+o6tFe6c1tDa3u92TG6BgOHB5P4VYoooA4Pxl8M7Txt4pj1DUNRuLW3SwNoPshCTAmUMxDEEAMm9DxnDHBFcyvwa1G2tprG01LTDbXgMUzywMZLSMahPdqbfBwGxPtOe6I3bFexUUAeT3vwde40mS2gv7KKWS31SJ5PI/1j3d1FcIW9QpiwfXPFaDfDW6uNWm1i4n02C+n1S31FzbwnCLHa+Q0ascHB5I9jivSKKAPJNE+HeoWHxC8NWzmU6Ro2jWq3z7AsN9fW8ZigdecnaryFsjqkPPy10Ov+Bb7UNU8S6tpl/bWt/qtpaWsEzR/NEIXdmUsOQGDlcjkZz1ruqKAPGYfgtqcnh270++1mzY3KX6lNkkiILmWGTblySwHlMCT13ZwOldDcfDSc+L7rWrHULS1D3097botvnyGk0+O1GB0yHj8z3z616LRQB43pHwf163me41HXbRpHuo7kqnmyDK2NxbMdznqxnVuAAAuPeun1/wTrd98NvD/AIa0zVII304Qx3PmF40uUSBosbk+ZfmKvx124PWu9ooA8o0j4QXOnaHFb3GqWk99GuiqLwQHcPsEyyPgkkjeAwHPG7nNXvA/w61Twv4qtL+8utLkt7DS30qBraFlnuFMwkEszHgtxyB3LHPOB6TRQB5fqXww1VvBEeiaTqNlFI+qX19eFleIXK3EszqGZPmynmr35244FN0D4S3Gm6n4futT1O0vxpn2UyK8JPmtDpz2hYbieSz7xnpj15r1KigDz9vAOowfDXwzoNpeWU95oM8M6C6jb7PcbAy7WA5Aw2R1wVFco/wb8UHRdL0pfEGnJb2rrMywxyRJDIL57pjGin5gyuqAMcLsyM5Ir2uigDx2z+G19qV94tuJ7ULaSXPkaJa3zNCYYzKtxNIGjJZQ0+Sp9I1yK9J8J6XqejeDrLTNY1Bb+9hVhJcKuA2WJA6DOAQM4ycZPWtmigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigD/2Q==\' width=\'760\'><br><i>The Analysis tab</i></p><p>Click an analysis in the list on the left. The graph (with its key), a few sentences and a table appear. The boxes along the top set the dates and, where an analysis uses them, the element, a second element, year, month, day, a number or a date - only the boxes that apply are shown, and changing one draws the graph again. <b>Whole record</b> resets the dates. The toolbar above the graph zooms (magnifier), pans (cross), goes back (arrows, house) and saves. <b>Save graph</b>, <b>Save table</b> and <b>Copy text</b> are under the graph.</p><h2>Overview</h2><table width=\'100%\'><tr><th>Analysis</th><th>What it shows</th><th>Uses</th></tr><tr><td>Station overview</td><td>The whole record at a glance: temperature, rainfall, pressure and cloud.</td><td>-</td></tr><tr><td>What has been recorded</td><td>How complete each element is, month by month (percentage of days with a reading).</td><td>-</td></tr></table><h2>Summaries</h2><table width=\'100%\'><tr><th>Analysis</th><th>What it shows</th><th>Uses</th></tr><tr><td>Monthly summary</td><td>The familiar station summary for every month: means, extremes, totals and day counts. The top graph shows the Element, the lower graph the Second element (rainfall to start with).</td><td>Element, Second element</td></tr><tr><td>Annual and seasonal summary</td><td>Each year and each season (winter = December to February) side by side. The left graph shows the Element, the right graph the Second element (rainfall to start with).</td><td>Element, Second element</td></tr><tr><td>One month in detail</td><td>A single month day by day, as on the monthly sheet: max and min, rain, pressure, wind and cloud.</td><td>Year, Month</td></tr></table><h2>Records</h2><table width=\'100%\'><tr><th>Analysis</th><th>What it shows</th><th>Uses</th></tr><tr><td>Records</td><td>Highest and lowest value of every element in the chosen period, with dates.</td><td>-</td></tr><tr><td>Records for each month</td><td>Highest and lowest value of the chosen element for each calendar month.</td><td>Element</td></tr><tr><td>Top ten</td><td>The highest and lowest days of the chosen element.</td><td>Element, Number</td></tr><tr><td>On this day</td><td>What was recorded on the same calendar day in every year loaded.</td><td>Month, Day</td></tr></table><h2>Temperature and seasons</h2><table width=\'100%\'><tr><th>Analysis</th><th>What it shows</th><th>Uses</th></tr><tr><td>Year on year</td><td>Each year drawn over the same January-to-December axis so years can be compared directly.</td><td>Element</td></tr><tr><td>Calendar heat map</td><td>Every day as a coloured square: months across, days down.</td><td>Element</td></tr><tr><td>Averages and anomalies</td><td>Each month against normal: warmer or cooler, wetter or drier.</td><td>Element</td></tr><tr><td>Frost, warm days and degree days</td><td>Counts of frosts and warm days each month, degree days and the growing season.</td><td>-</td></tr><tr><td>Soil and grass temperatures</td><td>Soil temperature at 50 cm and 100 cm against the air, and the grass minimum against the air minimum.</td><td>-</td></tr></table><h2>Rainfall</h2><table width=\'100%\'><tr><th>Analysis</th><th>What it shows</th><th>Uses</th></tr><tr><td>Monthly rainfall and rain days</td><td>Rain total, rain days and the wettest day for every month, against normal.</td><td>-</td></tr><tr><td>Cumulative rainfall</td><td>Running total through each year - shows at a glance when a year ran wet or dry.</td><td>-</td></tr><tr><td>Wet and dry spells</td><td>Runs of rain days and of dry days: the longest, and how common each length is.</td><td>-</td></tr><tr><td>Daily rainfall and heavy falls</td><td>How daily rainfall is distributed, heavy-fall days and (with 8+ years) return periods.</td><td>-</td></tr><tr><td>Drought index (SPI)</td><td>Standardised Precipitation Index over 1, 3, 6 or 12 months: below -1 is dry, above +1 is wet.</td><td>Number</td></tr><tr><td>Rain and wind direction</td><td>Which wind directions bring the rain (the &#x27;Relationship between Wind Direction &amp; Rainfall&#x27; table on the sheets).</td><td>-</td></tr></table><h2>Pressure and wind</h2><table width=\'100%\'><tr><th>Analysis</th><th>What it shows</th><th>Uses</th></tr><tr><td>Pressure record and events</td><td>The barometer through the record with deep lows, very high pressure and rapid changes marked.</td><td>-</td></tr><tr><td>Pressure against rain, wind and cloud</td><td>Does the weather follow the barometer? Rain, wind and cloud for each band of pressure and for falling and rising glass.</td><td>-</td></tr><tr><td>Wind rose</td><td>How often the wind came from each direction, split by Beaufort force.</td><td>-</td></tr><tr><td>Wind strength through the record</td><td>Monthly mean wind force, the windiest days and the change of units.</td><td>-</td></tr></table><h2>Sky and sun</h2><table width=\'100%\'><tr><th>Analysis</th><th>What it shows</th><th>Uses</th></tr><tr><td>Cloud amount and cloud types</td><td>Cloud cover in oktas, how it varies through the year, and how often each cloud type was logged.</td><td>-</td></tr><tr><td>Solar energy and UV</td><td>The hour-by-hour solar energy and UV dose tables kept on some monthly sheets.</td><td>-</td></tr><tr><td>Humidity check (wet and dry bulb)</td><td>The humidity written down against the humidity worked out from the dry and wet bulb readings.</td><td>-</td></tr></table><h2>Statistics</h2><table width=\'100%\'><tr><th>Analysis</th><th>What it shows</th><th>Uses</th></tr><tr><td>Descriptive statistics</td><td>Mean, spread, percentiles and shape for every element, with box plots by month for the chosen one.</td><td>Element</td></tr><tr><td>Distribution</td><td>Histogram with a fitted normal curve, and a normal probability plot.</td><td>Element</td></tr><tr><td>Correlation matrix</td><td>How strongly each element goes with each other one (Spearman rank correlation of daily values).</td><td>-</td></tr><tr><td>Scatter and regression</td><td>One element against another, with the best straight line and its uncertainty.</td><td>Element, Second element</td></tr><tr><td>Compare years</td><td>Is one year really different from the others? Tests on the daily values of the chosen element.</td><td>Element</td></tr><tr><td>Trend</td><td>Is the chosen element changing over the years? Trend of the monthly values with the seasons removed.</td><td>Element</td></tr><tr><td>Cycles and lags</td><td>Repeating cycles in the chosen element (spectrum) and which of two elements leads the other (lag correlation).</td><td>Element, Second element</td></tr></table><h2>Forecasting tools</h2><table width=\'100%\'><tr><th>Analysis</th><th>What it shows</th><th>Uses</th></tr><tr><td>Zambretti barometer forecast</td><td>The classic barometer-only forecast for the chosen day, and how well it has done against this station&#x27;s rain gauge.</td><td>Date</td></tr><tr><td>Rain chances (wet and dry day chains)</td><td>The chance of rain tomorrow given whether it rained today, season by season.</td><td>-</td></tr><tr><td>Analogue forecast (days like this one)</td><td>Finds the past days most like the chosen day and shows what happened next at this station.</td><td>Date, Number</td></tr><tr><td>Tomorrow&#x27;s minimum and maximum (regression)</td><td>An equation fitted to the station&#x27;s own record that estimates the next day&#x27;s minimum and maximum from today&#x27;s readings.</td><td>-</td></tr><tr><td>On-line 7-day forecast</td><td>A seven-day model forecast for the station&#x27;s location (press &#x27;Download 7-day forecast&#x27; on the Downloads tab first).</td><td>-</td></tr></table><h2>Comparison with official data</h2><table width=\'100%\'><tr><th>Analysis</th><th>What it shows</th><th>Uses</th></tr><tr><td>Station against reference (ERA5)</td><td>The station&#x27;s readings beside the ERA5 reanalysis for the same place and days: bias, scatter and drift.</td><td>Element</td></tr><tr><td>Station against a Met Office station</td><td>Monthly means and totals beside a Met Office long-running station (historic station data).</td><td>-</td></tr></table><h2>Cosmic rays and other series</h2><table width=\'100%\'><tr><th>Analysis</th><th>What it shows</th><th>Uses</th></tr><tr><td>Neutron monitor</td><td>Cosmic-ray neutron counts from a ground-level neutron monitor beside the station&#x27;s pressure.</td><td>-</td></tr><tr><td>Other series against pressure (e.g. muon detector)</td><td>Any daily series you load (such as a PicoMuon count rate) against the station&#x27;s pressure, with the barometric correction.</td><td>-</td></tr></table><h1><a name=\'s8\'></a>8. Tab 3 - Chart builder (overlays)</h1><p><img src=\'data:image/jpeg;base64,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f/wkFr/z63//AIDtR/wkFr/z63//AIDtTKKAH/8ACQWv/Prf/wDgO1H/AAkFr/z63/8A4DtTKKAH/wDCQWv/AD63/wD4DtR/wkFr/wA+t/8A+A7UyigB/wDwkFr/AM+t/wD+A7Uf8JBa/wDPrf8A/gO1MooAf/wkFr/z63//AIDtR/wkFr/z63//AIDtTKKAH/8ACQWv/Prf/wDgO1H/AAkFr/z63/8A4DtTKKAH/wDCQWv/AD63/wD4DtR/wkFr/wA+t/8A+A7UyigB/wDwkFr/AM+t/wD+A7Uf8JBa/wDPrf8A/gO1MooAf/wkFr/z63//AIDtR/wkFr/z63//AIDtTKKAH/8ACQWv/Prf/wDgO1H/AAkFr/z63/8A4DtTKKAH/wDCQWv/AD63/wD4DtR/wkFr/wA+t/8A+A7UyigB/wDwkFr/AM+t/wD+A7Uf8JBa/wDPrf8A/gO1MooAf/wkFr/z63//AIDtR/wkFr/z63//AIDtTKKAH/8ACQWv/Prf/wDgO1H/AAkFr/z63/8A4DtTKKAH/wDCQWv/AD63/wD4DtR/wkFr/wA+t/8A+A7UyigB/wDwkFr/AM+t/wD+A7Uf8JBa/wDPrf8A/gO1MooAf/wkFr/z63//AIDtR/wkFr/z63//AIDtTKKAH/8ACQWv/Prf/wDgO1H/AAkFr/z63/8A4DtTKKAH/wDCQWv/AD63/wD4DtR/wkFr/wA+t/8A+A7UyigB/wDwkFr/AM+t/wD+A7Uf8JBa/wDPrf8A/gO1MooAf/wkFr/z63//AIDtR/wkFr/z63//AIDtTKKAH/8ACQWv/Prf/wDgO1H/AAkFr/z63/8A4DtTKKAH/wDCQWv/AD63/wD4DtR/wkFr/wA+t/8A+A7UyigB/wDwkFr/AM+t/wD+A7Uf8JBa/wDPrf8A/gO1MooAf/wkFr/z63//AIDtR/wkFr/z63//AIDtTKKAH/8ACQWv/Prf/wDgO1H/AAkFr/z63/8A4DtTKKAH/wDCQWv/AD63/wD4DtR/wkFr/wA+t/8A+A7UyigB/wDwkFr/AM+t/wD+A7Uf8JBa/wDPrf8A/gO1MooAf/wkFr/z63//AIDtR/wkFr/z63//AIDtTKKAH/8ACQWv/Prf/wDgO1H/AAkFr/z63/8A4DtTKKAH/wDCQWv/AD63/wD4DtR/wkFr/wA+t/8A+A7UyigB/wDwkFr/AM+t/wD+A7Uf8JBa/wDPrf8A/gO1MooAf/wkFr/z63//AIDtR/wkFr/z63//AIDtTKKAH/8ACQWv/Prf/wDgO1H/AAkFr/z63/8A4DtTKKAH/wDCQWv/AD63/wD4DtR/wkFr/wA+t/8A+A7UyigB/wDwkFr/AM+t/wD+A7Uf8JBa/wDPrf8A/gO1MooAf/wkFr/z63//AIDtR/wkFr/z63//AIDtTKKAH/8ACQWv/Prf/wDgO1H/AAkFr/z63/8A4DtTKKAH/wDCQWv/AD63/wD4DtR/wkFr/wA+t/8A+A7UyigB/wDwkFr/AM+t/wD+A7Uf8JBa/wDPrf8A/gO1MooAf/wkFr/z63//AIDtR/wkFr/z63//AIDtTKKAH/8ACQWv/Prf/wDgO1H/AAkFr/z63/8A4DtTKKAH/wDCQWv/AD63/wD4DtR/wkFr/wA+t/8A+A7UyigB/wDwkFr/AM+t/wD+A7Uf8JBa/wDPrf8A/gO1MooAf/wkFr/z63//AIDtR/wkFr/z63//AIDtTKKAH/8ACQWv/Prf/wDgO1H/AAkFr/z63/8A4DtTKKAH/wDCQWv/AD63/wD4DtR/wkFr/wA+t/8A+A7UyigB/wDwkFr/AM+t/wD+A7Uf8JBa/wDPrf8A/gO1MooAr6jq0V7pzW0Nre73ZMboGA4cHk/hViiigDg/GXwztPG3imPUNQ1G4tbdLA2g+yEJMCZQzEMQQAyb0PGcMcEVzK/BrUba2msbTUtMNteAxTPLAxktIxqE92pt8HAbE+057ojdsV7FRQB5Pe/B17jSZLaC/sopZLfVInk8j/WPd3UVwhb1CmLB9c8VoN8Nbq41abWLifTYL6fVLfUXNvCcIsdr5DRqxwcHkj2OK9IooA8k0T4d6hYfELw1bOZTpGjaNarfPsCw319bxmKB15ydqvIWyOqQ8/LXQ6/4FvtQ1TxLq2mX9ta3+q2lpawTNH80Qhd2ZSw5AYOVyORnPWu6ooA8Zh+C2pyeHbvT77WbNjcpfqU2SSIguZYZNuXJLAeUwJPXdnA6V0Nx8NJz4vutasdQtLUPfT3tui2+fIaTT47UYHTIePzPfPrXotFAHjekfB/XreZ7jUddtGke6juSqebIMrY3Fsx3OerGdW4AAC4966fX/BOt33w28P8AhrTNUgjfThDHc+YXjS5RIGixuT5l+Yq/HXbg9a72igDyjSPhBc6docVvcapaT30a6KovBAdw+wTLI+CSSN4DAc8buc1e8D/DrVPC/iq0v7y60uS3sNLfSoGtoWWe4UzCQSzMeC3HIHcsc84HpNFAHl+pfDDVW8ER6JpOo2UUj6pfX14WV4hcrcSzOoZk+bKeavfnbjgU3QPhLcabqfh+61PU7S/GmfZTIrwk+a0OnPaFhuJ5LPvGemPXmvUqKAPP28A6jB8NfDOg2l5ZT3mgzwzoLqNvs9xsDLtYDkDDZHXBUVyj/BvxQdF0vSl8QaclvauszLDHJEkMgvnumMaKfmDK6oAxwuzIzkiva6KAPHbP4bX2pX3i24ntQtpJc+RolrfM0JhjMq3E0gaMllDT5Kn0jXIr0nwnpep6N4OstM1jUFv72FWElwq4DZYkDoM4BAzjJxk9a2aKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKAP/Z\' width=\'760\'><br><i>The Chart builder with four elements on three scales</i></p><p>Tick any elements and press Draw to lay them on one chart. Elements with the same unit share a scale; each different unit gets its own scale (left, right, far right), and the key names every line.</p><table width=\'100%\'><tr><th>Control</th><th>Effect</th></tr><tr><td>Each point is</td><td>Daily, weekly, monthly or yearly values (totals for rain, snow and degree days; means for the rest)</td></tr><tr><td>Drawn as</td><td>Line, bars, points or steps</td></tr><tr><td>Running mean</td><td>Smooths over that many points (0 = off)</td></tr><tr><td>Values</td><td>As measured; Difference from average; or Standard score - which puts unlike things (pressure, neutrons, rain) on one comparable scale</td></tr><tr><td>Lay the years over each other</td><td>Every year on the same January-to-December axis</td></tr><tr><td>Keep what is drawn and add to it</td><td>The next Draw is laid over the present chart instead of replacing it - e.g. daily values, then the monthly means on top</td></tr><tr><td>Save data</td><td>The charted columns as a CSV file</td></tr></table><p>Downloaded series (reference weather, neutron monitor, a loaded file) appear in the list in purple once they exist. On the Analysis tab, <b>Add this graph to the Chart builder</b> carries the chosen element(s) across.</p><h1><a name=\'s9\'></a>9. Tab 4 - Downloads</h1><p>All optional. Only the station\'s latitude, longitude and dates are sent. Whatever is downloaded is saved in the .weatherscope folder in your home folder and loaded again next time, so everything keeps working off-line.</p><table width=\'100%\'><tr><th>Button</th><th>What it gets</th><th>Used by</th></tr><tr><td>Download reference weather</td><td>ERA5 reanalysis for the station\'s position from Open-Meteo: daily max, min, mean, rain, wind and sun, the pressure, humidity and cloud at the observation hour, and (optionally) 1991-2020 for long-term normals</td><td>Station against reference; Averages and anomalies; Drought index; Cumulative rainfall; Chart builder</td></tr><tr><td>Download 7-day forecast</td><td>A model forecast for the position from Open-Meteo</td><td>On-line 7-day forecast</td></tr><tr><td>Neutron monitor</td><td>Pressure-corrected counts from the Neutron Monitor Database (NMDB) for Oulu or another station; or load a file saved from nmdb.eu</td><td>Neutron monitor; Chart builder</td></tr><tr><td>Met Office station</td><td>The monthly \'historic station data\' file of a long-running Met Office station (Sutton Bonington, for example); or load one</td><td>Station against a Met Office station</td></tr><tr><td>Load another series</td><td>Any file with a date in the first column and a number in another, e.g. a PicoMuon count rate</td><td>Other series against pressure; Chart builder</td></tr></table><p class=\'note\'><b>Note:</b> ERA5 is a computer reconstruction of the weather on a grid about 25 km across, not a thermometer in a screen. A steady difference from the station is normal. A difference that drifts, or changes with the seasons, is worth investigating.</p><h1><a name=\'s10\'></a>10. Tab 5 - Satellite images</h1><p>The complete Satellite Weather Viewer V1.3 (same author) opens here the first time the tab is chosen, centred on the station. It downloads weather-satellite images from NASA GIBS, EUMETSAT (Meteosat) and NOAA (GOES): choice of satellite and product, area, size, date and time, animation loops, enhancement, colour palettes with a colour key, coastlines and a marker for the station, saving of images and animated GIFs, and an off-line archive. Press <b>Help / Manual</b> on that tab for its own full manual.</p><p><b>New in V1.4:</b> the built-in viewer is now the Satellite Weather Viewer V1.3. The button Info - what this satellite / layer shows (and Info - what this GOES product shows on the NOAA GOES page) opens the illustrated Satellite &amp; Product Guide in the web browser at the entry for the chosen satellite and product: what the satellite is, what kind of data the product gives, how to read its colours, an explained example image, and links to the agency information pages. The guide is the file Satellite_Guide_V1.3_081226.html in the Manuals folder; if it cannot be found, a text-only guide is written into the image archive and opened instead. The colour key under each image and the Blue/Red balance slider are kept. The layer list has been brought up to date (NOAA-21 first, ended Terra and Suomi-NPP layers removed, 30-minute IMERG rain rate added) and several colour-key faults fixed.</p><p>For the UK choose source \'EUMETSAT EUMETView\' and layer \'Meteosat-12 GeoColour\' or an infrared layer, region \'UK &amp; Ireland\', and press Fetch. It needs the internet and the pillow package.</p><h1><a name=\'s11\'></a>11. Tab 6 - Reports, paper and presentation</h1><table width=\'100%\'><tr><th>Document</th><th>Contents</th></tr><tr><td>Monthly report</td><td>The chosen month day by day, its summary, rain by wind direction, wind rose, cloud and records</td></tr><tr><td>Annual report</td><td>The chosen year: overview, monthly summary, anomalies, rainfall, spells, frosts, pressure, wind, cloud, records</td></tr><tr><td>Full station report</td><td>Every analysis that needs no input, for the whole record</td></tr><tr><td>Draft paper</td><td>A structured draft - Abstract, Introduction, Site and instruments, Data and quality control, Methods, Results with numbered figures, Discussion, Conclusions, Acknowledgements, References. Numbers and methods are filled in; text in [square brackets] is for the observers to write</td></tr><tr><td>Draft presentation</td><td>A title slide, \'the record in brief\', one slide per key analysis (graph and up to three points), \'points to take away\' and a closing slide</td></tr><tr><td>Monthly summary as plain text</td><td>A fixed-width table of the month in the \'NOAA report\' layout used by Cumulus, WeeWX and WeatherLink</td></tr></table><p>Formats: Word (.docx) for reports and the paper, PowerPoint (.pptx) for the presentation, or a web page (HTML) for any of them, which needs no extra packages and opens in any browser and in Word. Documents are saved in the folder shown (by default D:\\WeatherScope_Output when there is a D: drive, otherwise Documents\\WeatherScope_Output) with the date in the name, and opened when ready.</p><p class=\'note\'><b>Note:</b> Every document is a DRAFT. The numbers and graphs come straight from the data; the wording is a starting point to check and rewrite. Check every reference against the original before submitting a paper.</p><h1><a name=\'s12\'></a>12. The forecasting tools and what they are worth</h1><p>These are honest, simple tools built only from the station\'s own readings. Each one is scored against what actually happened, and against two yardsticks that any useful forecast must beat: <b>persistence</b> (tomorrow will be like today) and <b>climatology</b> (the average for the time of year).</p><table width=\'100%\'><tr><th>Tool</th><th>How it works</th><th>Limits</th></tr><tr><td>Zambretti barometer forecast</td><td>The simplified form of Negretti &amp; Zambra\'s 1915 forecaster: sea-level pressure and whether it is falling, steady or rising give one of 32 phrases (Z = 127 - 0.12 P falling; 144 - 0.13 P steady; 185 - 0.16 P rising)</td><td>Uses the change since yesterday\'s reading, not the 3-hour tendency the instrument assumed; no wind or season correction. A curiosity</td></tr><tr><td>Rain chances</td><td>A two-state Markov chain: the chance of rain tomorrow given rain or no rain today, by season</td><td>Says nothing about how much rain</td></tr><tr><td>Analogue forecast</td><td>Finds the past days most like the chosen day - same time of year, similar pressure, pressure change, temperature for the season, humidity, cloud, wind direction and rain - and reports what followed them</td><td>Improves as years are added; with two years there are few close matches</td></tr><tr><td>Tomorrow\'s minimum and maximum</td><td>A least-squares equation from today\'s readings, tested by 5-fold cross-validation</td><td>Typical error about 2 °C</td></tr><tr><td>On-line 7-day forecast</td><td>A real numerical forecast for the position (Open-Meteo), shown beside the station\'s averages</td><td>Needs the internet</td></tr></table><p class=\'note\'><b>Note:</b> On the two-year record used while developing WeatherScope, the simple Zambretti wet-or-dry call was right less often than simply saying the same as today, and the analogue method gave only a modest gain over climatology. The forecasting analyses show the scores for your own record. None of these replaces a professional forecast.</p><h1><a name=\'s13\'></a>13. Methods</h1><table width=\'100%\'><tr><th>Quantity</th><th>Method</th></tr><tr><td>Mean temperature</td><td>(maximum + minimum) / 2</td></tr><tr><td>Rain day / wet day</td><td>0.2 mm or more / 1.0 mm or more (changeable in the small-blocks Conventions block)</td></tr><tr><td>Air frost / ground frost</td><td>minimum below 0 °C / grass minimum below 0 °C</td></tr><tr><td>Dew point and vapour pressure</td><td>Magnus formula, WMO-No. 8: e<sub>s</sub> = 6.112 exp(17.62 T / (243.12 + T)) hPa</td></tr><tr><td>Humidity from wet bulb</td><td>psychrometer formula for a naturally ventilated screen: e = e<sub>s</sub>(T<sub>w</sub>) - A P (T - T<sub>w</sub>), A = 0.000799 (0.000720 when the wet bulb is frozen)</td></tr><tr><td>Sea-level pressure</td><td>hypsometric reduction with the station height and dry-bulb temperature (only if the readings are station-level)</td></tr><tr><td>Beaufort force and km/h</td><td>km/h readings are placed in the matching Beaufort force (WMO scale) so the whole record can be compared; a force is shown as the middle speed of its band where a speed is needed</td></tr><tr><td>Degree days</td><td>heating: 15.5 - mean; cooling: mean - 22; growing: mean - 5.5 (°C, negative values counted as zero)</td></tr><tr><td>Growing season</td><td>first 5 consecutive days with mean above 5 °C to the first 5 below 5 °C after 1 July</td></tr><tr><td>Normals and anomalies</td><td>the station\'s own average for each calendar month, or the 1991-2020 mean of the reference when the record is shorter than 5 years and a reference has been downloaded</td></tr><tr><td>Drought index</td><td>Standardised Precipitation Index (McKee et al. 1993): gamma distribution fitted to 1, 3, 6 or 12-month totals. Provisional (all months pooled) with fewer than 10 years unless a reference is downloaded</td></tr><tr><td>Trend</td><td>monthly values with the mean seasonal cycle removed; least squares with the uncertainty widened for month-to-month persistence; Theil-Sen slope; Mann-Kendall test</td></tr><tr><td>Step change</td><td>Pettitt (1979) test</td></tr><tr><td>Comparing groups of days</td><td>Welch t-test, Mann-Whitney U, Kolmogorov-Smirnov, Cohen\'s d</td></tr><tr><td>Relationships</td><td>Spearman rank correlation; least-squares regression; lagged correlation after removing a 31-day running mean</td></tr><tr><td>Cycles</td><td>Fourier spectrum of the daily series (gaps filled with the mean, Hann window)</td></tr><tr><td>Return periods</td><td>Gumbel distribution fitted to yearly maxima (8 or more years)</td></tr><tr><td>Forecast scores</td><td>percentage correct, Heidke skill score, Brier score and skill, mean absolute error</td></tr><tr><td>Barometric coefficient</td><td>slope of log(count rate) against pressure, in % per hPa</td></tr></table><p>Short records: every analysis states when a result depends on too few years. Two years describe those two years; they do not define the climate or its trend.</p><h2>Reading tables, checks and fair tests (from V2.1)</h2><p><b>Dates.</b> In a general table, dates written year first (2024-03-05, 2024/03/05) are read year-month-day; all other dates are read day-month-year, the British order; Excel day numbers are converted. Rows whose date cannot be read are left out and counted on the check list.</p><p><b>Units.</b> The heading decides the unit: °F becomes °C, inches of rain become mm, inches of snow become cm, inHg becomes hPa, and mph, knots and m/s become km/h. A wind column with a speed unit is always a speed; one headed Beaufort or force is always a force. Only when no unit is given does the program decide month by month (whole numbers up to 12 are taken as Beaufort force) - check the note it adds.</p><p><b>Readings more often than daily.</b> The day\'s maximum is the highest of the maxima, the minimum and the grass minimum the lowest; snow, sun and solar energy are added up. Rain is treated in one of three ways, worked out from the readings and noted on the check list: the rain since the reading before (added up), a running total that goes back to 0 each day (the day\'s highest value), or a running total that keeps rising (its rises added up). To fix the choice, put "rain_mode": "interval", "daily_cumulative" or "cumulative" in the settings file.</p><p><b>Complete months.</b> A monthly total (rain, snow, sunshine, degree days) is used for normals, the drought index and trends only when every day of the month has a reading; a monthly mean needs at least 20 days. The summaries show the days with rain data, so a part-month can be seen at once.</p><p><b>Left-out values.</b> When a reading is left out by the checks, anything worked out from it is left out too (the Beaufort force made from a km/h speed, the humidity from the wet and dry bulb).</p><p><b>Fair forecast scores.</b> In the analogue hindcast each day is forecast only from days that came before it, and the climatology it is compared with is also built from earlier days; the regression forecast is fitted on earlier days and tested on the days that follow. Scores from a short record are still rough. Return periods use complete years only, are not given beyond twice the length of the record, and come with a 90 % bootstrap range. The neutron-monitor drop is measured against the median of the 27 days ending three days before, so it never uses later readings.</p><p><b>Files.</b> The station\'s files are only read. Reports are never written over an earlier one, the checked data cannot be saved over a station file, and downloads are saved for the station\'s position (a new position needs a new download).</p><h1><a name=\'s14\'></a>14. Points to confirm with the observers</h1><p>Things worth checking with whoever keeps the records, because they change how the files are read:</p><ul><li><b>Wind strength units.</b> A column may hold Beaufort forces for part of the record and speeds (km/h, or whole miles an hour converted) for the rest. WeatherScope works out which is which and puts doubtful values on the check list. If the date of the change is known it can be fixed with the setting wind_kmh_from (for example 2025-07) in the settings file.</li><li><b>Average rows on the sheets.</b> Rows of long-term averages typed on a monthly sheet, and the differences worked out from them, are not used. WeatherScope builds its normals from the daily values it reads, so the more years of files it is given the better.</li><li><b>Observation time and day.</b> Are readings taken at 09:00, and are the maximum and the rain written against the day of reading or thrown back to the day before?</li><li><b>Pressure.</b> Is it already corrected to sea level? Tick or clear the box on the Data tab to match.</li><li><b>Soil temperatures.</b> Taken as 50 cm and 100 cm from the 50 / 100 Deep labels of the monthly register.</li><li><b>Solar energy and UV units,</b> and the abbreviations used for cloud type (Cl. and C. are taken as clear).</li><li><b>Readings to look at:</b> see the check list - for example a very high maximum, a very low humidity, a dry bulb far outside the range of the day, or a letter entered where a rain amount should be.</li></ul><h1><a name=\'s15\'></a>15. Troubleshooting</h1><table width=\'100%\'><tr><th>Message or symptom</th><th>Cause and cure</th></tr><tr><td>Reading old Excel .xls files needs the \'xlrd\' package</td><td>Press Install missing packages on the Data tab (or: pip install xlrd)</td></tr><tr><td>A file is \'NOT READ\'</td><td>The Files table gives the reason. The sheet must have the headings in row 1 and day numbers in column A, or be a plain table with a date column</td></tr><tr><td>Wrong month or year</td><td>Name files with the year and month (2025_Nov..., 2025-11...), or put MM.YY in cell A1</td></tr><tr><td>An analysis says it could not be made</td><td>The message says why - usually too few days in the chosen dates, or a download is needed first</td></tr><tr><td>Downloads fail</td><td>No internet, a firewall, or the service is busy. Saved copies are used when present. Neutron and Met Office files can be loaded by hand</td></tr><tr><td>Word or PowerPoint not made</td><td>python-docx or python-pptx is missing: Install missing packages. A web-page copy is made meanwhile</td></tr><tr><td>GNU Radio: block shows an error in the editor</td><td>Open and save the flowgraph in GNU Radio Companion 3.10; make sure pandas is in the radioconda Python</td></tr><tr><td>GNU Radio: nothing loads at start</td><td>No folder is known yet: choose it with Browse on the Data tab, or type it into data_folder</td></tr><tr><td>GNU Radio: the window takes a few seconds to close</td><td>Normal. GNU Radio stops every block first; if that ever sticks, WeatherScope ends the program itself after about 4 seconds</td></tr></table><h2>Sending feedback</h2><p>Press <b>Send feedback / report a problem</b> (top right of the window, or on the Manual tab). Choose the kind of message, write what you did, what happened and what you expected, and press <b>Open in my email program</b>. A new email to contact@astronomy.me.uk opens with the message filled in; read it and press Send. WeatherScope itself sends nothing over the internet. The technical details added at the end (program version and edition, Windows and Python versions, package versions, the tab and analysis in use and the last problem message) can be left out by clearing the tick box; no weather data or file contents are ever included. If no email program opens, the message is already on the clipboard: paste it into an email, or use <b>Save as a text file</b> and attach the file. Comments can also be made through astronomy.me.uk.</p><h1><a name=\'s16\'></a>16. Development history and acknowledgements</h1><p>WeatherScope was started by Andrew Thornett in November 2026 from an outline plan (V1.2, 17 November 2026) and written in December 2026 around that station\'s monthly workbooks.</p><p>It reuses the author\'s own earlier work: the statistics, neutron-monitor download, draft paper and draft presentation ideas of <b>Tweako Pico</b>, and the whole of the <b>Satellite Weather Viewer</b> V1.3. Features were suggested by looking at what other weather software offers - Cumulus and Cumulus MX (records, monthly and NOAA-style reports, \'this period\' charts), WeeWX, Weather Display, Davis WeatherLink, the Met Office station summaries and the Climatological Observers Link monthly returns - and by Stephen Burt\'s <i>The Weather Observer\'s Handbook</i>. No code from any of these programs is included.</p><p>Data services: Open-Meteo (ERA5 reanalysis, Copernicus Climate Change Service; forecasts), the Neutron Monitor Database NMDB (nmdb.eu; Oulu is run by the University of Oulu\'s Sodankylä Geophysical Observatory), the Met Office (historic station data, Open Government Licence), NASA GIBS, EUMETSAT and NOAA. Please credit them when publishing their data.</p><p>Libraries: Python, NumPy, pandas, SciPy, Matplotlib, PyQt5, xlrd, openpyxl, python-docx, python-pptx, Pillow, GNU Radio.</p><h1><a name=\'s17\'></a>17. Licence and disclaimer</h1><p>Copyright © 2026 Andrew Thornett. WeatherScope is free software: you can redistribute it and/or modify it under the terms of the GNU Affero General Public License version 3 (AGPL-3.0) as published by the Free Software Foundation. Modified versions, including any offered over a network, must be released under the same licence with their source code. The full text is in LICENSE.txt. Third-party libraries keep their own licences (THIRD_PARTY_LICENCES.txt).</p><p class=\'note\'><b>Note:</b> WeatherScope is amateur-produced software and is kept permanently in BETA. It is provided as it is, with no guarantees of any kind - no guarantee that it works correctly, that its results are right, or that it is secure. The author accepts no liability for any loss or damage, however caused, arising from its use. Use it entirely at your own risk. The forecasting tools are for interest and education only and must not be used for any decision that affects safety. Please report any problems via astronomy.me.uk so that they can be fixed.</p><h1><a name=\'s18\'></a>18. Version history</h1><h2>V2.6 (22 December 2026)</h2><ul><li>Analysis tab: changing an option (From, to, Element, Second element, Year, Month, Day, Number or Date) now draws the graph again by itself. Before, the graph stayed as it was until Draw was pressed, so the first settings seemed to be fixed.</li><li>Analysis tab: only the options the chosen analysis uses are shown. Before, the others stayed on the screen greyed out, still showing Maximum temperature and Air pressure, which looked like settings that could not be changed. A note says when a graph always shows the same elements.</li><li>Analysis tab: when the chosen element has no readings in the chosen days, a message now says so. Before, Maximum temperature (or Air pressure for the second element) was drawn in its place without a word. Station against reference (ERA5) does the same for elements the reference does not have.</li><li>Loading again (or leaving values out on the Data tab) keeps the options chosen on the Analysis tab instead of putting them back to the starting ones.</li><li>Analysis tab, Monthly summary and Annual and seasonal summary: the second graph now shows the Second element, which can be any element; it starts as Rainfall. Each summary remembers its own second element, and the columns of the chosen elements are added at the end of the table. Reports still show rainfall.</li><li>Annual and seasonal summary: elements whose seasons are all much alike, such as air pressure, are drawn as points on a close-up scale. Before, they were bars from zero, which all looked the same height.</li><li>Versions V2.4 and V2.5 were not published. The pictures in the manual were made with an earlier version, so they still show the greyed boxes.</li></ul><h2>V2.3 (9 December 2026)</h2><ul><li>Manual: section 14 now gives general points to check with whoever keeps the records, and the note on forecast scores no longer quotes figures, so nothing in the manual comes from one station. The Satellite images tab falls back to the neutral position 52.5 N 1.5 W when no station position is given. No change to the analyses.</li></ul><h2>V2.2 (9 December 2026)</h2><ul><li>Prepared for public release on GitHub. The station details now start with neutral example values (station name My weather station, position 52.5 N 1.5 W) instead of the details of the station the program was first written for; enter your own on the Data tab. The pictures in the manual now use made-up example data. Feedback and problem reports now go to contact@astronomy.me.uk. No change to the analyses.</li></ul><h2>V2.1 (8 December 2026)</h2><ul><li>Changes after an independent software audit (8 December 2026). Reading tables: year-first dates such as 2024-03-05 are no longer read as 3 May; Excel day numbers are converted; rows with unreadable dates are listed. A wind column whose heading gives a unit (km/h, mph, knots, m/s) is never taken for Beaufort force; snow in inches is converted to cm (not mm); readings taken more often than daily use the highest maximum and lowest minimum; rain gauges that give a running total (resetting each day, or never resetting) are no longer added up twice.</li><li>Completeness: monthly totals with days missing are no longer used as full totals (normals, drought index, trends); the summaries show the days with rain data; reports say when rainfall is incomplete instead of reporting 0.0 mm. Values left out by the checks now also leave out what was worked out from them (Beaufort force from km/h, humidity from the wet and dry bulb).</li><li>Forecast scores are now fair: the analogue hindcast uses only earlier days, the climatology yardstick only earlier days, and the regression is tested on later days only. Missing next-day readings are no longer counted as \'no rain\' or \'no frost\'. Return periods use complete years only, are not given beyond twice the record length and show a 90 % range. The drought index no longer fails when monthly totals do not vary. The neutron-monitor drop is measured against earlier days only.</li><li>Safety of files: reports never replace an earlier report (a number is added to the name); the checked data can never be saved over one of the station\'s own files; text that looks like a spreadsheet formula is saved as text; saved downloads are written completely before they replace the old copy, and reference weather is saved for each station position separately (so a download for another place is never used). The Solar and UV analysis follows the dates chosen. Reports list any section that could not be made, and a report for a year or month with no observations says so.</li><li>Reliability: only one job (loading, a download, a report) runs at a time; closing the GNU Radio window waits for a job still writing files; in the small-blocks flowgraph a failed block stops the blocks that depend on it and old data is never shown as new. The install and build batch files now stop and say FAILED when a step fails.</li><li>Manuals: version line corrected (it said Version 1.0); new section 13 note \'Reading tables, checks and fair tests\'; index rebuilt.</li></ul><h2>V2.0 (8 December 2026)</h2><ul><li>Send feedback / report a problem: a button at the top of the window (and on the Manual tab) opens a form for a problem report, suggestion or question. It fills in a new email to the author in your own email program, with optional technical details (version, edition, computer, last problem message - never any weather data); you read it and press Send. It can also copy the message or save it as a text file.</li><li>The manual now ends with an index (section 19), with links to the sections, both in the program and in the Word and web-page manuals.</li></ul><h2>V1.9 (8 December 2026)</h2><ul><li>Analysis tab, Wet and dry spells: the Spells through the record graph now labels its left axis 20, 10, 0, 10, 20 (dry spells above the line, wet spells below) instead of showing minus numbers for the wet spells.</li></ul><h2>V1.8 (8 December 2026)</h2><ul><li>Tab 1: Browse now opens a folder chooser that also lists the weather files (.xls, .xlsx, .csv) in each folder, so you can see you have the right folder. The Windows folder picker used before showed folders only.</li></ul><h2>V1.7 (8 December 2026)</h2><ul><li>Downloads tab: after a download (reference weather, neutron monitor, Met Office station, another series) the program now switches to the Analysis tab and draws the matching analysis again. Before, if that analysis was already selected, the old no-data-yet message stayed on the screen although the data had arrived.</li></ul><h2>V1.6 (8 December 2026)</h2><ul><li>Tab 2: Monthly summary and Annual and seasonal summary now use the Element box (it was greyed out): the top (monthly) or left (seasons) graph shows the chosen element - pressure, humidity, wind, cloud, soil, sun and so on - and its mean or total, highest and lowest are added at the end of the table. A temperature element gives the familiar temperature graph; the rainfall graph is always shown.</li></ul><h2>V1.5 (8 December 2026)</h2><ul><li>Tab 1: the Files read list is now in chronological order (by the first date in each file) instead of alphabetical order of file name; files that could not be read are listed at the end.</li></ul><h2>V1.4 (8 December 2026)</h2><ul><li>Built-in Satellite Weather Viewer updated from V1.2 to V1.3: Info buttons and the illustrated Satellite &amp; Product Guide; updated layer list; colour-key fixes (infrared palette direction, air-mass products, NOAA GOES colour images, daily IMERG).</li><li>Satellite_Guide_V1.3_081226.html and the Satellite Weather Viewer V1.3 manual added to the Manuals folder.</li><li>Version numbers V1.1 to V1.3 were not used for WeatherScope: the number goes from V1.0 to V1.4.</li></ul><h2>V1.0 (8 December 2026)</h2><ul><li>First version: stand-alone, GNU Radio and GNU Radio small blocks editions.</li><li>Reads monthly register workbooks and general tables; quality checks; 43 analyses; chart builder with overlays; downloads; built-in Satellite Weather Viewer V1.2; neutron monitor; forecasting tools; draft report, paper and presentation.</li></ul><h1><a name=\'s19\'></a>19. Index</h1><p>Each entry gives the numbers of the sections where the subject is described (click a number to go there).</p><h2>A</h2><p>Air frost &nbsp; <a href=\'#s13\'>13</a><br>Analogue forecast &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s12\'>12</a><br>Analogue forecast (days like this one) &nbsp; <a href=\'#s7\'>7</a><br>Annual and seasonal summary &nbsp; <a href=\'#s7\'>7</a><br>Anomalies &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s9\'>9</a>, <a href=\'#s11\'>11</a>, <a href=\'#s13\'>13</a><br>Averages &nbsp; <a href=\'#s5\'>5</a>, <a href=\'#s7\'>7</a>, <a href=\'#s9\'>9</a>, <a href=\'#s12\'>12</a>, <a href=\'#s14\'>14</a><br>Averages and anomalies &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s9\'>9</a><br></p><h2>B</h2><p>Beaufort force &nbsp; <a href=\'#s6\'>6</a>, <a href=\'#s7\'>7</a>, <a href=\'#s13\'>13</a>, <a href=\'#s14\'>14</a><br>BETA &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s17\'>17</a><br>Browse &nbsp; <a href=\'#s4\'>4</a>, <a href=\'#s10\'>10</a>, <a href=\'#s11\'>11</a>, <a href=\'#s15\'>15</a><br>Build_EXE.bat &nbsp; <a href=\'#s4\'>4</a><br></p><h2>C</h2><p>Calendar heat map &nbsp; <a href=\'#s7\'>7</a><br>Chart builder &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s8\'>8</a>, <a href=\'#s9\'>9</a><br>Check list &nbsp; <a href=\'#s6\'>6</a>, <a href=\'#s13\'>13</a>, <a href=\'#s14\'>14</a><br>Climatology &nbsp; <a href=\'#s12\'>12</a>, <a href=\'#s13\'>13</a><br>Cloud amount and cloud types &nbsp; <a href=\'#s7\'>7</a><br>Cloud types &nbsp; <a href=\'#s7\'>7</a><br>Colour key &nbsp; <a href=\'#s10\'>10</a><br>Compare years &nbsp; <a href=\'#s7\'>7</a><br>Contents &nbsp; <a href=\'#s2\'>2</a>, <a href=\'#s11\'>11</a>, <a href=\'#s15\'>15</a><br>Copy text &nbsp; <a href=\'#s7\'>7</a><br>Correlation &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s13\'>13</a><br>Correlation matrix &nbsp; <a href=\'#s7\'>7</a><br>CSV &nbsp; <a href=\'#s5\'>5</a>, <a href=\'#s6\'>6</a>, <a href=\'#s8\'>8</a><br>Cumulative rainfall &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s9\'>9</a><br>Cycles and lags &nbsp; <a href=\'#s7\'>7</a><br></p><h2>D</h2><p>Daily rainfall and heavy falls &nbsp; <a href=\'#s7\'>7</a><br>Degree days &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s8\'>8</a>, <a href=\'#s13\'>13</a><br>Descriptive statistics &nbsp; <a href=\'#s7\'>7</a><br>Dew point &nbsp; <a href=\'#s13\'>13</a><br>Disclaimer &nbsp; <a href=\'#s17\'>17</a><br>Distribution &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s13\'>13</a><br>Downloads &nbsp; <a href=\'#s4\'>4</a>, <a href=\'#s6\'>6</a>, <a href=\'#s7\'>7</a>, <a href=\'#s9\'>9</a>, <a href=\'#s10\'>10</a>, <a href=\'#s13\'>13</a>, <a href=\'#s15\'>15</a><br>Drought index &nbsp; <a href=\'#s5\'>5</a>, <a href=\'#s7\'>7</a>, <a href=\'#s9\'>9</a>, <a href=\'#s13\'>13</a><br>Drought index (SPI) &nbsp; <a href=\'#s7\'>7</a><br></p><h2>E</h2><p>ERA5 &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s9\'>9</a>, <a href=\'#s16\'>16</a><br>Excel &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s3\'>3</a>, <a href=\'#s6\'>6</a>, <a href=\'#s13\'>13</a>, <a href=\'#s15\'>15</a><br></p><h2>F</h2><p>Feedback &nbsp; <a href=\'#s15\'>15</a><br>Forecasting tools &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s5\'>5</a>, <a href=\'#s7\'>7</a>, <a href=\'#s12\'>12</a>, <a href=\'#s17\'>17</a><br>Frost &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s11\'>11</a>, <a href=\'#s13\'>13</a><br>Frost, warm days and degree days &nbsp; <a href=\'#s7\'>7</a><br></p><h2>G</h2><p>GNU Radio &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s2\'>2</a>, <a href=\'#s3\'>3</a>, <a href=\'#s15\'>15</a>, <a href=\'#s16\'>16</a><br>GOES &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s10\'>10</a>, <a href=\'#s13\'>13</a><br>Grass minimum &nbsp; <a href=\'#s6\'>6</a>, <a href=\'#s7\'>7</a>, <a href=\'#s13\'>13</a><br>Ground frost &nbsp; <a href=\'#s13\'>13</a><br></p><h2>H</h2><p>Heat map &nbsp; <a href=\'#s7\'>7</a><br>Humidity &nbsp; <a href=\'#s6\'>6</a>, <a href=\'#s7\'>7</a>, <a href=\'#s9\'>9</a>, <a href=\'#s12\'>12</a>, <a href=\'#s13\'>13</a>, <a href=\'#s14\'>14</a><br>Humidity check (wet and dry bulb) &nbsp; <a href=\'#s7\'>7</a><br></p><h2>I</h2><p>Install missing packages &nbsp; <a href=\'#s3\'>3</a>, <a href=\'#s15\'>15</a><br>Install_WeatherScope.bat &nbsp; <a href=\'#s4\'>4</a><br></p><h2>L</h2><p>Leave selected values out &nbsp; <a href=\'#s6\'>6</a><br>Licence &nbsp; <a href=\'#s2\'>2</a>, <a href=\'#s16\'>16</a>, <a href=\'#s17\'>17</a><br></p><h2>M</h2><p>Make_offline_install_archive.bat &nbsp; <a href=\'#s4\'>4</a><br>Met Office &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s7\'>7</a>, <a href=\'#s9\'>9</a>, <a href=\'#s15\'>15</a>, <a href=\'#s16\'>16</a><br>Meteosat &nbsp; <a href=\'#s10\'>10</a><br>Monthly rainfall and rain days &nbsp; <a href=\'#s7\'>7</a><br>Monthly register &nbsp; <a href=\'#s5\'>5</a><br>Monthly summary &nbsp; <a href=\'#s6\'>6</a>, <a href=\'#s7\'>7</a>, <a href=\'#s11\'>11</a><br></p><h2>N</h2><p>Neutron monitor &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s8\'>8</a>, <a href=\'#s9\'>9</a>, <a href=\'#s16\'>16</a><br>NMDB &nbsp; <a href=\'#s9\'>9</a>, <a href=\'#s16\'>16</a><br>Normals &nbsp; <a href=\'#s9\'>9</a>, <a href=\'#s13\'>13</a>, <a href=\'#s14\'>14</a><br></p><h2>O</h2><p>Observation hour &nbsp; <a href=\'#s6\'>6</a>, <a href=\'#s9\'>9</a><br>Off-line &nbsp; <a href=\'#s9\'>9</a>, <a href=\'#s10\'>10</a><br>On this day &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s7\'>7</a><br>On-line 7-day forecast &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s9\'>9</a>, <a href=\'#s12\'>12</a><br>One month in detail &nbsp; <a href=\'#s7\'>7</a><br>Open-Meteo &nbsp; <a href=\'#s9\'>9</a>, <a href=\'#s12\'>12</a>, <a href=\'#s16\'>16</a><br>Other series against pressure (e.g. muon detector) &nbsp; <a href=\'#s7\'>7</a><br>Overlay &nbsp; <a href=\'#s8\'>8</a><br></p><h2>P</h2><p>Paper &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s3\'>3</a>, <a href=\'#s11\'>11</a>, <a href=\'#s16\'>16</a><br>Persistence &nbsp; <a href=\'#s12\'>12</a>, <a href=\'#s13\'>13</a><br>PicoMuon &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s9\'>9</a><br>Presentation &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s3\'>3</a>, <a href=\'#s11\'>11</a>, <a href=\'#s16\'>16</a><br>Pressure &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s6\'>6</a>, <a href=\'#s7\'>7</a>, <a href=\'#s8\'>8</a>, <a href=\'#s9\'>9</a>, <a href=\'#s11\'>11</a>, <a href=\'#s12\'>12</a>, <a href=\'#s13\'>13</a>, <a href=\'#s14\'>14</a><br>Pressure against rain, wind and cloud &nbsp; <a href=\'#s7\'>7</a><br>Pressure record and events &nbsp; <a href=\'#s7\'>7</a><br>Put all back &nbsp; <a href=\'#s6\'>6</a><br>PyQt5 &nbsp; <a href=\'#s3\'>3</a>, <a href=\'#s16\'>16</a><br>Python &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s3\'>3</a>, <a href=\'#s4\'>4</a>, <a href=\'#s15\'>15</a>, <a href=\'#s16\'>16</a><br></p><h2>R</h2><p>Rain and wind direction &nbsp; <a href=\'#s7\'>7</a><br>Rain chances (wet and dry day chains) &nbsp; <a href=\'#s7\'>7</a><br>Rain days &nbsp; <a href=\'#s7\'>7</a><br>Rainfall &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s9\'>9</a>, <a href=\'#s11\'>11</a><br>Records &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s5\'>5</a>, <a href=\'#s7\'>7</a>, <a href=\'#s11\'>11</a>, <a href=\'#s13\'>13</a>, <a href=\'#s16\'>16</a><br>Records for each month &nbsp; <a href=\'#s7\'>7</a><br>Reference weather &nbsp; <a href=\'#s8\'>8</a>, <a href=\'#s9\'>9</a><br>Regression &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s13\'>13</a><br>Report &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s3\'>3</a>, <a href=\'#s4\'>4</a>, <a href=\'#s6\'>6</a>, <a href=\'#s11\'>11</a>, <a href=\'#s12\'>12</a>, <a href=\'#s13\'>13</a>, <a href=\'#s15\'>15</a>, <a href=\'#s16\'>16</a>, <a href=\'#s17\'>17</a><br></p><h2>S</h2><p>Satellite &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s3\'>3</a>, <a href=\'#s4\'>4</a>, <a href=\'#s10\'>10</a>, <a href=\'#s16\'>16</a><br>Satellite &amp; Product Guide &nbsp; <a href=\'#s10\'>10</a><br>Save check list &nbsp; <a href=\'#s6\'>6</a><br>Save graph &nbsp; <a href=\'#s7\'>7</a><br>Save table &nbsp; <a href=\'#s7\'>7</a><br>Scatter and regression &nbsp; <a href=\'#s7\'>7</a><br>Sea level &nbsp; <a href=\'#s6\'>6</a>, <a href=\'#s14\'>14</a><br>Seasons &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s9\'>9</a><br>Small blocks &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s2\'>2</a><br>Snow &nbsp; <a href=\'#s5\'>5</a>, <a href=\'#s8\'>8</a>, <a href=\'#s13\'>13</a><br>Soil and grass temperatures &nbsp; <a href=\'#s7\'>7</a><br>Soil temperature &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s14\'>14</a><br>Solar energy &nbsp; <a href=\'#s5\'>5</a>, <a href=\'#s7\'>7</a>, <a href=\'#s13\'>13</a>, <a href=\'#s14\'>14</a><br>Solar energy and UV &nbsp; <a href=\'#s5\'>5</a>, <a href=\'#s7\'>7</a>, <a href=\'#s14\'>14</a><br>Spells &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s11\'>11</a><br>SPI &nbsp; <a href=\'#s7\'>7</a><br>Stand-alone edition &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s4\'>4</a><br>Station &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s4\'>4</a>, <a href=\'#s6\'>6</a>, <a href=\'#s7\'>7</a>, <a href=\'#s9\'>9</a>, <a href=\'#s10\'>10</a>, <a href=\'#s11\'>11</a>, <a href=\'#s12\'>12</a>, <a href=\'#s13\'>13</a>, <a href=\'#s16\'>16</a><br>Station against a Met Office station &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s9\'>9</a><br>Station against reference (ERA5) &nbsp; <a href=\'#s7\'>7</a><br>Station overview &nbsp; <a href=\'#s7\'>7</a><br>Statistics &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s7\'>7</a>, <a href=\'#s16\'>16</a><br></p><h2>T</h2><p>Tomorrow\'s minimum and maximum (regression) &nbsp; <a href=\'#s7\'>7</a><br>Top ten &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s7\'>7</a><br>Trend &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s5\'>5</a>, <a href=\'#s7\'>7</a>, <a href=\'#s13\'>13</a><br>Troubleshooting &nbsp; <a href=\'#s15\'>15</a><br>Tweako Pico &nbsp; <a href=\'#s16\'>16</a><br></p><h2>U</h2><p>UV &nbsp; <a href=\'#s5\'>5</a>, <a href=\'#s7\'>7</a>, <a href=\'#s14\'>14</a><br></p><h2>V</h2><p>Version history &nbsp; <a href=\'#s2\'>2</a><br></p><h2>W</h2><p>Wet and dry spells &nbsp; <a href=\'#s7\'>7</a><br>Wet bulb &nbsp; <a href=\'#s6\'>6</a>, <a href=\'#s7\'>7</a>, <a href=\'#s13\'>13</a><br>What has been recorded &nbsp; <a href=\'#s7\'>7</a><br>Whole record &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s11\'>11</a>, <a href=\'#s13\'>13</a><br>Wind &nbsp; <a href=\'#s1\'>1</a>, <a href=\'#s3\'>3</a>, <a href=\'#s4\'>4</a>, <a href=\'#s5\'>5</a>, <a href=\'#s6\'>6</a>, <a href=\'#s7\'>7</a>, <a href=\'#s9\'>9</a>, <a href=\'#s11\'>11</a>, <a href=\'#s12\'>12</a>, <a href=\'#s13\'>13</a>, <a href=\'#s14\'>14</a>, <a href=\'#s15\'>15</a><br>Wind rose &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s11\'>11</a><br>Wind strength through the record &nbsp; <a href=\'#s7\'>7</a><br>Word manual &nbsp; <a href=\'#s2\'>2</a><br></p><h2>X</h2><p>xlrd &nbsp; <a href=\'#s3\'>3</a>, <a href=\'#s15\'>15</a>, <a href=\'#s16\'>16</a><br></p><h2>Y</h2><p>Year on year &nbsp; <a href=\'#s7\'>7</a><br></p><h2>Z</h2><p>Zambretti barometer forecast &nbsp; <a href=\'#s7\'>7</a>, <a href=\'#s12\'>12</a><br></p></body></html>'
MANUAL_DOCX = ('WeatherScope_V2.6_Standalone_Manual_221226.docx',)
SATWX_PACKED = (
    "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"
)

# ======================================================================
#  PART F - WORK STAGES (used one-per-block by the small-blocks flowgraph),
#  the GNU Radio block wrapper and the stand-alone start-up
# ======================================================================
SHARED = {"ds": None, "results": OrderedDict(), "window": None}


def _need():
    ds = SHARED.get("ds")
    if ds is None or ds.daily is None:
        raise RuntimeError("no data yet - the Workbook Reader and Quality Checker blocks must come first")
    return ds


def st_station(t, p):
    s = load_settings()
    for k in ("station_name", "observers", "lat", "lon", "altitude_m", "obs_hour"):
        if p.get(k) not in (None, ""):
            s[k] = p[k]
    SHARED["settings"] = s
    return "%s (%.3f, %.3f), %s m, observation %02d:00" % (s["station_name"], float(s["lat"]), float(s["lon"]), s["altitude_m"], int(s["obs_hour"]))


def st_find(t, p):
    SHARED["ds"], SHARED["files"] = None, []          # a new run starts clean: a failure can never show the last run's data
    s = SHARED.setdefault("settings", load_settings())
    folder = p.get("data_folder") or s.get("data_folder", "")
    if not os.path.isdir(folder):
        raise RuntimeError("data folder not found: '%s' - set data_folder in the flowgraph, or choose it on the Data tab" % folder)
    s["data_folder"] = folder
    pats = ("*.xls", "*.xlsx", "*.xlsm", "*.csv", "*.txt")
    SHARED["files"] = sorted(set(f for q in pats for f in glob.glob(os.path.join(folder, q)) if not os.path.basename(f).startswith("~$")))
    return "%d files in %s" % (len(SHARED["files"]), folder)


def st_read(t, p):
    ds = Dataset(SHARED.setdefault("settings", load_settings()))
    ds.load_files(SHARED.get("files") or [], process=False)
    SHARED["ds"] = ds
    bad = [f["file"] for f in ds.files if f["status"] != "ok"]
    return "%d files read, %d days%s" % (len(ds.files) - len(bad), len(ds.raw), (", NOT read: " + ", ".join(bad)) if bad else "")


def st_conventions(t, p):
    ds = SHARED.get("ds")
    if ds is None:
        raise RuntimeError("no data yet")
    for k in ("throwback", "pressure_is_msl", "rain_day_mm", "wet_day_mm"):
        if p.get(k) is not None:
            ds.settings[k] = p[k]
    return "rain day >= %g mm, wet day >= %g mm, throw-back %s, pressure %s" % (
        ds.settings["rain_day_mm"], ds.settings["wet_day_mm"], "on" if ds.settings.get("throwback") else "off",
        "already at sea level" if ds.settings.get("pressure_is_msl", True) else "reduced to sea level here")


def st_check(t, p):
    ds = SHARED.get("ds")
    if ds is None:
        raise RuntimeError("no data yet")
    if p.get("exclude_impossible") is not None:
        ds.settings["exclude_flagged"] = bool(p["exclude_impossible"])
    ds.process()
    n = {k: sum(1 for x in ds.issues if x["level"] == k) for k in ("error", "check", "info", "missing")}
    return "%d days checked: %d impossible, %d to check, %d notes, %d gaps" % (len(ds.daily), n["error"], n["check"], n["info"], n["missing"])


def st_saved(t, p):
    ds = _need()
    load_cached_downloads(ds)
    if p.get("download_now"):
        try:
            fetch_reference(ds, True)
            fetch_neutron(ds)
        except Exception as e:
            return "download failed (%s); saved copies used where present" % e
    return "reference %s, long normals %s, neutron monitor %s, Met Office station %s" % tuple(
        "yes" if getattr(ds, k) is not None else "no" for k in ("ref", "ref_long", "neutron", "metoffice"))


def _keep(name, table):
    SHARED["results"][name] = table
    return table


def st_monthly(t, p):
    m = _keep("monthly", monthly_table(_need().daily, _need().settings))
    w = m.loc[m["Rain total mm"].idxmax()]
    return "%d months; wettest %s %d (%.1f mm)" % (len(m), w["Month"], w["Year"], w["Rain total mm"])


def st_annual(t, p):
    ds = _need()
    a = _keep("annual", annual_table(ds.daily, ds.settings))
    _keep("seasons", season_table(ds.daily, ds.settings))
    return "; ".join("%d: mean %.1f C, rain %.0f mm" % (r["Year"], r["Mean temp °C"], r["Rain total mm"]) for _, r in a.iterrows())


def st_records(t, p):
    r = _keep("records", records(_need().daily))
    return "highest max %.1f C (%s), lowest min %.1f C (%s)" % (r["Highest"][0], r["Date of highest"][0], r["Lowest"][1], r["Date of lowest"][1])


def st_normals(t, p):
    ds = _need()
    a = _keep("anomalies_temperature", anomalies(ds, "tmean"))
    _keep("anomalies_rain", anomalies(ds, "rain"))
    return "normal = %s; warmest month against normal %s (%+.1f C)" % (a.attrs["base"], a["anomaly"].idxmax().strftime("%b %Y"), a["anomaly"].max())


def st_seasons(t, p):
    d = _need().daily
    g = _keep("growing_season", growing_season(d))
    return "%d air frosts, %d ground frosts, %d days >= 25 C; growing seasons: %s" % (
        (d["tmin"] < 0).sum(), (d["grass"] < 0).sum(), (d["tmax"] >= 25).sum(), ", ".join("%d: %s days" % (r["Year"], r["Length days"]) for _, r in g.iterrows()))


def st_ground(t, p):
    d = _need().daily
    return "grass minimum averages %.2f C below the air minimum; soil 50 cm mean %.1f C, 100 cm mean %.1f C" % (
        d["grass_diff"].mean(), d["soil50"].mean(), d["soil100"].mean())


def st_rain(t, p):
    ds = _need()
    d, rd = ds.daily, ds.settings.get("rain_day_mm", 0.2)
    dry = _keep("dry_spells", spells((d["rain"] < rd).where(d["rain"].notna()), None, 1))
    wet = _keep("wet_spells", spells((d["rain"] >= rd).where(d["rain"].notna()), d["rain"].fillna(0), 1))
    return "%.0f mm on %d rain days; longest dry spell %d days from %s; longest wet spell %d days" % (
        d["rain"].sum(), (d["rain"] >= rd).sum(), dry["Days"].iloc[0], dry["Start"].iloc[0], wet["Days"].iloc[0])


def st_drought(t, p):
    v, note = spi(_need(), int(p.get("months", 3) or 3))
    _keep("spi", v)
    v = v.dropna()
    return ("SPI-%d: driest %s (%.2f), wettest %s (%.2f); %s" % (int(p.get("months", 3) or 3), v.idxmin().strftime("%b %Y"), v.min(),
                                                               v.idxmax().strftime("%b %Y"), v.max(), note)) if len(v) else note


def st_rainwind(t, p):
    ds = _need()
    r = _keep("rain_by_wind", rain_by_wind(ds.daily, ds.settings)).iloc[:16]
    top = r.sort_values("Rain total mm", ascending=False).iloc[0]
    return "most rain with %s winds (%.0f%% of the total)" % (top["Direction"], top["Share of rain %"])


def st_pressure(t, p):
    ds = _need()
    e = _keep("pressure_events", pressure_events(ds.daily))
    b = _keep("pressure_bands", pressure_bands(ds.daily, ds.settings))
    return "%d events; rain on %.0f%% of days below 1000 hPa and %.0f%% at 1030 hPa or more" % (len(e), b["Rain days %"][0], b["Rain days %"][4])


def st_wind(t, p):
    r = _keep("wind_rose", wind_rose_table(_need().daily))
    return "commonest wind %s; mean force %.1f" % (r.sum(axis=1).idxmax(), _need().daily["wind_bft"].mean())


def st_sky(t, p):
    ds = _need()
    c = _keep("cloud_types", cloud_type_table(ds.daily))
    return "mean cloud %.1f oktas; commonest type %s; solar/UV tables for %d days" % (
        ds.daily["cloud"].mean(), c["Cloud type"].iloc[0] if len(c) else "n/a", sum(len(v) for v in ds.hourly.values()))


def st_humidity(t, p):
    rh = _need().extra_info.get("rh_check")
    return "recorded minus calculated humidity: median %+.1f%%, typical difference %.1f%%" % rh if rh else "no wet-bulb readings"


def st_statistics(t, p):
    ds = _need()
    _keep("statistics", describe(ds.daily, [k for k in ds.available(False) if k not in ("hdd", "cdd", "gdd")]))
    r = ds.daily["pres"].corr(ds.daily["rain"], method="spearman")
    return "statistics for %d elements; pressure-rain rank correlation %.2f" % (len(SHARED["results"]["statistics"]), r)


def st_trend(t, p):
    ds = _need()
    k = p.get("element") or "tmean"
    return trend_sentence(trend(deseasonalised(ds.daily, k)), var_unit(k), ds.n_years())[:230]


def st_zambretti(t, p):
    ds = _need()
    d = ds.daily
    last = d["pres"].last_valid_index()
    z, text, tr = zambretti(d["pres"][last], d["pres_change"].get(last, np.nan))
    v = zambretti_verify(d, ds.settings)
    return "%s: barometer %s -> '%s'%s" % (last.strftime("%d %b %Y"), tr, text, (" (right on %.0f%% of days; persistence %.0f%%)" % (v["zambretti"], v["persistence"])) if v else "")


def st_chain(t, p):
    ds = _need()
    m = _keep("rain_chain", markov_rain(ds.daily, ds.settings)).iloc[-1]
    return "rain follows a rain day %.0f%% of the time and a dry day %.0f%%" % (m["Rain tomorrow after a rain day %"], m["Rain tomorrow after a dry day %"])


def st_analogue(t, p):
    ds = _need()
    d = ds.daily
    a = analogue(d, d["tmax"].last_valid_index(), k=int(p.get("similar_days", 15) or 15), s=ds.settings)
    if a is None:
        return "not enough similar days"
    _keep("analogues", a["analogues"])
    return "after %s: rain chance %.0f%%, max about %.1f C, min about %.1f C" % (a["date"].strftime("%d %b %Y"), 100 * a["p_rain"], a["tmax"][1], a["tmin"][1])


def st_regression(t, p):
    r = regression_forecast(_need().daily, "tmin")
    return "next minimum %.1f C (typical error %.1f C; persistence %.1f C)" % (r["prediction"], r["mae"], r["mae_persistence"]) if r else "too few days"


def st_compare(t, p):
    ds = _need()
    if ds.ref is None:
        return "no reference weather yet (Downloads tab)"
    c = _keep("comparison", compare_table(ds))
    return "; ".join("%s %+.2f" % (r["Element"].split(" (")[0], r["Station minus reference"]) for _, r in c.head(4).iterrows())


def st_neutron(t, p):
    ds = _need()
    if ds.neutron is None:
        return "no neutron-monitor data yet (Downloads tab)"
    n = ds.neutron
    return "%d days, mean %.1f counts/s, range %.1f%%" % (len(n), n.mean(), 100 * (n.max() - n.min()) / n.mean())


def st_report(t, p):
    ds = _need()
    kind = p.get("make") or ""
    if kind not in REPORT_KINDS:
        return "nothing made automatically (set 'make' to one of: %s) - use the Reports tab" % ", ".join(REPORT_KINDS)
    path, note = write_report(ds, build_report(ds, kind), ds.settings.get("output_folder") or default_output_dir(), "auto")
    return "made %s %s" % (path, note)


# name -> (block title, function, parameters with defaults, what the block does)
STAGES = OrderedDict([
    ("station", ("Station Details", st_station, [("station_name", "My weather station"), ("observers", "The station observers"), ("lat", 52.5), ("lon", -1.5), ("altitude_m", 70.0), ("obs_hour", 9)],
                 "Who and where: name, observers, latitude, longitude, height and observation hour. Used in titles, reports and downloads.")),
    ("find", ("File Finder", st_find, [("data_folder", "")], "Lists the monthly .xls / .xlsx / .csv files in the data folder ('' = the folder chosen last time).")),
    ("read", ("Workbook Reader", st_read, [], "Reads every file: day numbers, the daily columns and the Solar / UV tables. Files are only read, never changed.")),
    ("conventions", ("Conventions", st_conventions, [("rain_day_mm", 0.2), ("wet_day_mm", 1.0), ("throwback", False), ("pressure_is_msl", True)],
                     "Sets the rain-day and wet-day thresholds, the 09:00 throw-back rule and whether pressure is already at sea level.")),
    ("check", ("Quality Checker", st_check, [("exclude_impossible", True)], "Tests every reading (limits, consistency, jumps, stuck values, humidity against wet bulb) and works out the derived values.")),
    ("saved", ("Saved Downloads", st_saved, [("download_now", False)], "Brings back reference weather, normals, neutron and Met Office data saved earlier (download_now=True fetches them again).")),
    ("monthly", ("Monthly Summary", st_monthly, [], "Means, extremes, totals and day counts for each month.")),
    ("annual", ("Annual and Seasonal Summary", st_annual, [], "The same for each year and each season.")),
    ("records", ("Records", st_records, [], "Highest and lowest of every element with dates.")),
    ("normals", ("Averages and Anomalies", st_normals, [], "Each month against normal (station average or 1991-2020 reference).")),
    ("seasons", ("Frost and Growing Season", st_seasons, [], "Frost counts, warm days, degree days and the growing season.")),
    ("ground", ("Soil and Grass", st_ground, [], "Soil temperatures at 50 and 100 cm and the grass minimum.")),
    ("rain", ("Rain Spells", st_rain, [], "Rain totals, rain days, wet spells and dry spells.")),
    ("drought", ("Drought Index", st_drought, [("months", 3)], "Standardised Precipitation Index over 1, 3, 6 or 12 months.")),
    ("rainwind", ("Rain by Wind Direction", st_rainwind, [], "Which wind directions bring the rain.")),
    ("pressure", ("Pressure Analysis", st_pressure, [], "Deep lows, rapid changes, and rain, wind and cloud by pressure band.")),
    ("wind", ("Wind Rose", st_wind, [], "Days from each direction by Beaufort force.")),
    ("sky", ("Cloud and Sun", st_sky, [], "Cloud amount, cloud types and the solar / UV tables.")),
    ("humidity", ("Humidity Check", st_humidity, [], "Recorded humidity against humidity from the dry and wet bulb.")),
    ("statistics", ("Statistics", st_statistics, [], "Descriptive statistics and correlations.")),
    ("trend", ("Trend", st_trend, [("element", "tmean")], "Trend of the monthly values with honest uncertainty.")),
    ("zambretti", ("Zambretti Forecast", st_zambretti, [], "Barometer-only forecast and its score against the rain gauge.")),
    ("chain", ("Rain Chances", st_chain, [], "Chance of rain tomorrow after a wet or a dry day.")),
    ("analogue", ("Analogue Forecast", st_analogue, [("similar_days", 15)], "Finds past days like the latest one and what followed.")),
    ("regression", ("Min and Max Forecast", st_regression, [], "Regression estimate of the next minimum.")),
    ("compare", ("Official Comparison", st_compare, [], "Station against the ERA5 reference.")),
    ("neutron", ("Neutron Monitor", st_neutron, [], "Cosmic-ray neutron counts for the same dates.")),
    ("report", ("Report Writer", st_report, [("make", "")], "Optionally writes a document on every run: 'Full station report', 'Draft paper', 'Draft presentation' ...")),
])


def run_stage(name, ticket, params):
    """One block's job. Adds a line to the ticket's log and returns the ticket."""
    title, fn = STAGES[name][0], STAGES[name][1]
    t0 = time.time()
    if ticket.get("failed") and name not in ("station", "find"):
        line = "skipped - an earlier block failed (%s)" % ticket["failed"]
        ticket.setdefault("log", []).append("%s: %s" % (title, line))
        print("[WeatherScope] %-28s %s" % (title, line))
        return ticket
    try:
        line = fn(ticket, params)
    except Exception as e:
        line = "PROBLEM: %s" % e
        if name in ("find", "read", "conventions", "check"):      # the later blocks depend on these
            ticket["failed"] = title
            SHARED["ds"] = None
    ticket.setdefault("log", []).append("%s: %s" % (title, line))
    print("[WeatherScope] %-28s %s  (%.1f s)" % (title, line, time.time() - t0))
    return ticket


# ----------------------------------------------------------------------
#  GNU Radio block (used when this file is the GRC Embedded Python Block)
# ----------------------------------------------------------------------
try:
    from gnuradio import gr
    import pmt
    HAVE_GR = True
except Exception:
    HAVE_GR = False


def place_in_gnuradio_window(widget, embed=True, size=(1500, 950)):
    """Put the WeatherScope window inside the GNU Radio Qt window (or show it on its own)."""
    app = QtWidgets.QApplication.instance()
    if embed and app is not None:
        for w in app.topLevelWidgets():
            lay = getattr(w, "top_layout", None)
            if lay is not None:
                lay.addWidget(widget)
                try:
                    w.resize(max(w.width(), size[0]), max(w.height(), size[1]))
                except Exception:
                    pass
                return True
    widget.show()
    return False


def exit_guard(seconds=4.0, wait_for_jobs=120.0):
    """When the GNU Radio window is closed, GNU Radio stops the flowgraph and waits for every block to finish.
    If that wait ever sticks, the window would freeze instead of closing - so after the close is asked for,
    the program is ended outright. Settings are saved first, the data files are only ever read, and a job
    still running (a download, a report) is given up to 'wait_for_jobs' seconds to finish its files first.
    Saved downloads are written to a temporary file and then renamed, so they are never left half-written."""
    app = QtWidgets.QApplication.instance()
    if app is None or SHARED.get("guard"):
        return

    class _Guard(QtCore.QObject):
        def eventFilter(self, obj, ev):
            if ev.type() == QtCore.QEvent.Close and getattr(obj, "top_layout", None) is not None:
                try:
                    w = SHARED.get("window")
                    if w is not None:
                        w.read_station_form()
                except Exception:
                    pass

                def bye():
                    time.sleep(seconds)
                    t_end = time.time() + wait_for_jobs
                    while SHARED.get("busy", 0) > 0 and time.time() < t_end:
                        time.sleep(0.5)
                    os._exit(0)
                threading.Thread(target=bye, daemon=True).start()
            return False
    SHARED["guard"] = _Guard()
    app.installEventFilter(SHARED["guard"])


if HAVE_GR:
    _TAG = pmt.intern("weatherscope")

    class blk(gr.sync_block):
        """WeatherScope V2.6 - the complete weather-station analysis program in one block.

        Stream input  (byte, bold line): stream tags 'weatherscope' = {"cmd": "load"} from the Start Trigger
                      block (also "folder:<path>" and "report:<kind>").
        Stream output (byte, bold line): one tagged item after each load, tag 'weatherscope' = {station, days,
                      first, last, mean_temp_c, rain_total_mm, check_list, files} - e.g. to a Tag Debug block.
        data_folder '' = the folder used last time (choose it with Browse on the Data tab).
        embed = True puts the program inside the GNU Radio window, False = its own window.
        """

        def __init__(self, data_folder="", station_name="My weather station", latitude=52.5, longitude=-1.5, altitude_m=70.0, embed=True):
            gr.sync_block.__init__(self, name="WeatherScope V2.6", in_sig=[np.uint8], out_sig=[np.uint8])
            try:
                self.set_tag_propagation_policy(gr.TPP_DONT)
            except Exception:
                pass
            self._outq, self._lock, self.window = [], threading.Lock(), None
            app = QtWidgets.QApplication.instance() if HAVE_QT else None
            if app is None:              # GNU Radio Companion is only inspecting the block - no window
                return

            class _Cmd(QtCore.QObject):
                go = pyqtSignal(str)
            self._cmd = _Cmd()
            self.window = WeatherScopeWindow(data_folder, station_name, latitude, longitude, altitude_m, MANUAL_HTML, MANUAL_DOCX, "GNU Radio")
            self._cmd.go.connect(self.window.external_command)
            self.window.loaded.connect(self._publish)
            SHARED["window"] = self.window
            place_in_gnuradio_window(self.window, embed)
            exit_guard()

        def _publish(self, d):
            with self._lock:
                self._outq.append(d)

        def work(self, input_items, output_items):
            n = len(input_items[0])
            for t in self.get_tags_in_window(0, 0, n, _TAG):
                try:
                    cmd = json.loads(pmt.symbol_to_string(t.value)).get("cmd", "")
                except Exception:
                    cmd = ""
                if cmd and self.window is not None:
                    self._cmd.go.emit(cmd)
            out = output_items[0]
            out[:n] = 0
            w, k = self.nitems_written(0), 0
            with self._lock:
                while self._outq and k < n:
                    self.add_item_tag(0, w + k, _TAG, pmt.intern(json.dumps(self._outq.pop(0))))
                    out[k] = 1
                    k += 1
            return n


# ----------------------------------------------------------------------
#  Stand-alone program
# ----------------------------------------------------------------------
def main(argv=None):
    import argparse
    ap = argparse.ArgumentParser(description=APP_TITLE)
    ap.add_argument("folder", nargs="?", default="", help="folder with the monthly weather files")
    ap.add_argument("--report", default="", help="no window: make this document and exit (%s)" % "; ".join(REPORT_KINDS))
    ap.add_argument("--format", default="auto", help="auto, html, docx or pptx")
    ap.add_argument("--out", default="", help="folder for the document")
    a = ap.parse_args(argv)
    if a.report:
        if not HAVE_PANDAS:
            print("pandas is needed:  pip install pandas")
            return 1
        matplotlib.use("Agg")
        ds = Dataset(load_settings())
        ds.load_folder(a.folder or ds.settings.get("data_folder", ""))
        load_cached_downloads(ds)
        path, note = write_report(ds, build_report(ds, a.report), a.out or default_output_dir(), a.format)
        print("made", path, note)
        return 0
    if not HAVE_QT or not HAVE_PANDAS:
        print("WeatherScope needs PyQt5, pandas, numpy and matplotlib:  pip install pyqt5 pandas numpy matplotlib scipy xlrd")
        return 1
    app = QtWidgets.QApplication.instance() or QtWidgets.QApplication(sys.argv[:1])
    w = MainWindow(a.folder)
    w.show()
    return app.exec_()


if __name__ == "__main__":
    sys.exit(main())
