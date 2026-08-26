#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Created on Thu Aug 20 11:22:03 2026

@author: antoine.maratray
"""


# ══════════════════════════════════════════════════════════════════════════════
# AUTO-INSTALL — ensures all dependencies are present before anything else runs
# ══════════════════════════════════════════════════════════════════════════════
import subprocess, sys

REQUIRED = [
    "python-pptx",
    "statsbombpy",
    "mplsoccer",
    "matplotlib",
    "scipy",
    "numpy",
    "pandas",
]

def _ensure_deps():
    import importlib
    mapping = {"python-pptx": "pptx"}   # pip name -> import name when different
    missing = []
    for pkg in REQUIRED:
        import_name = mapping.get(pkg, pkg.replace("-","_"))
        try:
            importlib.import_module(import_name)
        except ImportError:
            missing.append(pkg)
    if missing:
        print(f"Installing missing packages: {missing}")
        subprocess.check_call(
            [sys.executable, "-m", "pip", "install", "--quiet"] + missing
        )
        print("  Done.")

_ensure_deps()



# ══════════════════════════════════════════════════════════════════════════════
# CONFIG — edit this block for each new report
# ══════════════════════════════════════════════════════════════════════════════
SB_USER     = "abc@mail.com"
SB_PASS     = "123"

OPP_TEAM    = "Trabzonspor"          # opposition team (exact StatsBomb spelling)
HOME_TEAM   = "Ferencvaros"            # your team

# ── COMPETITIONS ─────────────────────────────────────────────────────────────
# List every competition/season you want in the report.
# The FIRST entry is treated as the PRIMARY competition — it is used for the
# style radar percentile pool and for the "league" labelling on slides.
COMPETITIONS = [
    {"comp_id": 1892,  "season_id": 351},   # domestic league   ← PRIMARY
    {"comp_id": 85, "season_id": 351},   # European competition
]

# Optional: restrict the *season-wide* sample (corners, key passes) to a subset
# of comp_ids. None = use everything in COMPETITIONS.
SEASON_SAMPLE_COMPS = None            # e.g. [2] for domestic-only set pieces

# Short tags used in match labels. Anything not listed is auto-abbreviated.
COMP_SHORT_OVERRIDE = {
    "Premier League":          "PL",
    "Ekstraklasa":             "EKS",
    "Champions League":        "UCL",
    "UEFA Champions League":   "UCL",
    "Europa League":           "UEL",
    "UEFA Europa League":      "UEL",
    "Europa Conference League":"UECL",
    "UEFA Europa Conference League": "UECL",
    "Conference League":       "UECL",
}

DROP_UNPLAYED = True        # exclude fixtures with no result yet (live seasons)
N_MATCHES     = 3           # how many last matches to analyse (across all comps)
MIN_MINUTES   = 60        # minutes floor for the OBV / xG bar charts

# ── HOPS ─────────────────────────────────────────────────────────────────────
# HOPS is read from the EVENTS payload (duel.hops_rating), not from
# player_season_stats. PSS has no HOPS field — the old fuzzy column match was
# silently picking up an aerial win ratio, which is why ratings of exactly 1.00
# were appearing.
HOPS_MIN_DUELS   = 2          # aerial duels contested before a player is shown
HOPS_MAX_PLAYERS = 14         # cap per panel so the slide stays readable
HOPS_AGG         = "mean"     # "mean" across the sample, or "latest" rating
HOPS_INCLUDE_HOME = True      # fetch HOME_TEAM matches for the comparison panel
HOPS_EXCLUDE_GK  = True       # keepers distort an aerial-threat panel

OPP_COLOR   = "#9e2a2b"            # Brown Red — opposition
HOME_COLOR  = "#335c67"            # Dark Slate Grey — home team
PITCH_BG    = "white"
PITCH_LINE  = "black"

OUTPUT_DIR  = "output"
CACHE_DIR   = "cache"

# Back-compat aliases — primary competition
COMP_ID     = COMPETITIONS[0]["comp_id"]
SEASON_ID   = COMPETITIONS[0]["season_id"]
PRIMARY_KEY = (COMPETITIONS[0]["comp_id"], COMPETITIONS[0]["season_id"])

# ══════════════════════════════════════════════════════════════════════════════
# IMPORTS
# ══════════════════════════════════════════════════════════════════════════════
import os, sys, pickle, warnings, re
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patheffects as pe
import matplotlib.cm as cm
from matplotlib.colors import LinearSegmentedColormap
from matplotlib.patches import Circle, Wedge
import matplotlib.patches as mpatches
from mplsoccer import Pitch, VerticalPitch
from scipy.ndimage import gaussian_filter
from statsbombpy import sb

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

warnings.filterwarnings("ignore")

CREDS   = {"user": SB_USER, "passwd": SB_PASS}
SLIDE_W = 13.33
SLIDE_H = 7.5
PANEL_X = SLIDE_W * 0.75   # annotation panel starts at 75%
PANEL_W = SLIDE_W - PANEL_X

# ── Colour palette (Hudl StatsBomb PDF style) ─────────────────
C_RED    = "#9e2a2b"
C_WHITE  = "#FFFFFF"
C_BLACK  = "#000000"
C_BODY   = "#444444"
C_GREY   = "#888888"
C_LGREY  = "#CCCCCC"
C_PANEL  = "#F2F2F2"
C_FOOTER = "#999999"

# ── Populated at fetch time: (comp_id, season_id) -> {name, season, short} ────
COMP_META = {}
RADAR_NOTE = ""      # set by plot_style_radar, used on the radar slide


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 0 — COMPETITION HELPERS
# ══════════════════════════════════════════════════════════════════════════════

_ABBREV_STOP = {"of","the","and","de","del","la","le","du","des"}

def _clean_comp_name(raw):
    """statsbombpy returns 'Country - Competition'. Keep the competition part."""
    s = str(raw)
    if " - " in s:
        s = s.split(" - ", 1)[1]
    return s.strip()

def _abbrev(name):
    if name in COMP_SHORT_OVERRIDE:
        return COMP_SHORT_OVERRIDE[name]
    words = [w for w in re.split(r"[\s\-/]+", name)
             if w and w.lower() not in _ABBREV_STOP]
    if not words:
        return name[:3].upper()
    if len(words) == 1:
        return words[0][:3].upper()
    return "".join(w[0].upper() for w in words)[:4]

def _comp_keys():
    return [(c["comp_id"], c["season_id"]) for c in COMPETITIONS]

def _comp_name(key):
    return COMP_META.get(key, {}).get("name", f"Competition {key[0]}")

def _comp_short(key):
    return COMP_META.get(key, {}).get("short", str(key[0]))

def _comp_season(key):
    return COMP_META.get(key, {}).get("season", str(key[1]))

def _comps_label():
    """'Premier League · Champions League'"""
    return "  ·  ".join(_comp_name(k) for k in _comp_keys())

def _sample_keys():
    """Competition keys used for the season-wide sample."""
    keys = _comp_keys()
    if SEASON_SAMPLE_COMPS is None:
        return keys
    return [k for k in keys if k[0] in SEASON_SAMPLE_COMPS]


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 1 — DATA FETCH (cached)
# ══════════════════════════════════════════════════════════════════════════════

def _pkl(key):
    os.makedirs(CACHE_DIR, exist_ok=True)
    return os.path.join(CACHE_DIR, f"{key}.pkl")

def _cached(key, fn):
    """Cache fn() result to disk. Rejects empty DataFrames (from failed prior fetches)."""
    p = _pkl(key)
    if os.path.exists(p):
        try:
            with open(p, "rb") as f:
                obj = pickle.load(f)
            # Reject empty DataFrames — these are from failed prior runs
            if isinstance(obj, pd.DataFrame) and obj.empty:
                print(f"  [cache empty, re-fetching] {key}")
                os.remove(p)
            else:
                print(f"  [cache] {key}")
                return obj
        except Exception:
            print(f"  [cache corrupt, re-fetching] {key}")
            os.remove(p)
    print(f"  [fetch] {key}")
    data = fn()
    with open(p, "wb") as f:
        pickle.dump(data, f)
    return data


def _load_comp_matches(cid, sid):
    """Fetch one competition's matches, tag it, and register its metadata."""
    df = _cached(f"matches_{cid}_{sid}",
                 lambda: sb.matches(competition_id=cid, season_id=sid, creds=CREDS))
    if df is None or not isinstance(df, pd.DataFrame) or df.empty:
        COMP_META[(cid, sid)] = {"name": f"Competition {cid}",
                                 "season": str(sid),
                                 "short": str(cid)}
        return pd.DataFrame()

    df = df.copy()
    name   = _clean_comp_name(df["competition"].iloc[0]) if "competition" in df.columns else f"Competition {cid}"
    season = str(df["season"].iloc[0]) if "season" in df.columns else str(sid)
    COMP_META[(cid, sid)] = {"name": name, "season": season, "short": _abbrev(name)}

    df["comp_id"]    = cid
    df["season_id"]  = sid
    df["comp_name"]  = name
    df["comp_short"] = COMP_META[(cid, sid)]["short"]
    return df


def _all_matches_raw(keys=None):
    """Matches for every configured competition, concatenated."""
    keys = keys or _comp_keys()
    frames = [_load_comp_matches(cid, sid) for cid, sid in keys]
    frames = [f for f in frames if isinstance(f, pd.DataFrame) and not f.empty]
    if not frames:
        return pd.DataFrame()
    return pd.concat(frames, ignore_index=True)


def _played_matches(df):
    """Drop fixtures that haven't been played — essential for live seasons and
    for European competitions where future rounds are already scheduled."""
    if df.empty or not DROP_UNPLAYED:
        return df
    out = df
    if {"home_score", "away_score"} <= set(out.columns):
        out = out[out["home_score"].notna() & out["away_score"].notna()]
    elif "match_status" in out.columns:
        out = out[out["match_status"].astype(str).str.lower() == "available"]
    if "match_date" in out.columns:
        out = out[pd.to_datetime(out["match_date"]) <= pd.Timestamp.today().normalize()]
    return out


def _opp_matches(keys=None, team=None):
    """All played matches for a team across the given competitions, oldest first."""
    team = team or OPP_TEAM
    df = _all_matches_raw(keys)
    if df.empty:
        return df
    df = df[(df["home_team"] == team) | (df["away_team"] == team)].copy()
    df["match_date"] = pd.to_datetime(df["match_date"])
    df = _played_matches(df)
    df = df.drop_duplicates(subset=["match_id"])
    df["label"] = df.apply(
        lambda r: (f"vs {r['away_team']}" if r["home_team"] == team
                   else f"vs {r['home_team']}") + f" ({r['comp_short']})", axis=1)
    return df.sort_values("match_date")


def fetch_matches():
    """The last N_MATCHES played matches, across ALL configured competitions."""
    team_m = _opp_matches()
    if team_m.empty:
        return team_m
    return team_m.tail(N_MATCHES)


def _fetch_events(match_id: int) -> pd.DataFrame:
    """
    Fetch events — robust version that handles both the pd.concat crash in
    newer pandas AND Hudl StatsBomb API version routing issues.

    Strategy:
    1. Monkey-patch pd.concat to skip empty frames (fixes the ValueError crash)
    2. Try sb.events() with explicit API versions v8→v11 until one returns data
       (fixes the empty-response issue when endpoint-versions lookup fails)
    3. The version that works is stored so subsequent calls use it directly
    """
    import statsbombpy.sb as _sb_mod

    # Patch pd.concat inside statsbombpy to skip empty DataFrames
    _orig = pd.concat

    def _safe(objs, *a, **kw):
        if isinstance(objs, (list, tuple)):
            objs = [o for o in objs if isinstance(o, pd.DataFrame) and not o.empty]
            if not objs:
                return pd.DataFrame()
        return _orig(objs, *a, **kw)

    pd.concat = _safe
    _sb_mod.pd.concat = _safe

    try:
        # First try: let statsbombpy resolve the version automatically
        df = sb.events(match_id=match_id, creds=CREDS)
        if isinstance(df, pd.DataFrame) and not df.empty:
            return df

        # If empty: the auto-resolved version returned no data.
        # Try explicit versions v8 through v11 until one returns data.
        for ver in ["v8", "v9", "v10", "v11"]:
            try:
                df = sb.events(match_id=match_id, creds=CREDS, version=ver)
                if isinstance(df, pd.DataFrame) and not df.empty:
                    print(f"  [events: version {ver} worked for match {match_id}]")
                    return df
            except Exception:
                continue

        print(f"  WARNING: events {match_id} returned 0 rows on all versions")
        return pd.DataFrame()

    except Exception as e:
        print(f"  WARNING events {match_id}: {e}")
        return pd.DataFrame()
    finally:
        pd.concat = _orig
        _sb_mod.pd.concat = _orig


def _match_record(row):
    return {
        "match_id":   row["match_id"],
        "label":      row["label"],
        "events":     _cached(f"events_{row['match_id']}",
                              lambda m=row["match_id"]: _fetch_events(m)),
        "lineups":    _cached(f"lineups_{row['match_id']}",
                              lambda m=row["match_id"]: sb.lineups(match_id=m, creds=CREDS)),
        "home_team":  row["home_team"],
        "away_team":  row["away_team"],
        "comp_id":    row["comp_id"],
        "season_id":  row["season_id"],
        "comp_name":  row["comp_name"],
        "comp_short": row["comp_short"],
        "match_date": row["match_date"],
    }


def fetch_all_match_data():
    """Last N_MATCHES across all competitions."""
    matches = fetch_matches()
    if matches.empty:
        print(f"  WARNING: no played matches found for {OPP_TEAM}")
        return []
    result = [_match_record(row) for _, row in matches.iterrows()]
    by_comp = matches["comp_short"].value_counts().to_dict()
    print(f"  [recent data] {len(result)} matches — " +
          ", ".join(f"{k}: {v}" for k, v in by_comp.items()))
    return result


def fetch_all_season_match_data():
    """ALL played matches for OPP_TEAM this season across the sample competitions
    — used for corners and key passes."""
    matches = _opp_matches(_sample_keys())
    if matches.empty:
        print(f"  WARNING: no season matches found for {OPP_TEAM}")
        return []
    result = [_match_record(row) for _, row in matches.iterrows()]
    by_comp = matches["comp_short"].value_counts().to_dict()
    print(f"  [season data] {len(result)} matches for {OPP_TEAM} — " +
          ", ".join(f"{k}: {v}" for k, v in by_comp.items()))
    return result


def fetch_team_season_match_data(team):
    """All played matches for an arbitrary team — used for the HOME_TEAM HOPS panel.
    NOTE: this triggers a second full round of event fetches on first run."""
    matches = _opp_matches(_sample_keys(), team=team)
    if matches.empty:
        print(f"  WARNING: no season matches found for {team}")
        return []
    result = [_match_record(row) for _, row in matches.iterrows()]
    print(f"  [season data] {len(result)} matches for {team}")
    return result


def season_sample_breakdown():
    """'Premier League: 24  ·  Champions League: 8' for the title slide."""
    matches = _opp_matches(_sample_keys())
    if matches.empty:
        return ""
    counts = matches.groupby("comp_name").size().sort_values(ascending=False)
    return "  ·  ".join(f"{name}: {n}" for name, n in counts.items())


# ── Player season stats — fetched per competition, then aggregated ────────────
# Columns that must be SUMMED across competitions rather than averaged.
_PSS_SUM_HINTS = ("minutes", "appearances", "90s", "matches_played")
# Columns that must be taken as-is (identifiers, biographical).
_PSS_FIRST_HINTS = ("_id", "birth_date", "name", "position", "nickname",
                    "country", "primary_position", "secondary_position")


def fetch_player_season_stats_raw():
    frames = []
    for cid, sid in _comp_keys():
        df = _cached(f"pss_{cid}_{sid}",
                     lambda c=cid, s=sid: sb.player_season_stats(
                         competition_id=c, season_id=s, creds=CREDS))
        if df is None or not isinstance(df, pd.DataFrame) or df.empty:
            print(f"  WARNING: no player season stats for comp {cid} season {sid}")
            continue
        df = df.copy()
        df["comp_id"]   = cid
        df["season_id"] = sid
        df["comp_name"] = _comp_name((cid, sid))
        frames.append(df)
    if not frames:
        return pd.DataFrame()
    return pd.concat(frames, ignore_index=True)


def aggregate_pss(raw):
    """
    Combine player season stats across competitions.

    Per-90 / ratio metrics are combined as a MINUTES-WEIGHTED mean, so a player
    with 2000 domestic minutes and 300 European minutes is dominated by his
    domestic profile rather than being a straight 50/50 average.

    Caveat worth knowing: for true ratios (aerial win %, HOPS, pass completion)
    the statistically exact weight is the denominator of that ratio — duels
    contested, passes attempted — not minutes. Minutes is a close proxy and is
    the only weight available in the PSS payload.
    """
    if raw is None or raw.empty:
        return raw

    tcol = "team_name"   if "team_name"   in raw.columns else "team"
    ncol = "player_name" if "player_name" in raw.columns else "player"
    if tcol not in raw.columns or ncol not in raw.columns:
        return raw

    # Single competition — nothing to aggregate
    if raw["comp_id"].nunique() <= 1:
        out = raw.copy()
        out["comps_played"] = out["comp_name"]
        return out

    mcol = next((c for c in ["player_season_minutes",
                             "player_season_minutes_played",
                             "minutes"] if c in raw.columns), None)

    num_cols = [c for c in raw.select_dtypes(include=[np.number]).columns
                if c not in (tcol, ncol)]
    obj_cols = [c for c in raw.columns if c not in num_cols and c not in (tcol, ncol)]

    def _is_sum(c):
        return any(h in c for h in _PSS_SUM_HINTS)

    def _is_first(c):
        return any(h in c for h in _PSS_FIRST_HINTS)

    rows = []
    for (team, player), g in raw.groupby([tcol, ncol], dropna=False):
        rec = {tcol: team, ncol: player}

        if mcol is not None:
            w = pd.to_numeric(g[mcol], errors="coerce").fillna(0.0).to_numpy(float)
        else:
            w = np.ones(len(g), dtype=float)
        if w.sum() <= 0:
            w = np.ones(len(g), dtype=float)

        for c in num_cols:
            vals = pd.to_numeric(g[c], errors="coerce").to_numpy(float)
            mask = ~np.isnan(vals)
            if not mask.any():
                rec[c] = np.nan
            elif _is_first(c):
                rec[c] = vals[mask][0]
            elif _is_sum(c):
                rec[c] = float(np.nansum(vals))
            else:
                wt = w[mask]
                rec[c] = float(np.sum(vals[mask] * wt) / (wt.sum() or 1.0))

        for c in obj_cols:
            s = g[c].dropna()
            rec[c] = s.iloc[0] if not s.empty else np.nan

        rec["comps_played"] = " + ".join(
            sorted(str(x) for x in g["comp_name"].dropna().unique()))
        rows.append(rec)

    out = pd.DataFrame(rows)
    print(f"  [pss] aggregated {len(raw)} rows → {len(out)} players "
          f"across {raw['comp_id'].nunique()} competitions"
          + (f" (minutes-weighted on {mcol})" if mcol else " (unweighted — no minutes column)"))
    return out


def fetch_player_season_stats():
    return aggregate_pss(fetch_player_season_stats_raw())


def _pss_minutes_filter(df):
    """Apply MIN_MINUTES so cameo appearances in one competition don't top the bars."""
    if df is None or df.empty or not MIN_MINUTES:
        return df
    mcol = next((c for c in ["player_season_minutes",
                             "player_season_minutes_played",
                             "minutes"] if c in df.columns), None)
    if mcol is None:
        return df
    return df[pd.to_numeric(df[mcol], errors="coerce").fillna(0) >= MIN_MINUTES]


def fetch_team_season_stats():
    """Returns {(comp_id, season_id): DataFrame} — kept separate per competition
    because style percentiles are only meaningful within one league pool."""
    out = {}
    for cid, sid in _comp_keys():
        df = _cached(f"tss_{cid}_{sid}",
                     lambda c=cid, s=sid: sb.team_season_stats(
                         competition_id=c, season_id=s, creds=CREDS))
        if df is not None and isinstance(df, pd.DataFrame) and not df.empty:
            out[(cid, sid)] = df
        else:
            print(f"  WARNING: no team season stats for comp {cid} season {sid}")
    return out


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 2 — SHARED PLOT HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def _safe_team_events(all_match_data, team=None):
    """Concat events from all matches. Returns empty DataFrame gracefully if fetch failed."""
    frames = []
    for md in all_match_data:
        ev = md["events"]
        if ev is None or not isinstance(ev, pd.DataFrame) or ev.empty:
            continue
        if "team" not in ev.columns:
            continue
        if team:
            ev = ev[ev["team"] == team]
        frames.append(ev)
    if not frames:
        return pd.DataFrame()
    return pd.concat(frames, ignore_index=True)

def _unpack_locs(ev):
    """Unpack location columns. Handles three shapes:
      1. list col with real values:   location = [30.5, 42.1]
      2. list col with None values:   location = [None, None]  ← must not crash
      3. pre-flattened numeric cols:  location_0, location_1
    """
    ev = ev.copy()

    def _extract(base, idx):
        flat = f"{base}_{idx}"
        if flat in ev.columns:
            return pd.to_numeric(ev[flat], errors="coerce")
        if base in ev.columns:
            def safe(l):
                try:
                    if not isinstance(l, (list, tuple)) or len(l) <= idx:
                        return np.nan
                    v = l[idx]
                    return float(v) if v is not None else np.nan
                except (TypeError, ValueError):
                    return np.nan
            return ev[base].apply(safe)
        return pd.Series(np.nan, index=ev.index)

    ev["x"]  = _extract("location", 0)
    ev["y"]  = _extract("location", 1)
    # pass_end_location for passes; carry_end_location for carries
    # Use whichever is present per row
    ev["ex"] = _extract("pass_end_location", 0)
    ev["ey"] = _extract("pass_end_location", 1)

    # Fill nulls from carry_end_location
    carry_ex = _extract("carry_end_location", 0)
    carry_ey = _extract("carry_end_location", 1)
    ev["ex"] = ev["ex"].fillna(carry_ex)
    ev["ey"] = ev["ey"].fillna(carry_ey)
    return ev

def _col(ev, *candidates):
    """Return the first column name from candidates that exists in ev."""
    for c in candidates:
        if c in ev.columns:
            return c
    raise KeyError(
        f"None of {candidates} found. Available: {list(ev.columns[:20])}"
    )

# json_normalize (fmt='dict') produces type_name / team_name / player_name.
# Direct sb.events() DataFrame uses type / team / player.
def _type(ev):   return _col(ev, "type_name",           "type")
def _team(ev):   return _col(ev, "team_name",           "team")
def _player(ev): return _col(ev, "player_name",         "player")
def _recip(ev):  return _col(ev, "pass_recipient_name", "pass_recipient")
def _pos(ev):    return _col(ev, "position_name",       "position")
def _ptype(ev):  return _col(ev, "pass_type_name",      "pass_type")
def _pout(ev):   return _col(ev, "pass_outcome_name",   "pass_outcome")
def _sout(ev):   return _col(ev, "shot_outcome_name",   "shot_outcome")

def _hpitch():
    return Pitch(pitch_type="statsbomb", pitch_color=PITCH_BG,
                 line_color=PITCH_LINE, linewidth=1.2, corner_arcs=True)

def _vpitch(half=False):
    return VerticalPitch(pitch_type="statsbomb", pitch_color=PITCH_BG,
                         line_color=PITCH_LINE, linewidth=1.2,
                         corner_arcs=True, half=half)

def _save(fig, name):
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    path = os.path.join(OUTPUT_DIR, name)
    fig.savefig(path, dpi=150, bbox_inches="tight", facecolor=PITCH_BG)
    plt.close(fig)
    print(f"  → {path}")
    return path

def _save_v(fig, name):
    """Save vertical pitch — enforces portrait at correct StatsBomb aspect ratio.
    StatsBomb pitch: 120 x 80 units. VerticalPitch rotates so displayed as 80 wide x 120 tall.
    Aspect = 80:120 = 2:3. At 5 inches wide → 7.5 inches tall.
    """
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    path = os.path.join(OUTPUT_DIR, name)
    # Force correct portrait dimensions regardless of what tight_layout did
    fig.set_size_inches(5.0, 7.5, forward=True)
    fig.subplots_adjust(left=0.02, right=0.98, top=0.98, bottom=0.02)
    fig.savefig(path, dpi=150, facecolor=PITCH_BG)
    plt.close(fig)
    print(f"  → {path}")
    return path

def _save_white(fig, name):
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    path = os.path.join(OUTPUT_DIR, name)
    fig.savefig(path, dpi=150, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print(f"  → {path}")
    return path

def _concat_events(all_match_data):
    return pd.concat([md["events"] for md in all_match_data], ignore_index=True)


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 3 — PASS NETWORK
# Ported directly from match report script — uses jersey numbers, arrows,
# VerticalPitch, same logic as your existing working code.
# ══════════════════════════════════════════════════════════════════════════════

def _build_player_jersey_map(lineups):
    """Build {player_name: jersey_number} from all teams in lineups dict."""
    mapping = {}
    for team_name, lineup_df in lineups.items():
        for _, row in lineup_df.iterrows():
            mapping[row["player_name"]] = row["jersey_number"]
    return mapping

def _process_passes(events_df, player_jersey_mapping):
    """Exact port from your match report: compute avg locations and pass pairs."""
    locations = events_df["location"].apply(
        lambda x: pd.Series(x if isinstance(x, list) else (np.nan, np.nan)))
    pass_end_locations = events_df["pass_end_location"].apply(
        lambda x: pd.Series(x if isinstance(x, list) else (np.nan, np.nan)))
    events_df = events_df.copy()
    events_df["x"]         = locations[0]
    events_df["y"]         = locations[1]
    events_df["pass_end_x"] = pass_end_locations[0]
    events_df["pass_end_y"] = pass_end_locations[1]

    passes = events_df[events_df["type"] == "Pass"].dropna(
        subset=["pass_end_x", "pass_end_y"])
    passes = passes.copy()
    passes["jersey_number"]           = passes["player"].map(player_jersey_mapping)
    passes["recipient_jersey_number"] = passes["pass_recipient"].map(player_jersey_mapping)

    average_locs = passes.groupby("jersey_number").agg(
        x=("x","mean"), y=("y","mean"))
    passes_between = passes.groupby(
        ["jersey_number","recipient_jersey_number"]).size().reset_index(name="pass_count")
    return average_locs, passes_between

def _subs_from_events(events_df, team_name, player_jersey_mapping):
    """Return set of jersey numbers for substitutes (came on during the match)."""
    subs = set()
    mask = (events_df["type"]=="Substitution") & (events_df["team"]==team_name)
    for col in ["substitution_replacement","substitution_replacement_name"]:
        if col in events_df.columns:
            for name in events_df.loc[mask, col].dropna().astype(str).unique():
                if name in player_jersey_mapping:
                    subs.add(player_jersey_mapping[name])
    return subs

def _calculate_line_width(pass_count, min_passes=3, max_passes=40):
    c = max(min(pass_count, max_passes), min_passes)
    return 1 + (9 / (max_passes - min_passes)) * (c - min_passes)

def _calculate_marker_size(pass_count, max_pass_count):
    mn, mx = 100, 800
    max_pass_count = max(1, max_pass_count)
    c = max(min(pass_count, max_pass_count), 0)
    return mn + (mx - mn) / max_pass_count * c

def _plot_arrow_on_vpitch(ax, start_x, start_y, end_x, end_y, pass_count, offset=0.5):
    """Draw offset arrow — exact port from your match report plot_arrow()."""
    dx = start_y - end_y
    dy = end_x - start_x
    perp_dx = -dy; perp_dy = dx
    mag = (perp_dx**2 + perp_dy**2)**0.5 or 1.0
    perp_dx /= mag; perp_dy /= mag
    # rotate for VerticalPitch
    sx, sy = start_y, start_x
    ex, ey = end_y,   end_x
    sx += perp_dx * offset; sy += perp_dy * offset
    ex += perp_dx * offset; ey += perp_dy * offset
    ax.annotate("", xy=(ex, ey), xytext=(sx, sy),
                arrowprops=dict(arrowstyle="-|>",
                                lw=_calculate_line_width(pass_count),
                                color="#242424"),
                zorder=3)

def plot_pass_network(md):
    events  = md["events"]
    lineups = md["lineups"]
    mid     = md["match_id"]

    player_jersey_mapping = _build_player_jersey_map(lineups)

    # Guard: if events is empty (fetch failed), draw blank pitch
    if events.empty or "team" not in events.columns:
        pitch = VerticalPitch(pitch_type="statsbomb", pitch_color=PITCH_BG,
                              line_color=PITCH_LINE, linewidth=1.2)
        fig, ax = pitch.draw(figsize=(4.0, 6.0))
        fig.patch.set_facecolor(PITCH_BG)
        ax.text(40, 60, "No data", color="#888888", ha="center", va="center", fontsize=12)
        path = os.path.join(OUTPUT_DIR, f"pass_network_{mid}.png")
        os.makedirs(OUTPUT_DIR, exist_ok=True)
        fig.savefig(path, dpi=150, bbox_inches="tight", facecolor=PITCH_BG)
        plt.close(fig)
        print(f"  → {path} (blank — no events)")
        return path

    # Filter to opposition team
    team_events = events[events["team"] == OPP_TEAM]
    subs        = _subs_from_events(events, OPP_TEAM, player_jersey_mapping)

    avg_locs, passes_between = _process_passes(team_events, player_jersey_mapping)

    pitch = VerticalPitch(pitch_type="statsbomb", pitch_color=PITCH_BG,
                          line_color=PITCH_LINE, linewidth=1.2,
                          corner_arcs=True, stripe=False)
    fig, ax = pitch.draw(figsize=(4.0, 6.0))
    fig.patch.set_facecolor(PITCH_BG)

    MIN_PASSES = 3
    if not avg_locs.empty and not passes_between.empty:
        max_pass_count = max(1, passes_between["pass_count"].max())

        # Draw arrows
        for _, row in passes_between.iterrows():
            if row["pass_count"] < MIN_PASSES: continue
            jn1 = row["jersey_number"]; jn2 = row["recipient_jersey_number"]
            if jn1 not in avg_locs.index or jn2 not in avg_locs.index: continue
            s = avg_locs.loc[jn1]; e = avg_locs.loc[jn2]
            _plot_arrow_on_vpitch(ax, s["x"], s["y"], e["x"], e["y"], row["pass_count"])

        # Draw nodes
        for jersey_number, row in avg_locs.iterrows():
            total_passes = passes_between[
                passes_between["jersey_number"]==jersey_number]["pass_count"].sum()
            size   = _calculate_marker_size(total_passes, max_pass_count)
            marker = "s" if jersey_number in subs else "o"
            ax.scatter(row["y"], row["x"], s=size, marker=marker,
                       color=OPP_COLOR, edgecolors="black", linewidths=2, zorder=4)
            ax.text(row["y"], row["x"], str(jersey_number),
                    color="white", fontsize=14, ha="center", va="center",
                    fontweight="bold", zorder=5)

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    path = os.path.join(OUTPUT_DIR, f"pass_network_{mid}.png")
    fig.savefig(path, dpi=150, bbox_inches="tight", facecolor=PITCH_BG)
    plt.close(fig)
    print(f"  → {path}")
    return path

# ══════════════════════════════════════════════════════════════════════════════
# SECTION 4 — STYLE RADAR
# ══════════════════════════════════════════════════════════════════════════════

RADAR_METRICS = [
    ("team_season_possession",               "Possession%",          False),
    ("team_season_pressures_opposition_half","Pressures in\nOpp Half",False),
    ("team_season_ppda",                     "Passes/\nDef Action",  True),
    ("team_season_defensive_distance",       "Defensive\nDistance",  True),
    ("team_season_gk_pass_distance",         "GK Pass\nLength",     False),
    ("team_season_deep_progressions_pg",     "Deep\nProgressions",  False),
    ("team_season_box_cross_ratio",          "Box\nCrosses",        False),
    ("team_season_sp_xg",                    "Set Piece\nxG",       False),
    ("team_season_pace_towards_goal",        "Pace Towards\nGoal",  False),
]

def _pct_rank(val, arr, lower_better=False):
    a = np.array([v for v in arr if v is not None and not np.isnan(v)])
    if len(a)==0 or np.isnan(val): return 0.5
    r = np.mean(a <= val)
    return 1-r if lower_better else r

def _team_row(df, team):
    col = "team_name" if "team_name" in df.columns else "team"
    rows = df[df[col]==team]
    return rows.iloc[0] if not rows.empty else None

def _team_row_any(tss_by_comp, team):
    """Find a team's season-stats row, preferring the PRIMARY competition.

    Percentile ranks are only meaningful inside a single competition's pool, so
    each team is ranked against the league it actually plays in — never against
    a merged domestic + European pool.
    """
    keys = [PRIMARY_KEY] + [k for k in tss_by_comp if k != PRIMARY_KEY]
    for k in keys:
        df = tss_by_comp.get(k)
        if df is None or df.empty:
            continue
        row = _team_row(df, team)
        if row is not None:
            return row, k
    return None, None

def plot_style_radar(tss_by_comp):
    global RADAR_NOTE
    n      = len(RADAR_METRICS)
    angles = [2*np.pi*i/n for i in range(n)]

    radar, raw, srcs = {}, {}, {}
    for team in [OPP_TEAM, HOME_TEAM]:
        row, key = _team_row_any(tss_by_comp, team)
        srcs[team] = key
        pool = tss_by_comp.get(key) if key else None
        rv, pv = [], []
        for field, _, lower in RADAR_METRICS:
            if row is None or pool is None or field not in pool.columns \
               or pd.isna(row.get(field, np.nan)):
                rv.append(float("nan")); pv.append(0.5)
            else:
                v = float(row[field])
                rv.append(v)
                pv.append(_pct_rank(v, pool[field].dropna().tolist(), lower))
        raw[team], radar[team] = rv, pv

    # Note explaining which pool each team is ranked against
    parts = []
    for team in [OPP_TEAM, HOME_TEAM]:
        k = srcs.get(team)
        parts.append(f"{team}: {_comp_name(k) if k else 'no data'}")
    RADAR_NOTE = "Percentiles vs league peers — " + "  ·  ".join(parts)

    fig, ax = plt.subplots(figsize=(6.2, 6.2), subplot_kw={"projection":None})
    fig.patch.set_facecolor("white"); ax.set_facecolor("white")
    ax.set_xlim(-1.52,1.52); ax.set_ylim(-1.52,1.52)
    ax.set_aspect("equal"); ax.axis("off")

    # Grid rings + spokes
    for r in [0.25,0.5,0.75,1.0]:
        xs = [r*np.cos(a) for a in angles+[angles[0]]]
        ys = [r*np.sin(a) for a in angles+[angles[0]]]
        ax.plot(xs, ys, color="#DDDDDD", lw=0.8, zorder=1)
    for a in angles:
        ax.plot([0,np.cos(a)],[0,np.sin(a)], color="#DDDDDD", lw=0.8, zorder=1)

    # Polygons
    colors = {OPP_TEAM: OPP_COLOR, HOME_TEAM: HOME_COLOR}
    for team, vals in radar.items():
        col_t = colors.get(team,"#888888")
        v = np.array(vals+[vals[0]])
        a = np.array(angles+[angles[0]])
        x, y = v*np.cos(a), v*np.sin(a)
        ax.plot(x, y, color=col_t, lw=2.5, zorder=3, label=team)
        ax.fill(x, y, color=col_t, alpha=0.18, zorder=2)

        # raw value labels on spoke
        for i, (rv, ang) in enumerate(zip(raw[team], angles)):
            pv = vals[i]
            if np.isnan(rv): continue
            r_label = pv + 0.09
            tx, ty  = r_label*np.cos(ang), r_label*np.sin(ang)
            fmt = f"{rv:.1f}" if abs(rv)>=1 else f"{rv:.2f}"
            ax.text(tx, ty, fmt, ha="center", va="center", fontsize=6.5,
                    color=col_t, fontweight="bold")

    # Axis labels
    for lbl, ang in zip([m[1] for m in RADAR_METRICS], angles):
        x = 1.25*np.cos(ang); y = 1.25*np.sin(ang)
        ha = "center"
        if np.cos(ang)>0.15: ha="left"
        elif np.cos(ang)<-0.15: ha="right"
        ax.text(x, y, lbl, ha=ha, va="center", fontsize=8.5,
                color="#333333", fontweight="bold", multialignment="center")

    handles = [mpatches.Patch(
                   color=colors.get(t,"grey"),
                   label=f"{t} ({_comp_short(srcs[t])})" if srcs.get(t) else t)
               for t in [OPP_TEAM, HOME_TEAM]]
    ax.legend(handles=handles, loc="lower center",
              bbox_to_anchor=(0.5,-0.05), ncol=2,
              frameon=False, fontsize=9)

    plt.tight_layout(pad=0.2)
    return _save_white(fig, "style_radar.png")


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 5 — IN-POSSESSION PLOTS
# ══════════════════════════════════════════════════════════════════════════════

# ── GK distribution ──────────────────────────────────────────────────────────
def plot_gk_distribution(all_match_data):
    all_ev = _safe_team_events(all_match_data, team=OPP_TEAM)
    if all_ev.empty: return ["",""]  # no data
    all_ev = _unpack_locs(all_ev.copy())
    gk = all_ev[all_ev[_type(all_ev)]=="Pass"].copy()
    if "position_name" in gk.columns or "position" in gk.columns:
        gk = gk[gk[_pos(gk)].astype(str).str.contains("Goalkeeper", na=False)]

    def make_panel(df, fname):
        df = df.dropna(subset=["x","y","ex","ey"])
        # Vertical full pitch — GK at bottom, passes go upward
        pitch = VerticalPitch(pitch_type="statsbomb", pitch_color=PITCH_BG,
                              line_color=PITCH_LINE, linewidth=1.2, corner_arcs=True)
        fig, ax = pitch.draw(figsize=(4.0, 6.0))
        fig.patch.set_facecolor(PITCH_BG)
        ok  = df[df[_pout(df)].isna()]    if "pass_outcome_name" in df.columns or "pass_outcome" in df.columns else df
        bad = df[~df[_pout(df)].isna()]   if "pass_outcome_name" in df.columns or "pass_outcome" in df.columns else pd.DataFrame()
        if not ok.empty:
            pitch.lines(ok["x"],ok["y"],ok["ex"],ok["ey"],
                        ax=ax, color="#9e2a2b", lw=2, comet=True, alpha=0.85, zorder=3)
        if not bad.empty:
            pitch.lines(bad["x"],bad["y"],bad["ex"],bad["ey"],
                        ax=ax, color="#e09f3e", lw=1.5, comet=True, alpha=0.75, zorder=3)
        return _save_v(fig, fname)

    if "pass_type_name" in gk.columns or "pass_type" in gk.columns:
        gk_type = gk.get("pass_type", pd.Series(dtype=str))
        goal_kicks = gk[gk[_ptype(gk)].astype(str).str.contains("Goal Kick", na=False)]
        open_play  = gk[~gk[_ptype(gk)].astype(str).str.contains("Goal Kick", na=False)]
    else:
        goal_kicks = gk; open_play = gk

    return [make_panel(goal_kicks, "gk_goalkick.png"),
            make_panel(open_play,  "gk_openplay.png")]


# ── Build-up play ─────────────────────────────────────────────────────────────
# Build-up zones: positions and spatial filters per zone
BUILD_UP_ZONES = {
    "Left":    {"positions": ["Left Back","Left Wing Back"],
                "x_min": 0, "x_max": 60, "y_min": 0,  "y_max": 35},   # wide left channel
    "Central": {"positions": ["Center Back","Left Center Back","Right Center Back"],
                "x_min": 0, "x_max": 55, "y_min": 30, "y_max": 50},   # central zone outside box
    "Right":   {"positions": ["Right Back","Right Wing Back"],
                "x_min": 0, "x_max": 60, "y_min": 45, "y_max": 80},   # wide right channel
}

def plot_buildup(all_match_data):
    all_ev = _safe_team_events(all_match_data, team=OPP_TEAM)
    if all_ev.empty: return ["","",""]
    all_ev = _unpack_locs(all_ev.copy())
    passes = all_ev[all_ev[_type(all_ev)]=="Pass"].dropna(subset=["x","y","ex","ey"])

    paths = []
    for zone, cfg in BUILD_UP_ZONES.items():
        df = passes.copy()
        # Filter by position
        if "position_name" in df.columns or "position" in df.columns:
            df = df[df[_pos(df)].isin(cfg["positions"])]
        # Filter by spatial zone (origin of pass)
        df = df[(df["x"]>=cfg["x_min"]) & (df["x"]<=cfg["x_max"]) &
                (df["y"]>=cfg["y_min"]) & (df["y"]<=cfg["y_max"])]

        ok  = df[df[_pout(df)].isna()]  if "pass_outcome_name" in df.columns or "pass_outcome" in df.columns else df
        bad = df[~df[_pout(df)].isna()] if "pass_outcome_name" in df.columns or "pass_outcome" in df.columns else pd.DataFrame()
        pitch = VerticalPitch(pitch_type="statsbomb", pitch_color=PITCH_BG,
                              line_color=PITCH_LINE, linewidth=1.2, corner_arcs=True)
        fig, ax = pitch.draw(figsize=(4.0, 6.0))
        fig.patch.set_facecolor(PITCH_BG)
        if not ok.empty:
            pitch.lines(ok["x"],ok["y"],ok["ex"],ok["ey"],
                        ax=ax, color="#9e2a2b", lw=2, comet=True, alpha=0.8, zorder=3)
        if not bad.empty:
            pitch.lines(bad["x"],bad["y"],bad["ex"],bad["ey"],
                        ax=ax, color="#e09f3e", lw=1.5, comet=True, alpha=0.7, zorder=3)
        paths.append(_save_v(fig, f"buildup_{zone.lower()}.png"))
    return paths


# ── Box entries ───────────────────────────────────────────────────────────────
def plot_box_entries(all_match_data):
    """
    Successful box entries only.
    Panel 1 — passes into box (Brown Red) vs carries into box (Honey Bronze), both successful.
    Panel 2 — heatmap of origins of all successful entries.
    """
    all_ev = _safe_team_events(all_match_data, team=OPP_TEAM)
    if all_ev.empty: return ["",""]
    all_ev = _unpack_locs(all_ev.copy())

    tc = _type(all_ev)
    has_outcome = "pass_outcome_name" in all_ev.columns or "pass_outcome" in all_ev.columns

    def _successful(df):
        """Keep only successful actions: pass_outcome null = completed, carry has no outcome."""
        if has_outcome and "pass_outcome_name" in df.columns or "pass_outcome" in df.columns:
            return df[df[_pout(df)].isna()]
        return df

    # Successful passes into box
    passes = all_ev[all_ev[tc]=="Pass"].dropna(subset=["x","y","ex","ey"])
    passes = passes[(passes["ex"]>=102)&(passes["ey"]>=18)&(passes["ey"]<=62)]
    passes = _successful(passes)

    # Successful carries into box (carries have no outcome column — all are successful)
    carries = all_ev[all_ev[tc]=="Carry"].dropna(subset=["x","y","ex","ey"])
    carries = carries[(carries["ex"]>=102)&(carries["ey"]>=18)&(carries["ey"]<=62)]

    COLOR_PASS  = "#9e2a2b"   # Brown Red — passes
    COLOR_CARRY = "#e09f3e"   # Honey Bronze — carries

    # Panel 1 — passes (Brown Red) and carries (Honey Bronze) into box
    pitch1 = _vpitch()
    fig1, ax1 = pitch1.draw(figsize=(4.0, 6.0))
    fig1.patch.set_facecolor(PITCH_BG)
    if not passes.empty:
        pitch1.lines(passes["x"],passes["y"],passes["ex"],passes["ey"],
                     ax=ax1, color=COLOR_PASS, lw=2, comet=True, alpha=0.80, zorder=3)
    if not carries.empty:
        pitch1.lines(carries["x"],carries["y"],carries["ex"],carries["ey"],
                     ax=ax1, color=COLOR_CARRY, lw=2, comet=True, alpha=0.80, zorder=4)
    ax1.scatter([],[], color=COLOR_PASS,  s=40, label=f"Pass ({len(passes)})")
    ax1.scatter([],[], color=COLOR_CARRY, s=40, label=f"Carry ({len(carries)})")
    ax1.legend(loc="lower left", fontsize=7, frameon=False)
    p1 = _save_v(fig1, "box_entries_passes.png")

    # Panel 2 — heatmap of origins of ALL successful entries
    all_ok = pd.concat([passes, carries], ignore_index=True) if (not passes.empty or not carries.empty) else pd.DataFrame()
    pitch2 = _vpitch()
    fig2, ax2 = pitch2.draw(figsize=(4.0, 6.0))
    fig2.patch.set_facecolor(PITCH_BG)
    if not all_ok.empty:
        from matplotlib.colors import LinearSegmentedColormap as _LSC
        cmap = _LSC.from_list("box_orig", ["#FFFFFF", OPP_COLOR])
        bs = pitch2.bin_statistic(all_ok["x"], all_ok["y"], statistic="count", bins=(12,8))
        pitch2.heatmap(bs, ax=ax2, cmap=cmap, vmin=0, alpha=0.85)
    p2 = _save_v(fig2, "box_entries_origins.png")
    return [p1, p2]


# ── Key passes — last pass before shot ────────────────────────────────────────
def plot_key_passes(all_match_data):
    """
    Key passes = passes with pass_shot_assist=True (last pass before a shot).
    Shows top 3 creators with their pass maps.
    """
    all_ev = _safe_team_events(all_match_data, team=OPP_TEAM)
    if all_ev.empty: return []
    all_ev = _unpack_locs(all_ev.copy())

    passes = all_ev[all_ev[_type(all_ev)]=="Pass"].dropna(subset=["x","y","ex","ey"])

    # pass_shot_assist is the correct StatsBomb field for "last pass before shot"
    kp_col = next((c for c in ["pass_shot_assist","pass_key_pass"] if c in passes.columns), None)
    if kp_col:
        kp = passes[passes[kp_col].fillna(False)==True]
    else:
        kp = passes  # fallback: show all passes

    if kp.empty: return []

    pc = _player(kp)
    top3 = kp.groupby(pc).size().nlargest(3).index.tolist()

    paths = []
    for player in top3:
        pdf = kp[kp[pc]==player].copy()
        pitch = _vpitch()   # vertical pitch
        fig, ax = pitch.draw(figsize=(4.0, 6.0))
        fig.patch.set_facecolor(PITCH_BG)
        pitch.lines(pdf["x"],pdf["y"],pdf["ex"],pdf["ey"],
                    ax=ax, color=OPP_COLOR, lw=2.5, comet=True, alpha=0.85, zorder=3)
        # dot at receive location
        pitch.scatter(pdf["ex"], pdf["ey"], ax=ax, s=40,
                      color=OPP_COLOR, edgecolors="black", linewidths=0.8, zorder=4)
        surname = player.split()[-1]
        n = len(pdf)
        ax.text(1, 79, f"{surname} — {n} key passes",
                color=OPP_COLOR, fontsize=9, fontweight="bold",
                ha="left", va="top",
                path_effects=[pe.withStroke(linewidth=2.5, foreground="white")])
        plt.tight_layout(pad=0.3)
        paths.append(_save_v(fig, f"kp_{player.replace(' ','_')}.png"))
    return paths


# ── OBV bars — from player_season_stats ───────────────────────────────────────
def plot_obv_bars(pss):
    """
    Pass OBV and Dribble & Carry OBV from player_season_stats.
    Tries multiple likely field name variants from StatsBomb's PSS schema.
    """
    paths = []
    if pss is None or pss.empty: return paths

    tcol = "team_name" if "team_name" in pss.columns else "team"
    df = pss[pss[tcol]==OPP_TEAM].copy() if tcol in pss.columns else pss.copy()
    df = _pss_minutes_filter(df)
    if df.empty: return paths

    # StatsBomb PSS field name variants (json_normalize produces these)
    PASS_OBV_CANDIDATES = [
        "player_season_obv_90",
        "player_season_obv_pass_net",
        "player_season_obv_pass",
        "obv_90", "obv_pass_net", "obv_pass",
    ]
    DC_OBV_CANDIDATES = [
        "player_season_obv_dribble_carry_90",
        "player_season_obv_dribble_carry_net",
        "player_season_obv_dribble_carry",
        "obv_dribble_carry_90", "obv_dribble_carry_net", "obv_dribble_carry",
    ]
    NAME_COL = next((c for c in ["player_name","player"] if c in df.columns), None)

    for candidates, label, fname in [
        (PASS_OBV_CANDIDATES, "OBV per 90", "obv_pass"),
        (DC_OBV_CANDIDATES,   "Dribble & Carry OBV", "obv_dribble"),
    ]:
        col = next((c for c in candidates if c in df.columns), None)
        if col is None: continue

        d = df.dropna(subset=[col]).nlargest(10, col).copy()
        if d.empty: continue
        d["label"] = d[NAME_COL].apply(lambda n: n.split()[-1]) if NAME_COL else d.index.astype(str)
        d = d.sort_values(col)   # ascending so largest bar is at top

        fig, ax = plt.subplots(figsize=(4.5, 4.2))
        fig.patch.set_facecolor("white"); ax.set_facecolor("white")
        # Pink gradient: darkest = largest value
        import matplotlib.colors as mc
        r,g,b = mc.to_rgb(OPP_COLOR)
        bar_colors = [(r*(0.4+0.6*i/(len(d)-1 or 1))+(1-0.4-0.6*i/(len(d)-1 or 1)),
                       g*(0.4+0.6*i/(len(d)-1 or 1))+(1-0.4-0.6*i/(len(d)-1 or 1)),
                       b*(0.4+0.6*i/(len(d)-1 or 1))+(1-0.4-0.6*i/(len(d)-1 or 1)))
                      for i in range(len(d))]
        bars = ax.barh(d["label"], d[col], color=bar_colors, edgecolor="white", linewidth=0.3)
        # value labels inside bars
        for bar, val in zip(bars, d[col]):
            if val > 0:
                ax.text(val*0.95, bar.get_y()+bar.get_height()/2,
                        f"{val:.2f}", color="white", fontsize=8,
                        ha="right", va="center", fontweight="bold")
        ax.set_xlabel(label, fontsize=9, color="#444444")
        ax.tick_params(axis="y", labelsize=9); ax.tick_params(axis="x", labelsize=8)
        for sp in ["top","right"]: ax.spines[sp].set_visible(False)
        plt.tight_layout(pad=0.5)
        paths.append(_save_white(fig, f"{fname}.png"))
    return paths


# ── xG bars — from player_season_stats ────────────────────────────────────────
def plot_xg_bars(pss):
    """npxG per 90 from player_season_stats with pink gradient bars."""
    if pss is None or pss.empty: return []

    tcol = "team_name" if "team_name" in pss.columns else "team"
    df   = pss[pss[tcol]==OPP_TEAM].copy() if tcol in pss.columns else pss.copy()
    df   = _pss_minutes_filter(df)
    if df.empty: return []

    XG_CANDIDATES = [
        "player_season_np_xg_per_90",
        "player_season_np_xg_90",
        "player_season_xg_per_90",
        "player_season_xg_90",
        "np_xg_per_90", "xg_per_90",
    ]
    col = next((c for c in XG_CANDIDATES if c in df.columns), None)
    if col is None:
        print(f"  xG: no column found. Available: {[c for c in df.columns if 'xg' in c.lower()]}")
        return []

    NAME_COL = next((c for c in ["player_name","player"] if c in df.columns), None)
    d = df.dropna(subset=[col]).nlargest(10, col).copy()
    if d.empty: return []
    d["label"] = d[NAME_COL].apply(lambda n: n.split()[-1]) if NAME_COL else d.index.astype(str)
    d = d.sort_values(col)

    import matplotlib.colors as mc
    r,g,b = mc.to_rgb(OPP_COLOR)
    bar_colors = [(r*(0.4+0.6*i/(len(d)-1 or 1))+(1-0.4-0.6*i/(len(d)-1 or 1)),
                   g*(0.4+0.6*i/(len(d)-1 or 1))+(1-0.4-0.6*i/(len(d)-1 or 1)),
                   b*(0.4+0.6*i/(len(d)-1 or 1))+(1-0.4-0.6*i/(len(d)-1 or 1)))
                  for i in range(len(d))]

    fig, ax = plt.subplots(figsize=(4.5, 4.2))
    fig.patch.set_facecolor("white"); ax.set_facecolor("white")
    bars = ax.barh(d["label"], d[col], color=bar_colors, edgecolor="white", linewidth=0.3)
    for bar, val in zip(bars, d[col]):
        if val > 0:
            ax.text(val*0.95, bar.get_y()+bar.get_height()/2,
                    f"{val:.2f}", color="white", fontsize=8,
                    ha="right", va="center", fontweight="bold")
    ax.set_xlabel("npxG per 90", fontsize=9, color="#444444")
    ax.tick_params(axis="y", labelsize=9); ax.tick_params(axis="x", labelsize=8)
    for sp in ["top","right"]: ax.spines[sp].set_visible(False)
    plt.tight_layout(pad=0.5)
    return [_save_white(fig, "xg_bars.png")]


# ── Shot map — xG colour scale, square for goals ──────────────────────────────
def plot_shot_map(all_match_data, team, fname):
    """
    Colour = xG on a white→red gradient.
    Marker: square (s) for goals, circle (o) for non-goals.
    Fixed size so patterns are readable.
    """
    all_ev = _safe_team_events(all_match_data)
    if all_ev.empty: return ""
    all_ev = _unpack_locs(all_ev.copy())
    shots  = all_ev[(all_ev[_type(all_ev)]=="Shot") & (all_ev[_team(all_ev)]==team)].copy()

    pitch = _vpitch(half=True)
    fig, ax = pitch.draw(figsize=(5.0, 5.5))
    fig.patch.set_facecolor(PITCH_BG)

    if not shots.empty:
        xg_col  = next((c for c in ["shot_statsbomb_xg","shot_xg","shot_statsbomb_xg_x"] if c in shots.columns), None)
        sout    = _sout(shots)
        import matplotlib.colors as mc
        cmap    = mc.LinearSegmentedColormap.from_list("xg_cmap", ["#fff3b0","#e09f3e","#9e2a2b"])

        goals_list = []
        for _, s in shots.iterrows():
            xg   = float(s[xg_col]) if xg_col and pd.notna(s[xg_col]) else 0.05
            goal = str(s.get(sout, s.get("shot_outcome",""))) == "Goal"
            c    = cmap(min(xg/0.5, 1.0))
            if goal:
                goals_list.append((s["y"], s["x"], c))
            else:
                ax.scatter(s["y"], s["x"], s=140, marker="o", color=c,
                           edgecolors="#333333", linewidths=1.0, alpha=0.85, zorder=4)
        # Draw goals last so they sit on top, with cyan outline
        for gy, gx, gc in goals_list:
            ax.scatter(gy, gx, s=180, marker="s", color=gc,
                       edgecolors="#00b4d8", linewidths=1.2, alpha=1.0, zorder=6)

        # Summary stats
        if xg_col:
            total_xg = shots[xg_col].sum()
            goals    = (shots[sout].astype(str)=="Goal").sum()
            ax.text(40, 62, f"{int(goals)}G  |  {shots.shape[0]} shots  |  {total_xg:.2f} xG",
                    ha="center", va="center", fontsize=9, fontweight="bold", color="#333333",
                    path_effects=[pe.withStroke(linewidth=3, foreground="white")])

        # Colour bar legend
        from matplotlib.cm import ScalarMappable
        from matplotlib.colors import Normalize
        sm  = ScalarMappable(cmap=cmap, norm=Normalize(0, 0.5))
        sm.set_array([])
        cb  = fig.colorbar(sm, ax=ax, orientation="horizontal", fraction=0.04, pad=0.01, shrink=0.5)
        cb.set_label("xG", fontsize=7)
        cb.ax.tick_params(labelsize=7)

    plt.tight_layout(pad=0.2)
    return _save(fig, fname)



def plot_shot_map_conceded(all_match_data, fname):
    """Shots AGAINST OPP_TEAM — taken by any opponent across all matches."""
    all_ev = _safe_team_events(all_match_data)   # all teams
    if all_ev.empty: return ""
    all_ev = _unpack_locs(all_ev.copy())
    tc = _team(all_ev)
    # Shots by teams that are NOT OPP_TEAM (i.e. shots against OPP_TEAM)
    shots = all_ev[
        (all_ev[_type(all_ev)]=="Shot") & (all_ev[tc]!=OPP_TEAM)
    ].copy()

    pitch = _vpitch(half=True)
    fig, ax = pitch.draw(figsize=(5.0, 5.5))
    fig.patch.set_facecolor(PITCH_BG)

    if not shots.empty:
        xg_col = next((c for c in ["shot_statsbomb_xg","shot_xg"] if c in shots.columns), None)
        sout   = _sout(shots)
        import matplotlib.colors as mc
        cmap   = mc.LinearSegmentedColormap.from_list("xg_cmap", ["#fff3b0","#e09f3e","#9e2a2b"])

        goals_list2 = []
        for _, s in shots.iterrows():
            xg   = float(s[xg_col]) if xg_col and pd.notna(s[xg_col]) else 0.05
            goal = str(s.get(sout, s.get("shot_outcome",""))) == "Goal"
            c    = cmap(min(xg/0.5, 1.0))
            if goal:
                goals_list2.append((s["y"], s["x"], c))
            else:
                ax.scatter(s["y"], s["x"], s=140, marker="o", color=c,
                           edgecolors="#333333", linewidths=1.0, alpha=0.85, zorder=4)
        for gy, gx, gc in goals_list2:
            ax.scatter(gy, gx, s=180, marker="s", color=gc,
                       edgecolors="#00b4d8", linewidths=1.2, alpha=1.0, zorder=6)

        if xg_col:
            total_xg = shots[xg_col].sum()
            goals    = (shots[sout].astype(str)=="Goal").sum()
            ax.text(40, 62, f"{int(goals)}G  |  {shots.shape[0]} shots  |  {total_xg:.2f} xG",
                    ha="center", va="center", fontsize=9, fontweight="bold", color="#333333",
                    path_effects=[pe.withStroke(linewidth=3, foreground="white")])
        from matplotlib.cm import ScalarMappable
        from matplotlib.colors import Normalize
        sm = ScalarMappable(cmap=cmap, norm=Normalize(0, 0.5))
        sm.set_array([])
        cb = fig.colorbar(sm, ax=ax, orientation="horizontal", fraction=0.04, pad=0.01, shrink=0.5)
        cb.set_label("xG", fontsize=7); cb.ax.tick_params(labelsize=7)

    plt.tight_layout(pad=0.2)
    return _save(fig, fname)


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 6 — OUT-OF-POSSESSION PLOTS
# ══════════════════════════════════════════════════════════════════════════════

def plot_defensive_activity(all_match_data):
    """
    Large-block heatmap (6×5 bins) of defensive actions — easy to read.
    Uses a white→red colourmap normalised per column.
    """
    all_ev = _safe_team_events(all_match_data, team=OPP_TEAM)
    if all_ev.empty: return ""
    all_ev = _unpack_locs(all_ev.copy())
    def_types = ["Pressure","Tackle","Interception","Clearance","Block","Foul Committed"]
    df = all_ev[all_ev[_type(all_ev)].isin(def_types)].dropna(subset=["x","y"])

    pitch = _hpitch()
    fig, ax = pitch.draw(figsize=(9.0, 5.5))
    fig.patch.set_facecolor(PITCH_BG)

    if not df.empty:
        from matplotlib.colors import LinearSegmentedColormap as _LSC
        cmap = _LSC.from_list("def_map", ["#fff3b0", "#e09f3e", "#9e2a2b"])
        # Large bins: 6 longitudinal × 5 lateral → big readable blocks
        bs = pitch.bin_statistic(df["x"], df["y"], statistic="count", bins=(6, 5))
        arr = bs["statistic"].astype(float)
        # Normalise globally (not per-column) for clear contrast
        arr_norm = arr / arr.max() if arr.max() > 0 else arr
        bs_norm = dict(bs); bs_norm["statistic"] = arr_norm
        pitch.heatmap(bs_norm, ax=ax, cmap=cmap, vmin=0, vmax=1, alpha=0.9)
        # Label each block with count
        bs_count = dict(bs); bs_count["statistic"] = arr.astype(int)
        pitch.label_heatmap(bs_count, ax=ax, color="#333333", fontsize=11,
                             ha="center", va="center", fontweight="bold",
                             str_format="{:.0f}", exclude_zeros=True)
    plt.tight_layout(pad=0.3)
    return _save(fig, "defensive_activity.png")


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 7 — SET PIECE PLOTS
# ══════════════════════════════════════════════════════════════════════════════

def plot_indirect_fk(all_match_data):
    """Only indirect FKs aimed towards the box (end x >= 80)."""
    all_ev = _safe_team_events(all_match_data, team=OPP_TEAM)
    if all_ev.empty: return ""
    all_ev = _unpack_locs(all_ev.copy())

    has_ptype = "pass_type_name" in all_ev.columns or "pass_type" in all_ev.columns
    if not has_ptype: return ""

    fk = all_ev[
        (all_ev[_type(all_ev)]=="Pass") &
        (all_ev[_ptype(all_ev)].astype(str).str.contains("Free Kick", na=False))
    ].dropna(subset=["x","y","ex","ey"])

    # Filter: only into or towards the box (ex >= 80)
    fk = fk[fk["ex"] >= 80]
    if fk.empty: return ""

    has_outcome = "pass_outcome_name" in fk.columns or "pass_outcome" in fk.columns
    ok  = fk[fk[_pout(fk)].isna()]  if has_outcome else fk
    bad = fk[~fk[_pout(fk)].isna()] if has_outcome else pd.DataFrame()

    pitch = _hpitch()
    fig, ax = pitch.draw(figsize=(7.5, 4.5))
    fig.patch.set_facecolor(PITCH_BG)
    if not ok.empty:
        pitch.lines(ok["x"],ok["y"],ok["ex"],ok["ey"],
                    ax=ax, color="#9e2a2b", lw=2, comet=True, alpha=0.85, zorder=3)
    if not bad.empty:
        pitch.lines(bad["x"],bad["y"],bad["ex"],bad["ey"],
                    ax=ax, color="#e09f3e", lw=1.5, comet=True, alpha=0.7, zorder=3)
    ax.scatter([],[],color="#9e2a2b",s=30,label=f"Complete ({len(ok)})")
    ax.scatter([],[],color="#e09f3e",s=30,label=f"Incomplete ({len(bad)})")
    ax.legend(loc="lower left", fontsize=7, frameon=False)
    plt.tight_layout(pad=0.3)
    return _save(fig, "indirect_fk.png")


def plot_throw_ins(all_match_data):
    all_ev = _safe_team_events(all_match_data, team=OPP_TEAM)
    if all_ev.empty: return ""
    all_ev = _unpack_locs(all_ev.copy())
    has_ptype = "pass_type_name" in all_ev.columns or "pass_type" in all_ev.columns
    if not has_ptype: return ""

    ti = all_ev[
        (all_ev[_type(all_ev)]=="Pass") &
        (all_ev[_ptype(all_ev)].astype(str).str.contains("Throw-in", na=False))
    ].dropna(subset=["x","y","ex","ey"])

    has_outcome = not ti.empty and ("pass_outcome_name" in ti.columns or "pass_outcome" in ti.columns)
    ok  = ti[ti[_pout(ti)].isna()]  if (has_outcome and not ti.empty) else ti
    bad = ti[~ti[_pout(ti)].isna()] if (has_outcome and not ti.empty) else pd.DataFrame()

    pitch = _hpitch()
    fig, ax = pitch.draw(figsize=(7.5, 4.5))
    fig.patch.set_facecolor(PITCH_BG)
    if not ok.empty:
        pitch.lines(ok["x"],ok["y"],ok["ex"],ok["ey"],
                    ax=ax, color="#9e2a2b", lw=1.8, comet=True, alpha=0.8, zorder=3)
    if not bad.empty:
        pitch.lines(bad["x"],bad["y"],bad["ex"],bad["ey"],
                    ax=ax, color="#e09f3e", lw=1.5, comet=True, alpha=0.7, zorder=3)
    plt.tight_layout(pad=0.3)
    return _save(fig, "throw_ins.png")


def plot_corners_attacking(all_match_data):
    """
    Exact Kisvárda script — concatenates events across all_match_data matches.
    Returns [path_to_single_figure].
    """
    from statsbombpy import sb as _sb
    import matplotlib.patheffects as path_effects
    from matplotlib.colors import LinearSegmentedColormap
    from scipy.ndimage import gaussian_filter
    from matplotlib import patches

    # ── collect events ────────────────────────────────────────────────────
    events = _safe_team_events(all_match_data)   # all teams, all matches
    if events.empty: return [""]
    events = _unpack_locs(events.copy())

    team    = OPP_TEAM
    bgcolor = "white"
    textc   = "black"
    white   = "white"
    sbred   = OPP_COLOR
    lightgrey = "#d9d9d9"
    darkgrey  = "#9A9A9A"
    linec     = darkgrey
    cmaplist  = [white, darkgrey, sbred]

    path_eff = [path_effects.Stroke(linewidth=2, foreground=darkgrey),
                path_effects.Normal()]

    # ── corners ───────────────────────────────────────────────────────────
    has_ptype = "pass_type" in events.columns or "pass_type_name" in events.columns
    if not has_ptype: return [""]

    corners = events[events[_ptype(events)] == "Corner"].copy()
    if corners.empty: return [""]

    # pass_technique column
    ptcol = next((c for c in ["pass_technique","pass_technique_name"] if c in corners.columns), None)
    if ptcol:
        corners[ptcol] = corners[ptcol].fillna("Short")
    else:
        corners["pass_technique"] = "Short"
        ptcol = "pass_technique"

    # backpost / frontpost / penspot
    corners["backpost"]  = np.where((np.abs(corners["y"]-corners["ey"])>43) & (corners[ptcol]!="Short"), 1, 0)
    corners["frontpost"] = np.where((np.abs(corners["y"]-corners["ey"])<37) & (corners[ptcol]!="Short"), 1, 0)
    corners["penspot"]   = np.where((corners["backpost"]==0)&(corners["frontpost"]==0)&(corners[ptcol]!="Short"), 1, 0)

    focus_corners = corners[corners["team"]==team]
    left_corners  = focus_corners[(focus_corners["y"]<=40)&(focus_corners["x"]>=60)]
    right_corners = focus_corners[(focus_corners["y"]>=40)&(focus_corners["x"]>=60)]

    def get_corner_stats(data):
        total = len(data)
        if total == 0: return None
        short     = round(len(data[data[ptcol]=="Short"])*100/total, 1)
        backpost  = round(data["backpost"].sum()*100/total, 1)
        frontpost = round(data["frontpost"].sum()*100/total, 1)
        penspot   = round(data["penspot"].sum()*100/total, 1)
        sixyard   = round(len(data[(data["ex"]>=114)&(data[ptcol]!="Short")])*100/total, 1)
        deeper    = round(len(data[(data["ex"]<114)&(data[ptcol]!="Short")])*100/total, 1)
        goals=0; shots=0; xg=0
        if "pass_goal_assist" in data.columns:
            goals = int(data["pass_goal_assist"].fillna(False).sum())
        if "pass_shot_assist" in data.columns:
            shots_df = data[data["pass_shot_assist"].fillna(False)==True]
            shots = len(shots_df)
            if "pass_assisted_shot_id" in shots_df.columns:
                ids = shots_df["pass_assisted_shot_id"].dropna().tolist()
                if ids:
                    xg_df = events[events["id"].isin(ids)]
                    xgc   = next((c for c in ["shot_statsbomb_xg","shot_xg"] if c in xg_df.columns), None)
                    xg    = round(float(xg_df[xgc].sum()),2) if xgc else 0
        side = "right" if data["y"].mean()>=40 else "left"
        inswinger  = int(len(data[data[ptcol]=="Inswinging"])*100/total)
        outswinger = int(len(data[data[ptcol]=="Outswinging"])*100/total)
        return side, total, short, backpost, frontpost, penspot, sixyard, deeper, goals, shots, total, xg, inswinger, outswinger

    def customise_plot(ax):
        for n in ["right","top","left","bottom"]:
            ax.spines[n].set_visible(False)
            ax.patch.set_facecolor(bgcolor)
            ax.tick_params(bottom=False, top=False, labelbottom=False)

    def plot_bar(data, groupby, taker_or_target, ax):
        target = data.groupby([groupby]).size().reset_index()
        target.rename(columns={target.columns[1]: taker_or_target}, inplace=True)
        target = target.sort_values(taker_or_target, ascending=False).head(5).sort_values(taker_or_target)
        bars = target[groupby]
        h    = target[taker_or_target]
        y_pos = np.arange(len(bars))
        ax.barh(y_pos, h, color=sbred, edgecolor=darkgrey)
        ax.set_yticks(y_pos)
        ax.set_yticklabels(bars, color=textc, size=14)
        customise_plot(ax)
        for i, v in enumerate(h.astype(int)):
            ax.text(v*0.9, i-0.09, str(v), color=textc, fontsize=16, fontweight="bold", ha="center")

    def plot_corners_side(data, axA, axB, axC):
        stats = get_corner_stats(data)
        if stats is None: return
        side, total, short, backpost, frontpost, penspot, sixyard, deeper, goals, shots, total_corners, xg, inswinger, outswinger = stats

        non_short = data[data[ptcol]!="Short"]
        pitch_obj = VerticalPitch(half=True, pitch_color=bgcolor, line_color=linec,
                                  line_zorder=1, pad_top=10)
        cmap_obj  = LinearSegmentedColormap.from_list("", cmaplist)

        pitch_obj.draw(ax=axA)
        if not non_short.empty:
            bs = pitch_obj.bin_statistic(non_short["ex"], non_short["ey"],
                                          statistic="count", bins=(40,30))
            bs["statistic"] = gaussian_filter(bs["statistic"], 1)
            pitch_obj.heatmap(bs, edgecolors=bgcolor, cmap=cmap_obj, ax=axA, alpha=0.75)

        if side=="left":
            x1_label=26.9; x2_label=52.9; x3_label=79.9; x4_label=3; x4_circle=0
            lw_i=inswinger/10; lw_o=outswinger/10
            style="Simple, tail_width=0.5, head_width=16, head_length=12"
            a1=patches.FancyArrowPatch((x4_circle,120),(25,105),connectionstyle="arc3,rad=.2",
                color=darkgrey,arrowstyle=style,lw=lw_i,zorder=5,alpha=1)
            a2=patches.FancyArrowPatch((x4_circle,120),(25,110),connectionstyle="arc3,rad=-0.28",
                color=darkgrey,arrowstyle=style,lw=lw_o,zorder=5,alpha=1)
            axA.text(x4_circle-5,105,f"Inswinger: {inswinger}%",  size=16,color=darkgrey,ha="center",fontweight="bold")
            axA.text(x4_circle-5,125,f"Outswinger: {outswinger}%",size=16,color=darkgrey,ha="center",fontweight="bold")
        else:
            x1_label=52.9; x2_label=26.9; x3_label=3; x4_label=79.9; x4_circle=80
            lw_i=inswinger/10; lw_o=outswinger/10
            style="Simple, tail_width=0.5, head_width=16, head_length=12"
            a1=patches.FancyArrowPatch((x4_circle,120),(55,110),connectionstyle="arc3,rad=.2",
                color=darkgrey,arrowstyle=style,lw=lw_o,zorder=5,alpha=1)
            a2=patches.FancyArrowPatch((x4_circle,120),(55,105),connectionstyle="arc3,rad=-0.28",
                color=darkgrey,arrowstyle=style,lw=lw_i,zorder=5,alpha=1)
            axA.text(x4_circle+5,105,f"Inswinger: {inswinger}%",  size=16,color=darkgrey,ha="center",fontweight="bold")
            axA.text(x4_circle+5,125,f"Outswinger: {outswinger}%",size=16,color=darkgrey,ha="center",fontweight="bold")

        for a in [a1,a2]: axA.add_patch(a)
        axA.add_artist(plt.Circle((x4_circle,120),3,zorder=5,fill=False,edgecolor=sbred,lw=5,ls="-"))

        axA.text(40,128,f"Total corners: {total}",    size=20,color=textc,ha="center")
        axA.text(40,122,f"Goals: {goals} | Shots: {shots} | xG: {xg}",size=18,color=sbred,ha="center")
        axA.text(x1_label,63,f"Front post: {frontpost}%",size=16,color=textc,rotation=270,ha="center",path_effects=path_eff)
        axA.text(40,      63,f"Middle: {penspot}%",     size=16,color=textc,rotation=270,ha="center",path_effects=path_eff)
        axA.text(x2_label,63,f"Back post: {backpost}%", size=16,color=textc,rotation=270,ha="center",path_effects=path_eff)
        axA.axvline(x=37,ymin=0.5,ymax=0.875,color=darkgrey,lw=3,linestyle="--")
        axA.axvline(x=43,ymin=0.5,ymax=0.875,color=darkgrey,lw=3,linestyle="--")
        axA.text(x3_label,115,f"6 yard box: {sixyard}%",size=16,color=textc,ha="center",path_effects=path_eff)
        axA.text(x3_label,107,f"Deeper: {deeper}%",     size=16,color=textc,ha="center",path_effects=path_eff)
        axA.text(x4_label,92.5,f"Short\ncorners: {short}%",size=14,color=textc,ha="center",path_effects=path_eff)

        rc = "pass_recipient" if "pass_recipient" in data.columns else _player(data)
        pc = _player(data)
        if not non_short.empty and rc in non_short.columns:
            plot_bar(non_short, rc, "target", axB)
        else:
            axB.axis("off")
        plot_bar(data, pc, "corners_taken", axC)

    # ── figure layout — exact Kisvárda: 3 rows × 4 cols ──────────────────
    fig = plt.figure(figsize=(40,30), constrained_layout=True)
    gs  = fig.add_gridspec(nrows=3, ncols=4)
    fig.patch.set_facecolor(bgcolor)

    # Left corners: row 0
    ax1 = fig.add_subplot(gs[0,1:3]); ax1.set_title("Corners from left",x=0.5,y=1.04,size=24,color=textc,ha="center",fontweight="bold")
    VerticalPitch(half=True,pitch_color=bgcolor,line_color=linec,line_zorder=1,pad_top=10).draw(ax=ax1)
    ax2 = fig.add_subplot(gs[0,3]);   ax2.set_title("Top 5 - Intended targets\nfrom left\n(short corners excl.)",x=0.5,y=1.02,size=18,color=textc,ha="center",fontweight="bold")
    ax3 = fig.add_subplot(gs[0,0]);   ax3.set_title("Top 5 – Corner takers from left",x=0.5,y=1.02,size=18,color=textc,ha="center",fontweight="bold")
    plot_corners_side(left_corners, ax1, ax2, ax3)

    # Right corners: row 1
    ax4 = fig.add_subplot(gs[1,1:3]); ax4.set_title("Corners from right",x=0.5,y=1.04,size=24,color=textc,ha="center",fontweight="bold")
    VerticalPitch(half=True,pitch_color=bgcolor,line_color=linec,line_zorder=1,pad_top=10).draw(ax=ax4)
    ax5 = fig.add_subplot(gs[1,3]);   ax5.set_title("Top 5 - Intended targets\nfrom right\n(short corners excl.)",x=0.5,y=1.02,size=18,color=textc,ha="center",fontweight="bold")
    ax6 = fig.add_subplot(gs[1,0]);   ax6.set_title("Top 5 – Corner takers from right",x=0.5,y=1.02,size=18,color=textc,ha="center",fontweight="bold")
    plot_corners_side(right_corners, ax4, ax5, ax6)

    # Titles
    fig.text(s=f"{team} Corners", x=0.02, y=1.06, fontsize=40, color=textc, fontweight="bold")
    fig.text(
        s=f"Sample: {_comps_label()}.\n"
          "Goals, Shots and xG data refer to first point of contact from corner.\n"
          "For the purposes of this data visualisation a short corner is any corner not tagged as outswinging, inswinging\n"
          "or straight - this may include corners that are 'clipped' to the edge of the box, or otherwise.",
        x=0.02, y=1.01, fontsize=22, color=sbred)

    return [_save_white(fig, "corners_attacking.png")]


def plot_corners_defending(all_match_data):
    """
    Exact Frosinone script — corners conceded (taken by teams other than OPP_TEAM).
    Returns [path_to_single_figure].
    """
    import matplotlib.patheffects as path_effects
    from matplotlib.colors import LinearSegmentedColormap

    all_ev = _safe_team_events(all_match_data)
    if all_ev.empty: return [""]
    all_ev = _unpack_locs(all_ev.copy())

    team        = OPP_TEAM
    team_color  = OPP_COLOR
    colors_cmap = ["white", team_color]
    cmap        = LinearSegmentedColormap.from_list("team_color_map", colors_cmap, N=100)
    path_eff    = [path_effects.Stroke(linewidth=2.5, foreground="white"),
                   path_effects.Normal()]

    has_ptype = "pass_type" in all_ev.columns or "pass_type_name" in all_ev.columns
    if not has_ptype: return [""]

    # corners taken AGAINST OPP_TEAM
    df = all_ev[
        (all_ev[_team(all_ev)] != team) &
        (all_ev[_ptype(all_ev)] == "Corner")
    ].copy()
    if df.empty: return [""]

    has_out = "pass_outcome" in df.columns or "pass_outcome_name" in df.columns
    if has_out:
        df["success"] = (~df[_pout(df)].isna()).astype(int)
    else:
        df["success"] = 0

    left  = df[(df["y"]<=40)&(df["x"]>=60)]
    right = df[(df["y"]>=40)&(df["x"]>=60)]

    vp = VerticalPitch(half=True, pitch_type="statsbomb",
                       pad_left=-15, pad_right=-15, pad_bottom=-37, line_zorder=5)

    def plot_corners_side(data, ax, bar_ax):
        vp.draw(ax=ax)
        data_box = data[(data["ey"]>=18)&(data["ey"]<=62)]
        if not data_box.empty:
            bs_mean  = vp.bin_statistic(data_box["ex"], data_box["ey"],
                                         values=data_box["success"], statistic="mean", bins=(20,13))
            bs_count = vp.bin_statistic(data_box["ex"], data_box["ey"], statistic="count", bins=(20,13))
            bs_mean["statistic"]  = np.select([bs_mean["statistic"]==0],[0.001],bs_mean["statistic"])
            bs_mean["statistic"]  = np.nan_to_num(bs_mean["statistic"])
            vp.heatmap(bs_mean, ax=ax, cmap=cmap, edgecolor="lightgrey", alpha=0.75)
            vp.label_heatmap(bs_mean,  color="black", fontsize=18, ax=ax, ha="center", va="bottom",
                              fontweight="bold", str_format="{:.0%}", exclude_zeros=True,
                              path_effects=path_eff)
            vp.label_heatmap(bs_count, color="black", fontsize=14, ax=ax, ha="center", va="top",
                              fontweight="bold", str_format="({:0.0f})", exclude_zeros=True,
                              path_effects=path_eff)

        rc = "pass_recipient" if "pass_recipient" in data.columns else None
        if rc and not data[rc].dropna().empty:
            grouped = data.dropna(subset=[rc]).groupby(rc).size().reset_index(name="first_contact")
            grouped = grouped.sort_values("first_contact", ascending=False).head(6).sort_values("first_contact")
            bars  = grouped[rc]
            h     = grouped["first_contact"]
            y_pos = np.arange(len(bars))
            bar_ax.barh(y_pos, h, color=team_color, lw=5, edgecolor="black")
            bar_ax.set_yticks(y_pos)
            bar_ax.set_yticklabels(bars, color="black", size=14)
            bar_ax.tick_params(bottom=False, top=False, labelbottom=False)
            for sp in ["right","left","top","bottom"]: bar_ax.spines[sp].set_visible(False)
            for i, v in enumerate(h):
                bar_ax.text(v-0.5, i-0.1, f"{round(v,3)}", color="white", fontsize=18,
                            ha="center", fontweight="bold")
        else:
            bar_ax.axis("off")

    fig, axs = plt.subplots(2, 2, figsize=(36,24), constrained_layout=True)
    plot_corners_side(left,  axs[0,0], axs[1,0])
    axs[0,0].set_title(f"Corners from left: {len(left)}",   size=22)
    axs[1,0].set_title("First contact won on corners from left\n(GK excluded)", size=22)
    plot_corners_side(right, axs[0,1], axs[1,1])
    axs[0,1].set_title(f"Corners from right: {len(right)}", size=22)
    axs[1,1].set_title("First contact won on corners from right\n(GK excluded)", size=22)

    fig.text(0.04, 1.06, f"How do {team} defend corners?", fontsize=46, fontweight="bold")
    fig.text(0.04, 1.01,
             f"Sample: {_comps_label()}.\n"
             f"Percentage is representative of first contacts won by {team} in each zone.\n"
             f"Number in bracket represents volume of deliveries to that area.\n"
             f"Bar chart lists players with more than one first contact.",
             fontsize=28)

    return [_save_white(fig, "corners_defending.png")]


# ── HOPS — from the events payload, duel.hops_rating ─────────────────────────
# The rating sits on aerial duel events. Depending on statsbombpy version it
# arrives either pre-flattened as duel_hops_rating / hops_rating, or nested
# inside a `duel` dict column. Both are handled.
HOPS_FLAT_CANDIDATES = ["duel_hops_rating", "hops_rating", "duel_hops"]


def _extract_hops(events):
    """
    Return DataFrame [team, player, hops, duels] from event-level HOPS ratings.
    Rows arrive in chronological order (matches are fetched oldest-first), so
    the last row per player is his most recent rating.
    """
    if events is None or not isinstance(events, pd.DataFrame) or events.empty:
        return pd.DataFrame()

    ev   = events
    tcol = _team(ev)
    pcol = _player(ev)

    flat = next((c for c in HOPS_FLAT_CANDIDATES if c in ev.columns), None)
    if flat is not None:
        hops = pd.to_numeric(ev[flat], errors="coerce")
    elif "duel" in ev.columns:
        def _dig(d):
            if isinstance(d, dict):
                return d.get("hops_rating", np.nan)
            return np.nan
        hops = pd.to_numeric(ev["duel"].apply(_dig), errors="coerce")
    else:
        print("  HOPS: no hops_rating field in events — "
              f"duel-ish columns present: {[c for c in ev.columns if 'duel' in c.lower()]}")
        return pd.DataFrame()

    df = pd.DataFrame({
        "team":   ev[tcol],
        "player": ev[pcol],
        "hops":   hops,
    })

    if HOPS_EXCLUDE_GK and (("position_name" in ev.columns) or ("position" in ev.columns)):
        gk = ev[_pos(ev)].astype(str).str.contains("Goalkeeper", na=False)
        df = df[~gk.values]

    df = df.dropna(subset=["hops", "player", "team"])
    if df.empty:
        print("  HOPS: hops_rating field found but all values null")
    return df


def _hops_table(events, team):
    """Per-player HOPS for one team, with the duel count behind each rating."""
    df = _extract_hops(events)
    if df.empty:
        return pd.DataFrame()
    df = df[df["team"] == team]
    if df.empty:
        print(f"  HOPS: no aerial duels found for {team}")
        return pd.DataFrame()

    g = df.groupby("player")["hops"]
    if HOPS_AGG == "latest":
        rating = g.last()          # relies on chronological concat order
    else:
        rating = g.mean()
    out = pd.DataFrame({"HOPS": rating, "duels": g.size()})

    out = out[out["duels"] >= HOPS_MIN_DUELS]
    if out.empty:
        print(f"  HOPS: no {team} player cleared {HOPS_MIN_DUELS} aerial duels")
        return pd.DataFrame()

    out = out.sort_values("HOPS", ascending=False).head(HOPS_MAX_PLAYERS)
    return out.sort_values("HOPS", ascending=True).reset_index()


def plot_hops(opp_match_data, home_match_data=None):
    """
    Two bar charts — one per team — built from event-level duel.hops_rating.
    Player labels carry the duel count so a thin sample is visible, not hidden.
    Returns [opp_path, home_path].
    """
    textc   = "#1d1d1d"
    bgcolor = "white"

    def _draw(match_data, team_name, color, fname):
        events = _safe_team_events(match_data or [])
        df = _hops_table(events, team_name)
        if df.empty:
            print(f"  HOPS: no data for {team_name}")
            return ""
        fig, ax = plt.subplots(figsize=(10, max(8, len(df) * 0.7)))
        fig.patch.set_facecolor(bgcolor)
        ax.set_facecolor(bgcolor)
        y = np.arange(len(df))
        ax.barh(y, df["HOPS"], color=color, height=0.6)
        ax.set_yticks(y)
        ax.set_yticklabels(
            [f"{p}  ({int(d)})" for p, d in zip(df["player"], df["duels"])],
            color=textc, fontsize=11)
        for i, v in enumerate(df["HOPS"]):
            ax.text(v/2, i, f"{float(v):.2f}",
                    color="white", fontsize=10, ha="center", va="center",
                    fontweight="bold")
        agg_lbl = "latest rating" if HOPS_AGG == "latest" else "mean rating"
        ax.set_title(f"{team_name}", fontsize=14, color=textc, fontweight="bold", pad=10)
        ax.set_xlabel(f"HOPS — {agg_lbl}  ·  (n) = aerial duels contested",
                      fontsize=10, color=textc)
        ax.set_xlim(0, 1.0)
        ax.axvline(0.6, color="#AAAAAA", lw=1, ls="--")
        ax.text(0.61, -0.6, "HOPS > 0.6", color="#AAAAAA", fontsize=9)
        for sp in ["right","top","left","bottom"]:
            ax.spines[sp].set_visible(False)
        ax.tick_params(bottom=False, labelbottom=True)
        plt.tight_layout(pad=0.5)
        return _save_white(fig, fname)

    p1 = _draw(opp_match_data,  OPP_TEAM,  OPP_COLOR,  "hops_opp.png")
    p2 = _draw(home_match_data, HOME_TEAM, HOME_COLOR, "hops_home.png")
    return [p for p in [p1, p2] if p]


# SECTION 8 — PPTX UTILITIES
# ══════════════════════════════════════════════════════════════════════════════

def _rgb(h):
    h = str(h).lstrip("#")
    return RGBColor(int(h[0:2],16), int(h[2:4],16), int(h[4:6],16))

def _new_slide(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    # white background
    bg = s.shapes.add_shape(1, Inches(0), Inches(0), Inches(SLIDE_W), Inches(SLIDE_H))
    bg.fill.solid(); bg.fill.fore_color.rgb = _rgb(C_WHITE)
    bg.line.fill.background()
    return s

def _tb(slide, text, x, y, w, h,
        sz=11, bold=False, color=C_BODY, align=PP_ALIGN.LEFT,
        wrap=True, italic=False):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf  = box.text_frame; tf.word_wrap = wrap
    p   = tf.paragraphs[0]; p.alignment = align
    run = p.add_run()
    run.text           = text
    run.font.name      = "Calibri"
    run.font.size      = Pt(sz)
    run.font.bold      = bold
    run.font.italic    = italic
    run.font.color.rgb = _rgb(color)
    return box

def _rect(slide, x, y, w, h, fill=C_PANEL, line=None):
    s = slide.shapes.add_shape(1, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid(); s.fill.fore_color.rgb = _rgb(fill)
    if line: s.line.color.rgb = _rgb(line)
    else:    s.line.fill.background()
    return s

def _img(slide, path, x, y, w, h):
    if path and os.path.exists(path):
        slide.shapes.add_picture(path, Inches(x), Inches(y),
                                  width=Inches(w), height=Inches(h))
    else:
        _rect(slide, x, y, w, h, fill="EEEEEE", line="CCCCCC")

# Logo file — looks in same directory as the script, then in cwd
def _find_logo():
    candidates = [
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "hudlstatsbomb_logo.png"),
        os.path.join(os.getcwd(), "hudlstatsbomb_logo.png"),
        "hudlstatsbomb_logo.png",
    ]
    for c in candidates:
        if os.path.exists(c): return c
    return None
LOGO_FILE = _find_logo()

def _footer(slide):
    _tb(slide, "The contents of this report are private and confidential.",
        0.3, SLIDE_H-0.28, 9.0, 0.22, sz=7, color=C_FOOTER)
    # Use logo image if available, otherwise fall back to text
    if LOGO_FILE and os.path.exists(LOGO_FILE):
        logo_h = 0.28   # inches — keep it small
        logo_w = logo_h * (2258/344)   # preserve aspect ratio of 2258x344 logo
        slide.shapes.add_picture(LOGO_FILE,
            Inches(0.28), Inches(SLIDE_H - 0.58),
            width=Inches(logo_w), height=Inches(logo_h))
    else:
        _tb(slide, "hudlstatsbomb",
            0.3, SLIDE_H-0.52, 2.5, 0.26, sz=9, bold=True, color=C_RED)

def _title(slide, text):
    _tb(slide, text, 0.3, 0.12, 9.5, 0.55, sz=22, bold=True, color=C_RED)

def _annotation_panel(slide, header_lines, bullets, x=None, w=None):
    """Right-hand white panel with red left accent and comment boxes."""
    px = x if x is not None else PANEL_X
    pw = w if w is not None else PANEL_W

    # white bg + subtle border
    _rect(slide, px, 0, pw, SLIDE_H, fill=C_WHITE, line=C_LGREY)
    # red left accent strip
    acc = slide.shapes.add_shape(1, Inches(px), Inches(0), Inches(0.04), Inches(SLIDE_H))
    acc.fill.solid(); acc.fill.fore_color.rgb = _rgb(C_RED)
    acc.line.fill.background()

    cur = 0.18
    for txt, sz, bld, col in header_lines:
        _tb(slide, txt, px+0.14, cur, pw-0.2, 0.38, sz=sz, bold=bld, color=col)
        cur += 0.40

    cur += 0.05
    # red rule
    rule = slide.shapes.add_shape(1, Inches(px+0.14), Inches(cur),
                                    Inches(pw-0.25), Inches(0.025))
    rule.fill.solid(); rule.fill.fore_color.rgb = _rgb(C_RED)
    rule.line.fill.background()
    cur += 0.10

    n      = len(bullets)
    avail  = SLIDE_H - cur - 0.25
    spacing = avail / n
    for label in bullets:
        _tb(slide, label.upper(), px+0.14, cur, pw-0.2, 0.24,
            sz=7, bold=True, color=C_RED)
        bh = max(spacing-0.34, 0.28)
        _rect(slide, px+0.14, cur+0.26, pw-0.25, bh, fill="F2F2F2", line=C_LGREY)
        _tb(slide, "add comment…", px+0.18, cur+0.28, pw-0.32, bh-0.05,
            sz=8, color="BBBBBB", italic=True)
        cur += spacing

def _section_divider(prs, title):
    s = _new_slide(prs)
    _tb(s, title, 0.5, 0.3, 8.0, 0.8, sz=36, bold=True, color=C_RED)
    _footer(s)

# ── Image layout helpers ──────────────────────────────────────────────────────
def _place_images_v(slide, paths, labels, top=0.75):
    """Place vertical-aspect (pass network) images — 4:6 ratio."""
    n      = len(paths)
    margin = 0.28; gap = 0.18
    zone_w = PANEL_X - margin
    img_w  = (zone_w - (n-1)*gap - margin) / n
    img_h  = img_w * (6/4)
    spare  = max((SLIDE_H - top - 0.65 - img_h)/2, 0)
    img_y  = top + spare
    for i, (path, lbl) in enumerate(zip(paths, labels)):
        x = margin + i*(img_w+gap)
        _img(slide, path, x, img_y, img_w, img_h)
        _tb(slide, lbl, x, img_y+img_h+0.07, img_w, 0.28,
            sz=11, bold=True, color="#9e2a2b", align=PP_ALIGN.CENTER)

def _place_images_h(slide, paths, labels=None, top=0.78, n_cols=None):
    """Place horizontal-aspect (pitch) images — 3:2 ratio."""
    n = len(paths)
    if n_cols is None: n_cols = n
    n_rows = -(-n // n_cols)   # ceil division
    margin = 0.28; gap = 0.14
    zone_w = PANEL_X - margin
    img_w  = (zone_w - (n_cols-1)*gap - margin) / n_cols
    img_h  = img_w / 1.5
    for i, path in enumerate(paths):
        col = i % n_cols; row = i // n_cols
        x   = margin + col*(img_w+gap)
        y   = top    + row*(img_h+(0.35 if labels else 0.1))
        _img(slide, path, x, y, img_w, img_h)
        if labels and i < len(labels):
            _tb(slide, labels[i], x, y+img_h+0.05, img_w, 0.24,
                sz=10, bold=True, color="#9e2a2b", align=PP_ALIGN.CENTER)

def _place_two_charts(slide, path_a, path_b, label_a="", label_b="", top=0.78):
    """Two bar chart / square images side-by-side in 75% zone."""
    margin = 0.28; gap = 0.18
    zone_w = PANEL_X - margin
    img_w  = (zone_w - gap - margin) / 2
    img_h  = img_w * (4.2/4.5)
    for path, lbl, xi in [(path_a, label_a, margin),
                           (path_b, label_b, margin+img_w+gap)]:
        _img(slide, path, xi, top, img_w, img_h)
        if lbl:
            _tb(slide, lbl, xi, top+img_h+0.06, img_w, 0.26,
                sz=10, bold=True, color="#9e2a2b", align=PP_ALIGN.CENTER)

def _place_one_chart(slide, path, top=0.78):
    """One bar chart centred in 75% zone."""
    margin = 0.28
    zone_w = PANEL_X - margin
    img_w  = zone_w * 0.68
    img_h  = img_w * (4.2/4.5)
    img_x  = margin + (zone_w - img_w)/2
    _img(slide, path, img_x, top, img_w, img_h)

def _place_portraits(slide, paths, labels, top=0.72):
    """Place portrait images at their correct aspect ratio.
    Reads actual pixel dimensions from each image file — works for both
    2:3 pitch images and taller HOPS bar charts."""
    from PIL import Image as _PILImg
    n = len([p for p in paths if p])
    if n == 0: return
    n = len(paths)
    margin = 0.28; gap = 0.15
    zone_w = PANEL_X - margin
    avail_h = SLIDE_H - top - 0.55
    avail_w = zone_w - margin - (n-1)*gap

    # Determine aspect ratio from first valid image; default 1.5 (2:3 pitch)
    aspect = 1.5
    for p in paths:
        if p and os.path.exists(p):
            try:
                im = _PILImg.open(p)
                aspect = im.size[1] / im.size[0]   # h/w
            except Exception:
                pass
            break

    img_w_by_w = avail_w / n
    img_w_by_h = avail_h / aspect
    img_w = min(img_w_by_w, img_w_by_h)
    img_h = img_w * aspect
    # Centre horizontally
    total_w = n*img_w + (n-1)*gap
    start_x = margin + (zone_w - margin - total_w) / 2
    img_y   = top + max((avail_h - img_h)/2, 0)
    for i, (path, lbl) in enumerate(zip(paths, labels)):
        x = start_x + i*(img_w + gap)
        _img(slide, path, x, img_y, img_w, img_h)
        if lbl:
            _tb(slide, lbl, x, img_y+img_h+0.04, img_w, 0.24,
                sz=9, bold=True, color=C_RED, align=PP_ALIGN.CENTER)

def _place_full_pitch(slide, path, top=0.75):
    """One wide horizontal pitch filling most of the 75% zone."""
    margin = 0.28
    zone_w = PANEL_X - margin
    img_w  = zone_w - margin
    img_h  = img_w / 1.5
    img_y  = top + max((SLIDE_H - top - 0.55 - img_h)/2, 0)
    _img(slide, path, margin, img_y, img_w, img_h)


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 9 — SLIDE BUILDERS
# ══════════════════════════════════════════════════════════════════════════════

def slide_title(prs, matches_info):
    s = _new_slide(prs)
    _tb(s, "Next Opposition\nReport.", 0.5, 1.3, 6.5, 2.2, sz=44, bold=True, color=C_BLACK)
    _tb(s, OPP_TEAM,  0.5, 3.65, 6.5, 0.6, sz=24, bold=True, color=C_RED)
    _tb(s, _comps_label(), 0.5, 4.25, 9.0, 0.4, sz=11, bold=True, color=C_BODY)
    match_list = "  ·  ".join([m["label"] for m in matches_info])
    _tb(s, f"Last {N_MATCHES} matches: {match_list}", 0.5, 4.62, 9.5, 0.4, sz=10, color=C_GREY)
    breakdown = season_sample_breakdown()
    if breakdown:
        _tb(s, f"Season sample: {breakdown}", 0.5, 4.95, 9.5, 0.4, sz=10, color=C_GREY)
    _tb(s, "hudlstatsbomb", 0.5, SLIDE_H-0.6, 3.0, 0.4, sz=14, bold=True, color=C_RED)
    _tb(s, "The contents of this report are private and confidential.",
        0.5, SLIDE_H-0.3, 7.0, 0.28, sz=7, color=C_FOOTER)

def slide_setup(prs, pass_pngs, match_labels):
    s = _new_slide(prs)
    _title(s, f"Set up – Last {N_MATCHES} Matches")
    _place_images_v(s, pass_pngs, match_labels)
    _annotation_panel(s,
        header_lines=[
            (f"In the last {N_MATCHES} matches across", 8, False, C_GREY),
            (f"{_comps_label()}, {OPP_TEAM} deployed:", 8, False, C_GREY),
            ("[ FORMATION ]", 14, True, C_BLACK),
        ],
        bullets=["Shape in possession","Back line behaviour",
                 "Wing-back roles","Central midfielder","Key tactical note"])
    _footer(s)

def slide_style_radar(prs, radar_png):
    s = _new_slide(prs)
    _title(s, "Opposition Style")
    img_h = SLIDE_H - 0.75 - 0.65
    img_w = img_h   # square
    img_x = (PANEL_X - img_w)/2
    _img(s, radar_png, img_x, 0.75, img_w, img_h)
    _annotation_panel(s,
        header_lines=[
            (f"{OPP_TEAM} vs {HOME_TEAM}", 9, True, C_BLACK),
            (f"{_comp_name(PRIMARY_KEY)} {_comp_season(PRIMARY_KEY)}", 8, False, C_GREY),
            (RADAR_NOTE, 7, False, C_GREY),
        ],
        bullets=["Possession style","Pressing intensity",
                 "Build-up directness","Set piece threat","Key stylistic edge"])
    _footer(s)

def slide_gk(prs, gk_paths):
    s = _new_slide(prs)
    _title(s, f"GK Distribution – Last {N_MATCHES} Games")
    _place_portraits(s,
        [gk_paths[0] if len(gk_paths)>0 else "",
         gk_paths[1] if len(gk_paths)>1 else ""],
        ["Goal Kicks", "Open Play"])
    _tb(s, "● Successful", 0.4, SLIDE_H-0.85, 2.5, 0.28, sz=9, bold=True, color=C_RED)
    _tb(s, "● Unsuccessful", 3.0, SLIDE_H-0.85, 3.0, 0.28, sz=9, bold=True, color="#e09f3e")
    _annotation_panel(s,
        header_lines=[("GK Distribution", 10, True, C_BLACK),
                      ("Red = complete  ·  Amber = incomplete", 7, False, C_GREY),
                      ("All competitions", 7, False, C_GREY)],
        bullets=["Distribution preference","Goal kick strategy",
                 "Open play tendency","Key vulnerability","Tactical implication"])
    _footer(s)

def slide_buildup(prs, bu_paths):
    s = _new_slide(prs)
    _title(s, f"Build-up Play – Last {N_MATCHES} Games")
    zone_labels = ["Left (LB / LWB)", "Central (CBs)", "Right (RB / RWB)"]
    _place_portraits(s, bu_paths[:3], zone_labels)
    _annotation_panel(s,
        header_lines=[("Build-up", 10, True, C_BLACK),
                      ("Full backs: wide passes. CBs: central zone passes.", 7, False, C_GREY),
                      ("All competitions", 7, False, C_GREY)],
        bullets=["Left full-back pattern","Central CB passes","Right full-back pattern",
                 "Dominant route","Pressing trigger"])
    _footer(s)

def slide_box_entries(prs, box_paths):
    s = _new_slide(prs)
    _title(s, f"Box Entries – Last {N_MATCHES} Games")
    _place_portraits(s,
        [box_paths[0] if len(box_paths)>0 else "",
         box_paths[1] if len(box_paths)>1 else ""],
        ["Attempts (red=complete, amber=fail)", "Pass Origins"])
    _annotation_panel(s,
        header_lines=[("Box Entries", 10, True, C_BLACK),
                      ("Open play entries into the penalty area", 7, False, C_GREY),
                      ("All competitions", 7, False, C_GREY)],
        bullets=["Volume & success rate","Entry route (wide vs half-space)",
                 "Pass vs carry split","Danger zone","Defensive recommendation"])
    _footer(s)

def slide_creative_threat(prs, kp_paths):
    s = _new_slide(prs)
    _title(s, "Creative Threat – Key Passes (Season)")
    n = min(len(kp_paths), 3)
    if n > 0:
        _place_portraits(s, kp_paths[:n], [""]*n)
    _annotation_panel(s,
        header_lines=[("Key Passes – Top 3 Creators", 10, True, C_BLACK),
                      ("Passes leading directly to shots — full season", 7, False, C_GREY),
                      (_comps_label(), 7, False, C_GREY)],
        bullets=["Primary creator","Secondary creator",
                 "Delivery zone","Shot creation pattern","Marking priority"])
    _footer(s)

def slide_obv(prs, obv_paths):
    s = _new_slide(prs)
    _title(s, "Threat Creators – On-Ball Value")
    _place_two_charts(s,
        obv_paths[0] if len(obv_paths)>0 else "",
        obv_paths[1] if len(obv_paths)>1 else "",
        label_a="Pass OBV", label_b="Dribble & Carry OBV", top=0.78)
    _annotation_panel(s,
        header_lines=[("On-Ball Value by player", 10, True, C_BLACK),
                      ("Minutes-weighted across competitions", 7, False, C_GREY),
                      (f"Min. {MIN_MINUTES} minutes", 7, False, C_GREY)],
        bullets=["Pass OBV standout","Dribble/carry standout",
                 "Combined threat","Volume vs quality","Key player to neutralise"])
    _footer(s)

def slide_xg(prs, xg_path):
    s = _new_slide(prs)
    _title(s, "xG Performance")
    _place_one_chart(s, xg_path, top=0.80)
    _annotation_panel(s,
        header_lines=[("xG per 90 – Season stats", 10, True, C_BLACK),
                      ("npxG per 90, minutes-weighted across comps", 7, False, C_GREY),
                      (f"Min. {MIN_MINUTES} minutes", 7, False, C_GREY)],
        bullets=["Primary goalscoring threat","Secondary threat",
                 "xG over/underperformance","Rotation danger","Marking priority"])
    _footer(s)

def slide_shot_map(prs, shot_path, label="Team Shot Map"):
    s = _new_slide(prs)
    _title(s, label)
    # vertical half-pitch — show at correct aspect inside 75% zone
    margin = 0.28
    zone_w = PANEL_X - margin
    img_h  = SLIDE_H - 0.75 - 0.65
    img_w  = img_h * (5.0/5.0)   # square
    img_x  = margin + (zone_w - img_w)/2
    _img(s, shot_path, img_x, 0.78, img_w, img_h)
    _annotation_panel(s,
        header_lines=[("Shot Map", 10, True, C_BLACK),
                      (f"Last {N_MATCHES} matches — all competitions", 7, False, C_GREY)],
        bullets=["Main danger zone","Shot quality","Underperformance / overperformance",
                 "Rotation threat","Key shooter to watch"])
    _footer(s)

def slide_defensive_activity(prs, def_path):
    s = _new_slide(prs)
    _title(s, "Defensive Activity")
    _place_full_pitch(s, def_path, top=0.75)
    _annotation_panel(s,
        header_lines=[("Defensive Activity Heatmap", 10, True, C_BLACK),
                      ("Darker = more activity", 7, False, C_GREY),
                      (f"Last {N_MATCHES} matches — all competitions", 7, False, C_GREY)],
        bullets=["Defensive block location","High press presence",
                 "Compactness in own half","Pressure regain zone",
                 "How to exploit the block"])
    _footer(s)

def slide_shots_conceded(prs, shot_path):
    s = _new_slide(prs)
    _title(s, "Shots Conceded Map")
    margin = 0.28
    zone_w = PANEL_X - margin
    img_h  = SLIDE_H - 0.75 - 0.65
    img_w  = img_h
    img_x  = margin + (zone_w - img_w)/2
    _img(s, shot_path, img_x, 0.78, img_w, img_h)
    _annotation_panel(s,
        header_lines=[("Shots Conceded", 10, True, C_BLACK),
                      (f"Last {N_MATCHES} matches — all competitions", 7, False, C_GREY)],
        bullets=["Primary vulnerability zone","Type of chances conceded",
                 "Set piece exposure","GK positioning","Exploit recommendation"])
    _footer(s)

def slide_indirect_fk(prs, fk_path):
    s = _new_slide(prs)
    _title(s, "Indirect Free-Kicks")
    _place_full_pitch(s, fk_path)
    _annotation_panel(s,
        header_lines=[("Indirect Free-Kicks", 10, True, C_BLACK),
                      ("Red = complete  ·  Amber = incomplete", 7, False, C_GREY)],
        bullets=["Primary taker","Delivery zone","Target area",
                 "Success rate","Defensive setup"])
    _footer(s)

def slide_throw_ins(prs, ti_path):
    s = _new_slide(prs)
    _title(s, "Throw-ins")
    _place_full_pitch(s, ti_path)
    _annotation_panel(s,
        header_lines=[("Throw-ins", 10, True, C_BLACK),
                      ("Long throw frequency and target zones", 7, False, C_GREY)],
        bullets=["Long throw players","Success rate","Target zone",
                 "Second ball pattern","Defensive recommendation"])
    _footer(s)

def slide_corners_att(prs, paths):
    """paths = [single_png] — one figure with both left and right corners."""
    path = paths[0] if isinstance(paths, list) and paths else (paths or "")
    s = _new_slide(prs)
    _title(s, f"Corners – Attacking")
    _place_full_pitch(s, path, top=0.72)
    _annotation_panel(s,
        header_lines=[(f"Corner Kicks — {OPP_TEAM}", 10, True, C_BLACK),
                      ("Goals/shots/xG = first contact. Short = not tagged swing/straight.", 7, False, C_GREY),
                      (f"Sample: {_comps_label()}", 7, False, C_GREY)],
        bullets=["Primary taker (left)","Primary taker (right)",
                 "Delivery type (in/outswing)","Primary target","Second phase pattern"])
    _footer(s)

def slide_corners_def(prs, paths):
    """paths = [single_png] — one figure with both left and right defending corners."""
    path = paths[0] if isinstance(paths, list) and paths else (paths or "")
    s = _new_slide(prs)
    _title(s, "Corners – Defending")
    _place_full_pitch(s, path, top=0.72)
    _annotation_panel(s,
        header_lines=[(f"Corners Conceded — {OPP_TEAM}", 10, True, C_BLACK),
                      ("% = first contacts won by defending team. Count in brackets.", 7, False, C_GREY),
                      (f"Sample: {_comps_label()}", 7, False, C_GREY)],
        bullets=["Right side vulnerability","Left side vulnerability",
                 "Back post threat","First contact winners","Exploit recommendation"])
    _footer(s)

def slide_hops(prs, hops_paths):
    s = _new_slide(prs)
    _title(s, "Heading – HOPS Rating")
    # HOPS charts are portrait (~1.7:1 h:w) — place with correct aspect
    _place_portraits(s,
        [hops_paths[0] if len(hops_paths) > 0 else "",
         hops_paths[1] if len(hops_paths) > 1 else ""],
        [OPP_TEAM, HOME_TEAM],
        top=0.72)
    _annotation_panel(s,
        header_lines=[("StatsBomb HOPS Rating", 10, True, C_BLACK),
                      ("Probability of winning aerial duels (0–1)", 7, False, C_GREY),
                      (f"Event-level rating · min {HOPS_MIN_DUELS} duels · (n) = duels", 7, False, C_GREY)],
        bullets=["Opposition aerial threat","Our aerial advantage",
                 "Key mismatch","Corner/FK set piece implication","Marking assignment"])
    _footer(s)


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 10 — MAIN ORCHESTRATOR
# ══════════════════════════════════════════════════════════════════════════════

def build():
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    os.makedirs(CACHE_DIR,  exist_ok=True)

    # ── 1. Fetch ──────────────────────────────────────────────
    print("\n" + "="*55)
    print("STEP 1 — Fetching data")
    print("="*55)
    # Clean up any zero-byte or corrupt cache files from previous failed runs
    if os.path.exists(CACHE_DIR):
        for fname in os.listdir(CACHE_DIR):
            fpath = os.path.join(CACHE_DIR, fname)
            if os.path.getsize(fpath) == 0:
                print(f"  [removing empty cache] {fname}")
                os.remove(fpath)

    all_matches        = fetch_all_match_data()          # last N across all comps
    all_season_matches = fetch_all_season_match_data()   # season sample — corners, key passes
    pss                = fetch_player_season_stats()     # aggregated across comps
    tss_by_comp        = fetch_team_season_stats()       # kept per competition

    print("\n[Competitions]")
    for k in _comp_keys():
        print(f"  {_comp_short(k):>5}  {_comp_name(k)} — {_comp_season(k)}"
              + ("   (PRIMARY)" if k == PRIMARY_KEY else ""))

    if not all_matches:
        print("\n✗  No played matches found — check OPP_TEAM spelling and COMPETITIONS.")
        return None

    # ── 2. Render all plots ───────────────────────────────────
    print("\n" + "="*55)
    print("STEP 2 — Rendering plots")
    print("="*55)

    print("\n[Pass networks]")
    pass_pngs = [plot_pass_network(md) for md in all_matches]

    print("\n[Style radar]")
    radar_png = plot_style_radar(tss_by_comp)

    print("\n[GK distribution]")
    gk_paths = plot_gk_distribution(all_matches)

    print("\n[Build-up]")
    bu_paths = plot_buildup(all_matches)

    print("\n[Box entries]")
    box_paths = plot_box_entries(all_matches)

    print("\n[Key passes]")
    kp_paths   = plot_key_passes(all_season_matches)

    print("\n[OBV bars]")
    obv_paths = plot_obv_bars(pss)

    print("\n[xG bars]")
    xg_paths = plot_xg_bars(pss)

    print("\n[Shot maps]")
    opp_shot_path  = plot_shot_map(all_matches, OPP_TEAM,  "shotmap_opp.png")
    opp_shots_conceded = plot_shot_map_conceded(all_matches, "shotmap_conceded.png")

    print("\n[Defensive activity]")
    def_path = plot_defensive_activity(all_matches)

    print("\n[Set pieces]")
    fk_path    = plot_indirect_fk(all_matches)
    ti_path    = plot_throw_ins(all_matches)
    ca_path    = plot_corners_attacking(all_season_matches)
    cd_path    = plot_corners_defending(all_season_matches)

    print("\n[HOPS]")
    home_matches = fetch_team_season_match_data(HOME_TEAM) if HOPS_INCLUDE_HOME else []
    hops_paths = plot_hops(all_season_matches, home_matches)

    # ── 3. Assemble PPTX ──────────────────────────────────────
    print("\n" + "="*55)
    print("STEP 3 — Assembling PPTX")
    print("="*55)

    prs = Presentation()
    prs.slide_width  = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)

    slide_title(prs, all_matches)
    slide_setup(prs, pass_pngs, [m["label"] for m in all_matches])

    _section_divider(prs, "Opposition Style")
    slide_style_radar(prs, radar_png)

    _section_divider(prs, "In Possession")
    slide_gk(prs, gk_paths)
    slide_buildup(prs, bu_paths)
    slide_box_entries(prs, box_paths)
    slide_creative_threat(prs, kp_paths)
    slide_obv(prs, obv_paths)
    slide_xg(prs, xg_paths[0] if xg_paths else "")
    slide_shot_map(prs, opp_shot_path, f"Shot Map – {OPP_TEAM}")

    _section_divider(prs, "Out of Possession")
    slide_defensive_activity(prs, def_path)
    slide_shots_conceded(prs, opp_shots_conceded)

    _section_divider(prs, "Set Pieces")
    slide_indirect_fk(prs, fk_path)
    slide_throw_ins(prs, ti_path)
    slide_corners_att(prs, ca_path if isinstance(ca_path, list) else [ca_path,"","",""])
    slide_corners_def(prs, cd_path if isinstance(cd_path, list) else [cd_path,"","",""])
    slide_hops(prs, hops_paths)

    out = os.path.join(OUTPUT_DIR, f"NOR_{OPP_TEAM.replace(' ','_')}.pptx")
    prs.save(out)
    print(f"\n✓  Report saved → {out}")
    print(f"   Slides: {len(prs.slides)}")
    return out


if __name__ == "__main__":
    build()
