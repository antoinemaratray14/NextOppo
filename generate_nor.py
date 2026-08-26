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
SB_USER     = "email"
SB_PASS     = "password"

OPP_TEAM    = "Wisła Płock"        # opposition team (exact StatsBomb spelling)
HOME_TEAM   = "Zagłębie Lubin"     # your team
COMP_ID     = 38                   # Ekstraklasa
SEASON_ID   = 351                 # 2025/2026
N_MATCHES   = 3                       # how many last matches to analyse
 
OPP_COLOR   = "#9e2a2b"            # Brown Red — opposition
HOME_COLOR  = "#335c67"            # Dark Slate Grey — home team
PITCH_BG    = "white"
PITCH_LINE  = "black"
 
OUTPUT_DIR  = "output"
CACHE_DIR   = "cache"
 
# [LIVE FIX 2] Hours before season-level resources (fixture list, season stats)
# are re-fetched. Match EVENTS are never expired — a finished match never
# changes. Set to None to disable expiry entirely (fine for archive seasons).
SEASON_CACHE_TTL_HOURS = 12
 
# [LIVE FIX 4] Set to True at runtime when set-piece tags had to be derived from
# coordinates rather than read from the provider. Used to caveat plots.
_PT_SYNTHETIC        = False
_PT_SYNTHETIC_LOGGED = False
# [LIVE FIX 5] Remembers which events API version actually returned data.
_EVENT_API_VERSION   = None
 
 
def configure(sb_user, sb_pass, opp_team, home_team,
              comp_id, season_id, n_matches,
              opp_color, home_color,
              output_dir="output", cache_dir="cache"):
    """Call this before build() to set all config from outside the module."""
    global SB_USER, SB_PASS, CREDS
    global OPP_TEAM, HOME_TEAM, COMP_ID, SEASON_ID, N_MATCHES
    global OPP_COLOR, HOME_COLOR, OUTPUT_DIR, CACHE_DIR
    SB_USER    = sb_user
    SB_PASS    = sb_pass
    CREDS      = {"user": sb_user, "passwd": sb_pass}
    OPP_TEAM   = opp_team
    HOME_TEAM  = home_team
    COMP_ID    = int(comp_id)
    SEASON_ID  = int(season_id)
    N_MATCHES  = int(n_matches)
    OPP_COLOR  = opp_color
    HOME_COLOR = home_color
    OUTPUT_DIR = output_dir
    CACHE_DIR  = cache_dir
 
 
# ══════════════════════════════════════════════════════════════════════════════
# IMPORTS
# ══════════════════════════════════════════════════════════════════════════════
import os, sys, pickle, warnings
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
 
 
# ══════════════════════════════════════════════════════════════════════════════
# SECTION 1 — DATA FETCH (cached)
# ══════════════════════════════════════════════════════════════════════════════
 
def _pkl(key):
    os.makedirs(CACHE_DIR, exist_ok=True)
    return os.path.join(CACHE_DIR, f"{key}.pkl")
 
 
def _cached(key, fn, ttl_hours=None):
    """Cache fn() result to disk.
 
    [LIVE FIX 2] Two changes:
      * ttl_hours — anything older than the TTL is re-fetched. Needed because a
        live season's fixture list and season stats change every matchday.
      * empty results are no longer WRITTEN. The old version wrote them and then
        rejected them on read, so every run re-fetched AND re-wrote junk.
    """
    p = _pkl(key)
 
    def _is_empty(obj):
        if obj is None:
            return True
        if isinstance(obj, pd.DataFrame):
            return obj.empty
        if isinstance(obj, (dict, list, tuple, set)):
            return len(obj) == 0
        return False
 
    if os.path.exists(p):
        stale = False
        if ttl_hours is not None:
            age_h = (pd.Timestamp.now().timestamp() - os.path.getmtime(p)) / 3600.0
            if age_h > ttl_hours:
                stale = True
                print(f"  [cache stale {age_h:.1f}h > {ttl_hours}h, re-fetching] {key}")
        if stale:
            os.remove(p)
        else:
            try:
                with open(p, "rb") as f:
                    obj = pickle.load(f)
                if _is_empty(obj):
                    print(f"  [cache empty, re-fetching] {key}")
                    os.remove(p)
                else:
                    print(f"  [cache] {key}")
                    return obj
            except Exception:
                print(f"  [cache corrupt, re-fetching] {key}")
                try:
                    os.remove(p)
                except OSError:
                    pass
 
    print(f"  [fetch] {key}")
    data = fn()
    if _is_empty(data):
        print(f"  [not caching empty result] {key}")
    else:
        with open(p, "wb") as f:
            pickle.dump(data, f)
    return data
 
 
def clear_cache(pattern=None):
    """Delete cache files. clear_cache() wipes everything;
    clear_cache('matches') only the fixture lists.
    Run this once after upgrading to this version."""
    if not os.path.isdir(CACHE_DIR):
        print(f"  no cache dir at {CACHE_DIR}")
        return 0
    n = 0
    for fname in os.listdir(CACHE_DIR):
        if pattern is None or pattern in fname:
            os.remove(os.path.join(CACHE_DIR, fname))
            n += 1
    print(f"  cleared {n} cache file(s)"
          f"{'' if pattern is None else f' matching {pattern!r}'}")
    return n
 
 
# ── [LIVE FIX 1] Played-match filter ─────────────────────────────────────────
def _played_matches(all_m):
    """Keep only fixtures that have actually been PLAYED and COLLECTED.
 
    THIS IS THE MAIN FIX. On an ongoing season sb.matches() returns the full
    fixture list. Picking the 'last N matches' by date without this filter
    selects future games, which have no events — hence blank pass networks,
    blank GK distribution, blank build-up, blank box entries, blank shot maps
    and a blank defensive heatmap.
    """
    df = all_m.copy()
    n0 = len(df)
    if "match_date" in df.columns:
        df["match_date"] = pd.to_datetime(df["match_date"], errors="coerce")
 
    # 1. StatsBomb collection status — the authoritative signal.
    #    Values seen: available / scheduled / processing / collecting / deleted
    if "match_status" in df.columns:
        avail = df[df["match_status"].astype(str).str.lower().eq("available")]
        if not avail.empty:
            df = avail
        else:
            statuses = sorted(df["match_status"].astype(str).unique())[:6]
            print(f"  WARNING: no matches with match_status='available' "
                  f"(saw {statuses}) — falling back to date/score filter")
 
    # 2. Must have a result recorded
    for c in ["home_score", "away_score"]:
        if c in df.columns:
            df = df[df[c].notna()]
 
    # 3. Must be in the past (guards against pre-loaded fixtures)
    if "match_date" in df.columns:
        cutoff = pd.Timestamp.now().normalize() + pd.Timedelta(days=1)
        df = df[df["match_date"].notna() & (df["match_date"] < cutoff)]
 
    excluded = n0 - len(df)
    print(f"  [fixtures] {n0} in season -> {len(df)} played & available "
          f"({excluded} unplayed/uncollected excluded)")
    return df
 
 
# ── [LIVE FIX 3] Column normalisation ────────────────────────────────────────
def _normalise_events(df):
    """Force every events frame to canonical SHORT column names.
 
    Live / provisional data arrives json_normalize-style (`type_name`,
    `team_name`, `player_name`, ...) or with nested dicts
    ({'id': 30, 'name': 'Pass'}). Everything downstream expects `type`, `team`,
    `player`, ... Running this once at fetch time means no plotting function has
    to care which shape the API returned. Idempotent, so cached frames from
    earlier runs get fixed too.
    """
    if not isinstance(df, pd.DataFrame):
        return pd.DataFrame()
    if df.empty:
        return df
 
    ev = df.copy()
 
    BASES = [
        "type", "team", "player", "position", "play_pattern",
        "pass_type", "pass_outcome", "pass_recipient", "pass_height",
        "pass_technique", "pass_body_part",
        "shot_outcome", "shot_type", "shot_technique", "shot_body_part",
        "duel_type", "duel_outcome", "dribble_outcome",
        "interception_outcome", "clearance_body_part", "foul_committed_type",
        "ball_receipt_outcome", "goalkeeper_type", "goalkeeper_outcome",
        "substitution_replacement", "substitution_outcome",
        "bad_behaviour_card", "foul_committed_card",
    ]
 
    # 1. `<base>_name` -> `<base>`, merging if both somehow exist
    renames = {}
    for base in BASES:
        src = f"{base}_name"
        if src not in ev.columns:
            continue
        if base in ev.columns:
            ev[base] = ev[base].where(ev[base].notna(), ev[src])
            ev = ev.drop(columns=[src])
        else:
            renames[src] = base
    if renames:
        ev = ev.rename(columns=renames)
 
    # 2. nested dicts -> the name string. Restricted to BASES so that
    #    `tactics`, `location` and `related_events` are never touched.
    for base in BASES:
        if base in ev.columns and ev[base].dtype == object:
            s = ev[base]
            if s.map(lambda v: isinstance(v, dict)).any():
                ev[base] = s.map(
                    lambda v: v.get("name", v.get("id")) if isinstance(v, dict) else v)
 
    # 3. derive set-piece tagging if the provider hasn't supplied it yet
    ev = _synthesise_pass_types(ev)
    return ev
 
 
# ── [LIVE FIX 4] Derive set-piece tags on provisional data ───────────────────
def _synthesise_pass_types(ev):
    """Derive `pass_type` (and corner `pass_technique`) from coordinates when
    provisional data hasn't been tagged yet.
 
    Only runs when pass_type is genuinely absent or all-null — real provider
    tagging always wins. Free kicks are deliberately NOT guessed: they aren't
    identifiable from coordinates alone, so they stay null.
    """
    global _PT_SYNTHETIC, _PT_SYNTHETIC_LOGGED
 
    if "type" not in ev.columns:
        return ev
    if "pass_type" in ev.columns and ev["pass_type"].notna().any():
        return ev
 
    tmp    = _unpack_locs(ev)
    x, y   = tmp["x"],  tmp["y"]
    ex, ey = tmp["ex"], tmp["ey"]
    is_pass = ev["type"].astype(str).eq("Pass") & x.notna() & y.notna()
 
    # Corner: pass starting on the goal-line at either corner flag
    corner = is_pass & (x >= 118.5) & ((y <= 1.5) | (y >= 78.5))
    # Throw-in: pass starting on a touchline (corners already claimed above)
    throw  = is_pass & (~corner) & ((y <= 0.6) | (y >= 79.4))
    # Goal kick: from inside the 6-yard box, central
    gk     = is_pass & (~corner) & (~throw) & (x <= 8) & y.between(26.0, 54.0)
    if "position" in ev.columns:
        pos = ev["position"].astype(str)
        gk  = gk & (pos.str.contains("Goalkeeper", na=False) | ev["position"].isna())
 
    pt = pd.Series(np.nan, index=ev.index, dtype=object)
    pt[gk]     = "Goal Kick"
    pt[throw]  = "Throw-in"
    pt[corner] = "Corner"
    ev["pass_type"] = pt
 
    n_c, n_t, n_g = int(corner.sum()), int(throw.sum()), int(gk.sum())
    if n_c or n_t or n_g:
        _PT_SYNTHETIC = True
        if not _PT_SYNTHETIC_LOGGED:
            _PT_SYNTHETIC_LOGGED = True
            print(f"  [synthetic pass_type] no set-piece tagging in this data — "
                  f"deriving Corner/Throw-in/Goal Kick from coordinates "
                  f"(first frame: {n_c} corners, {n_t} throw-ins, {n_g} goal "
                  f"kicks). Free kicks are not derivable.")
 
    # Corner delivery type: short vs crossed, by delivery distance.
    # In/outswing is NOT derivable — it will read 0% on the corner slide.
    if "pass_technique" not in ev.columns or not ev["pass_technique"].notna().any():
        dist = np.hypot(ex - x, ey - y)
        tech = pd.Series(np.nan, index=ev.index, dtype=object)
        tech[corner & (dist <  15)] = "Short"
        tech[corner & (dist >= 15)] = "Crossed"
        ev["pass_technique"] = tech
 
    return ev
 
 
def fetch_matches(extra=0):
    """Most-recent PLAYED matches for OPP_TEAM, newest first.
 
    [LIVE FIX 1] unplayed fixtures are filtered out.
    [LIVE FIX 2] the fixture list is cached with a TTL.
    `extra` returns spare candidates so the caller can skip matches whose
    events aren't collected yet. Sort is now newest-first.
    """
    all_m = _cached(f"matches_{COMP_ID}_{SEASON_ID}",
                    lambda: sb.matches(competition_id=COMP_ID,
                                       season_id=SEASON_ID, creds=CREDS),
                    ttl_hours=SEASON_CACHE_TTL_HOURS)
    all_m = _played_matches(all_m)
 
    team_m = all_m[(all_m["home_team"] == OPP_TEAM) |
                   (all_m["away_team"] == OPP_TEAM)].copy()
    if team_m.empty:
        print(f"  WARNING: no played matches found for {OPP_TEAM!r} in "
              f"competition {COMP_ID} season {SEASON_ID}. Check the spelling "
              f"against the team names in sb.matches().")
        return team_m
 
    team_m = team_m.sort_values("match_date", ascending=False).head(N_MATCHES + extra)
    team_m["label"] = team_m.apply(
        lambda r: f"vs {r['away_team']}" if r["home_team"] == OPP_TEAM
                  else f"vs {r['home_team']}", axis=1)
    return team_m
 
 
def _fetch_events(match_id: int) -> pd.DataFrame:
    """Fetch + normalise events for one match.
 
    [LIVE FIX 5] The old version's version-fallback never worked: statsbombpy's
    sb.events() has no `version` kwarg, so every `sb.events(..., version=ver)`
    call raised TypeError straight into `except Exception: continue`. Version
    selection is now done properly, by overriding api_client.VERSIONS["events"],
    and a working version is remembered for the rest of the run.
 
    The pd.concat monkey-patch (empty-frame crash on newer pandas) is kept.
    """
    global _EVENT_API_VERSION
    import statsbombpy.sb as _sb_mod
    try:
        from statsbombpy import api_client as _api
    except Exception:
        _api = None
 
    _orig = pd.concat
 
    def _safe(objs, *a, **kw):
        if isinstance(objs, (list, tuple)):
            objs = [o for o in objs if isinstance(o, pd.DataFrame) and not o.empty]
            if not objs:
                return pd.DataFrame()
        return _orig(objs, *a, **kw)
 
    def _try(version=None):
        if version is None:
            return sb.events(match_id=match_id, creds=CREDS)
        if _api is None or not hasattr(_api, "VERSIONS"):
            return pd.DataFrame()
        prev = _api.VERSIONS.get("events")
        try:
            _api.VERSIONS["events"] = version
            return sb.events(match_id=match_id, creds=CREDS)
        finally:
            if prev is not None:
                _api.VERSIONS["events"] = prev
 
    pd.concat          = _safe
    _sb_mod.pd.concat  = _safe
    try:
        order = ([_EVENT_API_VERSION] if _EVENT_API_VERSION else []) \
                + [None, "v8", "v9", "v10", "v11"]
        seen = set()
        for ver in order:
            if ver in seen:
                continue
            seen.add(ver)
            try:
                df = _try(ver)
            except Exception as e:
                print(f"  [events {match_id}] version {ver or 'default'} failed: "
                      f"{type(e).__name__}")
                continue
            if isinstance(df, pd.DataFrame) and not df.empty:
                if ver is not None:
                    _EVENT_API_VERSION = ver
                    print(f"  [events {match_id}] version {ver} returned {len(df)} rows")
                return _normalise_events(df)
        print(f"  WARNING: events {match_id} returned 0 rows on all API versions "
              f"(match may not be collected yet)")
        return pd.DataFrame()
    finally:
        pd.concat         = _orig
        _sb_mod.pd.concat = _orig
 
 
def fetch_all_match_data():
    """Fetch the last N_MATCHES played games that actually HAVE event data.
 
    [LIVE FIX 1] On a live season the most recent game is often played but not
    yet collected. Rather than emitting a blank slide, walk back through spare
    candidates until N_MATCHES with real events are found.
    """
    candidates = fetch_matches(extra=6)
    result = []
    for _, row in candidates.iterrows():
        if len(result) >= N_MATCHES:
            break
        mid = row["match_id"]
        events = _normalise_events(
            _cached(f"events_{mid}", lambda m=mid: _fetch_events(m)))
        if events is None or events.empty:
            print(f"  [skip] {row['label']} ({row.get('match_date')}) — "
                  f"0 events, not collected yet")
            continue
        lineups = _cached(f"lineups_{mid}",
                          lambda m=mid: sb.lineups(match_id=m, creds=CREDS))
        result.append({
            "match_id":   mid,
            "label":      row["label"],
            "match_date": row.get("match_date"),
            "events":     events,
            "lineups":    lineups if isinstance(lineups, dict) else {},
            "home_team":  row["home_team"],
            "away_team":  row["away_team"],
        })
 
    if len(result) < N_MATCHES:
        print(f"  WARNING: only {len(result)}/{N_MATCHES} matches have event "
              f"data. Slides will be built from what's available.")
 
    result.sort(key=lambda d: pd.Timestamp(d["match_date"])
                if d.get("match_date") is not None else pd.Timestamp.min)
    _coverage_report(result)
    return result
 
 
def fetch_all_season_match_data():
    """All PLAYED matches for OPP_TEAM this season — used for corners and key
    passes. [LIVE FIX 1] skips unplayed fixtures and uncollected matches."""
    all_m = _cached(f"matches_{COMP_ID}_{SEASON_ID}",
                    lambda: sb.matches(competition_id=COMP_ID,
                                       season_id=SEASON_ID, creds=CREDS),
                    ttl_hours=SEASON_CACHE_TTL_HOURS)
    all_m = _played_matches(all_m)
 
    team_m = all_m[(all_m["home_team"] == OPP_TEAM) |
                   (all_m["away_team"] == OPP_TEAM)].copy()
    if team_m.empty:
        print(f"  WARNING: no played matches for {OPP_TEAM} this season")
        return []
    team_m = team_m.sort_values("match_date")
    team_m["label"] = team_m.apply(
        lambda r: f"vs {r['away_team']}" if r["home_team"] == OPP_TEAM
                  else f"vs {r['home_team']}", axis=1)
 
    result, skipped = [], 0
    for i, (_, row) in enumerate(team_m.iterrows(), 1):
        mid = row["match_id"]
        print(f"  [season {i}/{len(team_m)}] {row['label']}")
        events = _normalise_events(
            _cached(f"events_{mid}", lambda m=mid: _fetch_events(m)))
        if events is None or events.empty:
            skipped += 1
            continue
        result.append({
            "match_id":   mid,
            "label":      row["label"],
            "match_date": row.get("match_date"),
            "events":     events,
            "lineups":    _cached(f"lineups_{mid}",
                                  lambda m=mid: sb.lineups(match_id=m, creds=CREDS)),
            "home_team":  row["home_team"],
            "away_team":  row["away_team"],
        })
    print(f"  [season data] {len(result)} matches with events for {OPP_TEAM}"
          f"{f' ({skipped} not collected)' if skipped else ''}")
    return result
 
 
def fetch_player_season_stats():
    return _cached(f"pss_{COMP_ID}_{SEASON_ID}",
                   lambda: sb.player_season_stats(competition_id=COMP_ID,
                                                  season_id=SEASON_ID, creds=CREDS),
                   ttl_hours=SEASON_CACHE_TTL_HOURS)   # [LIVE FIX 2]
 
def fetch_team_season_stats():
    return _cached(f"tss_{COMP_ID}_{SEASON_ID}",
                   lambda: sb.team_season_stats(competition_id=COMP_ID,
                                                season_id=SEASON_ID, creds=CREDS),
                   ttl_hours=SEASON_CACHE_TTL_HOURS)   # [LIVE FIX 2]
 
 
def _coverage_report(all_match_data):
    """[LIVE FIX 6] Print what's actually present per match, so thin data is
    visible up front instead of showing up later as a mystery blank slide."""
    if not all_match_data:
        print("\n  !! NO MATCH DATA AT ALL — every event-based slide will be "
              "empty. Check team spelling, competition/season ids, and whether "
              "any matches have been played yet.\n")
        return
    CHECK = [("pass_type",         "set pieces"),
             ("pass_technique",    "corner swing"),
             ("position",          "build-up zones"),
             ("shot_statsbomb_xg", "shot maps"),
             ("pass_shot_assist",  "key passes"),
             ("pass_recipient",    "networks")]
    print("\n  ── Data coverage ────────────────────────────────────────────")
    print(f"  {'match':<26}{'events':>7}  missing fields")
    for md in all_match_data:
        ev = md.get("events")
        n  = 0 if not isinstance(ev, pd.DataFrame) else len(ev)
        if n == 0:
            note = "NO EVENTS"
        else:
            missing = [lbl for col, lbl in CHECK
                       if col not in ev.columns or not ev[col].notna().any()]
            note = ", ".join(missing) if missing else "complete"
        print(f"  {str(md.get('label'))[:25]:<26}{n:>7}  {note}")
    if _PT_SYNTHETIC:
        print("  NOTE: set-piece tags derived from coordinates — corner "
              "in/outswing % will read 0.")
    print("  ─────────────────────────────────────────────────────────────\n")
 
 
# ══════════════════════════════════════════════════════════════════════════════
# SECTION 2 — SHARED PLOT HELPERS
# ══════════════════════════════════════════════════════════════════════════════
 
def _safe_team_events(all_match_data, team=None):
    """Concat events from all matches, normalising column names first.
 
    [LIVE FIX 3] The old ad-hoc team_name->team rename is replaced by the full
    _normalise_events() pass, which also fixes type/player/pass_recipient/etc.
    """
    frames = []
    for md in all_match_data:
        ev = _normalise_events(md.get("events"))
        if ev.empty:
            continue
        if "team" not in ev.columns:
            print(f"  WARNING: events for match {md.get('match_id')} have no "
                  f"team column. Available: {list(ev.columns[:8])}")
            continue
        if team:
            ev = ev[ev["team"] == team]
        if not ev.empty:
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
    return None
 
# After _normalise_events() these all resolve to the short name. They are kept
# so that any frame that somehow skipped normalisation still works.
def _type(ev):   return _col(ev, "type",           "type_name")
def _team(ev):   return _col(ev, "team",           "team_name")
def _player(ev): return _col(ev, "player",         "player_name")
def _recip(ev):  return _col(ev, "pass_recipient", "pass_recipient_name")
def _pos(ev):    return _col(ev, "position",       "position_name")
def _ptype(ev):  return _col(ev, "pass_type",      "pass_type_name")
def _pout(ev):   return _col(ev, "pass_outcome",   "pass_outcome_name")
def _sout(ev):   return _col(ev, "shot_outcome",   "shot_outcome_name")
 
 
def _is_corner_location(df):
    """Spatial corner detection for provisional data lacking pass_type.
    StatsBomb corners start within ~1.5 units of the corner flags."""
    return (df["x"] >= 118.5) & ((df["y"] <= 1.5) | (df["y"] >= 78.5))
 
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
# [LIVE FIX 3] This whole section used hardcoded `type`/`team`/`player`/
# `pass_recipient`. On live data those columns are `type_name`/`team_name`/... so
# the network came out empty (or raised KeyError). All three helpers now run
# through _normalise_events() and guard every assumption.
# ══════════════════════════════════════════════════════════════════════════════
 
def _build_player_jersey_map(lineups):
    """{player_name: jersey_number} — tolerant of missing/renamed columns."""
    mapping = {}
    if not isinstance(lineups, dict):
        return mapping
    for _team_name, lineup_df in lineups.items():
        if not isinstance(lineup_df, pd.DataFrame) or lineup_df.empty:
            continue
        ncol = next((c for c in ["player_name", "player", "player_nickname"]
                     if c in lineup_df.columns), None)
        jcol = next((c for c in ["jersey_number", "jersey", "shirt_number"]
                     if c in lineup_df.columns), None)
        if not ncol or not jcol:
            continue
        for _, row in lineup_df.iterrows():
            if pd.notna(row[ncol]) and pd.notna(row[jcol]):
                mapping[row[ncol]] = int(row[jcol])
    return mapping
 
 
def _process_passes(events_df, player_jersey_mapping):
    """Average positions + pass pairs, using canonical column names."""
    empty = (pd.DataFrame(columns=["x", "y"]),
             pd.DataFrame(columns=["jersey_number", "recipient_jersey_number",
                                   "pass_count"]))
    ev = _unpack_locs(_normalise_events(events_df))
    if ev.empty or "type" not in ev.columns:
        return empty
 
    passes = ev[ev["type"].astype(str) == "Pass"].copy()
    if passes.empty:
        return empty
    if "player" not in passes.columns or "pass_recipient" not in passes.columns:
        print("  WARNING: pass network — no player / pass_recipient columns")
        return empty
 
    if "pass_outcome" in passes.columns:          # completed passes only
        passes = passes[passes["pass_outcome"].isna()]
    passes = passes.dropna(subset=["x", "y", "ex", "ey", "player", "pass_recipient"])
    if passes.empty:
        return empty
 
    passes["jersey_number"]           = passes["player"].map(player_jersey_mapping)
    passes["recipient_jersey_number"] = passes["pass_recipient"].map(player_jersey_mapping)
    passes = passes.dropna(subset=["jersey_number", "recipient_jersey_number"])
    if passes.empty:
        print("  WARNING: pass network — no player names matched the lineup "
              "jersey map")
        return empty
    passes["jersey_number"]           = passes["jersey_number"].astype(int)
    passes["recipient_jersey_number"] = passes["recipient_jersey_number"].astype(int)
 
    average_locs   = passes.groupby("jersey_number").agg(x=("x", "mean"),
                                                         y=("y", "mean"))
    passes_between = (passes.groupby(["jersey_number", "recipient_jersey_number"])
                            .size().reset_index(name="pass_count"))
    return average_locs, passes_between
 
 
def _subs_from_events(events_df, team_name, player_jersey_mapping):
    """Jersey numbers of players who came on during the match."""
    subs = set()
    ev = _normalise_events(events_df)
    if ev.empty or "type" not in ev.columns or "team" not in ev.columns:
        return subs
    mask = (ev["type"].astype(str) == "Substitution") & (ev["team"] == team_name)
    if "substitution_replacement" in ev.columns:
        for name in ev.loc[mask, "substitution_replacement"].dropna().astype(str).unique():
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
    """Draw offset arrow — port of plot_arrow() from the match report script."""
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
    events  = _normalise_events(md.get("events"))
    lineups = md.get("lineups") or {}
    mid     = md.get("match_id")
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    path = os.path.join(OUTPUT_DIR, f"pass_network_{mid}.png")
 
    def _blank(msg):
        """[LIVE FIX 6] Say WHY it's blank rather than emitting an empty pitch."""
        pitch = VerticalPitch(pitch_type="statsbomb", pitch_color=PITCH_BG,
                              line_color=PITCH_LINE, linewidth=1.2)
        fig, ax = pitch.draw(figsize=(4.0, 6.0))
        fig.patch.set_facecolor(PITCH_BG)
        ax.text(40, 60, msg, color="#888888", ha="center", va="center", fontsize=11)
        fig.savefig(path, dpi=150, bbox_inches="tight", facecolor=PITCH_BG)
        plt.close(fig)
        print(f"  → {path} ({msg})")
        return path
 
    if events.empty or "team" not in events.columns:
        return _blank("No event data")
 
    player_jersey_mapping = _build_player_jersey_map(lineups)
    if not player_jersey_mapping:
        return _blank("No lineup data")
 
    team_events = events[events["team"] == OPP_TEAM]
    if team_events.empty:
        return _blank(f"No events for {OPP_TEAM}")
 
    subs = _subs_from_events(events, OPP_TEAM, player_jersey_mapping)
    avg_locs, passes_between = _process_passes(team_events, player_jersey_mapping)
    if avg_locs.empty or passes_between.empty:
        return _blank("No completed passes")
 
    pitch = VerticalPitch(pitch_type="statsbomb", pitch_color=PITCH_BG,
                          line_color=PITCH_LINE, linewidth=1.2,
                          corner_arcs=True, stripe=False)
    fig, ax = pitch.draw(figsize=(4.0, 6.0))
    fig.patch.set_facecolor(PITCH_BG)
 
    MIN_PASSES = 3
    max_pass_count = max(1, int(passes_between["pass_count"].max()))
 
    # Draw arrows
    for _, row in passes_between.iterrows():
        if row["pass_count"] < MIN_PASSES:
            continue
        jn1, jn2 = row["jersey_number"], row["recipient_jersey_number"]
        if jn1 not in avg_locs.index or jn2 not in avg_locs.index:
            continue
        s, e = avg_locs.loc[jn1], avg_locs.loc[jn2]
        _plot_arrow_on_vpitch(ax, s["x"], s["y"], e["x"], e["y"], row["pass_count"])
 
    # Draw nodes
    for jersey_number, row in avg_locs.iterrows():
        total_passes = passes_between.loc[
            passes_between["jersey_number"] == jersey_number, "pass_count"].sum()
        size   = _calculate_marker_size(total_passes, max_pass_count)
        marker = "s" if jersey_number in subs else "o"
        ax.scatter(row["y"], row["x"], s=size, marker=marker,
                   color=OPP_COLOR, edgecolors="black", linewidths=2, zorder=4)
        ax.text(row["y"], row["x"], str(int(jersey_number)),
                color="white", fontsize=14, ha="center", va="center",
                fontweight="bold", zorder=5)
 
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
 
def plot_style_radar(tss):
    n      = len(RADAR_METRICS)
    angles = [2*np.pi*i/n for i in range(n)]
 
    # [LIVE FIX 6] guard: season stats can be missing entirely early in a season
    if tss is None or not isinstance(tss, pd.DataFrame) or tss.empty:
        print("  Radar: team_season_stats empty — skipping")
        return ""
 
    # Build percentile ranks
    col = "team_name" if "team_name" in tss.columns else "team"
    # Diagnostic: warn about missing radar metric columns
    missing_cols = [m[0] for m in RADAR_METRICS if m[0] not in tss.columns]
    if missing_cols:
        print(f"  Radar: {len(missing_cols)} metric(s) not in TSS: {missing_cols}")
        tss_radar_like = [c for c in tss.columns if any(k in c for k in ["possession","ppda","press","prog","xg","pace","cross","gk","def"])]
        if tss_radar_like:
            print(f"  TSS cols available: {tss_radar_like[:12]}")
    all_vals = {m[0]: tss[m[0]].dropna().tolist() for m in RADAR_METRICS if m[0] in tss.columns}
    radar, raw = {}, {}
    for team in [OPP_TEAM, HOME_TEAM]:
        row = _team_row(tss, team)
        if row is None:
            print(f"  Radar: no season-stats row for {team!r}")
        rv, pv = [], []
        for field, _, lower in RADAR_METRICS:
            if row is None or field not in tss.columns or pd.isna(row[field]):
                rv.append(float("nan")); pv.append(0.5)
            else:
                v = float(row[field])
                rv.append(v)
                pv.append(_pct_rank(v, all_vals.get(field,[]), lower))
        raw[team], radar[team] = rv, pv
 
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
 
    handles = [mpatches.Patch(color=colors.get(t,"grey"), label=t)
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
    _pc = _pos(gk)
    if _pc:
        _gk_filt = gk[gk[_pc].astype(str).str.contains("Goalkeeper", na=False)]
        if not _gk_filt.empty:
            gk = _gk_filt
        # else: position col exists but no GK tagged — keep all passes
 
    def make_panel(df, fname):
        df = df.dropna(subset=["x","y","ex","ey"])
        # Vertical full pitch — GK at bottom, passes go upward
        pitch = VerticalPitch(pitch_type="statsbomb", pitch_color=PITCH_BG,
                              line_color=PITCH_LINE, linewidth=1.2, corner_arcs=True)
        fig, ax = pitch.draw(figsize=(4.0, 6.0))
        fig.patch.set_facecolor(PITCH_BG)
        _poc = _pout(df)
        ok  = df[df[_poc].isna()]  if _poc else df
        bad = df[df[_poc].notna()] if _poc else pd.DataFrame()
        if not ok.empty:
            pitch.lines(ok["x"],ok["y"],ok["ex"],ok["ey"],
                        ax=ax, color="#9e2a2b", lw=2, comet=True, alpha=0.85, zorder=3)
        if not bad.empty:
            pitch.lines(bad["x"],bad["y"],bad["ex"],bad["ey"],
                        ax=ax, color="#e09f3e", lw=1.5, comet=True, alpha=0.75, zorder=3)
        return _save_v(fig, fname)
 
    _ptc = _ptype(gk)
    if _ptc and gk[_ptc].notna().any():
        goal_kicks = gk[gk[_ptc].astype(str).str.contains("Goal Kick", na=False)]
        open_play  = gk[~gk[_ptc].astype(str).str.contains("Goal Kick", na=False)]
        # Fallback: if pass_type exists but nothing tagged Goal Kick, use x position
        if goal_kicks.empty and "x" in gk.columns:
            goal_kicks = gk[gk["x"] <= 6]
            open_play  = gk[gk["x"] > 6]
    elif "x" in gk.columns:
        # No pass_type tagging at all — split by x: goal kicks from 6yd box
        goal_kicks = gk[gk["x"] <= 6]
        open_play  = gk[gk["x"] > 6]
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
        _pc2 = _pos(df)
        if _pc2:
            _df_pos = df[df[_pc2].isin(cfg["positions"])]
            if not _df_pos.empty:
                df = _df_pos
            # else: position tagged but none match — keep spatial-only filter
        # Filter by spatial zone (origin of pass)
        df = df[(df["x"]>=cfg["x_min"]) & (df["x"]<=cfg["x_max"]) &
                (df["y"]>=cfg["y_min"]) & (df["y"]<=cfg["y_max"])]
 
        _poc = _pout(df)
        ok  = df[df[_poc].isna()]  if _poc else df
        bad = df[df[_poc].notna()] if _poc else pd.DataFrame()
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
    Panel 1 — passes into box (Brown Red) vs carries into box (Honey Bronze).
    Panel 2 — heatmap of origins of all successful entries.
    """
    all_ev = _safe_team_events(all_match_data, team=OPP_TEAM)
    if all_ev.empty: return ["",""]
    all_ev = _unpack_locs(all_ev.copy())
 
    tc = _type(all_ev)
 
    def _successful(df):
        """Keep only successful: pass_outcome null = completed. Safe when col absent."""
        if df.empty: return df
        _poc = _pout(df)
        if _poc:
            return df[df[_poc].isna()]
        return df  # no outcome col → treat all as successful
 
    # Successful passes into box
    passes = all_ev[all_ev[tc]=="Pass"].dropna(subset=["x","y","ex","ey"])
    passes = passes[(passes["ex"]>=102)&(passes["ey"]>=18)&(passes["ey"]<=62)]
    passes = _successful(passes)
 
    # Successful carries into box (carries have no outcome column — all successful)
    carries = all_ev[all_ev[tc]=="Carry"].dropna(subset=["x","y","ex","ey"])
    carries = carries[(carries["ex"]>=102)&(carries["ey"]>=18)&(carries["ey"]<=62)]
 
    COLOR_PASS  = "#9e2a2b"   # Brown Red — passes
    COLOR_CARRY = "#e09f3e"   # Honey Bronze — carries
 
    # Panel 1 — passes and carries into box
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
    if passes.empty: return []
 
    # pass_shot_assist is the correct StatsBomb field for "last pass before shot"
    kp_col = next((c for c in ["pass_shot_assist","pass_key_pass","pass_goal_assist"]
                   if c in passes.columns), None)
    if kp_col:
        kp = passes[passes[kp_col].fillna(False)==True]
        if kp.empty:
            # Column exists but no True values — widen search
            for alt in ["pass_key_pass","pass_shot_assist","pass_goal_assist"]:
                if alt in passes.columns and alt != kp_col:
                    alt_kp = passes[passes[alt].fillna(False)==True]
                    if not alt_kp.empty:
                        kp = alt_kp; kp_col = alt; break
    else:
        # [LIVE FIX 6] Provisional data has no shot-assist flags. Showing every
        # pass here would be misleading, so say so and skip the slide.
        print("  Key passes: no pass_shot_assist / pass_key_pass column in this "
              "data — skipping (provisional season data isn't flagged yet)")
        return []
    if kp_col:
        print(f"  Key passes: using column {kp_col!r}, found {len(kp)} passes")
 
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
        surname = str(player).split()[-1]
        n = len(pdf)
        ax.text(1, 79, f"{surname} — {n} key passes",
                color=OPP_COLOR, fontsize=9, fontweight="bold",
                ha="left", va="top",
                path_effects=[pe.withStroke(linewidth=2.5, foreground="white")])
        plt.tight_layout(pad=0.3)
        paths.append(_save_v(fig, f"kp_{str(player).replace(' ','_')}.png"))
    return paths
 
 
# ── OBV bars — from player_season_stats ───────────────────────────────────────
def plot_obv_bars(pss):
    """
    Pass OBV and Dribble & Carry OBV from player_season_stats.
    Tries multiple likely field name variants from StatsBomb's PSS schema.
    """
    paths = []
    if pss is None or not isinstance(pss, pd.DataFrame) or pss.empty: return paths
 
    tcol = "team_name" if "team_name" in pss.columns else "team"
    df = pss[pss[tcol]==OPP_TEAM].copy() if tcol in pss.columns else pss.copy()
    if df.empty:
        print(f"  OBV: no player_season_stats rows for {OPP_TEAM}")
        return paths
 
    # All known StatsBomb PSS column variants for OBV
    PASS_OBV_CANDIDATES = [
        "player_season_obv_90",
        "player_season_obv_pass_net",
        "player_season_obv_pass",
        "obv_90", "obv_pass_net", "obv_pass",
        "player_season_obv",
    ]
    DC_OBV_CANDIDATES = [
        "player_season_obv_dribble_carry_90",
        "player_season_obv_dribble_carry_net",
        "player_season_obv_dribble_carry",
        "obv_dribble_carry_90", "obv_dribble_carry_net", "obv_dribble_carry",
        "player_season_obv_dribble",
    ]
    # Diagnostic: print available PSS columns if nothing found
    if not any(c in df.columns for c in PASS_OBV_CANDIDATES + DC_OBV_CANDIDATES):
        obv_like = [c for c in df.columns if "obv" in c.lower() or "on_ball" in c.lower()]
        print(f"  OBV: no matching column. Available PSS cols with 'obv': {obv_like or [c for c in df.columns[:15]]}")
    NAME_COL = next((c for c in ["player_name","player"] if c in df.columns), None)
 
    for candidates, label, fname in [
        (PASS_OBV_CANDIDATES, "OBV per 90", "obv_pass"),
        (DC_OBV_CANDIDATES,   "Dribble & Carry OBV", "obv_dribble"),
    ]:
        col = next((c for c in candidates if c in df.columns), None)
        if col is None: continue
 
        d = df.dropna(subset=[col]).nlargest(10, col).copy()
        if d.empty: continue
        d["label"] = d[NAME_COL].apply(lambda n: str(n).split()[-1]) if NAME_COL else d.index.astype(str)
        d = d.sort_values(col)   # ascending so largest bar is at top
 
        fig, ax = plt.subplots(figsize=(4.5, 4.2))
        fig.patch.set_facecolor("white"); ax.set_facecolor("white")
        # Gradient: darkest = largest value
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
    """npxG per 90 from player_season_stats with gradient bars."""
    if pss is None or not isinstance(pss, pd.DataFrame) or pss.empty: return []
 
    tcol = "team_name" if "team_name" in pss.columns else "team"
    df   = pss[pss[tcol]==OPP_TEAM].copy() if tcol in pss.columns else pss.copy()
    if df.empty: return []
 
    XG_CANDIDATES = [
        "player_season_np_xg_per_90",
        "player_season_np_xg_90",
        "player_season_xg_per_90",
        "player_season_xg_90",
        "np_xg_per_90", "xg_per_90",
        "player_season_npxg_90", "player_season_npxg_per_90",
        "player_season_np_xg",   # total (fallback)
        "player_season_xg",
    ]
    col = next((c for c in XG_CANDIDATES if c in df.columns), None)
    if col is None:
        xg_like = [c for c in df.columns if "xg" in c.lower() or "goal" in c.lower()]
        print(f"  xG: no column found. Available cols with 'xg': {xg_like or list(df.columns[:15])}")
        return []
 
    NAME_COL = next((c for c in ["player_name","player"] if c in df.columns), None)
    d = df.dropna(subset=[col]).nlargest(10, col).copy()
    if d.empty: return []
    d["label"] = d[NAME_COL].apply(lambda n: str(n).split()[-1]) if NAME_COL else d.index.astype(str)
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
            goal = (str(s[sout]) == "Goal") if (sout and pd.notna(s.get(sout))) else False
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
            goals    = (shots[sout].astype(str)=="Goal").sum() if sout else 0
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
        sout   = _sout(shots)  # may be None for provisional data
        import matplotlib.colors as mc
        cmap   = mc.LinearSegmentedColormap.from_list("xg_cmap", ["#fff3b0","#e09f3e","#9e2a2b"])
 
        goals_list2 = []
        for _, s in shots.iterrows():
            xg   = float(s[xg_col]) if xg_col and pd.notna(s[xg_col]) else 0.05
            goal = (str(s[sout]) == "Goal") if (sout and pd.notna(s.get(sout))) else False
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
            goals    = (shots[sout].astype(str)=="Goal").sum() if sout else 0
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
    else:
        print("  Defensive activity: no defensive events found "
              "(Pressure events are often absent from provisional data)")
    plt.tight_layout(pad=0.3)
    return _save(fig, "defensive_activity.png")
 
 
# ══════════════════════════════════════════════════════════════════════════════
# SECTION 7 — SET PIECE PLOTS
# ══════════════════════════════════════════════════════════════════════════════
 
def plot_indirect_fk(all_match_data):
    """Indirect FKs aimed towards the box (end x >= 80).
 
    [LIVE FIX 4] Free kicks are NOT identifiable from coordinates, so when the
    data has no real pass_type tagging this falls back to long deliveries into
    the box and labels itself a PROXY. Treat that version with caution.
    """
    all_ev = _safe_team_events(all_match_data, team=OPP_TEAM)
    if all_ev.empty: return ""
    all_ev = _unpack_locs(all_ev.copy())
 
    tc_fk = _type(all_ev)
    passes = all_ev[all_ev[tc_fk]=="Pass"].dropna(subset=["x","y","ex","ey"]) \
             if tc_fk else pd.DataFrame()
    if passes.empty: return ""
 
    _ptc = _ptype(passes)
    real_tags = (_ptc is not None and passes[_ptc].notna().any()
                 and not _PT_SYNTHETIC)
 
    if real_tags:
        fk = passes[passes[_ptc].astype(str).str.contains("Free Kick", na=False)]
    else:
        dist = np.hypot(passes["ex"]-passes["x"], passes["ey"]-passes["y"])
        fk = passes[(passes["x"].between(40, 102)) & (passes["ex"] >= 96) & (dist >= 20)]
        if _ptc:
            fk = fk[fk[_ptc].isna()]   # exclude derived corners / throw-ins
        print(f"  Indirect FK: no free-kick tagging in this data — showing "
              f"{len(fk)} long deliveries into the box as a PROXY only")
 
    fk = fk[fk["ex"] >= 80] if not fk.empty else fk
    if fk.empty: return ""
 
    _poc = _pout(fk)
    ok  = fk[fk[_poc].isna()]  if _poc else fk
    bad = fk[fk[_poc].notna()] if _poc else pd.DataFrame()
 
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
    if not real_tags:
        ax.scatter([],[],color="none",s=1,label="PROXY: no FK tagging in data")
    ax.legend(loc="lower left", fontsize=7, frameon=False)
    plt.tight_layout(pad=0.3)
    return _save(fig, "indirect_fk.png")
 
 
def plot_throw_ins(all_match_data):
    all_ev = _safe_team_events(all_match_data, team=OPP_TEAM)
    if all_ev.empty: return ""
    all_ev = _unpack_locs(all_ev.copy())
    tc_ti = _type(all_ev)
    passes_ti = all_ev[all_ev[tc_ti]=="Pass"].dropna(subset=["x","y","ex","ey"]) \
                if tc_ti else pd.DataFrame()
 
    _ptc = _ptype(passes_ti) if not passes_ti.empty else None
    if _ptc and passes_ti[_ptc].notna().any():
        ti = passes_ti[passes_ti[_ptc].astype(str).str.contains("Throw-in", na=False)]
    else:
        # Fallback: passes starting on the touchline
        ti = passes_ti[(passes_ti["y"] < 0.6) | (passes_ti["y"] > 79.4)] \
             if not passes_ti.empty else pd.DataFrame()
 
    _poc = _pout(ti) if not ti.empty else None
    ok  = ti[ti[_poc].isna()]  if _poc else ti
    bad = ti[ti[_poc].notna()] if _poc else pd.DataFrame()
 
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
    Corners taken BY OPP_TEAM — concatenated across all matches.
    Returns [path_to_single_figure].
 
    [LIVE FIX 4] Works on provisional data because _normalise_events() has
    already derived pass_type='Corner' and pass_technique Short/Crossed from
    coordinates. In/outswing percentages will read 0 in that case — the swing
    direction genuinely isn't in the data.
    """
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
    _ptc_ev = _ptype(events)
    has_ptype = _ptc_ev is not None and events[_ptc_ev].notna().any()
 
    if has_ptype:
        corners = events[events[_ptc_ev] == "Corner"].copy()
    else:
        # Last-resort spatial detection (should already be handled upstream)
        tc_ev = _type(events)
        passes_ev = events[events[tc_ev]=="Pass"].dropna(subset=["x","y","ex","ey"]) \
                    if tc_ev else pd.DataFrame()
        corners = passes_ev[_is_corner_location(passes_ev)].copy() \
                  if not passes_ev.empty else pd.DataFrame()
    if corners.empty:
        print("  Corners (attacking): none detected")
        return [""]
 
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
            if "pass_assisted_shot_id" in shots_df.columns and "id" in events.columns:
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
        if groupby is None or groupby not in data.columns or data[groupby].dropna().empty:
            ax.axis("off"); return
        target = data.dropna(subset=[groupby]).groupby([groupby]).size().reset_index()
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
        if stats is None:
            axA.axis("off"); axB.axis("off"); axC.axis("off"); return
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
        if not non_short.empty:
            plot_bar(non_short, rc, "target", axB)
        else:
            axB.axis("off")
        plot_bar(data, pc, "corners_taken", axC)
 
    # ── figure layout — 3 rows × 4 cols ──────────────────────────────────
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
    caveat = ("\nNOTE: this season's data is not yet set-piece tagged — corners were "
              "identified from coordinates and swing direction is unavailable."
              if _PT_SYNTHETIC else "")
    fig.text(
        s="Goals, Shots and xG data refer to first point of contact from corner.\n"
          "For the purposes of this data visualisation a short corner is any corner not tagged as outswinging, inswinging\n"
          "or straight - this may include corners that are 'clipped' to the edge of the box, or otherwise." + caveat,
        x=0.02, y=1.01, fontsize=22, color=sbred)
 
    return [_save_white(fig, "corners_attacking.png")]
 
 
def plot_corners_defending(all_match_data):
    """
    Corners conceded (taken by teams other than OPP_TEAM).
    Returns [path_to_single_figure].
 
    [LIVE FIX 4] The old version returned early if pass_type was missing, which
    is exactly the live-season case. It now falls back to spatial detection.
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
 
    tc  = _team(all_ev)
    tyc = _type(all_ev)
    if tc is None or tyc is None: return [""]
 
    # passes by the OPPOSITION of OPP_TEAM (i.e. corners against OPP_TEAM)
    opp_passes = all_ev[(all_ev[tc] != team) & (all_ev[tyc] == "Pass")] \
                 .dropna(subset=["x","y","ex","ey"])
    if opp_passes.empty: return [""]
 
    _ptc = _ptype(opp_passes)
    if _ptc and opp_passes[_ptc].notna().any():
        df = opp_passes[opp_passes[_ptc] == "Corner"].copy()
    else:
        df = opp_passes[_is_corner_location(opp_passes)].copy()
    if df.empty:
        print("  Corners (defending): none detected")
        return [""]
 
    _poc2 = _pout(df)
    if _poc2 and df[_poc2].notna().any():
        df["success"] = (~df[_poc2].isna()).astype(int)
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
             f"Percentage is representative of first contacts won by {team} in each zone.\n"
             f"Number in bracket represents volume of deliveries to that area.\n"
             f"Bar chart lists players with more than one first contact.",
             fontsize=28)
 
    return [_save_white(fig, "corners_defending.png")]
 
 
def plot_hops(pss, all_match_data=None):
    """
    HOPS bars — one chart per team, from player_season_stats.
 
    [LIVE FIX 6] Picks the aerial-duel RATE column in preference order and
    scales the x-axis to the data. The old version hardcoded xlim(0, 1), so if
    the loose "hops or aerial in the column name" search landed on a count
    column (e.g. aerial_wins_90) every bar ran off the axis.
    """
    textc   = "#1d1d1d"
    bgcolor = "white"
 
    PREFER = ["player_season_hops_ratio", "player_season_hops",
              "player_season_aerial_ratio", "player_season_aerial_win_ratio",
              "hops_ratio", "hops"]
 
    def _pick_col(df):
        for c in PREFER:
            if c in df.columns and df[c].notna().any():
                return c, True
        for c in df.columns:
            lc = c.lower()
            if ("hops" in lc or "aerial" in lc) and df[c].notna().any():
                is_rate = ("ratio" in lc or "pct" in lc or "percent" in lc
                           or lc.endswith("hops"))
                return c, is_rate
        return None, False
 
    def _get(team_name):
        if pss is None or not isinstance(pss, pd.DataFrame) or pss.empty:
            return pd.DataFrame(), None, False
        tcol = "team_name" if "team_name" in pss.columns else "team"
        ncol = next((c for c in ["player_name","player"] if c in pss.columns), None)
        hcol, is_rate = _pick_col(pss)
        if not hcol or not ncol or tcol not in pss.columns:
            print(f"  HOPS: no usable column (name={ncol}, metric={hcol})")
            return pd.DataFrame(), None, False
        df = pss.loc[pss[tcol]==team_name, [ncol, hcol]].dropna().copy()
        df.columns = ["player_name", "HOPS"]
        return df.sort_values("HOPS", ascending=True), hcol, is_rate
 
    def _draw(team_name, color, fname):
        df, hcol, is_rate = _get(team_name)
        if df.empty:
            print(f"  HOPS: no data for {team_name} — season stats may not be "
                  f"populated yet for an ongoing season")
            return ""
        fig, ax = plt.subplots(figsize=(10, max(8, len(df) * 0.7)))
        fig.patch.set_facecolor(bgcolor)
        ax.set_facecolor(bgcolor)
        y = np.arange(len(df))
        ax.barh(y, df["HOPS"], color=color, height=0.6)
        ax.set_yticks(y)
        ax.set_yticklabels(df["player_name"], color=textc, fontsize=11)
        for i, v in enumerate(df["HOPS"]):
            ax.text(float(v)/2, i, f"{float(v):.2f}",
                    color="white", fontsize=10, ha="center", va="center",
                    fontweight="bold")
        ax.set_title(team_name, fontsize=14, color=textc, fontweight="bold", pad=10)
        ax.set_xlabel(hcol.replace("player_season_","").replace("_"," ").upper(),
                      fontsize=10, color=textc)
        top = float(df["HOPS"].max())
        ax.set_xlim(0, max(1.0, top*1.15) if is_rate else top*1.15)
        if is_rate:
            ax.axvline(0.6, color="#AAAAAA", lw=1, ls="--")
            ax.text(0.61, -0.6, "HOPS > 0.6", color="#AAAAAA", fontsize=9)
        for sp in ["right","top","left","bottom"]:
            ax.spines[sp].set_visible(False)
        ax.tick_params(bottom=False, labelbottom=True)
        plt.tight_layout(pad=0.5)
        return _save_white(fig, fname)
 
    p1 = _draw(OPP_TEAM,  OPP_COLOR,  "hops_opp.png")
    p2 = _draw(HOME_TEAM, HOME_COLOR, "hops_home.png")
    return [p for p in [p1, p2] if p]
 
 
# ══════════════════════════════════════════════════════════════════════════════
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
    """[LIVE FIX 6] A missing plot now SAYS it's missing on the slide, instead of
    rendering an anonymous grey rectangle that looks identical to a bug."""
    if path and os.path.exists(path):
        slide.shapes.add_picture(path, Inches(x), Inches(y),
                                  width=Inches(w), height=Inches(h))
    else:
        _rect(slide, x, y, w, h, fill="F7F7F7", line="CCCCCC")
        _tb(slide, "No data available for this metric",
            x+0.06, y + h/2 - 0.18, max(w-0.12, 0.5), 0.36,
            sz=9, bold=True, color="AAAAAA", align=PP_ALIGN.CENTER)
 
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
    n = len(paths)
    if n == 0: return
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
    if n == 0: return
    if n_cols is None: n_cols = n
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
    if not paths: return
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
    match_list = "  ·  ".join([m["label"] for m in matches_info]) or "no matches available"
    _tb(s, f"Last {len(matches_info)} matches: {match_list}",
        0.5, 4.38, 9.0, 0.4, sz=10, color=C_GREY)
    _tb(s, "hudlstatsbomb", 0.5, SLIDE_H-0.6, 3.0, 0.4, sz=14, bold=True, color=C_RED)
    _tb(s, "The contents of this report are private and confidential.",
        0.5, SLIDE_H-0.3, 7.0, 0.28, sz=7, color=C_FOOTER)
 
def slide_setup(prs, pass_pngs, match_labels):
    s = _new_slide(prs)
    _title(s, f"Set up – Last {len(pass_pngs)} Matches")
    _place_images_v(s, pass_pngs, match_labels)
    _annotation_panel(s,
        header_lines=[
            (f"In the last {len(pass_pngs)} Ekstraklasa games", 8, False, C_GREY),
            (f"{OPP_TEAM} deployed:", 8, False, C_GREY),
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
            ("Ekstraklasa 2025/2026", 8, False, C_GREY),
        ],
        bullets=["Possession style","Pressing intensity",
                 "Build-up directness","Set piece threat","Key stylistic edge"])
    _footer(s)
 
def slide_gk(prs, gk_paths):
    s = _new_slide(prs)
    _title(s, "GK Distribution – Last 3 Games")
    _place_portraits(s,
        [gk_paths[0] if len(gk_paths)>0 else "",
         gk_paths[1] if len(gk_paths)>1 else ""],
        ["Goal Kicks", "Open Play"])
    _tb(s, "● Successful", 0.4, SLIDE_H-0.85, 2.5, 0.28, sz=9, bold=True, color=C_RED)
    _tb(s, "● Unsuccessful", 3.0, SLIDE_H-0.85, 3.0, 0.28, sz=9, bold=True, color="#e09f3e")
    _annotation_panel(s,
        header_lines=[("GK Distribution", 10, True, C_BLACK),
                      ("Red = complete  ·  Amber = incomplete", 7, False, C_GREY)],
        bullets=["Distribution preference","Goal kick strategy",
                 "Open play tendency","Key vulnerability","Tactical implication"])
    _footer(s)
 
def slide_buildup(prs, bu_paths):
    s = _new_slide(prs)
    _title(s, "Build-up Play – Season")
    zone_labels = ["Left (LB / LWB)", "Central (CBs)", "Right (RB / RWB)"]
    _place_portraits(s, bu_paths[:3], zone_labels)
    _annotation_panel(s,
        header_lines=[("Build-up — Season", 10, True, C_BLACK),
                      ("Full backs: wide passes. CBs: central zone passes.", 7, False, C_GREY)],
        bullets=["Left full-back pattern","Central CB passes","Right full-back pattern",
                 "Dominant route","Pressing trigger"])
    _footer(s)
 
def slide_box_entries(prs, box_paths):
    s = _new_slide(prs)
    _title(s, "Box Entries – Last 3 Games")
    _place_portraits(s,
        [box_paths[0] if len(box_paths)>0 else "",
         box_paths[1] if len(box_paths)>1 else ""],
        ["Attempts (red=complete, amber=fail)", "Pass Origins"])
    _annotation_panel(s,
        header_lines=[("Box Entries", 10, True, C_BLACK),
                      ("Open play entries into the penalty area", 7, False, C_GREY)],
        bullets=["Volume & success rate","Entry route (wide vs half-space)",
                 "Pass vs carry split","Danger zone","Defensive recommendation"])
    _footer(s)
 
def slide_creative_threat(prs, kp_paths):
    s = _new_slide(prs)
    _title(s, "Creative Threat – Key Passes (Season)")
    n = min(len(kp_paths), 3)
    if n > 0:
        _place_portraits(s, kp_paths[:n], [""]*n)
    else:
        _place_portraits(s, [""], [""])   # [LIVE FIX 6] labelled placeholder
    _annotation_panel(s,
        header_lines=[("Key Passes – Top 3 Creators", 10, True, C_BLACK),
                      ("Passes leading directly to shots — full season", 7, False, C_GREY)],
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
                      ("Measures impact on chance creation", 7, False, C_GREY)],
        bullets=["Pass OBV standout","Dribble/carry standout",
                 "Combined threat","Volume vs quality","Key player to neutralise"])
    _footer(s)
 
def slide_xg(prs, xg_path):
    s = _new_slide(prs)
    _title(s, "xG Performance")
    _place_one_chart(s, xg_path, top=0.80)
    _annotation_panel(s,
        header_lines=[("xG per 90 – Season stats", 10, True, C_BLACK),
                      ("npxG per 90 minutes played", 7, False, C_GREY)],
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
                      ("All shots since season restart", 7, False, C_GREY)],
        bullets=["Main danger zone","Shot quality","Underperformance / overperformance",
                 "Rotation threat","Key shooter to watch"])
    _footer(s)
 
def slide_defensive_activity(prs, def_path):
    s = _new_slide(prs)
    _title(s, "Defensive Activity")
    _place_full_pitch(s, def_path, top=0.75)
    _annotation_panel(s,
        header_lines=[("Defensive Activity Heatmap", 10, True, C_BLACK),
                      ("Darker = more activity vs league average", 7, False, C_GREY)],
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
                      ("All shots against since season restart", 7, False, C_GREY)],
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
                      ("Goals/shots/xG = first contact. Short = not tagged swing/straight.", 7, False, C_GREY)],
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
                      ("% = first contacts won by defending team. Count in brackets.", 7, False, C_GREY)],
        bullets=["Right side vulnerability","Left side vulnerability",
                 "Back post threat","First contact winners","Exploit recommendation"])
    _footer(s)
 
def slide_hops(prs, hops_paths):
    s = _new_slide(prs)
    _title(s, "Heading – HOPS Rating")
    # HOPS charts are portrait — place with correct aspect
    _place_portraits(s,
        [hops_paths[0] if len(hops_paths) > 0 else "",
         hops_paths[1] if len(hops_paths) > 1 else ""],
        [OPP_TEAM, HOME_TEAM],
        top=0.72)
    _annotation_panel(s,
        header_lines=[("StatsBomb HOPS Rating", 10, True, C_BLACK),
                      ("Probability of winning aerial duels (0–1)", 7, False, C_GREY)],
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
            if os.path.isfile(fpath) and os.path.getsize(fpath) == 0:
                print(f"  [removing empty cache] {fname}")
                os.remove(fpath)
 
    all_matches        = fetch_all_match_data()
    all_season_matches = fetch_all_season_match_data()   # all matches — corners, key passes
    pss                = fetch_player_season_stats()
    tss                = fetch_team_season_stats()
 
    if not all_matches:
        print("\n  !! No match data — the deck will be built with placeholders.")
        print("     Common causes: OPP_TEAM spelling, wrong COMP_ID/SEASON_ID,")
        print("     or no matches played/collected yet this season.\n")
 
    # ── 2. Render all plots ───────────────────────────────────
    print("\n" + "="*55)
    print("STEP 2 — Rendering plots")
    print("="*55)
 
    print("\n[Pass networks]")
    pass_pngs = [plot_pass_network(md) for md in all_matches]
 
    print("\n[Style radar]")
    radar_png = plot_style_radar(tss)
 
    print("\n[GK distribution]")
    gk_paths = plot_gk_distribution(all_matches)
 
    print("\n[Build-up]")
    bu_paths = plot_buildup(all_matches)
 
    print("\n[Box entries]")
    box_paths = plot_box_entries(all_matches)
 
    print("\n[Key passes]")
    kp_paths = plot_key_passes(all_season_matches)
 
    print("\n[OBV bars]")
    obv_paths = plot_obv_bars(pss)
 
    print("\n[xG bars]")
    xg_paths = plot_xg_bars(pss)
 
    print("\n[Shot maps]")
    opp_shot_path      = plot_shot_map(all_matches, OPP_TEAM,  "shotmap_opp.png")
    opp_shots_conceded = plot_shot_map_conceded(all_matches, "shotmap_conceded.png")
 
    print("\n[Defensive activity]")
    def_path = plot_defensive_activity(all_matches)
 
    print("\n[Set pieces]")
    fk_path    = plot_indirect_fk(all_matches)
    ti_path    = plot_throw_ins(all_matches)
    ca_path    = plot_corners_attacking(all_season_matches)
    cd_path    = plot_corners_defending(all_season_matches)
    hops_paths = plot_hops(pss, all_matches)
 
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
    if _PT_SYNTHETIC:
        print("   NOTE: set-piece tags were derived from coordinates — corner "
              "swing direction unavailable, FK slide is a proxy.")
    return out
 
 
if __name__ == "__main__":
    build()
