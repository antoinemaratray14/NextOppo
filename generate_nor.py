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
    Exact script provided — fetches HOPS ratings from /api/v5/lineups for both teams.
    Falls back to PSS if API call fails (e.g. no HOPS in subscription).
    Returns [opp_path, home_path].
    """
    import requests as _req

    textc   = "#1d1d1d"
    bgcolor = "white"

    # ── fetch from lineups API ────────────────────────────────────────────────
    def get_team_hops(team_name):
        """Exact function from provided script — uses latest available match."""
        try:
            # Find latest available match for this team
            all_m_df = None
            if all_match_data:
                rows = []
                for md in all_match_data:
                    rows.append({
                        "match_id":    md["match_id"],
                        "home_team":   md.get("home_team",""),
                        "away_team":   md.get("away_team",""),
                        "match_date":  md.get("match_date",""),
                        "match_status": md.get("match_status","available"),
                    })
                all_m_df = pd.DataFrame(rows)

            if all_m_df is not None and not all_m_df.empty:
                team_matches = all_m_df[
                    (all_m_df["home_team"]==team_name) |
                    (all_m_df["away_team"]==team_name)
                ]
                # Filter to available matches if status column is populated
                if "match_status" in team_matches.columns and team_matches["match_status"].notna().any():
                    avail = team_matches[team_matches["match_status"]=="available"]
                    if not avail.empty:
                        team_matches = avail
                if team_matches.empty:
                    print(f"  HOPS: no matches found for {team_name}")
                    return pd.DataFrame()
                # Sort by date if available, else take last
                if "match_date" in team_matches.columns and team_matches["match_date"].notna().any():
                    team_matches = team_matches.sort_values("match_date")
                latest_match_id = int(team_matches.iloc[-1]["match_id"])
            else:
                print(f"  HOPS: no match data available")
                return pd.DataFrame()

            url      = f"https://data.statsbomb.com/api/v5/lineups/{latest_match_id}"
            response = _req.get(url, auth=(SB_USER, SB_PASS), timeout=20)
            response.raise_for_status()
            data     = response.json()

            team_data = next((t for t in data if t["team_name"]==team_name), None)
            if not team_data:
                print(f"  HOPS: team {team_name!r} not found in lineup for match {latest_match_id}")
                return pd.DataFrame()

            rows = []
            for player in team_data["lineup"]:
                hops_rating = None
                skills = player.get("skills")
                if skills and "HOPS" in skills:
                    hops_rating = skills["HOPS"]["rating"]
                if hops_rating is not None:
                    rows.append({
                        "player_id":   player["player_id"],
                        "player_name": player["player_name"],
                        "HOPS":        hops_rating,
                    })
            if not rows:
                print(f"  HOPS: no HOPS ratings in lineup for {team_name} (may not be in subscription)")
                return pd.DataFrame()
            return pd.DataFrame(rows)

        except Exception as e:
            print(f"  HOPS fetch error for {team_name}: {e}")
            return pd.DataFrame()

    # ── PSS fallback ─────────────────────────────────────────────────────────
    def _pss_fallback(team_name):
        """Use player_season_stats if lineup API fails."""
        if pss is None or not isinstance(pss, pd.DataFrame) or pss.empty:
            return pd.DataFrame()
        tcol = "team_name" if "team_name" in pss.columns else "team"
        ncol = next((c for c in ["player_name","player"] if c in pss.columns), None)
        hcol = next((c for c in pss.columns
                     if "hops" in c.lower() or "aerial" in c.lower()), None)
        if not all([tcol in pss.columns, ncol, hcol]):
            return pd.DataFrame()
        df = pss[pss[tcol]==team_name][[ncol,hcol]].dropna().copy()
        df.columns = ["player_name","HOPS"]
        return df

    # ── draw — exact provided script ─────────────────────────────────────────
    # ── draw one team's bar chart ─────────────────────────────────────────────
    def draw_team(ax, data, team_name, team_color):
        data = data.sort_values("HOPS", ascending=True).copy()
        y_pos = np.arange(len(data))
        bars = ax.barh(y_pos, data["HOPS"], color=team_color, height=0.65)
        ax.set_yticks(y_pos)
        ax.set_yticklabels(data["player_name"], color=textc, fontsize=14)
        ax.set_title(team_name, fontsize=20, color=team_color,
                     fontweight="bold", pad=12)
        # Value labels inside bars
        for i, v in enumerate(data["HOPS"]):
            fv = float(v)
            label_x = fv / 2
            ax.text(label_x, i, f"{fv:.2f}",
                    color="white", fontsize=12,
                    ha="center", va="center", fontweight="bold")
        ax.set_xlabel("HOPS Rating", fontsize=12, color="#666666")
        ax.set_xlim(0, max(float(data["HOPS"].max()) * 1.15, 1.0))
        ax.axvline(0.6, color="#CCCCCC", lw=1, ls="--", zorder=0)
        ax.text(0.62, -0.7, "0.6", color="#AAAAAA", fontsize=10)
        for sp in ["right","top","left","bottom"]:
            ax.spines[sp].set_visible(False)
        ax.tick_params(bottom=False, labelbottom=True)
        ax.set_facecolor(bgcolor)

    # ── fetch ─────────────────────────────────────────────────────────────────
    team1_data = get_team_hops(OPP_TEAM)
    team2_data = get_team_hops(HOME_TEAM)

    if team1_data.empty: team1_data = _pss_fallback(OPP_TEAM)
    if team2_data.empty: team2_data = _pss_fallback(HOME_TEAM)

    if team1_data.empty and team2_data.empty:
        print("  HOPS: no data for either team"); return []

    if team1_data.empty: team1_data = pd.DataFrame({"player_name":["(no data)"],"HOPS":[0.0]})
    if team2_data.empty: team2_data = pd.DataFrame({"player_name":["(no data)"],"HOPS":[0.0]})

    # ── two independent subplots side by side — no twinx ─────────────────────
    n_rows = max(len(team1_data), len(team2_data))
    fig, (ax1, ax2) = plt.subplots(1, 2,
                                    figsize=(28, max(10, n_rows * 0.55)),
                                    facecolor=bgcolor)
    fig.patch.set_facecolor(bgcolor)

    draw_team(ax1, team1_data, OPP_TEAM,  OPP_COLOR)
    draw_team(ax2, team2_data, HOME_TEAM, HOME_COLOR)

    fig.suptitle(
        f"Where can {HOME_TEAM} create mismatches against {OPP_TEAM}?",
        x=0.5, y=1.02, fontsize=24, color=textc, ha="center"
    )
    fig.text(0.5, 0.99,
             "Players listed based on squad list from most recent fixture.",
             ha="center", fontsize=14, color="#666666")

    plt.tight_layout(pad=1.0)
    return [_save_white(fig, "hops.png")]



def plot_defensive_responsibility(pss):
    """
    Defender Vulnerability chart matching the reference image:
    - One panel per team (OPP_TEAM and HOME_TEAM side by side)
    - Each player shown as two dots on a 0-100 percentile scale:
        RED dot  = open-play vulnerability (DefR OBV conceded, weighted /90)
        NAVY dot = aerial vulnerability    (player_season_predicted_headers_90 / HOPS)
    - x-axis 0-100 (percentile rank within competition)
    - Players sorted by minutes played descending (or by open-play vulnerability)
    - Shaded row background for alternating rows
    """
    if pss is None or not isinstance(pss, pd.DataFrame) or pss.empty:
        print("  DefR: no PSS data"); return ""

    textc   = "#1d1d1d"
    bgcolor = "white"
    RED     = "#9e2a2b"    # open-play vulnerability
    NAVY    = "#1A1B35"    # aerial vulnerability

    # Column candidates
    tcol = "team_name" if "team_name" in pss.columns else "team"
    ncol = next((c for c in ["player_name","player"] if c in pss.columns), None)

    DEFR_COLS = [
        "player_season_obv_conceded_responsibility_weighted_90",
        "player_season_obv_conceded_responsibility_90",
        "player_season_defr_obv_90",
    ]
    HOPS_COLS = [
        "player_season_predicted_headers_90",
        "player_season_hops",
        "player_season_aerial_win_pct",
    ]
    MINS_COLS = ["player_season_minutes", "player_season_minutes_played", "minutes"]

    dcol = next((c for c in DEFR_COLS if c in pss.columns), None)
    hcol = next((c for c in HOPS_COLS if c in pss.columns), None)
    mcol = next((c for c in MINS_COLS if c in pss.columns), None)

    if not dcol and not hcol:
        avail = [c for c in pss.columns if any(k in c.lower()
                 for k in ["concede","defr","hops","aerial","header","resp"])]
        print(f"  DefR: no matching columns. Available: {avail or list(pss.columns[:10])}")
        return ""

    # ── percentile rank across ALL players in the competition ─────────────────
    def _pctrank(series):
        """Rank series 0-100 where higher = more vulnerable / worse."""
        return series.rank(pct=True, ascending=True) * 100

    pss2 = pss.copy()
    if dcol:
        # DefR: more negative = more responsible for goals → invert for "vulnerability"
        pss2["_defr_pct"] = _pctrank(-pss2[dcol].fillna(pss2[dcol].median()))
    if hcol:
        # HOPS / predicted headers: higher = more aerial duels faced → more vulnerable
        pss2["_hops_pct"] = _pctrank(pss2[hcol].fillna(pss2[hcol].median()))

    def _get_team(team_name):
        df = pss2[pss2[tcol] == team_name].copy()
        if df.empty: return df
        # Sort by minutes desc if available, else by open-play vulnerability
        if mcol and mcol in df.columns:
            df = df.sort_values(mcol, ascending=False)
        elif dcol:
            df = df.sort_values("_defr_pct", ascending=True)
        return df.head(20)   # cap at 20 players (top by minutes)

    opp_df  = _get_team(OPP_TEAM)
    home_df = _get_team(HOME_TEAM)

    if opp_df.empty and home_df.empty:
        print("  DefR: no data for either team"); return ""

    # ── draw one team panel ───────────────────────────────────────────────────
    def _draw_panel(ax, df, team_name, team_color):
        if df.empty:
            ax.axis("off")
            ax.set_title(f"{team_name} (no data)", fontsize=12, color=textc)
            return

        names  = df[ncol].tolist()
        n      = len(names)
        y_pos  = np.arange(n)

        # Alternating row shading
        for i in range(n):
            if i % 2 == 0:
                ax.axhspan(i - 0.5, i + 0.5, color="#F5F5F5", zorder=0)

        # Horizontal guideline at 50th percentile
        ax.axvline(50, color="#DDDDDD", lw=1, ls="--", zorder=1)

        # Plot each metric as a dot + line from name to dot
        if dcol and "_defr_pct" in df.columns:
            vals = df["_defr_pct"].values
            ax.hlines(y_pos, 0, vals, color=RED, alpha=0.35, linewidth=1.2, zorder=2)
            ax.scatter(vals, y_pos, color=RED, s=70, zorder=4, label="Open-play vulnerability")
            for i, v in enumerate(vals):
                ax.text(v + 1.5, i, f"{v:.0f}", va="center", fontsize=8,
                        color=RED, fontweight="bold")

        if hcol and "_hops_pct" in df.columns:
            vals2 = df["_hops_pct"].values
            ax.hlines(y_pos, 0, vals2, color=NAVY, alpha=0.35, linewidth=1.2, zorder=2)
            ax.scatter(vals2, y_pos, color=NAVY, s=70, zorder=4,
                       label="Aerial vulnerability")
            for i, v in enumerate(vals2):
                ax.text(v + 1.5, i, f"{v:.0f}", va="center", fontsize=8,
                        color=NAVY, fontweight="bold")

        ax.set_yticks(y_pos)
        ax.set_yticklabels(names, fontsize=10, color=textc)
        ax.set_xlim(-2, 115)
        ax.set_xlabel("Percentile rank (higher = more vulnerable)", fontsize=9, color="#666666")
        ax.set_title(team_name, fontsize=14, color=team_color,
                     fontweight="bold", pad=10)
        ax.set_xticks([0, 25, 50, 75, 100])
        ax.tick_params(bottom=True, labelbottom=True)
        for sp in ["right","top","left"]: ax.spines[sp].set_visible(False)
        ax.spines["bottom"].set_color("#CCCCCC")
        ax.set_facecolor(bgcolor)

    n_rows = max(len(opp_df), len(home_df), 1)
    fig, (ax1, ax2) = plt.subplots(
        1, 2,
        figsize=(24, max(8, n_rows * 0.5 + 2)),
        facecolor=bgcolor
    )

    _draw_panel(ax1, opp_df,  OPP_TEAM,  OPP_COLOR)
    _draw_panel(ax2, home_df, HOME_TEAM, HOME_COLOR)

    # Legend
    from matplotlib.lines import Line2D
    legend_els = []
    if dcol: legend_els.append(
        Line2D([0],[0], marker="o", color="w", markerfacecolor=RED,
               markersize=10, label="Open-play vulnerability  (OBV conceded, DefR weighted /90)"))
    if hcol: legend_els.append(
        Line2D([0],[0], marker="o", color="w", markerfacecolor=NAVY,
               markersize=10, label="Aerial vulnerability  (Predicted Headers /90)"))
    if legend_els:
        fig.legend(handles=legend_els, loc="upper center",
                   ncol=len(legend_els), fontsize=11,
                   frameon=False, bbox_to_anchor=(0.5, 1.02))

    fig.suptitle("Defender Vulnerability Map",
                 fontsize=18, fontweight="bold", color=textc, y=1.06)
    fig.text(0.5, 1.03, "Further right = more exploitable   |   Navy dot size = aerial duels faced",
             ha="center", fontsize=11, color="#666666")

    plt.tight_layout(pad=1.2)
    return _save_white(fig, "defensive_responsibility.png")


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
# Logo embedded as base64 — works on any machine with no external file needed
import base64 as _b64, io as _io
_LOGO_B64 = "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"

def _logo_stream():
    return _io.BytesIO(_b64.b64decode(_LOGO_B64))

# Optional: override with local file if present (lets users swap the logo)
def _find_logo():
    candidates = [
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "hudlstatsbomb_logo.png"),
        os.path.join(os.getcwd(), "hudlstatsbomb_logo.png"),
    ]
    for c in candidates:
        try:
            if os.path.exists(c) and os.path.getsize(c) > 0:
                return c
        except OSError:
            pass
    return None
LOGO_FILE = _find_logo()

def _footer(slide):
    _tb(slide, "The contents of this report are private and confidential.",
        0.3, SLIDE_H-0.28, 9.0, 0.22, sz=7, color=C_FOOTER)
    logo_h = 0.28                        # inches tall
    logo_w = logo_h * (2258 / 344)       # exact pixel ratio from the source PNG
    try:
        # Prefer external file; fall back to embedded bytes
        src_img = LOGO_FILE if (LOGO_FILE and os.path.exists(LOGO_FILE)) else _logo_stream()
        slide.shapes.add_picture(src_img,
            Inches(0.28), Inches(SLIDE_H - 0.58),
            width=Inches(logo_w), height=Inches(logo_h))
    except Exception as _e:
        print(f"  [logo] embed failed: {_e}")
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
    _tl_h = 0.35; _tl_w = _tl_h * (2258 / 344)
    try:
        _tl_src = LOGO_FILE if (LOGO_FILE and os.path.exists(LOGO_FILE)) else _logo_stream()
        s.shapes.add_picture(_tl_src, Inches(0.5), Inches(SLIDE_H - 0.65),
                              width=Inches(_tl_w), height=Inches(_tl_h))
    except Exception:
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
 
def slide_defensive_responsibility(prs, path):
    s = _new_slide(prs)
    _title(s, "Defensive Responsibility")
    _place_full_pitch(s, path, top=0.72)
    _annotation_panel(s,
        header_lines=[("Defensive OBV Conceded / 90", 10, True, C_BLACK),
                      ("Negative = player responsible for goals conceded", 7, False, C_GREY)],
        bullets=["Biggest defensive liability","Aerial vulnerability",
                 "Pressing weakness","Positional exposure","Exploit recommendation"])
    _footer(s)


def slide_hops(prs, hops_paths):
    s = _new_slide(prs)
    _title(s, "Heading – HOPS Rating")
    # plot_hops now returns one wide back-to-back figure
    if len(hops_paths) == 1:
        _place_full_pitch(s, hops_paths[0], top=0.72)
    elif len(hops_paths) >= 2:
        _place_portraits(s,
            [hops_paths[0], hops_paths[1]],
            [OPP_TEAM, HOME_TEAM], top=0.72)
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
    hops_paths  = plot_hops(pss, all_matches)
    defr_path   = plot_defensive_responsibility(pss)
 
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
    if defr_path: slide_defensive_responsibility(prs, defr_path)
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
