"""
app.py  —  Streamlit front-end for the Next Opposition Report generator.

Folder structure (all in same directory):
    app.py
    generate_nor.py   (or NextOppo_Report.py)
    requirements.txt

Run locally:
    streamlit run app.py
"""

import streamlit as st
import os, sys, io, queue, threading, time, traceback, tempfile
import pandas as pd

# ── Page setup ────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="NOR Generator",
    page_icon="⚽",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Palette ───────────────────────────────────────────────────────────────────
C = dict(
    red="#9e2a2b", slate="#335c67", honey="#e09f3e",
    bg="#141414", card="#1e1e1e", input="#272727",
    border="#333333", muted="#777777", white="#f0f0f0",
)

st.markdown(f"""
<style>
  .stApp {{ background:{C['bg']}; color:{C['white']}; }}
  section[data-testid="stSidebar"] {{
      background:{C['card']}; border-right:1px solid {C['border']};
  }}
  .stTextInput input, .stNumberInput input, .stSelectbox select,
  .stSelectbox div[data-baseweb="select"] > div {{
      background:{C['input']} !important; color:{C['white']} !important;
      border:1px solid {C['border']} !important; border-radius:4px !important;
  }}
  div[data-testid="stButton"] > button[kind="primary"] {{
      background:{C['red']}; border:none; color:white; font-weight:700;
      font-size:1rem; padding:0.65rem 1.5rem; border-radius:4px;
      width:100%; letter-spacing:0.03em;
  }}
  div[data-testid="stButton"] > button[kind="primary"]:hover {{ opacity:0.85; }}
  div[data-testid="stButton"] > button[kind="primary"]:disabled {{
      background:#444; color:#888; cursor:not-allowed;
  }}
  div[data-testid="stDownloadButton"] > button {{
      background:{C['slate']}; border:none; color:white;
      font-weight:600; width:100%; border-radius:4px; padding:0.6rem 1.5rem;
  }}
  .sec {{ font-size:0.65rem; font-weight:700; letter-spacing:0.12em;
          text-transform:uppercase; color:{C['muted']};
          margin:1.4rem 0 0.35rem 0;
          padding-bottom:0.3rem; border-bottom:1px solid {C['border']}; }}
  .banner {{ padding:0.7rem 1rem; border-radius:4px;
             border-left:3px solid {C['border']};
             background:{C['card']}; font-size:0.88rem; margin-bottom:0.8rem; }}
  .banner.ok   {{ border-left-color:#27ae60; }}
  .banner.err  {{ border-left-color:#e74c3c; }}
  .banner.busy {{ border-left-color:{C['slate']}; }}
  .banner.idle {{ border-left-color:{C['border']}; }}
  .pills {{ display:flex; flex-wrap:wrap; gap:0.35rem; margin-bottom:1rem; }}
  .pill {{ font-size:0.72rem; font-weight:600; padding:0.2rem 0.65rem;
           border-radius:20px; border:1px solid {C['border']};
           color:{C['muted']}; background:{C['card']}; white-space:nowrap; }}
  .pill.done   {{ background:{C['red']}22; border-color:{C['red']}; color:{C['white']}; }}
  .pill.active {{ background:{C['slate']}; border-color:{C['slate']}; color:white; }}
  .logbox {{ background:#0a0a0a; border:1px solid {C['border']}; border-radius:4px;
             padding:0.8rem 1rem; font-family:monospace; font-size:0.76rem;
             line-height:1.65; max-height:340px; overflow-y:auto; color:#bbb; }}
  .l-ok   {{ color:#27ae60; }}
  .l-info {{ color:{C['slate']}; }}
  .l-warn {{ color:{C['honey']}; }}
  .l-err  {{ color:#e74c3c; }}
  .icard {{ background:{C['card']}; border:1px solid {C['border']};
            border-left:3px solid {C['slate']}; border-radius:4px;
            padding:0.8rem 1rem; font-size:0.82rem; line-height:1.55;
            color:{C['muted']}; min-height:110px; }}
  .icard strong {{ color:{C['white']}; }}
  .icard .num {{ font-size:0.6rem; font-weight:700; letter-spacing:0.1em;
                 text-transform:uppercase; color:{C['honey']}; margin-bottom:0.3rem; }}
  footer, #MainMenu {{ display:none; }}
  header[data-testid="stHeader"] {{ background:transparent; }}
</style>
""", unsafe_allow_html=True)


# ── StatsBomb data fetchers (cached per session) ──────────────────────────────
@st.cache_data(show_spinner=False)
def fetch_competitions(sb_user: str, sb_pass: str):
    """Fetch all competitions the user has access to."""
    try:
        from statsbombpy import sb
        comps = sb.competitions(creds={"user": sb_user, "passwd": sb_pass})
        return comps
    except Exception as e:
        return None


def get_seasons_for_competition(comps: pd.DataFrame, comp_id: int):
    """Return all seasons available for a given competition_id."""
    return comps[comps["competition_id"] == comp_id].sort_values(
        "season_id", ascending=False
    )


@st.cache_data(show_spinner=False)
def fetch_teams_for_season(sb_user: str, sb_pass: str, comp_id: int, season_id: int):
    """Fetch all teams that have played in a given competition + season."""
    try:
        from statsbombpy import sb
        matches = sb.matches(
            competition_id=comp_id,
            season_id=season_id,
            creds={"user": sb_user, "passwd": sb_pass},
        )
        teams = sorted(set(matches["home_team"].tolist() + matches["away_team"].tolist()))
        return teams
    except Exception as e:
        return []


# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    # Logo from base64 if available
    try:
        import importlib.util, base64, io as _io
        here = os.path.dirname(os.path.abspath(__file__))
        _gnr_path = next(
            (os.path.join(here, n) for n in ["generate_nor.py", "NextOppo_Report.py"]
             if os.path.exists(os.path.join(here, n))), None
        )
        if _gnr_path:
            spec = importlib.util.spec_from_file_location("_gnr_tmp", _gnr_path)
            _tmp = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(_tmp)
            if hasattr(_tmp, "_LOGO_B64"):
                logo_bytes = base64.b64decode(_tmp._LOGO_B64)
                st.image(logo_bytes, use_container_width=True)
    except Exception:
        pass

    st.markdown(
        f"<div style='font-size:1.1rem;font-weight:800;color:{C['white']};margin:0.6rem 0 0.1rem'>NOR Generator</div>",
        unsafe_allow_html=True,
    )
    st.markdown(
        f"<div style='font-size:0.78rem;color:{C['muted']};margin-bottom:0.5rem'>Next Opposition Report</div>",
        unsafe_allow_html=True,
    )

    # ── Step 1: Credentials ───────────────────────────────────────────────────
    st.markdown("<div class='sec'>StatsBomb Credentials</div>", unsafe_allow_html=True)
    sb_user = st.text_input("Email", placeholder="you@club.com", key="sb_user")
    sb_pass = st.text_input("Password", type="password", key="sb_pass")

    creds_ok = bool(sb_user and sb_pass)

    # ── Step 2: Competition (dynamic dropdown) ────────────────────────────────
    st.markdown("<div class='sec'>Competition</div>", unsafe_allow_html=True)

    comps_df = None
    comp_id = None
    season_id = None

    if creds_ok:
        with st.spinner("Loading competitions…"):
            comps_df = fetch_competitions(sb_user, sb_pass)

        if comps_df is None:
            st.caption("⚠ Could not fetch competitions — check credentials")
        else:
            # Build label: "Ekstraklasa (Poland)"
            comps_df["_label"] = comps_df["competition_name"] + " (" + comps_df["country_name"] + ")"
            comp_labels = sorted(comps_df["_label"].unique())
            comp_choice = st.selectbox("League", ["— select —"] + comp_labels, key="comp_choice")

            if comp_choice != "— select —":
                comp_row = comps_df[comps_df["_label"] == comp_choice].iloc[0]
                comp_id = int(comp_row["competition_id"])

                # ── Step 3: Season ────────────────────────────────────────────
                seasons = get_seasons_for_competition(comps_df, comp_id)
                season_labels = [
                    f"{row['season_name']} (ID {row['season_id']})"
                    for _, row in seasons.iterrows()
                ]
                season_choice = st.selectbox("Season", ["— select —"] + season_labels, key="season_choice")

                if season_choice != "— select —":
                    season_id = int(season_choice.split("ID ")[-1].rstrip(")"))
    else:
        st.caption("Enter credentials above to load competitions")
        st.selectbox("League", ["— enter credentials first —"], disabled=True)
        st.selectbox("Season", ["— select a league first —"], disabled=True)

    # ── Step 4: Teams (dynamic dropdown) ─────────────────────────────────────
    st.markdown("<div class='sec'>Teams</div>", unsafe_allow_html=True)

    opp_team = None
    home_team = None

    if comp_id and season_id:
        with st.spinner("Loading teams…"):
            teams = fetch_teams_for_season(sb_user, sb_pass, comp_id, season_id)

        if teams:
            opp_choice  = st.selectbox("Opposition team", ["— select —"] + teams, key="opp")
            home_choice = st.selectbox("Your team",        ["— select —"] + teams, key="home")
            if opp_choice  != "— select —": opp_team  = opp_choice
            if home_choice != "— select —": home_team = home_choice
        else:
            st.caption("⚠ No teams found for this competition/season")
            st.selectbox("Opposition team", ["— no teams found —"], disabled=True)
            st.selectbox("Your team",       ["— no teams found —"], disabled=True)
    else:
        st.caption("Select a league and season to load teams")
        st.selectbox("Opposition team", ["— select league & season first —"], disabled=True)
        st.selectbox("Your team",       ["— select league & season first —"], disabled=True)

    # ── Step 5: Options ───────────────────────────────────────────────────────
    st.markdown("<div class='sec'>Options</div>", unsafe_allow_html=True)
    n_matches = st.slider("Last N matches to analyse", 1, 10, 3, key="nm")

    st.markdown("<div class='sec'>Colours</div>", unsafe_allow_html=True)
    c3, c4 = st.columns(2)
    with c3:
        st.caption("Opposition")
        opp_color = st.color_picker("_", value="#9e2a2b", key="oc", label_visibility="collapsed")
    with c4:
        st.caption("Your team")
        home_color = st.color_picker("_", value="#335c67", key="hc", label_visibility="collapsed")

    st.markdown("<div style='height:0.8rem'></div>", unsafe_allow_html=True)

    all_filled = all([creds_ok, comp_id, season_id, opp_team, home_team])
    if not all_filled:
        missing = []
        if not creds_ok:       missing.append("credentials")
        if not comp_id:        missing.append("league")
        if not season_id:      missing.append("season")
        if not opp_team:       missing.append("opposition")
        if not home_team:      missing.append("your team")
        st.caption(f"⚠ Still needed: {', '.join(missing)}")

    run = st.button(
        "⚽  Generate Report",
        type="primary",
        disabled=(not all_filled or st.session_state.get("running", False)),
    )

    st.markdown(
        f"<div style='font-size:0.7rem;color:{C['muted']};margin-top:0.6rem'>"
        "Cached data in <code>cache/</code> speeds up repeat runs.</div>",
        unsafe_allow_html=True,
    )


# ── Session state ─────────────────────────────────────────────────────────────
for k, v in [
    ("running", False), ("done", False), ("error", None),
    ("pptx_bytes", None), ("pptx_name", "NOR.pptx"),
    ("logs", []), ("steps_done", set()), ("active", ""),
]:
    if k not in st.session_state:
        st.session_state[k] = v


# ── Progress steps ────────────────────────────────────────────────────────────
STEPS = [
    "Fetching data", "Season matches", "Season stats",
    "Pass networks", "Style radar", "GK distribution",
    "Build-up", "Box entries", "Key passes",
    "OBV & xG", "Shot maps", "Defensive activity",
    "Set pieces", "Corners", "HOPS", "Assembling PPTX",
]

STEP_TRIGGERS = {
    "step 1": "Fetching data",    "fixtures]": "Fetching data",
    "season data]": "Season matches", "fetch_all_season": "Season matches",
    "fetch] pss": "Season stats",  "fetch] tss": "Season stats",
    "pass network": "Pass networks", "style radar": "Style radar",
    "gk distribution": "GK distribution", "build-up": "Build-up",
    "box entries": "Box entries",  "key passes": "Key passes",
    "obv bars": "OBV & xG",        "xg bars": "OBV & xG",
    "shot map": "Shot maps",       "defensive": "Defensive activity",
    "set pieces": "Set pieces",    "corners": "Corners",
    "hops": "HOPS",                "step 3": "Assembling PPTX",
    "assembling": "Assembling PPTX",
}


def _infer_step(line):
    ll = line.lower()
    for trigger, step in STEP_TRIGGERS.items():
        if trigger in ll:
            return step
    return None


def _line_class(line):
    ll = line.lower()
    if any(x in ll for x in ["error", "traceback"]): return "l-err"
    if "warning" in ll or "!! no" in ll:             return "l-warn"
    if "→" in line or "✓" in line:                  return "l-ok"
    if any(x in ll for x in ["[fetch]", "[cache]", "season", "step"]): return "l-info"
    return ""


# ── Worker thread ─────────────────────────────────────────────────────────────
def _worker(cfg, q):
    class _Capture:
        def write(self, s):
            for line in s.splitlines():
                if line.strip():
                    q.put(("log", line))
        def flush(self): pass

    old_out = sys.stdout
    sys.stdout = _Capture()

    try:
        for _mod in ["generate_nor", "NextOppo_Report"]:
            if _mod in sys.modules:
                del sys.modules[_mod]

        here = os.path.dirname(os.path.abspath(__file__))
        if here not in sys.path:
            sys.path.insert(0, here)

        import importlib, importlib.util
        gnr = None
        for _name in ["NextOppo_Report", "generate_nor"]:
            _spec = importlib.util.find_spec(_name)
            if _spec:
                gnr = importlib.import_module(_name)
                break
        if gnr is None:
            raise ImportError(
                "Could not find NextOppo_Report.py or generate_nor.py "
                "in the same folder as app.py"
            )

        run_dir   = tempfile.mkdtemp(prefix="nor_run_")
        cache_dir = os.path.join(here, "cache")

        gnr.configure(
            sb_user    = cfg["sb_user"],
            sb_pass    = cfg["sb_pass"],
            opp_team   = cfg["opp_team"],
            home_team  = cfg["home_team"],
            comp_id    = cfg["comp_id"],
            season_id  = cfg["season_id"],
            n_matches  = cfg["n_matches"],
            opp_color  = cfg["opp_color"],
            home_color = cfg["home_color"],
            output_dir = run_dir,
            cache_dir  = cache_dir,
        )

        out_path = gnr.build()

        if out_path and os.path.exists(out_path):
            target = out_path
        else:
            pptxs  = [os.path.join(run_dir, f)
                      for f in os.listdir(run_dir) if f.endswith(".pptx")]
            target = pptxs[0] if pptxs else None

        if target:
            with open(target, "rb") as f:
                q.put(("done", (f.read(), os.path.basename(target))))
        else:
            q.put(("error", "Build finished but no PPTX was found in the output folder."))

    except Exception as e:
        q.put(("error", f"{type(e).__name__}: {e}\n\n{traceback.format_exc()}"))
    finally:
        sys.stdout = old_out


# ── Trigger ───────────────────────────────────────────────────────────────────
if run and not st.session_state.running:
    st.session_state.update(
        running=True, done=False, error=None,
        pptx_bytes=None, logs=[], steps_done=set(), active=STEPS[0],
    )
    cfg = dict(
        sb_user=sb_user, sb_pass=sb_pass,
        opp_team=opp_team, home_team=home_team,
        comp_id=int(comp_id), season_id=int(season_id),
        n_matches=int(n_matches), opp_color=opp_color, home_color=home_color,
    )
    q = queue.Queue()
    st.session_state._q = q
    t = threading.Thread(target=_worker, args=(cfg, q), daemon=True)
    t.start()
    st.session_state._t = t


# ── Drain queue ───────────────────────────────────────────────────────────────
if st.session_state.running:
    q = st.session_state.get("_q")
    if q:
        while True:
            try:
                kind, payload = q.get_nowait()
                if kind == "log":
                    st.session_state.logs.append(payload)
                    s = _infer_step(payload)
                    if s:
                        st.session_state.steps_done.add(s)
                        st.session_state.active = s
                elif kind == "done":
                    pptx_bytes, fname = payload
                    st.session_state.update(
                        pptx_bytes=pptx_bytes, pptx_name=fname,
                        running=False, done=True, active="",
                    )
                elif kind == "error":
                    st.session_state.update(
                        error=payload, running=False,
                    )
                    st.session_state.logs.append(f"ERROR: {payload}")
            except queue.Empty:
                break


# ── Main panel ────────────────────────────────────────────────────────────────
st.markdown(
    f"<h1 style='font-size:1.75rem;font-weight:800;margin:0;color:{C['white']}'>"
    "Next Opposition Report</h1>"
    f"<p style='color:{C['muted']};font-size:0.85rem;margin:0.25rem 0 1rem'>"
    "Automated 21-slide scouting report · StatsBomb data</p>",
    unsafe_allow_html=True,
)

# Progress pills
pills = ""
for step in STEPS:
    if step in st.session_state.steps_done:
        pills += f"<span class='pill done'>✓ {step}</span>"
    elif step == st.session_state.active:
        pills += f"<span class='pill active'>▶ {step}</span>"
    else:
        pills += f"<span class='pill'>{step}</span>"
st.markdown(f"<div class='pills'>{pills}</div>", unsafe_allow_html=True)

# Status banner
if st.session_state.running:
    st.markdown(
        f"<div class='banner busy'>⏳ <strong>Generating…</strong> "
        f"First run takes 2–5 min. Cached data is reused on repeat runs.</div>",
        unsafe_allow_html=True,
    )
elif st.session_state.done and st.session_state.pptx_bytes:
    st.markdown(
        f"<div class='banner ok'>✓ <strong>Report ready</strong> — "
        f"{st.session_state.pptx_name}</div>",
        unsafe_allow_html=True,
    )
    st.download_button(
        "⬇  Download PPTX",
        data=st.session_state.pptx_bytes,
        file_name=st.session_state.pptx_name,
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
    )
elif st.session_state.error:
    st.markdown(
        f"<div class='banner err'>✗ <strong>Error</strong><br>"
        f"<pre style='font-size:0.74rem;margin:0.5rem 0 0;white-space:pre-wrap'>"
        f"{st.session_state.error[:1200]}</pre></div>",
        unsafe_allow_html=True,
    )
else:
    st.markdown(
        f"<div class='banner idle' style='color:{C['muted']}'>"
        "Select your competition, season and teams in the sidebar, "
        "then click <strong style='color:white'>Generate Report</strong>.</div>",
        unsafe_allow_html=True,
    )

# Build log
if st.session_state.logs:
    st.markdown("<div class='sec'>Build log</div>", unsafe_allow_html=True)
    rows = ""
    for line in st.session_state.logs[-150:]:
        cls  = _line_class(line)
        safe = line.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        rows += f"<div class='{cls}'>{safe}</div>"
    st.markdown(f"<div class='logbox'>{rows}</div>", unsafe_allow_html=True)

# How it works (idle state)
if not st.session_state.logs and not st.session_state.running:
    st.markdown("<div class='sec'>How it works</div>", unsafe_allow_html=True)
    cols = st.columns(3)
    cards = [
        ("01", "Select",
         "Enter your StatsBomb credentials — leagues, seasons and teams "
         "load <strong>automatically from your subscription</strong>."),
        ("02", "Generate",
         "Click Generate. The full 21-slide report is built live, "
         "with <strong>cached events</strong> for fast repeat runs."),
        ("03", "Download",
         "Download the PPTX when the green banner appears. "
         "Ready to <strong>present immediately</strong>."),
    ]
    for col, (num, title, body) in zip(cols, cards):
        with col:
            st.markdown(
                f"<div class='icard'><div class='num'>{num}</div>"
                f"<strong>{title}</strong><br><br>{body}</div>",
                unsafe_allow_html=True,
            )

# Auto-refresh while running
if st.session_state.running:
    time.sleep(1.0)
    st.rerun()
