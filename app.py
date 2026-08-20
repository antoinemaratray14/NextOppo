"""
app.py  —  Streamlit front-end for the Next Opposition Report generator.

Folder structure (all in same directory):
    app.py
    generate_nor.py
    hudlstatsbomb_logo.png
    requirements.txt

Run locally:
    streamlit run app.py
"""

import streamlit as st
import os, sys, io, queue, threading, time, traceback, tempfile

# ── Page setup ────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="NOR Generator",
    page_icon="⚽",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Palette (mirrors the report) ─────────────────────────────────────────────
C = dict(
    red     = "#9e2a2b",
    slate   = "#335c67",
    honey   = "#e09f3e",
    bg      = "#141414",
    card    = "#1e1e1e",
    input   = "#272727",
    border  = "#333333",
    muted   = "#777777",
    white   = "#f0f0f0",
)

st.markdown(f"""
<style>
  .stApp {{ background:{C['bg']}; color:{C['white']}; }}
  section[data-testid="stSidebar"] {{
      background:{C['card']};
      border-right:1px solid {C['border']};
  }}
  /* Inputs */
  .stTextInput input,
  .stNumberInput input {{
      background:{C['input']} !important;
      color:{C['white']} !important;
      border:1px solid {C['border']} !important;
      border-radius:4px !important;
  }}
  /* Primary button */
  div[data-testid="stButton"] > button[kind="primary"] {{
      background:{C['red']}; border:none; color:white;
      font-weight:700; font-size:1rem;
      padding:0.65rem 1.5rem; border-radius:4px;
      width:100%; letter-spacing:0.03em;
  }}
  div[data-testid="stButton"] > button[kind="primary"]:hover {{ opacity:0.85; }}
  div[data-testid="stButton"] > button[kind="primary"]:disabled {{
      background:#444; color:#888; cursor:not-allowed;
  }}
  /* Download button */
  div[data-testid="stDownloadButton"] > button {{
      background:{C['slate']}; border:none; color:white;
      font-weight:600; width:100%; border-radius:4px;
      padding:0.6rem 1.5rem;
  }}
  div[data-testid="stDownloadButton"] > button:hover {{ opacity:0.85; }}
  /* Section labels */
  .sec {{ font-size:0.65rem; font-weight:700; letter-spacing:0.12em;
          text-transform:uppercase; color:{C['muted']};
          margin:1.4rem 0 0.35rem 0;
          padding-bottom:0.3rem; border-bottom:1px solid {C['border']}; }}
  /* Status banner */
  .banner {{
      padding:0.7rem 1rem; border-radius:4px;
      border-left:3px solid {C['border']};
      background:{C['card']}; font-size:0.88rem;
      margin-bottom:0.8rem;
  }}
  .banner.ok   {{ border-left-color:#27ae60; }}
  .banner.err  {{ border-left-color:#e74c3c; }}
  .banner.busy {{ border-left-color:{C['slate']}; }}
  .banner.idle {{ border-left-color:{C['border']}; }}
  /* Progress pills */
  .pills {{ display:flex; flex-wrap:wrap; gap:0.35rem; margin-bottom:1rem; }}
  .pill {{
      font-size:0.72rem; font-weight:600; padding:0.2rem 0.65rem;
      border-radius:20px; border:1px solid {C['border']};
      color:{C['muted']}; background:{C['card']}; white-space:nowrap;
  }}
  .pill.done   {{ background:{C['red']}22; border-color:{C['red']}; color:{C['white']}; }}
  .pill.active {{ background:{C['slate']}; border-color:{C['slate']}; color:white; }}
  /* Log box */
  .logbox {{
      background:#0a0a0a; border:1px solid {C['border']}; border-radius:4px;
      padding:0.8rem 1rem; font-family:monospace; font-size:0.76rem;
      line-height:1.65; max-height:340px; overflow-y:auto; color:#bbb;
  }}
  .l-ok   {{ color:#27ae60; }}
  .l-info {{ color:{C['slate']}; }}
  .l-warn {{ color:{C['honey']}; }}
  .l-err  {{ color:#e74c3c; }}
  /* Info cards */
  .icard {{
      background:{C['card']}; border:1px solid {C['border']};
      border-left:3px solid {C['slate']};
      border-radius:4px; padding:0.8rem 1rem;
      font-size:0.82rem; line-height:1.55; color:{C['muted']};
      min-height:110px;
  }}
  .icard strong {{ color:{C['white']}; }}
  .icard .num {{ font-size:0.6rem; font-weight:700; letter-spacing:0.1em;
                 text-transform:uppercase; color:{C['honey']}; margin-bottom:0.3rem; }}
  footer, #MainMenu {{ display:none; }}
  header[data-testid="stHeader"] {{ background:transparent; }}
</style>
""", unsafe_allow_html=True)


# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    logo = os.path.join(os.path.dirname(os.path.abspath(__file__)), "hudlstatsbomb_logo.png")
    if os.path.exists(logo):
        st.image(logo, use_container_width=True)

    st.markdown(f"<div style='font-size:1.1rem;font-weight:800;color:{C['white']};margin:0.6rem 0 0.1rem'>NOR Generator</div>", unsafe_allow_html=True)
    st.markdown(f"<div style='font-size:0.78rem;color:{C['muted']};margin-bottom:0.5rem'>Next Opposition Report</div>", unsafe_allow_html=True)

    # ── Credentials ───────────────────────────────────────────────────────────
    st.markdown("<div class='sec'>StatsBomb Credentials</div>", unsafe_allow_html=True)
    sb_user = st.text_input("Email", placeholder="you@club.com", key="sb_user")
    sb_pass = st.text_input("Password", type="password", key="sb_pass")

    # ── Teams ─────────────────────────────────────────────────────────────────
    st.markdown("<div class='sec'>Teams</div>", unsafe_allow_html=True)
    opp_team  = st.text_input("Opposition team", placeholder="e.g. Wisła Płock", key="opp")
    home_team = st.text_input("Your team",        placeholder="e.g. Zagłębie Lubin", key="home")
    st.caption("Must match exact StatsBomb spelling")

    # ── Competition ───────────────────────────────────────────────────────────
    st.markdown("<div class='sec'>Competition</div>", unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    with c1: comp_id   = st.number_input("Competition ID", value=38,  step=1, key="cid")
    with c2: season_id = st.number_input("Season ID",      value=317, step=1, key="sid")
    n_matches = st.slider("Last N matches to analyse", 1, 10, 3, key="nm")

    # ── Colours ───────────────────────────────────────────────────────────────
    st.markdown("<div class='sec'>Colours</div>", unsafe_allow_html=True)
    c3, c4 = st.columns(2)
    with c3:
        st.caption("Opposition")
        opp_color = st.color_picker("_", value="#9e2a2b", key="oc", label_visibility="collapsed")
    with c4:
        st.caption("Your team")
        home_color = st.color_picker("_", value="#335c67", key="hc", label_visibility="collapsed")

    st.markdown("<div style='height:0.8rem'></div>", unsafe_allow_html=True)

    all_filled = all([sb_user, sb_pass, opp_team, home_team])
    if not all_filled:
        st.caption("⚠ Fill in all fields above to enable generation")

    run = st.button("⚽  Generate Report", type="primary",
                    disabled=(not all_filled or st.session_state.get("running", False)))

    st.markdown(f"<div style='font-size:0.7rem;color:{C['muted']};margin-top:0.6rem'>Events are cached in <code>cache/</code>. Delete it to force a fresh fetch.</div>", unsafe_allow_html=True)


# ── Session state init ────────────────────────────────────────────────────────
for k, v in [("running",False),("done",False),("error",None),
              ("pptx_bytes",None),("pptx_name","NOR.pptx"),
              ("logs",[]),("steps_done",set()),("active","")]:
    if k not in st.session_state:
        st.session_state[k] = v


# ── Build steps (for progress pills) ─────────────────────────────────────────
STEPS = [
    "Fetching data", "Season matches", "Season stats",
    "Pass networks", "Style radar", "GK distribution",
    "Build-up", "Box entries", "Key passes",
    "OBV & xG", "Shot maps", "Defensive activity",
    "Set pieces", "Corners", "HOPS", "Assembling PPTX",
]

STEP_TRIGGERS = {
    "step 1":           "Fetching data",
    "fixtures]":        "Fetching data",
    "fetch_all_season": "Season matches",
    "season data]":     "Season matches",
    "fetch] pss":       "Season stats",
    "fetch] tss":       "Season stats",
    "data coverage":    "Fetching data",
    "[pass network":    "Pass networks",
    "pass network":     "Pass networks",
    "[style radar":     "Style radar",
    "style radar":      "Style radar",
    "[gk distribution": "GK distribution",
    "gk distribution":  "GK distribution",
    "[build-up":        "Build-up",
    "build-up":         "Build-up",
    "[box entries":     "Box entries",
    "box entries":      "Box entries",
    "[key passes":      "Key passes",
    "key passes":       "Key passes",
    "[obv bars":        "OBV & xG",
    "[xg bars":         "OBV & xG",
    "obv bars":         "OBV & xG",
    "xg bars":          "OBV & xG",
    "[shot map":        "Shot maps",
    "shot map":         "Shot maps",
    "[defensive":       "Defensive activity",
    "defensive":        "Defensive activity",
    "[set pieces":      "Set pieces",
    "set pieces":       "Set pieces",
    "[corners":         "Corners",
    "corners_attack":   "Corners",
    "corners_defend":   "Corners",
    "[hops":            "HOPS",
    "hops":             "HOPS",
    "step 3":           "Assembling PPTX",
    "assembling":       "Assembling PPTX",
    "synthetic pass":   "Fetching data",   # live fix diagnostic
    "cache stale":      "Fetching data",
    "cache empty":      "Fetching data",
}

def _infer_step(line):
    ll = line.lower()
    for trigger, step in STEP_TRIGGERS.items():
        if trigger in ll:
            return step
    return None

def _line_class(line):
    ll = line.lower()
    if any(x in ll for x in ["error","traceback"]): return "l-err"
    if "warning" in ll or "!! no" in ll: return "l-warn"
    if "→" in line or "✓" in line or "saved" in line:         return "l-ok"
    if any(x in ll for x in ["[fetch]","[cache]","season"]):  return "l-info"
    if any(x in ll for x in ["step","==="]):                   return "l-warn"
    return ""


# ── Worker thread ─────────────────────────────────────────────────────────────
def _worker(cfg, q):
    """Runs generate_nor.build() in a thread; pushes (type, payload) to q."""

    class _Capture:
        """Redirect stdout → queue."""
        def write(self, s):
            for line in s.splitlines():
                if line.strip():
                    q.put(("log", line))
        def flush(self): pass

    old_out = sys.stdout
    sys.stdout = _Capture()

    try:
        # Always re-import so globals reset cleanly between runs
        # Remove both old and new module names from cache
        for _mod in ["generate_nor", "NextOppo_Report"]:
            if _mod in sys.modules:
                del sys.modules[_mod]

        here = os.path.dirname(os.path.abspath(__file__))
        if here not in sys.path:
            sys.path.insert(0, here)

        # Import whichever filename is present
        import importlib, importlib.util
        for _name in ["NextOppo_Report", "generate_nor"]:
            _spec = importlib.util.find_spec(_name)
            if _spec:
                gnr = importlib.import_module(_name)
                break
        else:
            raise ImportError("Could not find NextOppo_Report.py or generate_nor.py in the same folder as app.py")

        # Set output dir to a fresh temp folder so runs don't collide
        run_dir = tempfile.mkdtemp(prefix="nor_run_")
        cache_dir = os.path.join(here, "cache")   # shared persistent cache

        # Apply all config via the configure() function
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

        # Run the full pipeline
        out_path = gnr.build()

        # Find the PPTX
        if out_path and os.path.exists(out_path):
            target = out_path
        else:
            pptxs = [os.path.join(run_dir, f)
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


# ── Trigger run ───────────────────────────────────────────────────────────────
if run and not st.session_state.running:
    st.session_state.running    = True
    st.session_state.done       = False
    st.session_state.error      = None
    st.session_state.pptx_bytes = None
    st.session_state.logs       = []
    st.session_state.steps_done = set()
    st.session_state.active     = STEPS[0]

    cfg = dict(
        sb_user=sb_user, sb_pass=sb_pass,
        opp_team=opp_team, home_team=home_team,
        comp_id=int(comp_id), season_id=int(season_id),
        n_matches=int(n_matches),
        opp_color=opp_color, home_color=home_color,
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
                    st.session_state.pptx_bytes  = pptx_bytes
                    st.session_state.pptx_name   = fname
                    st.session_state.running     = False
                    st.session_state.done        = True
                    st.session_state.active      = ""
                elif kind == "error":
                    st.session_state.error   = payload
                    st.session_state.running = False
                    st.session_state.logs.append(f"ERROR: {payload}")
            except queue.Empty:
                break


# ── Main panel ────────────────────────────────────────────────────────────────
# Header
st.markdown(
    f"<h1 style='font-size:1.75rem;font-weight:800;margin:0;color:{C['white']}'>"
    "Next Opposition Report</h1>"
    f"<p style='color:{C['muted']};font-size:0.85rem;margin:0.25rem 0 1rem'>Automated 21-slide scouting report · StatsBomb data</p>",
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
        f"This takes 2–5 minutes on a first run. Data is cached for repeat runs.</div>",
        unsafe_allow_html=True,
    )
elif st.session_state.done and st.session_state.pptx_bytes:
    st.markdown(
        f"<div class='banner ok'>✓ <strong>Report ready</strong> — {st.session_state.pptx_name}</div>",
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
        "Configure the report in the sidebar, then click <strong style='color:white'>Generate Report</strong>.</div>",
        unsafe_allow_html=True,
    )

# Build log
if st.session_state.logs:
    st.markdown("<div class='sec'>Build log</div>", unsafe_allow_html=True)
    rows = ""
    for line in st.session_state.logs[-150:]:
        cls = _line_class(line)
        safe = line.replace("&","&amp;").replace("<","&lt;").replace(">","&gt;")
        rows += f"<div class='{cls}'>{safe}</div>"
    st.markdown(f"<div class='logbox'>{rows}</div>", unsafe_allow_html=True)

# How it works (only when idle and no logs yet)
if not st.session_state.logs and not st.session_state.running:
    st.markdown("<div class='sec'>How it works</div>", unsafe_allow_html=True)
    cols = st.columns(3)
    cards = [
        ("01", "Configure",
         "Enter your StatsBomb credentials and team names <strong>exactly as they appear in StatsBomb IQ</strong>. Set Competition and Season IDs."),
        ("02", "Generate",
         "Click Generate. The report fetches live data, renders all 16 chart types, and assembles a <strong>21-slide PPTX</strong>."),
        ("03", "Download",
         "Download your report when the green banner appears. Cached events mean <strong>repeat runs are much faster</strong>."),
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
