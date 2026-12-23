"""
Scoresheet Builder - Streamlit app.

This file is UI only. Every decision about what ends up in the workbook lives in
generator.py, which is imported unchanged - so the interface can be restyled or replaced
without touching the Excel engine.

Run locally:  streamlit run streamlit_app.py
"""
import io
import re
import threading

import streamlit as st

import generator as g
import integration as integ

st.set_page_config(page_title="Scoresheet Builder", page_icon=":material/grid_on:",
                   layout="centered", initial_sidebar_state="expanded")

# --------------------------------------------------------------------------- styling
st.markdown(
    """
    <style>
      @font-face{font-family:"Montserrat";src:url("app/static/montserrat.woff2") format("woff2");
        font-weight:100 900;font-display:swap}
      :root{--ink:#16233B;--navy:#14264A;--line:#DDE3EC;--mute:#5B6880;--teal:#0E7C86;--brass:#C9983F}

      .stApp,.stApp button,.stApp input,.stApp textarea,.stApp label,.stApp p,.stApp li,
      .stApp h1,.stApp h2,.stApp h3,.stApp td,.stApp th,[data-baseweb="select"] div,
      .stApp [data-testid="stMarkdownContainer"] div,
      .stApp [data-testid="stMarkdownContainer"] span:not([data-testid="stIconMaterial"])
        {font-family:"Montserrat","Segoe UI",sans-serif}
      .block-container{max-width:900px;padding:3.2rem 2.5rem 6rem}
      [data-testid="stHeader"]{background:transparent}
      .stApp button,.stApp input,.stApp textarea{border-radius:4px}
      .stApp button:focus-visible{outline:2px solid var(--teal);outline-offset:2px}

      /* opening */
      .sb-open h1{font-size:40px;line-height:1.12;font-weight:650;letter-spacing:-.022em;
        color:var(--ink);margin:0 0 14px;padding:0;max-width:17em;text-wrap:balance}
      .sb-open p{font-size:16.5px;line-height:1.6;color:var(--mute);margin:0 0 22px;max-width:36em}

      /* steps */
      .sb-step{display:flex;align-items:baseline;gap:14px;border-top:1px solid var(--line);
        margin:44px 0 4px;padding-top:26px;color:var(--ink);font-size:23px;font-weight:650;
        letter-spacing:-.012em}
      .sb-num{color:var(--teal);font-weight:500}
      .sb-sub{font-size:15px;font-weight:650;color:var(--ink);margin:18px 0 0}

      /* tool groups */
      .sb-group{display:flex;justify-content:space-between;align-items:baseline;
        border-bottom:2px solid var(--teal);padding-bottom:8px;margin-bottom:10px;
        font-size:15px;font-weight:650;color:var(--ink)}
      .sb-group.off{border-color:var(--brass)}
      .sb-group span:last-child{font-size:13px;color:var(--mute);font-weight:500}

      /* framework preview */
      .sb-tbl{width:100%;border-collapse:collapse;font-size:13.5px}
      .sb-tbl th{color:var(--mute);text-align:left;padding:7px 10px 7px 0;font-weight:600;
        border-bottom:1px solid var(--ink)}
      .sb-tbl td{border-bottom:1px solid var(--line);padding:8px 10px 8px 0;color:var(--ink)}
      .sb-tbl .num{text-align:right;width:100px;font-variant-numeric:tabular-nums}
      .sb-pill{display:inline-block;background:#EAF3F4;border-radius:3px;padding:3px 10px;
        font-size:12.5px;font-weight:500;margin:2px 5px 4px 0;color:var(--ink)}

      /* finished workbooks */
      .sb-done{background:var(--navy);color:#fff;border-radius:6px;padding:26px 28px 24px;margin:18px 0 14px}
      .sb-done b{display:block;font-size:22px;font-weight:650;letter-spacing:-.012em;margin-bottom:4px}
      .sb-done span{color:#C3CFE2;font-size:14.5px;line-height:1.55}

      /* left panel: the workbook taking shape */
      [data-testid="stSidebar"]{background:var(--navy);border:0}
      @media(min-width:900px){section[data-testid="stSidebar"]:not([aria-expanded="false"])
        {width:384px!important;min-width:384px!important;max-width:384px!important}}
      [data-testid="stCheckbox"] [data-testid="stMarkdownContainer"] span{color:var(--mute)!important}
      [data-testid="stAlert"]>div{border-radius:4px}
      [data-testid="stSidebar"] button{color:#C3CFE2}
      .rl{color:#E9EEF7;font-size:13px}
      .rl-name{font-size:21px;font-weight:650;letter-spacing:-.015em;color:#fff}
      .rl-org{color:#A9B8D1;font-size:13px;margin:2px 0 30px}
      .rl-h{font-size:14px;font-weight:650;color:#fff;margin:26px 0 9px}
      .rl-note{color:#A9B8D1;font-size:13px;line-height:1.5}
      .rl-row{display:flex;justify-content:space-between;gap:14px;padding:7px 0;
        border-bottom:1px solid rgba(255,255,255,.11)}
      .rl-row span:first-child{color:#A9B8D1}
      .rl-row span:last-child{font-weight:600;text-align:right}
      .mx{display:grid;gap:3px;justify-content:start;align-items:center;font-size:12px;color:#D5DEEC}
      .mx .t{height:128px;display:flex;align-items:center;justify-content:flex-start;
        writing-mode:vertical-rl;transform:rotate(180deg);white-space:nowrap;line-height:1;
        padding-top:7px;font-size:11.5px}
      .mx .c{padding-right:10px;line-height:1.25;overflow-wrap:anywhere}
      .mx .x{height:20px;border-radius:2px}
      .mx .on{background:#35B3B0}.mx .of{background:#E0B25C}
      .mx .no{background:#050B17}.mx .gh{background:rgba(255,255,255,.09)}
      .key{display:flex;gap:15px;margin-top:14px;color:#A9B8D1;font-size:12px}
      .key i{display:inline-block;width:10px;height:10px;border-radius:2px;margin-right:6px}
      @media(max-width:640px){.sb-open h1{font-size:30px}.block-container{padding:3rem 1.1rem 4rem}}
    </style>
    """,
    unsafe_allow_html=True,
)

# --------------------------------------------------------------------------- example project
EXAMPLE = [
    ("Drives Results", "Sets clear goals and holds the team accountable for outcomes"),
    ("Drives Results", "Removes obstacles to keep work moving towards targets"),
    ("Leads People", "Coaches team members with regular, specific feedback"),
    ("Leads People", "Delegates work in a way that stretches people"),
    ("Thinks Strategically", "Connects daily decisions to long-term priorities"),
    ("Thinks Strategically", "Anticipates market changes and plans for them"),
    ("Builds Partnerships", "Works across teams to solve shared problems"),
    ("Builds Partnerships", "Resolves disagreement openly and constructively"),
    ("Champions Change", "Explains why change is needed and what it means"),
    ("Champions Change", "Helps others stay effective through uncertainty"),
]
EXAMPLE_COMPS = list(dict.fromkeys(c for c, _ in EXAMPLE))
# tool -> competencies it measures in the example
EXAMPLE_TOOLS = {"OPQ": EXAMPLE_COMPS, "Verify": ["Thinks Strategically"],
                 "Case Study": ["Drives Results", "Thinks Strategically", "Champions Change"],
                 "Coaching Role Play": ["Leads People", "Builds Partnerships"],
                 "BEI": ["Drives Results", "Leads People", "Builds Partnerships",
                         "Champions Change"]}
MODES = ["Upload file", "Paste columns", "Example"]


def start_fresh():
    """Back to an untouched page. Tick boxes are set to False rather than only forgotten,
    because the browser keeps showing its own last state for a key that disappears."""
    ss = st.session_state
    ticks = [k for k in ss if k.startswith(("tool_", "fb_", "integ_pt_", "integ_tool_"))]
    for k in list(ss):
        del ss[k]
    for k in ticks + ["integ_on", "integ_client", "integ_client_text"]:
        ss[k] = False
    ss["fw_mode"], ss["dc_name"], ss["integ_cut"] = "Upload file", "", "sd"


def load_example():
    """Runs before the page is drawn, so writing to widget keys here is safe."""
    start_fresh()
    ss = st.session_state
    ss["fw_mode"], ss["_fw_sig"] = "Example", tuple(EXAMPLE_COMPS)
    for tool, comps in EXAMPLE_TOOLS.items():
        ss[f"tool_{tool}"] = True
        for i, c in enumerate(EXAMPLE_COMPS):
            ss[f"comp_{tool}_{i}"] = c in comps
    for k in ("fb_tchart", "integ_on", "integ_pt_competency", "integ_pt_behaviour",
              "integ_pt_tools", "integ_tool_OPQ", "integ_pt_tchart"):
        ss[k] = True
    ss["dc_name"] = "Example Project"


st.markdown(
    """
    <div class="sb-open">
      <h1>From competency framework to finished scoresheet</h1>
      <p>Choose what each exercise measures. You get an assessor workbook with every rating
      already linked, and a second one that brings all your participants together.</p>
    </div>
    """,
    unsafe_allow_html=True,
)
if st.session_state.get("fw_mode") == "Example":
    st.button("Clear the example", on_click=start_fresh)
else:
    st.button("Load an example project", on_click=load_example)

# --------------------------------------------------------------------------- helpers
COMP_BOX_MAX = 7      # competencies shown before the picker box starts scrolling
COMP_BOX_H = 250      # px height of that scrollable box

ONLINE_TOOLS = [
    ("OPQ",    "Personality, 32 dimensions"),
    ("MQ",     "Motivation, 18 dimensions"),
    ("SJT",    "Situational judgement"),
    ("Verify", "Inductive, deductive, numerical"),
]
OFFLINE_TOOLS = [
    ("Case Study",         "Rubric anchors"),
    ("Group Discussion",   "Rubric anchors"),
    ("Inbox Simulation",   "Rubric anchors"),
    ("Written Analysis",   "Rubric anchors"),
    ("Business Role Play", "Rubric anchors"),
    ("Coaching Role Play", "Rubric anchors"),
    ("BEI",                "Interview questions"),
]


# --------------------------------------------------------------------------- staying responsive
# Everyone shares one small server. Files are read once rather than on every click, identical
# builds are reused, and builds take turns so a rush queues up instead of exhausting it.
# Caches are small and short-lived, and live in memory only.
QUEUE_WAIT = 150      # seconds a build waits for its turn before asking to try again


class Busy(Exception):
    pass


@st.cache_resource
def _build_turn():
    return threading.Lock()


@st.cache_data(show_spinner=False)
def template_file():
    buf = io.BytesIO()
    g.build_template().save(buf)
    return buf.getvalue()


@st.cache_data(max_entries=20, ttl=1800, show_spinner=False)
def read_framework(data):
    return g.parse_framework(io.BytesIO(data))


@st.cache_data(max_entries=20, ttl=1800, show_spinner=False)
def read_headings(data):
    return integ.read_headings(io.BytesIO(data))


@st.cache_data(max_entries=10, ttl=1800, show_spinner=False)
def build_files(sig, _build, _integration):
    """sig describes every choice, so it alone decides whether an earlier build can be
    reused. Returns (scoresheet bytes, number of tabs, integration bytes or None)."""
    turn = _build_turn()
    if not turn.acquire(timeout=QUEUE_WAIT):
        raise Busy
    try:
        wb, layout = g.build_with_layout(**_build)
        buf = io.BytesIO()
        wb.save(buf)
        extra = (integ.build_integration_workbook(layout, **_integration)
                 if _integration else None)
        return buf.getvalue(), len(wb.sheetnames), extra
    finally:
        turn.release()


def _safe_name(name, fallback="DC_Scoresheet"):
    name = (name or "").strip()
    if not name:
        return fallback
    name = re.sub(r"[^A-Za-z0-9 _-]", "", name).strip().replace(" ", "_")
    return name or fallback


def _step(num, title, caption=None):
    st.markdown(f'<div class="sb-step"><span class="sb-num">{num}</span>{title}</div>',
                unsafe_allow_html=True)
    if caption:
        st.caption(caption)


def _n(count, word, plural=None):
    """'1 tool' / '3 tools' - counts read badly without this."""
    return f"{count} {word if count == 1 else (plural or word + 's')}"


def _esc(v):
    return (str(v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))


# --------------------------------------------------------------------------- 1. framework
_step("1", "Framework",
      "Competency and Behaviour are required. Theme and Level are optional, and you can "
      "rename those two columns to match the client's own terms.")

st.download_button(
    "Download framework template",
    data=template_file(),
    file_name="Competency_Framework_Template.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)

mode = st.radio("Add the framework by", MODES, key="fw_mode",
                horizontal=True, label_visibility="collapsed")
uploaded, pasted = None, ""
if mode == "Upload file":
    uploaded = st.file_uploader("Upload the filled-in .xlsx", type=["xlsx", "xlsm"])
elif mode == "Paste columns":
    pasted = st.text_area(
        "Paste the framework",
        height=170,
        placeholder="Drives Results, Sets clear goals and holds the team accountable\n"
                    "Drives Results, Removes obstacles to keep work moving\n"
                    "Builds Collaboration, Works across teams to solve shared problems\n\n"
                    "One behaviour per line. Leave the competency blank to repeat the one above.",
    )

# Parse live so the tool step can offer per-tool competency mapping.
framework, fw_warnings, fw_error, fw_meta = None, [], None, None
try:
    if uploaded is not None:
        framework, fw_warnings, fw_meta = read_framework(uploaded.getvalue())
    elif pasted.strip():
        framework, fw_warnings, fw_meta = g.parse_framework_text(pasted)
    elif mode == "Example":
        framework, fw_meta = list(EXAMPLE), {}
except ValueError as e:
    fw_error = str(e)
except Exception:
    fw_error = ("That file couldn't be read. Make sure it's the .xlsx template with "
                "Competency and Behaviour columns.")

comps_list = []
if framework:
    for c, _ in framework:
        if c not in comps_list:
            comps_list.append(c)

if fw_error:
    st.error(fw_error)
elif framework:
    meta = fw_meta or {}
    themes, levels = meta.get("themes") or {}, meta.get("levels") or {}
    extras = []
    if themes:
        extras.append(meta.get("theme_label") or "Theme")
    if levels:
        extras.append(meta.get("level_label") or "Level")
    st.success(f"{_n(len(comps_list), 'competency', 'competencies')} and "
               f"{_n(len(framework), 'behaviour')}"
               + (f". Also read: {', '.join(extras)}" if extras else ""))

    # Warnings the parser raised - rows it had to skip. Surfaced here, not just at build.
    for w in fw_warnings:
        st.warning(w)

    with st.expander("Check the framework", expanded=False):
        head = (f"<th>{_esc(meta.get('theme_label') or 'Theme')}</th>" if themes else "") \
               + "<th>Competency</th><th class='num'>Behaviours</th>"
        body = []
        for c in comps_list:
            n = sum(1 for cc, _ in framework if cc == c)
            cells = (f"<td>{_esc(themes.get(c, ''))}</td>" if themes else "") \
                    + f"<td>{_esc(c)}</td><td class='num'>{n}</td>"
            body.append(f"<tr>{cells}</tr>")
        st.markdown(f"<table class='sb-tbl'><tr>{head}</tr>{''.join(body)}</table>",
                    unsafe_allow_html=True)
        if levels:
            st.caption(f"'{meta.get('level_label') or 'Level'}' is read per behaviour. Where a "
                       "competency carries one value it is merged into a single cell; where it "
                       "varies behaviour to behaviour each row keeps its own.")

# A new framework invalidates any per-tool competency choice held in session state.
# Cleared BEFORE those widgets render, so nothing is written to a live widget's value.
# The "comp_" prefix covers the per-competency checkboxes and the older "comps_" keys.
_sig = tuple(comps_list)
if st.session_state.get("_fw_sig") != _sig:
    for k in [k for k in list(st.session_state) if k.startswith("comp_")
              or k.startswith("comps_")]:
        del st.session_state[k]
    st.session_state["_fw_sig"] = _sig

# --------------------------------------------------------------------------- 2. tools
_step("2", "Tools",
      "Each tool you tick becomes a tab. Under it, untick the competencies it does not "
      "measure. Those are blacked out in the workbook.")
if not framework:
    st.info("Add the framework above to choose competencies per tool.")


def comp_picker(tool, enabled):
    """Per-tool competency mapping, as a box of checkboxes that opens with the tool.

    Deliberately not a multiselect: every tick there is a rerun, which closes the dropdown,
    and the chips sit in the order they were picked rather than the framework's order. Ticking
    boxes leaves the list open and keeps the competencies in the order they were written.
    """
    if not (enabled and comps_list):
        return None

    keys = [f"comp_{tool}_{i}" for i in range(len(comps_list))]

    # The All / Clear buttons are rendered BEFORE the checkboxes on purpose: writing to a
    # widget's key is only safe while that widget has not yet been created in this run.
    head = st.columns([3, 1, 1], vertical_alignment="center")
    if head[1].button("All", type="tertiary", key=f"all_{tool}", help=f"Select every competency for {tool}"):
        for k in keys:
            st.session_state[k] = True
    if head[2].button("Clear", type="tertiary", key=f"clr_{tool}", help=f"Unselect every competency for {tool}"):
        for k in keys:
            st.session_state[k] = False

    # Counted after the buttons have applied, so the caption is never a run behind.
    n = sum(1 for k in keys if st.session_state.get(k, True))
    head[0].caption(f"{n} of {len(comps_list)} competencies")

    # A long framework gets a fixed-height, scrollable box so five ticked tools don't
    # stretch the page; a short one just sizes to its contents.
    box = (st.container(height=COMP_BOX_H, border=True) if len(comps_list) > COMP_BOX_MAX
           else st.container(border=True))
    picked = []
    with box:
        for comp, k in zip(comps_list, keys):
            st.session_state.setdefault(k, True)
            if st.checkbox(comp, key=k):
                picked.append(comp)
    return picked


def group_header(css, label, picked, total):
    st.markdown(
        f'<div class="sb-group {css}"><span>{label}</span>'
        f'<span>{picked} of {total}</span></div>',
        unsafe_allow_html=True)


picked_online = sum(1 for t, _ in ONLINE_TOOLS if st.session_state.get(f"tool_{t}"))
picked_offline = sum(1 for t, _ in OFFLINE_TOOLS if st.session_state.get(f"tool_{t}"))

col_on, col_off = st.columns(2, gap="large")
chosen, tool_comps = {}, {}

with col_on:
    group_header("", "Online psychometrics", picked_online, len(ONLINE_TOOLS))
    for tool, blurb in ONLINE_TOOLS:
        on = st.checkbox(f"**{tool}**  :gray[{blurb}]", key=f"tool_{tool}")
        chosen[tool] = on
        if tool == "SJT":
            sjt_variant = (st.selectbox("SJT type", ["Managerial", "Executive"],
                                        key="sjt_variant",
                                        help="Shapes the SJT sheet and the Onlines Data columns")
                           if on else "Managerial")
        if tool == "MQ":
            mq_mode = (st.selectbox(
                "MQ rubric style", ["5-point", "low-high"], key="mq_mode",
                format_func=lambda v: ("Rating 1-5 rubric" if v == "5-point"
                                       else "Low / High rubric (stens 1-3 / 8-10)"),
                help="Low/High writes two rubric columns; only stens 1-3 or 8-10 produce "
                     "a statement") if on else "5-point")
            if on and mq_mode == "low-high":
                st.caption("Standalone profile: no competency mapping, and it stays out of "
                           "Detailed Integration and Integration.")
                tool_comps["MQ"] = None
                continue
        if tool == "Verify":
            verify_metric = (st.selectbox(
                "Verify maps to", ["Sten", "Percentile"], key="verify_metric",
                help="Which column of the Verify export feeds the score. Percentile is "
                     "banded to 1-5 on an editable table in the workbook (default: even "
                     "fifths).") if on else "Sten")
        picked = comp_picker(tool, on)
        if picked is not None:
            tool_comps[tool] = picked

with col_off:
    group_header("off", "Exercises and interview",
                 picked_offline, len(OFFLINE_TOOLS))
    for tool, blurb in OFFLINE_TOOLS:
        on = st.checkbox(f"**{tool}**  :gray[{blurb}]", key=f"tool_{tool}")
        chosen[tool] = on
        picked = comp_picker(tool, on)
        if picked is not None:
            tool_comps[tool] = picked

selected = [t for t in g.CANONICAL if chosen.get(t)]
tool_comps = {t: c for t, c in tool_comps.items() if c is not None}
any_online = any(chosen.get(t) for t, _ in ONLINE_TOOLS)

# --------------------------------------------------------------------------- 3. options
_step("3", "Workbook options")
if any_online:
    _mode = st.radio(
        "How do the online scores get in?",
        ["Consultant pastes the score extract", "Assessors type the stens"],
        help="Pasting adds the Consultant Paste and Onlines Data sheets and fills the stens "
             "automatically. Typing removes both sheets; stens go in on each tool sheet.")
    online_paste = _mode.startswith("Consultant")
    st.caption("Pick the participant in Detailed Integration and every sten fills itself."
               if online_paste else
               "No Consultant Paste or Onlines Data sheet - the sten goes in on the tool "
               "sheet next to each mapped trait.")
else:
    online_paste = True
    st.caption("Tick an online tool to choose how the stens arrive.")

show_summary = st.checkbox(
    "Add the competency summary table to Detailed Integration", value=False,
    help="Individual / Cohort / Ideal / Previous DC")

st.markdown('<div class="sb-sub">Feedback section</div>', unsafe_allow_html=True)
st.caption("Tick either, both or neither. Nothing is added unless you tick it.")
want_tchart = st.checkbox(
    "T Chart", key="fb_tchart",
    help="Strength and development areas with observations, checked against the ratings")
want_comments = st.checkbox(
    "Assessor comments", key="fb_comments",
    help="One comment box per competency, beside its rating")

# --------------------------------------------------------------------------- 4. integration
_step("4", "Integration sheet",
      "Optional. A second workbook that collects every completed scoresheet into one row "
      "per participant, with a summary page and a clean copy for the client.")
want_integ = st.checkbox("Add an integration sheet", key="integ_on")

integ_points, client_heads, email_head, heads_error = [], [], None, None
score_tools = []
want_client = client_text = False
cut_mode, custom_cuts = "sd", None
if want_integ:
    st.markdown('<div class="sb-sub">Data points</div>', unsafe_allow_html=True)
    _offer = list(integ.DATA_POINTS)
    if want_tchart:
        _offer.append(("tchart", "T Chart, areas and observations"))
    if want_comments:
        _offer.append(("comments", "Assessor comments, one column per competency"))
    for _k, _label in _offer:
        if st.checkbox(_label, key=f"integ_pt_{_k}"):
            integ_points.append(_k)
            if _k == "tools":
                # one level in, so it reads as part of the box just ticked
                _, _in = st.columns([0.05, 0.95])
                with _in:
                    st.caption("Which tools? Each gives one score per competency, in your file and in the "
                               "client copy. For exercises, that is their average behaviour rating, "
                               "rounded.")
                    for _t in selected:
                        if _t == "MQ" and mq_mode == "low-high":
                            continue          # a standalone profile, with no competency scores
                        if st.checkbox(_t, key=f"integ_tool_{_t}"):
                            score_tools.append(_t)
                    if not selected:
                        st.caption("Tick tools in step 2 first.")
    if {"tchart", "comments"} & set(integ_points):
        client_text = st.checkbox(
            "Include the written feedback in the client copy", key="integ_client_text",
            help="Your own integration sheet always has it. This decides whether Export for "
                 "client keeps the T Chart or comment columns.")
    if not (want_tchart or want_comments):
        st.caption("To include written feedback, tick a feedback section in step 3.")

    st.markdown('<div class="sb-sub">Cut-offs for the potential groups</div>',
                unsafe_allow_html=True)
    st.caption("The summary page sorts participants by their average competency rating into "
               + ", ".join(integ.GROUPS[:2]) + " and " + integ.GROUPS[2] + ".")
    st.session_state.setdefault("integ_cut", "sd")
    cut_mode = st.radio("Cut-offs", [k for k, _ in integ.CUT_MODES], key="integ_cut",
                        format_func=dict(integ.CUT_MODES).get, label_visibility="collapsed")
    if cut_mode == "sd":
        st.caption("One standard deviation above or below this group's own average.")
    elif cut_mode == "shl":
        st.caption(f"{integ.GROUPS[0]}: 3.5 and above. {integ.GROUPS[2]}: below 2.5. "
                   "Everyone else is in between.")
    else:
        st.session_state.setdefault("integ_cut_high", integ.SHL_CUTS[0])
        st.session_state.setdefault("integ_cut_low", integ.SHL_CUTS[1])
        _hi, _lo = st.columns(2)
        custom_cuts = (
            _hi.number_input(f"{integ.GROUPS[0]}: this score and above", 1.0, 5.0, step=0.1,
                             format="%.2f", key="integ_cut_high"),
            _lo.number_input(f"{integ.GROUPS[2]}: below this score", 1.0, 5.0, step=0.1,
                             format="%.2f", key="integ_cut_low"))

    want_client = st.checkbox("Add the client's own columns", key="integ_client",
                              help="Employee ID, department, grade and so on")
    if want_client:
        st.caption("Upload the headings only, without participant data. The list itself is "
                   "pasted into the downloaded workbook, on your computer.")
        _hf = st.file_uploader("Upload the client headings (.xlsx)", type=["xlsx", "xlsm"],
                               key="integ_heads")
        if _hf is not None:
            try:
                client_heads = read_headings(_hf.getvalue())
            except ValueError as e:
                heads_error = str(e)
            except Exception:
                heads_error = "The headings file couldn't be read. Save it as .xlsx and try again."
        if heads_error:
            st.error(heads_error)
        elif client_heads:
            st.markdown("".join(f'<span class="sb-pill">{_esc(h)}</span>' for h in client_heads),
                        unsafe_allow_html=True)
            email_head = st.selectbox(
                "Which heading is the participant's email?", client_heads, index=None,
                placeholder="Choose the unique identifier",
                key="integ_email_" + str(abs(hash(tuple(client_heads)))),
                help="Scoresheets are matched to the client's list by email, so every "
                     "participant needs one and it must be unique.")

# --------------------------------------------------------------------------- 5. generate
_step("5", "Generate")

blockers = []
if framework is None:
    blockers.append("Add a framework in step 1.")
if not selected:
    blockers.append("Tick at least one assessment tool in step 2.")
empty_tools = [t for t, c in tool_comps.items() if not c]
if empty_tools:
    blockers.append("No competencies selected for " + ", ".join(empty_tools)
                    + " - either pick some or untick the tool.")

if want_integ and not integ_points:
    blockers.append("Choose at least one data point for the integration sheet in step 4.")
if "tools" in integ_points and not score_tools:
    blockers.append("Choose which tools to show under Tool-wise scores in step 4, or untick it.")
if custom_cuts and custom_cuts[0] <= custom_cuts[1]:
    blockers.append(f"The {integ.GROUPS[0]} cut-off must be higher than the {integ.GROUPS[2]} "
                    "one in step 4.")
if want_integ and selected == ["MQ"] and mq_mode == "low-high":
    blockers.append("Low / High MQ has no competency scores - add another tool, or untick the "
                    "integration sheet.")
if want_client and not client_heads:
    blockers.append("Upload the client headings in step 4, or untick the client's columns.")
elif want_client and email_head is None:
    blockers.append("Choose which client heading is the participant's email in step 4.")

dc_name = st.text_input("Project name (optional)", placeholder="e.g. Leadership DC June", key="dc_name")

if framework or selected:                  # an untouched page has nothing to warn about yet
    for b in blockers:
        st.warning(b)

cfg_sig = repr((tuple(framework or ()), tuple(selected),
                sjt_variant, mq_mode, verify_metric, online_paste, show_summary,
                want_tchart, want_comments, want_integ, tuple(integ_points), tuple(score_tools),
                tuple(client_heads), email_head, client_text, cut_mode, custom_cuts, dc_name, repr(fw_meta),
                {k: tuple(v) for k, v in sorted(tool_comps.items())}))

feedback_label = " + ".join(
    [n for n, on in (("T Chart", want_tchart), ("Comments", want_comments)) if on]) or "None"
st.caption(f"Feedback section: {feedback_label}. "
           f"Integration sheet: {'yes' if want_integ else 'no'}.")

if st.button("Build scoresheet", type="primary", disabled=bool(blockers)):
    st.session_state.pop("result", None)
    st.session_state.pop("integration", None)
    try:
        integration_args = None
        if want_integ:
            _set = [("Competencies", len(comps_list)), ("Behaviours", len(framework)),
                    ("Tools", ", ".join(selected))]
            if chosen.get("SJT"):
                _set.append(("SJT type", sjt_variant))
            if chosen.get("Verify"):
                _set.append(("Verify maps to", verify_metric))
            _set.append(("Feedback section", feedback_label))
            integration_args = dict(
                points=integ_points, project=_safe_name(dc_name, "").replace("_", " "),
                client_headings=client_heads, email_heading=email_head, settings=_set,
                client_text=client_text, score_tools=score_tools,
                cut_mode=cut_mode, custom_cuts=custom_cuts)
        with st.spinner("Building your workbooks. If others are building too, yours is next in line."):
            result, n_tabs, integration = build_files(cfg_sig, dict(
                framework=framework, selected_tools=selected, sjt_variant=sjt_variant,
                tool_comps=tool_comps, mq_mode=mq_mode, online_paste=online_paste, meta=fw_meta,
                show_summary=show_summary, verify_metric=verify_metric, tchart=want_tchart,
                comments=want_comments), integration_args)
        st.session_state.integration = integration
        st.session_state.integration_name = _safe_name(dc_name) + "_Integration.xlsm"
        st.session_state.result = result
        st.session_state.result_name = _safe_name(dc_name) + ".xlsx"
        st.session_state.result_sig = cfg_sig
        st.session_state.info = (f"{_n(len(comps_list), 'competency', 'competencies')}, "
                                 f"{_n(len(framework), 'behaviour')} and "
                                 f"{_n(len(selected), 'tool')}, in {n_tabs} tabs.")
        st.session_state.warnings = fw_warnings
    except Busy:
        st.warning("A lot of workbooks are being built right now. Your choices are kept, so "
                   "press Build scoresheet again in a minute.")
    except ValueError as e:
        st.error(str(e))
    except Exception:
        st.error("The workbook couldn't be built. Check the framework file and try again.")

if st.session_state.get("result"):
    if st.session_state.get("result_sig") != cfg_sig:
        st.info("Settings have changed since this was built - build again to include them.")
    else:
        _two = bool(st.session_state.get("integration"))
        st.markdown(
            f'<div class="sb-done"><b>Your {"workbooks are" if _two else "scoresheet is"} ready</b>'
            f'<span>{_esc(st.session_state.info)}</span></div>', unsafe_allow_html=True)
    for w in st.session_state.get("warnings", []):
        st.warning(w)
    st.download_button(
        "Download scoresheet", type="primary",
        data=st.session_state.result,
        file_name=st.session_state.result_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    if st.session_state.get("integration"):
        st.download_button(
            "Download integration workbook", type="primary",
            data=st.session_state.integration,
            file_name=st.session_state.integration_name,
            mime="application/vnd.ms-excel.sheet.macroEnabled.12",
        )
        st.caption("It only reads scoresheets from this same build, so keep the two together. "
                   "If Excel blocks the buttons: close the file, right-click it, choose "
                   "Properties, tick Unblock, then reopen and enable content.")

# --------------------------------------------------------------------------- live panel
# Rendered last so it reflects every choice made above. The matrix is the same map the
# workbook is built from: a row per competency, a column per tool.
def matrix(comps, tools):
    size = 19 if len(tools) <= 8 else 13
    out = [f'<div class="mx" role="img" aria-label="Which tools measure each competency" '
           f'style="grid-template-columns:140px repeat({len(tools)},{size}px)"><div></div>']
    out += [f'<div class="t">{_esc(t)}</div>' for t in tools]
    for c in comps:
        out.append(f'<div class="c">{_esc(c)}</div>')
        for t in tools:
            hit = c in tool_comps.get(t, comps)
            css = "no" if not hit else ("on" if g.TOOLS[t]["family"] == "online" else "of")
            say = f"{t} {'measures' if hit else 'does not measure'} {c}"
            out.append(f'<div class="x {css}" title="{_esc(say)}"></div>')
    return "".join(out) + "</div>"


in_matrix = [t for t in selected if not (t == "MQ" and mq_mode == "low-high")]
panel = ['<div class="rl"><div class="rl-name">Scoresheet Builder</div>'
         '<div class="rl-org">SHL Development Centres</div>']
if comps_list and in_matrix:
    panel.append(matrix(comps_list, in_matrix)
                 + '<div class="key"><span><i style="background:#35B3B0"></i>Online</span>'
                   '<span><i style="background:#E0B25C"></i>Exercise</span>'
                   '<span><i style="background:#050B17"></i>Not measured</span></div>')
else:
    ghost = '<div class="x gh"></div>' * 8
    panel.append('<div class="mx" style="grid-template-columns:'
                 + ("140px repeat(8,20px)" if comps_list else "repeat(8,1fr)")
                 + ';justify-content:stretch">'
                 + ("".join(f'<div class="c">{_esc(c)}</div>{ghost}' for c in comps_list)
                    or ghost * 6) + "</div>"
        '<div class="rl-note" style="margin-top:12px">'
        + ("Tick a tool to see what it measures." if comps_list else
           "Your competencies and tools will map out here as you choose them.") + "</div>")

rows = []
if framework:
    rows += [("Competencies", len(comps_list)), ("Behaviours", len(framework))]
if selected:
    rows.append(("Tools", len(selected)))
if chosen.get("SJT"):
    rows.append(("SJT", sjt_variant))
if chosen.get("MQ"):
    rows.append(("MQ rubric", "Low / High" if mq_mode == "low-high" else "Rating 1-5"))
if chosen.get("Verify"):
    rows.append(("Verify", verify_metric))
if any_online:
    rows.append(("Stens", "Pasted" if online_paste else "Typed"))
rows += [("Summary table", "On" if show_summary else "Off"),
         ("Feedback section", feedback_label),
         ("Integration sheet", "Yes" if want_integ else "No")]
if want_integ:
    rows.append(("Cut-offs", {"sd": "Standard deviation", "shl": "SHL, 3.5 and 2.5"}.get(
        cut_mode) or "{:.2f} and {:.2f}".format(*custom_cuts)))
panel.append('<div class="rl-h">This build</div>' + "".join(
    f'<div class="rl-row"><span>{_esc(k)}</span><span>{_esc(v)}</span></div>' for k, v in rows))
if blockers:
    panel.append('<div class="rl-h">Still to do</div>' + "".join(
        f'<div class="rl-note" style="margin-bottom:7px">{_esc(b)}</div>' for b in blockers))
panel.append("</div>")
with st.sidebar:
    st.markdown("".join(panel), unsafe_allow_html=True)
