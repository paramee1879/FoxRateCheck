"""
Fox Resort - Rate Check web page (one simple page)
Start:  double-click start_app.bat   (or:  streamlit run app.py)
Opens in your browser at http://localhost:8501

1. Pick the stay date, press Check prices -> the robot fills ACTUAL RATE.
2. Type EXPECTED RATE in the table -> DIFFERENCE (Expected - Actual) and STATUS appear.
Typed expected rates are remembered (output/my_expected_rates.csv) and filled in next time.
Website links live in input/Fox_Rate_Setup.xlsx (sheet "Website Links").
"""

import io
import threading
import time
from datetime import date, datetime, timedelta

import openpyxl
import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from run_check import OUT, load_setup, save_history

st.set_page_config(page_title="Fox Rate Check", page_icon="🦊", layout="wide",
                   initial_sidebar_state="collapsed")

CHANNELS = ["Fox website", "Booking.com", "Makemytrip.com", "Trip.com", "Expedia.com"]
SHOW_NAME = {"Fox website": "BE"}  # name shown in the table (like the manual sheet)
MEALS = ["RO", "BB", "HB", "FB"]
COLS = ["DATE CHECKED", "STAY DATE", "HOTEL", "CHANNEL", "ROOM TYPE", "RATE CATEGORY", "OCCUPANCY", "MEAL PLAN",
        "EXPECTED RATE", "ACTUAL RATE", "DIFFERENCE", "STATUS", "NOTES"]
OCC = {1: "Single", 2: "Double", 3: "Triple", 4: "Quad"}
KEY = ["HOTEL", "CHANNEL", "ROOM TYPE", "OCCUPANCY", "MEAL PLAN"]   # what a typed expected rate belongs to
LAST = OUT / "latest_check.csv"          # last table shown (with what the user typed)
MEMORY = OUT / "my_expected_rates.csv"   # expected rates the user typed, reused next time
CHECK, OK, NOPRICE, TYPE = "Check", "OK", "No price", ""
WORKING = ["Fox website", "Booking.com", "Trip.com"]          # Expedia + MakeMyTrip block the robot
MEAL_NAME = {"RO": "Room only", "BB": "Bed & breakfast", "HB": "Half board", "FB": "Full board"}


# ---------------------------------------------------------------- actual rates -> table rows
def memory():
    """Expected rate + category the user typed before, per hotel / website / room / occupancy / meal plan."""
    if not MEMORY.exists():
        return {}
    m = pd.read_csv(MEMORY)
    if not set(KEY) <= set(m.columns):   # file from an older version of the page
        return {}
    return {tuple(r[k] for k in KEY): (None if pd.isna(r["EXPECTED RATE"]) else r["EXPECTED RATE"],
                                       "" if pd.isna(r["RATE CATEGORY"]) else r["RATE CATEGORY"])
            for r in m.to_dict("records")}


def remember(tbl):
    mem = memory()
    for r in tbl.to_dict("records"):
        exp, cat = r["EXPECTED RATE"], r["RATE CATEGORY"]
        if r["ROOM TYPE"] and (pd.notna(exp) or (isinstance(cat, str) and cat)):
            mem[tuple(r[k] for k in KEY)] = (exp, cat if isinstance(cat, str) else "")
    pd.DataFrame([list(k) + [e, c] for k, (e, c) in mem.items()],
                 columns=KEY + ["EXPECTED RATE", "RATE CATEGORY"]).to_csv(MEMORY, index=False)


def build_table(offers, log, days, links):
    """One row per price the website shows: every room type x number of guests x meal plan x option."""
    mem = memory()
    problems = {(l["Stay date"], l["Hotel"], l["Website"]): l["Problem"] for l in log if l["Problem"]}
    today = f"{date.today():%d/%m/%Y}"
    rows = []
    for d in days:
        ds = d.isoformat()
        for L in sorted(links, key=lambda L: (CHANNELS.index(L["channel"]) if L["channel"] in CHANNELS else 9,
                                              L["hotel"])):
            ch = SHOW_NAME.get(L["channel"], L["channel"])
            mine = [o for o in offers if o["stay_date"] == ds and o["hotel"] == L["hotel"]
                    and o["channel"] == L["channel"] and o.get("price") is not None]
            if not mine:
                rows.append([today, f"{d:%d/%m/%Y}", L["hotel"], ch, "", "", "", "", None, None, None, None,
                             "No price: " + problems.get((ds, L["hotel"], L["channel"]),
                                                         "link not set or sold out")])
                continue
            seen = set()
            room_order = {}
            for o in mine:
                room_order.setdefault(o["room"], len(room_order))
            # room by room (website order), then Single / Double / Triple, then meal plan, then price
            # (the version that lists extras comes first, so it is kept when the same price appears twice)
            mine.sort(key=lambda o: (room_order[o["room"]], o.get("guests") or 9,
                                     MEALS.index(o["meal_plan"]) if o["meal_plan"] in MEALS else 9, o["price"],
                                     -len(o.get("extras") or "")))
            for o in mine:
                occ = OCC.get(o.get("guests"), f"{o['guests']} guests" if o.get("guests") else "–")
                notes = [o.get("refund") or "", o.get("extras") or "", o.get("deal") or "",
                         f"tax {o['tax']:.0f}" if o.get("tax") else ""]
                note = " · ".join(n for n in notes if n)
                # same room, guests, meal plan, price and cancellation seen in two searches = one row
                sig = (o["room"], occ, o["meal_plan"], o["price"], o.get("refund"), o.get("deal"))
                if sig in seen:
                    continue
                seen.add(sig)
                exp, cat = mem.get((L["hotel"], ch, o["room"], occ, o["meal_plan"]), (None, ""))
                rows.append([today, f"{d:%d/%m/%Y}", L["hotel"], ch, o["room"], cat, occ, o["meal_plan"],
                             exp, round(o["price"]), None, None, note])
    return pd.DataFrame(rows, columns=COLS)


def clean_types(t):
    """Numbers stay numbers, text stays text (an empty text column read from CSV comes back as numbers)."""
    t = t.copy()
    for c in ("EXPECTED RATE", "ACTUAL RATE", "DIFFERENCE"):
        t[c] = pd.to_numeric(t[c], errors="coerce")
    for c in ("DATE CHECKED", "STAY DATE", "HOTEL", "CHANNEL", "ROOM TYPE", "RATE CATEGORY", "OCCUPANCY",
              "MEAL PLAN", "STATUS", "NOTES"):
        if c not in t:
            t[c] = ""
        t[c] = t[c].fillna("").astype(str)
    return t.reindex(columns=COLS)


def compute(tbl, tol):
    """DIFFERENCE = Expected - Actual, STATUS from the allowed %."""
    t = tbl.copy()
    exp = pd.to_numeric(t["EXPECTED RATE"], errors="coerce")
    act = pd.to_numeric(t["ACTUAL RATE"], errors="coerce")
    t["DIFFERENCE"] = (exp - act).round()
    pct = ((exp - act) / exp).abs()
    t["STATUS"] = [NOPRICE if pd.isna(a) else TYPE if pd.isna(e) else OK if p <= tol else CHECK
                   for e, a, p in zip(exp, act, pct)]
    return t


def to_excel(df):
    """Download in the same look as the manual sheet (yellow rows = CHECK)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Rate Check"
    thin = Side(style="thin", color="000000")
    for c, h in enumerate(COLS, 1):
        x = ws.cell(1, c, h)
        x.font = Font(name="Arial", bold=True)
        x.border = Border(top=thin, bottom=thin, left=thin, right=thin)
    for i, r in enumerate(df[COLS].itertuples(index=False), 2):
        check = r[COLS.index("STATUS")] == CHECK
        for c, v in enumerate(r, 1):
            if COLS[c - 1] == "STATUS" and isinstance(v, str):
                v = v.upper()
            x = ws.cell(i, c, None if (not isinstance(v, str) and pd.isna(v)) else v)
            x.font = Font(name="Arial", bold=(COLS[c - 1] == "ACTUAL RATE"),
                          color="FF0000" if COLS[c - 1] == "RATE CATEGORY" else "000000")
            x.alignment = Alignment(horizontal="left" if COLS[c - 1] in ("HOTEL", "CHANNEL", "ROOM TYPE", "NOTES")
                                    else "center")
            if check and COLS[c - 1] != "NOTES":
                x.fill = PatternFill("solid", fgColor="FFFF00")
    for c, w in enumerate([14, 12, 10, 16, 50, 15, 12, 11, 15, 13, 12, 14, 60], 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = w
    ws.freeze_panes = "A2"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------- page
CSS = """
<style>
/* hide Streamlit's own menu, header bar and footer */
#MainMenu, footer, header[data-testid="stHeader"], [data-testid="stToolbar"],
[data-testid="stDecoration"], .stDeployButton, [data-testid="stStatusWidget"] {display: none !important;}
.block-container {padding-top: 0 !important; padding-bottom: 3rem; max-width: 1480px;}

/* top bar */
.fx-top {display:flex; align-items:center; justify-content:space-between; margin: 0 -1rem 1.6rem;
         padding: 18px 1rem; border-bottom: 1px solid #E3DED3;}
.fx-brand {display:flex; align-items:baseline; gap:12px;}
.fx-logo {font-weight:800; font-size:26px; letter-spacing:.18em; color:#1F4D3A;}
.fx-app {font-size:15px; color:#6B746F; font-weight:500; padding-left:12px; border-left:1px solid #D8D2C4;}
.fx-meta {font-size:13px; color:#6B746F;}
.fx-meta b {color:#1D2622; font-weight:600;}

/* search card */
.st-key-search {background:#FFFFFF; border:1px solid #E3DED3 !important; border-radius:16px;
                padding: 22px 24px 18px !important; box-shadow: 0 1px 2px rgba(29,38,34,.04), 0 8px 24px rgba(29,38,34,.05);}
.st-key-search label p {font-size:12px !important; font-weight:600 !important; text-transform:uppercase;
                        letter-spacing:.06em; color:#6B746F !important;}
.st-key-go button {height:46px; font-weight:700; font-size:15px; border-radius:10px; margin-top:26px;}

/* chosen options look chosen */
button[aria-pressed="true"], [aria-checked="true"][role="radio"] {
    background:#1F4D3A !important; border-color:#1F4D3A !important; color:#FFFFFF !important;}
button[aria-pressed="true"] *, [aria-checked="true"][role="radio"] * {color:#FFFFFF !important;}
button[aria-pressed="false"], [aria-checked="false"][role="radio"] {background:#FFFFFF !important;}
.stButton button p, [data-testid="stPopover"] button p, .stDownloadButton button p {white-space:nowrap;}

/* summary tiles */
.fx-tiles {display:grid; grid-template-columns: repeat(5, minmax(0,1fr)); gap:12px; margin: 6px 0 18px;}
.fx-tile {background:#FFFFFF; border:1px solid #E3DED3; border-radius:12px; padding:14px 16px;}
.fx-tile .n {font-size:26px; font-weight:800; line-height:1.1; color:#1D2622;}
.fx-tile .l {font-size:12.5px; color:#6B746F; margin-top:4px; font-weight:500;}
.fx-tile.ok .n {color:#1E6B3A;} .fx-tile.chk .n {color:#A15C00;} .fx-tile.np .n {color:#8A8F8C;}
@media (max-width: 900px) {.fx-tiles {grid-template-columns: repeat(2, minmax(0,1fr));}}

.fx-h {display:flex; align-items:baseline; gap:12px; margin: 26px 0 4px;}
.fx-h .t {font-size:21px; font-weight:700; color:#1D2622;}
.fx-h span {color:#6B746F; font-size:14px;}

/* empty state */
.fx-empty {background:#FFFFFF; border:1px dashed #D8D2C4; border-radius:16px; padding:56px 24px;
           text-align:center; color:#6B746F; margin-top:28px;}
.fx-empty b {display:block; color:#1D2622; font-size:17px; margin-bottom:6px;}

/* table */
[data-testid="stDataFrame"] {border:1px solid #E3DED3; border-radius:12px; overflow:hidden; background:#FFFFFF;}
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)


@st.cache_resource
def job():
    """One robot run at a time, shared by every browser tab. It keeps running in the background,
    so pressing buttons / refreshing the page cannot interrupt it."""
    return {"thread": None, "error": "", "finished": 0.0}


def run_job(links, days, show, adults):
    import robot
    J = job()
    try:
        offers = robot.collect(links, [d.isoformat() for d in days], show, adults=tuple(adults))
        save_history(offers)
        build_table(offers, robot.LAST_LOG, days, links).to_csv(LAST, index=False)
        J["error"] = ""
    except BaseException as e:   # SystemExit from robot = Chrome window already open, etc.
        J["error"] = str(e).strip() or type(e).__name__
    J["finished"] = time.time()


running = bool(job()["thread"] and job()["thread"].is_alive())
last_txt = (f"Last check <b>{datetime.fromtimestamp(LAST.stat().st_mtime):%d %b %Y, %H:%M}</b>"
            if LAST.exists() else "No checks yet")
st.markdown(f"""<div class="fx-top"><div class="fx-brand"><span class="fx-logo">FOX</span>
<span class="fx-app">Rate Check</span></div><div class="fx-meta">{last_txt}</div></div>""",
            unsafe_allow_html=True)

# ---------- search bar
tomorrow = date.today() + timedelta(days=1)
with st.container(key="search"):
    c1, c2, c3, c4 = st.columns([1.25, 1.9, 1.35, 0.8], gap="medium", vertical_alignment="top")
    picked = c1.date_input("Stay dates", value=(tomorrow, tomorrow), min_value=date.today(),
                           format="DD/MM/YYYY")
    start = picked[0] if picked else tomorrow
    end = picked[1] if len(picked) > 1 else start
    dates = [start + timedelta(days=i) for i in range((end - start).days + 1)]
    sites = c2.pills("Websites", WORKING, selection_mode="multi", default=WORKING)
    adults = c3.pills("Guests", [1, 2, 3], selection_mode="multi", default=[1, 2, 3],
                      format_func=lambda n: OCC[n])
    with c4:
        go = st.button("Checking…" if running else "Check prices", type="primary", width="stretch",
                       disabled=running or not sites, key="go")
    with c4.popover("Options", width="stretch", icon=":material/tune:"):
        tol = st.slider("OK if within (%)", 0, 20, 2) / 100
        show = st.toggle("Show robot browser", value=True,
                         help="Needed when the office network asks for your login.")
adults = sorted(adults) or [2]

if "ver" not in st.session_state:
    st.session_state.ver = 0
if "tbl" not in st.session_state:
    st.session_state.tbl = pd.read_csv(LAST) if LAST.exists() and LAST.stat().st_size > 5 else None
if "seen_finish" not in st.session_state:
    st.session_state.seen_finish = job()["finished"]

if go and not running:
    links = [L for L in load_setup()["links"] if L["channel"] in sites
             and L["link"].startswith("http") and "PASTE" not in L["link"]]
    import robot
    robot.PROGRESS.update(done=0, total=0, now="starting")
    t = threading.Thread(target=run_job, args=(links, dates, show, adults), daemon=True)
    job()["thread"] = t
    t.start()
    running = True


@st.fragment(run_every=3 if running else None)
def progress_box():
    """Live progress while the robot works; reloads the page with the new table when it is done."""
    import robot
    J = job()
    alive = bool(J["thread"] and J["thread"].is_alive())
    if alive:
        P = robot.PROGRESS
        total = max(P["total"], 1)
        left = max(1, (total - P["done"]) * 20 // 60)
        st.progress(min(P["done"] / total, 1.0),
                    text=f"Checking {min(P['done'] + 1, total)} of {total} · {P['now']} · about {left} min left")
    elif J["finished"] > st.session_state.seen_finish:   # a run just finished: load its table
        st.session_state.seen_finish = J["finished"]
        st.session_state.tbl = pd.read_csv(LAST) if LAST.exists() and LAST.stat().st_size > 5 else None
        st.session_state.ver += 1
        st.rerun(scope="app")
    if J["error"] and not alive:
        st.error(J["error"])


progress_box()


def save_edits():
    """Put what the user typed into the table, then redraw so Difference / Status update."""
    ed = st.session_state.get(f"ed{st.session_state.ver}", {})
    t = clean_types(st.session_state.tbl)
    rows = st.session_state.get("view_rows", list(t.index))
    for i, changes in ed.get("edited_rows", {}).items():
        for col, val in changes.items():
            if col == "EXPECTED RATE":   # typed as text: "125", "$125", "" -> number / empty
                val = pd.to_numeric(str(val or "").replace("$", "").replace(",", "").strip() or None,
                                    errors="coerce")
            t.at[rows[int(i)], col] = val
    st.session_state.tbl = t
    t.to_csv(LAST, index=False)
    remember(t)
    st.session_state.ver += 1


def paint(df):
    """Status colours (like the manual sheet: rows to check are highlighted)."""
    colors = {CHECK: "background-color:#FDF0D5; color:#8A4B00; font-weight:600",
              OK: "background-color:#E3F1E7; color:#1E6B3A; font-weight:600",
              NOPRICE: "background-color:#F0EFEC; color:#7A7F7C"}

    def row(r):
        tint = "background-color:#FFFBF0" if r["STATUS"] == CHECK else ""
        return [colors.get(r["STATUS"], "") if c == "STATUS" else
                ("font-weight:700" if c == "ACTUAL RATE" else tint) for c in r.index]
    return df.style.apply(row, axis=1)


tbl = st.session_state.tbl
if tbl is None or tbl.empty:
    st.markdown("""<div class="fx-empty"><b>No results yet</b>Choose the stay dates and press Check prices.</div>""",
                unsafe_allow_html=True)
    st.stop()

tbl = st.session_state.tbl = clean_types(tbl)
view = compute(tbl, tol)
k = view["STATUS"].value_counts()
stay = sorted(set(view["STAY DATE"]), key=lambda d: datetime.strptime(d, "%d/%m/%Y"))
stay_txt = stay[0] if len(stay) == 1 else f"{stay[0]} – {stay[-1]}"

st.markdown(f"""<div class="fx-h"><div class="t">Rates</div><span>{stay_txt} · {view['HOTEL'].nunique()} hotels ·
{view['CHANNEL'].nunique()} websites</span></div>""", unsafe_allow_html=True)

st.markdown(f"""<div class="fx-tiles">
<div class="fx-tile"><div class="n">{int((view['STATUS'] != NOPRICE).sum())}</div><div class="l">Rates found</div></div>
<div class="fx-tile ok"><div class="n">{k.get(OK, 0)}</div><div class="l">Match expected</div></div>
<div class="fx-tile chk"><div class="n">{k.get(CHECK, 0)}</div><div class="l">Need checking</div></div>
<div class="fx-tile"><div class="n">{k.get(TYPE, 0)}</div><div class="l">No expected rate yet</div></div>
<div class="fx-tile np"><div class="n">{k.get(NOPRICE, 0)}</div><div class="l">No price found</div></div>
</div>""", unsafe_allow_html=True)

f1, f2, f3, f4 = st.columns([1.1, 1.7, 2.3, 0.9], vertical_alignment="center")
hotel_f = f1.segmented_control("Hotel", ["All"] + sorted(view["HOTEL"].unique()), default="All",
                               label_visibility="collapsed")
site_f = f2.segmented_control("Website", ["All"] + sorted(view["CHANNEL"].unique()), default="All",
                              label_visibility="collapsed")
stat_f = f3.segmented_control("Status", ["All", "Need checking", "No expected rate"], default="All",
                              label_visibility="collapsed")
show_rows = view
if hotel_f and hotel_f != "All":
    show_rows = show_rows[show_rows["HOTEL"] == hotel_f]
if site_f and site_f != "All":
    show_rows = show_rows[show_rows["CHANNEL"] == site_f]
if stat_f == "Need checking":
    show_rows = show_rows[show_rows["STATUS"] == CHECK]
elif stat_f == "No expected rate":
    show_rows = show_rows[show_rows["STATUS"] == TYPE]

# room type: type to search, pick one or more (list follows the hotel / website chosen above)
r1, r2 = st.columns([3.2, 2.8], vertical_alignment="center")
# rooms already chosen stay in the list, so changing hotel / website never wipes the choice
room_opts = [r for r in dict.fromkeys(list(st.session_state.get("room_f") or []) + list(show_rows["ROOM TYPE"])) if r]
room_f = r1.multiselect("Room type", room_opts, placeholder="Search room type…  (e.g. twin, suite)",
                        label_visibility="collapsed", key="room_f")
guest_f = r2.segmented_control("Guests", ["All", "Single", "Double", "Triple"], default="All",
                               label_visibility="collapsed", key="guest_f")
if room_f:
    show_rows = show_rows[show_rows["ROOM TYPE"].isin(room_f)]
if guest_f and guest_f != "All":
    show_rows = show_rows[show_rows["OCCUPANCY"] == guest_f]
st.session_state.view_rows = list(show_rows.index)
f4.download_button("Download Excel", to_excel(view), width="stretch", icon=":material/download:",
                   file_name=f"Fox_Rate_Check_{datetime.now():%Y-%m-%d_%H%M}.xlsx")

shown = show_rows.drop(columns=["DATE CHECKED"]).copy()
shown["MEAL PLAN"] = shown["MEAL PLAN"].map(lambda m: MEAL_NAME.get(m, m))
shown["EXPECTED RATE"] = shown["EXPECTED RATE"].map(lambda v: "" if pd.isna(v) else f"{v:,.0f}")
shown["ACTUAL RATE"] = shown["ACTUAL RATE"].map(lambda v: "" if pd.isna(v) else f"${v:,.0f}")
shown["DIFFERENCE"] = shown["DIFFERENCE"].map(lambda v: "" if pd.isna(v) else ("0" if round(v) == 0 else f"{v:+,.0f}"))
if len(stay) == 1:
    shown = shown.drop(columns=["STAY DATE"])

st.data_editor(
    paint(shown), key=f"ed{st.session_state.ver}", on_change=save_edits, hide_index=True, width="stretch",
    height=min(720, 38 + 35 * max(len(shown), 1)),
    column_order=[c for c in ("STAY DATE", "HOTEL", "CHANNEL", "ROOM TYPE", "OCCUPANCY", "MEAL PLAN", "RATE CATEGORY",
                              "EXPECTED RATE", "ACTUAL RATE", "DIFFERENCE", "STATUS", "NOTES") if c in shown.columns],
    disabled=[c for c in shown.columns if c not in ("EXPECTED RATE", "RATE CATEGORY")],
    column_config={
        "STAY DATE": st.column_config.TextColumn("Date", width="small"),
        "HOTEL": st.column_config.TextColumn("Hotel", width="small"),
        "CHANNEL": st.column_config.TextColumn("Website", width="small"),
        "ROOM TYPE": st.column_config.TextColumn("Room", width="large"),
        "OCCUPANCY": st.column_config.TextColumn("Guests", width="small"),
        "MEAL PLAN": st.column_config.TextColumn(
            "Meal plan", help="Room only (RO) · Bed & breakfast (BB) · Half board (HB): breakfast + dinner · "
                              "Full board (FB): breakfast, lunch + dinner"),
        "RATE CATEGORY": st.column_config.TextColumn("Category ✎", width=110, help="e.g. PEAK"),
        "EXPECTED RATE": st.column_config.TextColumn("Expected ✎", width=110, validate=r"^\s*\$?\s*\d*[.,]?\d*\s*$",
                                                       help="The rate Fox agreed. Remembered for next time."),
        "ACTUAL RATE": st.column_config.TextColumn("Actual", width=80,
                                                     help="Per night on the website"),
        "DIFFERENCE": st.column_config.TextColumn("Difference", width=95,
                                                    help="Expected − Actual"),
        "STATUS": st.column_config.TextColumn("Status", width="small"),
        "NOTES": st.column_config.TextColumn("Details", width="large"),
    })
