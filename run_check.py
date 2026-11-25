"""
Fox Resort - Daily Rate Check
=============================
  1. Reads YOUR expected rates     -> input/Fox_Rate_Setup.xlsx
  2. Robot reads the ACTUAL rates  -> robot.py (5 websites)
  3. Compares and saves the report -> output/Fox_Rate_Check_<date>.xlsx
  4. Emails only the wrong prices  (Outlook, if an email is set)

Run:        python run_check.py
Test only:  python run_check.py --test     (no websites, uses sample prices)
"""

import re
import sys
from datetime import date, datetime, timedelta
from pathlib import Path

import openpyxl
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
SETUP = HERE / "input" / "Fox_Rate_Setup.xlsx"
if not SETUP.exists() and SETUP.with_name("Fox_Rate_Setup.template.xlsx").exists():
    # fresh copy from GitHub: start from the template (links + settings, no expected rates)
    import shutil
    shutil.copy(SETUP.with_name("Fox_Rate_Setup.template.xlsx"), SETUP)
OUT = HERE / "output"
OUT.mkdir(exist_ok=True)


# ---------------------------------------------------------------- 1. read setup file
def to_date(v):
    return v.date() if isinstance(v, datetime) else datetime.strptime(str(v)[:10], "%Y-%m-%d").date()


def load_setup():
    wb = openpyxl.load_workbook(SETUP, data_only=True)
    s = {r[0]: r[1] for r in wb["Settings"].iter_rows(min_row=2, values_only=True) if r[0]}

    days = [x.strip() for x in str(s.get("Stay dates to check") or "").split(",") if x.strip()]
    stay = {to_date(d) for d in days}
    for i in range(int(s.get("Also check next N days") or 0)):
        stay.add(date.today() + timedelta(days=i))

    expected = []
    for r in wb["Expected Rates"].iter_rows(min_row=2, values_only=True):
        if not r[0] or r[7] is None:
            continue
        expected.append(dict(hotel=r[0], channel=r[1], room=r[2], room_on_site=r[3] or "",
                             meal_plan=r[4], start=to_date(r[5]), end=to_date(r[6]),
                             rate=float(r[7]), incl_tax=str(r[8]).upper().startswith("Y"),
                             category=(r[9] if len(r) > 9 else None) or ""))

    links = [dict(hotel=r[0], channel=r[1], link=str(r[2] or ""), date_format=r[3] or "YYYY-MM-DD")
             for r in wb["Website Links"].iter_rows(min_row=2, values_only=True) if r[0] and r[1]]
    return dict(stay_dates=sorted(stay), expected=expected, links=links,
                tolerance=float(s.get("OK if difference within (%)") or 2) / 100,
                email=s.get("Send email to") or "",
                show=str(s.get("Show browser while running (Y/N)") or "Y").upper().startswith("Y"))


# ---------------------------------------------------------------- 2. match expected vs actual
def clean(t):
    return re.sub(r"[^a-z0-9]", "", (t or "").lower())


def words(t):
    """Main words of a room name: 'Superior Room with Mountain Glimpse Views' -> {superior, mountain, glimpse}"""
    skip = {"room", "rooms", "with", "and", "the", "a", "of", "view", "views", "&"}
    return {w.rstrip("s") for w in re.findall(r"[a-z]+", (t or "").lower()) if w not in skip}


def match(cfg, offers):
    rows = []
    for d in cfg["stay_dates"]:
        ds = d.isoformat()
        for e in cfg["expected"]:
            if not (e["start"] <= d <= e["end"]):
                continue
            same = [o for o in offers if o["hotel"] == e["hotel"] and o["channel"] == e["channel"]
                    and o["stay_date"] == ds and o["meal_plan"] == e["meal_plan"]
                    and o.get("guests") in (None, 2)]
            if any(not o.get("deal") for o in same):   # skip new-account discounts (Trip.com First Booking Deal)
                same = [o for o in same if not o.get("deal")]
            if any(o.get("refund") == "Refundable" for o in same):   # compare the normal (refundable) rate
                same = [o for o in same if o.get("refund") != "Non-refundable"]
            if e["room_on_site"]:
                exact = [o for o in same if clean(e["room_on_site"]) in clean(o["room"])
                         or clean(o["room"]) in clean(e["room_on_site"])]
                # websites word the same room differently ("Superior Room with Mountain Glimpse Views"
                # vs "Superior Mountain Glimpse Room"): accept if all main words of the site name match
                same = exact or [o for o in same if words(o["room"]) and words(o["room"]) <= words(e["room_on_site"])]
            note = "" if e["room_on_site"] else "Room name not set: cheapest room used | "
            if not same:
                actual, note = None, note + "Not found on website (sold out, or site not set up yet)"
            else:
                best = min(same, key=lambda o: o["price"] or 1e9)  # cheapest = what guest sees first
                actual = best["price"]
                if e["incl_tax"] and best.get("tax"):
                    actual += best["tax"]
                note += f"Site room: {best['room']}" + (f" | tax {best['tax']:.0f}" if best.get("tax") else "")
            rows.append(dict(e, stay_date=ds, actual=actual, note=note))
    return rows


# ---------------------------------------------------------------- 3. Excel report
def build_excel(rows, cfg, path, offers=None):
    F, thin = "Arial", Side(style="thin", color="D0D0D0")
    wb = Workbook()
    ws = wb.active
    ws.title = "Rate Check"
    ws["A1"] = "Fox Resort - Daily Rate Check"
    ws["A1"].font = Font(name=F, size=14, bold=True)
    ws["A2"] = f"Checked on {datetime.now():%d %b %Y %H:%M}"
    ws["A2"].font = Font(name=F, size=10, color="666666")
    ws["A3"], ws["B3"] = "OK if within ±", cfg["tolerance"]
    ws["B3"].number_format = "0%"
    ws["B3"].font = Font(name=F, color="0000FF", bold=True)
    ws["B3"].fill = PatternFill("solid", fgColor="FFFF00")
    for c in ("A3",):
        ws[c].font = Font(name=F, size=10)

    head = ["Stay date", "Hotel", "Channel", "Room", "Meal plan", "Expected rate\n(you entered)",
            "Actual rate\n(robot read)", "Difference\n(Expected − Actual)", "Difference %", "Status", "Note"]
    hr = 5
    for c, h in enumerate(head, 1):
        x = ws.cell(hr, c, h)
        x.font = Font(name=F, bold=True, color="FFFFFF")
        x.fill = PatternFill("solid", fgColor="1F3864")
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[hr].height = 32

    for i, r in enumerate(rows, hr + 1):
        vals = [r["stay_date"], r["hotel"], r["channel"], r["room"], r["meal_plan"], r["rate"], r["actual"],
                f'=IF(G{i}="","",F{i}-G{i})', f'=IF(G{i}="","",(F{i}-G{i})/F{i})',
                f'=IF(G{i}="","NO PRICE",IF(ABS(I{i})<=$B$3,"OK",IF(I{i}<0,"TOO HIGH","TOO LOW")))',
                r["note"]]
        for c, v in enumerate(vals, 1):
            x = ws.cell(i, c, v)
            x.font = Font(name=F, size=10, bold=(c == 10))
            x.border = Border(bottom=thin)
        for c in (6, 7, 8):
            ws.cell(i, c).number_format = '#,##0;(#,##0);-'
        ws.cell(i, 9).number_format = '0%;-0%;0%'
        ws.cell(i, 10).alignment = Alignment(horizontal="center")
    last = max(hr + len(rows), hr + 1)
    for st, col in {"OK": "C6EFCE", "TOO HIGH": "FFC7CE", "TOO LOW": "FFEB9C", "NO PRICE": "EDEDED"}.items():
        ws.conditional_formatting.add(f"J{hr+1}:J{last}", FormulaRule(
            formula=[f'$J{hr+1}="{st}"'], fill=PatternFill("solid", fgColor=col)))
    for c, w in enumerate([12, 10, 16, 40, 10, 14, 14, 12, 12, 12, 50], 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = f"A{hr+1}"
    ws.auto_filter.ref = f"A{hr}:K{last}"

    s = wb.create_sheet("Summary")
    s["A1"] = "Summary by website"
    s["A1"].font = Font(name=F, size=14, bold=True)
    cols = ["Channel", "OK", "TOO HIGH", "TOO LOW", "NO PRICE", "Total"]
    for c, h in enumerate(cols, 1):
        x = s.cell(3, c, h)
        x.font = Font(name=F, bold=True, color="FFFFFF")
        x.fill = PatternFill("solid", fgColor="1F3864")
    chans = ["Fox website", "Booking.com", "Makemytrip.com", "Trip.com", "Expedia.com"]
    rc, sc = f"'Rate Check'!$C${hr+1}:$C${last}", f"'Rate Check'!$J${hr+1}:$J${last}"
    for i, ch in enumerate(chans, 4):
        s.cell(i, 1, ch).font = Font(name=F)
        for c, lab in enumerate(cols[1:5], 2):
            s.cell(i, c, f'=COUNTIFS({rc},$A{i},{sc},"{lab}")').font = Font(name=F)
        s.cell(i, 6, f"=SUM(B{i}:E{i})").font = Font(name=F, bold=True)
    t = 4 + len(chans)
    s.cell(t, 1, "Total").font = Font(name=F, bold=True)
    for c in range(2, 7):
        L = get_column_letter(c)
        s.cell(t, c, f"=SUM({L}4:{L}{t-1})").font = Font(name=F, bold=True)
    s.column_dimensions["A"].width = 18

    if offers:
        add_actual_sheet(wb, offers)
    wb.save(path)


def daily_actual(offers):
    """Cheapest price per stay date + hotel + website + room + meal plan (2 guests, refundable first).
    This is the ACTUAL rate a guest sees each day, even when no expected rate is typed in."""
    best = {}
    for o in offers:
        if o.get("price") is None or o.get("guests") not in (None, 2):
            continue
        k = (o["stay_date"], o["hotel"], o["channel"], o["room"], o["meal_plan"])
        rank = (bool(o.get("deal")), o.get("refund") == "Non-refundable", o["price"])
        if k not in best or rank < best[k][0]:
            best[k] = (rank, o)
    return [o for _, (_, o) in sorted(best.items())]


def add_actual_sheet(wb, offers):
    F = "Arial"
    ws = wb.create_sheet("Actual rates by day", 1)
    ws["A1"] = "Actual rates found on the websites (cheapest per room + meal plan, 2 guests)"
    ws["A1"].font = Font(name=F, size=14, bold=True)
    head = ["Stay date", "Hotel", "Channel", "Room (website name)", "Meal plan", "Price", "Tax", "Price + tax",
            "Cancellation", "Note"]
    for c, h in enumerate(head, 1):
        x = ws.cell(3, c, h)
        x.font = Font(name=F, bold=True, color="FFFFFF")
        x.fill = PatternFill("solid", fgColor="1F3864")
    for i, o in enumerate(daily_actual(offers), 4):
        tax = o.get("tax")
        vals = [o["stay_date"], o["hotel"], o["channel"], o["room"], o["meal_plan"], o["price"], tax,
                f"=F{i}+N(G{i})", o.get("refund") or "", o.get("deal") or ""]
        for c, v in enumerate(vals, 1):
            ws.cell(i, c, v).font = Font(name=F, size=10)
        for c in (6, 7, 8):
            ws.cell(i, c).number_format = '#,##0;(#,##0);-'
    for c, w in enumerate([12, 10, 16, 50, 10, 10, 10, 12, 16, 36], 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:J{max(4, 3 + len(daily_actual(offers)))}"


HISTORY = OUT / "price_history.csv"


def save_history(offers):
    """Add today's actual prices to output/price_history.csv (one file, grows every day)."""
    import csv
    new = not HISTORY.exists()
    checked = datetime.now().strftime("%Y-%m-%d %H:%M")
    with HISTORY.open("a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["Checked on", "Stay date", "Hotel", "Channel", "Room", "Meal plan", "Price", "Tax",
                        "Cancellation", "Note"])
        for o in daily_actual(offers):
            w.writerow([checked, o["stay_date"], o["hotel"], o["channel"], o["room"], o["meal_plan"],
                        o["price"], o.get("tax") or "", o.get("refund") or "", o.get("deal") or ""])


# ---------------------------------------------------------------- 4. email
def email_text(rows, tol):
    bad = sorted([r for r in rows if r["actual"] is not None
                  and abs(r["actual"] - r["rate"]) / r["rate"] > tol],
                 key=lambda r: -abs(r["actual"] - r["rate"]) / r["rate"])
    miss = sum(r["actual"] is None for r in rows)
    out = [f"Fox Resort rate check - {date.today():%d %b %Y}",
           f"{len(rows)} checks | {len(rows)-miss-len(bad)} OK | {len(bad)} wrong | {miss} no price", "",
           "Wrong prices (biggest first):"]
    for r in bad:
        p = (r["actual"] - r["rate"]) / r["rate"]
        out.append(f"  {'TOO HIGH' if p > 0 else 'TOO LOW '} {p:+.0%}  {r['stay_date']} | {r['hotel']} | "
                   f"{r['channel']} | {r['room']} | {r['meal_plan']} -> expected {r['rate']:.0f}, site {r['actual']:.0f}")
    return "\n".join(out)


def send_outlook(to, subject, body, attachment):
    try:
        import win32com.client  # pip install pywin32 (works with the Outlook on your laptop)
        m = win32com.client.Dispatch("Outlook.Application").CreateItem(0)
        m.To, m.Subject, m.Body = to, subject, body
        m.Attachments.Add(str(attachment.resolve()))
        m.Send()
        print(f"Email sent to {to}")
    except Exception as e:
        print(f"Email not sent ({e}). Report is saved in the output folder.")


# ---------------------------------------------------------------- run
if __name__ == "__main__":
    cfg = load_setup()
    print(f"Expected rates loaded: {len(cfg['expected'])} rows | stay dates: "
          f"{', '.join(d.isoformat() for d in cfg['stay_dates'])}")

    if "--test" in sys.argv:
        from test_prices import SAMPLE_OFFERS as offers
        print("TEST MODE: using sample prices, websites not opened")
    else:
        from robot import collect
        print("Robot is reading the websites...")
        offers = collect(cfg["links"], [d.isoformat() for d in cfg["stay_dates"]], cfg["show"])

    rows = match(cfg, offers)
    path = OUT / f"Fox_Rate_Check_{date.today():%Y-%m-%d}.xlsx"
    build_excel(rows, cfg, path, offers)
    if "--test" not in sys.argv:
        save_history(offers)
        print(f"Actual prices added to {HISTORY}")
    msg = email_text(rows, cfg["tolerance"])
    print("\n" + msg + f"\n\nSaved: {path}")
    if cfg["email"]:
        send_outlook(cfg["email"], f"Fox rate check {date.today():%d %b}", msg, path)
