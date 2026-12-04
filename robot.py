"""
ROBOT - reads the ACTUAL price a guest sees on each website.

It opens a real Chrome browser, goes to the Fox page for the stay date,
reads every room + meal plan + price, and returns them as a list.

Every page is also saved in the debug/ folder (screenshot + page text),
so if a website changes its design you can see what the robot saw.

The browser keeps its own profile in browser_profile/ (cookies, sign-ins).
Expedia and Trip.com block "new" browsers, so do this ONCE:
    double-click login.bat  ->  sign in to Trip.com, pass Expedia's
    "Show us your human side" check, then close the window.
If a check appears again during a run, the robot waits (up to 3 minutes)
for you to solve it in the open window, then carries on.

Website readers:
  Booking.com   -> read_booking()   tested
  Expedia.com   -> read_expedia()   needs the one-time login first
  Trip.com      -> read_trip()      needs the one-time login first
  Others        -> read_generic()   "learning mode": saves the page only.
"""

import csv
import re
import sys
import time
from datetime import datetime, timedelta
from pathlib import Path

from playwright.sync_api import sync_playwright

HERE = Path(__file__).parent
DEBUG = HERE / "debug"
DEBUG.mkdir(exist_ok=True)
PROFILE = HERE / "browser_profile"
LOG = HERE / "output" / "robot_log.csv"
WAIT_FOR_HUMAN = 180  # seconds the robot waits for you to solve a check


# ---------------------------------------------------------------- helpers
def money(text):
    """'US$1,234.50' -> 1234.5   (None if no number)"""
    if not text:
        return None
    m = re.search(r"(\d[\d,]*\.?\d*)", text.replace("\xa0", " "))
    return float(m.group(1).replace(",", "")) if m else None


def all_money(text):
    """Every '$123' / 'US$1,234.50' in a text, in order."""
    return [float(x.replace(",", "")) for x in re.findall(r"\$\s?(\d[\d,]*\.?\d*)", (text or "").replace("\xa0", " "))]


def meal_plan(text):
    """Turn the website's words into RO / BB / HB / FB.
    'Breakfast US$10' = breakfast costs extra -> RO (room only), not BB."""
    t = (text or "").lower()
    if "all inclusive" in t or "all-inclusive" in t or "full board" in t or "all meals" in t:
        return "FB"
    if "half board" in t or "breakfast & dinner" in t or "breakfast and dinner" in t:
        return "HB"
    if "no breakfast" in t or "breakfast not included" in t:
        return "RO"
    if re.search(r"breakfast (is )?included|free breakfast|breakfast for \d|\d (great )?breakfasts?\b|"
                 r"includes breakfast|breakfast buffet included|daily breakfast", t):
        return "BB"
    return "RO"


def refund_type(text):
    t = (text or "").lower()
    return "Non-refundable" if "non-refundable" in t or "nonrefundable" in t else "Refundable"


def fill_dates(link, stay_date, fmt):
    """Put check-in / check-out dates into the link."""
    d = datetime.strptime(stay_date, "%Y-%m-%d")
    out = d + timedelta(days=1)
    py = {"YYYY-MM-DD": "%Y-%m-%d", "MMDDYYYY": "%m%d%Y", "DD/MM/YYYY": "%d/%m/%Y"}[fmt]
    return link.replace("{checkin}", d.strftime(py)).replace("{checkout}", out.strftime(py))


def save_debug(page, hotel, channel, stay_date):
    name = f"{stay_date}_{hotel}_{channel}".replace(" ", "_").replace(".", "")
    try:
        page.screenshot(path=str(DEBUG / f"{name}.png"), full_page=True)
        (DEBUG / f"{name}.txt").write_text(page.inner_text("body"), encoding="utf-8")
        (DEBUG / f"{name}.html").write_text(page.content(), encoding="utf-8")
    except Exception as e:
        print(f"(debug not saved: {e})", end=" ")


def scroll_down(page, steps=8):
    """Room lists load while you scroll."""
    for _ in range(steps):
        page.mouse.wheel(0, 1200)
        time.sleep(0.8)


def text_of(el, sel):
    x = el.query_selector(sel)
    return x.inner_text().strip() if x else ""


# ---------------------------------------------------------------- blocked pages
def block_reason(page):
    """Return why the page is not the hotel page, or '' if it looks fine."""
    url = page.url.lower()
    try:
        body = page.inner_text("body")[:3000].lower()
    except Exception:
        body = ""
    if "firewall authentication" in body or "fortigate" in body or "fgtauth" in url:
        return "office network login page (type your PC login in the robot's window)"
    if "show us your human side" in body or "are you a robot" in body or "captcha" in url:
        return "bot check (solve it in the browser)"
    if "/account/signin" in url or "/login" in url or ("trip.com" in url and "continue with google" in body):
        return "sign-in page (run login.bat once)"
    if "/404" in url or "page not found" in body:
        return "page not found (run login.bat once; if it stays, check the link)"
    if "trip.com" in url and "hotel" not in url:
        return "sent to home page (run login.bat once, or check the link)"
    return ""


def wait_for_human(page, show_browser):
    """If a check is showing and the window is visible, give the person time to solve it."""
    why = block_reason(page)
    if not why or not show_browser or why.startswith("page not found"):
        return why
    print(f"\n    >>> {why}. Waiting up to {WAIT_FOR_HUMAN // 60} min for you in the browser window...",
          end=" ", flush=True)
    end = time.time() + WAIT_FOR_HUMAN
    while time.time() < end:
        time.sleep(3)
        if not block_reason(page):
            time.sleep(5)
            return ""
        if block_reason(page).startswith("sent to home page"):
            return block_reason(page)  # signed in but dropped on home page: collect() reloads the link
    return block_reason(page)


# ---------------------------------------------------------------- Booking.com
def read_booking(page):
    """
    Booking.com room table (checked live on the Fox Jaffna page, 13 Nov 2026).
    One table row = one offer. The room name is only on the first row of each room,
    so it is carried down. Each row has: guests, price, tax, meal + cancellation text.
    """
    offers = []
    try:
        page.wait_for_selector("table.hprt-table", timeout=20000)
    except Exception:
        return offers
    room = None
    for row in page.query_selector_all("table.hprt-table tbody tr"):
        name_el = row.query_selector(".hprt-roomtype-icon-link, .hprt-roomtype-link")
        if name_el:
            room = name_el.inner_text().strip()
        price_el = row.query_selector(".bui-price-display__value, .prco-valign-middle-helper")
        if not (room and price_el):
            continue
        # number of guests this price is for. Booking.com writes it as text (Dec 2026):
        # "Max. people: 2" or "Sleeps: 1 - 1 guests"; older pages had a number in the occupancy cell
        row_txt = row.inner_text()
        guests = (re.search(r"Max\.?\s*people:\s*(\d+)", row_txt, re.I)
                  or re.search(r"Sleeps:\s*\d+\s*-\s*(\d+)", row_txt, re.I)
                  or re.search(r"Sleeps:\s*(\d+)", row_txt, re.I))
        if not guests:
            occ_el = row.query_selector(".hprt-table-cell-occupancy")
            guests = re.search(r"(\d+)", occ_el.inner_text()) if occ_el else None
        tax_el = row.query_selector(".prd-taxes-and-fees-under-price")
        cond_el = row.query_selector(".hprt-table-cell-conditions")
        cond = cond_el.inner_text() if cond_el else ""
        extras = [l.strip() for l in cond.split("\n") if l.strip().lower().startswith("includes")
                  and "breakfast" not in l.lower()]
        offers.append({
            "room": room,
            "guests": int(guests.group(1)) if guests else None,
            "meal_plan": meal_plan(cond),
            "refund": refund_type(cond),
            "price": money(price_el.inner_text()),
            "tax": money(tax_el.inner_text()) if tax_el else None,
            "extras": "; ".join(extras),
        })
    return offers


# ---------------------------------------------------------------- Expedia.com
def read_expedia(page):
    """
    Expedia room cards. Each card = one room. The price shown is per night, before tax
    ('$123 nightly'); '$150 total' includes taxes. Breakfast is often an 'extra' option
    inside the card ('Breakfast for 2  +$20'), so that becomes a BB offer = room + extra.
    """
    offers = []
    cards_sel = ('[data-stid^="property-offer-"], [data-stid="section-room-list"] > div > div, '
                 'div[data-stid*="room-card"], [data-test-id="room-card"]')
    try:
        page.wait_for_selector('[data-stid="section-room-list"], [data-stid^="property-offer-"]', timeout=25000)
    except Exception:
        pass
    scroll_down(page)
    seen = set()
    for card in page.query_selector_all(cards_sel):
        txt = card.inner_text()
        if "$" not in txt or txt in seen:
            continue
        seen.add(txt)
        room = text_of(card, "h3") or text_of(card, "h2") or txt.strip().split("\n")[0]
        lines = [l.strip() for l in txt.split("\n") if l.strip()]
        nightly = next((money(l) for l in lines if "$" in l and "nightly" in l.lower()), None)
        total = next((money(l) for l in lines if "$" in l and "total" in l.lower()), None)
        if nightly is None:  # no 'nightly' label: take the biggest-font price block
            nightly = money(text_of(card, '[data-test-id="price-summary"] .uitk-type-500, '
                                          '[data-test-id="price-summary"]'))
        if nightly is None:
            continue
        tax = round(total - nightly, 2) if total and total > nightly else None
        base_plan = meal_plan(txt.split("Extras")[0] if "Extras" in txt else txt)
        refund = refund_type(txt)
        offers.append(dict(room=room, guests=None, meal_plan=base_plan, refund=refund, price=nightly, tax=tax))
        # extra options: 'Breakfast for 2' / '+ $20'
        for i, l in enumerate(lines):
            if "breakfast" in l.lower() and base_plan == "RO":
                near = " ".join(lines[i:i + 2])
                extra = re.search(r"\+\s?\$\s?(\d[\d,]*\.?\d*)", near)
                if extra:
                    offers.append(dict(room=room, guests=None, meal_plan="BB", refund=refund,
                                       price=nightly + float(extra.group(1).replace(",", "")), tax=None))
                    break
    return offers


# ---------------------------------------------------------------- Trip.com
BED = re.compile(r"^\d+\s+(king|queen|double|single|twin|bunk|sofa|large|extra)", re.I)
PRICE_LINE = re.compile(r"^(US)?\$\s?\d[\d,]*\.?\d*$")


def parse_trip_text(text):
    """
    Trip.com page text (checked live on Fox Kandy, 16 Nov 2026). Each room looks like:
        <room name> / 1 king bed / ...amenities... / Room Details
        then offers, each ending with 'Reserve':
        <meal text> / <cancellation> / Prepay online / 2 adults / [56% off / First Booking Deal]
        $93 / [$240 = old crossed-out price] / Total (incl. taxes & fees): $114 / Reserve
    The site's HTML class names are scrambled codes that change, so the text is read instead.
    """
    lines = [l.strip() for l in text.split("\n") if l.strip()]
    start = next((i for i, l in enumerate(lines) if l.lower() == "choose your room"), 0)
    details = [i for i, l in enumerate(lines) if l == "Room Details" and i > start]
    offers = []
    for n, d in enumerate(details):
        # room name = line just before the bed line, looking back from 'Room Details'
        room = None
        for j in range(d - 1, max(start, d - 20), -1):
            if BED.match(lines[j]):
                room = lines[j - 1]
                break
        if not room:
            continue
        # offers run from here to the next room's name
        end = details[n + 1] - 12 if n + 1 < len(details) else len(lines)
        if n + 1 < len(details):
            for j in range(details[n + 1] - 1, d, -1):
                if BED.match(lines[j]):
                    end = j - 1
                    break
        chunk = []
        for l in lines[d + 1:end]:
            if l == "Reserve":
                o = _trip_offer(room, chunk)
                if o:
                    offers.append(o)
                chunk = []
            else:
                chunk.append(l)
    return offers


def _trip_offer(room, chunk):
    prices = [money(l) for l in chunk if PRICE_LINE.match(l)]
    if not prices:
        return None
    txt = "\n".join(chunk)
    total = re.search(r"total \(incl\. taxes & fees\):\s*(US)?\$\s?(\d[\d,]*\.?\d*)", txt, re.I)
    total = float(total.group(2).replace(",", "")) if total else None
    guests = re.search(r"(\d+)\s+adults?", txt, re.I)
    price = prices[0]
    deal = "First Booking Deal (new-account discount)" if "first booking" in txt.lower() else ""
    return dict(room=room, guests=int(guests.group(1)) if guests else None,
                meal_plan=meal_plan(txt), refund=refund_type(txt), price=price,
                tax=round(total - price, 2) if total and total > price else None,
                pay="Pay at hotel" if "pay at hotel" in txt.lower() else "Prepay",
                deal=deal,
                extras="; ".join(["Pay at hotel" if "pay at hotel" in txt.lower() else "Prepay online"]
                                 + (["Includes gift(s)"] if "includes gift" in txt.lower() else [])))


def read_trip(page):
    try:
        page.wait_for_selector("text=Room Details", timeout=25000)
    except Exception:
        pass
    scroll_down(page, 12)
    return parse_trip_text(page.inner_text("body"))


# ---------------------------------------------------------------- Fox website (SwiftBook booking engine)
USD_LINE = re.compile(r"^USD\s*\d[\d,]*\.?\d*$")


def swift_meal(plan_text):
    """SwiftBook rate plan words -> RO / BB / HB / FB."""
    t = plan_text.lower()
    if "full board" in t or "lunch and dinner" in t or "lunch & dinner" in t or "all inclusive" in t:
        return "FB"
    if "half board" in t or "dinner" in t:
        return "HB"
    if "breakfast" in t:
        return "BB"
    return "RO"


def parse_swift_text(text):
    """
    SwiftBook page text (checked live on Fox Kandy + Fox Jaffna, 23 Nov 2026). Each room:
        Previous / Next (photo arrows) / <room name> / <description>
        then offers, each ending with 'Book':
        <rate plan> More Info / [meal: Breakfast | Half board/... | Full board] / [promotion] / [Save USD 27]
        2 (adults) / Room / [0..10 room counter] / USD 190 (old price) / USD 163 / Rate for 1 Night / Tax Inclusive
    """
    lines = [l.strip() for l in text.split("\n") if l.strip()]
    offers, room, chunk = [], None, []
    for i, l in enumerate(lines):
        if l == "Next" and i + 1 < len(lines) and "More Info" not in lines[i + 1]:
            room = re.sub(r"^.*?\bBAR\s*-\s*", "", lines[i + 1])   # 'Web special BAR - Master Suite…' -> 'Master Suite…'
            room = re.sub(r"\s+-\s+[A-Z0-9]{3,}$", "", room)       # '… Balcony - BENUR' (room code) -> '… Balcony'
            chunk = []
            continue
        if room is None:
            continue
        if l == "Book":
            o = _swift_offer(room, chunk)
            if o:
                offers.append(o)
            chunk = []
        elif l in ("View All", "Previous") or l.startswith("Last ") and "Room" in l:
            chunk = [] if l != "View All" else chunk
        else:
            chunk.append(l)
    return offers


def _swift_offer(room, chunk):
    first_usd = next((i for i, l in enumerate(chunk) if USD_LINE.match(l)), len(chunk))
    # last 'More Info' before the price = the rate plan (the room description above it also ends in 'More Info')
    plan_i = next((i for i in range(first_usd - 1, -1, -1) if "More Info" in chunk[i]), None)
    usd = [money(l) for l in chunk if USD_LINE.match(l)]
    if plan_i is None or not usd:
        return None
    plan = chunk[plan_i].replace("More Info", "").strip()
    after = chunk[plan_i + 1:]
    meal_line = after[0] if after and re.search(r"breakfast|board|plan|meal", after[0], re.I) else ""
    promo = next((l for l in after if re.search(r"off|deal|offer|discount|promo", l, re.I)
                  and not l.startswith("Save")), "")
    guests = next((int(l) for i, l in enumerate(after[:-1]) if re.fullmatch(r"\d+", l) and after[i + 1] == "Room"),
                  None)
    if room in (plan, meal_line):
        return None
    extras = [plan, "Tax inclusive"] + ([promo] if promo else []) + \
             ([f"was USD {usd[0]:.0f}"] if len(usd) > 1 else [])
    return dict(room=room, guests=guests, meal_plan=swift_meal(plan + " " + meal_line), refund="",
                price=usd[-1], tax=None, extras="; ".join(extras), deal="")


def read_fox_be(page):
    try:
        page.get_by_text("Accept", exact=True).click(timeout=3000)   # cookie banner (first visit only)
    except Exception:
        pass
    try:
        page.wait_for_selector("text=Rate for 1 Night", timeout=25000)
    except Exception:
        pass
    scroll_down(page, 6)
    for _ in range(10):   # open every 'View All' so hidden rate plans are listed too
        btns = [b for b in page.get_by_text("View All", exact=True).all() if b.is_visible()]
        if not btns:
            break
        try:
            btns[0].click(timeout=3000)
            time.sleep(1.5)
        except Exception:
            break
    return parse_swift_text(page.inner_text("body"))


# ---------------------------------------------------------------- other sites
def read_generic(page):
    """Learning mode: page is saved to debug/, no prices read yet."""
    time.sleep(8)  # let the page finish loading before saving
    return []


READERS = {
    "Booking.com": read_booking,
    "Expedia.com": read_expedia,
    "Trip.com": read_trip,
    "Fox website": read_fox_be,
    # "Makemytrip.com": read_mmt,       <- added after we see a debug page
}


# ---------------------------------------------------------------- browser
def open_browser(p, show_browser):
    """Chrome (or Edge) with the robot's own saved profile, so sign-ins are remembered."""
    errors = []
    for channel in ("chrome", "msedge"):
        try:
            ctx = p.chromium.launch_persistent_context(
                str(PROFILE), channel=channel, headless=not show_browser,
                locale="en-US", viewport={"width": 1400, "height": 900})
            print(f"Using browser: {channel}")
            return ctx
        except Exception as e:
            errors.append(f"{channel}: {str(e).splitlines()[0]}")
    if (PROFILE / "SingletonLock").exists() or (PROFILE / "lockfile").exists() or any(
            "exited" in e or "existing browser session" in e.lower() for e in errors):
        raise SystemExit("\nThe robot's Chrome window is still open (from login.bat or an earlier run).\n"
                         "Close that Chrome window (or end 'chrome' in Task Manager), then try again.\n")
    raise SystemExit("\nCould not open Chrome or Edge:\n  " + "\n  ".join(errors) +
                     "\nInstall Google Chrome, or close any Chrome window the robot opened, then try again.\n")


def write_log(rows):
    LOG.parent.mkdir(exist_ok=True)
    new = not LOG.exists()
    with LOG.open("a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["Run time", "Stay date", "Hotel", "Channel", "Adults searched", "Prices found", "Problem"])
        w.writerows(rows)


# ---------------------------------------------------------------- main
def set_adults(url, n):
    """Change the number of adults in a website link. Returns None if the link has no adults setting."""
    pats = [(r"group_adults=\d+", f"group_adults={n}"),      # Booking.com
            (r"([?&])adult=\d+", rf"\g<1>adult={n}"),          # Trip.com
            (r"rm1=a\d+", f"rm1=a{n}"),                        # Expedia
            (r"([?&])adults=\d+", rf"\g<1>adults={n}")]        # others
    for pat, rep in pats:
        if re.search(pat, url):
            return re.sub(pat, rep, url, count=1)
    return None


def collect(links, stay_dates, show_browser=True, adults=(2,)):
    """
    links: list of {hotel, channel, link, date_format}
    adults: guest counts to search, e.g. (1, 2, 3): each page is opened once per count.
    returns: list of {hotel, channel, stay_date, room, guests, meal_plan, price, tax, ..., search_adults}
    """
    results, log = [], []
    run_time = datetime.now().strftime("%Y-%m-%d %H:%M")
    ok_links = [L for L in links if L["link"].startswith("http") and "PASTE" not in L["link"] and "PUT-" not in L["link"]]
    PROGRESS.update(done=0, now="opening Chrome", total=len(stay_dates) * sum(
        len(adults) if set_adults(L["link"], 2) else 1 for L in ok_links))
    with sync_playwright() as p:
        ctx = open_browser(p, show_browser)
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        for stay in stay_dates:
            for L in links:
                if "PUT-" in L["link"] or "PASTE" in L["link"] or not L["link"].startswith("http"):
                    continue  # link not filled in yet
                base = fill_dates(L["link"], stay, L["date_format"])
                for n in adults:
                    url = set_adults(base, n)
                    if url is None:          # link has no adults setting: open it once only
                        if n != adults[0]:
                            continue
                        url = base
                    PROGRESS["now"] = f"{L['hotel']} {L['channel']} {stay} {n} adult{'s' if n > 1 else ''}"
                    print(f"  {L['hotel']:7} {L['channel']:15} {stay} {n} adult(s) ...", end=" ", flush=True)
                    offers, problem = [], ""
                    try:
                        page.goto(url, timeout=60000, wait_until="domcontentloaded")
                        time.sleep(8)  # some sites redirect (sign-in / bot check) a few seconds after loading
                        was_firewall = block_reason(page).startswith("office network")
                        problem = wait_for_human(page, show_browser)
                        if problem.startswith("sent to home page") or (was_firewall and not problem):
                            page.goto(url, timeout=60000, wait_until="domcontentloaded")  # retry after sign-in
                            time.sleep(3)
                            problem = block_reason(page)
                        if not problem:
                            offers = READERS.get(L["channel"], read_generic)(page)
                            if not offers and L["channel"] in READERS:   # website hiccup (e.g. error 502): try once more
                                print("(retrying)", end=" ", flush=True)
                                time.sleep(5)
                                page.goto(url, timeout=60000, wait_until="domcontentloaded")
                                time.sleep(8)
                                problem = block_reason(page)
                                offers = [] if problem else READERS[L["channel"]](page)
                            if not offers and not problem and L["channel"] in READERS:
                                problem = "page opened but no prices read (sold out, or the site changed its design)"
                        save_debug(page, L["hotel"], L["channel"], stay + ("" if n == 2 else f"_{n}adults"))
                        print(f"{len(offers)} prices" + (f"  [{problem}]" if problem else ""))
                    except Exception as e:
                        problem = f"error: {e}".splitlines()[0]
                        print(problem)
                    for o in offers:
                        results.append(dict(o, hotel=L["hotel"], channel=L["channel"], stay_date=stay,
                                            guests=o.get("guests") or n, search_adults=n))
                    log.append([run_time, stay, L["hotel"], L["channel"], n, len(offers), problem])
                    PROGRESS["done"] += 1
                    time.sleep(5)  # be polite: slow pace = less blocking
        ctx.close()
    write_log(log)
    LAST_LOG[:] = [dict(zip(["Run time", "Stay date", "Hotel", "Website", "Adults", "Prices found", "Problem"], r))
                   for r in log]
    return results


PROGRESS = {"done": 0, "total": 0, "now": ""}  # live progress of collect(), shown on the web page
LAST_LOG = []  # what happened on each page in the last collect() run (shown on the web page)


def login():
    """One-time: open the robot's browser so you can sign in / pass the checks yourself."""
    with sync_playwright() as p:
        ctx = open_browser(p, True)
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        page.goto("https://www.trip.com/account/signin?locale=en-US")
        for u in ("https://www.expedia.com/Jaffna-Hotels-FOX-JAFFNA-By-Fox-Resorts.h17399149.Hotel-Information",
                  "https://www.makemytrip.com/hotels-international/sri_lanka/kandy-hotels/fox_resorts_kandy-details.html",
                  "https://www.booking.com/hotel/lk/fox-resorts-jaffna.html"):
            try:
                ctx.new_page().goto(u, timeout=60000)
            except Exception:
                pass
        print("\nIn the Chrome window that opened:\n"
              "  1. Trip.com tab: sign in with email (skip if already signed in).\n"
              "  2. Expedia tab: slide the arrow if asked, then sign in (email code).\n"
              "  3. MakeMyTrip tab: if the page is empty, open makemytrip.com in that tab and log in.\n"
              "  4. Booking.com tab: accept cookies.\n"
              "Then CLOSE the Chrome window. The robot remembers it.\n")
        while ctx.pages:
            try:
                ctx.pages[0].wait_for_event("close", timeout=0)
            except Exception:
                break
        try:
            ctx.close()
        except Exception:
            pass
    print("Saved. You can now run run.bat or the web page.")


if __name__ == "__main__":
    if "--login" in sys.argv:
        login()
