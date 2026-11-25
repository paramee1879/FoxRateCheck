# Fox Resort – Automatic Rate Check

**You type the Expected rate once. The robot reads the Actual rate every day.**

```
input/Fox_Rate_Setup.xlsx   <- YOU fill this (expected rates, website links, settings)
robot.py                    <- opens the 5 websites and reads the prices
login.bat                   <- ONE TIME: sign in to Trip.com + pass Expedia's check
run_check.py                <- compares, makes the Excel report, sends the email
output/                     <- daily reports appear here
output/price_history.csv    <- every actual price found, every day (grows over time)
output/robot_log.csv        <- per site and date: how many prices, or why none
debug/                      <- screenshot + text of every page the robot opened
```

## Easiest way: the web page
After setup, double-click **start_app.bat**. A page opens in your browser:
1. **Expected rates**: type or edit your prices, then press *Save*
2. **Check prices**: pick the dates, then press *Check prices* (the robot runs)
3. **Results**: coloured table, filters, *Download Excel*
4. **Website links**: the Fox page link on each website

## Step 1 – Setup (once, about 15 minutes)
1. Install Python from python.org. Tick **"Add python.exe to PATH"**. Admin rights are not needed.
2. Double-click **setup_windows.bat**.
3. Double-click **test.bat**. A report should appear in `output/`. (This uses sample prices and does not open any website.)

## Step 2 – Fill the setup file
A fresh copy has only `input/Fox_Rate_Setup.template.xlsx` (website links and settings, no rates). The first run copies it to `input/Fox_Rate_Setup.xlsx`, which stays on your PC and is never uploaded.

Open `input/Fox_Rate_Setup.xlsx`:
- **Expected Rates**: one row per hotel + website + room + meal plan, with the price Fox agreed and the dates it is valid for.
  *Room name on website* = the exact name that website shows. If it's blank, the robot uses the cheapest room.
  *Expected includes tax?* = N means the robot compares the room price before tax.
- **Website Links**: the Fox page link for each website. Search Fox on the site, copy the link from the address bar, then replace the two dates with `{checkin}` and `{checkout}`.
- **Settings**: stay dates to check, allowed difference (%), your email.

## Step 3 – One-time login (Trip.com and Expedia)
Trip.com only shows hotel pages to signed-in users, and Expedia shows a "Show us your human side" check to new browsers.
Double-click **login.bat**. A Chrome window opens with 3 tabs:
1. **Trip.com**: sign in (Google or email).
2. **Expedia**: if you see the slider, slide it.
3. **Booking.com**: accept cookies.

Close the window. The robot keeps this login in `browser_profile/`, so you only do it again if a site logs you out.
If a check appears during a run, the robot **waits 3 minutes** for you to solve it in its window.

## Step 4 – First real run
Double-click **run.bat**. A Chrome window opens and visits each website (please don't touch it).

| Website | Status |
|---|---|
| Booking.com | Working: all rooms, 1 / 2 / 3 adults (tested 23 Nov 2026). |
| Trip.com | Working: both hotels, 1 / 2 / 3 adults. Needs the Trip.com sign-in (login.bat) once. Fox Jaffna moved to a new Trip.com listing (ID 134776467); the link is updated. |
| Fox website (BE) | Working: SwiftBook booking engine, both hotels, all rooms and meal plans. 2 adults only (the booking engine link has no guest setting). Prices are tax inclusive. |
| Expedia | Blocked: Expedia shows the robot a "Show us your human side" check. Use Expedia Partner Central for Expedia rates. |
| MakeMyTrip | Blocked: MakeMyTrip shows the robot an empty page ("200-OK"). |

After each run, look at `output/robot_log.csv`. It says, per site and date, how many prices were read, or why none were (bot check, sign-in, page not found, design changed).
If Trip.com or Expedia shows "page opened but no prices read", send that day's `debug/` .png and .txt files and the reader will be adjusted.

## Actual rate for every day
- The Excel report has an **Actual rates by day** sheet: the cheapest price per room and meal plan for each stay date, even dates with no expected rate typed in.
- `output/price_history.csv` keeps every day's prices, so you can see how a rate changed over time.
- To check the coming days every morning, set **Also check next N days** in the Settings tab (for example 30).

## Step 5 – Run every morning automatically
Open Windows **Task Scheduler** → *Create Basic Task* → Daily, 8:00 AM → *Start a program* → choose `run.bat`.
This is a normal user task and needs no admin rights. The laptop must be on and logged in.

## Good to know
- Websites change their design sometimes. If a site starts showing NO PRICE for everything, check its screenshot in `debug/`.
- The robot goes slowly (5 seconds between pages) and once a day, so it's less likely to be blocked.
- Collecting prices automatically may go against some websites' terms of use. Keep it small: your own hotel, once a day.
