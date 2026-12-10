r"""
Red Hat daily exam deliveries  ->  new Excel file  ->  WhatsApp (every night 12:06 AM)

Steps
  1. Open Chrome with the "Advantage pro - Chrome.lnk" profile and the Red Hat
     Exam Scheduler.
  2. Menu (3 lines) > Exam Deliveries. Exam Status = Scheduled,
     Time Zone = Asia/Calcutta, date From/To = today.
  3. Location 2093 > Search > copy every column; then 2337, then 2394.
  4. Save them in a NEW Excel file that only holds today's exams:
        reports\RedHat_Exams_DD-MM-YYYY.xlsx
  5. In the same Chrome, open web.whatsapp.com, open the pinned chat
     "Ranjit sir Advantage pro" and send the Excel file.

Windows Task Scheduler runs run_nightly.bat at 00:06 every day
(install_schedule.bat creates the task).

Usage
  python redhat_daily.py                    # today, send on WhatsApp
  python redhat_daily.py --date 27-10-2026  # a specific day
  python redhat_daily.py --no-whatsapp      # only make the Excel file (for testing)
  python redhat_daily.py --nightly          # unattended: never waits for a key press
"""
import argparse
import base64
import configparser
import datetime as dt
import json
import msvcrt
import re
import socket
import subprocess
import sys
import threading
import time
import traceback
import urllib.request
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.common.exceptions import StaleElementReferenceException

HERE = Path(__file__).resolve().parent
CONFIG_PATH = HERE / "config.ini"
LOGS = HERE / "logs"
UPPER, LOWER = "ABCDEFGHIJKLMNOPQRSTUVWXYZ", "abcdefghijklmnopqrstuvwxyz"
VERSION = "0.1"

BANNER = r"""
 ____  _____ ____    _   _    _  _____
|  _ \| ____|  _ \  | | | |  / \|_   _|
| |_) |  _| | | | | | |_| | / _ \ | |
|  _ <| |___| |_| | |  _  |/ ___ \| |
|_| \_\_____|____/  |_| |_/_/   \_\_|
 ____    _    ___ _  __   __
|  _ \  / \  |_ _| | \ \ / /
| | | |/ _ \  | || |  \ V /
| |_| / ___ \ | || |___| |
|____/_/   \_\___|_____|_|
"""

NIGHTLY = False  # set by --nightly: nobody is at the PC, so never wait for Enter


# ---------------------------------------------------------------- helpers

_log_lines = []


def log(msg):
    line = f"[{dt.datetime.now():%H:%M:%S}] {msg}"
    _log_lines.append(line)
    print(line, flush=True)


def ask_user(msg):
    if NIGHTLY:
        raise RuntimeError(msg)
    input(f"\n>>> {msg}\n    Press Enter when done... ")


def parse_date(text):
    """'27-10-2026', '27/10/2026', '27.10.2026', '2026-10-27' or '27-10' (this year). Day comes first."""
    text = text.strip()
    if re.fullmatch(r"\d{4}-\d{1,2}-\d{1,2}", text):
        return dt.date.fromisoformat("-".join(p.zfill(2) for p in text.split("-")))
    parts = re.split(r"[-/.\s]+", text)
    if not 2 <= len(parts) <= 3 or not all(p.isdigit() for p in parts):
        raise ValueError(text)
    day, month = int(parts[0]), int(parts[1])
    year = int(parts[2]) if len(parts) == 3 else dt.date.today().year
    if year < 100:
        year += 2000
    return dt.date(year, month, day)


def load_config():
    cfg = configparser.RawConfigParser(inline_comment_prefixes=(";",))
    cfg.read(CONFIG_PATH, encoding="utf-8")
    return cfg


def clean_cell_text(s):
    return re.sub(r"\s+", " ", str(s or "")).strip()


# ---------------------------------------------------------------- chrome

def port_open(port):
    with socket.socket() as s:
        s.settimeout(0.5)
        return s.connect_ex(("127.0.0.1", port)) == 0


def shortcut_profile(name):
    """Read --profile-directory from a Desktop shortcut like 'Advantage pro - Chrome.lnk'."""
    for desktop in (Path.home() / "Desktop", Path(r"C:\Users\Public\Desktop")):
        lnk = desktop / name
        if lnk.exists():
            args = subprocess.run(
                ["powershell", "-NoProfile", "-Command",
                 f"(New-Object -ComObject WScript.Shell).CreateShortcut('{lnk}').Arguments"],
                capture_output=True, text=True).stdout
            m = re.search(r'--profile-directory=(?:"([^"]+)"|(\S+))', args)
            if m:
                return m.group(1) or m.group(2)
            raise RuntimeError(f"No --profile-directory in shortcut {lnk}")
    raise RuntimeError(f"Shortcut not found on the Desktop: {name}")


def chrome_running():
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq chrome.exe"], capture_output=True, text=True).stdout
    return "chrome.exe" in out.lower()


_driver = None

# keep Chrome from freezing/throttling tabs in the background
CHROME_FLAGS = ["--disable-background-timer-throttling", "--disable-renderer-backgrounding",
                "--disable-backgrounding-occluded-windows",
                "--disable-features=IntensiveWakeUpThrottling,CalculateNativeWinOcclusion"]


def chrome_pages(port):
    """Tabs of the debug-port Chrome, straight from Chrome (never hangs on a frozen tab)."""
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/json/list", timeout=10) as r:
            return [t for t in json.load(r) if t.get("type") == "page"]
    except Exception:
        return []


def activate_tab(port, tab_id):
    try:
        urllib.request.urlopen(f"http://127.0.0.1:{port}/json/activate/{tab_id}", timeout=10).close()
    except Exception:
        pass


def wake_tabs(port):
    """Chrome freezes background tabs and ChromeDriver hangs on a frozen tab;
    bringing each tab to the front for a moment wakes it up."""
    for t in chrome_pages(port):  # all tabs - a frozen chrome://newtab blocks ChromeDriver too
        activate_tab(port, t["id"])
        time.sleep(0.3)


def close_chrome_if_needed(cfg, port):
    """Chrome must be started by the script (with the control port). If it is
    already running without it, close it first."""
    if port_open(port) or not chrome_running():
        return
    if NIGHTLY:
        if not cfg.get("chrome", "close_running_chrome", fallback="yes").lower().startswith("y"):
            raise RuntimeError("Chrome is running without the control port (close_running_chrome = no)")
        log("Chrome is running without the control port - closing it")
    else:
        answer = input("\n>>> Chrome is already running (maybe in the background).\n"
                       "    The script must restart it. Close Chrome now? Open tabs come back\n"
                       "    with Ctrl+Shift+T. [Y/n]: ").strip().lower()
        if answer not in ("", "y", "yes"):
            sys.exit("Close Chrome and run again.")
    subprocess.run(["taskkill", "/IM", "chrome.exe", "/F"], capture_output=True)
    for _ in range(20):
        if not chrome_running():
            break
        time.sleep(0.5)
    if chrome_running():
        raise RuntimeError("Chrome is still running - close it (check the system tray) and run again.")
    log("Chrome closed")


def attach_driver(port, tries=3, wait=45):
    """Connect Selenium to the open Chrome. At night an idle Chrome sometimes
    doesn't answer (ChromeDriver then hangs for minutes), so give each try
    `wait` seconds, kill the stuck ChromeDriver, wake the tabs and try again."""
    global _driver
    if _driver:
        return _driver
    for attempt in range(1, tries + 1):
        wake_tabs(port)
        service = Service()
        box = {}

        def connect():
            try:
                opts = Options()
                opts.add_experimental_option("debuggerAddress", f"127.0.0.1:{port}")
                box["driver"] = webdriver.Chrome(options=opts, service=service)
            except Exception as e:
                box["error"] = e

        t = threading.Thread(target=connect, daemon=True)
        t.start()
        t.join(wait)
        if "driver" in box:
            _driver = box["driver"]
            log("Connected to Chrome")
            return _driver
        log(f"Chrome did not answer (try {attempt}/{tries}): {box.get('error', 'no reply')}")
        try:
            service.process.kill()
        except Exception:
            pass
        time.sleep(3)
    raise RuntimeError("Could not connect to Chrome")


_turn = None


NIGHTLY_LOCK = Path(__file__).resolve().parent.parent.parent / ".nightly_running"


def _pid_alive(pid):
    import ctypes
    h = ctypes.windll.kernel32.OpenProcess(0x1000, False, int(pid))  # PROCESS_QUERY_LIMITED_INFORMATION
    if not h:
        return False
    code = ctypes.c_ulong()
    ctypes.windll.kernel32.GetExitCodeProcess(h, ctypes.byref(code))
    ctypes.windll.kernel32.CloseHandle(h)
    return code.value == 259  # STILL_ACTIVE


def wait_for_nightly(log, timeout=3600):
    """One program at a time on this computer: if a Red Hat / Pearson VUE Nightly run
    holds Chrome (the .nightly_running folder in Desktop automation), wait for it (at most `timeout` seconds)."""
    end = time.time() + timeout
    said = False
    while NIGHTLY_LOCK.exists() and time.time() < end:
        try:
            pids = (NIGHTLY_LOCK / "owner.txt").read_text().split()
        except OSError:
            pids = []
        if pids and not any(_pid_alive(p) for p in pids if p.isdigit()):
            return  # left behind by a program that is gone
        if not said:
            log("A Nightly program (Red Hat / Pearson VUE) is using Chrome - waiting for it to finish")
            said = True
        time.sleep(10)
    if NIGHTLY_LOCK.exists() and time.time() >= end:
        log("The Nightly program is still running after 60 minutes - going on anyway")


def wait_turn(timeout=300):
    """The Pearson VUE and Red Hat programs share one Chrome - if the other one
    is still running, wait for it (the lock is freed when that program ends)."""
    global _turn
    wait_for_nightly(log)
    _turn = open(HERE.parent / ".chrome_in_use.lock", "a+")
    end = time.time() + timeout
    said = False
    while True:
        try:
            msvcrt.locking(_turn.fileno(), msvcrt.LK_NBLCK, 1)
            return
        except OSError:
            if time.time() > end:
                log("The other daily program is still running - going on anyway")
                return
            if not said:
                log("Waiting for the other daily program to finish with Chrome")
                said = True
            time.sleep(5)


def open_chrome(cfg, start_url, match, reuse=False):
    """Open start_url in the Chrome profile of the Desktop shortcut and return
    the Selenium driver switched to that tab. reuse=True switches to a tab that
    already shows `match` instead of opening a new one."""
    port = cfg.getint("chrome", "debug_port")
    close_chrome_if_needed(cfg, port)
    profile = shortcut_profile(cfg.get("redhat", "shortcut"))

    before = {t["id"] for t in chrome_pages(port)}
    existing = [t for t in chrome_pages(port) if match in t["url"]] if reuse else []
    if existing:
        target = existing[0]
        log(f"Using the open {match} tab")
    else:
        log(f"Opening {start_url} in Chrome profile '{profile}' ({cfg.get('redhat', 'shortcut')})")
        subprocess.Popen([cfg.get("chrome", "path"), f"--profile-directory={profile}",
                          f"--remote-debugging-port={port}", *CHROME_FLAGS, start_url])
        for _ in range(60):
            if port_open(port):
                break
            time.sleep(0.5)
        else:
            raise RuntimeError(f"Chrome did not open the control port {port}")
        # find the tab that just opened start_url (newest first) without touching the others
        target = None
        end = time.time() + 30
        while time.time() < end and not target:
            pages = [t for t in chrome_pages(port) if match in t["url"]]
            new = [t for t in pages if t["id"] not in before]
            target = (new or pages or [None])[0]
            if not target:
                time.sleep(1)
        if not target:
            raise RuntimeError(f"No Chrome tab with {match}")

    wake_tabs(port)
    activate_tab(port, target["id"])
    driver = attach_driver(port)
    # ChromeDriver window handle = Chrome tab id; the tab can be replaced while a site redirects
    ids = [target["id"]] + [t["id"] for t in chrome_pages(port) if match in t["url"]]
    for tab_id in ids:
        try:
            driver.switch_to.window(tab_id)
            return driver
        except Exception:
            pass
    raise RuntimeError(f"No Chrome tab with {match}")


def visible(el):
    try:
        return el.is_displayed()
    except Exception:
        return False


def click(driver, el):
    try:
        el.click()
    except Exception:
        driver.execute_script("arguments[0].click();", el)


def has_text(driver, text):
    xp = f"//*[normalize-space(translate(., '{UPPER}', '{LOWER}'))='{text.lower()}']"
    return any(visible(e) for e in driver.find_elements(By.XPATH, xp))


def click_text(driver, *texts, timeout=10, within=None):
    """Click the visible element whose whole text equals one of `texts` (case-insensitive)."""
    root = within or driver
    end = time.time() + timeout
    while True:
        for text in texts:
            xp = f".//*[normalize-space(translate(., '{UPPER}', '{LOWER}'))='{text.lower()}']"
            els = [e for e in root.find_elements(By.XPATH, xp) if visible(e)]
            if els:
                # prefer real buttons/links over headings with the same text
                clickable = [e for e in els if e.tag_name in ("a", "button")
                             or e.get_attribute("role") in ("button", "link", "menuitem", "tab")
                             or e.find_elements(By.XPATH, "ancestor::a|ancestor::button")]
                click(driver, (clickable or els)[-1])  # last = innermost element
                return True
        if time.time() > end:
            return False
        time.sleep(0.5)


def find_input(driver, keywords):
    for el in driver.find_elements(By.CSS_SELECTOR, "input"):
        try:  # the page may redraw while we look (stale element)
            if not visible(el):
                continue
            attrs = " ".join((el.get_attribute(a) or "") for a in
                             ("name", "id", "placeholder", "aria-label", "formcontrolname", "type")).lower()
        except Exception:
            continue
        if any(k in attrs for k in keywords):
            return el
    return None


def type_into(el, value):
    try:
        el.click()
    except Exception:  # covered by a sticky header - scroll it to the middle and focus it
        el.parent.execute_script("arguments[0].scrollIntoView({block:'center'}); arguments[0].focus();", el)
        time.sleep(0.5)
    el.send_keys(Keys.CONTROL, "a")
    el.send_keys(Keys.DELETE)
    el.send_keys(value)


def close_tab(driver):
    """Close the current tab, unless it is the last one (that would close Chrome)."""
    try:
        if len(driver.window_handles) > 1:
            driver.close()
    except Exception:
        pass


def screenshot(driver, name):
    try:
        LOGS.mkdir(exist_ok=True)
        path = LOGS / f"{dt.datetime.now():%Y-%m-%d_%H%M%S}_{name}.png"
        driver.save_screenshot(str(path))
        log(f"Screenshot saved: {path.name}")
    except Exception:
        pass


# ---------------------------------------------------------------- red hat

STATUS = "md-select[formcontrolname=searchStatusControl]"
TIMEZONE = "input[formcontrolname=searchTimeZoneControl]"
LOCATION = "input[formcontrolname=searchLocationControl]"
DATE_FROM = "input[formcontrolname=searchFromDateControl]"
DATE_TO = "input[formcontrolname=searchToDateControl]"


def wait_css(driver, css, timeout=20):
    end = time.time() + timeout
    while time.time() < end:
        els = [e for e in driver.find_elements(By.CSS_SELECTOR, css) if visible(e)]
        if els:
            return els[0]
        time.sleep(0.5)
    return None


def open_exam_deliveries(driver):
    end = time.time() + 40
    while time.time() < end and not driver.find_elements(By.CSS_SELECTOR, ".menuIconCls"):
        if "sso.redhat.com" in driver.current_url or "login" in driver.current_url.lower():
            ask_user("Please log in to Red Hat in the Chrome window.")
            end = time.time() + 30
        time.sleep(1)
    menu = wait_css(driver, ".menuIconCls", timeout=5)
    if menu:
        click(driver, menu)
        log("Clicked the menu (3 lines)")
        time.sleep(1)
    if click_text(driver, "Exam Deliveries", timeout=10):
        log("Clicked Exam Deliveries")
    if not wait_css(driver, STATUS, timeout=25):
        screenshot(driver, "exam_deliveries")
        ask_user("Could not open 'Exam Deliveries'. Click the 3 lines (top left) > Exam Deliveries.")
    time.sleep(1)


def pick_option(driver, text, timeout=10):
    """Click an open dropdown/autocomplete option containing `text`."""
    end = time.time() + timeout
    while time.time() < end:
        for o in driver.find_elements(By.CSS_SELECTOR, "md-option, mat-option"):
            if visible(o) and text.lower() in clean_cell_text(o.text).lower():
                click(driver, o)
                return True
        time.sleep(0.5)
    return False


def set_status(driver, status):
    sel = wait_css(driver, STATUS)
    if clean_cell_text(sel.text).lower().endswith(status.lower()):
        log(f"Exam Status = {status}")
        return
    click(driver, sel)
    time.sleep(0.5)
    if not pick_option(driver, status):
        driver.find_element(By.TAG_NAME, "body").send_keys(Keys.ESCAPE)
        ask_user(f"Could not choose Exam Status '{status}'. Please choose it in Chrome.")
    log(f"Exam Status = {status}")


def set_autocomplete(driver, css, typed, option_text, label):
    el = wait_css(driver, css)
    type_into(el, typed)
    time.sleep(1)
    if not pick_option(driver, option_text):
        ask_user(f"Could not choose {label} '{option_text}'. Please choose it in Chrome.")
    time.sleep(0.5)
    log(f"{label} = {clean_cell_text(el.get_attribute('value'))}")


def set_date(driver, css, date, label):
    el = wait_css(driver, css)
    type_into(el, date.isoformat())
    el.send_keys(Keys.TAB)
    time.sleep(0.5)
    value = el.get_attribute("value") or ""
    if value != date.isoformat():
        ask_user(f"{label} date shows '{value}'. Please set it to {date:%d-%b-%Y} in Chrome.")
    log(f"{label} date = {date:%d-%m-%Y}")


# every column of the result table: header text + the cell text of each row,
# matched by the table's own column key (class cdk-column-<key>)
READ_ROWS_JS = r"""
const vis = e => !!(e.offsetWidth || e.offsetHeight || e.getClientRects().length);
const norm = s => (s || '').replace(/\s+/g, ' ').trim();
const key = c => ([...c.classList].find(k => k.startsWith('cdk-column-')) || '').slice(11);
const hrow = [...document.querySelectorAll('md-header-row, mat-header-row')].find(vis);
const cols = hrow ? [...hrow.querySelectorAll('md-header-cell, mat-header-cell')]
    .map(c => ({key: key(c), name: norm(c.innerText)})).filter(c => c.key) : [];
const rows = [...document.querySelectorAll('md-row, mat-row')].filter(vis).map(r => {
  const o = {};
  for (const c of r.querySelectorAll('md-cell, mat-cell')) if (key(c)) o[key(c)] = norm(c.innerText);
  return o;
});
const label = document.querySelector('.mat-paginator-range-label');
const next = document.querySelector('.mat-paginator-navigation-next');
const busy = [...document.querySelectorAll('md-spinner, md-progress-spinner, md-progress-bar, mat-spinner, .loading, .spinner')].some(vis);
return {cols, rows, label: label ? label.innerText.trim() : '', hasNext: !!(next && !next.disabled), busy};
"""


# Count the page's server requests, so after SEARCH / Next we can wait for the
# answer instead of reading the old table.
TRACK_REQUESTS_JS = r"""
if (!window.__rq) {
  window.__rq = {pending: 0, done: 0};
  const send = XMLHttpRequest.prototype.send;
  XMLHttpRequest.prototype.send = function () {
    window.__rq.pending++;
    this.addEventListener('loadend', () => { window.__rq.pending--; window.__rq.done++; });
    return send.apply(this, arguments);
  };
  if (window.fetch) {
    const f = window.fetch;
    window.fetch = function () {
      window.__rq.pending++;
      return f.apply(this, arguments).finally(() => { window.__rq.pending--; window.__rq.done++; });
    };
  }
}
return window.__rq.done;
"""


def requests_done(driver):
    return driver.execute_script(TRACK_REQUESTS_JS)


def read_page(driver, done_before=None, must_ask=True, settle=1.0, timeout=30):
    """Wait for the server answer (if done_before is given) and until the table
    stops changing, then return it. must_ask=False: the page may sort things
    out by itself (paging), so don't wait long if it asks nothing."""
    start = time.time()
    end = start + timeout
    if done_before is not None:
        while time.time() < end:
            rq = driver.execute_script("return window.__rq || {pending: 0, done: 0};")
            if rq["pending"] == 0 and (rq["done"] > done_before or (not must_ask and time.time() - start > 3)):
                break
            time.sleep(0.3)
        else:
            log("  (the page did not answer in time - reading the table anyway)")
    last = None
    while True:
        time.sleep(settle)
        page = driver.execute_script(READ_ROWS_JS)
        key = (page["label"], json.dumps(page["rows"]))
        if not page["busy"] and key == last:
            return page
        if time.time() > end:
            return page
        last = key


def biggest_page_size(driver):
    sel = wait_css(driver, ".mat-paginator-page-size-select", timeout=5)
    if not sel:
        return
    click(driver, sel)
    time.sleep(0.5)
    opts = [o for o in driver.find_elements(By.CSS_SELECTOR, "md-option, mat-option") if visible(o)]
    if opts:
        click(driver, opts[-1])
        time.sleep(1)
    else:
        driver.find_element(By.TAG_NAME, "body").send_keys(Keys.ESCAPE)


def button_text(b):
    # buttons start with an icon-font character (e.g.  before SEARCH)
    return clean_cell_text(re.sub(r"[-]", "", b.text)).upper()


def click_button(driver, text, timeout=5):
    end = time.time() + timeout
    while time.time() < end:
        for b in driver.find_elements(By.TAG_NAME, "button"):
            if visible(b) and button_text(b) == text.upper():
                click(driver, b)
                return True
        time.sleep(0.5)
    return False


SKIP_COLUMNS = re.compile(r"action|select|menu|edit|button", re.I)


def search_location(driver, cfg, date, code):
    """Search one location; return (columns, rows) with every column of the table."""
    set_autocomplete(driver, LOCATION, code, f"- {code}", "Location")
    before = requests_done(driver)
    if not click_button(driver, "SEARCH"):
        ask_user("Could not click SEARCH. Please click it in Chrome.")
        before = None
    log(f"Searching location {code}")
    page = read_page(driver, before)
    if page["hasNext"]:
        before = requests_done(driver)
        biggest_page_size(driver)
        page = read_page(driver, before, must_ask=False)

    cols = [c for c in page["cols"] if c["name"] and not SKIP_COLUMNS.search(c["key"])]
    rows, seen_pages = list(page["rows"]), {page["label"]}
    while page["hasNext"]:
        before = requests_done(driver)
        click(driver, driver.find_element(By.CSS_SELECTOR, ".mat-paginator-navigation-next"))
        page = read_page(driver, before, must_ask=False)
        if page["label"] in seen_pages:
            break
        seen_pages.add(page["label"])
        rows += page["rows"]

    status = cfg.get("redhat", "status").lower()
    kept = []
    for r in rows:
        who = r.get("candidateName", "")
        # safety: only that location, that day and that status
        if "locationName" in r and code not in r["locationName"]:
            log(f"  skipped (other location): {who} | {r['locationName']}")
            continue
        if r.get("examStartDateTime") and not r["examStartDateTime"].startswith(date.isoformat()):
            log(f"  skipped (other date): {who} | {r['examStartDateTime']}")
            continue
        if r.get("statusDisplay") and r["statusDisplay"].lower() != status:
            log(f"  skipped (status {r['statusDisplay']}): {who}")
            continue
        kept.append(r)
        log(f"  {who} | {r.get('examCodeName', '')} | {r.get('examStartDateTime', '')}")
    log(f"  location {code}: {len(kept)} exam(s)")
    return cols, kept


def scrape_redhat(cfg, date):
    driver = open_chrome(cfg, cfg.get("redhat", "url"), "rhtapps.redhat.com")
    try:
        return search_all(driver, cfg, date)
    finally:
        close_tab(driver)  # one new Red Hat tab per run - don't let them pile up


def search_all(driver, cfg, date):
    open_exam_deliveries(driver)
    set_status(driver, cfg.get("redhat", "status"))
    tz = cfg.get("redhat", "time_zone")
    set_autocomplete(driver, TIMEZONE, tz, tz, "Time Zone")
    set_date(driver, DATE_FROM, date, "From")
    set_date(driver, DATE_TO, date, "To")

    columns, results = [], []
    for code in [c.strip() for c in cfg.get("redhat", "locations").split(",") if c.strip()]:
        cols, rows = search_location(driver, cfg, date, code)
        for c in cols:  # keep the table's column order; add any new ones at the end
            if c["key"] not in [x["key"] for x in columns]:
                columns.append(c)
        results.append((code, rows))
    log(f"Columns: {[c['name'] for c in columns]}")
    log(f"{sum(len(r) for _, r in results)} scheduled exam(s) on {date:%d-%m-%Y}")
    return columns, results


# ---------------------------------------------------------------- excel

def save_excel(cfg, date, columns, results):
    """One sheet: Location + every column of the table, location 2093 first, then 2337, 2394."""
    out_dir = Path(cfg.get("excel", "output_dir", fallback="reports"))
    if not out_dir.is_absolute():
        out_dir = HERE / out_dir
    out_dir.mkdir(parents=True, exist_ok=True)
    path = out_dir / f"RedHat_Exams_{date:%d-%m-%Y}.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{date:%d-%m-%Y}"
    thin = Side(style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    header = ["Location"] + [c["name"] for c in columns]
    ws.append(header)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="A30000")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
    rows = [[code] + [r.get(c["key"], "") for c in columns] for code, found in results for r in found]
    for row in rows:
        ws.append(row)
    if not rows:
        ws.append([f"No exams scheduled on {date:%d-%m-%Y}"])
    for r in ws.iter_rows(min_row=2):
        for c in r:
            c.border = border
            c.alignment = Alignment(vertical="top", wrap_text=True)

    for i, name in enumerate(header, start=1):
        longest = max([len(str(name))] + [len(str(r[i - 1])) for r in rows if i - 1 < len(r)])
        ws.column_dimensions[get_column_letter(i)].width = min(max(12, longest + 2), 50)
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = ws.dimensions

    wb.save(path)
    log(f"Excel saved: {path}")
    return path, len(rows)


# ---------------------------------------------------------------- whatsapp

WA_URL = "https://web.whatsapp.com/"
SEND_ICONS = ["send", "wds-ic-send-filled", "send-light"]
ATTACH_ICONS = ["plus-rounded", "plus", "clip", "attach-menu-plus"]


def css_first(driver, selectors, within=None):
    root = within or driver
    for sel in selectors:
        for el in root.find_elements(By.CSS_SELECTOR, sel):
            if visible(el):
                return el
    return None


def wait_for(fn, timeout, step=1):
    end = time.time() + timeout
    while True:
        result = fn()
        if result or time.time() > end:
            return result
        time.sleep(step)


def open_whatsapp(cfg):
    driver = open_chrome(cfg, WA_URL, "web.whatsapp.com", reuse=True)
    log("Waiting for WhatsApp Web to load")

    def ready():
        if click_text(driver, "Use here", "Use Here", timeout=0):  # open in another tab
            log("Clicked 'Use here'")
        if driver.find_elements(By.CSS_SELECTOR, "canvas[aria-label*='QR' i], [data-ref] canvas"):
            return "qr"
        return "ok" if driver.find_elements(By.CSS_SELECTOR, "#pane-side") else None

    state = wait_for(ready, 120, 2)
    if state != "ok":
        screenshot(driver, "whatsapp")
        raise RuntimeError("WhatsApp Web is not logged in (QR code shown) - scan it once in the "
                           "Advantage pro Chrome" if state == "qr" else "WhatsApp Web did not load")
    return driver


def plain(text):
    """Name without emoji (ChromeDriver cannot type them, chat headers show them as images)."""
    return "".join(ch for ch in text if ord(ch) <= 0xFFFF and ch != "\ufe0f").strip().lower()


def close_popups(driver):
    """Close a photo viewer / menu left open in WhatsApp Web - it covers the chat."""
    for _ in range(3):
        try:
            driver.switch_to.active_element.send_keys(Keys.ESCAPE)
        except Exception:
            driver.find_element(By.TAG_NAME, "body").send_keys(Keys.ESCAPE)
        time.sleep(0.5)


def open_chat(driver, contact):
    want = plain(contact)
    close_popups(driver)

    def find_in_list():
        # WhatsApp redraws the chat list while it loads: an entry can vanish
        # between finding and reading it (stale element) - then just look again
        try:
            items = [(el, el.get_attribute("title") or "")
                     for el in driver.find_elements(By.CSS_SELECTOR, "#pane-side span[title]")]
            for match in (lambda t: plain(t) == want, lambda t: want in plain(t)):
                for el, t in items:
                    if match(t) and visible(el):
                        return el, t
        except StaleElementReferenceException:
            pass
        return None

    chat = wait_for(find_in_list, 10)
    if not chat:  # not pinned / not on screen -> use the search box
        box = css_first(driver, ["#side div[contenteditable='true'][role='textbox']",
                                 "div[contenteditable='true'][data-tab='3']",
                                 "input[aria-label*='Search' i]"])
        if not box:
            raise RuntimeError("WhatsApp search box not found")
        click(driver, box)
        box.send_keys(want)
        chat = wait_for(find_in_list, 15)
    if not chat:
        screenshot(driver, "whatsapp_chat")
        raise RuntimeError(f"WhatsApp chat '{contact}' not found")
    chat, title = chat
    click(driver, chat)
    header = wait_for(lambda: css_first(driver, ["#main header"]), 15)
    if not header or plain(title) not in plain(header.text):
        screenshot(driver, "whatsapp_chat")
        raise RuntimeError(f"Could not open the chat '{title}'")
    log(f"Opened WhatsApp chat '{title}'")


def send_text(driver, text):
    box = wait_for(lambda: css_first(driver, ["#main footer div[contenteditable='true']"]), 15)
    if not box:
        raise RuntimeError("WhatsApp message box not found")
    click(driver, box)
    box.send_keys(text)
    time.sleep(0.5)
    box.send_keys(Keys.ENTER)


# WhatsApp makes a temporary file box when "Document" is clicked, opens the
# Windows file dialog with it and removes it again. Instead of the dialog, this
# hands our Excel file straight to that box (window.__autoFile = name/type/base64).
GIVE_FILE_JS = r"""
window.__autoFile = arguments[0];
window.__autoFileUsed = false;
if (!window.__giveFile) {
  window.__giveFile = true;
  const orig = HTMLInputElement.prototype.click;
  HTMLInputElement.prototype.click = function () {
    const f = window.__autoFile;
    if (this.type !== 'file' || !f) return orig.call(this);
    window.__autoFile = null;
    const bytes = Uint8Array.from(atob(f.b64), c => c.charCodeAt(0));
    const dt = new DataTransfer();
    dt.items.add(new File([bytes], f.name, {type: f.type}));
    this.files = dt.files;
    setTimeout(() => {
      this.dispatchEvent(new Event('input', {bubbles: true}));
      this.dispatchEvent(new Event('change', {bubbles: true}));
      window.__autoFileUsed = true;
    }, 0);
  };
}
"""
XLSX_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def send_file(driver, path):
    attach = css_first(driver, [f"#main footer [data-icon='{i}']" for i in ATTACH_ICONS] +
                       ["#main footer [title='Attach']", "#main footer [aria-label='Attach']"])
    if not attach:
        raise RuntimeError("WhatsApp attach (+) button not found")
    driver.execute_script(GIVE_FILE_JS, {"name": path.name, "type": XLSX_TYPE,
                                         "b64": base64.b64encode(path.read_bytes()).decode()})
    click(driver, attach)
    time.sleep(1.5)
    if not click_text(driver, "Document", timeout=5):
        raise RuntimeError("'Document' not found in the WhatsApp attach menu")
    if not wait_for(lambda: driver.execute_script("return window.__autoFileUsed"), 10):
        raise RuntimeError("WhatsApp did not take the file")
    log("File attached, sending")

    send = wait_for(lambda: css_first(
        driver, [f"[data-icon='{i}']" for i in SEND_ICONS] +
        ["div[role='button'][aria-label^='Send']", "button[aria-label^='Send']"]), 30)
    if not send:
        screenshot(driver, "whatsapp_send")
        raise RuntimeError("WhatsApp send button not found after attaching the file")
    click(driver, send)

    # sent when the last message with the file name has a Sent / Delivered / Read tick
    def delivered():
        return driver.execute_script(r"""
            const rows = [...document.querySelectorAll('#main [data-id]')]
                .filter(r => r.innerText.includes(arguments[0]));
            const last = rows[rows.length - 1];
            if (!last) return false;
            return [...last.querySelectorAll('[aria-label],[data-icon]')].some(e =>
                /^\s*(sent|delivered|read)\s*$/i.test(e.getAttribute('aria-label') || '') ||
                /check/i.test(e.getAttribute('data-icon') || ''));""", path.name)

    if wait_for(delivered, 120, 2):
        log(f"Sent {path.name} on WhatsApp")
    else:
        screenshot(driver, "whatsapp_sent")
        raise RuntimeError("The file did not finish sending within 2 minutes")


def send_whatsapp(cfg, date, path, count):
    # one chat per line in config.ini (or separated by |) - the file goes to each
    contacts = [c.strip() for c in re.split(r"[\n|]", cfg.get("whatsapp", "contact")) if c.strip()]
    fill = dict(date=f"{date:%d-%m-%Y}", day=f"{date:%A}", count=count)
    if count == 0:  # no exams: send only a short text, no Excel file
        message = cfg.get("whatsapp", "no_exam_message",
                          fallback="Red Hat exam - {date} ({day}) - No exam found").strip()
        path = None
    else:
        message = cfg.get("whatsapp", "message", fallback="").strip()
    message = message.format(**fill)
    driver = open_whatsapp(cfg)
    failed = []
    for contact in contacts:
        try:
            for attempt in (1, 2, 3):  # only opening the chat is retried - never the send
                try:
                    open_chat(driver, contact)
                    break
                except Exception as e:
                    if attempt == 3:
                        raise
                    log(f"Opening chat '{contact}' failed ({type(e).__name__}) - trying again")
                    time.sleep(3)
            if message:
                send_text(driver, message)
                time.sleep(1)
            if path:
                send_file(driver, path)
            else:
                log(f"Sent '{message}' on WhatsApp (no Excel file - no exams)")
                time.sleep(2)
        except Exception as e:
            log(f"FAILED to send to '{contact}': {e}")
            failed.append(contact)
    if failed:
        raise RuntimeError(f"WhatsApp not sent to: {', '.join(failed)}")


def with_retry(fn, tries=3):
    """Run fn() again if it fails (a slow page, Chrome waking up...)."""
    for attempt in range(1, tries + 1):
        try:
            return fn()
        except Exception as e:
            if attempt == tries:
                raise
            log(f"Try {attempt}/{tries} failed: {str(e).splitlines()[0][:200]} - trying again")
            if _driver:
                screenshot(_driver, f"try{attempt}")
            time.sleep(5)


# ---------------------------------------------------------------- main

def main():
    global NIGHTLY
    # emoji in chat names must not crash printing when output goes to a file
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(errors="replace")
    print(BANNER)
    print("YOGESHWARAN TL")
    print(f"Version - {VERSION}", flush=True)
    print()
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--date", help="exam date DD-MM-YYYY (default: today)")
    ap.add_argument("--no-whatsapp", action="store_true", help="only make the Excel file")
    ap.add_argument("--nightly", action="store_true", help="unattended run from Task Scheduler")
    args = ap.parse_args()
    NIGHTLY = args.nightly

    date = parse_date(args.date) if args.date else dt.date.today()
    log(f"Exam date: {date:%A, %d-%m-%Y}")
    cfg = load_config()
    LOGS.mkdir(exist_ok=True)
    result = {"date": date.isoformat(), "started": dt.datetime.now().isoformat(timespec="seconds")}
    ok = False
    try:
        wait_turn()
        columns, results = with_retry(lambda: scrape_redhat(cfg, date))
        result.update(columns=columns, rows={code: rows for code, rows in results})
        path, count = save_excel(cfg, date, columns, results)
        result["excel"] = str(path)
        if args.no_whatsapp:
            log("--no-whatsapp: not sending")
        else:
            send_whatsapp(cfg, date, path, count)
            result["whatsapp"] = "sent"
        ok = True
    except Exception as e:
        log(f"FAILED: {e}")
        result["error"] = traceback.format_exc()
        if _driver:
            screenshot(_driver, "error")
    finally:
        result["finished"] = dt.datetime.now().isoformat(timespec="seconds")
        result["log"] = _log_lines
        stamp = dt.datetime.now().strftime("%Y-%m-%d_%H%M%S")
        (LOGS / f"{stamp}.json").write_text(json.dumps(result, indent=2, ensure_ascii=False), encoding="utf-8")
    log("Done" if ok else "Finished with errors - see the logs folder")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
