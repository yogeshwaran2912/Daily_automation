r"""
Pearson VUE daily roster  ->  new Excel file  ->  WhatsApp (every night 12:00 AM)

Steps
  1. Open Chrome with the "Advantage pro - Chrome.lnk" profile, log in to
     connect.pearsonvue.com (username, password, site id from config.ini).
  2. Site Manager > Availability > Roster, exam date = today, Search.
  3. Copy every column from "Start Time" to "Accommodations" for every exam.
  4. Save them in a NEW Excel file that only holds today's exams:
        reports\PearsonVUE_Exams_DD-MM-YYYY.xlsx
  5. In the same Chrome, open web.whatsapp.com, open the pinned chat
     "Ranjit sir Advantage pro" and send the Excel file.

Windows Task Scheduler runs run_nightly.bat at 00:00 every day
(install_schedule.bat creates the task).

Usage
  python pvue_daily.py                    # today, send on WhatsApp
  python pvue_daily.py --date 27-10-2026  # a specific day
  python pvue_daily.py --no-whatsapp      # only make the Excel file (for testing)
  python pvue_daily.py --nightly          # unattended: never waits for a key press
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
 ____  _____    _    ____  ____   ___  _   _  __     ___   _ _____
|  _ \| ____|  / \  |  _ \/ ___| / _ \| \ | | \ \   / / | | | ____|
| |_) |  _|   / _ \ | |_) \___ \| | | |  \| |  \ \ / /| | | |  _|
|  __/| |___ / ___ \|  _ < ___) | |_| | |\  |   \ V / | |_| | |___
|_|   |_____/_/   \_\_| \_\____/ \___/|_| \_|    \_/   \___/|_____|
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


def wait_turn(timeout=300):
    """The Pearson VUE and Red Hat programs share one Chrome - if the other one
    is still running, wait for it (the lock is freed when that program ends)."""
    global _turn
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
    profile = shortcut_profile(cfg.get("pearson", "shortcut"))

    before = {t["id"] for t in chrome_pages(port)}
    existing = [t for t in chrome_pages(port) if match in t["url"]] if reuse else []
    if existing:
        target = existing[0]
        log(f"Using the open {match} tab")
    else:
        log(f"Opening {start_url} in Chrome profile '{profile}' ({cfg.get('pearson', 'shortcut')})")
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


# ---------------------------------------------------------------- pearson vue

def pearson_login(driver, cfg):
    log("Opening Pearson VUE login page")
    end = time.time() + 40
    pwd = None
    while time.time() < end and not pwd:
        pwd = find_input(driver, ["password"])
        if not pwd:
            if has_text(driver, "Site Manager"):  # already logged in
                log("Already logged in")
                return
            time.sleep(1)
    if not pwd:
        ask_user("Could not find the login form. Please log in manually in the Chrome window.")
        return

    user = find_input(driver, ["user", "login"])
    site = find_input(driver, ["site"])
    if not user or not site:  # fall back to field order: username ... site id
        texts = [e for e in driver.find_elements(By.CSS_SELECTOR, "input")
                 if visible(e) and (e.get_attribute("type") or "text") in ("text", "number", "tel", "email")]
        user = user or (texts[0] if texts else None)
        site = site or (texts[-1] if len(texts) > 1 else None)
    if user:
        type_into(user, cfg.get("pearson", "username"))
    type_into(pwd, cfg.get("pearson", "password"))
    if site:
        type_into(site, cfg.get("pearson", "site_id"))

    if not click_text(driver, "Sign In", "Sign in", "Log In", "Login", "Submit", timeout=3):
        (site or pwd).send_keys(Keys.ENTER)
    log("Login submitted")
    if click_text(driver, "Skip", timeout=20):
        log("Clicked Skip")


def open_roster(driver, date):
    for step in ("Site Manager", "Availability", "Roster"):
        if click_text(driver, step, timeout=30):
            log(f"Clicked {step}")
            time.sleep(2)
        else:
            ask_user(f"Could not find '{step}'. Please click it in the Pearson VUE window.")
    set_roster_date(driver, date)
    time.sleep(3)


def set_roster_date(driver, date):
    """Fill the exam date box in the format it already uses, then Search."""
    today = dt.date.today()
    for el in driver.find_elements(By.CSS_SELECTOR, "input"):
        if not visible(el):
            continue
        attrs = " ".join((el.get_attribute(a) or "") for a in
                         ("type", "name", "id", "placeholder", "aria-label", "formcontrolname")).lower()
        if "date" not in attrs:
            continue
        if (el.get_attribute("type") or "") == "date":
            driver.execute_script(
                "arguments[0].value=arguments[1];"
                "arguments[0].dispatchEvent(new Event('input',{bubbles:true}));"
                "arguments[0].dispatchEvent(new Event('change',{bubbles:true}));",
                el, date.isoformat())
        else:
            current = el.get_attribute("value") or ""
            placeholder = (el.get_attribute("placeholder") or "").upper()
            if placeholder.startswith("MM"):
                text = date.strftime("%m/%d/%Y")
            elif placeholder.startswith("DD"):
                text = date.strftime("%d/%m/%Y")
            elif re.fullmatch(r"\d{4}-\d{2}-\d{2}", current):
                text = date.strftime("%Y-%m-%d")
            elif current == today.strftime("%d/%m/%Y") and today.day != today.month:
                text = date.strftime("%d/%m/%Y")
            else:
                text = date.strftime("%m/%d/%Y")
            type_into(el, text)
            el.send_keys(Keys.TAB)
        log(f"Set exam date {date:%d-%m-%Y}")
        click_text(driver, "Search", "Go", "Apply", "View", timeout=3)
        return True
    if date != today:
        ask_user(f"Could not find the date box. Please pick {date:%d-%b-%Y} on the roster.")
    return False


GRAB_TABLE_JS = r"""
const vis = e => !!(e.offsetWidth || e.offsetHeight || e.getClientRects().length);
const norm = s => (s || '').replace(/\s+/g, ' ').trim();
const groups = [];
for (const t of document.querySelectorAll('table')) if (vis(t)) groups.push([...t.querySelectorAll('tr')]);
const rr = [...document.querySelectorAll('[role=row]')];
if (rr.length) groups.push(rr);
for (const rows of groups) {
  const data = rows.filter(vis).map(r => [...r.querySelectorAll(
      'th,td,[role=columnheader],[role=gridcell],[role=cell]')].map(c => norm(c.innerText)));
  const hi = data.findIndex(d => d.some(c => /last\s*name|start\s*time/i.test(c)));
  if (hi >= 0) return {header: data[hi], rows: data.slice(hi + 1).filter(d => d.length >= 3)};
}
return null;
"""

# "next page" buttons of the usual table paginators
NEXT_PAGE_JS = r"""
const vis = e => !!(e.offsetWidth || e.offsetHeight || e.getClientRects().length);
const cands = [...document.querySelectorAll(
  'button[aria-label*="next" i], a[aria-label*="next" i], .mat-paginator-navigation-next,' +
  '.mat-mdc-paginator-navigation-next, li.next a, li.pagination-next a, .p-paginator-next')];
const b = cands.find(e => vis(e) && !e.disabled && !/disabled/.test(e.className + ' ' +
  (e.parentElement ? e.parentElement.className : '')) && e.getAttribute('aria-disabled') !== 'true');
if (b) { b.click(); return true; }
return false;
"""


def grab_roster(driver, timeout=30):
    end = time.time() + timeout
    while True:
        table = driver.execute_script(GRAB_TABLE_JS)
        if table or time.time() > end:
            return table
        time.sleep(1)


def roster_span(header):
    """Columns from 'Start Time' up to 'Accommodations' (both included)."""
    h = [c.lower() for c in header]
    start = next((i for i, c in enumerate(h) if "start" in c), None)
    end = next((i for i in range(len(h) - 1, -1, -1) if "accommodation" in h[i]), None)
    if start is None or end is None or end < start:
        # fall back to every named column except the action buttons
        keep = [i for i, c in enumerate(h) if c and c not in ("action", "actions", "view")]
        log(f"! 'Start Time'/'Accommodations' not found in {header} - copying all columns")
        return keep
    return list(range(start, end + 1))


def scrape_roster(driver, cfg, date):
    pearson_login(driver, cfg)
    open_roster(driver, date)

    table = grab_roster(driver)
    if not table:
        if has_text(driver, "No results found") or has_text(driver, "No records found"):
            log("No exams on the roster")
            return [], []
        screenshot(driver, "no_roster")
        ask_user("Could not read the roster table. Make sure the roster list is visible.")
        table = grab_roster(driver)
        if not table:
            raise RuntimeError("Roster table not found")
    log(f"Roster columns: {table['header']}")
    span = roster_span(table["header"])
    header = [table["header"][i] for i in span]

    rows, seen = [], set()
    for page in range(1, 31):
        added = 0
        for cells in table["rows"]:
            row = [cells[i] if i < len(cells) else "" for i in span]
            key = tuple(cells)
            if any(row) and key not in seen:
                seen.add(key)
                rows.append(row)
                added += 1
        if page > 1:
            log(f"  page {page}: {added} more row(s)")
        if not added or not driver.execute_script(NEXT_PAGE_JS):
            break
        time.sleep(2)
        table = grab_roster(driver, timeout=10) or {"rows": []}
    log(f"{len(rows)} exam(s) on {date:%d-%m-%Y}")
    return header, rows


# ---------------------------------------------------------------- excel

def save_excel(cfg, date, header, rows):
    out_dir = Path(cfg.get("excel", "output_dir", fallback="reports"))
    if not out_dir.is_absolute():
        out_dir = HERE / out_dir
    out_dir.mkdir(parents=True, exist_ok=True)
    path = out_dir / f"PearsonVUE_Exams_{date:%d-%m-%Y}.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{date:%d-%m-%Y}"
    thin = Side(style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    header = header or ["Start Time", "Accommodations"]
    ws.append(header)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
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
    return path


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
                          fallback="Pearson VUE exam - {date} ({day}) - No exam found").strip()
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
        def roster():
            driver = open_chrome(cfg, cfg.get("pearson", "url"), "pearsonvue.com")
            try:
                return scrape_roster(driver, cfg, date)
            finally:
                close_tab(driver)  # one new Pearson tab per run - don't let them pile up

        header, rows = with_retry(roster)
        result.update(header=header, rows=rows)
        path = save_excel(cfg, date, header, rows)
        result["excel"] = str(path)
        if args.no_whatsapp:
            log("--no-whatsapp: not sending")
        else:
            send_whatsapp(cfg, date, path, len(rows))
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
