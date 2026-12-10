# Created by YOGESHWARAN TL
"""
Starts pvue_daily (the locked .pyc, or pvue_daily.py when unlocked) with a safer Pearson VUE login.

Why: the "pearson-vue-autologin" Chrome extension logs in by itself. When Pearson VUE is logged
out (Chrome restarted, session expired), the extension and pvue_daily type into the same login
form at the same moment, the page changes under pvue_daily and it fails with
"stale element reference" 3 times -> no report on WhatsApp that night.
Now: if the page changes while logging in, wait for the login to finish (by the extension), and
only try again if it did not.

Everything else is pvue_daily itself. Same options:
  py -3.11 run_daily.py [--date DD-MM-YYYY] [--no-whatsapp] [--nightly]
"""
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import pvue_daily as m  # noqa: E402  (pvue_daily.py, else the sourceless pvue_daily.pyc)
from selenium.common.exceptions import StaleElementReferenceException  # noqa: E402

_original_login = m.pearson_login


def logged_in(driver):
    try:
        return m.has_text(driver, "Site Manager")
    except Exception:
        return False


def pearson_login(driver, cfg):
    for attempt in range(1, 4):
        try:
            return _original_login(driver, cfg)
        except StaleElementReferenceException:
            m.log(f"Login page changed while typing (the auto-login extension) - waiting for it ({attempt}/3)")
            end = time.time() + 45
            while time.time() < end:
                if logged_in(driver):
                    m.log("Logged in (by the auto-login extension)")
                    return
                time.sleep(2)
    if not logged_in(driver):
        raise RuntimeError("Pearson VUE login did not finish (the page kept changing)")


m.pearson_login = pearson_login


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

if __name__ == "__main__":
    wait_for_nightly(m.log)
    m.main()
