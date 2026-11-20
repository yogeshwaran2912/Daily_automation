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

if __name__ == "__main__":
    m.main()
