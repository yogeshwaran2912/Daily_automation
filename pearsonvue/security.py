# Created by YOGESHWARAN TL
"""
One shared password gate for ALL the automation in this folder.

What it does
  * A manual run of any program asks for the password first (30-second
    countdown after a wrong one - see below). The nightly chain runs on
    its own without a password.
  * Every 31 days the password must be entered once (any manual run, or
    renew.bat). If nobody enters it for 31 days, EVERYTHING stops - even
    the nightly chain - until the password (or recovery code) is entered.
  * Wrong password -> a 30-second countdown starts. The right password
    must be typed before it reaches 0, or everything is blocked for 24
    hours. 3 wrong in a row also = 24 hours.
  * 20 wrong passwords inside any 10 days  ->  PERMANENT block. Only the
    master recovery code can lift it.
  * Fresh download from GitHub: the file 'security_seed.json' ships with the
    code, so the very first run on a new PC asks for THIS password too. A
    stranger who downloads it cannot run anything without it.

  * The MASTER RECOVERY CODE (a second, separate password) does TWO jobs:
      - lifts a permanent / 24-hour / 31-day block, and
      - un-hides the two exam Excel files so they can be opened.
    It is the only password that can do either.

Commands
  python security.py setup     choose the password and recovery code (once)
  python security.py require    ask the password now (manual runs use this). 0 = ok
  python security.py gate       no questions; 0 = allowed, 2 = blocked (the chain uses this)
  python security.py renew      enter the password to reset the 31-day clock
  python security.py unblock    enter the recovery code to lift a block + un-hide the files
  python security.py recover    same as unblock (enter the recovery code) - un-hides + unblocks
  python security.py hide       re-hide the two exam files again (recovery code)
  python security.py status     show the state

Only the Python standard library is used (PBKDF2-SHA256 + HMAC-SHA256).
The password and recovery code are never stored - only a value that can
check them. The block counters are kept in two places so deleting one
does not reset them.
"""
import base64
import datetime as dt
import getpass
import hashlib
import hmac
import json
import os
import secrets
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent            # the folder this copy sits in


def _automation_root():
    """The one shared top folder, no matter which sub-folder this copy runs from.
    Every copy of this file anchors here, so there is ONE password for all. Works even
    when GitHub renames the folder (e.g. ...-main): it looks for a marker/seed first."""
    here = Path(__file__).resolve().parent
    for cand in [here] + list(here.parents):
        if ((cand / ".automation_root").exists()
                or (cand / "security_seed.json").exists()
                or (cand / ".security").exists()
                or cand.name.lower() == "automation"):
            return cand
    return here


ROOT = _automation_root()                         # the shared top folder (same for every copy)
STATE_DIR = ROOT / ".security"
STATE_FILE = STATE_DIR / "state.json"
SEED_FILE = ROOT / "security_seed.json"           # ships WITH the code (GitHub): makes a fresh
                                                  # download ask for the password on the first run.
                                                  # Holds only the check values, never the password.
MIRROR_DIR = Path(os.getenv("LOCALAPPDATA", str(Path.home()))) / "SecureVault"
MIRROR_FILE = MIRROR_DIR / "central.json"

GRACE_SECONDS = 30       # countdown after a wrong password
FAILS_FOR_24H = 3        # this many wrong in a row -> 24 hours
LOCKOUT = dt.timedelta(hours=24)
PERMA_DAYS = 10          # rolling window for the permanent rule
PERMA_COUNT = 20         # this many wrong inside PERMA_DAYS -> permanent
RENEW_DAYS = 31          # the password must be entered this often
PBKDF2_ROUNDS = 600_000
# The seed ships in a PUBLIC GitHub repo, so the password must be long enough that it
# cannot be guessed offline. Use a passphrase (several words). These are minimums.
MIN_PASSWORD = 12
MIN_RECOVERY = 12

# The two live exam files that are kept hidden. The recovery code un-hides them.
HIDDEN_FILES = [
    r"\\192.168.0.129\Test\Exam count\Pearson VUE Exam new 2026.xlsx",
    r"\\192.168.0.129\Test\Exam count\redhat exam 2026.xlsx",
]

_NOW = None              # tests set this; None = real time


def now():
    return _NOW or dt.datetime.now()


def _interactive():
    try:
        return bool(sys.stdin) and sys.stdin.isatty()
    except Exception:
        return False


# ================================================================ crypto

def _derive(secret, salt):
    key = hashlib.pbkdf2_hmac("sha256", secret.encode("utf-8"), salt, PBKDF2_ROUNDS, dklen=64)
    return key[:32], key[32:]


def _keystream(enc_key, nonce, length):
    out = bytearray()
    counter = 0
    while len(out) < length:
        out += hmac.new(enc_key, nonce + counter.to_bytes(8, "big"), hashlib.sha256).digest()
        counter += 1
    return bytes(out[:length])


def _encrypt(keys, data):
    enc_key, mac_key = keys
    nonce = secrets.token_bytes(16)
    body = bytes(a ^ b for a, b in zip(data, _keystream(enc_key, nonce, len(data))))
    tag = hmac.new(mac_key, nonce + body, hashlib.sha256).digest()
    return nonce + tag + body


def _decrypt(keys, blob):
    enc_key, mac_key = keys
    nonce, tag, body = blob[:16], blob[16:48], blob[48:]
    if not hmac.compare_digest(tag, hmac.new(mac_key, nonce + body, hashlib.sha256).digest()):
        return None
    return bytes(a ^ b for a, b in zip(body, _keystream(enc_key, nonce, len(body))))


def _make_check(secret):
    salt = secrets.token_bytes(16)
    return base64.b64encode(salt).decode(), base64.b64encode(_encrypt(_derive(secret, salt), b"ok")).decode()


def _matches(secret, salt_b64, check_b64):
    if not salt_b64 or not check_b64:
        return False
    return _decrypt(_derive(secret, base64.b64decode(salt_b64)), base64.b64decode(check_b64)) == b"ok"


# ================================================================ state (two copies, stricter wins)

def _read(path):
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def load():
    a, b = _read(STATE_FILE), _read(MIRROR_FILE)
    seed = _read(SEED_FILE)                       # travels with the download; identity only
    if not a and not b and not seed:
        return {}
    s = dict(a) if a else (dict(b) if b else {})
    # identity fields: local state first, else the seed that shipped with the code
    for k in ("pw_salt", "pw_check", "rec_salt", "rec_check", "created"):
        s[k] = a.get(k) or b.get(k) or seed.get(k)
    s["permanent"] = bool(a.get("permanent")) or bool(b.get("permanent"))
    s["fails"] = max(a.get("fails", 0), b.get("fails", 0))
    # wrong attempts: the union of both lists
    s["wrong"] = sorted(set(a.get("wrong", [])) | set(b.get("wrong", [])))
    s["blocked_until"] = max([x for x in (a.get("blocked_until"), b.get("blocked_until")) if x], default=None)
    s["deadline"] = min([x for x in (a.get("deadline"), b.get("deadline")) if x], default=None)
    oks = [x for x in (a.get("last_ok"), b.get("last_ok")) if x]
    s["last_ok"] = min(oks) if oks else None     # earlier = stricter (keeps the 31-day clock honest)
    return s


def save(s):
    s = dict(s)
    s["wrong"] = _recent_wrong(s)                # prune on every save
    STATE_DIR.mkdir(exist_ok=True)
    blob = json.dumps(s, indent=2)
    for path, d in ((STATE_FILE, STATE_DIR), (MIRROR_FILE, MIRROR_DIR)):
        try:
            d.mkdir(parents=True, exist_ok=True)
            tmp = path.with_suffix(".tmp")
            tmp.write_text(blob, encoding="utf-8")
            os.replace(tmp, path)
        except OSError:
            pass
    return s


def is_configured(s=None):
    s = load() if s is None else s
    return bool(s.get("pw_check"))


# ================================================================ rules

def _recent_wrong(s):
    cutoff = (now() - dt.timedelta(days=PERMA_DAYS)).isoformat()
    return [t for t in s.get("wrong", []) if t >= cutoff]


def blocked_until(s):
    bu = s.get("blocked_until")
    if bu:
        until = dt.datetime.fromisoformat(bu)
        if now() < until:
            return until
    return None


def overdue(s):
    """True when the password has not been entered within RENEW_DAYS."""
    if not is_configured(s):
        return False
    base = s.get("last_ok") or s.get("created")
    if not base:
        return True
    return now() - dt.datetime.fromisoformat(base) > dt.timedelta(days=RENEW_DAYS)


def why_blocked(s=None):
    """A short reason the automation may NOT run, or '' when it may."""
    s = load() if s is None else s
    if not is_configured(s):
        return ""                                # no password set yet -> nothing is blocked
    if s.get("permanent"):
        return "PERMANENTLY BLOCKED (20 wrong passwords within 10 days). Use the recovery code: unblock.bat"
    if overdue(s):
        days = RENEW_DAYS
        return (f"LOCKED: the password was not entered for {days} days. "
                "Run any program by hand (or renew.bat) and enter the password to switch it back on.")
    return ""


def _record_ok(s):
    s["fails"] = 0
    s["deadline"] = None
    s["blocked_until"] = None
    s["wrong"] = []
    s["last_ok"] = now().isoformat(timespec="seconds")
    return save(s)


def _record_wrong(s):
    """Add a wrong attempt; set the 30-second deadline / 24-hour / permanent block as needed.
    Returns the (possibly) blocking reason text, or ''."""
    s.setdefault("wrong", []).append(now().isoformat(timespec="seconds"))
    s["fails"] = s.get("fails", 0) + 1
    if len(_recent_wrong(s)) >= PERMA_COUNT:
        s["permanent"] = True
        s["deadline"] = None
        save(s)
        return "PERMANENT"
    if s["fails"] >= FAILS_FOR_24H:
        s["blocked_until"] = (now() + LOCKOUT).isoformat(timespec="seconds")
        s["fails"] = 0
        s["deadline"] = None
        save(s)
        return "24H"
    if not s.get("deadline"):
        s["deadline"] = (now() + dt.timedelta(seconds=GRACE_SECONDS)).isoformat()
    save(s)
    return ""


# ================================================================ reading the password with a countdown

def _read_timed(seconds):
    """Read a line while showing a live countdown -> text, or None when time runs out."""
    end = now() + dt.timedelta(seconds=seconds)
    try:
        import msvcrt
        console = sys.stdin is not None and sys.stdin.isatty()
    except ImportError:
        console = False
    if not console:
        pw = getpass.getpass(f"Password ({int(seconds)} s left): ")
        return pw if now() < end else None
    typed, shown = [], None
    while True:
        left = (end - now()).total_seconds()
        if left <= 0:
            sys.stdout.write("\r" + " " * 60 + "\r")
            return None
        line = f"\rPassword - {int(left) + 1:2d} s left: " + "*" * len(typed)
        if line != shown:
            sys.stdout.write(line)
            sys.stdout.flush()
            shown = line
        if not msvcrt.kbhit():
            time.sleep(0.05)
            continue
        ch = msvcrt.getwch()
        if ch in ("\r", "\n"):
            sys.stdout.write("\n")
            return "".join(typed)
        if ch == "\x03":
            raise KeyboardInterrupt
        if ch == "\b":
            if typed:
                typed.pop()
                sys.stdout.write("\b \b")
                shown = None
        elif ch in ("\x00", "\xe0"):
            msvcrt.getwch()
        else:
            typed.append(ch)


# ================================================================ hiding / un-hiding the exam files

def _set_hidden(path, hidden):
    """Add or remove the Hidden attribute on one file. -> short status word."""
    try:
        import ctypes
        HIDDEN, NORMAL, INVALID = 0x2, 0x80, 0xFFFFFFFF
        k = ctypes.windll.kernel32
        k.GetFileAttributesW.restype = ctypes.c_uint32
        attrs = k.GetFileAttributesW(str(path))
        if attrs == INVALID:
            return "not found"
        new = (attrs | HIDDEN) if hidden else (attrs & ~HIDDEN)
        if new == 0:
            new = NORMAL
        return "ok" if k.SetFileAttributesW(str(path), ctypes.c_uint32(new)) else "failed"
    except Exception as e:
        return f"error: {e}"


def _apply_hidden(hidden):
    """Hide (True) or un-hide (False) every file in HIDDEN_FILES; print each result."""
    verb = "Hiding" if hidden else "Un-hiding"
    for p in HIDDEN_FILES:
        status = _set_hidden(p, hidden)
        name = Path(p).name
        print(f"  {verb} {name} ... {status}")


def _is_hidden(path):
    try:
        import ctypes
        k = ctypes.windll.kernel32
        k.GetFileAttributesW.restype = ctypes.c_uint32
        attrs = k.GetFileAttributesW(str(path))
        if attrs == 0xFFFFFFFF:
            return None
        return bool(attrs & 0x2)
    except Exception:
        return None


# ================================================================ the interactive gate

def _recovery_flow(s, action):
    print("\n*** This automation is BLOCKED. ***")
    print("Enter the MASTER RECOVERY CODE to switch it back on (or press Enter to give up).")
    for _ in range(20):
        code = getpass.getpass("Recovery code: ")
        if code == "":
            print("Not unblocked.")
            return False
        if _matches(code, s.get("rec_salt"), s.get("rec_check")):
            s["permanent"] = False
            _record_ok(s)
            print(f"Recovery code accepted - {action} is allowed again.")
            print("Un-hiding the two exam files so they can be opened:")
            _apply_hidden(False)
            return True
        print("Wrong recovery code.")
        time.sleep(2)                            # slow down guessing; recovery is never locked out
    return False


def require(action="run the automation"):
    """Ask the password (manual use). -> True when allowed, False when blocked / given up."""
    if os.getenv("AUTOMATION_CHAIN") == "1":
        return gate() == 0           # inside the nightly chain: never prompt, just enforce the locks
    s = load()
    if not is_configured(s):
        if not _interactive():
            print("No password is set yet. Run set_password.bat once to choose it.")
            return False
        s = _setup()                             # first ever manual run sets the password
        if s is None:
            return False
    if s.get("permanent"):
        return _recovery_flow(s, action)
    until = blocked_until(s)
    if until:
        print(f"Blocked after wrong passwords. Try again after {until:%d-%m-%Y %I:%M %p},"
              " or use the recovery code (unblock.bat).")
        return False
    while True:
        if s.get("deadline") and dt.datetime.fromisoformat(s["deadline"]) > now():
            left = (dt.datetime.fromisoformat(s["deadline"]) - now()).total_seconds()
            pw = _read_timed(left)
            if pw is None:
                print(f"\nTime is over - the right password was not typed within {GRACE_SECONDS}"
                      " seconds. BLOCKED for 24 hours.")
                s["blocked_until"] = (now() + LOCKOUT).isoformat(timespec="seconds")
                s["fails"] = 0
                s["deadline"] = None
                save(s)
                return False
        else:
            pw = getpass.getpass("Password: ")
        if _matches(pw, s.get("pw_salt"), s.get("pw_check")):
            _record_ok(s)
            return True
        kind = _record_wrong(s)
        if kind == "PERMANENT":
            print("\nWrong password. That is 20 wrong tries within 10 days - PERMANENTLY BLOCKED.")
            return _recovery_flow(load(), action)
        if kind == "24H":
            until = blocked_until(load())
            print(f"\nWrong password {FAILS_FOR_24H} times. BLOCKED for 24 hours"
                  f" - until {until:%d-%m-%Y %I:%M %p}.")
            return False
        s = load()
        left = FAILS_FOR_24H - s.get("fails", 0)
        print(f"Wrong password! Type the right one within the countdown"
              f" ({left} {'try' if left == 1 else 'tries'} left before a 24-hour block).")


def gate():
    """No questions. -> 0 allowed, 2 blocked. The nightly chain uses this."""
    reason = why_blocked()
    if reason:
        print(reason)
        return 2
    return 0


def _setup(force=False):
    s = load()
    if is_configured(s) and not force:
        print("The password is already set. Use renew.bat to re-enter it, or unblock.bat for the recovery code.")
        return s
    if not _interactive():
        print("Setup needs a real window. Double-click set_password.bat.")
        return None
    print("=" * 60)
    print("  FIRST-TIME SETUP - choose the automation password.")
    print("=" * 60)
    print("This code goes on a PUBLIC GitHub page, so a SHORT password could be guessed.")
    print(f"Use a PASSPHRASE: several words together, at least {MIN_PASSWORD} characters,")
    print("e.g.  blue-tiger-exam-2026 . Do NOT use a short or common word.")

    def ask_twice(label, min_len, different_from=None):
        for _ in range(10):                      # a cap so a closed input can't loop forever
            v = getpass.getpass(f"{label} (at least {min_len} characters): ")
            if len(v) < min_len:
                print(f"Too short - use at least {min_len} characters."); continue
            if different_from is not None and v == different_from:
                print("The recovery code must be different from the password."); continue
            if getpass.getpass("Type it again: ") != v:
                print("They do not match."); continue
            return v
        return None

    pw = ask_twice("New password", MIN_PASSWORD)
    if pw is None:
        print("Setup cancelled."); return None
    print("\nNow choose the MASTER RECOVERY CODE. Keep it somewhere safe - it is the ONLY")
    print("way to switch the automation back on after a permanent block, and it also un-hides")
    print("the exam files. Make it a DIFFERENT long passphrase.")
    rc = ask_twice("Recovery code", MIN_RECOVERY, different_from=pw)
    if rc is None:
        print("Setup cancelled."); return None
    s = {"created": now().isoformat(timespec="seconds"),
         "last_ok": now().isoformat(timespec="seconds"),
         "fails": 0, "wrong": [], "blocked_until": None, "deadline": None, "permanent": False}
    s["pw_salt"], s["pw_check"] = _make_check(pw)
    s["rec_salt"], s["rec_check"] = _make_check(rc)
    save(s)
    _write_seed(s)
    print("\nDone. Every manual run now asks for this password, and it must be entered")
    print(f"at least once every {RENEW_DAYS} days or the automation stops.")
    print(f"\nA file 'security_seed.json' was written next to the automation. Keep it in the")
    print("GitHub upload: it makes a fresh download ask for THIS password on its first run.")
    print("It does NOT contain the password - only a value that can check it.")
    return s


def _write_seed(s):
    """Write the identity-only seed that ships with the code (so a fresh download asks the
    password). Never includes counters or the password itself."""
    seed = {k: s.get(k) for k in ("pw_salt", "pw_check", "rec_salt", "rec_check", "created")}
    try:
        SEED_FILE.write_text(json.dumps(seed, indent=2), encoding="utf-8")
    except OSError:
        pass


def unblock():
    s = load()
    if not is_configured(s):
        print("No password is set yet - run setup first."); return 1
    if not s.get("permanent") and not blocked_until(s) and not overdue(s):
        print("Nothing is blocked right now - but the recovery code can still un-hide the files.")
    return 0 if _recovery_flow(s, "the automation") else 1


def recover():
    """Enter the recovery code to un-hide the files AND lift any block (always asks)."""
    s = load()
    if not is_configured(s):
        print("No password is set yet - run set_password.bat first."); return 1
    if not _interactive():
        print("Recovery needs a real window. Double-click recover.bat."); return 1
    return 0 if _recovery_flow(s, "the automation") else 1


def _verify_recovery(s):
    """Ask the recovery code (no unblock side effects). -> True when correct."""
    print("Enter the MASTER RECOVERY CODE (or press Enter to give up).")
    for _ in range(20):
        code = getpass.getpass("Recovery code: ")
        if code == "":
            return False
        if _matches(code, s.get("rec_salt"), s.get("rec_check")):
            return True
        print("Wrong recovery code.")
        time.sleep(2)
    return False


def hide():
    """Re-hide the two exam files again (recovery code required)."""
    s = load()
    if not is_configured(s):
        print("No password is set yet - run set_password.bat first."); return 1
    if not _interactive():
        print("This needs a real window. Double-click hide.bat."); return 1
    if not _verify_recovery(s):
        print("Not hidden."); return 1
    print("Hiding the two exam files again:")
    _apply_hidden(True)
    return 0


def status():
    s = load()
    if not is_configured(s):
        print("No password set yet. The first manual run (or setup) will ask you to choose one.")
        return 0
    print(f"Password set on {s.get('created', '?')[:10]}.")
    last = s.get("last_ok") or s.get("created")
    if last:
        left = RENEW_DAYS - (now() - dt.datetime.fromisoformat(last)).days
        print(f"Last entered: {last[:16].replace('T', ' ')}  ->  "
              + (f"{left} day(s) before the 31-day lock" if left > 0 else "OVERDUE - the automation is locked"))
    print(f"Wrong tries in the last {PERMA_DAYS} days: {len(_recent_wrong(s))} / {PERMA_COUNT} (then permanent)")
    for p in HIDDEN_FILES:
        h = _is_hidden(p)
        state = "hidden" if h else ("visible" if h is False else "not reachable")
        print(f"Exam file {Path(p).name}: {state}")
    if s.get("permanent"):
        print("STATE: PERMANENTLY BLOCKED - use the recovery code (unblock.bat).")
    elif blocked_until(s):
        print(f"STATE: blocked for 24 hours, until {blocked_until(s):%d-%m-%Y %I:%M %p}.")
    elif overdue(s):
        print("STATE: LOCKED - the 31-day password renewal is overdue.")
    else:
        print("STATE: OK - automation may run.")
    return 0


def main():
    cmd = sys.argv[1] if len(sys.argv) > 1 else ""
    if cmd == "setup":
        return 0 if _setup(force="--force" in sys.argv) is not None else 1
    if cmd == "require":
        return 0 if require() else 1
    if cmd == "renew":
        ok = require("renew the 31-day clock")
        if ok:
            print("Password accepted - the 31-day clock is reset.")
        return 0 if ok else 1
    if cmd == "gate":
        return gate()
    if cmd == "unblock":
        return unblock()
    if cmd == "recover":
        return recover()
    if cmd == "hide":
        return hide()
    if cmd == "status":
        return status()
    print(__doc__)
    return 2


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (KeyboardInterrupt, EOFError):
        print("\nCancelled.")
        sys.exit(1)
