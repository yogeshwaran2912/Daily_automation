# Created by YOGESHWARAN TL
"""
Password lock for the Python source in this folder.

  lock.bat    (python secure_vault.py lock)
      Encrypt every .py file into the vault folder, compile it to a .pyc so the
      programs still run, then delete the .py. NO password is asked.
      (The very first time it asks you to choose the password, once.)

  unlock.bat  (python secure_vault.py unlock)
      Ask the password and put the .py files back so you can view / edit
      them. Run lock.bat again when you are done.

  python secure_vault.py check
      Only ask the password (used by Repair.bat). Exit code 0 = right.

  python secure_vault.py status
      Show whether the folder is locked and how many tries are left.

After the FIRST wrong password a 30-second countdown starts: the right
password must be typed before it reaches 0, otherwise -> blocked for 24
hours. 3 wrong passwords -> blocked for 24 hours too. Closing the window
does not stop the countdown. Unlock and Repair share the same counter.

How lock works without a password: the vault keeps an RSA key pair. lock
encrypts with the public key (anyone can lock); only the private key can
decrypt, and the private key itself is encrypted with your password.
Only the standard library is used: RSA-KEM (2048 bit) + PBKDF2-SHA256 +
HMAC-SHA256 in counter mode, with an HMAC tag that catches a wrong
password or a damaged file. Files locked by the older version (password
only) still unlock with the same password.
"""
import base64
import datetime as dt
import getpass
import hashlib
import hmac
import json
import math
import os
import py_compile
import secrets
import shutil
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
VAULT = HERE / "vault"
VAULT_INFO = VAULT / "vault.json"
SELF = Path(__file__).name

MAX_TRIES = 3
LOCKOUT = dt.timedelta(hours=24)
GRACE_SECONDS = 30  # after a wrong password: right one within this time, or blocked
PBKDF2_ROUNDS = 600_000
RSA_BITS = 2048
RSA_E = 65537
MAGIC = b"SV2\n"  # files locked with the public key start with this

# The try counter is kept in two places, so deleting one doesn't reset it.
STATE_DIR = Path(os.getenv("LOCALAPPDATA", str(Path.home()))) / "SecureVault"


# ================================================================ crypto

def derive_keys(password, salt):
    key = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, PBKDF2_ROUNDS, dklen=64)
    return key[:32], key[32:]  # encryption key, MAC key


def keystream(enc_key, nonce, length):
    out = bytearray()
    counter = 0
    while len(out) < length:
        out += hmac.new(enc_key, nonce + counter.to_bytes(8, "big"), hashlib.sha256).digest()
        counter += 1
    return bytes(out[:length])


def encrypt(keys, data):
    enc_key, mac_key = keys
    nonce = secrets.token_bytes(16)
    body = bytes(a ^ b for a, b in zip(data, keystream(enc_key, nonce, len(data))))
    tag = hmac.new(mac_key, nonce + body, hashlib.sha256).digest()
    return nonce + tag + body


def decrypt(keys, blob):
    """-> bytes, or None when the password is wrong / the file is damaged."""
    enc_key, mac_key = keys
    nonce, tag, body = blob[:16], blob[16:48], blob[48:]
    if not hmac.compare_digest(tag, hmac.new(mac_key, nonce + body, hashlib.sha256).digest()):
        return None
    return bytes(a ^ b for a, b in zip(body, keystream(enc_key, nonce, len(body))))


# ---------------------------------------------------------------- RSA key pair

SMALL_PRIMES = [p for p in range(3, 2000) if all(p % q for q in range(2, int(p ** 0.5) + 1))]


def is_prime(n, rounds=40):
    for p in SMALL_PRIMES:
        if n % p == 0:
            return n == p
    d, s = n - 1, 0
    while d % 2 == 0:
        d, s = d // 2, s + 1
    for _ in range(rounds):
        x = pow(secrets.randbelow(n - 3) + 2, d, n)
        if x in (1, n - 1):
            continue
        for _ in range(s - 1):
            x = pow(x, 2, n)
            if x == n - 1:
                break
        else:
            return False
    return True


def new_prime(bits):
    while True:
        c = secrets.randbits(bits) | (3 << (bits - 2)) | 1
        if math.gcd(RSA_E, c - 1) == 1 and is_prime(c):
            return c


def new_key_pair():
    while True:
        p, q = new_prime(RSA_BITS // 2), new_prime(RSA_BITS // 2)
        n = p * q
        if p != q and n.bit_length() == RSA_BITS:
            return n, pow(RSA_E, -1, (p - 1) * (q - 1))


def nbytes(n):
    return (n.bit_length() + 7) // 8


def kem_keys(r, n):
    h = hashlib.sha512(MAGIC + r.to_bytes(nbytes(n), "big")).digest()
    return h[:32], h[32:]


def lock_blob(n, data):
    """Encrypt with the public key only (no password)."""
    r = secrets.randbelow(n - 3) + 2
    c = pow(r, RSA_E, n)
    return MAGIC + c.to_bytes(nbytes(n), "big") + encrypt(kem_keys(r, n), data)


def open_blob(blob, pw_keys, private):
    """-> bytes or None. Handles both the new (public key) and old (password) format."""
    if blob.startswith(MAGIC):
        if not private:
            return None
        n, d = private
        k = nbytes(n)
        c = int.from_bytes(blob[len(MAGIC):len(MAGIC) + k], "big")
        return decrypt(kem_keys(pow(c, d, n), n), blob[len(MAGIC) + k:])
    return decrypt(pw_keys, blob)


def public_key(info):
    return int(info["public_n"], 16) if info.get("public_n") else None


def private_key(info, pw_keys):
    if not info.get("private"):
        return None
    raw = decrypt(pw_keys, base64.b64decode(info["private"]))
    if raw is None:
        return None
    j = json.loads(raw)
    return int(j["n"], 16), int(j["d"], 16)


def add_key_pair(info, pw_keys):
    print("Making the lock key (once, a few seconds)...")
    n, d = new_key_pair()
    info["public_n"] = format(n, "x")
    info["private"] = base64.b64encode(
        encrypt(pw_keys, json.dumps({"n": format(n, "x"), "d": format(d, "x")}).encode())).decode()
    save_info(info)


# ================================================================ vault info + try counter

def load_info():
    if VAULT_INFO.exists():
        return json.loads(VAULT_INFO.read_text(encoding="utf-8"))
    return None


def save_info(info):
    VAULT.mkdir(exist_ok=True)
    VAULT_INFO.write_text(json.dumps(info, indent=2), encoding="utf-8")


def state_copy_path(info):
    return STATE_DIR / (info["salt"][:16].replace("/", "_").replace("+", "-") + ".json")


def load_tries(info):
    """Merge both copies of the counter, keeping the stricter one."""
    tries = {"fails": info.get("fails", 0), "locked_until": info.get("locked_until"),
             "deadline": info.get("deadline")}
    try:
        other = json.loads(state_copy_path(info).read_text(encoding="utf-8"))
        tries["fails"] = max(tries["fails"], other.get("fails", 0))
        if other.get("locked_until") and (not tries["locked_until"]
                                          or other["locked_until"] > tries["locked_until"]):
            tries["locked_until"] = other["locked_until"]
        if other.get("deadline") and (not tries["deadline"]
                                      or other["deadline"] < tries["deadline"]):  # earlier = stricter
            tries["deadline"] = other["deadline"]
    except (OSError, ValueError):
        pass
    return tries


def save_tries(info, tries):
    info.update(tries)
    save_info(info)
    try:
        STATE_DIR.mkdir(parents=True, exist_ok=True)
        state_copy_path(info).write_text(json.dumps(tries), encoding="utf-8")
    except OSError:
        pass


def locked_out(tries):
    if tries["locked_until"]:
        until = dt.datetime.fromisoformat(tries["locked_until"])
        if dt.datetime.now() < until:
            return until
    return None


CLEAR = {"fails": 0, "locked_until": None, "deadline": None}


def block(info, why):
    until = dt.datetime.now() + LOCKOUT
    save_tries(info, {"fails": 0, "locked_until": until.isoformat(timespec="seconds"), "deadline": None})
    print(f"\n{why} BLOCKED for 24 hours - until {until:%d-%m-%Y %I:%M %p}.")


def read_password_timed(seconds):
    """Read a password while showing a live countdown -> text, or None when time runs out."""
    end = dt.datetime.now() + dt.timedelta(seconds=seconds)
    try:
        import msvcrt
        console = sys.stdin is not None and sys.stdin.isatty()
    except ImportError:
        console = False
    if not console:  # no live console (tests / other systems): plain prompt, time checked after
        pw = getpass.getpass(f"Password ({int(seconds)} s left): ")
        return pw if dt.datetime.now() < end else None

    typed = []
    shown = None
    while True:
        left = (end - dt.datetime.now()).total_seconds()
        if left <= 0:
            sys.stdout.write("\r" + " " * 60 + "\r")
            return None
        line = f"\rPassword - {int(left) + 1:2d} s left: " + "*" * len(typed)
        if line != shown:
            sys.stdout.write(line)
            sys.stdout.flush()
            shown = line
        if not msvcrt.kbhit():
            msvcrt_sleep()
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
        elif ch in ("\x00", "\xe0"):  # arrow / function key: ignore its second half
            msvcrt.getwch()
        else:
            typed.append(ch)


def msvcrt_sleep():
    import time
    time.sleep(0.05)


def ask_password(info):
    """Ask until right -> keys; None when blocked (3 wrong, or the 30-second countdown ran out)."""
    tries = load_tries(info)
    until = locked_out(tries)
    if until:
        print(f"BLOCKED - too many wrong passwords. Try again after {until:%d-%m-%Y %I:%M %p}.")
        return None
    if tries["locked_until"]:  # the 24 hours are over
        tries = dict(CLEAR)
        save_tries(info, tries)

    salt = base64.b64decode(info["salt"])
    check = base64.b64decode(info["check"])
    while True:
        if tries["deadline"]:  # countdown running (also after the window was closed and opened again)
            left = (dt.datetime.fromisoformat(tries["deadline"]) - dt.datetime.now()).total_seconds()
            pw = read_password_timed(left) if left > 0 else None
            if pw is None:
                block(info, f"Time is over - the right password was not typed within {GRACE_SECONDS} seconds.")
                return None
        else:
            pw = getpass.getpass("Password: ")
        keys = derive_keys(pw, salt)
        if decrypt(keys, check) == b"ok":
            save_tries(info, dict(CLEAR))
            return keys
        tries["fails"] += 1
        left = MAX_TRIES - tries["fails"]
        if left <= 0:
            block(info, "Wrong password 3 times.")
            return None
        if not tries["deadline"]:
            tries["deadline"] = (dt.datetime.now() + dt.timedelta(seconds=GRACE_SECONDS)).isoformat()
            print(f"Wrong password! Type the right password within {GRACE_SECONDS} seconds,"
                  " or everything is BLOCKED for 24 hours.")
        save_tries(info, tries)
        print(f"Wrong password. {left} {'try' if left == 1 else 'tries'} left.")


def new_password():
    print("No password set yet - choose one (you need it to unlock the code and to run Repair).")
    while True:
        pw = getpass.getpass("New password: ")
        if len(pw) < 4:
            print("Use at least 4 characters.")
            continue
        if getpass.getpass("Type it again: ") != pw:
            print("They don't match, try again.")
            continue
        salt = secrets.token_bytes(16)
        keys = derive_keys(pw, salt)
        info = {"salt": base64.b64encode(salt).decode(),
                "check": base64.b64encode(encrypt(keys, b"ok")).decode(),
                "fails": 0, "locked_until": None}
        save_info(info)
        return info, keys


# ================================================================ lock / unlock

def sources():
    return sorted(p for p in HERE.glob("*.py") if p.name != SELF)


def lock():
    files = sources()
    if not files:
        print("Nothing to lock - no .py files here (already locked?).")
        return 0

    info = load_info()
    if not info:
        info, keys = new_password()
        add_key_pair(info, keys)
    elif not public_key(info):
        print("One-time update: type your password once more.")
        print("After this, lock.bat never asks for the password again.")
        keys = ask_password(info)
        if not keys:
            return 1
        add_key_pair(info, keys)
    n = public_key(info)

    # Compile everything first: a syntax error stops here with nothing changed.
    for src in files:
        try:
            py_compile.compile(str(src), cfile=str(src.with_suffix(".pyc")), doraise=True)
        except py_compile.PyCompileError as e:
            print(f"Can't compile {src.name} - fix it first, nothing was locked:\n{e.msg}")
            return 1

    VAULT.mkdir(exist_ok=True)
    for src in files:
        data = src.read_bytes()
        blob = lock_blob(n, data)
        if not blob.startswith(MAGIC) or len(blob) != len(MAGIC) + nbytes(n) + 48 + len(data):
            print(f"Encryption check failed for {src.name} - stopped, the .py was kept.")
            return 1
        target = VAULT / (src.name + ".enc")
        tmp = target.with_suffix(".enc.tmp")
        tmp.write_bytes(blob)
        os.replace(tmp, target)
        src.unlink()
        print(f"  locked  {src.name}")

    shutil.rmtree(HERE / "__pycache__", ignore_errors=True)
    print(f"\nLocked {len(files)} files. The programs still run; use unlock.bat (password) to view or edit.")
    return 0


def unlock():
    info = load_info()
    if not info:
        print("This folder has never been locked.")
        return 1
    blobs = sorted(VAULT.glob("*.py.enc"))
    if not blobs:
        print("The vault is empty.")
        return 1
    keys = ask_password(info)
    if not keys:
        return 1
    private = private_key(info, keys)

    for blob in blobs:
        dst = HERE / blob.name[:-len(".enc")]
        data = open_blob(blob.read_bytes(), keys, private)
        if data is None:
            print(f"  damaged {blob.name} - skipped")
            continue
        if dst.exists() and dst.read_bytes() != data:
            print(f"  kept    {dst.name} (already here and different - not overwritten)")
            continue
        dst.write_bytes(data)
        print(f"  opened  {dst.name}")

    if not public_key(info):  # old vault: set up password-free locking now
        add_key_pair(info, keys)
    print("\nThe .py files are back. Run lock.bat again when you finish editing (no password needed).")
    return 0


def check():
    """Only ask the password - for Repair.bat."""
    info = load_info()
    if not info:
        print("No password set for this folder yet - run lock.bat first to choose one.")
        return 1
    return 0 if ask_password(info) else 1


def status():
    info = load_info()
    if not info:
        print("Not locked yet - run lock.bat to set a password.")
        return 0
    open_files = [p.name for p in sources()]
    print("Unlocked (.py files are visible): " + ", ".join(open_files) if open_files
          else "Locked - only .pyc files are here.")
    print("lock.bat needs no password." if public_key(info)
          else "lock.bat will ask the password once more (one-time update).")
    tries = load_tries(info)
    until = locked_out(tries)
    if until:
        print(f"Password blocked until {until:%d-%m-%Y %I:%M %p}.")
    else:
        print(f"Password tries left: {MAX_TRIES - tries['fails']}")
    return 0


if __name__ == "__main__":
    command = sys.argv[1] if len(sys.argv) > 1 else ""
    actions = {"lock": lock, "unlock": unlock, "check": check, "status": status}
    if command not in actions:
        print(__doc__)
        sys.exit(2)
    try:
        sys.exit(actions[command]())
    except KeyboardInterrupt:
        print("\nCancelled.")
        sys.exit(1)
