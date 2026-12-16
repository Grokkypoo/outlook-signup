"""outlook-signup: create Outlook/Microsoft accounts end to end and register them.

Per account: generate a persona and an @outlook.com address, open a fresh AgentDeez profile with a CDP
port, walk Microsoft's signup wizard (email, password, name and birthdate, prove-you're-human captcha,
identity verification), answer the identity check with an alternate-email code read from the inbox (a fresh
Firefox Relay mask from outlook-control receives it), then register the account in outlook-control
(platform=outlook, password encrypted there) and keep the browser profile under the account's name.
A phone-only gate is useless like Discord's phone lock: the batch logs it, deletes the Relay mask, and
stops after --max-gated of them in a row.
"""

from __future__ import annotations

import argparse
import contextlib
import fcntl
import json
import os
import random
import re
import secrets
import select
import shutil
import signal
import socket
import string
import subprocess
import sys
import time
import urllib.request
from datetime import datetime
from pathlib import Path

HOME = Path.home()
STACK = HOME / "stack"
AGENTDEEZ = Path(os.environ.get("AGENTDEEZ_ROOT", STACK / "agent-tools" / "agentdeez"))
OUTLOOK = Path(os.environ.get("OUTLOOK_AUTOMATION_ROOT", STACK / "agent-tools" / "outlook-control"))
FFVPN = STACK / "bin" / "ffvpn"
CHROME = Path(os.environ.get("OUTLOOK_SIGNUP_CHROME",
                            HOME / ".local" / "opt" / "google-chrome-deb" / "root" / "opt" / "google" / "chrome" / "chrome"))
VPN_ROTATION = ["US", "DE", "JP", "AU", "AR", "ZA"]
VPN_TZ = {"US": "America/Los_Angeles", "REC": "America/Los_Angeles", "DE": "Europe/Berlin", "JP": "Asia/Tokyo",
          "AU": "Australia/Sydney", "AR": "America/Argentina/Buenos_Aires", "ZA": "Africa/Johannesburg"}
STATE = Path(os.environ.get("OUTLOOK_SIGNUP_HOME", HOME / ".local" / "share" / "outlook-signup"))
RUNS = STATE / "runs.jsonl"
LOGS = STATE / "logs"
PROFILES = HOME / ".config"
SIGNUP_URL = os.environ.get("OUTLOOK_SIGNUP_URL", "https://signup.live.com/signup?mkt=en-US")
MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August",
          "September", "October", "November", "December"]
DOMAINS = ("outlook.com", "hotmail.com")

# Exit codes
OK, SOME_FAILED, HALTED, SETUP = 0, 1, 2, 4

CAPTCHA_FRAMES = ("arkoselabs", "funcaptcha", "hcaptcha", "recaptcha", "geetest", "turnstile")

TAKEN_TEXT = ("already exists", "already has", "already taken", "is taken", "choose another",
              "not available", "someone else is using", "that username", "try another one")
SUCCESS_URL_BITS = ("outlook.live.com/mail", "account.microsoft.com", "outlook.office.com/mail")


def log(msg: str) -> None:
    print(f"[{time.strftime('%H:%M:%S')}] {msg}", flush=True)


# ── personas, addresses, passwords ─────────────────────────────────────────────────────────────────────────

FIRST = ("alex jordan taylor casey riley morgan jamie avery quinn rowan sam drew blake cameron devin eli "
         "finn gabe harper ivy jade kai leo mia nora owen piper reese sage theo uma vince wes zoe luca maya "
         "nico ruby ezra lila milo cora jude remy tess ari bea cole dani emmy gus hana iris jack kira "
         "owen elena marcus sofia ethan lena ryan").split()
LAST = ("smith johnson brown miller davis wilson moore taylor anderson thomas jackson white harris martin "
        "thompson garcia martinez robinson clark rodriguez lewis lee walker hall allen young hernandez king "
        "wright lopez hill scott green adams baker gonzalez nelson hill carter mitchell perez roberts turner "
        "phillips campbell parker evans edwards collins stewart sanchez morris rogers reed cook morgan bell "
        "murphy bailey rivera cooper richardson cox howard ward torres peterson gray ramirez james watson "
        "brooks kelly sanders price barnes ross henderson coleman jenkins perry powell long".split())
WORDS = ("moon fox pixel echo frost ember nova drift river cloud maple comet sky jelly mango peach rain zen "
         "orbit harbor willow cedar birch").split()


def generate_password(length: int = 16) -> str:
    """Microsoft-compliant: mixed case, a digit and a symbol, no spaces."""
    symbols = "!@#$%^*-_"
    alphabet = string.ascii_letters + string.digits + symbols
    while True:
        pw = "".join(secrets.choice(alphabet) for _ in range(length))
        if (any(c.islower() for c in pw) and any(c.isupper() for c in pw)
                and any(c.isdigit() for c in pw) and any(c in symbols for c in pw)):
            return pw


def valid_username(u: str) -> bool:
    return bool(re.fullmatch(r"[a-z][a-z0-9._]{2,29}[a-z0-9]", u)) and ".." not in u and not u.endswith(".")


def username_for(first: str, last: str, rng: random.Random) -> str:
    """An address local-part a person would pick, e.g. nora.comet82 or marcuslee1991."""
    f, l = first.lower(), last.lower()
    styles = [
        lambda: f"{f}.{l}",
        lambda: f"{f}{l}",
        lambda: f"{f[0]}{l}",
        lambda: f"{f}.{l[0]}",
        lambda: f"{f}{rng.choice(WORDS)}",
        lambda: f"{f}.{rng.choice(WORDS)}",
        lambda: f"{rng.choice(WORDS)}{f}",
    ]
    base = rng.choice(styles)()
    if rng.random() < 0.55:
        base += str(rng.choice([rng.randint(2, 99), rng.randint(1970, 2005)]))
    base = re.sub(r"[^a-z0-9._]", "", base)[:30].strip(".")
    if not valid_username(base):
        base = f"{f}{l}{rng.randint(10, 99)}"[:30]
    return base


def make_persona(rng: random.Random | None = None, domain: str = "outlook.com",
                 username: str | None = None) -> dict:
    rng = rng or random.Random()
    first, last = rng.choice(FIRST), rng.choice(LAST)
    local = username or username_for(first, last, rng)
    year = datetime.now().year - rng.randint(19, 50)
    return {
        "first_name": first.capitalize(),
        "last_name": last.capitalize(),
        "username": local,
        "email": f"{local}@{domain}",
        "domain": domain,
        "birthdate": (rng.choice(MONTHS), str(rng.randint(1, 28)), str(year)),
        "country": "United States",
    }


def is_taken(text: str) -> bool:
    low = text.lower()
    return any(s in low for s in TAKEN_TEXT)


def is_phone_gate(text: str, has_tel_input: bool) -> bool:
    low = text.lower()
    if not has_tel_input:
        return False
    return "phone number" in low and ("text" in low or "verify" in low or "code" in low)


# ── outlook-control ────────────────────────────────────────────────────────────────────────────────────────

def outlook(*args: str, timeout: int = 60) -> dict:
    py = OUTLOOK / ".venv" / "bin" / "python"
    res = subprocess.run([str(py), "-m", "outlook_automation", *args], cwd=OUTLOOK, capture_output=True,
                         text=True, timeout=timeout)
    if res.returncode != 0:
        raise RuntimeError(f"outlook_automation {args[0]} failed: {(res.stderr or res.stdout).strip()[-300:]}")
    return json.loads(res.stdout)


def reserve_alt_email(agent: str) -> dict:
    """A fresh Relay mask to receive Microsoft's identity-verification code."""
    return outlook("signup", "--agent", agent, "--platform", "outlook-verify",
                   "--sender-hint", "microsoft", "--relay")


def register_account(agent: str, persona: dict, password: str, alt_email: str) -> int:
    month, day, year = persona["birthdate"]
    notes = (f"{persona['first_name']} {persona['last_name']}; born {year}-{MONTHS.index(month) + 1:02d}-{int(day):02d}; "
             f"{persona['country']}; alternate email {alt_email}; created by outlook-signup")
    out = outlook("accounts", "create", "--agent", agent, "--platform", "outlook",
                  "--email", persona["email"], "--password", password,
                  "--username", f"{persona['first_name']} {persona['last_name']}",
                  "--sender-hint", "microsoft", "--notes", notes)
    return int(out["id"])


def wait_for_code(mask_account_id: int, timeout: int) -> str | None:
    found = outlook("wait-verification", str(mask_account_id), "--timeout", str(timeout),
                    "--sender-hint", "microsoft", timeout=timeout + 60)
    codes = [c.replace(" ", "").replace("-", "") for c in found.get("codes", [])]
    codes = [c for c in codes if c.isdigit()]
    return codes[0] if found.get("found") and codes else None


# ── AgentDeez / Chrome launch, ffvpn ───────────────────────────────────────────────────────────────────────

def free_port(start: int = 9340) -> int:
    for port in range(start, start + 60):
        with socket.socket() as s:
            try:
                s.bind(("127.0.0.1", port))
                return port
            except OSError:
                continue
    raise RuntimeError("no free CDP port in 9340-9399")


def launch_agentdeez(profile: Path, port: int, url: str, proxy: str | None, display: str, logfile: Path,
                     tz: str | None = None):
    env = {**os.environ, **({"TZ": tz} if tz else {}), "DISPLAY": display, "AGENTDEEZ_REMOTE_DEBUG": "1",
           "AGENTDEEZ_CDP_PORT": str(port), "AGENTDEEZ_PROFILE_DIR": str(profile),
           "AGENTDEEZ_TOKEN_FILES": "0", "AGENTDEEZ_FROM_SOURCE": "1"}
    for k in ("AGENTDEEZ_SIGNUP_PLATFORM", "AGENTDEEZ_ACCOUNT_ID", "DISCORD_TOKEN"):
        env.pop(k, None)
    cmd = [str(AGENTDEEZ / "node_modules" / ".bin" / "electron"), ".", url, "--disable-dev-shm-usage"]
    if proxy:
        cmd += [f"--proxy-server={proxy}", "--force-webrtc-ip-handling-policy=disable_non_proxied_udp"]
    with logfile.open("w") as out:
        proc = subprocess.Popen(cmd, cwd=AGENTDEEZ, env=env, stdout=out, stderr=subprocess.STDOUT,
                                stdin=subprocess.DEVNULL, start_new_session=True)
    for _ in range(60):
        with contextlib.suppress(Exception):
            urllib.request.urlopen(f"http://127.0.0.1:{port}/json/version", timeout=1).read()
            return proc
        time.sleep(0.5)
    stop_proc(proc)
    raise RuntimeError(f"AgentDeez did not open CDP port {port}; see {logfile}")


def launch_chrome(pw, profile: Path, proxy: str | None, display: str, tz: str | None):
    profile.mkdir(parents=True, exist_ok=True)
    env = {**os.environ, "DISPLAY": display, **({"TZ": tz} if tz else {})}
    flags = ["--window-position=0,0", "--window-size=1280,800", "--password-store=basic", "--no-first-run",
             "--no-default-browser-check"]
    if proxy:
        flags.append("--force-webrtc-ip-handling-policy=disable_non_proxied_udp")
    return pw.chromium.launch_persistent_context(
        str(profile), executable_path=str(CHROME), headless=False, no_viewport=True, env=env, args=flags,
        proxy={"server": proxy} if proxy else None)


def start_vpn(country: str, logfile: Path, timeout: float = 30.0) -> tuple[subprocess.Popen, dict]:
    with logfile.open("w") as err:
        proc = subprocess.Popen([str(FFVPN), "serve", "--country", country], stdout=subprocess.PIPE,
                                stderr=err, stdin=subprocess.DEVNULL, text=True, start_new_session=True)
    try:
        ready, _, _ = select.select([proc.stdout], [], [], timeout)
        if not ready:
            raise TimeoutError(f"ffvpn serve timed out after {timeout:.0f}s; see {logfile}")
        line = proc.stdout.readline()
        if not line:
            proc.wait(timeout=5)
            raise RuntimeError(f"ffvpn serve exited ({proc.returncode}); see {logfile} (signed out? `ffvpn login`)")
        info = json.loads(line)
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({"https": f"http://127.0.0.1:{info['port']}"}))
        info["ip"] = opener.open("https://api.ipify.org", timeout=20).read().decode().strip()
        return proc, info
    except Exception:
        stop_proc(proc)
        raise


def stop_proc(proc) -> None:
    with contextlib.suppress(ProcessLookupError):
        os.killpg(proc.pid, signal.SIGTERM)
    try:
        proc.wait(timeout=10)
    except subprocess.TimeoutExpired:
        with contextlib.suppress(ProcessLookupError):
            os.killpg(proc.pid, signal.SIGKILL)


# ── human input (real X11 pointer/keyboard, as in discord-signup) ──────────────────────────────────────────

class Human:
    def __init__(self, page, display: str) -> None:
        from captcha_solve.cli import x11_for

        self.page = page
        self.inp, self.h = x11_for(page, display)

    def pause(self, lo: float, hi: float) -> None:
        time.sleep(random.uniform(lo, hi))

    def wander(self, seconds: float) -> None:
        end = time.monotonic() + seconds
        vw, vh = self.page.evaluate("() => [innerWidth, innerHeight]")
        while time.monotonic() < end:
            self.h.move(self.page, (random.uniform(0.25, 0.75) * vw, random.uniform(0.2, 0.8) * vh))
            self.pause(0.6, 2.2)

    def point_in(self, loc) -> tuple[float, float]:
        box = loc.bounding_box(timeout=15_000)
        if not box:
            raise RuntimeError("element has no box")
        return (box["x"] + box["width"] * random.uniform(0.3, 0.7),
                box["y"] + box["height"] * random.uniform(0.35, 0.65))

    def click(self, loc) -> None:
        self.h.click(self.page, self.point_in(loc))
        self.pause(0.15, 0.45)

    def type(self, text: str) -> None:
        from captcha_solve.x11 import type_human

        type_human(self.inp, text, self.h.motion)
        self.pause(0.2, 0.6)


def fill(page, human, loc, value: str) -> None:
    if human:
        human.click(loc)
        loc.evaluate("el => { el.focus(); el.select && el.select(); }")
        human.type(value)
    else:
        loc.fill(value)
        time.sleep(0.3)


def click_next(page, human) -> bool:
    for name in ("Next", "Create account", "Verify", "Continue"):
        btn = page.get_by_role("button", name=name, exact=True)
        if btn.count() and btn.first.is_visible():
            (human.click(btn.first) if human else btn.first.click())
            time.sleep(1.2)
            return True
    return False


def visible_inputs(page):
    out = []
    for loc in page.locator("input:visible").all():
        with contextlib.suppress(Exception):
            out.append((loc, (loc.get_attribute("type") or "text").lower(),
                        (loc.get_attribute("autocomplete") or "").lower(),
                        (loc.get_attribute("name") or "").lower()))
    return out


def body_text(page) -> str:
    with contextlib.suppress(Exception):
        return page.inner_text("body")
    return ""


def has_captcha(page) -> bool:
    with contextlib.suppress(Exception):
        return any(any(k in f.url.lower() for k in CAPTCHA_FRAMES) for f in page.frames)
    return False


CAPTCHA_GONE_JS = """() => ![...document.querySelectorAll('iframe')].some(f => {
  const r = f.getBoundingClientRect(); const s = (f.src || '') + (f.title || '');
  return r.width > 80 && r.height > 60 && /captcha|arkose|funcaptcha|challenge/i.test(s); })"""
# Arkose/FunCaptcha frames are cross-origin subframes, not same-document iframes; the frame-URL check in
# has_captcha() is the primary detector, this is a fallback for same-page challenges.


def solve_captcha(page, mouse: str, timeout: int = 90, method: str = "model", display: str = ":77",
                  manual_wait: int = 600, humanizer=None) -> bool:
    if method == "manual":
        log(f"  solve the captcha by hand: https://cg-linux.tail0a98a8.ts.net:8775 (waiting up to {manual_wait} s)")
        end, gone = time.monotonic() + manual_wait, 0
        time.sleep(5)
        while time.monotonic() < end:
            with contextlib.suppress(Exception):
                gone = gone + 1 if not has_captcha(page) else 0
                if gone >= 3:
                    return True
            time.sleep(2)
        return not has_captcha(page)
    from captcha_solve.cli import solver_config, x11_for
    from captchakraken import PageSolver

    inp = None
    if mouse == "x11" and humanizer is None:
        inp, humanizer = x11_for(page, display)
    trace = LOGS / f"{time.strftime('%Y%m%d-%H%M%S')}-captcha.log"
    try:
        with trace.open("w") as tf, contextlib.redirect_stdout(tf):
            return PageSolver(solver_config(mouse, timeout, humanizer)).solve(page).is_solved
    finally:
        if inp is not None:
            with contextlib.suppress(Exception):
                inp.close()


# ── Microsoft signup wizard ────────────────────────────────────────────────────────────────────────────────

def pick_option(page, label: str, wanted: str, human) -> bool:
    """One Fluent dropdown: a native <select> if present, else a combobox + listbox option."""
    for sel in page.locator("select").all():
        with contextlib.suppress(Exception):
            lab = (sel.get_attribute("aria-label") or "") + (sel.get_attribute("name") or "")
            if label.lower() in lab.lower():
                sel.select_option(label=wanted)
                return True
    trigger = page.get_by_role("combobox", name=re.compile(label, re.I)).first
    if not trigger.count():
        trigger = page.locator(f'[aria-label*="{label}" i]').first
    if trigger.count():
        (human.click(trigger) if human else trigger.click())
        time.sleep(0.6)
        opt = page.get_by_role("option", name=wanted, exact=True).first
        if not opt.count():
            opt = page.get_by_text(wanted, exact=True).last
        if opt.count():
            (human.click(opt) if human else opt.click())
            time.sleep(0.4)
            return True
    return False


def _input_matching(page, *patterns: str):
    """First visible input whose name/aria-label/placeholder/autocomplete matches any pattern."""
    for loc, t, ac, name in visible_inputs(page):
        hay = " ".join(filter(None, [name, ac, loc.get_attribute("aria-label") or "",
                                     loc.get_attribute("placeholder") or "",
                                     loc.get_attribute("id") or ""])).lower()
        if any(re.search(p, hay) for p in patterns):
            return loc
    return None


def fill_details(page, persona: dict, human) -> None:
    # Name fields resolved by their real <label> (Fluent puts no text in placeholder/aria attributes).
    for pattern, value in ((r"first name", persona["first_name"]), (r"last name", persona["last_name"])):
        loc = page.get_by_label(re.compile(pattern, re.I)).first
        if loc.count() and loc.is_visible():
            fill(page, human, loc, value)
            continue
        loc = _input_matching(page, pattern.replace(" ", ".?"), pattern.replace(" ", "-"))
        if loc is not None:
            fill(page, human, loc, value)
    # Leave the marketing opt-in unchecked.
    for cb in page.locator('input[type="checkbox"]:visible').all():
        with contextlib.suppress(Exception):
            if cb.is_checked():
                (human.click(cb) if human else cb.click())
    month, day, year = persona["birthdate"]
    # Year is a text box on this page; Month/Day are dropdowns.
    year_loc = page.get_by_label(re.compile(r"year", re.I)).first
    if year_loc.count() and year_loc.is_visible():
        fill(page, human, year_loc, year)
    else:
        year_loc = _input_matching(page, r"bday-year", r"\byear\b")
        if year_loc is not None:
            fill(page, human, year_loc, year)
    for label, value in (("Month", month), ("Day", day)):
        pick_option(page, label, value, human)
        time.sleep(0.3)


def choose_email_option(page, human) -> bool:
    """On the identity step, prefer the alternate-email route over texting a phone."""
    for pat in ("email", "Use an email", "Email address"):
        cand = page.get_by_role("option", name=re.compile(pat, re.I)).first
        if cand.count() and cand.is_visible():
            (human.click(cand) if human else cand.click())
            time.sleep(0.5)
            return True
        cand = page.get_by_text(re.compile(rf"^{pat}$", re.I)).first
        if cand.count() and cand.is_visible():
            (human.click(cand) if human else cand.click())
            time.sleep(0.5)
            return True
    return False


def run_wizard(page, persona: dict, password: str, alt: dict, cap: dict, human, args) -> str:
    """Walk the wizard. Returns a status: created, phone-gated, captcha-failed, taken,
    code-failed, dry-run-filled, or stuck."""
    rng = random.Random()
    tried_captcha_for: set[str] = set()
    filled = False  # email step submitted OK at least once
    email_tries = 0
    details_tries = 0
    for _step in range(30):
        text = body_text(page)
        url = page.url
        if any(b in url for b in SUCCESS_URL_BITS) and "signup.live.com" not in url:
            time.sleep(3)
            # Account home / inbox reached; a "stay signed in" prompt may precede it.
            return "created"
        if "account creation has been blocked" in text.lower() or "unusual activity" in text.lower():
            return "blocked"
        if "lets you in" in text.lower() or ("welcome" in text.lower() and "microsoft account" in text.lower()
                                             and not visible_inputs(page)):
            return "created"

        if has_captcha(page):
            key = url + text[:40]
            if key in tried_captcha_for:
                return "captcha-failed"
            tried_captcha_for.add(key)
            if human:
                human.wander(random.uniform(2, 5))
            if not solve_captcha(page, **cap):
                return "captcha-failed"
            time.sleep(2)
            continue

        inputs = visible_inputs(page)
        types = [t for _, t, _, _ in inputs]

        # Identity-verification code entry (6 digits, or split boxes).
        code_loc = next((loc for loc, t, ac, _ in inputs
                         if ac == "one-time-code" or "otp" in (loc.get_attribute("name") or "").lower()
                         or (loc.get_attribute("inputmode") or "") == "numeric"), None)
        if code_loc is not None and ("code" in text.lower() or "verify" in text.lower()):
            code = wait_for_code(alt["account_id"], args.mail_wait)
            if not code:
                return "code-failed"
            fill(page, human, code_loc, code)
            click_next(page, human)
            time.sleep(3)
            continue

        # Identity choice: alternate email vs phone text.
        low = text.lower()
        if ("verify your identity" in low or "security info" in low or "how would you like" in low) \
                and "birthdate" not in low and "first name" not in low:
            if is_phone_gate(text, "tel" in types) and not choose_email_option(page, human):
                return "phone-gated"
            email_loc = next((loc for loc, t, ac, _ in inputs if t == "email"), None)
            if email_loc is not None:
                fill(page, human, email_loc, alt["email"])
                click_next(page, human)
                time.sleep(3)
                continue
            if "tel" in types:
                return "phone-gated"
            time.sleep(2)
            continue

        if "tel" in types and is_phone_gate(text, True):
            return "phone-gated"

        # Password step.
        pass_loc = next((loc for loc, t, ac, _ in inputs if t == "password"), None)
        if pass_loc is not None:
            fill(page, human, pass_loc, password)
            if args.dry_run:
                return "dry-run-filled"
            click_next(page, human)
            time.sleep(2)
            continue

        # Details step (country + birthdate here; name fields if the flow shows them).
        if any("given-name" == ac or "family-name" == ac for _, _, ac, _ in inputs) \
                or "add some details" in low or "add your name" in low or "country/region" in low \
                or "birthdate" in low or ("first name" in low and "last name" in low) \
                or ("month" in low and "day" in low and "year" in low and filled):
            details_tries += 1
            if details_tries > 5:
                return "details-failed"
            fill_details(page, persona, human)
            click_next(page, human)
            time.sleep(2)
            continue

        # Email step (first page). Re-entered after a taken error even if filled was set.
        email_loc = next((loc for loc, t, ac, name in inputs
                          if t == "email" or ac == "username" or name in ("membername", "email")), None)
        if email_loc is not None and (not filled or is_taken(text)):
            if email_tries >= 6:
                return "taken"
            # Domain dropdown (@outlook.com / @hotmail.com) if the page offers one.
            has_domain_pick = page.locator("select").count() > 0 or \
                page.get_by_role("combobox").count() > 0
            value = persona["username"] if has_domain_pick else persona["email"]
            if has_domain_pick:
                pick_option(page, "domain", "@" + persona["domain"], human) or \
                    pick_option(page, persona["domain"], "@" + persona["domain"], human)
            fill(page, human, email_loc, value)
            click_next(page, human)
            email_tries += 1
            time.sleep(2)
            if is_taken(body_text(page)):
                new_local = username_for(persona["first_name"].lower(), persona["last_name"].lower(), rng)
                persona["username"], persona["email"] = new_local, f"{new_local}@{persona['domain']}"
                log(f"  address taken; retrying as {persona['email']}")
                filled = False
                continue
            filled = True
            continue

        if human:
            human.wander(1.5)
        time.sleep(2)
    return "created" if any(b in page.url for b in SUCCESS_URL_BITS) else "stuck"


# ── one account ────────────────────────────────────────────────────────────────────────────────────────────

def create_one(args, n: int) -> dict:
    from captcha_solve.cli import sync_playwright

    stamp = time.strftime("%Y%m%d-%H%M%S")
    entry: dict = {"ts": stamp, "n": n, "status": "started"}
    rng = random.Random()
    persona = make_persona(rng, domain=args.domain,
                           username=args.username if n == 1 and args.username else None)
    password = generate_password()
    alt = None
    acct_id = None
    if not args.dry_run:
        alt = reserve_alt_email(args.agent)
        entry["alt_email_account_id"] = alt["account_id"]
        acct_id = register_account(args.agent, persona, password, alt["email"])
        persona_outlook_id = acct_id
    else:
        alt = {"account_id": 0, "email": "dry-run@invalid"}
        persona_outlook_id = 0
    entry.update(email=persona["email"], outlook_account_id=persona_outlook_id)
    profile = PROFILES / f"AgentDeez-outlook-signup-{stamp}"
    port = free_port()
    proxy, vpn, tz = args.proxy, None, None
    if not proxy and args.vpn != "off":
        country = VPN_ROTATION[(n - 1) % len(VPN_ROTATION)] if args.vpn == "auto" else args.vpn
        try:
            vpn, info = start_vpn(country, LOGS / f"{stamp}-ffvpn.log")
        except Exception as e:
            entry.update(status="vpn-failed", error=f"{type(e).__name__}: {str(e)[:300]}")
            release(args, acct_id, alt)
            return entry
        proxy = f"http://127.0.0.1:{info['port']}"
        entry["vpn"] = {"country": info["country"], "ip": info["ip"]}
        tz = VPN_TZ.get(info["country"])
        log(f"  via Firefox VPN {info['country']} ({info['ip']})")
    proc = None
    if args.browser == "chrome":
        profile = STATE / "chrome-profiles" / stamp
    else:
        try:
            proc = launch_agentdeez(profile, port, SIGNUP_URL, proxy, args.display,
                                    LOGS / f"{stamp}-agentdeez.log", tz)
        except Exception:
            if vpn:
                stop_proc(vpn)
            raise
    entry["browser"] = args.browser
    keep_profile = False
    t0 = time.monotonic()
    try:
        with sync_playwright() as pw:
            if args.browser == "chrome":
                context = launch_chrome(pw, profile, proxy, args.display, tz)
                page = context.pages[0] if context.pages else context.new_page()
                page.goto(SIGNUP_URL, wait_until="domcontentloaded", timeout=60_000)
            else:
                browser = pw.chromium.connect_over_cdp(f"http://127.0.0.1:{port}", timeout=20_000)
                context = browser.contexts[0]
                page = next(p for p in context.pages if p.url.startswith("http"))
            try:
                human = None
                if args.input == "x11":
                    page.wait_for_load_state("domcontentloaded")
                    human = Human(page, args.display)
                    human.wander(random.uniform(3, 6))
                cap = {"mouse": "x11" if args.input == "x11" else args.mouse, "method": args.captcha,
                       "display": args.display, "manual_wait": args.manual_wait,
                       "humanizer": human.h if human else None}
                entry.update(input=args.input, captcha_method=args.captcha, domain=persona["domain"])
                status = run_wizard(page, persona, password, alt, cap, human, args)
                entry["email"] = persona["email"]  # may have changed on a taken retry
                entry["status"] = status
                if status == "created" and not args.dry_run:
                    # The address may have changed on a taken retry; keep the registry in sync.
                    outlook("accounts", "update", str(persona_outlook_id), "--email", persona["email"],
                            "--username", f"{persona['first_name']} {persona['last_name']}")
                    outlook("accounts", "set-status", str(persona_outlook_id), "active")
                    with contextlib.suppress(Exception):
                        outlook("accounts", "set-status", str(alt["account_id"]), "active")
                    keep_profile = True
                    entry["account"] = persona["email"].split("@")[0]
                    entry["profile"] = str(PROFILES / f"AgentDeez-outlook-{entry['account']}"
                                           if args.browser == "agentdeez"
                                           else profile.parent / entry["account"])
                elif status == "dry-run-filled":
                    keep_profile = False
                return entry
            finally:
                if human is not None:
                    with contextlib.suppress(Exception):
                        human.inp.close()
                if entry.get("status") not in ("created", "dry-run-filled"):
                    with contextlib.suppress(Exception):
                        shot = LOGS / f"{stamp}-{str(entry.get('status')).split()[0]}.png"
                        page.screenshot(path=str(shot))
                        entry["screenshot"] = str(shot)
    except Exception as e:
        entry["status"] = "error"
        entry["error"] = f"{type(e).__name__}: {str(e)[:300]}"
        return entry
    finally:
        entry["seconds"] = round(time.monotonic() - t0, 1)
        if proc:
            stop_proc(proc)
        if vpn:
            stop_proc(vpn)
        if keep_profile and entry.get("account"):
            dest = (PROFILES / f"AgentDeez-outlook-{entry['account']}" if args.browser == "agentdeez"
                    else profile.parent / entry["account"])
            with contextlib.suppress(OSError):
                profile.rename(dest)
        else:
            shutil.rmtree(profile, ignore_errors=True)
            if entry.get("status") not in ("created", "dry-run-filled", None):
                release(args, acct_id, alt)


def release(args, acct_id: int | None, alt: dict | None) -> None:
    """Give back reservations from a failed attempt: delete the Relay mask, mark entries failed."""
    if args.dry_run:
        return
    with contextlib.suppress(Exception):
        if alt and alt.get("account_id"):
            outlook("accounts", "retire", str(alt["account_id"]), "--delete-mask")
    with contextlib.suppress(Exception):
        if acct_id:
            outlook("accounts", "set-status", str(acct_id), "failed")


# ── batch ──────────────────────────────────────────────────────────────────────────────────────────────────

def record(entry: dict) -> None:
    STATE.mkdir(parents=True, exist_ok=True)
    with RUNS.open("a") as f:
        f.write(json.dumps(entry) + "\n")


def create(args) -> int:
    STATE.mkdir(parents=True, exist_ok=True)
    LOGS.mkdir(parents=True, exist_ok=True)
    lock = (STATE / "batch.lock").open("w")
    try:
        fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except BlockingIOError:
        print("outlook-signup: another batch is running (see `outlook-signup status`)", file=sys.stderr)
        return SETUP
    from captcha_solve.cli import server_down, server_up

    started_server = False
    created, failed, gated_streak, fail_streak = [], [], 0, 0
    code = OK
    try:
        if not args.dry_run and args.captcha != "manual":
            started_server, _ = server_up()
        for n in range(1, args.count + 1):
            log(f"account {n}/{args.count}")
            entry = create_one(args, n)
            record(entry)
            log(f"  {entry['status']}" + (f" as {entry.get('email')}" if entry.get("created") or entry.get("account") else "")
                + (f" ({entry.get('error')})" if entry.get("error") else ""))
            if entry["status"] == "created":
                created.append(entry)
                gated_streak = fail_streak = 0
            elif entry["status"] == "dry-run-filled":
                pass
            else:
                failed.append(entry)
                fail_streak += 1
                gated_streak = gated_streak + 1 if entry["status"] in ("phone-gated", "blocked") else 0
            if args.dry_run:
                break
            if gated_streak >= args.max_gated:
                log(f"stopping: {gated_streak} gated attempts in a row (phone gate or blocked). Microsoft is "
                    "flagging this IP or browser; wait hours, or try another --vpn location or --proxy.")
                code = HALTED
                break
            if fail_streak >= args.max_failures:
                log(f"stopping: {fail_streak} failures in a row")
                code = HALTED
                break
            if n < args.count:
                gap = args.gap * random.uniform(0.7, 1.3)
                log(f"  next in {gap:.0f} s")
                if started_server and gap >= 120:
                    server_down()
                    started_server = False
                    time.sleep(gap)
                    started_server, _ = server_up()
                else:
                    time.sleep(gap)
    finally:
        if started_server:
            server_down()
    summary = {"created": [{k: e.get(k) for k in ("account", "email", "outlook_account_id")}
                           for e in created],
               "failed": [{k: e.get(k) for k in ("status", "error", "email")} for e in failed]}
    print(json.dumps(summary) if args.json else
          f"created {len(created)}, failed {len(failed)}: " + ", ".join(e["account"] for e in created if e.get("account")))
    if code == OK and failed and not args.dry_run:
        code = SOME_FAILED
    return code


def detach(argv: list[str]) -> int:
    unit = f"outlook-signup-{time.strftime('%Y%m%d-%H%M%S')}"
    LOGS.mkdir(parents=True, exist_ok=True)
    logfile = LOGS / f"{unit}.log"
    exe = shutil.which("outlook-signup") or str(STACK / "bin" / "outlook-signup")
    rest = [a for a in argv if a != "--detach"]
    cmd = ["systemd-run", "--user", "--collect", f"--unit={unit}",
           f"--property=StandardOutput=append:{logfile}",
           f"--property=StandardError=append:{logfile}", exe, *rest]
    res = subprocess.run(cmd, capture_output=True, text=True)
    if res.returncode != 0:
        print(res.stderr.strip(), file=sys.stderr)
        return SETUP
    print(json.dumps({"unit": unit, "log": str(logfile)}))
    return OK


def status(n: int) -> int:
    rows = [json.loads(line) for line in RUNS.read_text().splitlines()] if RUNS.exists() else []
    for r in rows[-n:]:
        print(f"{r.get('ts')}  {r.get('status'):<16} {r.get('email') or '-':<32} {r.get('seconds', '-')} s"
              + (f"  {r.get('error')}" if r.get("error") else ""))
    units = subprocess.run(["systemctl", "--user", "list-units", "--no-legend", "outlook-signup-*"],
                           capture_output=True, text=True).stdout.strip()
    print("running:", units or "none")
    return OK


def main(argv: list[str] | None = None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    ap = argparse.ArgumentParser(prog="outlook-signup", description=__doc__.splitlines()[0])
    sub = ap.add_subparsers(dest="cmd", required=True)
    c = sub.add_parser("create", help="create accounts")
    c.add_argument("--count", type=int, default=1)
    c.add_argument("--domain", choices=list(DOMAINS), default="outlook.com",
                   help="address domain (default outlook.com)")
    c.add_argument("--username", help="local-part to use for the first account (random when omitted)")
    c.add_argument("--agent", default="outlook-signup", help="name recorded in outlook-control")
    c.add_argument("--gap", type=float, default=600, help="seconds between accounts, +-30%% jitter (default 600)")
    c.add_argument("--max-gated", type=int, default=2, help="stop after this many phone-gated in a row")
    c.add_argument("--max-failures", type=int, default=3, help="stop after this many failures in a row")
    c.add_argument("--mail-wait", type=int, default=240, help="seconds to wait for the verification code")
    c.add_argument("--input", choices=["x11", "cdp"], default=os.environ.get("OUTLOOK_SIGNUP_INPUT", "x11"),
                   help="x11: real X11 mouse and keyboard with human timing (default); cdp: instant fills")
    c.add_argument("--browser", choices=["agentdeez", "chrome"],
                   default=os.environ.get("OUTLOOK_SIGNUP_BROWSER", "agentdeez"),
                   help="agentdeez: a fresh AgentDeez (Electron) profile (default); chrome: official Google Chrome")
    c.add_argument("--captcha", choices=["model", "manual"],
                   default=os.environ.get("OUTLOOK_SIGNUP_CAPTCHA", "model"),
                   help="model: the local CaptchaKraken solver (default); manual: you solve it over noVNC")
    c.add_argument("--manual-wait", type=int, default=600, help="seconds to wait for a hand-solved captcha")
    c.add_argument("--mouse", choices=["human", "fast", "none"], default="none",
                   help="captcha clicks over CDP when --input cdp")
    c.add_argument("--vpn", default=os.environ.get("OUTLOOK_SIGNUP_VPN", "off"),
                   help="Firefox VPN location via ffvpn: auto (rotate " + "/".join(VPN_ROTATION)
                        + " per account), a country code, or off (default off: Microsoft gates VPN exits "
                        "far more often than the home line)")
    c.add_argument("--proxy", help="your own browser proxy instead of the VPN, e.g. socks5://127.0.0.1:1080")
    c.add_argument("--display", default=os.environ.get("OUTLOOK_SIGNUP_DISPLAY", ":77"),
                   help="X display for the browser (default :77, the AgentDeez noVNC viewer)")
    c.add_argument("--detach", action="store_true", help="run as a systemd user unit and return at once")
    c.add_argument("--dry-run", action="store_true",
                   help="fill the email and password steps, stop before submitting details (reserves nothing)")
    c.add_argument("--json", action="store_true")
    s = sub.add_parser("status", help="recent results and running batches")
    s.add_argument("-n", type=int, default=20)
    args = ap.parse_args(argv)
    if args.cmd == "status":
        return status(args.n)
    if args.detach:
        return detach(argv)
    return create(args)


if __name__ == "__main__":
    sys.exit(main())
