# outlook-signup

Creates Outlook / Microsoft accounts from start to finish and registers them, so "make me a few Outlook accounts" is one command:

```bash
outlook-signup create --count 5 --detach            # batch as a systemd user unit; returns at once
outlook-signup status                               # results so far and running batches
outlook-signup create --count 1 --json              # one account; prints its outlook-control id
outlook-signup create --dry-run                     # fill email + password, stop before details
```

Passwords are stored encrypted in [outlook-control](/home/CoolGuy/stack/agent-tools/outlook-control/README.md)'s registry (`platform=outlook`); get one with `outlook_automation credentials <id>`. This tool never prints a password. Exit codes: 0 all created, 1 some failed, 2 halted (phone gates or repeated failures), 4 setup error.

## What one account goes through

1. A persona is generated: a first/last name, a birthdate (age 19-50), and a plausible `@outlook.com` address (or `@hotmail.com` with `--domain`). A strong password is generated.
2. [outlook-control](/home/CoolGuy/stack/agent-tools/outlook-control/README.md) reserves a fresh Firefox Relay mask as the alternate email, and registers the new Outlook account (`accounts create --platform outlook`) with its password. If the address turns out taken and the wizard retries with a new one, the registry row is updated to match.
3. A fresh browser opens on display `:77`, so a human can watch on the noVNC viewer at port 8775. By default it's an AgentDeez profile (`~/.config/AgentDeez-outlook-signup-<time>`, CDP port from 9340 up). `--browser chrome` uses official Google Chrome instead. The tool attaches through Patchright, so the page can't see a driver.
4. The signup wizard at `signup.live.com` is walked step by step: email address (with a taken-address retry), password, name and birthdate, the prove-you're-human check, then identity verification. With `--input x11` (the default) it works like a person: real X11 pointer and keyboard, uneven timing. `--input cdp` fills instantly.
5. [captcha-solve](/home/CoolGuy/stack/agent-tools/captcha-solve/README.md) solves the robot check (Arkose/FunCaptcha, hCaptcha or reCAPTCHA) with the local model. `--captcha manual` waits for a person to solve it over noVNC instead.
6. Identity verification prefers the alternate-email route: the Relay mask from step 2 is entered, Microsoft mails a code to Coolguy's real Outlook inbox (Relay forwards it), outlook-control's `wait-verification` reads it back, and the tool enters it.
7. On success the profile is renamed `~/.config/AgentDeez-outlook-<local-part>`, the outlook-control entries (account + Relay mask) are marked `active`, and the run is logged.

The batch waits `--gap` seconds (600 by default, ±30%) between accounts, frees the GPU for the captcha model at the start and gives it back at the end, and only one batch runs at a time.

## Phone gates and blocks

Microsoft sometimes insists on texting a code to a real phone number, with no email option. That account is useless: the tool deletes its Relay mask, marks its registry entries `failed`, and after `--max-gated` gated attempts in a row (2 by default) it stops the batch so it doesn't burn the IP further. This is the Outlook analogue of discord-signup's phone locks; Google signup (`gsignup`) hits the same wall.

Microsoft also blocks outright with **Account creation has been blocked / unusual activity** when attempts come too fast from one IP and browser. The tool counts that as gated too.

### First live tests (2026-12-16, home IP, `--input x11`, model captcha unused yet)

| attempt | reached | result |
|---|---|---|
| `--dry-run` | password step filled | ok, reserved nothing |
| 1 | email step | address taken; retry bug (missed "already taken") looped until stuck. Fixed. |
| 2 | birthdate step | details filler mistook the Year box for a name field. Fixed. |
| 3 | name step | Fluent labels aren't input attributes; name inputs never found. Fixed with `get_by_label`. |
| 4 | past name | **Account creation has been blocked** (unusual activity), after 3 attempts in ~15 minutes from one IP. Blocked detection added. |

So the wizard walk through email, password, birthdate and name is proven live. What comes after the name step (robot check, alternate-email code, account home) is **not yet proven**: the block hit before any captcha appeared. Do not run rapid-fire attempts to test it; Microsoft flags the IP. The next test should be one attempt after a long quiet period, ideally `--captcha manual` with Coolguy watching, before any batch.

## Network

Unlike discord-signup, the default is `--vpn off` (the home line): Microsoft gates shared VPN and hosting exits far more readily than a home IP. `--vpn auto|<country>` routes each account through its own [ffvpn](/home/CoolGuy/stack/agent-tools/ffvpn/README.md) exit (US/DE/JP/AU/AR/ZA, timezone matched), and `--proxy` uses your own.

## Options

| option | default | meaning |
|---|---|---|
| `--count` | 1 | accounts to create |
| `--domain` | `outlook.com` | `outlook.com` or `hotmail.com` |
| `--username` | random | local-part for the first account |
| `--gap` | 600 | seconds between accounts |
| `--max-gated` / `--max-failures` | 2 / 3 | stop after this many in a row |
| `--mail-wait` | 240 | seconds to wait for the verification code |
| `--browser` | `agentdeez` | `agentdeez` or `chrome` (official Google Chrome at `~/.local/opt/google-chrome-deb`) |
| `--input` | `x11` | `x11`: real pointer and keyboard with human timing; `cdp`: instant fills |
| `--captcha` | `model` | `model`: local CaptchaKraken; `manual`: a person solves it over noVNC (waits `--manual-wait`, 600 s) |
| `--vpn` | `off` | ffvpn exit: `auto`, a country code, or `off` |
| `--proxy` | none | your own browser proxy instead of the VPN |
| `--display` | `:77` | X display for the browser |
| `--detach` | off | run as `systemd-run --user` unit `outlook-signup-<time>` |
| `--dry-run` | off | fill email + password, stop before submitting details; reserves nothing |

## Files

- `~/.local/share/outlook-signup/runs.jsonl`: one line per account (status, email, outlook-control id, timings). No passwords.
- `~/.local/share/outlook-signup/logs/`: batch logs, AgentDeez logs, captcha traces, and a screenshot of every failed attempt.
- Passwords stay encrypted in outlook-control's registry (`platform=outlook`).

## Needs

- outlook-control signed in with `RELAY_API_KEY` and `MAIL_BACKEND=graph` (see its README for setup; the `accounts create`/`accounts update` commands it now provides are used for registration).
- captcha-solve set up (see its README), unless `--captcha manual`.
- AgentDeez checked out with `node_modules`; the tool starts it with `AGENTDEEZ_REMOTE_DEBUG=1`.
- ffvpn signed in (`ffvpn status`), only if you pass `--vpn`.
