# outlook-signup manual

Creates Outlook/Microsoft accounts end to end (persona + address, the signup wizard in a fresh AgentDeez profile, robot check via captcha-solve, identity code read from a Relay mask's forwarded mail, registration in outlook-control). Run log: `~/.local/share/outlook-signup/runs.jsonl`; logs and failure screenshots: `~/.local/share/outlook-signup/logs/`. Internals: [README.md](README.md).

## Read this first

Microsoft gates a lot of automated signups behind a phone-text check with no email option, and blocks outright ("unusual activity") when attempts come too fast. On 2026-12-16, four attempts in about 15 minutes from the home IP walked email → password → birthdate → name, then the fourth was blocked before any captcha appeared. The steps after the name step (robot check, alternate-email code) have never run. A gated/blocked attempt is a dead end: the tool deletes its Relay mask, marks the registry entries `failed`, and stops the batch after 2 in a row. Do not promise Coolguy working accounts without checking `outlook-signup status` first, and do not test with rapid-fire attempts; wait hours between tries from one IP.

## Rules

- **One batch at a time.** Check `outlook-signup status` before starting.
- **Always `--detach` for batches.** Don't wrap it in `&`, `nohup` or a loop. Don't restart a running batch.
- **Don't burn the IP.** The batch halts itself after 2 phone gates in a row (`--max-gated`). Don't relaunch right after a halt (exit 2) without Coolguy's OK.
- **Ask before a big count.** The default pace is 600 s between accounts, so 10 accounts take about 1.5 hours.
- **Default network is the home line** (`--vpn off`). Microsoft gates VPN exits much more than discord-signup's targets do. Use `--vpn`/`--proxy` only if Coolguy says so.
- **Never read or print passwords.** They sit encrypted in outlook-control (`outlook_automation credentials <id>` gives one back for a login, never for chat).
- The run uses display `:77` (the AgentDeez noVNC viewer, port 8775). Don't start other browsers on it.

## Commands

```bash
outlook-signup create --count 5 --detach        # batch as a systemd user unit outlook-signup-<time>; returns at once
outlook-signup status [-n N]                    # recent results and running batches
outlook-signup create --count 1 --json          # one account; JSON has the outlook-control id and email
outlook-signup create --dry-run                 # fill email + password, stop before details (reserves nothing)
```

Useful flags: `--domain {outlook.com,hotmail.com}`, `--username LOCAL`, `--agent NAME`, `--gap SECONDS`, `--vpn auto|<country>|off`, `--proxy socks5://127.0.0.1:PORT`, `--browser agentdeez|chrome`, `--input x11|cdp`, `--captcha model|manual` (manual: Coolguy solves it on noVNC, waits `--manual-wait` 600 s), `--mail-wait` (240 s), `--max-gated`, `--max-failures`.

Exit codes: 0 all created, 1 some failed, 2 halted (phone gates or repeated failures), 4 setup error.

## Needs (check before a run)

- outlook-control signed in with `RELAY_API_KEY` and `MAIL_BACKEND=graph`.
- captcha-solve working (uses the 8 GB GPU; the batch frees VRAM at start and returns it at the end), unless `--captcha manual`.
- AgentDeez with `node_modules`.
- ffvpn signed in (`ffvpn status`), only if `--vpn` is passed.

## Common requests

| Coolguy says | Run |
|---|---|
| "make me N Outlook accounts" | check `outlook-signup status` first (phone gates are common), then `outlook-signup create --count N --detach` |
| "make one Outlook account" | `outlook-signup create --count 1 --json`; the JSON has the outlook-control id |
| "how did the signup go" | `outlook-signup status` |
| "I'll solve the captcha" | add `--captcha manual`, send him the noVNC link `https://cg-linux.tail0a98a8.ts.net:8775` |
| "use a VPN exit" | add `--vpn auto` (or a country) |

After a success: the account and its Relay alternate email are `active` in outlook-control (`accounts list --platform outlook`); the browser profile is kept at `~/.config/AgentDeez-outlook-<local-part>`. Passwords only via `outlook_automation credentials <id>`.

## Rules for local models

Run `outlook-signup status` first. Start only the one command Coolguy asked for, with `--detach` for more than one account. Report the `status` output. Never retry after a halt; say the account was phone-gated and ask.
