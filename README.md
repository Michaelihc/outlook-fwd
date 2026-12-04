# outlook-fwd

A lightweight Node.js + Playwright CLI utility for manually or automatically forwarding Outlook Web (OWA) emails to any target email address.

Because it drives your real browser session directly in Outlook Web, it works even when Exchange auto-forwarding, IMAP/POP, or Graph API access is disabled — and gives you a simple place to plug in custom filtering or processing rules.

## Features

- **Manual forwarding to any recipient**: Pass `--to recipient@example.com` (or multiple comma-separated emails), or let the CLI prompt you interactively.
- **Safe dry runs & backlog seeding**: Test with `dry` (fills `To` and discards without sending) and skip old inbox messages with `seed`.
- **Flexible filtering**: Filter on the fly with `--unread-only` or `--match "invoice"` / `--match "/order #\\d+/i"`, or define a custom `SHOULD_FORWARD` function in `config.js`.
- **Work, School, or Personal Outlook**: Defaults to Microsoft 365 Work/School hosts (`outlook.cloud.microsoft`, `outlook.office.com`, `outlook.office365.com`) so you don't accidentally forward from the wrong mailbox; supports `--account-type personal` or `any` as well.
- **Hands-free scheduled mode (`auto`)**: Runs headlessly in the background and automatically opens a visible recovery browser window with an error summary (`data/alert.html`) whenever MFA/re-login or a forwarding error needs attention.

## Requirements

- **Node.js >= 20**
- **Microsoft Edge** (default on Windows) or **Google Chrome** (`--browser chrome`)

## Quick Start (Manual Forwarding)

```bash
git clone https://github.com/Michaelihc/outlook-fwd.git
cd outlook-fwd
npm ci
```

1. **Sign in once** (saves session cookies in `data/browser-profile/`):
   ```bash
   node forward.js login --account you@organization.com
   ```
   Complete sign-in/MFA and choose **Yes** on *"Stay signed in?"*.

2. **(Optional) Mark existing inbox messages as already seen** so old mail isn't forwarded:
   ```bash
   node forward.js seed
   ```

3. **Dry run** to verify forwarding without sending:
   ```bash
   node forward.js dry --to archive@example.com
   ```

4. **Forward emails manually** to any target address:
   ```bash
   node forward.js --to archive@example.com
   ```
   Or omit `--to` to be prompted interactively in your terminal:
   ```bash
   node forward.js
   ```

On Windows you can also use `forward.cmd` in place of `node forward.js` (e.g., `forward.cmd --to archive@example.com --dry`).

## CLI Usage

```text
node forward.js [mode] [options]
```

| Mode | Behavior |
|---|---|
| `once` *(default)* | Single visible forwarding pass |
| `dry` | Single pass that opens Forward, fills `To`, and discards without sending |
| `login` | Interactive sign-in to initialize or refresh the saved browser session |
| `seed` | Record current top inbox messages in `data/forwarded.json` without sending |
| `loop` | Continuous polling loop (every `POLL_MS`, default 60s) |
| `auto` | Headless pass with retry; opens a visible recovery window on auth/forwarding failure |

| Option | Description |
|---|---|
| `-t, --to <emails>` | Target email address(es), comma-separated |
| `-a, --account <email>` | Source Outlook email address (auto-generates Entra `realm` & `login_hint`) |
| `--account-type <type>` | `work` (default), `personal`, or `any` |
| `-m, --match <pattern>` | Forward only rows whose inbox label matches substring or `/regex/` |
| `--unread-only` / `--all` | Forward only unread rows, or both read and unread |
| `--max <n>` | Max emails forwarded per pass (default `10`) |
| `--scan <n>` | Max top inbox rows scanned per pass (default `50`) |
| `--poll <ms>` | Poll interval for `loop` mode (default `60000`) |
| `--browser <channel>` | `msedge`, `chrome`, or `chromium` |
| `--profile <dir>` | Custom browser profile directory |
| `--headless` / `--headed` | Override browser visibility |
| `--config <path>` | Load a custom config file |

### Examples

```bash
# Forward only unread emails matching "receipt" to two addresses
node forward.js --to finance@example.com,backup@example.com --unread-only --match "receipt"

# Forward from a personal Outlook.com mailbox
node forward.js login --account me@outlook.com --account-type personal
node forward.js --to archive@example.com --account-type personal

# Continuous polling loop in the foreground
node forward.js loop --to archive@example.com --poll 120000
```

## Saved Config & Custom Rules

For recurring or scheduled runs, copy `config.example.js` to `config.js`:

```bash
cp config.example.js config.js
```

All CLI flags override `config.js`. You can also add custom filtering logic via `SHOULD_FORWARD`:

```js
// config.js
module.exports = {
  ACCOUNT: 'you@organization.com',
  TARGET: 'archive@example.com',
  SHOULD_FORWARD: ({ ariaLabel, unread }) => unread && /invoice|statement/i.test(ariaLabel),
};
```

## Scheduled Background Runs (Windows)

Once `config.js` is configured with `TARGET` and you have signed in via `node forward.js login`:

```powershell
# Register the OutlookAutoForward scheduled task (runs every 3 minutes silently)
.\setup-task.ps1 -Install

# Check task status
.\setup-task.ps1 -Status

# Remove the scheduled task
.\setup-task.ps1 -Uninstall
```

`run-hidden.vbs` launches `node forward.js auto` silently in your interactive desktop session. Normal runs show no console or browser window; if your session expires or a forwarding step fails, a visible browser window opens with `data/alert.html` and the Outlook tab so you can sign in or inspect the issue.

## Good to Know

- **Thread replies & Conversation View**: Outlook Web groups replies under one inbox row when Conversation View is enabled, which can prevent new replies on an already-forwarded thread from being picked up. For reliable per-message forwarding, set **Settings → Mail → Layout → Message organization → Show email as individual messages** in Outlook Web.
- **Unread status**: Opening an unread message in OWA to click Forward will mark it as read in the source mailbox.
- **Idempotency & backups**: Runtime files live in `data/` (`browser-profile/`, `forwarded.json`, `forward.log`, `forward.lock`, `alert.html`) and are gitignored. Keep `data/forwarded.json` when moving machines to avoid re-sending already-forwarded emails.
- **UI selectors**: Because this tool automates Outlook Web's DOM (currently supporting English and Simplified Chinese labels), major OWA frontend changes may occasionally require selector updates in `forward.js`.
