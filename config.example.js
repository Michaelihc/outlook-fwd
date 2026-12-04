// config.example.js — Copy to config.js for saved defaults and scheduled runs.
// CLI flags (--to, --account, --account-type, --unread-only, --match, --max, etc.)
// always override values defined here.
module.exports = {
  // Source Outlook email address (optional; helps pick/pre-fill the account on sign-in)
  ACCOUNT: '',

  // Host restriction for safety:
  //   'work'     -> Microsoft 365 Work/School (outlook.cloud.microsoft, outlook.office.com, outlook.office365.com)
  //   'personal' -> Personal Outlook / Hotmail (outlook.live.com)
  //   'any'      -> Allow either Work/School or Personal Outlook hosts
  ACCOUNT_TYPE: 'work',

  // Default destination email(s): string (comma-separated allowed) or array of strings.
  // Can be left empty and passed per run via `--to recipient@example.com` or interactive prompt.
  TARGET: '',

  // Optional URL overrides (leave empty to derive automatically from ACCOUNT and ACCOUNT_TYPE)
  OWA_INBOX: '',
  LOGIN_ENTRY: '',

  // Browser channel: 'msedge' (default on Windows), 'chrome', or 'chromium'
  BROWSER_CHANNEL: process.platform === 'win32' ? 'msedge' : 'chrome',

  // Forwarding policy & pacing
  ONLY_UNREAD: false,             // true = only unread rows; false = all inbox rows
  SCAN_ROWS: 50,                  // top inbox rows to inspect per pass
  MAX_PER_LOOP: 10,               // max messages forwarded per pass (avoids OWA throttling)
  POLL_MS: 60_000,                // rescan interval (ms) in continuous loop mode
  ACTION_DELAY: 2500,             // pause (ms) between consecutive forwards
  LOGIN_WAIT_MS: 600_000,         // max wait (ms) for interactive sign-in (10 min)
  MAX_LOG_BYTES: 2 * 1024 * 1024, // rotate log file when it exceeds 2 MB

  // Optional custom rule hook for filtering messages before forwarding.
  // Receives { key, ariaLabel, unread } and returns true to forward or false to skip.
  // Example:
  //   SHOULD_FORWARD: ({ ariaLabel }) => /invoice|receipt/i.test(ariaLabel),
  SHOULD_FORWARD: null,

  // Local runtime data paths (relative paths resolve from the project directory)
  PROFILE: 'data/browser-profile',
  STATE_FILE: 'data/forwarded.json',
  LOG_FILE: 'data/forward.log',
  LOCK_FILE: 'data/forward.lock',
  ALERT_HTML: 'data/alert.html',
};
