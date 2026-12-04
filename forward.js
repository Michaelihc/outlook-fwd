#!/usr/bin/env node
'use strict';

// forward.js — Playwright-driven Outlook Web mail forwarding utility.
//
// Supports one-off manual forwarding to any target email, dry runs, continuous
// polling, and headless scheduled runs with an automatic visible recovery window.

const { chromium } = require('playwright-core');
const { spawn } = require('child_process');
const fs = require('fs');
const path = require('path');
const readline = require('readline');

const MODES = new Set(['login', 'once', 'dry', 'loop', 'seed', 'auto', 'help']);
const CONSUMER_DOMAINS = new Set(['outlook.com', 'hotmail.com', 'live.com', 'msn.com']);
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

const DEFAULTS = {
  ACCOUNT: '',
  ACCOUNT_TYPE: 'work',
  TARGET: '',
  OWA_INBOX: '',
  LOGIN_ENTRY: '',
  BROWSER_CHANNEL: process.platform === 'win32' ? 'msedge' : 'chrome',
  ONLY_UNREAD: false,
  SCAN_ROWS: 50,
  MAX_PER_LOOP: 10,
  POLL_MS: 60_000,
  ACTION_DELAY: 2500,
  LOGIN_WAIT_MS: 600_000,
  MAX_LOG_BYTES: 2 * 1024 * 1024,
  SHOULD_FORWARD: null,
  PROFILE: 'data/browser-profile',
  STATE_FILE: 'data/forwarded.json',
  LOG_FILE: 'data/forward.log',
  LOCK_FILE: 'data/forward.lock',
  ALERT_HTML: 'data/alert.html',
};

const HELP_TEXT = `
outlook-fwd — Manual & automated Outlook Web mail forwarder (Playwright)

Usage:
  node forward.js [mode] [options]

Modes:
  once        Run a single forwarding pass (default)
  dry         Open compose and fill To without sending
  login       Open a visible browser window to sign in and save session cookies
  seed        Record current inbox messages as already seen (skip existing backlog)
  loop        Continuously poll and forward new messages
  auto        Scheduled-task mode: headless on success, visible recovery window on error
  help        Show this help message

Options:
  -t, --to <emails>           Recipient email(s), comma-separated (overrides config TARGET)
  -a, --account <email>       Source Outlook email address (overrides config ACCOUNT)
      --account-type <type>   Allowed host: work | personal | any (default: work)
  -m, --match <pattern>       Only forward messages whose inbox row matches text or /regex/
      --unread-only           Only forward unread messages
      --all                   Forward both read and unread messages
      --max <n>               Max messages to forward per pass
      --scan <n>              Max inbox rows to inspect per pass
      --poll <ms>             Polling interval in ms for loop mode
      --browser <channel>     Browser channel: msedge | chrome | chromium
      --profile <dir>         Persistent browser profile directory
      --headless              Force headless browser (for once/dry/seed/loop)
      --headed                Force visible browser
      --config <path>         Path to a custom config JS file
  -h, --help                  Show this help message

Examples:
  node forward.js login --account you@school.edu
  node forward.js --to archive@example.com --dry
  node forward.js --to archive@example.com --match "invoice"
  node forward.js loop --to a@example.com,b@example.com --unread-only
`.trim();

// ---------- CLI & config ----------
function parsePositiveInt(raw, flagName) {
  const s = String(raw).trim();
  if (!/^\d+$/.test(s)) {
    throw new Error(`Invalid value for ${flagName}: "${raw}" (expected positive integer)`);
  }
  const n = Number.parseInt(s, 10);
  if (!Number.isSafeInteger(n) || n <= 0) {
    throw new Error(`Invalid value for ${flagName}: "${raw}" (expected positive integer)`);
  }
  return n;
}

function parseArgs(argv) {
  const opts = {
    mode: null,
    dry: false,
    to: null,
    account: null,
    accountType: null,
    match: null,
    onlyUnread: null,
    max: null,
    scan: null,
    poll: null,
    browser: null,
    profile: null,
    headless: null,
    configPath: null,
  };

  const setMode = (m) => {
    if (opts.mode && opts.mode !== m) {
      throw new Error(`Conflicting modes specified: "${opts.mode}" and "${m}"`);
    }
    opts.mode = m;
  };

  const nextVal = (i, flag) => {
    if (i + 1 >= argv.length) throw new Error(`Missing value for ${flag}`);
    const val = argv[i + 1];
    if (val.startsWith('-')) {
      throw new Error(`Missing value for ${flag} (got flag "${val}"; use ${flag}=value to pass a leading dash)`);
    }
    return val;
  };

  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];

    if (arg === '-h' || arg === '--help') {
      opts.mode = 'help';
      continue;
    }
    if (arg === '--login') { setMode('login'); continue; }
    if (arg === '--once') { setMode('once'); continue; }
    if (arg === '--auto') { setMode('auto'); continue; }
    if (arg === '--seed') { setMode('seed'); continue; }
    if (arg === '--loop') { setMode('loop'); continue; }
    if (arg === '--dry') { opts.dry = true; continue; }

    if (arg === '-t' || arg === '--to') { opts.to = nextVal(i++, arg); continue; }
    if (arg.startsWith('--to=')) { opts.to = arg.slice(5); continue; }

    if (arg === '-a' || arg === '--account') { opts.account = nextVal(i++, arg); continue; }
    if (arg.startsWith('--account=')) { opts.account = arg.slice(10); continue; }

    if (arg === '--account-type') { opts.accountType = nextVal(i++, arg).toLowerCase(); continue; }
    if (arg.startsWith('--account-type=')) { opts.accountType = arg.slice(15).toLowerCase(); continue; }

    if (arg === '-m' || arg === '--match') { opts.match = nextVal(i++, arg); continue; }
    if (arg.startsWith('--match=')) { opts.match = arg.slice(8); continue; }

    if (arg === '--unread-only') { opts.onlyUnread = true; continue; }
    if (arg === '--all') { opts.onlyUnread = false; continue; }

    if (arg === '--max') { opts.max = parsePositiveInt(nextVal(i++, arg), '--max'); continue; }
    if (arg.startsWith('--max=')) { opts.max = parsePositiveInt(arg.slice(6), '--max'); continue; }

    if (arg === '--scan') { opts.scan = parsePositiveInt(nextVal(i++, arg), '--scan'); continue; }
    if (arg.startsWith('--scan=')) { opts.scan = parsePositiveInt(arg.slice(7), '--scan'); continue; }

    if (arg === '--poll') { opts.poll = parsePositiveInt(nextVal(i++, arg), '--poll'); continue; }
    if (arg.startsWith('--poll=')) { opts.poll = parsePositiveInt(arg.slice(7), '--poll'); continue; }

    if (arg === '--browser') { opts.browser = nextVal(i++, arg).toLowerCase(); continue; }
    if (arg.startsWith('--browser=')) { opts.browser = arg.slice(10).toLowerCase(); continue; }

    if (arg === '--profile') { opts.profile = nextVal(i++, arg); continue; }
    if (arg.startsWith('--profile=')) { opts.profile = arg.slice(10); continue; }

    if (arg === '--headless') { opts.headless = true; continue; }
    if (arg === '--headed') { opts.headless = false; continue; }

    if (arg === '--config') { opts.configPath = nextVal(i++, arg); continue; }
    if (arg.startsWith('--config=')) { opts.configPath = arg.slice(9); continue; }

    if (!arg.startsWith('-') && MODES.has(arg.toLowerCase())) {
      const m = arg.toLowerCase();
      if (m === 'dry') {
        opts.dry = true;
        if (!opts.mode) opts.mode = 'dry';
      } else {
        setMode(m);
      }
      continue;
    }

    throw new Error(`Unknown argument: "${arg}". Run with --help for usage.`);
  }

  if (opts.accountType && !['work', 'personal', 'any'].includes(opts.accountType)) {
    throw new Error(`Invalid --account-type "${opts.accountType}" (expected work, personal, or any)`);
  }

  if (!opts.mode) {
    opts.mode = opts.dry ? 'dry' : 'once';
  }
  if (opts.mode === 'dry') {
    opts.dry = true;
  }

  return opts;
}

function parseTargets(raw) {
  if (!raw) return [];
  const items = Array.isArray(raw) ? raw : String(raw).split(/[,;]+/);
  const list = items.map(s => String(s).trim()).filter(Boolean);
  for (const addr of list) {
    if (!EMAIL_RE.test(addr)) {
      throw new Error(`Invalid recipient email address: "${addr}"`);
    }
  }
  return [...new Set(list.map(a => a.toLowerCase()))];
}

function compileMatcher(pattern) {
  if (!pattern) return null;
  const regexMatch = /^\/(.+)\/([gimsuy]*)$/.exec(pattern);
  if (regexMatch) {
    const flags = regexMatch[2].replace(/[gy]/g, '') || 'i';
    const re = new RegExp(regexMatch[1], flags);
    return (text) => re.test(text);
  }
  const needle = pattern.toLowerCase();
  return (text) => String(text || '').toLowerCase().includes(needle);
}

function deriveUrls(account, accountType) {
  const email = String(account || '').trim();
  const domain = email.includes('@') ? email.split('@')[1].toLowerCase() : '';
  const isConsumerEmail = domain && CONSUMER_DOMAINS.has(domain);

  const usePersonal =
    accountType === 'personal' ||
    (accountType === 'any' && isConsumerEmail);

  if (usePersonal) {
    const inbox = 'https://outlook.live.com/mail/0/inbox';
    const login = email
      ? `https://outlook.live.com/mail/0/?login_hint=${encodeURIComponent(email)}`
      : 'https://outlook.live.com/mail/0/';
    return { owaInbox: inbox, loginEntry: login };
  }

  const inbox = 'https://outlook.cloud.microsoft/mail/inbox';
  let login = 'https://outlook.cloud.microsoft/mail/';
  if (email && domain) {
    login = `https://outlook.cloud.microsoft/mail/?realm=${encodeURIComponent(domain)}&login_hint=${encodeURIComponent(email)}`;
  } else if (email) {
    login = `https://outlook.cloud.microsoft/mail/?login_hint=${encodeURIComponent(email)}`;
  }
  return { owaInbox: inbox, loginEntry: login };
}

function isAllowedHost(urlStr, accountType = 'work') {
  try {
    const u = new URL(urlStr);
    if (accountType === 'personal') {
      return /^outlook\.live\.com$/i.test(u.hostname);
    }
    if (accountType === 'any') {
      return /^outlook\.(cloud\.microsoft|office(365)?\.com|live\.com)$/i.test(u.hostname);
    }
    return /^outlook\.(cloud\.microsoft|office(365)?\.com)$/i.test(u.hostname);
  } catch {
    return false;
  }
}

function resolveProjectPath(baseDir, p) {
  return path.isAbsolute(p) ? p : path.resolve(baseDir, p);
}

function loadConfig(cliOpts, baseDir = __dirname) {
  let fileCfg = {};
  const cfgPath = cliOpts.configPath
    ? path.resolve(process.cwd(), cliOpts.configPath)
    : path.join(baseDir, 'config.js');

  if (fs.existsSync(cfgPath)) {
    fileCfg = require(cfgPath);
  } else if (cliOpts.configPath) {
    throw new Error(`Config file not found: ${cfgPath}`);
  }

  const merged = { ...DEFAULTS, ...fileCfg };

  // Backwards compatibility with legacy SCHOOL_ACCOUNT key
  const account = cliOpts.account !== null
    ? cliOpts.account
    : (merged.ACCOUNT || merged.SCHOOL_ACCOUNT || '');
  const accountType = (cliOpts.accountType || merged.ACCOUNT_TYPE || 'work').toLowerCase();
  if (!['work', 'personal', 'any'].includes(accountType)) {
    throw new Error(`Invalid ACCOUNT_TYPE "${accountType}" (expected work, personal, or any)`);
  }

  const rawTarget = cliOpts.to !== null ? cliOpts.to : merged.TARGET;
  const targets = parseTargets(rawTarget);
  const derived = deriveUrls(account, accountType);

  const browserChannel = cliOpts.browser !== null ? cliOpts.browser : merged.BROWSER_CHANNEL;

  return {
    ...merged,
    ACCOUNT: String(account || '').trim(),
    ACCOUNT_TYPE: accountType,
    TARGETS: targets,
    TARGET_LABEL: targets.join(', '),
    OWA_INBOX: merged.OWA_INBOX || derived.owaInbox,
    LOGIN_ENTRY: merged.LOGIN_ENTRY || derived.loginEntry,
    BROWSER_CHANNEL: browserChannel === 'chromium' ? '' : (browserChannel || ''),
    ONLY_UNREAD: cliOpts.onlyUnread !== null ? cliOpts.onlyUnread : !!merged.ONLY_UNREAD,
    SCAN_ROWS: cliOpts.scan !== null ? cliOpts.scan : merged.SCAN_ROWS,
    MAX_PER_LOOP: cliOpts.max !== null ? cliOpts.max : merged.MAX_PER_LOOP,
    POLL_MS: cliOpts.poll !== null ? cliOpts.poll : merged.POLL_MS,
    MATCH_FN: compileMatcher(cliOpts.match),
    PROFILE: resolveProjectPath(baseDir, cliOpts.profile || merged.PROFILE),
    STATE_FILE: resolveProjectPath(baseDir, merged.STATE_FILE),
    LOG_FILE: resolveProjectPath(baseDir, merged.LOG_FILE),
    LOCK_FILE: resolveProjectPath(baseDir, merged.LOCK_FILE),
    ALERT_HTML: resolveProjectPath(baseDir, merged.ALERT_HTML),
  };
}

// ---------- utilities ----------
const sleep = ms => new Promise(r => setTimeout(r, ms));
const ts = () => new Date().toISOString();

function ensureParentDir(filePath) {
  fs.mkdirSync(path.dirname(filePath), { recursive: true });
}

function redactUrl(urlStr) {
  try {
    const u = new URL(urlStr);
    return `${u.origin}${u.pathname}`;
  } catch {
    return '(invalid URL)';
  }
}

function isTrustedPasswordOrigin(urlStr, account = '') {
  try {
    const u = new URL(urlStr);
    if (u.protocol !== 'https:') return false;
    const host = u.hostname.toLowerCase();
    if (/^(login\.microsoftonline\.com|login\.live\.com|login\.microsoft\.com|login\.windows\.net)$/.test(host)) {
      return true;
    }
    const domain = String(account || '').includes('@')
      ? String(account).split('@')[1].trim().toLowerCase()
      : '';
    if (domain && (host === domain || host.endsWith('.' + domain))) {
      return true;
    }
    return false;
  } catch {
    return false;
  }
}

function createLogger(logFile, maxBytes = DEFAULTS.MAX_LOG_BYTES) {
  return (...args) => {
    const line = `[${ts()}] ${args.join(' ')}`;
    console.log(line);
    try {
      ensureParentDir(logFile);
      if (maxBytes > 0 && fs.existsSync(logFile)) {
        try {
          const stat = fs.statSync(logFile);
          if (stat.size >= maxBytes) {
            const rotated = logFile + '.1';
            try { fs.unlinkSync(rotated); } catch {}
            fs.renameSync(logFile, rotated);
          }
        } catch {}
      }
      fs.appendFileSync(logFile, line + '\n', 'utf8');
    } catch {}
  };
}

function promptLine(question) {
  return new Promise(resolve => {
    const rl = readline.createInterface({ input: process.stdin, output: process.stdout });
    rl.question(question, answer => {
      rl.close();
      resolve(answer.trim());
    });
  });
}

// ---------- single-instance lock ----------
function pidAlive(pid) {
  if (!pid || typeof pid !== 'number') return false;
  try { process.kill(pid, 0); return true; } catch { return false; }
}

function acquireLock(lockFile, mode) {
  try {
    ensureParentDir(lockFile);
  } catch (e) {
    return { ok: false, holder: { pid: 'io-error', mode: e.code || e.message } };
  }
  const payload = JSON.stringify({ pid: process.pid, mode, startedAt: ts() });

  for (let attempt = 0; attempt < 2; attempt++) {
    try {
      const fd = fs.openSync(lockFile, 'wx');
      try {
        fs.writeFileSync(fd, payload, 'utf8');
      } finally {
        fs.closeSync(fd);
      }
      return { ok: true };
    } catch (e) {
      if (e.code !== 'EEXIST') {
        return { ok: false, holder: { pid: 'io-error', mode: e.code || e.message } };
      }
      let holder = null;
      let ageMs = 0;
      try {
        const stat = fs.statSync(lockFile);
        ageMs = Date.now() - stat.mtimeMs;
        holder = JSON.parse(fs.readFileSync(lockFile, 'utf8'));
      } catch {}

      if (holder && pidAlive(holder.pid) && holder.pid !== process.pid) {
        return { ok: false, holder };
      }
      // If another process just created the lockfile and hasn't finished writing JSON yet, do not unlink it
      if (!holder && ageMs < 5000) {
        return { ok: false, holder: { pid: 'starting', mode: 'unknown' } };
      }
      // Stale lockfile — remove and retry once
      try { fs.unlinkSync(lockFile); } catch {}
    }
  }
  return { ok: false, holder: { pid: 'unknown', mode: 'unknown' } };
}

function releaseLock(lockFile) {
  try {
    if (fs.existsSync(lockFile)) {
      const info = JSON.parse(fs.readFileSync(lockFile, 'utf8'));
      if (info && info.pid === process.pid) fs.unlinkSync(lockFile);
    }
  } catch {}
}

// ---------- idempotency ledger ----------
function loadSeen(stateFile) {
  if (!fs.existsSync(stateFile)) return new Set();
  const raw = fs.readFileSync(stateFile, 'utf8');
  const parsed = JSON.parse(raw);
  if (!Array.isArray(parsed)) {
    throw new Error(`Invalid ledger format in ${stateFile}: expected JSON array`);
  }
  return new Set(parsed);
}

function saveSeen(stateFile, seen) {
  ensureParentDir(stateFile);
  const tmpFile = `${stateFile}.tmp.${process.pid}.${Date.now()}`;
  const data = JSON.stringify([...seen].slice(-10000));
  fs.writeFileSync(tmpFile, data, 'utf8');
  fs.renameSync(tmpFile, stateFile);
}

// ---------- PowerShell fallback encoding ----------
function psSingleQuote(str) {
  return "'" + String(str || '').replace(/'/g, "''") + "'";
}

function buildFallbackPsEncodedCommand(reason, logFile) {
  const script = [
    "Write-Host '=== Outlook Auto-Forwarder Error ===' -ForegroundColor Red",
    `Write-Host ${psSingleQuote(reason || 'Unknown error')} -ForegroundColor Yellow`,
    "Write-Host ''",
    `$logPath = ${psSingleQuote(logFile)}`,
    'if (Test-Path -LiteralPath $logPath) { Get-Content -LiteralPath $logPath -Tail 25 }',
  ].join('; ');
  return Buffer.from(script, 'utf16le').toString('base64');
}

function openFallbackConsoleWindow(reason, logFile) {
  if (process.platform !== 'win32') return;
  try {
    const encoded = buildFallbackPsEncodedCommand(reason, logFile);
    spawn('cmd.exe', [
      '/c', 'start', '"Outlook Auto-Forwarder Error"',
      'powershell.exe', '-NoExit', '-EncodedCommand', encoded,
    ], { detached: true, stdio: 'ignore' }).unref();
  } catch {}
}

// ---------- message / row helpers ----------
const ROW = 'div[role="option"][data-convid]';
const TRANSIENT_ID_RE = /^(row|item|option|focused|list|mail)-/i;

function computeRowKeys({ id, convId, ariaLabel }) {
  const keys = [];
  const cleanId = id ? String(id).trim() : '';
  const cleanConv = convId ? String(convId).trim() : '';

  // Prefer stable message/item id over data-convid so turning off Conversation View
  // distinguishes individual replies within the same thread.
  if (cleanId && cleanId.length >= 12 && !TRANSIENT_ID_RE.test(cleanId)) {
    keys.push('id:' + cleanId);
  }
  if (cleanConv) {
    keys.push('convid:' + cleanConv);
  }
  if (!keys.length) {
    const al = String(ariaLabel || '').replace(/^(Unread|未读)\s+/i, '').slice(0, 140);
    keys.push('al:' + al);
  }
  return { primaryKey: keys[0], allKeys: keys };
}

function isSystemMessageLabel(ariaLabel) {
  const al = String(ariaLabel || '');
  // Guard against infinite bounce storms and unforwardable Exchange NDR system reports
  if (/\b(Fwd|FW|转发):\s*(Undeliverable|Delivery has failed|Mail Delivery|未送达)/i.test(al)) return true;
  if (/^(Unread\s+|未读\s+)?Microsoft Outlook\s+(Undeliverable|未送达):/i.test(al.trim())) return true;
  return false;
}

// ---------- browser automation ----------
async function launchBrowser(C, headless) {
  fs.mkdirSync(C.PROFILE, { recursive: true });
  const args = [
    '--disable-blink-features=AutomationControlled',
    '--no-first-run',
    '--no-default-browser-check',
  ];
  const launchOpts = {
    headless: !!headless,
    viewport: headless ? { width: 1700, height: 1100 } : null,
    args: headless ? args : [...args, '--window-size=1440,960'],
  };
  if (C.BROWSER_CHANNEL) {
    launchOpts.channel = C.BROWSER_CHANNEL;
  }
  const ctx = await chromium.launchPersistentContext(C.PROFILE, launchOpts);
  const page = ctx.pages()[0] || await ctx.newPage();
  return { ctx, page };
}

async function inMailbox(page, C) {
  if (page.isClosed()) return false;
  const url = page.url();
  if (!isAllowedHost(url, C.ACCOUNT_TYPE)) return false;
  if (/login\.microsoftonline|login\.live\.com|adfs|sso/i.test(url)) return false;
  const uiCount = await page
    .locator('div[role="option"][data-convid], [aria-label="New mail"], [aria-label="新邮件"], #MainModule')
    .count()
    .catch(() => 0);
  return uiCount > 0;
}

async function handleAccountPickerAndEmail(page, C, log) {
  const targetEmail = C.ACCOUNT.toLowerCase();

  // 1. Account picker: click matching tile when ACCOUNT is configured
  if (targetEmail) {
    const tiles = page.locator('[data-test-id], .table[role="button"], #newSessionLink');
    const tileCount = await tiles.count().catch(() => 0);
    let clickedAccount = false;
    for (let i = 0; i < tileCount; i++) {
      const t = tiles.nth(i);
      if (!(await t.isVisible().catch(() => false))) continue;
      const text = (
        (await t.innerText().catch(() => '')) + ' ' +
        ((await t.getAttribute('data-test-id').catch(() => '')) || '')
      ).toLowerCase();
      if (text.includes(targetEmail)) {
        log('account picker — clicking configured account tile');
        await t.click({ force: true }).catch(() => {});
        clickedAccount = true;
        await sleep(5000);
        break;
      }
    }

    if (!clickedAccount) {
      const other = page.locator('#otherTile, [data-test-id="otherTile"]').first();
      if ((await other.count().catch(() => 0)) && (await other.isVisible().catch(() => false))) {
        log('account picker — clicking "Use another account"');
        await other.click({ force: true }).catch(() => {});
        await sleep(3000);
      }
    }

    // 2. Email input step
    const email = page.locator('#i0116, input[name="loginfmt"]').first();
    if ((await email.count().catch(() => 0)) && (await email.isVisible().catch(() => false))) {
      const current = (await email.inputValue().catch(() => '')).trim().toLowerCase();
      if (current !== targetEmail) {
        log('typing account:', C.ACCOUNT);
        await email.fill('').catch(() => {});
        await email.type(C.ACCOUNT, { delay: 35 }).catch(() => {});
        await sleep(500);
      }
      const nextBtn = page.locator('#idSIButton9').first();
      if (await nextBtn.isVisible().catch(() => false)) {
        await nextBtn.click().catch(() => {});
        await sleep(4000);
      }
    }
  }

  // 3. Optional password from env (only on trusted HTTPS identity provider origins)
  const pwd = process.env.OWA_PASSWORD || C.PASSWORD || '';
  const pw = page.locator('#i0118, input[name="passwd"]').first();
  if (pwd && (await pw.count().catch(() => 0)) && (await pw.isVisible().catch(() => false))) {
    if (!isTrustedPasswordOrigin(page.url(), C.ACCOUNT)) {
      log('refusing password autofill on untrusted origin:', redactUrl(page.url()));
    } else {
      log('entering password from environment');
      await pw.type(pwd, { delay: 40 }).catch(() => {});
      await sleep(400);
      await page.locator('#idSIButton9').first().click().catch(() => {});
      await sleep(6000);
    }
  }

  // 4. "Stay signed in?" prompt
  const kmsiTitle = page.locator('#KmsiDescription, #kmsiTitle').first();
  if (await kmsiTitle.isVisible().catch(() => false)) {
    const stay = page.locator('#idSIButton9').first();
    if (await stay.isVisible().catch(() => false)) {
      log('clicking Yes on "Stay signed in?"');
      await stay.click().catch(() => {});
      await sleep(4000);
    }
  }
}

async function tryAutoLogin(page, C, log) {
  await page.goto(C.LOGIN_ENTRY, { waitUntil: 'domcontentloaded', timeout: 60000 });

  for (let i = 0; i < 18; i++) {
    await sleep(2500);
    if (await inMailbox(page, C)) {
      log('AUTH ok — inside mailbox');
      return { ok: true };
    }

    await handleAccountPickerAndEmail(page, C, log);
    if (await inMailbox(page, C)) {
      log('AUTH ok — inside mailbox');
      return { ok: true };
    }

    // Fail fast in headless mode when password or MFA prompt requires human input
    const needsHuman = await page.evaluate(() => {
      const vis = sel => {
        const el = document.querySelector(sel);
        return !!(el && el.offsetParent !== null);
      };
      return (
        vis('#i0118') ||
        vis('input[name="passwd"]') ||
        vis('#idDiv_SAOTCS_Proofs') ||
        vis('#idTxtBx_SAOTCC_OTC') ||
        vis('#idRichContext_DisplaySign') ||
        vis('input[name="otc"]') ||
        /\/common\/SAS\/ProcessAuth|\/adfs\/ls/i.test(location.href)
      );
    }).catch(() => false);

    if (needsHuman) {
      const acctLabel = C.ACCOUNT || 'your Outlook account';
      return { ok: false, reason: `Session expired or MFA/password sign-in required for ${acctLabel}` };
    }
  }

  return {
    ok: false,
    reason: 'Could not reach mailbox (landed at: ' + redactUrl(page.url()) + ')',
  };
}

async function ensureInteractiveLogin(page, C, log, waitMs, { skipInitialNav = false } = {}) {
  if (!skipInitialNav) {
    await page.goto(C.LOGIN_ENTRY, { waitUntil: 'domcontentloaded', timeout: 90000 }).catch(() => {});
    await sleep(2500);
  }

  if (await inMailbox(page, C)) {
    log('AUTH ok — already inside mailbox');
    return true;
  }

  if (!skipInitialNav) {
    await handleAccountPickerAndEmail(page, C, log);
  }

  const acctLabel = C.ACCOUNT || 'Outlook';
  const deadline = waitMs ? Date.now() + waitMs : Number.POSITIVE_INFINITY;
  log(waitMs
    ? `waiting up to ${Math.round(waitMs / 1000)}s for interactive sign-in to ${acctLabel}...`
    : `waiting for interactive sign-in to ${acctLabel} (close browser to cancel)...`);

  while (Date.now() < deadline) {
    if (page.isClosed()) {
      log('browser closed by user during sign-in');
      return false;
    }
    if (await inMailbox(page, C)) {
      log('AUTH ok after interactive sign-in');
      await sleep(4000);
      return true;
    }
    const kmsi = page.locator('#KmsiDescription, #kmsiTitle').first();
    if (await kmsi.isVisible().catch(() => false)) {
      const yes = page.locator('#idSIButton9').first();
      if (await yes.isVisible().catch(() => false)) {
        await yes.click().catch(() => {});
      }
    }
    await sleep(3000);
  }
  log('AUTH timed out');
  return false;
}

// ---------- inbox & forwarding ----------
async function gotoInbox(page, C) {
  const cur = page.url();
  let alreadyInInbox = false;
  try {
    const u = new URL(cur);
    alreadyInInbox = isAllowedHost(cur, C.ACCOUNT_TYPE) && /\/mail\/?(0\/)?(inbox)?$/i.test(u.pathname);
  } catch {}

  if (!alreadyInInbox || (await page.locator(ROW).count().catch(() => 0)) === 0) {
    if (!cur.includes('/inbox')) {
      await page.goto(C.OWA_INBOX, { waitUntil: 'domcontentloaded', timeout: 60000 });
    }
  }
  for (let i = 0; i < 20; i++) {
    if (isAllowedHost(page.url(), C.ACCOUNT_TYPE) && (await page.locator(ROW).count().catch(() => 0)) > 0) {
      return true;
    }
    await sleep(2000);
    if (!isAllowedHost(page.url(), C.ACCOUNT_TYPE)) return false;
    const empty = await page.locator('[aria-label="New mail"], [aria-label="新邮件"]').count().catch(() => 0);
    if (empty > 0 && i >= 6) return true;
  }
  return false;
}

async function readRowMeta(row) {
  const [id, convId, ariaLabel, cls] = await Promise.all([
    row.getAttribute('id').catch(() => null),
    row.getAttribute('data-convid').catch(() => null),
    row.getAttribute('aria-label').catch(() => ''),
    row.getAttribute('class').catch(() => ''),
  ]);
  const { primaryKey, allKeys } = computeRowKeys({ id, convId, ariaLabel });
  const al = ariaLabel || '';
  const unread = /^(Unread|未读)\b/i.test(al.trim()) || /\bepBmH\b/.test(cls || '') || /unread/i.test(cls || '');
  return { primaryKey, allKeys, ariaLabel: al, unread };
}

const IN_MSG_FWD_SEL = [
  'button:has-text("Forward"):not([location="Ribbon"])',
  'button:has-text("转发"):not([location="Ribbon"])',
].join(', ');

const RESPOND_READY_SEL = [
  'button[aria-label="Forward"]',
  'button[aria-label="转发"]',
  'button[aria-label*="more respond options" i]',
  'button[aria-label*="更多回复选项"]',
  'button[aria-label="Reply all"]',
  'button[aria-label="Reply"]',
  'button[aria-label="全部答复"]',
  'button[aria-label="答复"]',
].join(', ');

async function detectActiveMailboxEmail(page) {
  return await page.evaluate(() => {
    const emailRe = /[^\s@<>"'(),;]+@[^\s@<>"'(),;]+\.[^\s@<>"'(),;]+/;
    const selectors = [
      '#O365_MainLink_Me',
      '[id*="O365_MainLink_Me"]',
      'button[aria-label*="Account manager" i]',
      'button[aria-label*="账户管理器"]',
      '[data-testid="me-control"]',
    ];
    for (const sel of selectors) {
      for (const el of document.querySelectorAll(sel)) {
        const text = [
          el.getAttribute('aria-label') || '',
          el.getAttribute('title') || '',
          el.innerText || '',
        ].join(' ');
        const m = emailRe.exec(text);
        if (m) return m[0].toLowerCase();
      }
    }
    return null;
  }).catch(() => null);
}

async function openMsg(page, targetKey) {
  const rows = page.locator(ROW);
  const n = await rows.count();
  for (let i = 0; i < n; i++) {
    const r = rows.nth(i);
    const meta = await readRowMeta(r).catch(() => null);
    if (!meta || !meta.allKeys.includes(targetKey)) continue;

    let clicked = false;
    try {
      await r.click({ timeout: 10000 });
      clicked = true;
    } catch {
      clicked = false;
    }
    if (clicked) {
      for (let t = 0; t < 16; t++) {
        await sleep(1200);
        const selAttr = await r.getAttribute('aria-selected').catch(() => null);
        if (selAttr === 'false' && t < 8) continue;
        const inMsgCount = await page.locator(IN_MSG_FWD_SEL).count().catch(() => 0);
        if (inMsgCount > 0 && await page.locator(IN_MSG_FWD_SEL).last().isVisible().catch(() => false)) {
          return true;
        }
        const hasBody = await page.locator('[aria-label="Message body"], [role="document"]').count().catch(() => 0);
        if (t >= 3 && hasBody > 0 && await page.locator(RESPOND_READY_SEL).first().isVisible().catch(() => false)) {
          return true;
        }
      }
    }
    // Double-click fallback if reading pane is off
    try {
      await r.dblclick({ timeout: 10000 });
    } catch {
      return false;
    }
    for (let t = 0; t < 10; t++) {
      await sleep(1200);
      if (await page.locator(IN_MSG_FWD_SEL).last().isVisible().catch(() => false)) return true;
      if (await page.locator(RESPOND_READY_SEL).first().isVisible().catch(() => false)) return true;
    }
    return false;
  }
  return false;
}

async function waitForCompose(page) {
  for (let i = 0; i < 16; i++) {
    await sleep(1200);
    const ready = await page.evaluate(() => {
      const vis = el => !!(el && el.offsetParent !== null);
      const send = [...document.querySelectorAll('button')]
        .some(b => vis(b) && /^(Send|发送)(\b|$)/i.test((b.getAttribute('aria-label') || '').trim()));
      const to = [...document.querySelectorAll('[contenteditable="true"], input, [role="textbox"]')]
        .some(e => vis(e) && /^(To|收件人)$/i.test((e.getAttribute('aria-label') || '').trim()));
      return send && to;
    }).catch(() => false);
    if (ready) return true;
  }
  return false;
}

async function triggerForward(page) {
  // Path 1: In-message Forward button
  const inMsg = page.locator(IN_MSG_FWD_SEL).last();
  if ((await inMsg.count().catch(() => 0)) && (await inMsg.isVisible().catch(() => false))) {
    await inMsg.click({ timeout: 10000 }).catch(() => {});
    if (await waitForCompose(page)) return true;
  }

  // Path 2: Direct Forward button on message header / ribbon
  const directBtns = [
    page.locator('button[aria-label="Forward"]').last(),
    page.locator('button[aria-label="转发"]').last(),
    page.locator('button[title="Forward"]').last(),
  ];
  for (const btn of directBtns) {
    if ((await btn.count().catch(() => 0)) && (await btn.isVisible().catch(() => false))) {
      await btn.click({ timeout: 10000 }).catch(() => {});
      if (await waitForCompose(page)) return true;
    }
  }

  // Path 3: Split-button dropdown chevron next to Reply / Reply all
  const chevSelectors = [
    'button[aria-label*="more respond options" i]',
    'button[aria-label*="更多回复选项"]',
    '[data-automation-type="RibbonSplitButton"] button[aria-haspopup="true"]',
  ];
  let openedMenu = false;
  for (const sel of chevSelectors) {
    const chev = page.locator(sel).first();
    if ((await chev.count().catch(() => 0)) && (await chev.isVisible().catch(() => false))) {
      await chev.click().catch(() => {});
      openedMenu = true;
      break;
    }
  }
  if (!openedMenu) return false;

  const menuItemSels = [
    'button[name="Forward"]',
    'button[name="转发"]',
    '[role="menuitem"][aria-label="Forward"]',
    '[role="menuitem"][aria-label="转发"]',
  ];
  for (let i = 0; i < 12; i++) {
    await sleep(800);
    for (const sel of menuItemSels) {
      const item = page.locator(sel).first();
      if ((await item.count().catch(() => 0)) && (await item.isVisible().catch(() => false))) {
        await item.click({ timeout: 10000 }).catch(() => {});
        if (await waitForCompose(page)) return true;
      }
    }
  }
  return false;
}

async function fillTo(page, targets) {
  const cands = [
    page.locator('[aria-label="To"][contenteditable="true"]').last(),
    page.locator('[aria-label="收件人"][contenteditable="true"]').last(),
    page.locator('[role="textbox"][aria-label="To"]').last(),
    page.locator('input[aria-label="To"]').last(),
  ];

  let targetEl = null;
  for (const f of cands) {
    if ((await f.count().catch(() => 0)) && (await f.isVisible().catch(() => false))) {
      targetEl = f;
      break;
    }
  }
  if (!targetEl) return false;

  await targetEl.click().catch(() => {});
  await sleep(400);

  for (const addr of targets) {
    // Trailing ';' commits the recipient pill in OWA and enables the Send button
    await page.keyboard.type(addr + ';', { delay: 35 });
    await sleep(1000);
  }
  await sleep(800);

  const checkResolved = () => page.evaluate((addrs) => {
    const emailRe = /[^\s@<>"'(),;]+@[^\s@<>"'(),;]+\.[^\s@<>"'(),;]+/g;
    const toGroups = [...document.querySelectorAll('[id$="_TO"]')];
    const toGroup =
      toGroups.reverse().find(el => el.offsetParent !== null) ||
      document.querySelector('[aria-label="To"], [aria-label="收件人"]')?.parentElement;
    const sendBtns = [...document.querySelectorAll('button[aria-label="Send"], button[aria-label="发送"]')];
    const send = sendBtns.reverse().find(b => b.offsetParent !== null);
    const sendEnabled = !!(send && !send.disabled && send.getAttribute('aria-disabled') !== 'true');
    if (!toGroup || !sendEnabled) return false;

    const found = new Set();
    const sources = [
      toGroup.innerText || '',
      ...[...toGroup.querySelectorAll('[aria-label]')].map(el => el.getAttribute('aria-label') || ''),
    ];
    for (const src of sources) {
      const matches = src.toLowerCase().match(emailRe);
      if (matches) {
        for (const m of matches) found.add(m);
      }
    }
    const expected = new Set(addrs.map(a => a.toLowerCase()));
    if (found.size !== expected.size) return false;
    for (const a of expected) {
      if (!found.has(a)) return false;
    }
    return true;
  }, targets).catch(() => false);

  if (await checkResolved()) return true;

  // Fallback: Enter + Tab to commit pill if ';' alone didn't resolve
  await page.keyboard.press('Enter').catch(() => {});
  await sleep(800);
  await page.keyboard.press('Tab').catch(() => {});
  await sleep(1200);

  return await checkResolved();
}

async function clickSend(page) {
  const sels = [
    'button[aria-label="Send"]',
    'button[aria-label="发送"]',
    'button[title^="Send"]',
  ];
  let clicked = false;
  for (const s of sels) {
    const b = page.locator(s).last();
    if ((await b.count().catch(() => 0)) && (await b.isVisible().catch(() => false))) {
      await b.click({ timeout: 10000 }).catch(() => {});
      clicked = true;
      break;
    }
  }
  if (!clicked) {
    await page.keyboard.press('Control+Enter').catch(() => {});
  }

  // Wait up to 30s for compose form to disappear (attachments can take >15s).
  // Evaluation errors return null (ambiguous), never false ("confirmed closed").
  for (let i = 0; i < 30; i++) {
    await sleep(1000);
    const stillOpen = await page.evaluate(() => {
      const vis = el => !!(el && el.offsetParent !== null);
      return [...document.querySelectorAll('button')]
        .some(b => vis(b) && /^(Send|发送)$/i.test((b.getAttribute('aria-label') || '').trim()));
    }).catch(() => null);
    if (stillOpen === false) return true;
  }
  return false;
}

async function discardCompose(page) {
  const d = page.locator('button[aria-label="Discard"], button[aria-label="放弃"], button[title*="Discard" i]').first();
  if ((await d.count().catch(() => 0)) && (await d.isVisible().catch(() => false))) {
    await d.click().catch(() => {});
    await sleep(1200);
    const okBtn = page.getByRole('button', { name: /^(OK|Discard|确定)$/i }).first();
    if (await okBtn.isVisible().catch(() => false)) {
      await okBtn.click({ timeout: 5000 }).catch(() => {});
      await sleep(1000);
    }
    return;
  }
  await page.keyboard.press('Escape').catch(() => {});
  await sleep(1000);
}

// ---------- passes ----------
async function seedInbox(page, C, seen, log) {
  if (!(await gotoInbox(page, C))) return { ok: false, error: 'Inbox unreachable during seed' };
  const rows = page.locator(ROW);
  const total = await rows.count();
  const scan = Math.min(total, C.SCAN_ROWS);
  let added = 0;
  for (let i = 0; i < scan; i++) {
    const meta = await readRowMeta(rows.nth(i)).catch(() => null);
    if (meta && !meta.allKeys.some(k => seen.has(k))) {
      seen.add(meta.primaryKey);
      added++;
    }
  }
  saveSeen(C.STATE_FILE, seen);
  log(`SEED complete: scanned=${scan}, newly_recorded=${added}, total_seen=${seen.size}`);
  return { ok: true, added, total };
}

async function pass(page, C, seen, log, { dry = false } = {}) {
  if (!(await gotoInbox(page, C))) {
    log('inbox unreachable');
    return { ok: false, sent: 0, failed: 1, error: 'Inbox unreachable (URL: ' + redactUrl(page.url()) + ')' };
  }

  const activeEmail = await detectActiveMailboxEmail(page);
  if (activeEmail) {
    if (C.ACCOUNT && activeEmail !== C.ACCOUNT.toLowerCase()) {
      const err = `Signed into ${activeEmail}, which does not match configured ACCOUNT (${C.ACCOUNT})`;
      log(err);
      return { ok: false, sent: 0, failed: 1, error: err };
    }
    if (C.TARGETS.includes(activeEmail)) {
      const err = `Refusing to forward back to active mailbox (${activeEmail})`;
      log(err);
      return { ok: false, sent: 0, failed: 1, error: err };
    }
  }

  const rows = page.locator(ROW);
  const total = await rows.count();
  log(`rows: ${total}`);
  if (!total) return { ok: true, sent: 0, failed: 0 };

  const todo = [];
  const scan = Math.min(total, C.SCAN_ROWS);
  for (let i = 0; i < scan; i++) {
    const r = rows.nth(i);
    let meta;
    try { meta = await readRowMeta(r); } catch { continue; }
    if (!meta || !meta.primaryKey) continue;
    if (meta.allKeys.some(k => seen.has(k))) continue;
    if (C.ONLY_UNREAD && !meta.unread) continue;

    if (isSystemMessageLabel(meta.ariaLabel)) {
      log('skipping system/bounce message:', meta.primaryKey);
      seen.add(meta.primaryKey);
      saveSeen(C.STATE_FILE, seen);
      continue;
    }

    if (C.MATCH_FN && !C.MATCH_FN(meta.ariaLabel)) continue;

    if (typeof C.SHOULD_FORWARD === 'function') {
      const keep = await Promise.resolve(
        C.SHOULD_FORWARD({ key: meta.primaryKey, ariaLabel: meta.ariaLabel, unread: meta.unread })
      ).catch(() => false);
      if (!keep) continue;
    }

    todo.push(meta.primaryKey);
    if (todo.length >= C.MAX_PER_LOOP) break;
  }

  log(`candidates: ${todo.length}${dry ? ' [dry]' : ''} -> ${C.TARGET_LABEL}`);
  let sent = 0;
  let failed = 0;
  let lastError = '';

  for (const key of todo) {
    try {
      if (!(await openMsg(page, key))) {
        lastError = `Failed to open message (${key})`;
        log(lastError);
        failed++;
        continue;
      }
      if (!(await triggerForward(page))) {
        lastError = `Failed to open Forward compose (${key})`;
        log(lastError);
        await page.keyboard.press('Escape').catch(() => {});
        failed++;
        continue;
      }
      if (!(await fillTo(page, C.TARGETS))) {
        lastError = `Failed to fill To field with ${C.TARGET_LABEL} (${key})`;
        log(lastError);
        await discardCompose(page);
        failed++;
        continue;
      }

      if (dry) {
        log('DRY ok (not sent):', key);
        await discardCompose(page);
        continue;
      }

      const sentOk = await clickSend(page);
      if (!sentOk) {
        lastError = `Send button clicked but compose did not close (${key})`;
        log(lastError);
        failed++;
        continue;
      }

      seen.add(key);
      saveSeen(C.STATE_FILE, seen);
      sent++;
      log(`SENT: ${key} -> ${C.TARGET_LABEL}`);
      await sleep(C.ACTION_DELAY);
    } catch (e) {
      lastError = `Exception on ${key}: ${e.message}`;
      log(lastError);
      await page.keyboard.press('Escape').catch(() => {});
      await sleep(2000);
      failed++;
    }
  }

  return { ok: failed === 0, sent, failed, error: lastError };
}

// ---------- visible failure recovery window ----------
function tailLog(logFile, lines = 25) {
  try {
    if (!fs.existsSync(logFile)) return '(no log yet)';
    const all = fs.readFileSync(logFile, 'utf8').trim().split(/\r?\n/);
    return all.slice(-lines).join('\n');
  } catch {
    return '(unable to read log)';
  }
}

function escapeHtml(s) {
  return String(s || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function writeAlertHtml(C, title, reason, isAuth) {
  const acctDisplay = C.ACCOUNT || '(configured profile)';
  const html = `<!doctype html>
<html>
<head>
<meta charset="utf-8">
<title>Outlook Auto-Forwarder — Needs Attention</title>
<style>
  body { font-family: "Segoe UI", system-ui, sans-serif; margin: 0; background: #14171f; color: #eef2f7; }
  .bar { background: #c0392b; color: #fff; padding: 18px 28px; font-size: 20px; font-weight: 600; }
  .wrap { max-width: 900px; margin: 24px auto; padding: 0 24px; }
  .card { background: #1e2330; border: 1px solid #30384c; border-radius: 10px; padding: 20px 24px; margin-bottom: 18px; }
  .reason { font-size: 16px; color: #ffd166; margin: 8px 0 0; }
  .meta { color: #9aa7bd; font-size: 13px; margin-top: 10px; }
  ol { line-height: 1.7; }
  pre { background: #0f1218; border: 1px solid #2a3142; border-radius: 8px; padding: 14px; overflow-x: auto; font-size: 12px; color: #c9d4e5; }
</style>
</head>
<body>
  <div class="bar">Outlook Auto-Forwarder Needs Attention — ${escapeHtml(title)}</div>
  <div class="wrap">
    <div class="card">
      <div><strong>Reason:</strong></div>
      <div class="reason">${escapeHtml(reason)}</div>
      <div class="meta">Time: ${escapeHtml(ts())} &nbsp;|&nbsp; Account: ${escapeHtml(acctDisplay)} &nbsp;|&nbsp; Target: ${escapeHtml(C.TARGET_LABEL)}</div>
    </div>
    <div class="card">
      <strong>What to do:</strong>
      ${isAuth
        ? `<ol>
             <li>Switch to the <strong>Outlook / Microsoft Sign-In</strong> tab in this window.</li>
             <li>Sign in to <code>${escapeHtml(acctDisplay)}</code> (complete MFA and choose <strong>Yes</strong> on "Stay signed in?").</li>
             <li>Once the inbox loads, the forwarder will automatically catch up on pending emails and close this window. Background runs will then stay hidden.</li>
           </ol>`
        : `<ol>
             <li>Switch to the <strong>Outlook</strong> tab in this window to see what happened in the mailbox.</li>
             <li>Check the log below for the failing step.</li>
             <li>Close this browser window when done; the scheduled task will resume on its next interval.</li>
           </ol>`}
    </div>
    <div class="card">
      <strong>Recent log (${escapeHtml(C.LOG_FILE)}):</strong>
      <pre>${escapeHtml(tailLog(C.LOG_FILE, 30))}</pre>
    </div>
  </div>
</body>
</html>`;
  try {
    ensureParentDir(C.ALERT_HTML);
    fs.writeFileSync(C.ALERT_HTML, html, 'utf8');
  } catch {}
}

async function openVisibleRecovery(C, seen, log, title, reason, isAuth, { dry = false } = {}) {
  log(`OPENING VISIBLE RECOVERY WINDOW: ${title} — ${reason}`);
  writeAlertHtml(C, title, reason, isAuth);
  const alertUrl = 'file:///' + C.ALERT_HTML.replace(/\\/g, '/');

  let ctx;
  try {
    const launched = await launchBrowser(C, false);
    ctx = launched.ctx;
    const alertPage = launched.page;
    await alertPage.goto(alertUrl, { waitUntil: 'domcontentloaded' }).catch(() => {});

    const mailPage = await ctx.newPage();
    await mailPage.goto(isAuth ? C.LOGIN_ENTRY : C.OWA_INBOX, { waitUntil: 'domcontentloaded', timeout: 60000 }).catch(() => {});

    if (isAuth) {
      await mailPage.bringToFront().catch(() => {});
      await handleAccountPickerAndEmail(mailPage, C, log).catch(() => {});
      const ok = await ensureInteractiveLogin(mailPage, C, log, 0, { skipInitialNav: true });
      if (ok) {
        log('visible recovery succeeded — running catch-up pass');
        const res = await pass(mailPage, C, seen, log, { dry });
        log(`catch-up pass done: sent=${res.sent}, failed=${res.failed}`);
      }
      await ctx.close().catch(() => {});
      return;
    }

    await alertPage.bringToFront().catch(() => {});
    await new Promise(resolve => {
      ctx.on('close', resolve);
    });
  } catch (e) {
    log('visible recovery browser failed:', e.message);
    if (ctx) await ctx.close().catch(() => {});
    openFallbackConsoleWindow(`${title}: ${reason} (Browser launch failed: ${e.message})`, C.LOG_FILE);
  }
}

async function runAuto(C, seen, log, { dry = false } = {}) {
  let lastAuthErr = null;
  let lastPassErr = null;

  for (let attempt = 1; attempt <= 2; attempt++) {
    let ctx;
    try {
      const launched = await launchBrowser(C, true);
      ctx = launched.ctx;
      const page = launched.page;

      const auth = await tryAutoLogin(page, C, log);
      if (!auth.ok) {
        lastAuthErr = auth.reason;
        await ctx.close().catch(() => {});
        ctx = null;
        if (/MFA|password|sign-in required/i.test(auth.reason)) break;
        if (attempt === 1) {
          log('auth attempt 1 failed, retrying in 15s:', auth.reason);
          await sleep(15000);
          continue;
        }
        break;
      }

      lastAuthErr = null;
      const res = await pass(page, C, seen, log, { dry });
      log(`auto pass done: ok=${res.ok}, sent=${res.sent}, failed=${res.failed}`);
      await ctx.close().catch(() => {});
      ctx = null;

      if (res.ok) return;

      lastPassErr = res.error || `${res.failed} message(s) failed to forward`;
      if (attempt === 1) {
        log('pass had failure, retrying once in 15s:', lastPassErr);
        await sleep(15000);
        continue;
      }
      break;
    } catch (e) {
      if (ctx) await ctx.close().catch(() => {});
      lastPassErr = e.message;
      log(`auto attempt ${attempt} exception:`, e.message);
      if (attempt === 1) {
        await sleep(15000);
        continue;
      }
    }
  }

  if (lastAuthErr) {
    await openVisibleRecovery(C, seen, log, 'Sign-In Required', lastAuthErr, true, { dry });
  } else if (lastPassErr) {
    await openVisibleRecovery(C, seen, log, 'Forwarding Failed', lastPassErr, false, { dry });
  }
}

// ---------- main ----------
async function main() {
  let cli;
  try {
    cli = parseArgs(process.argv.slice(2));
  } catch (e) {
    console.error('Error:', e.message);
    process.exit(1);
  }

  if (cli.mode === 'help') {
    console.log(HELP_TEXT);
    return;
  }

  let C;
  try {
    C = loadConfig(cli);
  } catch (e) {
    console.error('Configuration error:', e.message);
    process.exit(1);
  }

  const needsTarget = !['login', 'seed'].includes(cli.mode);
  if (needsTarget && C.TARGETS.length === 0) {
    if (cli.mode !== 'auto' && process.stdin.isTTY) {
      const answer = await promptLine('Forward to email address (comma-separated for multiple): ');
      try {
        C.TARGETS = parseTargets(answer);
        C.TARGET_LABEL = C.TARGETS.join(', ');
      } catch (e) {
        console.error('Error:', e.message);
        process.exit(1);
      }
    }
    if (C.TARGETS.length === 0) {
      console.error('Error: No target email specified. Pass --to <email> or set TARGET in config.js.');
      process.exit(1);
    }
  }

  if (needsTarget && C.ACCOUNT && C.TARGETS.includes(C.ACCOUNT.toLowerCase())) {
    console.error(`Error: Target email matches source ACCOUNT (${C.ACCOUNT}), which would cause a forwarding loop.`);
    process.exit(1);
  }

  const log = createLogger(C.LOG_FILE, C.MAX_LOG_BYTES);
  const lock = acquireLock(C.LOCK_FILE, cli.mode);
  if (!lock.ok) {
    if (cli.mode === 'auto') {
      log(`skipping scheduled run — another instance is active (pid=${lock.holder.pid}, mode=${lock.holder.mode})`);
      return;
    }
    log(`another instance is already running (pid=${lock.holder.pid}, mode=${lock.holder.mode}); exiting`);
    process.exit(1);
  }

  const cleanupLock = () => releaseLock(C.LOCK_FILE);
  process.on('SIGINT', () => { cleanupLock(); process.exit(0); });
  process.on('SIGTERM', () => { cleanupLock(); process.exit(0); });

  let seen;
  try {
    seen = loadSeen(C.STATE_FILE);
  } catch (e) {
    log('FATAL: failed to load forwarding ledger:', e.message);
    if (cli.mode === 'auto') {
      openFallbackConsoleWindow('Corrupt forwarding ledger: ' + e.message, C.LOG_FILE);
    }
    cleanupLock();
    process.exit(1);
  }

  try {
    if (cli.mode === 'auto') {
      await runAuto(C, seen, log, { dry: cli.dry });
      return;
    }

    const headless = cli.headless !== null ? cli.headless : false;
    const { ctx, page } = await launchBrowser(C, headless);
    try {
      const ok = headless
        ? (await tryAutoLogin(page, C, log)).ok
        : await ensureInteractiveLogin(page, C, log, C.LOGIN_WAIT_MS);
      if (!ok) {
        log('abort: unable to reach Outlook mailbox');
        process.exitCode = 1;
        return;
      }

      if (cli.mode === 'login') {
        const ready = await gotoInbox(page, C);
        if (!ready) {
          log('login failed: inbox did not finish loading');
          process.exitCode = 1;
          return;
        }
        const rowCount = await page.locator(ROW).count().catch(() => 0);
        log(`login complete; session persisted in ${C.PROFILE} (visible inbox rows: ${rowCount})`);
        return;
      }

      if (cli.mode === 'seed') {
        const res = await seedInbox(page, C, seen, log);
        if (!res.ok) {
          log('seed failed:', res.error || 'unknown error');
          process.exitCode = 1;
        }
        return;
      }

      if (cli.mode === 'once' || cli.mode === 'dry') {
        const res = await pass(page, C, seen, log, { dry: cli.dry });
        log(`pass complete: ok=${res.ok}, sent=${res.sent}, failed=${res.failed}`);
        if (!res.ok) process.exitCode = 1;
        return;
      }

      log(`loop start -> ${C.TARGET_LABEL} (every ${Math.round(C.POLL_MS / 1000)}s)`);
      for (;;) {
        try {
          const res = await pass(page, C, seen, log, { dry: cli.dry });
          log(`pass done: ok=${res.ok}, sent=${res.sent}, failed=${res.failed}`);
        } catch (e) {
          log('pass error:', e.message);
          await sleep(15000);
        }
        await sleep(C.POLL_MS);
      }
    } finally {
      if (cli.mode !== 'loop') {
        await ctx.close().catch(() => {});
      }
    }
  } catch (e) {
    log('FATAL', e.message);
    if (cli.mode === 'auto') {
      openFallbackConsoleWindow('Fatal crash: ' + e.message, C.LOG_FILE);
    }
    process.exitCode = 1;
  } finally {
    cleanupLock();
  }
}

if (require.main === module) {
  main().catch(e => {
    console.error(`[${ts()}] FATAL`, e.message);
    process.exit(1);
  });
} else {
  module.exports = {
    parseArgs,
    parseTargets,
    compileMatcher,
    deriveUrls,
    isAllowedHost,
    loadConfig,
    computeRowKeys,
    isSystemMessageLabel,
    acquireLock,
    releaseLock,
    loadSeen,
    saveSeen,
    redactUrl,
    isTrustedPasswordOrigin,
    createLogger,
    psSingleQuote,
    buildFallbackPsEncodedCommand,
  };
}
