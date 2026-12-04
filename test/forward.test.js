'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');

const {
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
  buildFallbackPsEncodedCommand,
} = require('../forward.js');

test('parseArgs handles subcommands, legacy flags, and options', () => {
  const a = parseArgs(['--to', 'alice@example.com', '--dry', '--unread-only', '--max', '5']);
  assert.equal(a.mode, 'dry');
  assert.equal(a.dry, true);
  assert.equal(a.to, 'alice@example.com');
  assert.equal(a.onlyUnread, true);
  assert.equal(a.max, 5);

  const b = parseArgs(['loop', '--to=a@example.com,b@example.com', '--match', '/invoice/i']);
  assert.equal(b.mode, 'loop');
  assert.equal(b.dry, false);
  assert.equal(b.to, 'a@example.com,b@example.com');
  assert.equal(b.match, '/invoice/i');

  const c = parseArgs(['--auto']);
  assert.equal(c.mode, 'auto');

  const d = parseArgs([]);
  assert.equal(d.mode, 'once');

  assert.throws(() => parseArgs(['login', 'loop']), /Conflicting modes/);
  assert.throws(() => parseArgs(['--max', '0']), /Invalid value/);
  assert.throws(() => parseArgs(['--max', '2x']), /Invalid value/);
  assert.throws(() => parseArgs(['--match', '--dry']), /Missing value/);
  assert.throws(() => parseArgs(['--unknown']), /Unknown argument/);
});

test('parseTargets validates and deduplicates recipients', () => {
  assert.deepEqual(
    parseTargets('Alice@Example.com, bob@example.com; alice@example.com'),
    ['alice@example.com', 'bob@example.com']
  );
  assert.deepEqual(parseTargets(''), []);
  assert.throws(() => parseTargets('not-an-email'), /Invalid recipient/);
});

test('compileMatcher supports substring and regex patterns', () => {
  const sub = compileMatcher('Invoice');
  assert.equal(sub('Monthly invoice attached'), true);
  assert.equal(sub('Weekly newsletter'), false);

  const re = compileMatcher('/order #\\d+/i');
  assert.equal(re('Confirmation: Order #12345'), true);
  assert.equal(re('Confirmation: Order pending'), false);
});

test('deriveUrls and isAllowedHost enforce account types', () => {
  const work = deriveUrls('user@school.edu', 'work');
  assert.equal(work.owaInbox, 'https://outlook.cloud.microsoft/mail/inbox');
  assert.equal(
    work.loginEntry,
    'https://outlook.cloud.microsoft/mail/?realm=school.edu&login_hint=user%40school.edu'
  );

  const personal = deriveUrls('me@outlook.com', 'personal');
  assert.equal(personal.owaInbox, 'https://outlook.live.com/mail/0/inbox');
  assert.equal(personal.loginEntry, 'https://outlook.live.com/mail/0/?login_hint=me%40outlook.com');

  const anyConsumer = deriveUrls('me@hotmail.com', 'any');
  assert.equal(anyConsumer.owaInbox, 'https://outlook.live.com/mail/0/inbox');

  assert.equal(isAllowedHost('https://outlook.cloud.microsoft/mail/inbox', 'work'), true);
  assert.equal(isAllowedHost('https://outlook.office.com/mail/inbox', 'work'), true);
  assert.equal(isAllowedHost('https://outlook.live.com/mail/0/inbox', 'work'), false);
  assert.equal(isAllowedHost('https://outlook.live.com/mail/0/inbox', 'personal'), true);
  assert.equal(isAllowedHost('https://outlook.live.com/mail/0/inbox', 'any'), true);
});

test('computeRowKeys prefers stable item id and keeps legacy convid key', () => {
  const res = computeRowKeys({
    id: 'AQMkADAwATM0MDAAMS1iNTk3LWRiNGItMDACLTAwCgBGAAAD',
    convId: 'AAQkADAwATM0MDAAMS1iNTk3',
    ariaLabel: 'Unread Alice Hello',
  });
  assert.equal(res.primaryKey, 'id:AQMkADAwATM0MDAAMS1iNTk3LWRiNGItMDACLTAwCgBGAAAD');
  assert.deepEqual(res.allKeys, [
    'id:AQMkADAwATM0MDAAMS1iNTk3LWRiNGItMDACLTAwCgBGAAAD',
    'convid:AAQkADAwATM0MDAAMS1iNTk3',
  ]);

  const transient = computeRowKeys({
    id: 'row-123456789012',
    convId: 'AAQkCONV',
    ariaLabel: 'Bob Subject',
  });
  assert.equal(transient.primaryKey, 'convid:AAQkCONV');
});

test('isSystemMessageLabel filters bounce loops and Exchange NDRs', () => {
  assert.equal(isSystemMessageLabel('Unread Microsoft Outlook Undeliverable: Test'), true);
  assert.equal(isSystemMessageLabel('FW: Delivery has failed to these recipients'), true);
  assert.equal(isSystemMessageLabel('Alice Quarterly report'), false);
});

test('lockfile prevents concurrent instances and cleans up', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'outlook-fwd-test-'));
  const lockFile = path.join(dir, 'forward.lock');
  try {
    const first = acquireLock(lockFile, 'once');
    assert.equal(first.ok, true);
    assert.equal(fs.existsSync(lockFile), true);

    // Stale PID lockfile should be replaced automatically
    fs.writeFileSync(lockFile, JSON.stringify({ pid: 99999999, mode: 'auto' }));
    const recovered = acquireLock(lockFile, 'once');
    assert.equal(recovered.ok, true);

    // Newly created empty lockfile (race mid-write) must not be unlinked
    fs.writeFileSync(lockFile, '');
    const contested = acquireLock(lockFile, 'once');
    assert.equal(contested.ok, false);
    fs.unlinkSync(lockFile);

    const reacquired = acquireLock(lockFile, 'once');
    assert.equal(reacquired.ok, true);
    releaseLock(lockFile);
    assert.equal(fs.existsSync(lockFile), false);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('ledger fails closed on corrupt JSON and writes atomically', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'outlook-fwd-ledger-'));
  const stateFile = path.join(dir, 'forwarded.json');
  try {
    assert.equal(loadSeen(stateFile).size, 0);

    saveSeen(stateFile, new Set(['id:abc', 'convid:xyz']));
    const loaded = loadSeen(stateFile);
    assert.equal(loaded.has('id:abc'), true);
    assert.equal(loaded.has('convid:xyz'), true);

    fs.writeFileSync(stateFile, '{corrupt json', 'utf8');
    assert.throws(() => loadSeen(stateFile));
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('redactUrl strips query/hash and isTrustedPasswordOrigin restricts autofill', () => {
  assert.equal(
    redactUrl('https://login.microsoftonline.com/common/oauth2/authorize?client_id=123#secret'),
    'https://login.microsoftonline.com/common/oauth2/authorize'
  );
  assert.equal(isTrustedPasswordOrigin('https://login.microsoftonline.com/common/login', 'u@org.edu'), true);
  assert.equal(isTrustedPasswordOrigin('https://adfs.org.edu/adfs/ls/', 'u@org.edu'), true);
  assert.equal(isTrustedPasswordOrigin('http://login.microsoftonline.com/common/login', 'u@org.edu'), false);
  assert.equal(isTrustedPasswordOrigin('https://evil.example.com/login', 'u@org.edu'), false);
});

test('logger rotates when exceeding MAX_LOG_BYTES', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'outlook-fwd-log-'));
  const logFile = path.join(dir, 'forward.log');
  try {
    const log = createLogger(logFile, 40);
    log('first message that is definitely over forty bytes long');
    log('second message triggers rotation');
    assert.equal(fs.existsSync(logFile), true);
    assert.equal(fs.existsSync(logFile + '.1'), true);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test('buildFallbackPsEncodedCommand safely encodes special PowerShell characters', () => {
  const encoded = buildFallbackPsEncodedCommand("Bad $(Get-Process) 'quote' $env:PATH", 'C:\\tmp\\a.log');
  const decoded = Buffer.from(encoded, 'base64').toString('utf16le');
  assert.match(decoded, /'Bad \$\(Get-Process\) ''quote'' \$env:PATH'/);
});

test('loadConfig works without config.js and applies CLI overrides', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'outlook-fwd-cfg-'));
  try {
    const cli = parseArgs(['once', '--to', 'dest@example.com', '--account', 'me@org.edu']);
    const cfg = loadConfig(cli, dir);
    assert.deepEqual(cfg.TARGETS, ['dest@example.com']);
    assert.equal(cfg.ACCOUNT, 'me@org.edu');
    assert.equal(cfg.PROFILE, path.resolve(dir, 'data/browser-profile'));
    assert.match(cfg.LOGIN_ENTRY, /realm=org\.edu/);
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
});
