import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import {
  accountCachePath,
  accountFlag,
  normalizeAccountName,
  resolveAccount,
} from './accounts.js';
import { parseArgs } from './args.js';
import { resolveConfig } from './config.js';
import { UsageError } from './errors.js';
import { assertKnownFlags } from './flagSpec.js';

const HOME = '/tmp/afk-home-test';
const ENV = { AFK_HOME: HOME };
const STATE = join(HOME, 'state', 'outlook');

describe('resolveAccount precedence', () => {
  it('defaults to the legacy token.json so existing installs need no migration', () => {
    expect(resolveAccount(undefined, ENV)).toEqual({
      name: 'default',
      path: join(STATE, 'token.json'),
      source: 'default',
    });
  });

  it('OUTLOOK_ACCOUNT selects a named cache under accounts/', () => {
    expect(resolveAccount(undefined, { ...ENV, OUTLOOK_ACCOUNT: 'work' })).toEqual({
      name: 'work',
      path: join(STATE, 'accounts', 'work.json'),
      source: 'env',
    });
  });

  it('--account beats OUTLOOK_ACCOUNT', () => {
    const r = resolveAccount('personal', { ...ENV, OUTLOOK_ACCOUNT: 'work' });
    expect(r.name).toBe('personal');
    expect(r.source).toBe('flag');
  });

  it('GRAPH_TOKEN_CACHE alone still works as an explicit file', () => {
    expect(resolveAccount(undefined, { ...ENV, GRAPH_TOKEN_CACHE: '/x/agent.json' })).toEqual({
      name: undefined,
      path: '/x/agent.json',
      source: 'cache-override',
    });
  });

  it('`default` by name maps to token.json, not accounts/default.json', () => {
    expect(resolveAccount('default', ENV).path).toBe(join(STATE, 'token.json'));
  });

  it('normalizes case and whitespace', () => {
    expect(resolveAccount('  Work ', ENV).name).toBe('work');
  });
});

describe('resolveAccount refusals', () => {
  it('refuses --account combined with GRAPH_TOKEN_CACHE rather than escaping the scoped cache', () => {
    expect(() =>
      resolveAccount('personal', { ...ENV, GRAPH_TOKEN_CACHE: '/x/agent.json' }),
    ).toThrow(/cannot be combined with GRAPH_TOKEN_CACHE/);
  });

  it('refuses OUTLOOK_ACCOUNT combined with GRAPH_TOKEN_CACHE', () => {
    expect(() =>
      resolveAccount(undefined, {
        ...ENV,
        OUTLOOK_ACCOUNT: 'work',
        GRAPH_TOKEN_CACHE: '/x/agent.json',
      }),
    ).toThrow(/OUTLOOK_ACCOUNT \(work\) cannot be combined/);
  });

  it('error message does not contain the cache path', () => {
    expect(() =>
      resolveAccount('personal', { ...ENV, GRAPH_TOKEN_CACHE: '/x/agent.json' }),
    ).toThrow(expect.objectContaining({ message: expect.not.stringContaining('/x/agent.json') }));
  });

  it('a bare --account with no value is a usage error', () => {
    expect(() => resolveAccount(true, ENV)).toThrow(UsageError);
    expect(() => resolveAccount('  ', ENV)).toThrow(/requires a name/);
  });

  it('OUTLOOK_ACCOUNT=default with GRAPH_TOKEN_CACHE is still refused (ambiguous)', () => {
    expect(() =>
      resolveAccount(undefined, { ...ENV, OUTLOOK_ACCOUNT: 'default', GRAPH_TOKEN_CACHE: '/x/a.json' }),
    ).toThrow(UsageError);
  });

  it.each(['con', 'NUL', 'aux', 'prn', 'com1', 'lpt9', 'nul.work', 'con.json'])(
    'rejects Windows reserved device name %j',
    (name) => {
      expect(() => normalizeAccountName(name, '--account')).toThrow(/reserved device name/);
    },
  );

  it.each(['console', 'nully', 'com', 'com10', 'work.con'])('does not over-reject %j', (name) => {
    expect(normalizeAccountName(name, '--account')).toBe(name);
  });

  it('--no-account is a usage error', () => {
    expect(() => resolveAccount(false, ENV)).toThrow(UsageError);
  });

  it.each(['../evil', 'a/b', 'a\\b', '.hidden', '..', '-x', 'x'.repeat(65), 'sp ace'])(
    'rejects unsafe or invalid name %j',
    (name) => {
      expect(() => normalizeAccountName(name, '--account')).toThrow(UsageError);
    },
  );

  it.each(['work', 'me@contoso.com', 'a_b-c.d', '0'])('accepts %j', (name) => {
    expect(normalizeAccountName(name, '--account')).toBe(name);
  });
});

describe('accountCachePath', () => {
  it('never leaves the accounts directory for a validated name', () => {
    const p = accountCachePath(normalizeAccountName('me@contoso.com', 't'), ENV);
    expect(p).toBe(join(STATE, 'accounts', 'me@contoso.com.json'));
  });
});

describe('accountFlag + argv', () => {
  it('reads --account <name> and --account=<name>', () => {
    expect(accountFlag(parseArgs(['inbox', '--account', 'work']))).toBe('work');
    expect(accountFlag(parseArgs(['--account=work']))).toBe('work');
  });

  it('reports a trailing bare --account as true (then refused by resolveAccount)', () => {
    expect(accountFlag(parseArgs(['--account']))).toBe(true);
    expect(accountFlag(parseArgs(['--account', '--json']))).toBe(true);
  });

  it('is undefined when absent', () => {
    expect(accountFlag(parseArgs(['--json']))).toBeUndefined();
  });

  it('--account= (empty) is refused as a missing name', () => {
    expect(() => resolveAccount(accountFlag(parseArgs(['--account='])), ENV)).toThrow(/requires a name/);
  });

  it('two different --account names are a usage error, not last-wins', () => {
    expect(() => accountFlag(parseArgs(['--account', 'personal', 'x', '--account', 'work']))).toThrow(
      /more than once with different names/,
    );
  });

  it('repeating the same name (any case) is fine', () => {
    expect(accountFlag(parseArgs(['--account', 'work', '--account=Work']))).toBe('Work');
  });

  it('--account is accepted on every command by the unknown-flag gate', () => {
    expect(() => assertKnownFlags('send', ['account', 'to'])).not.toThrow();
    expect(() => assertKnownFlags('me', ['account'])).not.toThrow();
  });
});

describe('resolveConfig with an account', () => {
  it('uses the resolved account path for the token cache', () => {
    const account = resolveAccount('work', ENV);
    const cfg = resolveConfig({ ...ENV, GRAPH_CLIENT_ID: 'cid' }, ['clientId'], account);
    expect(cfg.tokenCachePath).toBe(join(STATE, 'accounts', 'work.json'));
  });

  it('without an account keeps the pre-existing behavior', () => {
    const cfg = resolveConfig({ ...ENV, GRAPH_CLIENT_ID: 'cid' });
    expect(cfg.tokenCachePath).toBe(join(STATE, 'token.json'));
  });
});
