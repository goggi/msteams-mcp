import { beforeEach, describe, expect, it, vi } from 'vitest';
import type { SessionState } from './session-store.js';

const sessionStoreMocks = vi.hoisted(() => ({
  readSessionState: vi.fn(),
}));

vi.mock('./session-store.js', async () => ({
  ...(await vi.importActual<typeof import('./session-store.js')>('./session-store.js')),
  readSessionState: sessionStoreMocks.readSessionState,
}));

import {
  extractMessageAuth,
  getMessageAuthStatus,
  extractGraphToken,
  getGraphTokenStatus,
} from './token-extractor.js';

function encodeJwtPayload(payload: Record<string, unknown>): string {
  const encoded = Buffer.from(JSON.stringify(payload)).toString('base64url');
  return `eyJhbGciOiJub25lIn0.${encoded}.signature`;
}

function makeState(cookies: SessionState['cookies']): SessionState {
  return { cookies, origins: [] };
}

function cookie(name: string, domain: string, value: string) {
  return { name, domain, value };
}

const validSkypeToken = encodeJwtPayload({
  exp: Math.floor(Date.now() / 1000) + 3600,
  skypeid: 'orgid:skype-user',
});
const expiredSkypeToken = encodeJwtPayload({
  exp: Math.floor(Date.now() / 1000) - 3600,
  skypeid: 'orgid:skype-user',
});
const validAuthToken = encodeJwtPayload({ oid: 'auth-user' });

describe('Teams cookie domain handling', () => {
  beforeEach(() => {
    sessionStoreMocks.readSessionState.mockReset();
  });

  it('extracts legacy root and asyncgw cookies', () => {
    const state = makeState([
      cookie('skypetoken_asm', '.asyncgw.teams.microsoft.com', validSkypeToken),
      cookie('authtoken', 'teams.microsoft.com', `Bearer=${encodeURIComponent(validAuthToken)}`),
    ]);

    expect(extractMessageAuth(state)).toEqual({
      skypeToken: validSkypeToken,
      authToken: validAuthToken,
      userMri: '8:orgid:skype-user',
    });
  });

  it('combines modern cloud authtoken with the legacy asyncgw Skype token', () => {
    const state = makeState([
      cookie('authtoken', 'TEAMS.CLOUD.MICROSOFT', validAuthToken),
      cookie('skypetoken_asm', '.ASYNCGW.TEAMS.MICROSOFT.COM', validSkypeToken),
    ]);

    expect(extractMessageAuth(state)?.authToken).toBe(validAuthToken);
  });

  it('reports expiry diagnostics for a cloud Skype cookie', () => {
    sessionStoreMocks.readSessionState.mockReturnValue(makeState([
      cookie('skypetoken_asm', '.teams.cloud.microsoft', expiredSkypeToken),
    ]));

    const status = getMessageAuthStatus();
    expect(status.hasToken).toBe(false);
    expect(status.expiresAt).toBeDefined();
    expect(status.minutesRemaining).toBe(0);
  });

  it.each([
    '',
    '.teams.microsoft.com.evil.test',
    'evilteams.microsoft.com',
    '.teams.microsoft.com.',
    'https://teams.microsoft.com',
    '.teams..microsoft.com',
    '.microsoft.com',
    '.asm.skype.com',
  ])('does not accept an untrusted cookie domain: %s', (domain) => {
    const state = makeState([
      cookie('skypetoken_asm', domain, validSkypeToken),
      cookie('authtoken', domain, validAuthToken),
    ]);

    expect(extractMessageAuth(state)).toBeNull();
  });

  it('keeps missing cookies and MRI failure behavior unchanged', () => {
    expect(extractMessageAuth(makeState([]))).toBeNull();
    expect(extractMessageAuth(makeState([
      cookie('skypetoken_asm', 'teams.microsoft.com', encodeJwtPayload({})),
      cookie('authtoken', 'teams.microsoft.com', encodeJwtPayload({})),
    ]))).toBeNull();
  });

  it('keeps status false when the Skype cookie is absent', () => {
    sessionStoreMocks.readSessionState.mockReturnValue(makeState([
      cookie('authtoken', 'teams.microsoft.com', validAuthToken),
    ]));

    expect(getMessageAuthStatus()).toEqual({ hasToken: false });
  });
});

describe('Microsoft Graph token extraction', () => {
  it('prefers valid Graph tokens with Mail.Read/Mail.ReadWrite scope', () => {
    const mailToken = encodeJwtPayload({
      aud: 'https://graph.microsoft.com',
      scp: 'Mail.Read Mail.ReadWrite User.ReadBasic.All',
      exp: Math.floor(Date.now() / 1000) + 3600,
    });
    const otherToken = encodeJwtPayload({
      aud: 'https://graph.microsoft.com',
      scp: 'User.ReadBasic.All',
      exp: Math.floor(Date.now() / 1000) + 7200,
    });
    const state: SessionState = {
      cookies: [],
      origins: [{
        origin: 'https://teams.cloud.microsoft',
        localStorage: [
          { name: 'k1', value: JSON.stringify({ target: 'https://graph.microsoft.com/User.ReadBasic.All', secret: otherToken }) },
          { name: 'k2', value: JSON.stringify({ target: 'https://graph.microsoft.com/Mail.ReadWrite', secret: mailToken }) },
        ],
      }],
    };

    const extracted = extractGraphToken(state);
    expect(extracted?.token).toBe(mailToken);
    expect(getGraphTokenStatus(state)).toMatchObject({
      hasToken: true,
      hasMailRead: true,
    });
  });

  it('ignores expired Graph tokens', () => {
    const expired = encodeJwtPayload({
      aud: 'https://graph.microsoft.com',
      scp: 'Mail.Read',
      exp: Math.floor(Date.now() / 1000) - 60,
    });
    const state: SessionState = {
      cookies: [],
      origins: [{
        origin: 'https://teams.cloud.microsoft',
        localStorage: [
          { name: 'k1', value: JSON.stringify({ target: 'https://graph.microsoft.com/Mail.Read', secret: expired }) },
        ],
      }],
    };

    expect(extractGraphToken(state)).toBeNull();
    expect(getGraphTokenStatus(state)).toEqual({ hasToken: false });
  });
});
