/** Secure, validated Copilot browser-session credentials. */

import * as fs from 'node:fs';
import * as path from 'node:path';
import { CONFIG_DIR } from '../auth/session-store.js';
import { decrypt, encrypt, isEncrypted } from '../auth/crypto.js';

export const COPILOT_AUDIENCE = 'https://substrate.office.com/sydney';
export const COPILOT_HOST = 'substrate.office.com';
export const COPILOT_SESSION_PATH = path.join(CONFIG_DIR, 'copilot-session.json');

/** Query parameters observed on the Copilot route and safe to persist. */
export const COPILOT_ROUTE_QUERY_KEYS = [
  'source',
  'product',
  'agentHost',
  'licenseType',
  'isEdu',
  'agent',
  'scenario',
] as const;

export interface CopilotIdentity {
  source: string;
  product: string;
  agentHost: string;
  licenseType: string;
  isEdu: boolean;
  agent: string;
  scenario: string;
}

export interface CopilotSession {
  endpoint: string;
  token: string;
  expiresAt: number;
  audience: typeof COPILOT_AUDIENCE;
  identity: CopilotIdentity;
  capturedAt: number;
}

function isSafeText(value: unknown, max = 256): value is string {
  return typeof value === 'string' && value.length > 0 && value.length <= max && !hasUnsafeControl(value);
}

function hasUnsafeControl(value: string): boolean {
  for (let index = 0; index < value.length; index++) {
    const code = value.charCodeAt(index);
    if ((code >= 0 && code <= 31) || code === 127) return true;
  }
  return false;
}

function isIdentity(value: unknown): value is CopilotIdentity {
  if (!value || typeof value !== 'object') return false;
  const identity = value as Record<string, unknown>;
  return isSafeText(identity.source) && isSafeText(identity.product) &&
    isSafeText(identity.agentHost) && isSafeText(identity.licenseType) &&
    typeof identity.isEdu === 'boolean' && isSafeText(identity.agent) &&
    isSafeText(identity.scenario);
}

export function validateCopilotEndpoint(raw: unknown): string {
  if (!isSafeText(raw, 2048)) throw new Error('Invalid Copilot endpoint');
  let url: URL;
  try {
    url = new URL(raw);
  } catch {
    throw new Error('Invalid Copilot endpoint');
  }
  if (url.protocol !== 'wss:' || url.hostname !== COPILOT_HOST || url.username || url.password || url.port || url.hash ||
      !/^\/m365Copilot\/Chathub\/[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}@[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(url.pathname)) {
    throw new Error('Invalid Copilot endpoint');
  }
  for (const key of url.searchParams.keys()) {
    if (!(COPILOT_ROUTE_QUERY_KEYS as readonly string[]).includes(key)) {
      throw new Error('Invalid Copilot endpoint parameters');
    }
  }
  url.searchParams.sort();
  return url.toString();
}

export function validateCopilotSession(value: unknown, now = Date.now()): CopilotSession {
  if (!value || typeof value !== 'object') throw new Error('Invalid Copilot session');
  const session = value as Record<string, unknown>;
  const endpoint = validateCopilotEndpoint(session.endpoint);
  if (!isSafeText(session.token, 20000) || hasUnsafeControl(session.token)) {
    throw new Error('Invalid Copilot token');
  }
  const tokenClaims = validateCopilotToken(session.token, now);
  if (session.audience !== COPILOT_AUDIENCE) throw new Error('Invalid Copilot token audience');
  if (typeof session.expiresAt !== 'number' || !Number.isFinite(session.expiresAt) || session.expiresAt <= now) {
    throw new Error('Expired Copilot session');
  }
  if (typeof session.capturedAt !== 'number' || !Number.isFinite(session.capturedAt) || session.capturedAt <= 0) {
    throw new Error('Invalid Copilot session timestamp');
  }
  if (!isIdentity(session.identity)) throw new Error('Invalid Copilot identity');
  if (Math.abs(session.expiresAt - tokenClaims.expiresAt) > 1000) throw new Error('Invalid Copilot expiry');
  return {
    endpoint,
    token: session.token,
    expiresAt: session.expiresAt,
    audience: COPILOT_AUDIENCE,
    identity: session.identity,
    capturedAt: session.capturedAt,
  };
}

function ensureConfigDir(): void {
  fs.mkdirSync(CONFIG_DIR, { recursive: true, mode: 0o700 });
  try { fs.chmodSync(CONFIG_DIR, 0o700); } catch { /* best effort on Windows */ }
}

export function readCopilotSession(now = Date.now()): CopilotSession | null {
  if (!fs.existsSync(COPILOT_SESSION_PATH)) return null;
  try {
    const outer = JSON.parse(fs.readFileSync(COPILOT_SESSION_PATH, 'utf8')) as unknown;
    if (!isEncrypted(outer)) return null;
    return validateCopilotSession(JSON.parse(decrypt(outer)) as unknown, now);
  } catch (error) {
    const code = (error as NodeJS.ErrnoException).code;
    if (code === 'EACCES' || code === 'EPERM') throw new Error('Copilot session unavailable');
    return null;
  }
}

export function writeCopilotSession(session: CopilotSession): void {
  const validated = validateCopilotSession(session, 0);
  ensureConfigDir();
  fs.writeFileSync(COPILOT_SESSION_PATH, JSON.stringify(encrypt(JSON.stringify(validated)), null, 2), {
    encoding: 'utf8', mode: 0o600,
  });
  try { fs.chmodSync(COPILOT_SESSION_PATH, 0o600); } catch { /* best effort on Windows */ }
}

export function clearCopilotSession(): void {
  try { fs.unlinkSync(COPILOT_SESSION_PATH); } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error;
  }
}

export function isCopilotSessionValid(session: CopilotSession | null, now = Date.now()): session is CopilotSession {
  return session !== null && session.expiresAt > now;
}

/** Extract and validate a JWT expiry/audience without retaining its claims. */
export function validateCopilotToken(token: string, now = Date.now()): { expiresAt: number } {
  const parts = token.split('.');
  if (parts.length !== 3) throw new Error('Invalid Copilot token');
  let payload: unknown;
  try { payload = JSON.parse(Buffer.from(parts[1], 'base64url').toString('utf8')); } catch {
    throw new Error('Invalid Copilot token');
  }
  if (!payload || typeof payload !== 'object') throw new Error('Invalid Copilot token');
  const claims = payload as Record<string, unknown>;
  const aud = claims.aud;
  const audienceOk = aud === COPILOT_AUDIENCE || (Array.isArray(aud) && aud.includes(COPILOT_AUDIENCE));
  if (!audienceOk) throw new Error('Invalid Copilot token audience');
  if (typeof claims.exp !== 'number' || !Number.isFinite(claims.exp) || claims.exp * 1000 <= now) {
    throw new Error('Expired Copilot token');
  }
  return { expiresAt: claims.exp * 1000 };
}
