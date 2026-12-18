import { describe, expect, it } from 'vitest';
import { COPILOT_AUDIENCE, validateCopilotEndpoint, validateCopilotToken } from './session.js';

const token = (audience: string, exp = Math.floor(Date.now() / 1000) + 3600) => {
  const encode = (value: unknown) => Buffer.from(JSON.stringify(value)).toString('base64url');
  return `${encode({ alg: 'none' })}.${encode({ aud: audience, exp })}.signature`;
};

describe('Copilot session validation', () => {
  it('accepts only the observed Chathub endpoint shape', () => {
    const endpoint = 'wss://substrate.office.com/m365Copilot/Chathub/123e4567-e89b-12d3-a456-426614174000@123e4567-e89b-12d3-a456-426614174001?source=officeweb&product=officeweb';
    expect(validateCopilotEndpoint(endpoint)).toContain('/m365Copilot/Chathub/');
    expect(() => validateCopilotEndpoint(endpoint.replace('wss:', 'https:'))).toThrow();
    expect(() => validateCopilotEndpoint(`${endpoint}&access_token=secret`)).toThrow();
    expect(() => validateCopilotEndpoint(endpoint.replace('substrate.office.com', 'evil.example'))).toThrow();
  });

  it('requires the exact substrate audience and future expiry', () => {
    expect(validateCopilotToken(token(COPILOT_AUDIENCE)).expiresAt).toBeGreaterThan(Date.now());
    expect(() => validateCopilotToken(token('https://example.test'))).toThrow(/audience/);
    expect(() => validateCopilotToken(token(COPILOT_AUDIENCE, 1))).toThrow(/Expired/);
  });
});
