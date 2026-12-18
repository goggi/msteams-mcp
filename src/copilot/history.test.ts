import { describe, expect, it } from 'vitest';
import { decodeSeroval, encodeDeleteBody, parseDeleteResponse } from './history.js';

const ID = '6fb249ac-1111-4222-8333-944455556666';

/** Shaped like the server function's real reply (values trimmed). */
function response(ids: string[], zero: boolean): string {
  return JSON.stringify({ t: 10, i: 0, p: { k: ['result'], v: [{ t: 10, i: 1, p: { k: ['store', 'result', 'meta'], v: [
    { t: 10, i: 2, p: { k: ['currentOpenedDialog', 'lastConversationActionMetrics'], v: [
      { t: 10, i: 3, p: { k: ['name', 'props'], v: [{ t: 1, s: 'None' }, { t: 2, s: 1 }] }, o: 0 },
      { t: 10, i: 4, p: { k: ['conversationCount', 'statusCode', 'isZeroConversationDelete'], v: [{ t: 0, s: 1 }, { t: 0, s: 200 }, { t: 2, s: zero ? 2 : 3 }] }, o: 0 },
    ] }, o: 0 },
    { t: 10, i: 5, p: { k: ['conversationIdsDeleted'], v: [{ t: 9, i: 6, a: ids.map(s => ({ t: 1, s })), o: 0 }] }, o: 0 },
    { t: 10, i: 7, p: { k: ['runClientStoreUpdater'], v: [{ t: 2, s: 2 }] }, o: 0 },
  ] }, o: 0 }] }, o: 0 });
}

describe('Copilot history delete wire format', () => {
  it('encodes a DeleteConversation call for one conversation', () => {
    const decoded = decodeSeroval(JSON.parse(encodeDeleteBody(ID)).t) as { data: Record<string, unknown> };
    expect(decoded.data).toEqual({ action: 'DeleteConversation', conversationId: ID, state: {}, conversationHistoryFilter: undefined });
  });

  it('refuses anything but a conversation ID', () => {
    expect(() => encodeDeleteBody('x","action":"Other')).toThrow('Invalid Copilot conversation ID');
  });

  it('reads whether the conversation was deleted', () => {
    expect(parseDeleteResponse(response([ID], false), ID)).toBe(true);
    expect(parseDeleteResponse(response([], false), ID)).toBe(true);
    expect(parseDeleteResponse(response([], true), ID)).toBe(false);
  });

  it('rejects responses that are not delete results', () => {
    expect(() => parseDeleteResponse('<html>', ID)).toThrow('invalid JSON');
    expect(() => parseDeleteResponse(JSON.stringify({ t: 10, i: 0, p: { k: ['result'], v: [{ t: 1, s: 'error' }] } }), ID)).toThrow('unexpected response');
  });

  it('resolves references and stops on absurd nesting', () => {
    expect(decodeSeroval({ t: 9, i: 0, a: [{ t: 10, i: 1, p: { k: ['a'], v: [{ t: 0, s: 1 }] } }, { t: 4, i: 1 }] })).toEqual([{ a: 1 }, { a: 1 }]);
    let deep: unknown = { t: 0, s: 1 };
    for (let i = 0; i < 70; i++) deep = { t: 9, a: [deep] };
    expect(() => decodeSeroval(deep)).toThrow('too deeply nested');
  });
});
