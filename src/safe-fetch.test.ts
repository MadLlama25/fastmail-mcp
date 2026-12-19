import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { noRedirectFetch } from './safe-fetch.js';

describe('noRedirectFetch', () => {
  it('forces redirect: error on every request and preserves other init', async () => {
    const original = globalThis.fetch;
    const seen: RequestInit[] = [];
    globalThis.fetch = (async (_input: any, init?: RequestInit) => {
      seen.push(init ?? {});
      return new Response('ok');
    }) as typeof fetch;
    try {
      const res = await noRedirectFetch('https://example.com/', {
        headers: { Authorization: 'Basic synthetic' },
      });
      assert.equal(await res.text(), 'ok');
      assert.equal(seen.length, 1);
      assert.equal(seen[0].redirect, 'error');
      assert.deepEqual(seen[0].headers, { Authorization: 'Basic synthetic' });
    } finally {
      globalThis.fetch = original;
    }
  });
});
