import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { noRedirectFetch } from './safe-fetch.js';

async function withFetchSpy(fn: (seen: RequestInit[]) => Promise<void>) {
  const original = globalThis.fetch;
  const seen: RequestInit[] = [];
  globalThis.fetch = (async (_input: any, init?: RequestInit) => {
    seen.push(init ?? {});
    return new Response('ok');
  }) as typeof fetch;
  try {
    await fn(seen);
  } finally {
    globalThis.fetch = original;
  }
}

describe('noRedirectFetch', () => {
  it('forces redirect: error on every request and preserves other init', async () => {
    await withFetchSpy(async (seen) => {
      const res = await noRedirectFetch('https://example.com/', {
        headers: { Authorization: 'Basic synthetic' },
      });
      assert.equal(await res.text(), 'ok');
      assert.equal(seen.length, 1);
      assert.equal(seen[0].redirect, 'error');
      assert.deepEqual(seen[0].headers, { Authorization: 'Basic synthetic' });
    });
  });

  it('preserves redirect: manual (never follows) for tsdav service discovery', async () => {
    await withFetchSpy(async (seen) => {
      await noRedirectFetch('https://example.com/', { redirect: 'manual' });
      assert.equal(seen[0].redirect, 'manual');
    });
  });

  it('forces redirect: error even when a caller requests follow', async () => {
    await withFetchSpy(async (seen) => {
      await noRedirectFetch('https://example.com/', { redirect: 'follow' });
      assert.equal(seen[0].redirect, 'error');
    });
  });
});
