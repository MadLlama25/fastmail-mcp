import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import {
  buildMailboxPathMap,
  sanitizeEmailOutput,
  stripInternalKeywords,
  stripNullish,
  stripPreviewPadding,
} from './email-format.js';

describe('stripPreviewPadding', () => {
  it('removes Fastmail invisible padding characters from previews', () => {
    assert.equal(stripPreviewPadding('Hello\u034F world\u200C\uFEFF!'), 'Hello world!');
    assert.equal(stripPreviewPadding('plain text'), 'plain text');
    assert.equal(stripPreviewPadding(undefined), undefined);
  });

  it('collapses whitespace left behind by padding and trims the ends', () => {
    assert.equal(stripPreviewPadding('  eBay\u034F   \u034F  deal  \u200C  '), 'eBay deal');
    assert.equal(stripPreviewPadding('Ally\uFEFF     bonus\t\nnow  '), 'Ally bonus now');
    assert.equal(stripPreviewPadding('   '), '');
  });
});

describe('stripNullish', () => {
  it('drops null/undefined object keys recursively and preserves false, zero, and empty strings', () => {
    assert.deepEqual(stripNullish({
      a: null, b: undefined, c: false, d: 0, e: '', f: { g: null, h: [null, { i: undefined, j: 1 }] },
    }), { c: false, d: 0, e: '', f: { h: [null, { j: 1 }] } });
  });
});

describe('stripInternalKeywords', () => {
  it('removes $x-* internal keywords and keeps standard/meaningful flags', () => {
    assert.deepEqual(stripInternalKeywords({
      '$x-me-annot-2': true, '$seen': true, '$draft': true, '$flagged': true,
    }), { '$seen': true, '$draft': true, '$flagged': true });
  });

  it('returns undefined when only internal keywords remain', () => {
    assert.equal(stripInternalKeywords({ '$x-me-annot-2': true }), undefined);
    assert.equal(stripInternalKeywords(null), undefined);
  });
});

describe('buildMailboxPathMap', () => {
  it('builds full paths including duplicate leaf names under different parents', () => {
    const paths = buildMailboxPathMap([
      { id: 'inbox', name: 'Inbox', parentId: null, role: 'inbox' },
      { id: 'home', name: 'Gillhome.org', parentId: null },
      { id: 'home-catch', name: 'Catch-All', parentId: 'home' },
      { id: 'catch', name: 'Catch-All', parentId: null },
      { id: 'deep', name: '2026', parentId: 'home-catch' },
    ]);
    assert.equal(paths.get('inbox'), 'Inbox');
    assert.equal(paths.get('home-catch'), 'Gillhome.org/Catch-All');
    assert.equal(paths.get('catch'), 'Catch-All');
    assert.equal(paths.get('deep'), 'Gillhome.org/Catch-All/2026');
  });

  it('does not loop forever on malformed parent cycles', () => {
    const paths = buildMailboxPathMap([
      { id: 'a', name: 'A', parentId: 'b' },
      { id: 'b', name: 'B', parentId: 'a' },
    ]);
    assert.ok(typeof paths.get('a') === 'string');
    assert.ok(typeof paths.get('b') === 'string');
  });
});

describe('sanitizeEmailOutput', () => {
  const paths = buildMailboxPathMap([
    { id: 'home', name: 'Gillhome.org', parentId: null },
    { id: 'home-catch', name: 'Catch-All', parentId: 'home' },
    { id: 'inbox', name: 'Inbox', parentId: null },
  ]);

  it('cleans previews, drops null fields/internal keywords, and adds mailboxPaths', () => {
    const out = sanitizeEmailOutput({
      id: 'e1',
      subject: 'Subject',
      preview: 'Hi\u034F there\u200C',
      replyTo: null,
      mailboxIds: { 'home-catch': true, inbox: true },
      keywords: { '$seen': true, '$x-me-annot-2': true },
      nested: { keep: 1, drop: null },
    }, paths);
    assert.deepEqual(out, {
      id: 'e1',
      subject: 'Subject',
      preview: 'Hi there',
      mailboxIds: { 'home-catch': true, inbox: true },
      keywords: { '$seen': true },
      nested: { keep: 1 },
      mailboxPaths: ['Gillhome.org/Catch-All', 'Inbox'],
    });
  });

  it('omits keywords when only internal keywords existed and omits mailboxPaths when unowned/unmapped', () => {
    const out = sanitizeEmailOutput({
      id: 'e1', keywords: { '$x-only': true }, mailboxIds: { unknown: true },
    }, paths);
    assert.equal('keywords' in out, false);
    assert.equal('mailboxPaths' in out, false);
  });
});
