import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { markdownToHtml, resolveBodyInput } from './markdown.js';

describe('markdownToHtml', () => {
  it('renders common GFM constructs', () => {
    const html = markdownToHtml('## Hello\n\nSome **bold** text and a [link](https://example.com).\n\n- one\n- two\n\n```js\ncode()\n```');
    assert.match(html, /<h2[^>]*>Hello<\/h2>/);
    assert.match(html, /<strong>bold<\/strong>/);
    assert.match(html, /<a href="https:\/\/example\.com">link<\/a>/);
    assert.match(html, /<li>one<\/li>/);
    assert.match(html, /<code[^>]*>code\(\)/);
  });

  it('escapes raw HTML instead of emitting it', () => {
    const html = markdownToHtml('<script>alert(1)</script>\n\nHello <b>there</b>');
    assert.ok(!html.includes('<script>'));
    assert.ok(!html.includes('<b>'));
    assert.match(html, /&lt;script&gt;alert\(1\)&lt;\/script&gt;/);
    assert.match(html, /&lt;b&gt;there&lt;\/b&gt;/);
  });

  it('drops unsafe link schemes but keeps the label', () => {
    const html = markdownToHtml('[click](javascript:alert(1))');
    assert.ok(!html.includes('javascript:'));
    assert.match(html, /click/);
    assert.match(markdownToHtml('[mail](mailto:someone@example.com)'), /href="mailto:someone@example\.com"/);
    assert.match(markdownToHtml('[tel](tel:+15551234)'), /href="tel:\+15551234"/);
  });

  it('drops unsafe image sources', () => {
    const unsafe = markdownToHtml('![logo](data:image/png;base64,AAAA)');
    assert.ok(!unsafe.includes('<img'));
    assert.match(unsafe, /logo/);
    assert.match(markdownToHtml('![logo](https://example.com/logo.png)'), /<img src="https:\/\/example\.com\/logo\.png" alt="logo">/);
  });
});

describe('resolveBodyInput', () => {
  it('converts body as Markdown by default and keeps Markdown as plain text', () => {
    const resolved = resolveBodyInput({ body: 'Hello **world**' });
    assert.equal(resolved.textBody, 'Hello **world**');
    assert.equal(resolved.htmlBody, markdownToHtml('Hello **world**'));
    assert.match(resolved.htmlBody ?? '', /<strong>world<\/strong>/);
  });

  it('treats format: markdown explicitly and format: text as plain text only', () => {
    const md = resolveBodyInput({ body: '# Title', format: 'markdown' });
    assert.match(md.htmlBody ?? '', /<h1[^>]*>Title<\/h1>/);
    const text = resolveBodyInput({ body: '# Title', format: 'TEXT' });
    assert.equal(text.textBody, '# Title');
    assert.equal(text.htmlBody, undefined);
  });

  it('passes through existing textBody/htmlBody when body is absent', () => {
    assert.deepEqual(resolveBodyInput({ textBody: 'plain', htmlBody: '<p>html</p>' }), {
      textBody: 'plain',
      htmlBody: '<p>html</p>',
    });
    assert.deepEqual(resolveBodyInput({}), {});
  });

  it('rejects mixed, malformed, or missing body inputs', () => {
    assert.throws(() => resolveBodyInput({ body: 'hi', textBody: 'plain' }), /not both/);
    assert.throws(() => resolveBodyInput({ body: 'hi', htmlBody: '<p>hi</p>' }), /not both/);
    assert.throws(() => resolveBodyInput({ format: 'markdown' }), /requires body/);
    assert.throws(() => resolveBodyInput({ body: 'hi', format: 'html' }), /format must be/);
    assert.throws(() => resolveBodyInput({ body: 42 }), /body must be a string/);
    assert.throws(() => resolveBodyInput({ textBody: 42 }), /textBody must be a string/);
    assert.throws(() => resolveBodyInput({ htmlBody: {} }), /htmlBody must be a string/);
  });
});
