import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

// The server version is declared in three places; a release that updates only
// package.json ships a binary reporting the previous version to MCP clients.
describe('version sync', () => {
  const read = (rel: string) => readFileSync(new URL(`../${rel}`, import.meta.url), 'utf8');
  const pkg = JSON.parse(read('package.json'));
  const manifest = JSON.parse(read('manifest.json'));
  const indexSource = read('src/index.ts');

  it('package.json, manifest.json and the MCP server banner agree', () => {
    const banner = indexSource.match(/export const SERVER_VERSION = '([^']+)'/)?.[1];
    assert.ok(banner, 'could not find the SERVER_VERSION literal in src/index.ts');
    assert.ok(/version:\s*SERVER_VERSION/.test(indexSource), 'Server must use SERVER_VERSION');
    assert.equal(manifest.version, pkg.version);
    assert.equal(banner, pkg.version);
  });

  it('lockfile root version matches package.json', () => {
    const lock = JSON.parse(read('package-lock.json'));
    assert.equal(lock.version, pkg.version);
    assert.equal(lock.packages[''].version, pkg.version);
  });

  it('every manifest env var backed by user_config is declared', () => {
    const env: Record<string, string> = manifest.server.mcp_config.env;
    for (const [key, value] of Object.entries(env)) {
      const match = value.match(/^\$\{user_config\.([^}]+)\}$/);
      if (!match) continue;
      assert.ok(
        Object.prototype.hasOwnProperty.call(manifest.user_config, match[1]),
        `${key} references missing user_config.${match[1]}`,
      );
    }
  });

  it('MCPB manifest defaults the confirmation gate on', () => {
    assert.equal(manifest.server.mcp_config.env.FASTMAIL_REQUIRE_CONFIRM, '${user_config.fastmail_require_confirm}');
    assert.equal(manifest.user_config.fastmail_require_confirm.default, true);
  });

  it('manifest exposes the automatic signature toggle', () => {
    assert.equal(manifest.server.mcp_config.env.FASTMAIL_AUTO_SIGNATURE, '${user_config.fastmail_auto_signature}');
    assert.equal(manifest.user_config.fastmail_auto_signature.type, 'boolean');
  });
});
