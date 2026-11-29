import assert from 'node:assert/strict';
import { execSync } from 'node:child_process';
import { existsSync } from 'node:fs';
import { relative, sep } from 'node:path';
import { test } from 'node:test';

function runJson(command) {
  return JSON.parse(execSync(command, { encoding: 'utf8', timeout: 30_000 }));
}

test('the build omits source tests', () => {
  assert.ok(existsSync('dist/index.js'), 'run npm run build before this check');
  assert.ok(!existsSync('dist/__tests__'), 'the build emitted dist/__tests__');
});

test('the npm package contains runtime files but no compiled tests', () => {
  // npm 12 keys the result by package name; older versions return an array.
  const [pack] = Object.values(runJson('npm pack --dry-run --ignore-scripts --json'));
  const paths = pack.files.map(({ path }) => path);

  assert.ok(paths.includes('dist/index.js'));
  assert.deepEqual(
    paths.filter((path) => path.startsWith('dist/__tests__/')),
    []
  );
});

test('Vitest discovers both source test directories but not dist', () => {
  const files = runJson(
    'npm exec --offline -- vitest list --filesOnly --json --no-cache --configLoader runner'
  );
  const paths = files.map(({ file }) => relative(process.cwd(), file).split(sep).join('/'));

  assert.ok(paths.includes('src/__tests__/log-safe.test.ts'));
  assert.ok(paths.includes('test/allowed-scopes.test.ts'));
  assert.deepEqual(
    paths.filter((path) => !/^(src|test)\//.test(path)),
    []
  );
});
