import { readFileSync } from 'node:fs';
import { expect, test } from 'vitest';
import { CONNECTOR_VERSION } from '../../src/config.js';

const read = (file: string) => readFileSync(file, 'utf8');

test('T-V2: the version is the same in the app, the package and at the top of the changelog', () => {
  const { version } = JSON.parse(read('package.json')) as { version: string };
  const lock = JSON.parse(read('package-lock.json')) as { version: string; packages: Record<string, { version?: string }> };
  expect(version).toMatch(/^\d+\.\d+\.\d+$/);
  expect([CONNECTOR_VERSION, lock.version, lock.packages['']?.version, /^## (\S+)/m.exec(read('CHANGELOG.md'))?.[1]]).toEqual([version, version, version, version]);
});
