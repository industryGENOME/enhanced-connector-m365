import { readFileSync } from 'node:fs';
import { expect, test } from 'vitest';

// The container files are read, never built: no image is made here.

/** Each stage's instructions, one per entry, with continued lines joined and comments left out. */
function stages(): string[][] {
  const lines = readFileSync('Dockerfile', 'utf8')
    .replace(/^\s*#.*\n/gm, '')
    .replace(/\\\n\s*/g, '')
    .split('\n')
    .filter((line) => line.trim());
  const found: string[][] = [];
  for (const line of lines) {
    if (line.startsWith('FROM ')) found.push([]);
    found.at(-1)?.push(line);
  }
  return found;
}

/** Docker's rule: the last pattern that matches a path, or a folder it is in, decides. */
function isIgnored(path: string): boolean {
  const parts = path.split('/');
  const candidates = parts.map((_, i) => parts.slice(0, i + 1).join('/'));
  let ignored = false;
  for (const raw of readFileSync('.dockerignore', 'utf8').split('\n')) {
    const line = raw.trim();
    if (!line || line.startsWith('#')) continue;
    const source = line
      .replace(/^!/, '')
      .replace(/[.+^${}()|[\]]/g, '\\$&')
      .replace(/\*\*\/|\*/g, (star) => (star === '*' ? '[^/]*' : '(?:.*/)?'));
    if (candidates.some((candidate) => new RegExp(`^${source}$`).test(candidate))) ignored = !line.startsWith('!');
  }
  return ignored;
}

test('T-E2: the final stage is Node 24, non-root, production packages only, port 8080, checked on /health', () => {
  const all = stages();
  expect(all).toHaveLength(2);
  for (const stage of all) expect(stage[0]).toMatch(/^FROM node:24[-.\w]*(@sha256:[0-9a-f]{64})?( AS \w+)?$/);
  const final = all[1] ?? [];

  const installs = final.filter((line) => line.startsWith('RUN ') && line.includes('npm'));
  expect(installs).toHaveLength(1);
  expect(installs[0]).toMatch(/^RUN npm ci --omit=dev\b/);
  const lockCopy = final.findIndex((line) => /^COPY .*\bpackage-lock\.json\b/.test(line));
  expect(lockCopy).toBeGreaterThan(0);
  expect(lockCopy).toBeLessThan(final.indexOf(installs[0] ?? ''));

  // The state folder belongs to the app's user, and is made before the switch away from root.
  expect(final.filter((line) => line.startsWith('USER '))).toEqual(['USER node']);
  const stateFolder = final.findIndex((line) => /^RUN .*chown node:node \/state$/.test(line));
  expect(stateFolder).toBeGreaterThan(0);
  expect(stateFolder).toBeLessThan(final.indexOf('USER node'));

  expect(final).toContain('EXPOSE 8080');
  expect(final.find((line) => line.startsWith('HEALTHCHECK '))).toContain('http://127.0.0.1:8080/health');
  expect(final.at(-1)).toBe('CMD ["node", "dist/main.js"]');
});

test('T-F26: both stages name the pinned image', () => {
  const image = 'node:24-slim@sha256:57701ab7c5e907b8a28c043c4ae5dad66156fc2016bc05602f07d688cf2c0202';
  expect(stages().map(([from]) => from)).toEqual([`FROM ${image} AS build`, `FROM ${image}`]);
});

test('T-E3: .dockerignore keeps private and unneeded files out, and lets in what the image is built from', () => {
  for (const path of [
    '.git/config',
    '.claude/settings.json',
    'tests/helpers.ts',
    'node_modules/hono/package.json',
    'dist/main.js',
    '.env',
    '.env.local',
    'src/.env',
    'src/node_modules/hono/package.json',
  ]) {
    expect(isIgnored(path), path).toBe(true);
  }
  for (const path of ['package.json', 'package-lock.json', 'tsconfig.json', 'tsconfig.build.json', 'src/oauth/tokens.ts']) {
    expect(isIgnored(path), path).toBe(false);
  }
});
