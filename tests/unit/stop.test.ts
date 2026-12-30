import { spawn } from 'node:child_process';
import { once } from 'node:events';
import { readFileSync } from 'node:fs';
import { connect } from 'node:net';
import { expect, onTestFinished, test } from 'vitest';

/** Answers any path after a while, and says on the console what it takes and what it finishes. */
const SERVING = `
  stopper.serve(async (request) => {
    const { pathname } = new URL(request.url);
    console.log('taken ' + pathname);
    await new Promise((resolve) => setTimeout(resolve, pathname === '/endless' ? 60_000 : 500));
    console.log('finished ' + pathname);
    return new Response('the answer');
  }, 0, (port) => console.log('port ' + port));
`;

/** Runs src/stop.ts in a process of its own, so that the signal and the exit are real. */
function start(body: string, longestWaitMs = '') {
  const code = `import { stopOnSignal } from './src/stop.ts'; const stopper = stopOnSignal(${longestWaitMs}); ${body}`;
  const child = spawn(process.execPath, ['--input-type=module', '-e', code]);
  onTestFinished(() => void child.kill('SIGKILL'));
  const exited = once(child, 'exit') as Promise<[number | null, string | null]>;
  let output = '';
  child.stdout.on('data', (chunk) => (output += chunk));
  child.stderr.on('data', (chunk) => (output += chunk));
  return {
    exited,
    output: () => output,
    stop: () => child.kill('SIGTERM'),
    /** Waits for a line on the console and gives what the pattern captured. */
    seen: (pattern: RegExp) =>
      expect.poll(() => output, { timeout: 4000, interval: 10 }).toMatch(pattern).then(() => pattern.exec(output)?.[1] ?? ''),
  };
}

/** A connection that sends one call and keeps what comes back. */
async function callOn(port: string, path: string) {
  const socket = connect(Number(port), '127.0.0.1');
  let received = '';
  socket.on('data', (chunk) => (received += chunk));
  socket.on('error', () => undefined);
  await once(socket, 'connect');
  const send = (to: string) => socket.write(`GET ${to} HTTP/1.1\r\nHost: cec.sample.test\r\n\r\n`);
  send(path);
  return { socket, send, received: () => received };
}

test('T-F25: on SIGTERM a running call finishes, a new one is not taken, and the app exits without an error', async () => {
  const app = start(SERVING);
  const port = await app.seen(/port (\d+)/);
  const call = await callOn(port, '/running');
  await app.seen(/taken \/running/);

  app.stop();
  await app.seen(/Stopping/);
  // Neither on a new connection nor on the one that is still open.
  await expect(fetch(`http://127.0.0.1:${port}/new-connection`)).rejects.toThrow();
  call.send('/same-connection');

  expect(await app.exited).toEqual([0, null]);
  expect(app.output()).toContain('finished /running');
  expect(call.received()).toMatch(/^HTTP\/1\.1 200 [\s\S]*the answer/);
  expect(app.output()).not.toMatch(/taken \/(new|same)-connection/);
});

test('F3-2: a call whose caller has gone still finishes before the app exits', async () => {
  const app = start(SERVING);
  const call = await callOn(await app.seen(/port (\d+)/), '/left');
  await app.seen(/taken \/left/);
  call.socket.destroy();
  app.stop();
  expect(await app.exited).toEqual([0, null]);
  expect(app.output()).toContain('finished /left');
});

test('F3-2: the app does not wait for ever, and says when it leaves a call unfinished', async () => {
  const app = start(SERVING, '300');
  await callOn(await app.seen(/port (\d+)/), '/endless');
  await app.seen(/taken \/endless/);
  app.stop();
  expect(await app.exited).toEqual([0, null]);
  expect(app.output()).toContain('Stopped before every call had finished: 1 left');
});

test('F3-2: a stop while the app is still starting, or idle with a connection open, ends it at once', async () => {
  const starting = start(`console.log('starting'); setTimeout(() => {}, 60_000);`);
  await starting.seen(/starting/);
  starting.stop();
  expect(await starting.exited).toEqual([0, null]);

  const idle = start(SERVING);
  const socket = connect(Number(await idle.seen(/port (\d+)/)), '127.0.0.1');
  socket.on('error', () => undefined);
  await once(socket, 'connect');
  idle.stop();
  expect(await idle.exited).toEqual([0, null]);
});

test('F3-2: the app itself is served this way, and listens for the signal before it reads the vault', () => {
  const main = readFileSync('src/main.ts', 'utf8');
  expect(main).not.toContain('@hono/node-server');
  expect(main).toContain('stopper.serve(app.fetch');
  expect(main.indexOf('stopOnSignal()')).toBeGreaterThan(0);
  expect(main.indexOf('stopOnSignal()')).toBeLessThan(main.indexOf('await vault.getSecret'));
});
