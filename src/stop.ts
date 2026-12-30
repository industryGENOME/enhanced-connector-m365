import { once } from 'node:events';
import { serve, type HttpBindings } from '@hono/node-server';

/** Azure ends the app 30 seconds after asking it to stop. This leaves time to say so first. */
const LONGEST_WAIT_MS = 25_000;

/**
 * From now on SIGTERM, Azure's request to stop, ends the app cleanly: it takes no new call, finishes those
 * already running and exits without an error.
 */
export function stopOnSignal(longestWaitMs = LONGEST_WAIT_MS) {
  let stopping = false;
  let running = 0;
  let closeServer = () => {};
  const exitWhenDone = () => {
    if (stopping && running === 0) process.exit(0);
  };

  process.on('SIGTERM', () => {
    if (stopping) return;
    stopping = true;
    closeServer();
    console.log('Stopping');
    exitWhenDone();
    setTimeout(() => {
      console.error(`Stopped before every call had finished: ${running} left`);
      // Still not an error: nothing was decided for this case, and Azure would end the app seconds later anyway.
      process.exit(0);
    }, longestWaitMs);
  });

  return {
    serve(
      handle: (request: Request) => Response | Promise<Response>,
      port: number,
      onListening: (port: number) => void,
    ): void {
      const server = serve(
        {
          port,
          fetch: (request, env) => {
            // A connection that is still busy can bring another call after the server has closed.
            if (stopping) return new Response(null, { status: 503, headers: { Connection: 'close' } });
            running += 1;
            const answer = Promise.resolve(handle(request));
            // Both, because an answer still has to be sent, and a caller may leave while a change is being made.
            const sent = once((env as HttpBindings).outgoing, 'close');
            void Promise.allSettled([answer, sent]).then(() => {
              running -= 1;
              exitWhenDone();
            });
            return answer;
          },
        },
        (address) => onListening(address.port),
      );
      closeServer = () => void server.close();
    },
  };
}
