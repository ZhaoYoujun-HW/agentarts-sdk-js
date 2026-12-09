import { once } from 'node:events';
import type { AddressInfo } from 'node:net';
import { setImmediate as nextTurn } from 'node:timers/promises';
import { expect, it } from 'vitest';
import { AgentArtsRuntimeApp, ConcurrencyLimitError } from '@huaweicloud/agentarts-sdk/sdk/runtime';
import {
  mountManagedChatHttp,
  type ManagedChatCallbacks,
} from '../../packages/agentarts-protocol-managed-chat/src/index.js';

function latch() {
  let resolve!: () => void;
  const promise = new Promise<void>((done) => {
    resolve = done;
  });
  return { promise, resolve };
}

async function serve(startChat: ManagedChatCallbacks['startChat']) {
  const app = new AgentArtsRuntimeApp({ maxConcurrency: 1 });
  const unexpected = (): never => {
    throw new Error('Unexpected callback');
  };
  const registration = mountManagedChatHttp(app, {
    authenticate: () => ({ tenantId: 'tenant', subject: 'user' }),
    startChat,
    answerQuestion: unexpected,
    interrupt: unexpected,
    readHistory: unexpected,
  });
  const server = app.run('127.0.0.1', 0);
  await once(server, 'listening');
  return {
    start: () =>
      fetch(`http://127.0.0.1:${(server.address() as AddressInfo).port}/v1/chat/completions`, {
        method: 'POST',
        headers: {
          authorization: 'Bearer test',
          'content-type': 'application/json',
          'x-hw-agentarts-session-id': 'test',
        },
        body: JSON.stringify({ query: 'hello' }),
      }),
    available: () => app.acquireSlot().release(),
    dispose: () => registration.dispose(),
    close: async () => {
      await app.shutdown();
      server.closeAllConnections();
      await new Promise<void>((done) => server.close(() => done()));
    },
  };
}

it('waits for a detached execution to finish cleanup after sending it the shutdown signal', async () => {
  const executionDone = latch();
  const aborted = latch();
  let disposed = false;
  const service = await serve((_, ctx) => {
    ctx.signal.addEventListener('abort', aborted.resolve, { once: true });
    return {
      executionDone: executionDone.promise,
      events: (async function* () {
        yield {
          event: 'chat.ask_user_question' as const,
          data: {
            request_id: ctx.requestId,
            source: 'ask_user_interrupt' as const,
            questions: [{ question: 'Continue?' }],
          },
        };
      })(),
    };
  });
  try {
    const response = await service.start();
    expect(await response.text()).toContain('event: chat.ask_user_question');
    const disposal = service.dispose().then(() => {
      disposed = true;
    });
    await aborted.promise;
    await nextTurn();
    expect(disposed).toBe(false);
    expect(service.available).toThrow(ConcurrencyLimitError);
    executionDone.resolve();
    await disposal;
    expect(service.available).not.toThrow();
  } finally {
    executionDone.resolve();
    await service.close();
  }
});

it('drains a late opener and both its iterator cleanup and execution lifetime', async () => {
  const entered = latch();
  const open = latch();
  const iteratorClosing = latch();
  const iteratorDone = latch();
  const executionDone = latch();
  let disposed = false;
  const service = await serve(async () => {
    entered.resolve();
    await open.promise;
    return {
      executionDone: executionDone.promise,
      events: {
        [Symbol.asyncIterator]: () => ({
          next: async () => ({ done: true as const, value: undefined }),
          return: async () => {
            iteratorClosing.resolve();
            await iteratorDone.promise;
            return { done: true as const, value: undefined };
          },
        }),
      },
    };
  });
  const response = service.start().catch(() => undefined);
  try {
    await entered.promise;
    const disposal = service.dispose().then(() => {
      disposed = true;
    });
    await response;
    await nextTurn();
    expect(disposed).toBe(false);
    open.resolve();
    await iteratorClosing.promise;
    executionDone.resolve();
    await nextTurn();
    expect(disposed).toBe(false);
    iteratorDone.resolve();
    await disposal;
    expect(disposed).toBe(true);
  } finally {
    open.resolve();
    executionDone.resolve();
    iteratorDone.resolve();
    await service.close();
  }
});
