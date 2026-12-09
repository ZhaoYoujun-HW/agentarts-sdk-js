import { once } from 'node:events';
import type { AddressInfo } from 'node:net';
import { afterEach, expect, it, vi } from 'vitest';
import { AgentArtsRuntimeApp, ConcurrencyLimitError } from '@huaweicloud/agentarts-sdk/sdk/runtime';
import { mountManagedChatHttp, type ManagedChatCallbacks } from '../../packages/agentarts-protocol-managed-chat/src/index.js';

function latch() {
  let resolve!: () => void;
  const promise = new Promise<void>(done => { resolve = done; });
  return { promise, resolve };
}

const servers: Array<() => Promise<void>> = [];
afterEach(async () => { for (const close of servers.splice(0)) await close(); });

async function fixture(startChat: ManagedChatCallbacks['startChat']) {
  const app = new AgentArtsRuntimeApp({ maxConcurrency: 1 });
  mountManagedChatHttp(app, {
    authenticate: () => ({ tenantId: 'tenant', subject: 'user' }),
    startChat,
    answerQuestion() { throw new Error('Unexpected answer'); },
    interrupt() { throw new Error('Unexpected interrupt'); },
    readHistory() { throw new Error('Unexpected history request'); },
  });
  const server = app.run('127.0.0.1', 0);
  await once(server, 'listening');
  servers.push(async () => {
    await app.shutdown();
    server.closeAllConnections();
    await new Promise<void>(done => server.close(() => done()));
  });
  const url = `http://127.0.0.1:${(server.address() as AddressInfo).port}/v1/chat/completions`;
  return {
    start: (signal?: AbortSignal) => fetch(url, {
      method: 'POST',
      headers: { authorization: 'Bearer test', 'content-type': 'application/json', 'x-hw-agentarts-session-id': 'session' },
      body: JSON.stringify({ query: 'hello' }),
      signal,
    }),
    borrowSlot: () => app.acquireSlot().release(),
  };
}

it('retains the shared slot until the terminal event iterator finishes its asynchronous cleanup', async () => {
  const cleanupStarted = latch();
  const finish = latch();
  const { start, borrowSlot } = await fixture(async function* (_, ctx) {
    try {
      yield { event: 'chat.final', data: { request_id: ctx.requestId, session_id: ctx.sessionId, content: 'ok' } };
    } finally {
      cleanupStarted.resolve();
      await finish.promise;
    }
  });
  try {
    const response = await start();
    expect(await response.text()).toContain('event: chat.final');
    await cleanupStarted.promise;
    expect(borrowSlot).toThrow(ConcurrencyLimitError);
  } finally {
    finish.resolve();
  }
  await vi.waitFor(() => expect(borrowSlot).not.toThrow());
});

it('closes an iterator delivered after the client disconnects and retains its slot through cleanup', async () => {
  const entered = latch();
  const aborted = latch();
  const open = latch();
  const finish = latch();
  const close = vi.fn(async () => {
    await finish.promise;
    return { done: true as const, value: undefined };
  });
  const next = vi.fn(async () => ({ done: true as const, value: undefined }));
  const { start, borrowSlot } = await fixture(async (_, ctx) => {
    ctx.signal.addEventListener('abort', aborted.resolve, { once: true });
    entered.resolve();
    await open.promise;
    return { [Symbol.asyncIterator]: () => ({ next, return: close }) };
  });
  const aborter = new AbortController();
  const response = start(aborter.signal).catch(() => undefined);
  try {
    await entered.promise;
    aborter.abort();
    await aborted.promise;
    expect(borrowSlot).toThrow(ConcurrencyLimitError);
    open.resolve();
    await vi.waitFor(() => expect(close).toHaveBeenCalledOnce());
    expect(next).not.toHaveBeenCalled();
    expect(borrowSlot).toThrow(ConcurrencyLimitError);
  } finally {
    aborter.abort();
    open.resolve();
    finish.resolve();
    await response;
  }
  await vi.waitFor(() => expect(borrowSlot).not.toThrow());
});
