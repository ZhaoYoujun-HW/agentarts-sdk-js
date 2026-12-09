import { once } from 'node:events';
import { createServer, request, type Server } from 'node:http';
import type { AddressInfo } from 'node:net';
import { afterEach, expect, it, vi } from 'vitest';
import { AgentArtsRuntimeApp, ProtocolHttpError } from '@huaweicloud/agentarts-sdk/sdk/runtime';
import {
  RuntimeClient,
  type ManagedAgentHistoryMessage,
} from '@huaweicloud/agentarts-sdk/sdk/service';
import {
  mountManagedChatHttp,
  type ManagedChatCallbacks,
  type ManagedChatCallbackEvent,
  type ManagedChatContext,
} from '../../packages/agentarts-protocol-managed-chat/src/index.js';

const runtime = 'managed-demo';
const session = 'chat_123';
const prefix = `/runtimes/${runtime}/invocations`;
const source = 'permission_interrupt' as const;
const cleanup: Array<() => Promise<void>> = [];
afterEach(async () => {
  while (cleanup.length) await cleanup.pop()!();
});

function origin(server: Server) {
  return 'http://127.0.0.1:' + (server.address() as AddressInfo).port;
}
function close(server: Server) {
  server.closeAllConnections();
  return new Promise<void>((resolve) => server.close(() => resolve()));
}

async function serve(callbacks: Partial<ManagedChatCallbacks>, heartbeatMs = 10000) {
  const app = new AgentArtsRuntimeApp({ maxConcurrency: 1 });
  const unexpected = () => {
    throw new Error('Unexpected adapter callback');
  };
  mountManagedChatHttp(app, {
    startChat: unexpected,
    answerQuestion: unexpected,
    interrupt: unexpected,
    readHistory: unexpected,
    ...callbacks,
    heartbeatMs,
    authenticate: ({ headers }) =>
      headers.authorization === 'Bearer test-token'
        ? { tenantId: 'test-tenant', subject: 'test-user' }
        : null,
  });
  const backend = app.run('127.0.0.1', 0);
  await once(backend, 'listening');
  cleanup.push(async () => {
    await app.shutdown();
    await close(backend);
  });

  const gateway = createServer((req, res) => {
    if (!req.url?.startsWith(prefix + '/')) {
      res.writeHead(404).end();
      return;
    }
    const forward = request(
      origin(backend) + req.url.slice(prefix.length),
      {
        method: req.method,
        headers: req.headers,
      },
      (upstream) => {
        res.writeHead(upstream.statusCode!, upstream.headers);
        upstream.pipe(res);
      },
    );
    forward.on('error', () => res.destroy());
    res.on('close', () => forward.destroy());
    req.pipe(forward);
  });
  gateway.listen(0, '127.0.0.1');
  await once(gateway, 'listening');
  cleanup.push(() => close(gateway));
  return {
    endpoint: origin(backend) + '/v1/chat',
    client: new RuntimeClient({ dataEndpoint: origin(gateway), accessToken: 'test-token' }),
  };
}

async function collect<T>(stream: AsyncIterable<T>) {
  const frames: T[] = [];
  for await (const frame of stream) frames.push(frame);
  return frames;
}

function latch() {
  let resolve!: () => void;
  const promise = new Promise<void>((done) => {
    resolve = done;
  });
  return { promise, resolve };
}

async function* one(event: ManagedChatCallbackEvent) {
  yield event;
}

it('ends the question SSE, keeps the original execution slot, and answers on a fresh SSE', async () => {
  const end = latch();
  let startContext!: ManagedChatContext;
  const history: ManagedAgentHistoryMessage[] = [];
  const startChat: ManagedChatCallbacks['startChat'] = vi.fn((body, ctx) => {
    startContext = ctx;
    history.unshift({ role: 'user', content: body.query, request_id: ctx.requestId });
    return {
      executionDone: end.promise,
      events: one({
        id: ctx.requestId,
        event: 'chat.ask_user_question',
        data: {
          request_id: ctx.requestId,
          source,
          questions: [{ question: 'Approve?', options: [{ label: 'Yes' }] }],
        },
      }),
    };
  });
  const answerQuestion: ManagedChatCallbacks['answerQuestion'] = vi.fn((body, ctx) => {
    expect(ctx.principal).toEqual(startContext.principal);
    expect(ctx.sessionId).toBe(session);
    expect(ctx.requestId).toBe(startContext.requestId);
    expect(body).toMatchObject({
      request_id: ctx.requestId,
      status: 'answered',
      answers: [{ selected_options: ['Yes'] }],
    });
    end.resolve();
    history.unshift({
      role: 'assistant',
      content: 'Approved',
      event_type: 'chat.final',
      request_id: ctx.requestId,
    });
    return one({
      id: ctx.requestId,
      event: 'chat.final',
      data: { session_id: ctx.sessionId, request_id: ctx.requestId, content: 'Approved' },
    });
  });
  const { client, endpoint } = await serve({
    startChat,
    answerQuestion,
    readHistory: ({ pageIdx, pageSize }) => {
      expect(pageSize).toBe(50);
      return { messages: pageIdx === 1 ? history : [], totalPages: 1 };
    },
  });
  try {
    const first = await collect(
      await client.invokeChat(runtime, session, { query: 'Start approval' }),
    );
    const question = first.at(-1)!;
    expect(question).toMatchObject({ id: startContext.requestId, event: 'chat.ask_user_question' });
    if (question.event !== 'chat.ask_user_question') throw Error('Expected approval');
    expect(startContext.signal.aborted).toBe(false);
    const busy = await fetch(endpoint + '/completions', {
      method: 'POST',
      headers,
      body: JSON.stringify({ query: 'second start' }),
    });
    expect(busy.status).toBe(503);
    expect(await busy.json()).toMatchObject({ code: 503 });
    const second = await collect(
      await client.invokeChat(runtime, session, {
        request_id: question.data.request_id,
        source: question.data.source,
        status: 'answered',
        answers: [{ selected_options: ['Yes'] }],
      }),
    );
    expect(second.at(-1)).toMatchObject({
      id: startContext.requestId,
      event: 'chat.final',
      data: { request_id: question.data.request_id, content: 'Approved' },
    });
    expect(startChat).toHaveBeenCalledTimes(1);
    expect(answerQuestion).toHaveBeenCalledTimes(1);

    const page = await collect(await client.showChatHistory(runtime, session));
    expect(page).toEqual([
      expect.objectContaining({
        event: 'history.message',
        data: expect.objectContaining({ page_idx: 1, message: history[0] }),
      }),
      expect.objectContaining({
        event: 'history.message',
        data: expect.objectContaining({ page_idx: 1, message: history[1] }),
      }),
      expect.objectContaining({
        event: 'history.message',
        data: expect.objectContaining({ status: 'done' }),
      }),
    ]);
    expect(await collect(await client.showChatHistory(runtime, session, { pageIdx: 2 }))).toEqual([
      expect.objectContaining({
        event: 'history.message',
        data: expect.objectContaining({ status: 'done', page_idx: 2 }),
      }),
    ]);
  } finally {
    end.resolve();
  }
});

const headers = {
  authorization: 'Bearer test-token',
  'X-Hw-Agentarts-Session-Id': session,
  'content-type': 'application/json',
};

it.each([
  { requested: 'pause', returned: 'cancel' },
  { requested: undefined, returned: 'pause' },
] as const)(
  'rejects an interrupt receipt for $returned when the request specifies $requested',
  async ({ requested, returned }) => {
    let received: string | undefined;
    const { endpoint } = await serve({
      interrupt({ intent }) {
        received = intent;
        return {
          request_id: 'active-turn',
          ok: true,
          data: {
            result: {
              intent: returned,
              event_type: 'chat.interrupt_result',
              success: true,
              message: 'ok',
            },
          },
        };
      },
    });
    const response = await fetch(endpoint + '/interrupt', {
      method: 'POST',
      headers,
      body: requested === undefined ? undefined : JSON.stringify({ intent: requested }),
    });
    expect(received).toBe(requested ?? 'cancel');
    expect(response.status).toBe(500);
    expect(await response.json()).toEqual({ code: 500, message: 'Internal Server Error' });
  },
);

it('preserves matching interrupt receipts including unsuccessful operations and absent data', async () => {
  let includeData = false;
  const { client } = await serve({
    interrupt({ intent }) {
      if (!includeData) return { request_id: 'active-turn', ok: true };
      const success = intent !== 'resume';
      return {
        request_id: 'active-turn',
        ok: success,
        data: {
          result: { intent, event_type: 'chat.interrupt_result', success, message: 'result' },
        },
      };
    },
  });
  expect(await client.invokeChatInterrupt(runtime, session)).toEqual({
    request_id: 'active-turn',
    ok: true,
  });
  includeData = true;
  for (const intent of ['cancel', 'supplement', 'pause', 'resume'] as const) {
    const success = intent !== 'resume';
    expect(await client.invokeChatInterrupt(runtime, session, { intent })).toEqual({
      request_id: 'active-turn',
      ok: success,
      data: { result: { intent, event_type: 'chat.interrupt_result', success, message: 'result' } },
    });
  }
});

it('delivers pause and resume on a saturated runtime while the original SSE keeps sending heartbeats', async () => {
  const paused = latch();
  const resumed = latch();
  let turnId = '';
  const { client } = await serve(
    {
      async *startChat(_, ctx) {
        const ids = { request_id: ctx.requestId, session_id: ctx.sessionId };
        turnId = ctx.requestId;
        yield { event: 'chat.delta', data: { ...ids, content: 'Starting' } };
        await paused.promise;
        yield {
          event: 'chat.interrupt_result',
          data: {
            event_type: 'chat.interrupt_result',
            intent: 'pause',
            success: true,
            message: 'Paused',
          },
        };
        await resumed.promise;
        yield { event: 'chat.final', data: { ...ids, content: 'Finished' } };
      },
      interrupt({ intent }) {
        if (intent === 'pause') paused.resolve();
        if (intent === 'resume') resumed.resolve();
        return { request_id: turnId, ok: true };
      },
    },
    25,
  );
  try {
    const stream = await client.invokeChat(runtime, session, { query: 'Run' });
    async function until(event: string) {
      for (;;) {
        const next = await stream.next();
        if (next.done) throw Error('Unexpected end of SSE before ' + event);
        if (next.value.event === event) return next.value;
      }
    }
    await until('chat.delta');
    expect(await client.invokeChatInterrupt(runtime, session, { intent: 'pause' })).toMatchObject({
      request_id: turnId,
      ok: true,
    });
    await until('chat.interrupt_result');
    expect(await until('keepalive')).toMatchObject({
      data: { request_id: turnId, session_id: session },
    });
    expect(await client.invokeChatInterrupt(runtime, session, { intent: 'resume' })).toMatchObject({
      ok: true,
    });
    expect(await until('chat.final')).toMatchObject({ data: { request_id: turnId } });
    expect((await stream.next()).done).toBe(true);
  } finally {
    paused.resolve();
    resumed.resolve();
  }
});

it('returns HTTP errors before SSE and an error event after the stream starts', async () => {
  const { client, endpoint } = await serve({
    answerQuestion() {
      throw new ProtocolHttpError(404, 'UNKNOWN_QUESTION', 'Question not found');
    },
    async *startChat(_, ctx) {
      yield {
        event: 'chat.delta',
        data: { session_id: session, request_id: ctx.requestId, content: 'one' },
      };
      throw new Error('private execution detail');
    },
  });
  for (const [path, init, code] of [
    ['/history', { headers: { 'X-Hw-Agentarts-Session-Id': session } }, 401],
    ['/history?page_idx=-1', { headers }, 400],
    ['/completions', { method: 'POST', headers, body: '{"query":' }, 400],
    [
      '/completions',
      {
        method: 'POST',
        headers,
        body: JSON.stringify({ source, request_id: 'missing', status: 'skipped' }),
      },
      404,
    ],
  ] as const) {
    const failure = await fetch(endpoint + path, init);
    expect(failure.status).toBe(code);
    expect(await failure.json()).toMatchObject({ code, message: expect.any(String) });
  }
  const frames = await collect(
    await client.invokeChat(runtime, session, { query: 'fail after one frame' }),
  );
  expect(frames.at(-1)?.event).toBe('chat.error');
  expect(JSON.stringify(frames)).not.toContain('private execution detail');
});

it('signals a genuine disconnect to the adapter while its iterator is waiting', async () => {
  const disconnected = latch();
  const finish = latch();
  const { endpoint } = await serve({
    async *startChat(_, ctx) {
      ctx.signal.addEventListener('abort', disconnected.resolve, { once: true });
      yield {
        event: 'chat.delta',
        data: { session_id: ctx.sessionId, request_id: ctx.requestId, content: 'first' },
      };
      await finish.promise;
    },
  });
  const aborter = new AbortController();
  try {
    const response = await fetch(endpoint + '/completions', {
      method: 'POST',
      headers,
      body: JSON.stringify({ query: 'wait' }),
      signal: aborter.signal,
    });
    expect(response.status).toBe(200);
    await response.body!.getReader().read();
    aborter.abort();
    await disconnected.promise;
  } finally {
    finish.resolve();
  }
});
