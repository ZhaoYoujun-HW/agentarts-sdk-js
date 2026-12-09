import { once } from 'node:events';
import type { AddressInfo } from 'node:net';
import { expect, it } from 'vitest';
import { AgentArtsRuntimeApp, ProtocolHttpError } from '@huaweicloud/agentarts-sdk/sdk/runtime';
import type { ManagedAgentChatEvent } from '@huaweicloud/agentarts-sdk/sdk/service';
import {
  mountManagedChatHttp,
  type ManagedChatCallbackEvent,
  type ManagedChatCallbacks,
} from '../../packages/agentarts-protocol-managed-chat/src/index.js';

async function serve(
  callbacks: Pick<ManagedChatCallbacks, 'startChat'> &
    Partial<Pick<ManagedChatCallbacks, 'answerQuestion'>>,
) {
  const app = new AgentArtsRuntimeApp({ maxConcurrency: 1 });
  const unused = () => {
    throw new Error('Unexpected adapter callback');
  };
  mountManagedChatHttp(app, {
    heartbeatMs: 20,
    authenticate: () => ({ tenantId: 'tenant', subject: 'user' }),
    interrupt: unused,
    readHistory: unused,
    answerQuestion: unused,
    ...callbacks,
  });
  const server = app.run('127.0.0.1', 0);
  await once(server, 'listening');
  const url = `http://127.0.0.1:${(server.address() as AddressInfo).port}/v1/chat/completions`;
  return {
    post: (body: unknown) =>
      fetch(url, {
        method: 'POST',
        headers: {
          authorization: 'Bearer test-token',
          'content-type': 'application/json',
          'X-Hw-Agentarts-Session-Id': 'session',
        },
        body: JSON.stringify(body),
        signal: AbortSignal.timeout(5000),
      }),
    async close() {
      await app.shutdown();
      server.closeAllConnections();
      await new Promise<void>((resolve) => server.close(() => resolve()));
    },
  };
}

async function readFrames(response: Response): Promise<ManagedAgentChatEvent[]> {
  expect(response.status).toBe(200);
  expect(response.headers.get('content-type')).toContain('text/event-stream');
  return (await response.text())
    .trim()
    .split(/\r?\n\r?\n/)
    .map((frame) => {
      const lines = frame.split(/\r?\n/);
      return {
        id: lines.find((line) => line.startsWith('id: '))?.slice(4),
        event: lines.find((line) => line.startsWith('event: '))!.slice(7),
        data: JSON.parse(lines.find((line) => line.startsWith('data: '))!.slice(6)),
      } as ManagedAgentChatEvent;
    });
}

it('preserves the start context when an execution descriptor has extra turnId metadata', async () => {
  let originalId: string | undefined;
  const { post, close } = await serve({
    startChat(_body, ctx) {
      originalId = ctx.requestId;
      async function* events(): AsyncGenerator<ManagedChatCallbackEvent> {
        yield {
          id: ctx.requestId,
          event: 'chat.final',
          data: { request_id: ctx.requestId, session_id: ctx.sessionId, content: 'done' },
        };
      }
      return {
        events: events(),
        executionDone: Promise.resolve(),
        turnId: 'vendor-start-metadata',
      };
    },
  });
  try {
    const response = await post({ query: 'Start a turn' });
    const frames = await readFrames(response);
    expect(frames.at(-1)).toMatchObject({
      event: 'chat.final',
      id: originalId,
      data: { request_id: originalId },
    });
  } finally {
    await close();
  }
});

it('consumes two independent approvals with identical choices on one original execution', async () => {
  const source = 'permission_interrupt' as const;
  const session = 'session';
  let turnId: string;
  let pending: string | undefined;
  let finish!: () => void;
  let releaseFinal!: () => void;
  const executionDone = new Promise<void>((resolve) => {
    finish = resolve;
  });
  const mayFinish = new Promise<void>((resolve) => {
    releaseFinal = resolve;
  });
  async function* question(requestId: string): AsyncGenerator<ManagedChatCallbackEvent> {
    yield {
      id: turnId,
      event: 'chat.ask_user_question',
      data: {
        request_id: requestId,
        session_id: session,
        source,
        questions: [{ question: 'Approve?', options: [{ label: 'Allow' }] }],
      },
    };
  }
  async function* final(): AsyncGenerator<ManagedChatCallbackEvent> {
    await mayFinish;
    yield {
      id: turnId,
      event: 'chat.final',
      data: { request_id: turnId, session_id: session, content: 'done' },
    };
  }
  const { post, close } = await serve({
    startChat(_body, ctx) {
      turnId = ctx.requestId;
      pending = 'approval-1';
      return { events: question(pending), executionDone };
    },
    answerQuestion(body, ctx) {
      expect(ctx.requestId).toBe(body.request_id);
      if (!pending || body.request_id !== pending || body.source !== source)
        throw new ProtocolHttpError(404, 'QUESTION_NOT_FOUND', 'Question not found');
      const first = pending === 'approval-1';
      pending = first ? 'approval-2' : undefined;
      return { turnId, events: pending ? question(pending) : final() };
    },
  });
  const answer = (id: string) =>
    post({
      request_id: id,
      source,
      status: 'answered',
      answers: [{ selected_options: ['Allow'] }],
    });
  try {
    const first = (await readFrames(await post({ query: 'Run with two checkpoints' }))).at(-1)!;
    expect(first).toMatchObject({
      id: turnId!,
      event: 'chat.ask_user_question',
      data: { request_id: 'approval-1' },
    });
    const second = (await readFrames(await answer('approval-1'))).at(-1)!;
    expect(second).toMatchObject({
      id: turnId!,
      event: 'chat.ask_user_question',
      data: { request_id: 'approval-2' },
    });
    if (first.event !== 'chat.ask_user_question' || second.event !== 'chat.ask_user_question')
      throw Error('Expected both approvals');
    expect(second.data).toMatchObject({
      source: first.data.source,
      questions: first.data.questions,
    });
    const stale = await answer('approval-1');
    expect(stale.status).toBe(404);
    await stale.text();
    // fetch resolves on the heartbeat; the last event is gated until after its headers arrive.
    const ongoing = await answer('approval-2');
    releaseFinal();
    const frames = await readFrames(ongoing);
    expect(frames).toContainEqual({
      id: turnId!,
      event: 'keepalive',
      data: { session_id: session, request_id: turnId! },
    });
    expect(frames.at(-1)).toMatchObject({
      id: turnId!,
      event: 'chat.final',
      data: { request_id: turnId!, content: 'done' },
    });
  } finally {
    releaseFinal();
    finish();
    await close();
  }
});
