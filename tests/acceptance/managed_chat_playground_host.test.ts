import { once } from 'node:events';
import type { AddressInfo } from 'node:net';
import { expect, it } from 'vitest';
import { AgentArtsRuntimeApp, ProtocolHttpError } from '@huaweicloud/agentarts-sdk/sdk/runtime';
import {
  mountManagedChatHttp,
  type ManagedChatCallbackEvent,
  type ManagedChatHttpOptions,
} from '../../packages/agentarts-protocol-managed-chat/src/index.js';

async function serve(callbacks: Partial<ManagedChatHttpOptions> = {}) {
  const app = new AgentArtsRuntimeApp({ maxConcurrency: 1 });
  const unused = () => {
    throw new Error('Unexpected adapter callback');
  };
  const registration = mountManagedChatHttp(app, {
    authenticate: () => ({ tenantId: 'tenant', subject: 'caller' }),
    startChat: unused,
    answerQuestion: unused,
    readHistory: unused,
    interrupt: unused,
    ...callbacks,
  });
  const server = app.run('127.0.0.1', 0);
  await once(server, 'listening');
  const base = 'http://127.0.0.1:' + (server.address() as AddressInfo).port + '/v1/chat/';
  return {
    post: (route: string, body: unknown, headers: Record<string, string> = {}) =>
      fetch(base + route, {
        method: 'POST',
        headers: {
          authorization: 'Bearer token',
          'x-hw-agentarts-session-id': 'session',
          'content-type': 'application/json',
          ...headers,
        },
        body: JSON.stringify(body),
      }),
    async close() {
      await registration.dispose();
      server.closeAllConnections();
      await new Promise<void>((resolve) => server.close(() => resolve()));
    },
  };
}

async function* one(event: ManagedChatCallbackEvent) {
  yield event;
}

it.each([
  [401, 'AgentArts.03005001'],
  [404, 'AgentArts.03005002'],
  [500, 'AgentArts.03005003'],
] as const)('returns the Playground HTTP %i error envelope', async (status, errorCode) => {
  const host = await serve({
    startPlayground() {
      throw new ProtocolHttpError(status, 'CALLBACK_ERROR', 'private callback detail');
    },
  });
  try {
    const response = await host.post(
      'playground',
      { query: 'test' },
      status === 401 ? { authorization: '' } : {},
    );
    expect(response.status).toBe(status);
    const body = await response.json();
    expect(body).toMatchObject({
      error_code: errorCode,
      error_msg: expect.stringMatching(/\S/),
      code: status,
    });
    expect(JSON.stringify(body)).not.toContain('private callback detail');
  } finally {
    await host.close();
  }
});

it('leaves the Playground route unregistered when the adapter omits startPlayground', async () => {
  const host = await serve();
  try {
    expect((await host.post('playground', { query: 'test' })).status).toBe(404);
  } finally {
    await host.close();
  }
});

it('starts a configured Playground turn and resumes its execution through completions', async () => {
  let finish!: () => void;
  let turnId!: string;
  const done = new Promise<void>((resolve) => {
    finish = resolve;
  });
  const config = { query: 'start', system_prompt: 'debug prompt', allowed_tools: ['read_file'] };
  const host = await serve({
    startPlayground(body, ctx) {
      expect(body).toEqual(config);
      turnId = ctx.requestId;
      return {
        events: one({
          id: turnId,
          event: 'chat.ask_user_question',
          data: {
            request_id: 'question',
            source: 'permission_interrupt',
            questions: [{ question: 'Approve?', options: [{ label: 'Yes' }] }],
          },
        }),
        executionDone: done,
      };
    },
    answerQuestion(body, ctx) {
      expect(body.request_id).toBe('question');
      expect(ctx.sessionId).toBe('session');
      finish();
      return {
        turnId,
        events: one({
          id: turnId,
          event: 'chat.final',
          data: { request_id: turnId, session_id: ctx.sessionId, content: 'resumed' },
        }),
      };
    },
    startChat(body, ctx) {
      expect(body).toEqual({ query: 'ordinary' });
      return one({
        id: ctx.requestId,
        event: 'chat.final',
        data: { request_id: ctx.requestId, session_id: ctx.sessionId, content: 'ordinary' },
      });
    },
  });
  try {
    expect((await host.post('playground', {})).status).toBe(400);
    const first = await host.post('playground', config, {
      authorization: 'V11-HMAC-SHA256 test',
      'x-sdk-content-sha256': 'UNSIGNED-PAYLOAD',
    });
    expect(first.status).toBe(200);
    expect(first.headers.get('content-type')).toContain('text/event-stream');
    expect(await first.text()).toContain('event: chat.ask_user_question');
    expect((await host.post('completions', { query: 'ordinary' })).status).toBe(503);
    expect((await host.post('playground', config)).status).toBe(503);
    const resumed = await host.post('completions', {
      request_id: 'question',
      status: 'answered',
      source: 'permission_interrupt',
      answers: [{ selected_options: ['Yes'] }],
    });
    expect(await resumed.text()).toContain('id: ' + turnId + '\nevent: chat.final');
    expect(await (await host.post('completions', { query: 'ordinary' })).text()).toContain(
      'event: chat.final',
    );
  } finally {
    finish();
    await host.close();
  }
});

it('redacts a resumed Playground error across approvals and releases the redactor at completion', async () => {
  const source = 'permission_interrupt' as const;
  const rawSignature = 'fixture%2Bsignature';
  const decodedSignature = 'fixture+signature';
  const url = `https://obs.example.test/review.zip?Signature=${rawSignature}`;
  let finish!: () => void;
  const executionDone = new Promise<void>((resolve) => {
    finish = resolve;
  });
  let turnId!: string;
  let question = 'approval-1';
  const ask = (requestId: string) =>
    one({
      id: turnId,
      event: 'chat.ask_user_question',
      data: { request_id: requestId, source, questions: [{ question: 'Continue?' }] },
    });
  const host = await serve({
    authenticate: ({ headers }) => ({
      tenantId: 'tenant',
      subject: headers.authorization === 'Bearer other' ? 'other' : 'caller',
    }),
    startPlayground(_body, ctx) {
      turnId = ctx.requestId;
      return { events: ask(question), executionDone };
    },
    answerQuestion(body, ctx) {
      // Return an independent diagnostic containing the same synthetic text to
      // check that another execution cannot inherit this turn's redactor.
      if (ctx.principal.subject !== 'caller' || ctx.sessionId !== 'session' || !question) {
        return one({
          event: 'chat.error',
          data: {
            request_id: ctx.requestId,
            session_id: ctx.sessionId,
            error: `Independent diagnostic ${decodedSignature}`,
          },
        });
      }
      expect(body.request_id).toBe(question);
      if (body.source !== source) {
        throw new ProtocolHttpError(404, 'QUESTION_NOT_FOUND', 'Question not found');
      }
      if (question === 'approval-1') {
        question = 'approval-2';
        return { turnId, events: ask(question), executionDone: Promise.resolve() };
      }
      question = '';
      // The Adapter may finish before the transport drains its final event.
      finish();
      return {
        turnId,
        events: one({
          id: turnId,
          event: 'chat.error',
          data: {
            request_id: turnId,
            session_id: ctx.sessionId,
            error: `Skill download failed: ${url}, raw=${rawSignature}, decoded=${decodedSignature}`,
          },
        }),
      };
    },
  });
  const answer = (requestId: string, headers?: Record<string, string>) =>
    host.post('completions', { request_id: requestId, source, status: 'skipped' }, headers);
  try {
    const first = await host.post('playground', {
      query: 'Run with a signed skill URL',
      skills: [{ obs: { name: 'review', obs_url: url } }],
    });
    expect(await first.text()).toContain('"request_id":"approval-1"');
    const otherScopes: Record<string, string>[] = [
      { authorization: 'Bearer other' },
      { 'x-hw-agentarts-session-id': 'other-session' },
    ];
    for (const headers of otherScopes) {
      const unrelated = await answer('approval-1', headers);
      expect(await unrelated.text()).toContain(decodedSignature);
    }
    const second = await answer('approval-1');
    expect(await second.text()).toContain('"request_id":"approval-2"');
    const invalid = await host.post('completions', {
      request_id: 'approval-2',
      source: 'confirm_interrupt',
      status: 'skipped',
    });
    expect(invalid.status).toBe(404);
    await invalid.text();
    const final = await answer('approval-2');
    expect(final.status).toBe(200);
    const wire = await final.text();
    expect(wire).toContain(`id: ${turnId}\nevent: chat.error`);
    expect(wire).toContain('Skill download failed: [REDACTED], raw=[REDACTED], decoded=[REDACTED]');
    expect(wire).not.toContain(rawSignature);
    expect(wire).not.toContain(decodedSignature);
    const replay = await answer('approval-2');
    expect(await replay.text()).toContain(decodedSignature);
  } finally {
    finish();
    await host.close();
  }
});
