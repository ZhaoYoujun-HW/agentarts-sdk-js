import { once } from 'node:events';
import type { AddressInfo } from 'node:net';
import { expect, it } from 'vitest';
import { AgentArtsRuntimeApp } from '@huaweicloud/agentarts-sdk/sdk/runtime';
import { mountManagedChatHttp } from '../../packages/agentarts-protocol-managed-chat/src/index.js';

it('requires an authenticator before attaching any route', () => {
  const app = new AgentArtsRuntimeApp();
  expect(() => mountManagedChatHttp(app, undefined as never)).toThrow(/authenticat/i);
});

it('enforces wire headers and returns Managed Chat errors for a host rejection', async () => {
  const app = new AgentArtsRuntimeApp();
  const unexpected = () => {
    throw new Error('no adapter callback expected');
  };
  const registration = mountManagedChatHttp(app, {
    authenticate: () => ({ tenantId: 'test', subject: 'caller' }),
    startChat: unexpected,
    answerQuestion: unexpected,
    interrupt: ({ intent }) => ({ request_id: 'turn', ok: intent === 'cancel' }),
    readHistory: unexpected,
  });
  const server = app.run('127.0.0.1', 0);
  await once(server, 'listening');
  const url = 'http://127.0.0.1:' + (server.address() as AddressInfo).port + '/v1/chat/history';
  try {
    const id = { 'x-hw-agentarts-session-id': 'thread' };
    const missing = await fetch(url, { headers: id });
    expect(missing.status).toBe(401);
    for (const headers of [
      { ...id, authorization: 'x'.repeat(4097) },
      { ...id, authorization: 'Bearer token', 'x-sdk-content-sha256': 'invalid' },
    ]) {
      expect((await fetch(url, { headers })).status).toBe(400);
    }
    const badMethod = await fetch(url, {
      method: 'POST',
      headers: { ...id, authorization: 'Bearer token' },
    });
    expect(badMethod.headers.get('allow')).toBe('GET');
    expect(await badMethod.json()).toEqual({ code: 405, message: 'Method Not Allowed' });
    const interrupt = url.replace(/history$/, 'interrupt');
    const headers = { ...id, authorization: 'Bearer token' };
    const cancel = await fetch(interrupt, { method: 'POST', headers });
    expect(await cancel.json()).toEqual({ request_id: 'turn', ok: true });
    const wrongMedia = await fetch(interrupt, {
      method: 'POST',
      headers: { ...headers, 'content-type': 'text/plain' },
      body: '{}',
    });
    expect(wrongMedia.status).toBe(415);
    expect(await wrongMedia.json()).toEqual({ code: 415, message: 'Unsupported Media Type' });
  } finally {
    await registration.dispose();
    server.closeAllConnections();
    await new Promise<void>((resolve) => server.close(() => resolve()));
  }
});
