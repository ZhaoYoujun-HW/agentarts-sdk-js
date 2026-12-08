import { afterEach, expect, it, vi } from 'vitest';
import { createResourceCommand } from 'agentarts-sdk/toolkit/cli/runtime/resources';
import { console as output } from 'agentarts-sdk/toolkit/utils/common';

const endpoint = 'https://managed.example.test';
const common = [
  '--runtime-name',
  'managed-demo',
  '--session-id',
  'demo_1',
  '--data-endpoint',
  endpoint,
];

afterEach(() => {
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
  process.exitCode = 0;
});

it.each([
  ['invoke-chat', 'completions', { query: 'hello' }],
  ['invoke-chat-interrupt', 'interrupt', { intent: 'pause' }],
] as const)('sends %s with bearer auth and prints the server result', async (cmd, path, body) => {
  const isStream = path === 'completions';
  const result = { request_id: 'r', ok: true };
  const frames = [
    { event: 'chat.delta', data: { content: 'hi' } },
    { event: 'chat.final', data: { content: '' } },
  ];
  const response = isStream
    ? new Response(
        frames.map((f) => `event: ${f.event}\ndata: ${JSON.stringify(f.data)}\n\n`).join(''),
        {
          headers: { 'Content-Type': 'text/event-stream' },
        },
      )
    : Response.json(result);
  const fetch = vi.fn<typeof globalThis.fetch>().mockResolvedValue(response);
  vi.stubGlobal('fetch', fetch);
  const print = vi.spyOn(output, 'printPlain').mockImplementation(() => undefined);
  const options = { bearerToken: 'cli-test-key', userId: 'user_1' };
  const cli = createResourceCommand().exitOverride();
  await cli.parseAsync(
    [cmd, ...common, '--body', JSON.stringify(body), '--options', JSON.stringify(options)],
    { from: 'user' },
  );
  const [url, init] = fetch.mock.calls[0]!;
  expect(String(url)).toBe(`${endpoint}/runtimes/managed-demo/invocations/v1/chat/${path}`);
  expect(init?.method).toBe('POST');
  expect(JSON.parse(String(init?.body))).toEqual(body);
  const headers = new Headers(init?.headers);
  expect(headers.get('authorization')).toBe('Bearer cli-test-key');
  expect(headers.get('x-hw-agentgateway-user-id')).toBe('user_1');
  expect(headers.get('x-hw-agentarts-session-id')).toBe('demo_1');
  expect(JSON.parse(String(print.mock.calls[0]![0]))).toEqual(isStream ? frames : result);
});

it('requests a history page using IAM V11 and preserves the done frame in JSON output', async () => {
  vi.stubEnv('HUAWEICLOUD_SDK_AK', 'example-ak');
  vi.stubEnv('HUAWEICLOUD_SDK_SK', 'example-sk');
  vi.stubEnv('HUAWEICLOUD_SDK_PROJECT_ID', 'example-project');
  vi.stubEnv('HUAWEICLOUD_SDK_IDP_ID', undefined);
  const fetch = vi.fn<typeof globalThis.fetch>().mockResolvedValue(
    new Response('event: history.message\ndata: {"session_id":"demo_1","status":"done"}\n\n', {
      headers: { 'Content-Type': 'text/event-stream' },
    }),
  );
  vi.stubGlobal('fetch', fetch);
  const print = vi.spyOn(output, 'printPlain').mockImplementation(() => undefined);
  await createResourceCommand()
    .exitOverride()
    .parseAsync(
      ['show-chat-history', ...common, '--region', 'cn-southwest-2', '--options', '{"pageIdx":2}'],
      { from: 'user' },
    );
  const [url, init] = fetch.mock.calls[0]!;
  expect(String(url)).toBe(
    `${endpoint}/runtimes/managed-demo/invocations/v1/chat/history?page_idx=2`,
  );
  expect(init?.method).toBe('GET');
  const headers = new Headers(init?.headers);
  expect(headers.get('authorization')).toMatch(/^V11-HMAC-SHA256 Credential=example-ak\//);
  expect(headers.get('x-sdk-content-sha256')).toBe('UNSIGNED-PAYLOAD');
  expect(JSON.parse(String(print.mock.calls[0]![0]))).toEqual([
    { event: 'history.message', data: { session_id: 'demo_1', status: 'done' } },
  ]);
});
