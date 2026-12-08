import { describe, expect, it, vi } from 'vitest';

import { RequestResult } from 'agentarts-sdk/sdk/service/http-client';
import { parseManagedAgentStream } from 'agentarts-sdk/sdk/service/managed-agent-stream';

function streamResult(text: string, onCancel?: () => void): RequestResult {
  const bytes = new TextEncoder().encode(text);
  const body = new ReadableStream<Uint8Array>({
    start(controller) {
      // One byte per chunk splits UTF-8 characters and every CRLF boundary.
      for (const byte of bytes) controller.enqueue(Uint8Array.of(byte));
      if (!onCancel) controller.close();
    },
    cancel: onCancel,
  });
  return new RequestResult({
    success: true,
    statusCode: 200,
    streaming: true,
    rawResponse: new Response(body),
  });
}

describe('parseManagedAgentStream', () => {
  it.each(['return', 'throw'] as const)(
    'cancels an unread response on iterator.%s()',
    async (action) => {
      const cancel = vi.fn();
      const stream = parseManagedAgentStream(streamResult('', cancel));
      if (action === 'return') {
        await expect(stream.return(undefined)).resolves.toEqual({ done: true, value: undefined });
      } else {
        const error = new Error('Stop');
        await expect(stream.throw(error)).rejects.toBe(error);
      }
      expect(cancel).toHaveBeenCalledOnce();
    },
  );

  it('preserves event names, optional IDs and repeated events with mixed SSE line endings', async () => {
    const result = streamResult(
      ': heartbeat\r\n\r\nevent:web.response\rdata:{"accepted":true}\r\r' +
        'id: 001\nevent: chat.final\ndata: {"text":\ndata: "你好"}\n\n' +
        'event:future.event\r\nid:001\r\ndata:null',
    );
    const frames = [];
    for await (const frame of parseManagedAgentStream(result)) frames.push(frame);
    expect(frames).toEqual([
      { event: 'web.response', data: { accepted: true } },
      { event: 'chat.final', id: '001', data: { text: '你好' } },
      { event: 'future.event', id: '001', data: null },
    ]);
  });

  it('reports invalid JSON without echoing payloads and cancels the response', async () => {
    const cancel = vi.fn();
    const result = streamResult('event: chat.delta\ndata: private-value\n\n', cancel);
    const next = parseManagedAgentStream(result).next();
    await expect(next).rejects.toThrow(/JSON/);
    await expect(next).rejects.not.toThrow(/private-value/);
    expect(cancel).toHaveBeenCalledOnce();
  });
});
