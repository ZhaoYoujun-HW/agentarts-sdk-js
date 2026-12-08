import type { RequestResult } from './http-client.js';

/** Split UTF-8 input on SSE line endings, including a CRLF split between chunks. */
async function* sseLines(bytes: AsyncIterable<Uint8Array>): AsyncGenerator<string> {
  const decoder = new TextDecoder('utf-8', { fatal: true });
  let partialLine = '';
  let endedWithCr = false;
  for await (const chunk of bytes) {
    let text = decoder.decode(chunk, { stream: true });
    if (!text) continue;
    if (endedWithCr && text.startsWith('\n')) text = text.slice(1);
    endedWithCr = text.endsWith('\r');

    let start = 0;
    for (const ending of text.matchAll(/\r\n|[\r\n]/g)) {
      yield partialLine + text.slice(start, ending.index);
      partialLine = '';
      start = ending.index + ending[0].length;
    }
    partialLine += text.slice(start);
  }
  partialLine += decoder.decode();
  if (partialLine) yield partialLine;
  // A final complete JSON event may arrive without a terminating blank line.
  yield '';
}

/** Decode the named JSON events emitted by both chat and history endpoints. */
async function* readFrames<T>(lines: AsyncIterable<string>): AsyncGenerator<T> {
  let event = '';
  let id: string | undefined;
  let data: string[] = [];
  for await (const line of lines) {
    if (line === '') {
      if (data.length) {
        let payload: unknown;
        try {
          payload = JSON.parse(data.join('\n'));
        } catch {
          // A native JSON parse error can expose part of a private message.
          throw new SyntaxError('Invalid JSON in Managed Agent SSE data');
        }
        yield {
          ...(id === undefined ? {} : { id }),
          event: event || 'message',
          data: payload,
        } as T;
      }
      event = '';
      id = undefined;
      data = [];
      continue;
    }

    const colon = line.indexOf(':');
    const field = colon === -1 ? line : line.slice(0, colon);
    const value = colon === -1 ? '' : line.slice(colon + 1).replace(/^ /, '');
    if (field === 'data') data.push(value);
    if (field === 'event') event = value;
    if (field === 'id' && !value.includes('\0')) id = value;
  }
}

export function parseManagedAgentStream<T>(result: RequestResult): AsyncGenerator<T> {
  let started = false;
  async function* read(): AsyncGenerator<T> {
    started = true;
    try {
      yield* readFrames<T>(sseLines(result.iterBytes()));
    } finally {
      result.close();
    }
  }

  // The response is already open. An unstarted generator skips its finally on return or throw.
  const frames = read();
  const finish = frames.return.bind(frames);
  const fail = frames.throw.bind(frames);
  frames.return = (value) => {
    if (!started) result.close();
    return finish(value);
  };
  frames.throw = (error) => {
    if (!started) result.close();
    return fail(error);
  };
  return frames;
}
