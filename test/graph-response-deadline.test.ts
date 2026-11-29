import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import GraphClient from '../src/graph-client.js';
import type { AuthManager } from '../src/auth.js';
import type { AppSecrets } from '../src/secrets.js';
import {
  __resetSharedBreakerForTests,
  CircuitBreaker,
  fetchWithResilience,
  graphResponseBody,
  loadResilienceConfig,
} from '../src/lib/graph-resilience.js';

vi.mock('../src/logger.js', () => ({
  default: { info: vi.fn(), error: vi.fn(), warn: vi.fn(), debug: vi.fn() },
}));

function delayedResponse(ms: number, status = 200) {
  let timer: ReturnType<typeof setTimeout>;
  const cancel = vi.fn(() => clearTimeout(timer));
  const body = new ReadableStream<Uint8Array>({
    start(controller) {
      timer = setTimeout(() => {
        controller.enqueue(new TextEncoder().encode('{"ok":true}'));
        controller.close();
      }, ms);
    },
    cancel,
  });
  return { response: new Response(body, { status }), cancel };
}

describe('Graph response body deadline', () => {
  const endpoint = '/me';
  const url = `https://graph.microsoft.com/v1.0${endpoint}`;
  const client = new GraphClient({} as AuthManager, { cloudType: 'global' } as AppSecrets);
  const breaker = new CircuitBreaker(5, 30_000, false);
  const noSleep = () => Promise.resolve();

  beforeEach(() => {
    vi.useFakeTimers();
    vi.stubEnv('MS365_MCP_GRAPH_TIMEOUT_MS', '100');
    vi.stubEnv('MS365_MCP_GRAPH_MAX_RETRIES', '3');
    __resetSharedBreakerForTests();
  });

  afterEach(() => {
    vi.useRealTimers();
    vi.unstubAllEnvs();
    vi.unstubAllGlobals();
  });

  it('uses the time remaining after headers for an ordinary delayed POST response, without retrying', async () => {
    const fetch = vi.fn(async () => {
      await new Promise<void>((resolve) => setTimeout(resolve, 60));
      return delayedResponse(60).response;
    });
    vi.stubGlobal('fetch', fetch);
    const request = client.makeRequest(endpoint, { accessToken: 'mock', method: 'POST' });
    const failure = expect(request).rejects.toMatchObject({ name: 'AbortError' });
    await vi.advanceTimersByTimeAsync(100);
    await failure;
    expect(fetch).toHaveBeenCalledTimes(1);
    expect(vi.getTimerCount()).toBe(0);
  });

  it('returns the same Response and clears the deadline when its body completes', async () => {
    const { response, cancel } = delayedResponse(60);
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(response));
    const result = await fetchWithResilience(url, {}, loadResilienceConfig(), breaker, noSleep);
    expect(result).toBe(response);
    const read = graphResponseBody(result).text();
    await vi.advanceTimersByTimeAsync(60);
    await expect(read).resolves.toBe('{"ok":true}');
    expect(cancel).not.toHaveBeenCalled();
    expect(vi.getTimerCount()).toBe(0);
  });

  it('clears the deadline for a bodyless response', async () => {
    const response = new Response(null, { status: 204 });
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(response));
    const result = await fetchWithResilience(url, {}, loadResilienceConfig(), breaker, noSleep);
    expect(result).toBe(response);
    expect(graphResponseBody(result).body).toBeNull();
    expect(vi.getTimerCount()).toBe(0);
  });

  it('applies the deadline to the stream handed to a Graph download caller', async () => {
    const { response, cancel } = delayedResponse(150);
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(response));
    const { body } = await client.downloadStream(endpoint, { accessToken: 'mock' });
    const read = expect(body.getReader().read()).rejects.toMatchObject({ name: 'AbortError' });
    await vi.advanceTimersByTimeAsync(100);
    await read;
    expect(cancel).toHaveBeenCalledOnce();
    expect(vi.getTimerCount()).toBe(0);
  });

  it('forwards downstream stream cancellation and clears the deadline', async () => {
    const { response, cancel } = delayedResponse(60);
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(response));
    const { body } = await client.downloadStream(endpoint, { accessToken: 'mock' });
    await body.cancel('downstream cancelled');
    expect(cancel).toHaveBeenCalledWith('downstream cancelled');
    expect(vi.getTimerCount()).toBe(0);
  });

  it('also bounds a final error body read after headers', async () => {
    vi.stubEnv('MS365_MCP_GRAPH_MAX_RETRIES', '0');
    const { response, cancel } = delayedResponse(150, 503);
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(response));
    const request = client.makeRequest(endpoint, { accessToken: 'mock' });
    const failure = expect(request).rejects.toMatchObject({ name: 'AbortError' });
    await vi.advanceTimersByTimeAsync(100);
    await failure;
    expect(cancel).toHaveBeenCalledOnce();
    expect(vi.getTimerCount()).toBe(0);
  });

  it('keeps the caller signal attached during body reads and preserves its abort reason', async () => {
    const { response, cancel } = delayedResponse(60);
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(response));
    const caller = new AbortController();
    const result = await fetchWithResilience(
      url,
      { signal: caller.signal },
      loadResilienceConfig(),
      breaker,
      noSleep
    );
    const reason = new Error('cancelled by caller');
    const read = expect(graphResponseBody(result).arrayBuffer()).rejects.toBe(reason);
    caller.abort(reason);
    await read;
    expect(cancel).toHaveBeenCalledWith(reason);
    expect(vi.getTimerCount()).toBe(0);
  });

  it('cancels a retry body before backoff without reading it', async () => {
    const { response, cancel } = delayedResponse(60, 503);
    const read = vi.spyOn(response, 'arrayBuffer');
    const success = new Response(null, { status: 204 });
    const fetch = vi.fn().mockResolvedValueOnce(response).mockResolvedValueOnce(success);
    const sleep = vi.fn(async () => {
      expect(cancel).toHaveBeenCalledOnce();
      expect(vi.getTimerCount()).toBe(0);
    });
    vi.stubGlobal('fetch', fetch);
    await expect(
      fetchWithResilience(url, {}, loadResilienceConfig(), breaker, sleep)
    ).resolves.toBe(success);
    expect(read).not.toHaveBeenCalled();
    expect(fetch).toHaveBeenCalledTimes(2);
    expect(sleep).toHaveBeenCalledOnce();
  });
});
