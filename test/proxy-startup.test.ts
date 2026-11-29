import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import AuthManager from '../src/auth.js';
import { createTokenCacheStorage } from '../src/token-cache-storage.js';

const { loadTokenCache, assertExpectedAccountAvailable, initialize, start } = vi.hoisted(() => ({
  loadTokenCache: vi.fn<() => Promise<void>>(),
  assertExpectedAccountAvailable: vi.fn<() => Promise<void>>(),
  initialize: vi.fn<() => Promise<void>>(),
  start: vi.fn<() => Promise<void>>(),
}));

vi.mock('../src/load-env.js', () => ({ loadEnvFile: vi.fn() }));
vi.mock('../src/cli.js', () => ({
  parseArgs: () => ({ http: true, trustProxyAuth: true, expectedUsername: 'work@example.com' }),
}));
vi.mock('../src/auth.js', () => ({
  default: {
    create: vi.fn(async () => ({
      loadTokenCache,
      assertExpectedAccountAvailable,
      hasExpectedAccount: () => true,
      isOAuthModeEnabled: () => false,
    })),
  },
  resolveAuthScopes: () => [],
}));
vi.mock('../src/token-cache-storage.js', () => ({ createTokenCacheStorage: vi.fn() }));
vi.mock('../src/server.js', () => ({
  default: class {
    initialize = initialize;
    start = start;
  },
}));
vi.mock('../src/graph-tools.js', () => ({}));
vi.mock('../src/logger.js', () => ({ default: { warn: vi.fn(), error: vi.fn() } }));

const crashEvents = ['unhandledRejection', 'uncaughtException'] as const;
const originalListeners = crashEvents.map((event) => process.rawListeners(event));

describe('trusted-proxy local MSAL startup', () => {
  beforeEach(() => {
    vi.resetModules();
    vi.clearAllMocks();
    assertExpectedAccountAvailable.mockResolvedValue(undefined);
    vi.stubEnv('MS365_MCP_OAUTH_TOKEN', undefined);
  });

  afterEach(() => {
    vi.unstubAllEnvs();
    vi.restoreAllMocks();
    // The CLI entry point installs process-level crash handlers on import.
    crashEvents.forEach((event, i) => {
      for (const listener of process.rawListeners(event)) {
        if (!originalListeners[i].includes(listener)) process.removeListener(event, listener);
      }
    });
  });

  it('loads the command cache and checks the pin before starting the server', async () => {
    const storage = { description: 'command cache' } as Awaited<
      ReturnType<typeof createTokenCacheStorage>
    >;
    vi.mocked(createTokenCacheStorage).mockResolvedValueOnce(storage);

    await import('../src/index.js');
    await vi.waitFor(() => expect(start).toHaveBeenCalledOnce());

    expect(createTokenCacheStorage).toHaveBeenCalledWith({
      allowCommandStorage: true,
      logProvider: true,
    });
    expect(AuthManager.create).toHaveBeenCalledWith(
      [],
      expect.objectContaining({ expectedUsername: 'work@example.com' }),
      expect.objectContaining({ storage })
    );
    expect(loadTokenCache).toHaveBeenCalledBefore(assertExpectedAccountAvailable);
    expect(assertExpectedAccountAvailable).toHaveBeenCalledBefore(initialize);
    expect(initialize).toHaveBeenCalledBefore(start);
  });

  it('does not start the server when the configured account is unavailable', async () => {
    const exit = vi.spyOn(process, 'exit').mockImplementation(() => undefined as never);
    const stderr = vi.spyOn(console, 'error').mockImplementation(() => {});
    assertExpectedAccountAvailable.mockRejectedValueOnce(new Error('Expected account not found'));

    await import('../src/index.js');
    await vi.waitFor(() => expect(exit).toHaveBeenCalledWith(1));

    expect(stderr).toHaveBeenCalledWith('Expected account not found');
    expect(initialize).not.toHaveBeenCalled();
    expect(start).not.toHaveBeenCalled();
  });
});
