import { createLogger, createServer, resolveConfig } from 'vite';
import { describe, expect, it } from 'vitest';

describe('root Studio Vite dev dependency discovery separation', () => {
  it('scopes optimizeDeps.entries to the Studio entry point and excludes Browser Bridge popup HTML', async () => {
    const resolved = await resolveConfig({ configFile: 'vite.config.ts' }, 'serve');
    expect(resolved.optimizeDeps.entries).toEqual(['index.html']);
    expect(resolved.optimizeDeps.disabled).not.toBe(true);
  });

  it('starts the Studio dev server with forced dependency scan without popup.js or scan errors', async () => {
    const errors: string[] = [];
    const baseLogger = createLogger('info');
    const customLogger = {
      ...baseLogger,
      info: () => {},
      warn: () => {},
      warnOnce: () => {},
      error: (msg: string) => {
        errors.push(msg);
      },
    };
    const server = await createServer({
      configFile: 'vite.config.ts',
      server: { host: '127.0.0.1', port: 0, strictPort: false },
      optimizeDeps: { force: true },
      customLogger,
    });
    try {
      await server.listen();
      const addr = server.httpServer?.address();
      const port = typeof addr === 'object' && addr ? addr.port : 0;
      expect(port).toBeGreaterThan(0);

      const res = await fetch(`http://127.0.0.1:${port}/`);
      expect(res.status).toBe(200);
      const html = await res.text();
      expect(html).toContain('SharePoint HTML Studio');
      expect(html).toContain('/src/editor/main.tsx');

      // Allow dependency optimization background promise to settle before assertions
      await server.waitForRequestsIdle?.().catch(() => {});
      await new Promise((r) => setTimeout(r, 300));
      expect(errors.join('\n')).not.toContain('Failed to run dependency scan');
      expect(errors.join('\n')).not.toContain('popup.js');
      expect(errors).toEqual([]);
    } finally {
      await server.close();
    }
  }, 30_000);
});
