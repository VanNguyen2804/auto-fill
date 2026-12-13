import { DurableObject } from 'cloudflare:workers';

const PORT = 10000;
const READY_URL = 'http://container/api/health';
const INACTIVITY_TIMEOUT_MS = 60 * 60 * 1000;

export class Backend extends DurableObject {
  starting;

  async fetch(request) {
    this.starting ??= this.startAndWait().finally(() => { this.starting = undefined; });
    await this.starting;

    const url = new URL(request.url);
    url.protocol = 'http:';
    url.host = 'container';
    const forwarded = new Request(url, request);
    forwarded.headers.delete('host');
    return this.ctx.container.getTcpPort(PORT).fetch(forwarded);
  }

  async startAndWait() {
    const container = this.ctx.container;
    if (!container.running) {
      if (!this.env.SPRING_DATASOURCE_URL || !this.env.SPRING_DATASOURCE_USERNAME || !this.env.SPRING_DATASOURCE_PASSWORD) {
        throw new Error('Configure the three SPRING_DATASOURCE_* Worker secrets first');
      }
      container.start({
        image: container.images.base,
        instance: 'basic',
        enableInternet: true,
        env: {
          PORT: String(PORT),
          SPRING_DATASOURCE_URL: this.env.SPRING_DATASOURCE_URL,
          SPRING_DATASOURCE_USERNAME: this.env.SPRING_DATASOURCE_USERNAME,
          SPRING_DATASOURCE_PASSWORD: this.env.SPRING_DATASOURCE_PASSWORD,
        },
      });
    }
    await container.setInactivityTimeout(INACTIVITY_TIMEOUT_MS);
    const port = container.getTcpPort(PORT);
    for (let attempt = 0; attempt < 120; attempt++) {
      try {
        const response = await port.fetch(READY_URL, { signal: AbortSignal.timeout(1000) });
        await response.body?.cancel();
        if (response.ok) return;
      } catch { /* Spring Boot is still starting. */ }
      await scheduler.wait(500);
    }
    throw new Error('auto-fill backend did not become ready');
  }
}

export default {
  fetch(request, env) {
    const path = new URL(request.url).pathname;
    if (path === '/api' || path.startsWith('/api/')) {
      return env.BACKEND.getByName('primary').fetch(request);
    }
    return env.ASSETS.fetch(request);
  },
};
