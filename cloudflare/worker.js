export default {
  fetch(request, env) {
    const incomingUrl = new URL(request.url);
    if (incomingUrl.pathname === '/api' || incomingUrl.pathname.startsWith('/api/')) {
      const origin = new URL(env.API_ORIGIN);
      if (origin.protocol !== 'https:' || origin.pathname !== '/' || origin.search || origin.hash) {
        throw new Error('API_ORIGIN must be the HTTPS origin of the Render backend');
      }
      const target = new URL(incomingUrl.pathname + incomingUrl.search, origin);
      const upstream = new Request(target, request);
      upstream.headers.delete('host');
      upstream.headers.delete('origin');
      return fetch(upstream);
    }
    return env.ASSETS.fetch(request);
  },
};
