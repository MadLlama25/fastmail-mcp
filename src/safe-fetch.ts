// Fetch wrapper for tsdav (CalDAV/WebDAV) requests. Credentials travel on every
// request (HTTP Basic), so never follow a redirect: a 3xx would replay the
// request — or bounce the server — somewhere the operator did not configure.
// Callers that explicitly ask for redirect: 'manual' (tsdav service discovery
// reads the Location header to find the real endpoint) keep manual mode:
// manual never follows, and forcing 'error' there breaks discovery.
export const noRedirectFetch: typeof fetch = (input, init) =>
  fetch(input, { ...init, redirect: init?.redirect === 'manual' ? 'manual' : 'error' });
