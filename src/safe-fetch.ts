// Fetch wrapper for tsdav (CalDAV/WebDAV) requests. Credentials travel on every
// request (HTTP Basic), so never follow a redirect: a 3xx would replay the
// request — or bounce the server — somewhere the operator did not configure.
// Mirrors redirect: 'error' on the JMAP token-bearing fetches.
export const noRedirectFetch: typeof fetch = (input, init) =>
  fetch(input, { ...init, redirect: 'error' });
