// Loaded into the server under test. Sends every request to the stand-in, and tells it which address was meant.
const standIn = process.env.CHECK_STAND_IN;
const real = globalThis.fetch;
globalThis.fetch = (input, init) => {
  const url = new URL(input instanceof Request ? input.url : input);
  const target = `${standIn}${url.pathname}${url.search}`;
  const headers = new Headers(init?.headers ?? (input instanceof Request ? input.headers : undefined));
  headers.set("x-meant-for", url.host);
  return real(target, { ...init, method: init?.method ?? input.method, headers });
};
