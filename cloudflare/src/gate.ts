// Refuses, at the Worker, every request that doesn't carry the service's token, so a
// scanner probing /.env or /docs never wakes the container or resets its idle timer. The
// service's own check (app/auth.py) still runs behind this one.
//
// /health stays open, as it is in the service: it is the liveness probe. /versions is open
// in the service but closed here: ps-rails sends the token on every call, so nothing loses.

const OPEN_PATHS = new Set(["/health"]);

// null lets the request through; a Response is the refusal to send instead.
export async function refusal(request: Request, token: string | undefined): Promise<Response | null> {
  if (OPEN_PATHS.has(new URL(request.url).pathname)) return null;

  const header = request.headers.get("Authorization") ?? "";
  const match = /^Bearer\s+(.+)$/i.exec(header);
  if (!match) return unauthorized("Missing bearer token");

  // With no token configured the service would run unauthenticated; refuse instead.
  if (!token) return unauthorized("Invalid bearer token");

  const same = sameBytes(await digest(match[1].trim()), await digest(token));
  return same ? null : unauthorized("Invalid bearer token");
}

// Same body and header as the service's own 401, so ps-rails sees no difference.
function unauthorized(detail: string): Response {
  return new Response(JSON.stringify({ detail }), {
    status: 401,
    headers: { "Content-Type": "application/json", "WWW-Authenticate": "Bearer" },
  });
}

// Hashing first gives both sides the same length, so the comparison below takes the
// same time whatever the token's length.
async function digest(value: string): Promise<Uint8Array> {
  return new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(value)));
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  let diff = a.length ^ b.length;
  for (let i = 0; i < a.length; i++) diff |= a[i] ^ b[i];
  return diff === 0;
}
