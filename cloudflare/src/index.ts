// Fronts ps-phx-parser, which runs in a Cloudflare Container that sleeps when idle.
//
// The Worker refuses any request without the service's token (src/gate.ts), so scanners
// never wake the container; the rest go, auth header included, to the ONE container, and
// the service's own bearer-token check (PHX_PARSER_AUTH_TOKEN) still runs.
//
// One container, not a pool like openph's: POST /parse answers 202 with a job id and the
// parse runs in the background, its state in the process's memory (app/jobs.py). The
// GET /parse/{job_id} polls must reach the instance that took the parse, so every request
// goes to the same named instance. A deploy's rollout or the container going to sleep
// loses jobs in flight, as a dyno restart did on Heroku; ps-rails' poll then gets a 404.
import { Container, getContainer } from "@cloudflare/containers";
import { refusal } from "./gate";

interface Env {
  PHX_PARSER: DurableObjectNamespace<PhxParserContainer>;
  // Shared by every ps-rails deployment (their credentials' phx_auth_token).
  PHX_PARSER_AUTH_TOKEN?: string;
  SLEEP_AFTER?: string;
}

// The name of the one instance. Changing it orphans jobs in flight on the old one.
export const INSTANCE = "parser";

export class PhxParserContainer extends Container<Env> {
  defaultPort = 8000;
  pingEndpoint = "container/health";

  constructor(ctx: DurableObjectState<{}>, env: Env) {
    super(ctx, env);
    // A finished job stays readable for 15 minutes (jobs.TTL_SECONDS). ps-rails polls
    // every 10 s, so the container is awake through a parse; the idle timer outlasts the
    // TTL so a late poll still finds its result.
    this.sleepAfter = env.SLEEP_AFTER ?? "16m";
    this.envVars = env.PHX_PARSER_AUTH_TOKEN ? { PHX_PARSER_AUTH_TOKEN: env.PHX_PARSER_AUTH_TOKEN } : {};
  }
}

export default {
  async fetch(request: Request, env: Env): Promise<Response> {
    const refused = await refusal(request, env.PHX_PARSER_AUTH_TOKEN);
    if (refused) return refused;
    return getContainer(env.PHX_PARSER, INSTANCE).fetch(request);
  },
};
