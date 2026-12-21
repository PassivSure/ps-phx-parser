# ps-phx-parser on Cloudflare Containers

ps-phx-parser runs in a Cloudflare Container fronted by a small Worker (`src/index.ts`),
the way openph-service does (`openph-service/cloudflare/`). The container sleeps after
16 minutes without requests, so it costs only while it is awake.

- **Worker:** `phx-parser` at https://phx.passivsure.com (custom domain), the address every
  ps-rails deployment's `PHX_PARSER_BASE_URL` uses, so it serves staging, prod and demo. It
  also answers at https://phx-parser.passivsure.com, where staging was checked before
  `phx.passivsure.com` moved off Heroku; drop that route once nothing points at it. Its
  workers.dev address and preview URLs are off, so these are the only ways in.
- **One instance, never a pool.** `POST /parse` answers 202 with a job id and the parse runs
  in the background, its state in the process's memory (`app/jobs.py`). Every poll must
  reach the instance that took the parse, so the Worker sends every request to one named
  instance (`max_instances: 1`). This is the Procfile's `--workers 1` rule carried over;
  openph's random pool would bring back the 404s `app/jobs.py` describes. Parses already run
  one at a time (`_PARSE_POOL`), so a pool would buy nothing.
- **Jobs in flight are lost** when the container is replaced (a deploy's rollout) or goes to
  sleep, as they were when Heroku cycled the dyno. ps-rails' poll then gets a 404 and gives
  up after its retries; the parse is a shadow path, so that costs a re-upload, not a figure.
  The idle timer (16 min) outlasts a finished job's 15-minute TTL, and ps-rails polls every
  10 s, so a parse in progress keeps the container awake.
- **Size:** 1 vCPU / 3 GiB / 4 GB disk (3 GiB is Cloudflare's minimum per vCPU for a custom
  size). The parse is CPU-bound openpyxl in read-only mode: locally, at 1 vCPU, a 34 MB PHPP
  10.6 workbook parsed in 41 s with memory near 150 MiB. ps-rails gives up after 30 polls 10 s
  apart (5 minutes).
- **Region:** eastern North America, near ps-rails and R2.
- **Outbound:** the service fetches the signed R2 URL ps-rails hands it, so the container
  needs internet access (the `Container` default). It never calls ps-rails back.
- **Auth:** the Worker refuses any request without the token before it reaches the
  container (`src/gate.ts`), so bots and scanners never wake it; `/health` stays open. The
  service's own bearer check (`app/auth.py`) still runs behind it, with the same secret
  passed in as `PHX_PARSER_AUTH_TOKEN`. One token serves every ps-rails deployment, as one
  Heroku config var did. With no secret set, the Worker refuses everything but `/health`.

## Scheduling policy

`default`, like openph (see its README, "Scheduling policy"): it keeps `max_instances` and
the ENAM region pin. `wrangler deploy` prints a deprecation warning for it; that does not
block a deploy.

## Deploy

**Merging to main deploys.** CI's Deploy job (`.github/workflows/ci.yml`) runs
`wrangler deploy` from this folder once the Python tests and the Worker tests pass on main.
It needs the repo secrets `CLOUDFLARE_ACCOUNT_ID` and `CLOUDFLARE_API_TOKEN`: an account API
token with Account › Workers Scripts: Edit, Account › Workers Containers: Edit, Account ›
Account Settings: Read, and Zone › Workers Routes: Edit on passivsure.com (the same scopes
as openph-service's). A red suite deploys nothing.

By hand, it needs Docker running (on a Mac, `colima start --vm-type vz --vz-rosetta`):

```bash
cd cloudflare && npm install && npx wrangler deploy
```

A change to the Worker alone (`src/`, `wrangler.jsonc` routes) needs no Docker and leaves
the running container as it is:

```bash
npx wrangler deploy --containers-rollout=none
```

Set the secret once, from the Heroku app that holds it today:

```bash
heroku config:get PHX_PARSER_AUTH_TOKEN -a ps-phx-parser | npx wrangler secret put PHX_PARSER_AUTH_TOKEN
```

**Once passivsure-prod points at this Worker, every `wrangler deploy` here is a production
deploy.**

## Cutover

Every ps-rails deployment uses `https://phx.passivsure.com`, so moving that host moves all
three at once. Staging is checked first on the Worker's own host:

1. Deploy (the first merge did) and set the secret. `curl https://phx-parser.passivsure.com/health`
   answers `{"status":"ok"}`; `/versions` without a token answers 401.
2. Point **passivsure-staging**'s `PHX_PARSER_BASE_URL` at `https://phx-parser.passivsure.com`,
   upload a large PHPP, and record below the wake time, the parse time (202 to `done`) and
   the container's peak memory (Cloudflare dashboard › Containers › phx-parser › Metrics).
3. Move `phx.passivsure.com` (prod and demo): delete its CNAME to herokudns.com in the
   passivsure.com zone, then merge the change that adds it to `routes` (or re-run the main
   deploy). Between the two the host answers nothing; a parse started then is lost and
   ps-rails gives up after its retries. Remove the domain from Heroku
   (`heroku domains:remove phx.passivsure.com -a ps-phx-parser`).
4. Point staging back at `https://phx.passivsure.com`, then drop the `phx-parser` route.
5. Scale the Heroku app to zero, watch a few days, then delete it.

## Measured

- Local Docker, 1 vCPU / 3 GiB cap, 34 MB PHPP 10.6 workbook (2026-12-21): 41 s from 202 to
  `done`, memory near 150 MiB throughout.
- Staging: not yet measured.
