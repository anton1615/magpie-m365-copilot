# ADR 0002: magpie-managed OAuth renewal

Supersedes decisions 3 and 6 of ADR 0001.

## Context

Microsoft rotates the refresh token on every exchange, so the token is
single-use. The original plugin stored a `type: "api"` record whose `key` was a
JSON bundle holding the refresh token, and the plugin itself exchanged the token
and wrote the rotated bundle back through `client.auth.set`. That worked, but it
left magpie unable to renew an idle account, and the plugin's loader and
magpie's own renewal would both exchange the same rotate-on-use token when two
processes served the same gateway.

magpie's plugin host renews OAuth records itself. It requires `type: "oauth"`
with a numeric `expires`, calls `auth.refresh(auth, provider)` when `expires -
refreshLead` is reached (and from the background keep-alive), serializes renewal
per account with a lock file, and saves the returned fields with
`{...stored, ...fields, type: "oauth"}`. A 401 on an OAuth record whose access
token has not expired is turned into a forced renewal (`x-magpie-sign-in:
kept`) by the host.

## Decision

1. **One writer: magpie.** `authorize` returns `access`, `refresh`, `expires`,
   `key`, `accountId` and `metadata`, so the host saves a `type: "oauth"`
   record. The plugin declares `refreshLead: 600000` and `rotating: true` and
   implements `auth.refresh`, which calls the existing broker-compatible
   `exchangeRefreshToken` (`client_id 4765445b-..., brk_client_id,
   brk_redirect_uri, Origin`) and returns the new `access`, `refresh`,
   `expires`, updated `key` bundle, `accountId` and `metadata`.
2. **Loader reads the saved access token.** The loader, chat turn and usage hook
   use `auth.access`; they never exchange the refresh token or call
   `client.auth.set`. The plugin's `createTokenStore` and `persistAuth` paths
   are removed.
3. **Stale token handling.** A 401 from UploadFile or ChatHub is returned
   without a `signIn: "expired"` header so magpie marks the access token stale
   (`expires: 1`) and renews on the next request. Only `auth.refresh` marks a
   sign-in expired when Microsoft refuses the refresh token
   (`invalid_grant`/AADSTS70000 family).
4. **Refresh field wins over legacy bundle.** `credsOf` prefers `auth.refresh`
   over `key.refresh_token`, so a stale bundle cannot reintroduce a spent token.
   A `type: "api"` record without `access` asks for a fresh sign-in.

## Consequences

- Idle accounts still renew before expiry via magpie's background keep-alive.
- Concurrent requests and processes share one renewal under the host lock; the
  refresh token is never spent twice.
- Access tokens expire in about 8 hours; requests within the 10-minute lead are
  refreshed before the loader runs.
- Existing `type: "api"` records require re-import (or a one-time rewrite to an
  OAuth record with `access`, `expires` and `refresh`).
- `scripts/migrate-oauth.mjs` performs that rewrite safely: run it only after
  the new plugin is installed and reloaded (the old in-memory plugin must not
  exchange tokens), back up `plugin-auth.json` first, and process one account
  at a time, atomically writing each rotated token before exchanging the next.
  A token is single-use, so a batch exchange followed by one write would lose
  every token if interrupted.
