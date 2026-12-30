# Glossary

- **bundle** — The sign-in record `{refresh_token, email, object_id, tenant_id}`
  plus optional `cookies` (a jar `name -> {value, domain, path}` of long-lived
  Microsoft login cookies). Stored as the magpie auth `key` (JSON string) and
  metadata. The refresh token rotates on every exchange.
- **cookie silent SSO** — When a broker refresh fails with an expired-grant
  error (`AADSTS70000`) and the bundle has cookies, the plugin runs the
  authorize redirect chain (`prompt=none`, PKCE `S256`, host-matched Cookie
  headers) to get an authorization code, exchanges it for an OfficeHome refresh
  token, then exchanges that through the broker. No OTP or browser is needed;
  cookies are preserved in the rotated bundle.
- **broker exchange** — The Microsoft token request with `brk_client_id` /
  `brk_redirect_uri` query parameters and `Origin: https://copilot.com`. Using
  the plain SPA request without these parameters and the Origin header fails or
  returns a token the ChatHub rejects.
- **substrate** — `substrate.office.com`, the M365 Copilot backend. Consumer
  accounts use substrate tenant `84df9e7f-e9f6-40af-b435-aaaaaaaaaaaa`
  (`substrateTenantId` in the page hydration); the AAD/consumer tenant is
  `9188040d-6c67-4c5b-b112-36a304b66dad` and is used for the token endpoint.
- **object_id** — The substrate account id used in the ChatHub path and in
  `X-AnchorMailbox`/`XRoutingParameterSessionKey`.
- **Chathub** — `wss://substrate.office.com/m365Copilot/Chathub/<object_id>@<tenant>`,
  a SignalR JSON hub. Chat is a stream invocation `target: "chat"`; answers are
  `update` invocations plus one final stream item (`result.value`).
- **writeAtCursor** — A delta field on an `update` argument that appends text
  to the current `adaptiveCards[0].body[0].text` answer. Combined with the
  initial answer message chunk it gives token-level streaming before the final
  full-message update.
- **tone** — The top-level chat request field selecting the Copilot routing
  mode. The web client sends explicit values for all three consumer modes:
  `Magic` (Auto), `Chat` (Quick response), `Reasoning` (Think deeper); the
  plugin's model ids `auto`/`quick`/`thinking` send those same strings. The
  server accepts them, but quota counters and a simple puzzle showed no
  measurable separation, so they are treated as the UI's routing modes, not
  proven distinct backend models.
- **contentOrigin** — A server-side routing label on answer messages (earlier
  tone-less capture: `DeepLeo`). Server-side logging showed live
  Magic/Chat/Reasoning turns all returned `DeepLeo`, so it did not distinguish
  modes; `runChat` keeps it in its internal result for probes, not in the API
  surface.
- **CostQuota** — The free consumer account's daily usage budget returned by
  `/m365Copilot/UsageStatus` (`meteredResource: "CostQuota"`, 50/day). Also
  `TotalTurnUsage` (50/day) and `ReasoningModelTurnUsage` (10/day).
- **UploadFile** — `POST /m365Copilot/UploadFile`, multipart (`scenario`,
  `conversationId`, `FileBase64`, `optionsSets=cwcgptvsan`, `FileName`),
  returning `docId`. Images are then referenced by `message.imageUrl` and
  `message.messageAnnotations` (`messageAnnotationType: "ImageFile"`).
- **sidecar mailbox** — A second mailbox that receives the Microsoft one-time
  login code when you onboard an account.
- **IAF / transcript mode** — This plugin's translation of an OpenAI message
  list into one Copilot user message, sent in a fresh conversation because the
  OpenAI contract is stateless.
- **tool call** — ChatHub has no native tool-call frame. The plugin injects
  OpenAI function schemas into the prompt, parses a model JSON reply
  `{"name":..., "arguments":...}` (or an array), and returns OpenAI
  `tool_calls`; prior calls and `role: "tool"` results are folded back into the
  transcript as `[tool_call ...]` and `Tool (call_id=...): ...`.
- **OAuth record** — magpie's stored sign-in shape for a token that expires and
  renews: `{type: "oauth", access, refresh, expires}` plus the plugin's `key`
  bundle and `metadata`. `expires` is epoch milliseconds.
- **auth.refresh** — magpie's renewal hook. The plugin exchanges `refresh` at
  Microsoft's token endpoint and returns the new `access`, `refresh`, `expires`
  and `key` fields; magpie saves them under the per-account renewal lock.
- **refreshLead** — how long before `expires` magpie renews the sign-in; this
  plugin uses 10 minutes.
- **rotating** — the vendor spends a refresh token once per exchange; magpie
  never copies such a sign-in to another computer and serializes renewal.
