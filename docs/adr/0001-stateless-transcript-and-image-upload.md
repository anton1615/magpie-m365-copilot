# ADR 0001: Stateless transcript mode and image upload via UploadFile

## Context

Microsoft 365 Copilot's consumer web client is stateful: each turn sends only
the new user message plus a `conversationId`, and the substrate service keeps
the history. It also has a per-conversation "one request at a time" rule
(`MultipleRequestsNotSupported`).

magpie/OpenAI clients are stateless: every `POST /v1/chat/completions` carries
the full `messages` list, including system prompts and possibly edited history.
Image input arrives as OpenAI content parts (`image_url` data or http URLs).

Probing established:

- A chat request needs the core query parameters `scenario=OfficeWebFreeConsumerCopilot`,
  `source=officeweb`, `product=Office`, `agentHost=Bizchat.FullScreen`,
  `licenseType=Free`, `isEdu=false`, `agent=web`; the huge `variants` list is
  not required.
- A fresh `conversationId` with the same account accepts turns across separate
  WebSocket connections and remembers prior turns server-side.
- Plain message requests with missing `message.locationInfo` failed with
  `InvalidRequest`; the builder now mirrors the web client's message shape.
- Images need `POST /m365Copilot/UploadFile` first, then `message.imageUrl` and
  `messageAnnotations` of type `ImageFile`; multiple images work with the
  default option-set list (which includes
  `flux_v3_gptv_enable_upload_multi_image_in_turn_wo_ch`).

## Decision

1. **Stateless transcript.** Fold every OpenAI `messages` array into one
   Copilot user message and send it in a **fresh random conversation**:
   - a single user message is sent verbatim;
   - multiple messages become `System: …\n\nUser: …\n\nAssistant: …` lines;
   - images are attached only from the last user message; earlier images are
     marked `[image N omitted]`;
   - an image-only user message uses `Describe the image.` as its text.

   This keeps system prompts, history edits, and concurrent requests correct
   without touching server-side conversation state, at the cost of not using
   Copilot's own conversation list/name features.

2. **Image pipeline.** Resolve OpenAI image parts to data URLs (data URL
   passthrough; http(s) fetched, ≤15 MiB, image MIME sniffed), upload each with
   `UploadFile` in the same fresh conversation, then attach all returned
   `docId`s as `ImageFile` annotations with `message.imageUrl` set to the first.

3. **Token rotation.** Refresh-token exchange uses the broker query parameters
   and `Origin` header. The token store caches the substrate access token per
   account, coalesces concurrent refreshes, and persists the rotated refresh
   token through `client.auth.set` so the stored bundle never goes stale. A
   skipped or failed writeback marks the entry unpersisted and is retried on
   every later `get()` (including the cached-access-token fast path) until it
   succeeds. The retry is single-flight per account, warns once per unpersisted
   episode (reset on new rotation/success), and loops until the newest refresh
   token is persisted if another rotation happens during an in-flight write.

4. **Three routing modes.** Expose `auto` (`tone: "Magic"`), `quick`
   (`tone: "Chat"`) and `thinking` (`tone: "Reasoning"`), matching the explicit
   tone strings the web client sends for Auto / Quick response / Think deeper
   (Auto is sent as `Magic`, not omitted). Earlier probes sent the UI labels
   `quick`/`thinking` as tone values and got no stream item. On the Free
   account's model menu all three are selectable directly; clicking Think
   Deeper selects it with no Upgrade dialog. The server accepts all three and
   answers (`OK`, `391`). A simple chickens-and-rabbits puzzle (35 heads, 94
   legs; too easy to discriminate between the modes) answered `12` in both
   auto and thinking (5.6 s vs 4.4 s), and `ReasoningModelTurnUsage` /
   `TotalTurnUsage` stayed full while `CostQuota` decreased, so there is no
   measured backend-quality separation; the modes are labelled as the UI's
   routing modes, not as proven distinct model versions. GPT-5.x / Claude
   sub-menu tone names are not offered. `contentOrigin` (an earlier tone-less
   capture had `DeepLeo`) was captured in `runChat`'s internal result;
   server-side debug logging during live Magic/Chat/Reasoning turns showed all
   three returned `DeepLeo`, so it did not discriminate tones either. No
   nonstandard field or header is added to the OpenAI response; magpie always
   calls the plugin's streaming path even for non-streaming client requests.
5. **Quota exhaustion is retryable.** `OutOfCredits` and
   `MeteringOutOfCredits` map to HTTP 429 (not 402), so magpie rotates to the
   next account instead of failing the whole provider.
6. **Account-scoped refresh writeback.** Before `client.auth.set`, re-read the
   active account with `getAuth()` and verify its oid/email still equal the
   account whose refresh token rotated; otherwise skip the write and log. This
   prevents a scope slip from overwriting another account's entry. Multiple
   accounts live under `m365-copilot#<slot>` and share one stateless plugin
   instance keyed by `oid|tenant`; provider routing is set to `routing=usage`
   so requests spread by remaining CostQuota.

## Consequences

- Each request uses a new Copilot conversation; quota is consumed per request.
- Multi-turn works purely from the OpenAI message list; a client that omits
  history gets single-turn answers.
- Images in earlier turns are not resent; only `[image N omitted]` is noted.
- If the upstream one day rejects a conversation id reuse or requires `variants`,
  the URL builder is the single place to update (`buildChatUrl`).
- A `ChallengeProofRequired`/`ChallengeProofRejected` response (browser Turnstile
  gate) is surfaced as HTTP 403; pure-protocol requests observed so far did not
  trigger it.
