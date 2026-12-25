// Microsoft 365 Copilot (copilot.com consumer) as a magpie provider plugin.
//
// Sign-in is a Microsoft refresh token bundle imported through the plugin's
// auth method. Chat runs over the substrate SignalR Chathub; image inputs are
// uploaded to /m365Copilot/UploadFile first and attached to the message as
// image annotations.
//
// The upstream keeps history per conversationId, but OpenAI clients send the
// whole message list on every call. Each request is therefore flattened into
// one prompt and sent in a fresh conversation, so system prompts, edits and
// concurrent requests all behave the OpenAI way.

import { randomUUID } from "node:crypto"
import {
  createTokenStore,
  exchangeRefreshToken,
  fetchUsage,
  runChat,
  uploadImage,
  usageWindows,
} from "./src/api.mjs"
import { CopilotError, DEFAULT_SUBSTRATE_TENANT, bundleKey, clean, credsOf, parseBundle } from "./src/creds.mjs"
import { flattenMessages, resolveImage } from "./src/prompt.mjs"
import { CHAT_BASE, DEFAULT_MODEL_ID, MODEL_TONES, NPM, modelRows } from "./src/models.mjs"

const ID = "m365-copilot"
const NAME = "Microsoft 365 Copilot"
const PASS_THROUGH = new Set([400, 401, 402, 403, 404, 429])
const RETRYABLE_CHAT_CODES = new Set(["ws_open", "ws_open_timeout", "ws_handshake"])

export function accountsOf(auths) {
  const list = Array.isArray(auths) ? auths : [auths]
  const out = []
  for (const auth of list) {
    const creds = credsOf(auth)
    if (creds) out.push({ auth, creds })
  }
  return out
}

export function createPlugin({
  client,
  fetchImpl = globalThis.fetch,
  WebSocketImpl = globalThis.WebSocket,
} = {}) {
  const tokenStore = createTokenStore({ fetchImpl })

  const persistAuth = async (getAuth, baseAuth, updated) => {
    if (!client?.auth?.set) return false
    let latest = baseAuth && typeof baseAuth === "object" ? baseAuth : {}
    // client.auth.set targets the account active in the host's request scope.
    // Re-read that account and only write when it is still the account whose
    // refresh token rotated; otherwise a scope slip would overwrite another
    // account's entry and log both out.
    if (typeof getAuth === "function") {
      try {
        const reread = await getAuth()
        if (reread && typeof reread === "object") latest = reread
      } catch (error) {
        throw new Error(`cannot re-read active account before writeback: ${error?.message ?? error}`)
      }
    }
    const active = credsOf(latest)
    if (!active || active.oid !== updated.oid || active.email !== updated.email) {
      throw new Error("active account changed before writeback")
    }
    const body = {
      ...latest,
      type: latest.type || "api",
      key: bundleKey(updated),
      accountId: latest.accountId || updated.oid,
      metadata: {
        ...(latest.metadata && typeof latest.metadata === "object" ? latest.metadata : {}),
        email: updated.email,
        oid: updated.oid,
        tenant: updated.tenant,
      },
    }
    await client.auth.set({ path: { id: ID }, body })
    return true
  }

  async function uploadAll({ creds, token, images, conversationId, refreshToken }) {
    const uploaded = []
    for (const image of images) {
      const resolved = await resolveImage(image, { fetchImpl })
      try {
        uploaded.push(
          await uploadImage(
            { creds, token, dataUrl: resolved.dataUrl, fileName: resolved.fileName, conversationId },
            { fetchImpl },
          ),
        )
      } catch (error) {
        if (error?.status !== 401 && error?.code !== "upload_auth") throw error
        token = await refreshToken(true)
        uploaded.push(
          await uploadImage(
            { creds, token, dataUrl: resolved.dataUrl, fileName: resolved.fileName, conversationId },
            { fetchImpl },
          ),
        )
      }
    }
    return { uploaded, token }
  }

  async function executeTurn({ creds, onRotate, images, text, tone, signal, onDelta }) {
    const conversationId = randomUUID()
    const refreshToken = (force) => tokenStore.get(creds, { force, onRotate })
    let token = await refreshToken(false)
    const upload = await uploadAll({
      creds,
      token,
      images,
      conversationId,
      refreshToken,
    })
    token = upload.token
    const prompt = text || (upload.uploaded.length ? "Describe the image." : "")
    if (!prompt) throw new CopilotError("m365-copilot: empty prompt", { status: 400, code: "bad_request" })
    const call = () =>
      runChat({
        creds,
        token,
        conversationId,
        text: prompt,
        images: upload.uploaded,
        tone,
        signal,
        onDelta,
        WebSocketImpl,
      })
    try {
      return await call()
    } catch (error) {
      if (error?.status === 401 || RETRYABLE_CHAT_CODES.has(error?.code)) {
        token = await refreshToken(true)
        return await call()
      }
      throw error
    }
  }

  return {
    async config(cfg) {
      cfg.provider ??= {}
      cfg.provider[ID] ??= { name: NAME, npm: NPM, api: CHAT_BASE, models: {} }
      cfg.provider[ID].models = {
        ...modelRows({ url: CHAT_BASE, npm: NPM }),
        ...(cfg.provider[ID].models || {}),
      }
    },

    provider: {
      id: ID,
      async models(provider, { auth } = {}) {
        // Three consumer routing modes (auto, quick, thinking); the catalog is static.
        void provider
        void auth
        return modelRows({ url: CHAT_BASE, npm: NPM })
      },
    },

    auth: {
      provider: ID,
      maxConcurrency: 1,
      methods: [
        {
          type: "api",
          label: "Import Microsoft 365 Copilot sign-in JSON",
          prompts: [
            {
              type: "text",
              key: "bundle",
              message: "Sign-in bundle JSON: {refresh_token, email, object_id, tenant_id}",
            },
          ],
          async authorize(inputs = {}) {
            const raw = typeof inputs === "string" ? inputs : inputs?.bundle ?? inputs?.key ?? inputs
            const parsed = parseBundle(typeof raw === "string" ? raw : JSON.stringify(raw ?? {}))
            const meta = inputs && typeof inputs === "object" ? inputs : {}
            const creds = {
              refresh_token: clean(parsed.refresh_token),
              email: clean(parsed.email || meta.email),
              oid: clean(parsed.object_id || meta.object_id || meta.objectId),
              tenant: clean(parsed.tenant_id || meta.tenant_id) || DEFAULT_SUBSTRATE_TENANT,
            }
            if (!creds.refresh_token || !creds.email || !creds.oid) {
              return {
                type: "failed",
                error: "refresh_token, email, and object_id are required in the sign-in bundle",
              }
            }
            try {
              const fresh = await exchangeRefreshToken(creds.refresh_token, { fetchImpl })
              const rotated = { ...creds, refresh_token: fresh.refreshToken }
              tokenStore.seed(rotated, fresh)
              try {
                await fetchUsage({ token: fresh.accessToken, fetchImpl })
              } catch (error) {
                if (error?.status === 401) {
                  return { type: "failed", error: "Microsoft rejected this account's token. Sign in again." }
                }
              }
              return {
                type: "success",
                key: bundleKey(rotated),
                accountId: rotated.oid,
                metadata: { email: rotated.email, oid: rotated.oid, tenant: rotated.tenant },
              }
            } catch (error) {
              return { type: "failed", error: `Sign-in verification failed: ${error?.message ?? String(error)}` }
            }
          },
        },
      ],

      async loader(getAuth) {
        return {
          baseURL: CHAT_BASE,
          apiKey: "",
          async fetch(input, init) {
            const request = new Request(input, init)
            try {
              const url = new URL(request.url)
              if (request.method !== "POST" || !url.pathname.endsWith("/chat/completions")) {
                throw new CopilotError(`m365-copilot: ${request.method} ${url.pathname} is not served by this provider`, {
                  status: 404,
                  code: "not_found",
                })
              }
              const account = accountsOf(await getAuth())[0]
              if (!account) {
                throw new CopilotError("m365-copilot: not signed in", {
                  status: 401,
                  code: "not_signed_in",
                  signIn: "expired",
                })
              }
              let body
              try {
                body = await request.json()
              } catch {
                throw new CopilotError("m365-copilot: request body is not JSON", { status: 400, code: "bad_request" })
              }
              const requested = clean(body?.model).replace(new RegExp(`^${ID}/`), "")
              const model = requested || DEFAULT_MODEL_ID
              if (!Object.prototype.hasOwnProperty.call(MODEL_TONES, model)) {
                throw new CopilotError(
                  `m365-copilot: model ${JSON.stringify(body?.model)} is not available (available: ${Object.keys(MODEL_TONES).join(", ")})`,
                  { status: 404, code: "unknown_model" },
                )
              }
              const tone = MODEL_TONES[model]
              const { text, images, promptChars } = flattenMessages(body?.messages)
              const creds = { ...account.creds }
              const onRotate = (updated) => persistAuth(getAuth, account.auth, updated)
              const signal = request.signal
              if (body?.stream === true) {
                return streamResponse({
                  model,
                  promptChars,
                  run: (onDelta) =>
                    executeTurn({ creds, onRotate, images, text, tone, signal, onDelta }),
                })
              }
              const result = await executeTurn({ creds, onRotate, images, text, tone, signal })
              return Response.json(completionBody(model, result.text, promptChars))
            } catch (error) {
              return errorResponse(error)
            }
          },
        }
      },

      async usage(getAuth) {
        const account = accountsOf(await getAuth())[0]
        if (!account) return { windows: [] }
        const creds = { ...account.creds }
        const onRotate = (updated) => persistAuth(getAuth, account.auth, updated)
        try {
          let token = await tokenStore.get(creds, { onRotate })
          let metering
          try {
            metering = await fetchUsage({ token, fetchImpl })
          } catch (error) {
            if (error?.status !== 401) throw error
            token = await tokenStore.get(creds, { force: true, onRotate })
            metering = await fetchUsage({ token, fetchImpl })
          }
          return usageWindows(metering, { accountId: creds.oid })
        } catch (error) {
          return {
            error: error?.message ?? String(error),
            ...(error?.signIn ? { signIn: error.signIn } : {}),
            windows: [],
          }
        }
      },
    },
  }
}

// ---- OpenAI shapes ------------------------------------------------------

function chunkLine(model, delta, { finish = null } = {}) {
  return `data: ${JSON.stringify({
    id: `chatcmpl-m365-${Date.now().toString(36)}`,
    object: "chat.completion.chunk",
    created: Math.floor(Date.now() / 1000),
    model,
    choices: [{ index: 0, delta, finish_reason: finish }],
  })}\n\n`
}

function estimateTokens(chars) {
  return Math.max(1, Math.ceil(chars / 4))
}

function completionBody(model, text, promptChars) {
  const promptTokens = estimateTokens(promptChars)
  const completionTokens = estimateTokens(text.length)
  return {
    id: `chatcmpl-m365-${Date.now().toString(36)}`,
    object: "chat.completion",
    created: Math.floor(Date.now() / 1000),
    model,
    choices: [{ index: 0, message: { role: "assistant", content: text }, finish_reason: "stop" }],
    usage: {
      prompt_tokens: promptTokens,
      completion_tokens: completionTokens,
      total_tokens: promptTokens + completionTokens,
    },
  }
}

function streamResponse({ model, promptChars, run }) {
  const encoder = new TextEncoder()
  return new Response(
    new ReadableStream({
      async start(controller) {
        let closed = false
        const send = (text) => {
          if (closed) return
          try {
            controller.enqueue(encoder.encode(text))
          } catch {
            closed = true
          }
        }
        let started = false
        try {
          await run((delta) => {
            if (!delta) return
            if (!started) {
              send(chunkLine(model, { role: "assistant", content: "" }))
              started = true
            }
            send(chunkLine(model, { content: delta }))
          })
          if (!started) send(chunkLine(model, { role: "assistant", content: "" }))
          send(chunkLine(model, {}, { finish: "stop" }))
          send("data: [DONE]\n\n")
        } catch (error) {
          send(
            `data: ${JSON.stringify({
              error: { message: error?.message ?? String(error), type: "m365_copilot_error" },
            })}\n\n`,
          )
          send("data: [DONE]\n\n")
        } finally {
          closed = true
          try {
            controller.close()
          } catch {
            /* already closed */
          }
        }
      },
    }),
    {
      status: 200,
      headers: {
        "content-type": "text/event-stream; charset=utf-8",
        "cache-control": "no-cache",
        "x-accel-buffering": "no",
      },
    },
  )
}

function errorResponse(error) {
  const status = Number.isFinite(error?.status) ? error.status : 502
  const headers = { "content-type": "application/json" }
  if (error?.signIn) headers["x-magpie-sign-in"] = error.signIn
  const passthrough = PASS_THROUGH.has(status)
  return new Response(
    JSON.stringify({
      error: {
        message: error?.message ?? String(error),
        type: error?.signIn ? "authentication_error" : "m365_copilot_error",
        ...(error?.code !== undefined ? { code: error.code } : {}),
      },
    }),
    { status: passthrough ? status : 502, headers },
  )
}

export const M365CopilotPlugin = async (input = {}) => createPlugin(input)

export const _internal = {
  createPlugin,
  accountsOf,
  chunkLine,
  completionBody,
  errorResponse,
  randomUUID,
}

export default { id: ID, server: M365CopilotPlugin }
