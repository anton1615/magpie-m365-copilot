import { describe, expect, test } from "bun:test"
import { createPlugin, M365CopilotPlugin } from "../index.mjs"
import {
  buildChatRequest,
  buildChatUrl,
  createAnswerAccumulator,
  resultError,
  runChatRequest,
  usageWindows,
} from "../src/api.mjs"
import { bundleKey, credsOf, parseBundle } from "../src/creds.mjs"
import { flattenMessages, resolveImage } from "../src/prompt.mjs"
import { CHAT_BASE, NPM, modelRows } from "../src/models.mjs"

function timedWebSocket(script) {
  return class TimedWebSocket {
    static last = null
    constructor(url) {
      this.url = url
      this.closed = false
      this.timers = new Set()
      this.sent = []
      TimedWebSocket.last = this
      script(this)
      queueMicrotask(() => {
        if (!this.closed) this.onopen?.({})
      })
    }
    later(ms, fn) {
      const timer = setTimeout(() => {
        this.timers.delete(timer)
        if (!this.closed) fn()
      }, ms)
      this.timers.add(timer)
    }
    emit(message) {
      if (!this.closed) this.onmessage?.({ data: `${JSON.stringify(message)}\x1e` })
    }
    send(data) {
      this.sent.push(data)
      for (const part of String(data).split("\x1e").filter(Boolean)) {
        let msg
        try {
          msg = JSON.parse(part)
        } catch {
          continue
        }
        if (msg.protocol === "json") {
          queueMicrotask(() => this.emit({}))
        } else if (msg.type === 4 && msg.target === "chat") {
          this.invocationId = msg.invocationId
          this.onChat?.()
        }
      }
    }
    close() {
      if (this.closed) return
      this.closed = true
      for (const timer of this.timers) clearTimeout(timer)
      this.timers.clear()
      this.onclose?.({ code: 1000 })
    }
  }
}

function finishChat(ws, text = "done") {
  ws.emit({
    type: 1,
    target: "update",
    arguments: [{ messages: [{ author: "bot", messageId: "a", text, contentOrigin: "DeepLeo" }] }],
  })
  ws.emit({
    type: 2,
    invocationId: ws.invocationId,
    item: { result: { value: "Success", meteringInformation: [] }, messages: [{ author: "bot", messageId: "a", text }] },
  })
  ws.emit({ type: 3, invocationId: ws.invocationId, error: null })
}

function progressFrame() {
  return {
    type: 1,
    target: "update",
    arguments: [{ messages: [{ author: "bot", messageId: "p", messageType: "Progress", contentType: "EarlyProgress", text: "working" }] }],
  }
}

const BUNDLE = {
  refresh_token: "rt-1",
  email: "m365-test@example.test",
  object_id: "00000000-0000-0000-0000-000000000001",
  tenant_id: "84df9e7f-e9f6-40af-b435-aaaaaaaaaaaa",
}
const PNG = "data:image/png;base64,iVBORw0KGgo="

function json(body, status = 200) {
  return new Response(JSON.stringify(body), { status, headers: { "content-type": "application/json" } })
}

function makeFetch({ docId = "doc-1", uploadStatus = 200, usage = null } = {}) {
  const calls = []
  const fetchImpl = async (input, init = {}) => {
    const url = typeof input === "string" ? input : input instanceof URL ? input.href : input.url
    calls.push({ url, init })
    if (url.includes("/oauth2/v2.0/token")) {
      return json({ access_token: "access-1", refresh_token: "rt-2", expires_in: 28800, scope: "sydney" })
    }
    if (url.includes("/UsageStatus")) {
      return json({
        meteringInformation: {
          $values:
            usage ??
            [
              { meteredResource: "CostQuota", totalAllowance: 50, remainingAllowance: 32, resetAt: "2026-12-25T00:00:00+00:00" },
              { meteredResource: "TotalTurnUsage", totalAllowance: 50, remainingAllowance: 45 },
            ],
        },
      })
    }
    if (url.includes("/UploadFile")) {
      if (uploadStatus !== 200) return new Response("rejected", { status: uploadStatus })
      return json({ docId, fileName: "image-1.png", fileType: ".png", result: { value: "Success" } })
    }
    throw new Error(`unexpected fetch ${url}`)
  }
  return { fetchImpl, calls }
}

function chatFrames({ answer = "BANANA", itemValue = "Success", errorCode, message = "failed", includeAnswer = true } = {}) {
  return (request, msg) => {
    const frames = []
    frames.push({
      type: 1,
      target: "update",
      arguments: [{ messages: [{ author: "bot", messageType: "Progress", contentType: "EarlyProgress", text: "Digging in…", messageId: "p" }] }],
    })
    frames.push({
      type: 1,
      target: "update",
      arguments: [{ messages: [{ author: "bot", messageType: "ChatName", text: request.message.text, messageId: "n" }] }],
    })
    if (includeAnswer) {
      frames.push({ type: 1, target: "update", arguments: [{ messages: [{ author: "bot", messageId: "a", text: answer.slice(0, 3), contentOrigin: "DeepLeo" }] }] })
      frames.push({
        type: 1,
        target: "update",
        arguments: [{ cursor: { j: "$['a'].adaptiveCards[0].body[0].text", p: -1 }, messages: [{ author: "bot", messageId: "a", text: answer.slice(0, 3) }] }],
      })
      frames.push({ type: 1, target: "update", arguments: [{ writeAtCursor: answer.slice(3) }] })
      frames.push({ type: 1, target: "update", arguments: [{ messages: [{ author: "bot", messageId: "a", text: answer, contentOrigin: "DeepLeo" }] }] })
      frames.push({ type: 1, target: "update", arguments: [{ messages: [{ author: "bot", messageType: "Internal", text: '{"tokenToEntityMappings":{}}', messageId: "i" }] }] })
    }
    const result = itemValue === "Success" ? { value: "Success", meteringInformation: [{ meteredResource: "CostQuota", totalAllowance: 50, remainingAllowance: 31 }] } : { value: itemValue, errorCode, message }
    const messages = includeAnswer
      ? [
          { author: "user", text: request.message.text },
          { author: "bot", messageType: "InternalLoaderMessage", text: "Working on generating the response.", messageId: "l" },
          { author: "bot", messageId: "a", text: answer, contentOrigin: "DeepLeo" },
          { author: "bot", messageType: "Internal", text: '{"tokenToEntityMappings":{}}', messageId: "i" },
        ]
      : [{ author: "user", text: request.message.text }]
    frames.push({ type: 2, invocationId: msg.invocationId, item: { result, messages } })
    frames.push({ type: 3, invocationId: msg.invocationId, error: null })
    return frames
  }
}

function makeWs(framesFor) {
  return class FakeWebSocket {
    static last = null
    constructor(url) {
      this.url = url
      this.sent = []
      this.closed = false
      FakeWebSocket.last = this
      queueMicrotask(() => this.onopen?.({}))
    }
    send(data) {
      this.sent.push(data)
      for (const part of String(data).split("\x1e").filter(Boolean)) {
        let msg
        try {
          msg = JSON.parse(part)
        } catch {
          continue
        }
        if (msg.protocol === "json") {
          queueMicrotask(() => this.onmessage?.({ data: "{}\x1e" }))
        } else if (msg.type === 4 && msg.target === "chat") {
          this.chatRequest = msg.arguments[0]
          this.invocationId = msg.invocationId
          const frames = framesFor(msg.arguments[0], msg)
          queueMicrotask(() => {
            for (const frame of frames) {
              if (this.closed) return
              this.onmessage?.({ data: (typeof frame === "string" ? frame : JSON.stringify(frame)) + "\x1e" })
            }
          })
        }
      }
    }
    close() {
      if (this.closed) return
      this.closed = true
      this.onclose?.({ code: 1000 })
    }
  }
}

function oauthRecord(overrides = {}) {
  return {
    type: "oauth",
    access: "at-stored",
    refresh: "rt-1",
    expires: Date.now() + 3600_000,
    key: JSON.stringify(BUNDLE),
    accountId: BUNDLE.object_id,
    metadata: { email: BUNDLE.email, oid: BUNDLE.object_id, tenant: BUNDLE.tenant_id },
    ...overrides,
  }
}

function makePlugin({ fetch, frames, uploadStatus, stored } = {}) {
  const record = stored ?? oauthRecord()
  const mock = fetch ?? makeFetch()
  const Plugin = makeWs(frames ?? chatFrames())
  const plugin = createPlugin({ fetchImpl: mock.fetchImpl, WebSocketImpl: Plugin })
  return { plugin, fetch: mock, ws: Plugin, getAuth: async () => record }
}

async function callChat(plugin, getAuth, body) {
  const loader = await plugin.auth.loader(getAuth)
  return loader.fetch(new Request("https://m365-copilot.invalid/v1/chat/completions", {
    method: "POST",
    headers: { "content-type": "application/json" },
    body: JSON.stringify(body),
  }))
}

describe("credentials", () => {
  test("parseBundle accepts JSON strings and raw refresh tokens", () => {
    expect(parseBundle(JSON.stringify(BUNDLE))).toEqual(BUNDLE)
    expect(parseBundle("rt-raw")).toEqual({
      refresh_token: "rt-raw",
      email: "",
      object_id: "",
      tenant_id: "",
    })
    expect(parseBundle("{broken")).toEqual({})
  })

  test("credsOf reads a bundle key or raw key plus metadata", () => {
    expect(credsOf({ key: JSON.stringify(BUNDLE) })).toEqual({
      refresh_token: "rt-1",
      email: BUNDLE.email,
      oid: BUNDLE.object_id,
      tenant: BUNDLE.tenant_id,
    })
    expect(
      credsOf({
        key: "rt-raw",
        metadata: { email: "other@example.test", oid: "oid-9", tenant: "tenant-9" },
      }),
    ).toEqual({ refresh_token: "rt-raw", email: "other@example.test", oid: "oid-9", tenant: "tenant-9" })
    expect(credsOf({ key: "rt-only" })).toBeNull()
    expect(bundleKey({ refresh_token: "rt", email: "e", oid: "o", tenant: "t" })).toBe(
      JSON.stringify({ refresh_token: "rt", email: "e", object_id: "o", tenant_id: "t" }),
    )
  })
})

describe("prompt flattening and images", () => {
  test("single user message passes text through and collects images", () => {
    const out = flattenMessages([
      { role: "user", content: [{ type: "text", text: "What is this?" }, { type: "image_url", image_url: { url: PNG } }] },
    ])
    expect(out.text).toBe("What is this?")
    expect(out.hadHistory).toBe(false)
    expect(out.images).toEqual([{ url: PNG, fileName: "image-1" }])
  })

  test("multi-message requests become a role-labelled transcript; only last user images attach", () => {
    const out = flattenMessages([
      { role: "system", content: "Be terse." },
      { role: "user", content: [{ type: "text", text: "First" }, { type: "image_url", image_url: PNG }] },
      { role: "assistant", content: "Reply" },
      { role: "user", content: [{ type: "text", text: "Second" }, { type: "input_image", image_url: PNG }] },
    ])
    expect(out.hadHistory).toBe(true)
    expect(out.text).toBe(
      "System: Be terse.\n\nUser: First\n[image 1 omitted]\n\nAssistant: Reply\n\nUser: Second",
    )
    expect(out.images).toHaveLength(1)
  })

  test("empty messages fail with 400", () => {
    expect(() => flattenMessages([])).toThrow(/no messages/)
  })

  test("resolveImage accepts image data URLs and rejects non-images and large payloads", async () => {
    const first = await resolveImage({ url: PNG, fileName: "pic" })
    expect(first.mime).toBe("image/png")
    expect(first.fileName).toBe("pic.png")
    await expect(resolveImage({ url: "data:text/plain;base64,aGk=" })).rejects.toMatchObject({ status: 400 })
    await expect(resolveImage({ url: PNG }, { maxBytes: 4 })).rejects.toMatchObject({ code: "image_too_large" })
  })

  test("resolveImage fetches remote images and sniffs MIME", async () => {
    const bytes = Buffer.from("89504e470d0a1a0a", "hex")
    const fetchImpl = async () =>
      new Response(bytes, { status: 200, headers: { "content-type": "application/octet-stream" } })
    const out = await resolveImage({ url: "https://example.test/a" }, { fetchImpl })
    expect(out.mime).toBe("image/png")
    expect(out.fileName).toBe("image.png")
    expect(out.dataUrl.startsWith("data:image/png;base64,")).toBe(true)
  })
})

describe("chat protocol", () => {
  test("buildChatRequest attaches images as message annotations and imageUrl", () => {
    const req = buildChatRequest({
      conversationId: "conv-1",
      text: "What are these?",
      requestId: "req-1",
      images: [
        { docId: "doc-1", fileName: "cat.png", fileType: "png" },
        { docId: "doc-2", fileName: "dog.png", fileType: "png" },
      ],
    })
    expect(req.requestId).toBe("req-1")
    expect(req.traceId).toBe("req-1")
    expect(req.conversationId).toBe("conv-1")
    expect(req.optionsSets).toContain("flux_v3_gptv_enable_upload_multi_image_in_turn_wo_ch")
    expect(req.message.imageUrl).toBe("doc-1")
    expect(req.message.messageAnnotations).toEqual([
      {
        id: "doc-1",
        text: "cat.png",
        messageAnnotationType: "ImageFile",
        messageAnnotationMetadata: { "@type": "File", annotationType: "File", fileType: "png", fileName: "cat.png" },
      },
      {
        id: "doc-2",
        text: "dog.png",
        messageAnnotationType: "ImageFile",
        messageAnnotationMetadata: { "@type": "File", annotationType: "File", fileType: "png", fileName: "dog.png" },
      },
    ])
    expect(req.productThreadType).toBeUndefined()
    expect(req.tone).toBeUndefined()
    const quick = buildChatRequest({ conversationId: "c", text: "t", tone: "Chat" })
    expect(quick.tone).toBe("Chat")
  })

  test("buildChatUrl carries the core query parameters and both identities", () => {
    const url = buildChatUrl({
      creds: { oid: BUNDLE.object_id, tenant: BUNDLE.tenant_id },
      token: "tok",
      conversationId: "conv-1",
    })
    const parsed = new URL(url)
    expect(parsed.protocol).toBe("wss:")
    expect(parsed.host).toBe("substrate.office.com")
    expect(parsed.pathname).toBe(
      `/m365Copilot/Chathub/${BUNDLE.object_id}@${BUNDLE.tenant_id}`,
    )
    expect(parsed.searchParams.get("scenario")).toBe("OfficeWebFreeConsumerCopilot")
    expect(parsed.searchParams.get("source")).toBe("officeweb")
    expect(parsed.searchParams.get("product")).toBe("Office")
    expect(parsed.searchParams.get("licenseType")).toBe("Free")
    expect(parsed.searchParams.get("agent")).toBe("web")
    expect(parsed.searchParams.get("XRoutingParameterSessionKey")).toBe(BUNDLE.object_id)
    expect(parsed.searchParams.get("X-SessionId")).toMatch(
      /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/,
    )
    expect(parsed.searchParams.get("access_token")).toBe("tok")
  })

  test("answer accumulator emits initial chunk plus deltas and ignores progress/internal", () => {
    const deltas = []
    const acc = createAnswerAccumulator((d) => deltas.push(d))
    acc.onUpdate({ messages: [{ author: "bot", messageType: "Progress", text: "Digging in…" }] })
    acc.onUpdate({ messages: [{ author: "bot", messageType: "ChatName", text: "question" }] })
    acc.onUpdate({ messages: [{ author: "bot", messageId: "a", text: "The", contentOrigin: "DeepLeo" }] })
    acc.onUpdate({ writeAtCursor: " answer" })
    acc.onUpdate({ messages: [{ author: "bot", messageId: "a", text: "The answer", contentOrigin: "DeepLeo" }] })
    acc.onUpdate({ messages: [{ author: "bot", messageType: "Internal", text: "{}" }] })
    expect(deltas.join("")).toBe("The answer")
    expect(deltas).toEqual(["The", " answer"])
    const out = acc.finish({ messages: [{ author: "bot", messageId: "a", text: "The answer", contentOrigin: "DeepLeo" }] })
    expect(out.text).toBe("The answer")
    expect(out.contentOrigin).toBe("DeepLeo")
  })

  test("credsOf prefers the OAuth record's refresh field over a stale key bundle", () => {
    const stale = JSON.stringify({ ...BUNDLE, refresh_token: "rt-spent" })
    expect(credsOf(oauthRecord({ refresh: "rt-current", key: stale }))).toEqual({
      refresh_token: "rt-current",
      email: BUNDLE.email,
      oid: BUNDLE.object_id,
      tenant: BUNDLE.tenant_id,
    })
  })

  test("answer accumulator falls back to the final item when no update was streamed", () => {
    const deltas = []
    const acc = createAnswerAccumulator((d) => deltas.push(d))
    const out = acc.finish({
      messages: [
        { author: "user", text: "q" },
        { author: "bot", messageType: "InternalLoaderMessage", text: "Working on generating the response." },
        { author: "bot", text: "final answer" },
      ],
    })
    expect(out.text).toBe("final answer")
    expect(deltas).toEqual(["final answer"])
  })

  test("resultError maps upstream values and challenge codes", () => {
    expect(resultError({ value: "Success" })).toBeNull()
    expect(resultError({ value: "InvalidRequest", message: "bad" })).toMatchObject({ status: 400 })
    expect(resultError({ value: "UnauthorizedRequest", errorCode: "ChallengeProofRequired" })).toMatchObject({
      status: 403,
    })
    expect(resultError({ value: "Throttled" })).toMatchObject({ status: 429 })
    expect(resultError({ value: "OutOfCredits" })).toMatchObject({ status: 429 })
    expect(resultError({ value: "MeteringOutOfCredits" })).toMatchObject({ status: 429 })
    expect(resultError({ value: "InvalidSession" })).toMatchObject({ status: 401, signIn: "expired" })
  })

  test("usageWindows reads CostQuota and TotalTurnUsage", () => {
    const out = usageWindows([
      { meteredResource: "CostQuota", totalAllowance: 50, remainingAllowance: 32, resetAt: "2026-12-25T00:00:00+00:00" },
      { meteredResource: "TotalTurnUsage", totalAllowance: 50, remainingAllowance: 45 },
    ], { accountId: "oid" })
    expect(out.plan).toBe("Microsoft 365 Copilot (Free)")
    expect(out.accountId).toBe("oid")
    expect(out.windows[0]).toMatchObject({ name: "Copilot credits (daily)", amount: 18, limit: 50, display: "32/50 left" })
    expect(out.windows[1]).toMatchObject({ name: "Daily turns", amount: 5, limit: 50, display: "45/50 left" })
  })
})

describe("plugin", () => {
  test("config and provider.models expose auto/quick/thinking with pinned api ids", async () => {
    const { plugin } = makePlugin()
    const cfg = {}
    await plugin.config(cfg)
    expect(cfg.provider["m365-copilot"].name).toBe("Microsoft 365 Copilot")
    expect(cfg.provider["m365-copilot"].npm).toBe(NPM)
    expect(cfg.provider["m365-copilot"].api).toBe(CHAT_BASE)
    const rows = modelRows({ url: CHAT_BASE, npm: NPM })
    expect(Object.keys(rows).sort()).toEqual(["auto", "quick", "thinking"])
    for (const id of ["auto", "quick", "thinking"]) {
      expect(rows[id].id).toBe(id)
      expect(rows[id].api.id).toBe(id)
      expect(rows[id].api.url).toBe(CHAT_BASE)
      expect(rows[id].modalities.input).toEqual(["text", "image"])
      expect(rows[id].capabilities.attachment).toBe(true)
      expect(rows[id].limit).toEqual({ context: 200000, output: 8192 })
    }
    expect(rows.quick.reasoning).toBe(false)
    expect(rows.thinking.reasoning).toBe(true)
    expect(await plugin.provider.models({ models: rows }, { auth: { type: "api", key: JSON.stringify(BUNDLE) } })).toEqual(rows)
  })

  test("authorize exchanges the refresh token, rotates it into the returned key, and verifies usage", async () => {
    const { plugin, fetch } = makePlugin()
    const result = await plugin.auth.methods[0].authorize({ bundle: JSON.stringify(BUNDLE) })
    expect(result.type).toBe("success")
    expect(result.accountId).toBe(BUNDLE.object_id)
    expect(result.metadata).toEqual({ email: BUNDLE.email, oid: BUNDLE.object_id, tenant: BUNDLE.tenant_id })
    expect(result.access).toBe("access-1")
    expect(result.refresh).toBe("rt-2")
    expect(result.expires).toBeGreaterThan(Date.now())
    expect(JSON.parse(result.key)).toEqual({ ...BUNDLE, refresh_token: "rt-2" })
    const tokenCall = fetch.calls.find((c) => c.url.includes("/oauth2/v2.0/token"))
    expect(tokenCall.url).toContain("brk_client_id=4765445b-32c6-49b0-83e6-1d93765276ca")
    expect(tokenCall.url).toContain("brk_redirect_uri=https")
    expect(String(tokenCall.init.body)).toContain("grant_type=refresh_token")
    expect(String(tokenCall.init.body)).toContain("refresh_token=rt-1")
    expect(fetch.calls.some((c) => c.url.includes("/UsageStatus"))).toBe(true)
  })

  test("authorize rejects incomplete bundles", async () => {
    const { plugin } = makePlugin()
    const result = await plugin.auth.methods[0].authorize({ bundle: JSON.stringify({ refresh_token: "rt" }) })
    expect(result.type).toBe("failed")
  })

  test("non-streaming chat uploads the image, streams via SignalR internally with the stored access token, and returns OpenAI JSON", async () => {
    const { plugin, getAuth, fetch, ws } = makePlugin()
    const response = await callChat(plugin, getAuth, {
      model: "auto",
      messages: [
        {
          role: "user",
          content: [
            { type: "text", text: "What is in this image?" },
            { type: "image_url", image_url: { url: PNG } },
          ],
        },
      ],
    })
    expect(response.status).toBe(200)
    const body = await response.json()
    expect(body.object).toBe("chat.completion")
    expect(body.model).toBe("auto")
    expect(body.choices[0].message).toEqual({ role: "assistant", content: "BANANA" })
    expect(body.choices[0].finish_reason).toBe("stop")

    expect(fetch.calls.some((c) => c.url.includes("/oauth2/v2.0/token"))).toBe(false)
    const uploadCall = fetch.calls.find((c) => c.url.includes("/UploadFile"))
    expect(uploadCall).toBeTruthy()
    expect(uploadCall.init.headers.authorization).toBe("Bearer at-stored")
    expect(uploadCall.init.body.get("scenario")).toBe("UploadImage")
    expect(uploadCall.init.body.get("FileBase64")).toBe(PNG)
    expect(uploadCall.init.body.get("optionsSets")).toBe("cwcgptvsan")
    expect(uploadCall.init.headers["x-anchormailbox"]).toBe(`MSA:${BUNDLE.email}`)
    expect(uploadCall.init.headers["x-scenario"]).toBe("OfficeWebFreeConsumerCopilot")

    const wsInstance = ws.last
    expect(wsInstance.url).toContain(`Chathub/${BUNDLE.object_id}@${BUNDLE.tenant_id}`)
    expect(wsInstance.chatRequest.message.text).toBe("What is in this image?")
    expect(wsInstance.chatRequest.message.imageUrl).toBe("doc-1")
    expect(wsInstance.chatRequest.message.messageAnnotations).toHaveLength(1)
    expect(wsInstance.chatRequest.message.messageAnnotations[0]).toMatchObject({
      id: "doc-1",
      text: "image-1.png",
      messageAnnotationType: "ImageFile",
    })
    expect(wsInstance.chatRequest.conversationId).not.toBe(BUNDLE.object_id)
  })

  test("model modes send the web client's explicit tone values", async () => {
    for (const [model, tone] of [
      ["auto", "Magic"],
      ["quick", "Chat"],
      ["thinking", "Reasoning"],
    ]) {
      const { plugin, getAuth, ws } = makePlugin()
      const response = await callChat(plugin, getAuth, {
        model,
        messages: [{ role: "user", content: "hi" }],
      })
      expect(response.status).toBe(200)
      expect(ws.last.chatRequest.tone).toBe(tone)
    }
  })

  test("streaming chat emits SSE content chunks, finish_reason, and [DONE]", async () => {
    const { plugin, getAuth } = makePlugin()
    const response = await callChat(plugin, getAuth, {
      model: "auto",
      stream: true,
      messages: [{ role: "user", content: "Say BANANA" }],
    })
    expect(response.status).toBe(200)
    expect(response.headers.get("content-type")).toContain("text/event-stream")
    const text = await response.text()
    const lines = text.split("\n").filter((l) => l.startsWith("data: "))
    const chunks = []
    let finished = false
    for (const line of lines) {
      const payload = line.slice(6)
      if (payload === "[DONE]") continue
      const obj = JSON.parse(payload)
      if (obj.choices?.[0]?.delta?.content) chunks.push(obj.choices[0].delta.content)
      if (obj.choices?.[0]?.finish_reason === "stop") finished = true
    }
    expect(chunks.join("")).toBe("BANANA")
    expect(finished).toBe(true)
    expect(text.trim().endsWith("data: [DONE]")).toBe(true)
  })

  test("auth.refresh rotates the refresh token and returns fields magpie saves", async () => {
    const { plugin, fetch } = makePlugin()
    const result = await plugin.auth.refresh(oauthRecord())
    expect(result).toMatchObject({
      access: "access-1",
      refresh: "rt-2",
      accountId: BUNDLE.object_id,
      metadata: { email: BUNDLE.email, oid: BUNDLE.object_id, tenant: BUNDLE.tenant_id },
    })
    expect(result.expires).toBeGreaterThan(Date.now())
    expect(JSON.parse(result.key)).toEqual({ ...BUNDLE, refresh_token: "rt-2" })
    const tokenCall = fetch.calls.find((c) => c.url.includes("/oauth2/v2.0/token"))
    expect(tokenCall.url).toContain("brk_client_id=4765445b-32c6-49b0-83e6-1d93765276ca")
    expect(String(tokenCall.init.body)).toContain("refresh_token=rt-1")
  })

  test("auth.refresh marks a refused sign-in expired", async () => {
    const fetchImpl = async () =>
      json({ error: "invalid_grant", error_description: "AADSTS70000: refresh token has been revoked" }, 400)
    const plugin = createPlugin({ fetchImpl, WebSocketImpl: makeWs(chatFrames()) })
    await expect(plugin.auth.refresh(oauthRecord())).rejects.toMatchObject({ status: 401, signIn: "expired" })
  })

  test("separate oauth accounts use their own stored access tokens", async () => {
    const OTHER = {
      ...BUNDLE,
      refresh_token: "rt-b",
      email: "second@example.test",
      object_id: "00000000-0000-0000-0000-000000000002",
    }
    const fetchA = makeFetch()
    const wsA = makeWs(chatFrames())
    const pluginA = createPlugin({ fetchImpl: fetchA.fetchImpl, WebSocketImpl: wsA })
    let response = await callChat(pluginA, async () => oauthRecord(), {
      model: "auto",
      messages: [{ role: "user", content: "hi A" }],
    })
    expect(response.status).toBe(200)
    expect(fetchA.calls.some((c) => c.url.includes("/oauth2/v2.0/token"))).toBe(false)
    expect(wsA.last.url).toContain("access_token=at-stored")

    const fetchB = makeFetch()
    const wsB = makeWs(chatFrames())
    const pluginB = createPlugin({ fetchImpl: fetchB.fetchImpl, WebSocketImpl: wsB })
    response = await callChat(
      pluginB,
      async () => oauthRecord({ access: "at-other", refresh: "rt-b", key: JSON.stringify(OTHER), accountId: OTHER.object_id, metadata: { email: OTHER.email, oid: OTHER.object_id, tenant: OTHER.tenant_id } }),
      { model: "auto", messages: [{ role: "user", content: "hi B" }] },
    )
    expect(response.status).toBe(200)
    expect(fetchB.calls.some((c) => c.url.includes("/oauth2/v2.0/token"))).toBe(false)
    expect(wsB.last.url).toContain("access_token=at-other")
  })

  test("a legacy api record without access asks to sign in again", async () => {
    const legacy = { type: "api", key: JSON.stringify(BUNDLE), accountId: BUNDLE.object_id, metadata: { email: BUNDLE.email, oid: BUNDLE.object_id, tenant: BUNDLE.tenant_id } }
    const { plugin, fetch } = makePlugin({ stored: legacy })
    const response = await callChat(plugin, async () => legacy, {
      model: "auto",
      messages: [{ role: "user", content: "hi" }],
    })
    expect(response.status).toBe(401)
    expect(response.headers.get("x-magpie-sign-in")).toBe("expired")
    expect(fetch.calls).toHaveLength(0)
  })

  test("an upstream 401 leaves the sign-in for magpie to renew rather than marking it expired", async () => {
    const fetchImpl = async () => new Response("unauthorized", { status: 401 })
    const plugin = createPlugin({ fetchImpl, WebSocketImpl: makeWs(chatFrames()) })
    const response = await callChat(plugin, async () => oauthRecord(), {
      model: "auto",
      messages: [{ role: "user", content: [{ type: "text", text: "describe" }, { type: "image_url", image_url: PNG }] }],
    })
    expect(response.status).toBe(401)
    expect(response.headers.get("x-magpie-sign-in")).toBeNull()
  })

  test("multi-message requests flatten into one transcript and reject unknown models", async () => {
    const { plugin, getAuth, ws } = makePlugin()
    const response = await callChat(plugin, getAuth, {
      model: "m365-copilot/auto",
      messages: [
        { role: "system", content: "Always answer with one word." },
        { role: "user", content: "My name is Ada." },
        { role: "assistant", content: "Hello Ada." },
        { role: "user", content: "What is my name?" },
      ],
    })
    expect(response.status).toBe(200)
    expect(ws.last.chatRequest.message.text).toBe(
      "System: Always answer with one word.\n\nUser: My name is Ada.\n\nAssistant: Hello Ada.\n\nUser: What is my name?",
    )
    const rejected = await callChat(plugin, getAuth, {
      model: "gpt-9",
      messages: [{ role: "user", content: "hi" }],
    })
    expect(rejected.status).toBe(404)
    expect((await rejected.json()).error.code).toBe("unknown_model")
  })

  test("upstream InvalidRequest surfaces as HTTP 400 and RAI upload as HTTP 400", async () => {
    const failing = makePlugin({ frames: chatFrames({ itemValue: "InvalidRequest", errorCode: "MultipleRequestsNotSupported", message: "Sorry" }) })
    const response = await callChat(failing.plugin, failing.getAuth, {
      model: "auto",
      messages: [{ role: "user", content: "hi" }],
    })
    expect(response.status).toBe(400)
    const body = await response.json()
    expect(body.error.code).toBe("MultipleRequestsNotSupported")
    expect(body.error.message).toContain("InvalidRequest")

    const raiFetch = makeFetch({ uploadStatus: 417 })
    const rai = makePlugin({ fetch: raiFetch })
    const raiResponse = await callChat(rai.plugin, rai.getAuth, {
      model: "auto",
      messages: [{ role: "user", content: [{ type: "text", text: "describe" }, { type: "image_url", image_url: PNG }] }],
    })
    expect(raiResponse.status).toBe(400)
    expect((await raiResponse.json()).error.code).toBe("image_rai")
  })

  test("usage reports CostQuota and daily turns from UsageStatus", async () => {
    const { plugin, getAuth } = makePlugin()
    const usage = await plugin.auth.usage(getAuth)
    expect(usage.plan).toBe("Microsoft 365 Copilot (Free)")
    expect(usage.windows).toHaveLength(2)
    expect(usage.windows[0]).toMatchObject({ name: "Copilot credits (daily)", amount: 18, limit: 50, display: "32/50 left" })
  })

  test("default export shape is recognized by the host", () => {
    expect(M365CopilotPlugin).toBeTypeOf("function")
  })
})

describe("chat turn timeouts", () => {
  const creds = { oid: "00000000-0000-0000-0000-000000000001", tenant: "84df9e7f-e9f6-40af-b435-aaaaaaaaaaaa" }
  const request = { conversationId: "00000000-0000-0000-0000-000000000002", requestId: "00000000-0000-0000-0000-000000000003" }
  const run = (WebSocketImpl, timeouts) =>
    runChatRequest({ creds, token: "at-stored", request, WebSocketImpl, timeouts })

  test("a long turn stays alive while progress frames arrive", async () => {
    const WebSocketImpl = timedWebSocket((ws) => {
      ws.onChat = () => {
        ws.later(30, () => ws.emit(progressFrame()))
        ws.later(60, () => ws.emit(progressFrame()))
        ws.later(90, () => ws.emit(progressFrame()))
        ws.later(120, () => ws.emit(progressFrame()))
        ws.later(150, () => finishChat(ws))
      }
    })
    const started = Date.now()
    const result = await run(WebSocketImpl, { idle: 60, max: 1000 })
    expect(result.text).toBe("done")
    expect(Date.now() - started).toBeGreaterThanOrEqual(140)
  })

  test("pings do not keep a silent turn alive", async () => {
    const WebSocketImpl = timedWebSocket((ws) => {
      ws.onChat = () => {
        const ping = () => {
          ws.emit({ type: 6 })
          ws.later(15, ping)
        }
        ws.later(15, ping)
      }
    })
    await expect(run(WebSocketImpl, { idle: 50, max: 1000 })).rejects.toMatchObject({
      status: 504,
      code: "turn_timeout",
    })
  })

  test("trickling progress still hits the turn cap", async () => {
    const WebSocketImpl = timedWebSocket((ws) => {
      ws.onChat = () => {
        const tick = () => {
          ws.emit(progressFrame())
          ws.later(15, tick)
        }
        ws.later(15, tick)
      }
    })
    await expect(run(WebSocketImpl, { idle: 50, max: 100 })).rejects.toMatchObject({
      status: 504,
      code: "turn_timeout",
    })
  })
})
