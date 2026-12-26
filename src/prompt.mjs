// OpenAI chat/completions messages -> one Copilot prompt + image attachments.
//
// The Copilot web chat keeps its own conversation history server-side and
// takes one user message per turn. To honor the OpenAI contract, which sends
// the whole message list each time, a multi-message request is flattened into
// a role-labelled transcript and sent in a fresh conversation. A single user
// message is sent verbatim.
//
// Images are taken from the last user message. Earlier images cannot be
// re-uploaded per turn without changing their meaning, so they are noted as
// omitted.

import { CopilotError, clean } from "./creds.mjs"

const DEFAULT_MAX_IMAGE_BYTES = 15 * 1024 * 1024

function partsOf(content) {
  if (typeof content === "string") return { text: content, images: [] }
  if (!Array.isArray(content)) return { text: "", images: [] }
  const texts = []
  const images = []
  for (const part of content) {
    if (!part || typeof part !== "object") continue
    const type = String(part.type || "")
    if (type === "text" || type === "input_text" || type === "output_text") {
      if (typeof part.text === "string") texts.push(part.text)
      continue
    }
    if (type === "image_url" || type === "input_image" || type === "image") {
      const candidate = part.image_url ?? part.url ?? part.data_url ?? part.source?.url
      const url = typeof candidate === "string" ? candidate : candidate?.url
      if (typeof url === "string" && url.trim()) {
        images.push({ url: url.trim(), fileName: clean(part.fileName ?? part.filename ?? part.name) })
      }
      continue
    }
    if (typeof part.text === "string") texts.push(part.text)
  }
  return { text: texts.join("\n"), images }
}

function roleLabel(role) {
  switch (String(role || "user").toLowerCase()) {
    case "system":
      return "System"
    case "developer":
      return "Developer"
    case "assistant":
      return "Assistant"
    case "tool":
    case "function":
      return "Tool"
    default:
      return "User"
  }
}

function toolCallText(tc) {
  const fn = tc?.function && typeof tc.function === "object" ? tc.function : tc
  const id = clean(tc?.id)
  const name = clean(fn?.name)
  let args = fn?.arguments ?? fn?.args ?? fn?.input ?? {}
  if (typeof args !== "string") {
    try {
      args = JSON.stringify(args ?? {})
    } catch {
      args = "{}"
    }
  }
  return `[tool_call${id ? ` id=${id}` : ""}${name ? ` name=${name}` : ""} arguments=${args}]`
}

export function flattenMessages(messages, { toolInstruction = "", toolReminder = "" } = {}) {
  if (!Array.isArray(messages) || messages.length === 0) {
    throw new CopilotError("m365-copilot: no messages were sent", { status: 400, code: "bad_request" })
  }
  let lastUserIndex = -1
  for (let i = messages.length - 1; i >= 0; i--) {
    if (String(messages[i]?.role || "").toLowerCase() === "user") {
      lastUserIndex = i
      break
    }
  }
  if (lastUserIndex < 0) lastUserIndex = messages.length - 1

  const parsed = messages.map((m) => {
    const role = String(m?.role || "user").toLowerCase()
    const parts = partsOf(m?.content)
    const toolCalls = Array.isArray(m?.tool_calls)
      ? m.tool_calls.filter((tc) => tc && typeof tc === "object").map(toolCallText)
      : []
    const toolCallId = clean(m?.tool_call_id ?? m?.toolCallId)
    return { role, text: parts.text, images: parts.images, toolCalls, toolCallId }
  })

  const images = parsed[lastUserIndex].images.map((img, i) => ({
    url: img.url,
    fileName: img.fileName || `image-${i + 1}`,
  }))

  if (!toolInstruction && !toolReminder && parsed.length === 1 && parsed[0].role === "user" && !parsed[0].toolCalls.length) {
    const text = parsed[0].text
    return { text, images, hadHistory: false, promptChars: text.length }
  }

  const lines = []
  if (toolInstruction) lines.push(`System: ${toolInstruction}`)
  for (let i = 0; i < parsed.length; i++) {
    const entry = parsed[i]
    let text = entry.text
    if (entry.images.length && i !== lastUserIndex) {
      const marker = entry.images.map((_, n) => `[image ${n + 1} omitted]`).join(" ")
      text = text ? `${text}\n${marker}` : marker
    }
    if (entry.toolCalls.length) {
      const callLines = entry.toolCalls.join("\n")
      text = text ? `${text}\n${callLines}` : callLines
    }
    if (!text && !(i === lastUserIndex && images.length)) continue
    const label =
      entry.role === "tool" && entry.toolCallId ? `Tool (call_id=${entry.toolCallId})` : roleLabel(entry.role)
    lines.push(`${label}: ${text}`)
  }
  // Tool rules at both ends keep long transcripts from burying the output
  // contract, especially for advisor/reviewer sessions.
  if (toolReminder) lines.push(`System: ${toolReminder}`)
  const text = lines.join("\n\n")
  return { text, images, hadHistory: true, promptChars: text.length }
}

function sniffMime(bytes) {
  if (bytes.length >= 8 && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) return "image/png"
  if (bytes.length >= 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) return "image/jpeg"
  if (bytes.length >= 6 && bytes.subarray(0, 4).toString("latin1") === "GIF8") return "image/gif"
  if (
    bytes.length >= 12 &&
    bytes.subarray(0, 4).toString("latin1") === "RIFF" &&
    bytes.subarray(8, 12).toString("latin1") === "WEBP"
  ) {
    return "image/webp"
  }
  return ""
}

function extOfMime(mime) {
  const sub = clean(mime).split("/")[1]?.split(";")[0]?.split("+")[0]?.toLowerCase()
  if (sub === "jpeg") return "jpg"
  return sub && /^[a-z0-9]{2,5}$/.test(sub) ? sub : "png"
}

function withExtension(name, mime) {
  const cleanName = clean(name)
  if (cleanName && /\.[a-z0-9]{2,5}$/i.test(cleanName)) return cleanName
  return `${cleanName || "image"}.${extOfMime(mime)}`
}

// resolveImage turns an OpenAI image part URL into the data URL UploadFile
// expects. Remote URLs are fetched here; only image payloads up to maxBytes
// are accepted.
export async function resolveImage(image, { fetchImpl = globalThis.fetch, maxBytes = DEFAULT_MAX_IMAGE_BYTES } = {}) {
  const url = clean(image?.url)
  if (!url) throw new CopilotError("m365-copilot: image part has no URL", { status: 400, code: "bad_image" })
  const fallbackName = clean(image?.fileName) || "image.png"
  if (url.startsWith("data:")) {
    const match = /^data:([^;,]+)?((?:;[^,]*)?),(.*)$/s.exec(url)
    const mime = clean(match?.[1]).toLowerCase()
    if (!match || !mime.startsWith("image/")) {
      throw new CopilotError("m365-copilot: only image data URLs are supported", { status: 400, code: "bad_image" })
    }
    const isBase64 = /;base64/i.test(match[2] || "")
    const encoded = match[3] || ""
    const bytes = isBase64 ? Math.floor((encoded.length * 3) / 4) : encoded.length
    if (bytes > maxBytes) {
      throw new CopilotError(`m365-copilot: image is larger than ${maxBytes} bytes`, { status: 400, code: "image_too_large" })
    }
    return { dataUrl: url, fileName: withExtension(image?.fileName || fallbackName, mime), mime }
  }
  if (/^https?:\/\//i.test(url)) {
    const res = await fetchImpl(url, { redirect: "follow", signal: AbortSignal.timeout?.(30_000) })
    if (!res.ok) throw new CopilotError(`m365-copilot: could not fetch image (HTTP ${res.status})`, { status: 400, code: "image_fetch" })
    const buf = Buffer.from(await res.arrayBuffer())
    if (buf.length > maxBytes) {
      throw new CopilotError(`m365-copilot: image is larger than ${maxBytes} bytes`, { status: 400, code: "image_too_large" })
    }
    const headerMime = clean((res.headers.get("content-type") || "").split(";")[0]).toLowerCase()
    const mime = headerMime.startsWith("image/") ? headerMime : sniffMime(buf)
    if (!mime) throw new CopilotError("m365-copilot: fetched URL is not an image", { status: 400, code: "bad_image" })
    const name = withExtension(image?.fileName || fallbackName, mime)
    return { dataUrl: `data:${mime};base64,${buf.toString("base64")}`, fileName: name, mime }
  }
  throw new CopilotError("m365-copilot: image URL must be data: or http(s)", { status: 400, code: "bad_image" })
}

export const _internal = { partsOf, sniffMime }
