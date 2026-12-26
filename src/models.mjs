// Copilot's consumer web client exposes routing modes through the request's
// top-level `tone` field. The web client sends explicit tone strings for all
// three modes: "Magic" (Auto), "Chat" (Quick response) and "Reasoning" (Think
// deeper). Omitting tone is not known to equal Magic, so the plugin always
// sends the explicit value. The model id is the mode name so the plugin
// reports exactly what it asks the upstream for.

export const NPM = "@ai-sdk/openai-compatible"
export const CHAT_BASE = "https://m365-copilot.invalid/v1"
export const DEFAULT_MODEL_ID = "auto"
// Conservative defaults from black-box probes: a 1M-char prompt was processed
// (~150K-250K tokens for prose), 5,000 numbered items completed inline and
// 5,500 were refused. The upstream does not publish exact token limits.
export const DEFAULT_CONTEXT = Number(process.env.M365_COPILOT_CONTEXT || 200000)
export const DEFAULT_OUTPUT = Number(process.env.M365_COPILOT_OUTPUT || 8192)

export const MODEL_NAMES = {
  auto: "Microsoft 365 Copilot (Auto)",
  quick: "Microsoft 365 Copilot (Quick response)",
  thinking: "Microsoft 365 Copilot (Think deeper)",
}

// tone values sent as the upstream request's `tone` field.
export const MODEL_TONES = {
  auto: "Magic",
  quick: "Chat",
  thinking: "Reasoning",
}

export const MODEL_IDS = Object.keys(MODEL_TONES)

export function modelRows(api = { url: CHAT_BASE, npm: NPM }) {
  const out = {}
  for (const id of MODEL_IDS) {
    const reasoning = id === "thinking"
    out[id] = {
      id,
      name: MODEL_NAMES[id] ?? id,
      api: { ...api, id },
      limit: { context: DEFAULT_CONTEXT, output: DEFAULT_OUTPUT },
      tool_call: false,
      reasoning,
      modalities: { input: ["text", "image"], output: ["text"] },
      capabilities: {
        temperature: false,
        reasoning,
        toolcall: false,
        attachment: true,
        input: { text: true, image: true },
        output: { text: true },
      },
    }
  }
  return out
}
