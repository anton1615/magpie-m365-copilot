// OpenAI tools -> prompt-injected tool schema, and model JSON -> OpenAI
// tool_calls. The upstream ChatHub has no native tool-call shape, so the
// plugin asks the model to reply with a single JSON object (or an array of
// them) and translates that into the OpenAI response contract.

import { randomUUID } from "node:crypto"
import { clean } from "./creds.mjs"

function normalizeTool(tool) {
  if (!tool || typeof tool !== "object" || Array.isArray(tool)) return null
  if (tool.type && tool.type !== "function") return null
  const fn = tool.function && typeof tool.function === "object" ? tool.function : tool
  const name = clean(fn.name)
  if (!name) return null
  const description = clean(fn.description)
  const parameters =
    fn.parameters && typeof fn.parameters === "object" && !Array.isArray(fn.parameters)
      ? fn.parameters
      : { type: "object", properties: {} }
  return { name, description, parameters }
}

function choiceOf(toolChoice) {
  if (typeof toolChoice === "string") {
    if (toolChoice === "none") return { disabled: true }
    if (toolChoice === "required" || toolChoice === "any") return { required: true }
    return {}
  }
  if (toolChoice && typeof toolChoice === "object") {
    if (toolChoice.type === "none") return { disabled: true }
    const fn = toolChoice.function && typeof toolChoice.function === "object" ? toolChoice.function : toolChoice
    const name = clean(fn.name)
    if (name) return { required: true, name }
  }
  return {}
}

function toolInstruction(specs, { required = false, forcedName = null } = {}) {
  const definitions = specs.map(({ name, description, parameters }) => ({
    name,
    description,
    parameters,
  }))
  const lines = [
    "You have access to the following tools. Tool definitions (JSON Schema):",
    JSON.stringify(definitions),
    "",
    "Tool-call rules:",
    '- If a tool is needed, reply with ONLY one JSON object {"name":"<tool name>","arguments":{...}} and nothing else. Do not use markdown fences.',
    "- arguments must be a JSON object matching that tool's parameters schema: include required fields, use correct JSON types, and do not add fields the schema does not define.",
    "- If multiple tools are required in the same turn, reply with a JSON array of such objects.",
    "- If no tool is needed, reply normally in plain text without a JSON tool object.",
    "- If a tool can answer the request, call it instead of saying you cannot access or verify the data.",
    "- If the transcript already contains a tool result for a call, use that result and do not call that same tool again.",
    "- Do not use built-in tools (web search, code interpreter, files) in place of these tool calls.",
  ]
  if (forcedName) lines.push(`- You must call the tool "${forcedName}" in this turn.`)
  else if (required) lines.push("- You must call at least one of the tools in this turn.")
  return lines.join("\n")
}

// resolveTools turns the OpenAI tools/tool_choice fields into the prompt
// block and the set of allowed function names. Disabled or empty tools leave
// the prompt unchanged.
export function resolveTools(tools, toolChoice) {
  const all = Array.isArray(tools) ? tools.map(normalizeTool).filter(Boolean) : []
  const byName = new Map()
  for (const tool of all) byName.set(tool.name, tool)
  let specs = [...byName.values()]
  const choice = choiceOf(toolChoice)
  if (!specs.length || choice.disabled) {
    return { enabled: false, specs: [], names: new Set(), instruction: "", required: false, forcedName: null }
  }
  let forcedName = null
  if (choice.name) {
    const selected = byName.get(choice.name)
    if (!selected) {
      return { enabled: false, specs: [], names: new Set(), instruction: "", required: false, forcedName: null }
    }
    forcedName = choice.name
    specs = [selected]
  }
  return {
    enabled: true,
    specs,
    names: new Set(specs.map((tool) => tool.name)),
    instruction: toolInstruction(specs, { required: Boolean(choice.required), forcedName }),
    required: Boolean(choice.required),
    forcedName,
  }
}

function callId() {
  return `call_${randomUUID().replace(/-/g, "").slice(0, 24)}`
}

function parseArguments(value) {
  let args = value
  if (typeof args === "string") {
    try {
      args = JSON.parse(args)
    } catch {
      return null
    }
  }
  if (args === undefined || args === null) return {}
  if (typeof args !== "object" || Array.isArray(args)) return null
  return args
}

// parseToolCalls returns normalized calls only when the whole reply is the
// requested JSON object/array and every call names an allowed tool with an
// object arguments value. Anything else is normal assistant text.
export function parseToolCalls(text, names) {
  const allowed = names instanceof Set ? names : new Set(names || [])
  if (!allowed.size) return null
  let cleaned = String(text ?? "").trim()
  const fenced = /^```(?:json)?\s*([\s\S]*?)\s*```$/i.exec(cleaned)
  if (fenced) cleaned = fenced[1].trim()
  if (!cleaned.startsWith("{") && !cleaned.startsWith("[")) return null
  let parsed
  try {
    parsed = JSON.parse(cleaned)
  } catch {
    return null
  }
  if (parsed && !Array.isArray(parsed) && typeof parsed === "object" && Array.isArray(parsed.tool_calls)) {
    parsed = parsed.tool_calls
  }
  const items = Array.isArray(parsed) ? parsed : [parsed]
  if (items.length === 0) return null
  const calls = []
  for (const item of items) {
    if (!item || typeof item !== "object" || Array.isArray(item)) return null
    const fn = item.function && typeof item.function === "object" ? item.function : item
    const name = clean(fn.name)
    if (!name || !allowed.has(name)) return null
    const args = parseArguments(fn.arguments ?? fn.args ?? fn.input)
    if (!args) return null
    calls.push({ id: callId(), name, arguments: args })
  }
  return calls
}

export function toOpenAIToolCalls(calls) {
  return calls.map((call) => ({
    id: call.id || callId(),
    type: "function",
    function: {
      name: call.name,
      arguments: JSON.stringify(call.arguments ?? {}),
    },
  }))
}

export const _internal = { normalizeTool, toolInstruction, callId, parseArguments }
