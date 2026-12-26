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
    '- Always reply with exactly one JSON object and nothing else. Do not use markdown fences or add text outside the JSON.',
    '- To call one tool: {"name":"<tool name>","arguments":{...}}.',
    "- To call multiple tools in the same turn: a JSON array of those objects.",
    '- When no tool is needed: {"name":null,"content":"<your normal answer>"}.',
    "- arguments must be a JSON object matching that tool's parameters schema: include required fields, use correct JSON types, and do not add fields the schema does not define.",
    "- If a tool can answer the request, call it instead of saying you cannot access or verify the data.",
    "- If the system or conversation instructions require reporting, notifying, or advising through a tool (for example `advise`), you MUST call that tool; plain text is not delivered in that mode.",
    '- If the transcript already contains a tool result for a call, answer with {"name":null,"content":"..."} using that result; do not call that same tool again.',
    "- Do not use built-in tools (web search, code interpreter, files) in place of these tool calls.",
  ]
  if (forcedName) lines.push(`- You must call the tool "${forcedName}" in this turn.`)
  else if (required) lines.push("- You must call at least one of the tools in this turn.")
  return lines.join("\n")
}

function toolReminder(specs, { required = false, forcedName = null } = {}) {
  const lines = [
    "Tool reminder for this reply (highest priority):",
    "- Reply with exactly one JSON object and nothing else.",
    `- Available tools: ${specs.map((tool) => tool.name).join(", ")}.`,
    '- Call a tool with {"name":"<tool>","arguments":{...}}; use an array for multiple calls.',
    "- If the instructions require a tool call to deliver or report a result (for example `advise`), use that tool call; prose is not delivered.",
    '- Only when no tool applies: {"name":null,"content":"<answer>"}.',
  ]
  if (forcedName) lines.push(`- Required tool: ${forcedName}.`)
  else if (required) lines.push("- At least one tool call is required.")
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
    return { enabled: false, specs: [], names: new Set(), instruction: "", reminder: "", required: false, forcedName: null }
  }
  let forcedName = null
  if (choice.name) {
    const selected = byName.get(choice.name)
    if (!selected) {
      return { enabled: false, specs: [], names: new Set(), instruction: "", reminder: "", required: false, forcedName: null }
    }
    forcedName = choice.name
    specs = [selected]
  }
  const required = Boolean(choice.required)
  return {
    enabled: true,
    specs,
    names: new Set(specs.map((tool) => tool.name)),
    instruction: toolInstruction(specs, { required, forcedName }),
    reminder: toolReminder(specs, { required, forcedName }),
    required,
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

function validateCalls(items, allowed) {
  if (!Array.isArray(items) || items.length === 0) return null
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

// parseToolReply turns a tool-enabled reply into either tool calls or plain
// assistant text. The model is asked to always return a JSON envelope:
//   {"name":"tool","arguments":{...}} | [ {name,arguments}, ... ]
//   {"name":null,"content":"answer"}
// Invalid or unrecognized JSON falls back to the raw assistant text.
export function parseToolReply(text, names) {
  const allowed = names instanceof Set ? names : new Set(names || [])
  if (!allowed.size) return { calls: [], text: String(text ?? "") }
  const raw = String(text ?? "")
  let cleaned = raw.trim()
  const fenced = /^```(?:json)?\s*([\s\S]*?)\s*```$/i.exec(cleaned)
  if (fenced) cleaned = fenced[1].trim()
  if (!cleaned.startsWith("{") && !cleaned.startsWith("[")) return { calls: [], text: raw }
  let parsed
  try {
    parsed = JSON.parse(cleaned)
  } catch {
    return { calls: [], text: raw }
  }
  if (Array.isArray(parsed)) {
    const calls = validateCalls(parsed, allowed)
    return calls ? { calls, text: "" } : { calls: [], text: raw }
  }
  if (!parsed || typeof parsed !== "object") return { calls: [], text: raw }
  if (Array.isArray(parsed.tool_calls)) {
    const calls = validateCalls(parsed.tool_calls, allowed)
    return calls ? { calls, text: "" } : { calls: [], text: raw }
  }
  if ((parsed.name === null || parsed.name === undefined) && typeof parsed.content === "string") {
    return { calls: [], text: parsed.content }
  }
  const calls = validateCalls([parsed], allowed)
  return calls ? { calls, text: "" } : { calls: [], text: raw }
}

export function parseToolCalls(text, names) {
  const reply = parseToolReply(text, names)
  return reply.calls.length ? reply.calls : null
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
