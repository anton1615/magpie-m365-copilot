# ADR 0003: Prompt-injected tool calls

## Context

ChatHub has no native OpenAI tool-call frame. The model can follow a JSON tool
protocol well when schemas and output rules are supplied in the prompt: a
2026-12-26 probe across 6 simple schemas passed 24/24 observations across the
three routing modes, though the modes produced byte-identical results.

## Decision

- The plugin accepts `tools` and `tool_choice` and normalizes function schemas.
- Tool definitions and rules are prepended to the flattened transcript as a
  `System:` block and restated as a compact `System: Tool reminder for this
  reply` block after the transcript. The closing reminder preserves guideline
  adherence in long advisor contexts and names tools that must be called to
  deliver/report results. `tool_choice: "none"` skips both blocks;
  `"required"` and a named function choice add an explicit requirement.
- Tool-enabled replies use a strict JSON envelope: `{name, arguments}` (or an
  array of them) calls tools; `{name: null, content}` carries a normal text
  answer so the model always emits JSON while tools are present. Content
  envelopes are unwrapped before returning to the OpenAI client.
- Valid calls become OpenAI `tool_calls` with `finish_reason: "tool_calls"`.
  Malformed JSON or unknown tool names fall back to ordinary assistant text.
- Streaming requests with tools buffer the upstream turn, then emit
  `delta.tool_calls` chunks and `finish_reason: "tool_calls"`, or one content
  chunk and `finish_reason: "stop"` for a normal reply.
- Assistant `tool_calls` and `role: "tool"` messages are folded into later
  transcripts as `[tool_call ...]` and `Tool (call_id=...): ...`.

## Consequences

- Tool calling relies on model instruction-following, not upstream validation;
  malformed or unknown-tool JSON falls back to text.
- Tool-enabled requests lose live token streaming because the full reply is
  needed to distinguish a tool call from text.
- Multiple calls in one turn are supported when the model returns an array.
