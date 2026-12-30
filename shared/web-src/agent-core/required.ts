import type { AgentToolCall, AgentToolDef } from './types'

/**
 * The top-level fields the tool's own schema marks required but the call leaves out (null counts as given: for some
 * tools it is a value). Checked before the tool runs, so every add-in answers a forgotten field with its name instead of
 * .NET's "The given key was not present in the dictionary". Fields that depend on a kind/action stay with the C# checks.
 */
export function missingRequired(tools: AgentToolDef[], call: AgentToolCall): string[] {
  const schema = tools.find((t) => t.name === call.name)?.inputSchema as { required?: unknown } | undefined
  if (!schema || !Array.isArray(schema.required)) return []
  const input = call.input && typeof call.input === 'object' ? call.input : {}
  return schema.required.filter((f): f is string => typeof f === 'string' && input[f] === undefined)
}
