// Puts the approved parts of one tool call back together (see ConfirmRule.split): objects are merged key by key, lists
// are joined, anything else takes the later value. {add_recipients:{bcc:['a']}} + {add_recipients:{bcc:['b'],to:['c']}}
// is {add_recipients:{bcc:['a','b'],to:['c']}}.
export function mergeInputs(parts: Array<Record<string, unknown>>): Record<string, unknown> {
  const out: Record<string, unknown> = {}
  for (const part of parts) {
    for (const [key, value] of Object.entries(part)) {
      const cur = out[key]
      if (Array.isArray(cur) && Array.isArray(value)) out[key] = [...cur, ...value]
      else if (isPlainObject(cur) && isPlainObject(value)) out[key] = mergeInputs([cur, value])
      else out[key] = value
    }
  }
  return out
}

function isPlainObject(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === 'object' && !Array.isArray(v)
}
