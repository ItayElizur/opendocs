// One chat turn against a model: Gemini and Gemma through the Gemini API, gpt-oss through Vertex's OpenAI-style endpoint.
// The key is read from GEMINI_API_KEY or GEMINI_KEY_FILE and never printed.
import { readFileSync } from 'node:fs'

const KEY = (process.env.GEMINI_API_KEY ?? readFileSync(process.env.GEMINI_KEY_FILE, 'utf8')).trim()
export const usage = { calls: 0, input: 0, output: 0 }

async function post(url, body) {
  for (let attempt = 0; ; attempt++) {
    let status = 0, text = ''
    try {
      const r = await fetch(url, { method: 'POST', headers: { 'content-type': 'application/json', 'x-goog-api-key': KEY }, body: JSON.stringify(body), signal: AbortSignal.timeout(120_000) })
      status = r.status
      text = await r.text()
      if (r.ok) return JSON.parse(text)
    } catch (e) { text = String(e) }
    if (attempt >= 7 || (status >= 400 && status < 500 && status !== 429)) throw new Error(`${status}: ${text.slice(0, 300)}`)
    await new Promise((r) => setTimeout(r, Math.min(60_000, 2000 * 2 ** attempt) * (0.5 + Math.random())))
  }
}

/** A chat in the provider's own message format. send() returns { text, calls: [{ id, name, input }] }. */
export function openChat(model, system, tools) {
  return model.includes('/') ? openAiChat(model, system, tools) : geminiChat(model, system, tools)
}

function geminiChat(model, system, tools) {
  const contents = []
  return {
    user: (text) => contents.push({ role: 'user', parts: [{ text }] }),
    results: (rs) => contents.push({ role: 'user', parts: rs.map((r) => ({ functionResponse: { name: r.name, response: { result: r.output } } })) }),
    async send() {
      const r = await post(`https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent`, {
        systemInstruction: { parts: [{ text: system }] },
        contents,
        ...(tools.length ? { tools: [{ functionDeclarations: tools.map((t) => ({ name: t.name, description: t.description, parametersJsonSchema: t.inputSchema })) }] } : {}),
      })
      const content = r.candidates?.[0]?.content ?? { role: 'model', parts: [] }
      count(r.usageMetadata?.promptTokenCount, (r.usageMetadata?.candidatesTokenCount ?? 0) + (r.usageMetadata?.thoughtsTokenCount ?? 0))
      const parts = content.parts ?? []
      // Sent back exactly as received: Gemini needs its own thought signatures on the next request.
      contents.push({ role: 'model', parts: parts.length ? parts : [{ text: '(no reply)' }] })
      return {
        text: parts.filter((p) => p.text && !p.thought).map((p) => p.text).join(''),
        calls: parts.filter((p) => p.functionCall).map((p) => ({ name: p.functionCall.name, input: p.functionCall.args ?? {} })),
      }
    },
  }
}

function openAiChat(model, system, tools) {
  const project = process.env.VERTEX_PROJECT
  const messages = [{ role: 'system', content: system }]
  return {
    user: (text) => messages.push({ role: 'user', content: text }),
    results: (rs) => rs.forEach((r) => messages.push({ role: 'tool', tool_call_id: r.id, content: r.output })),
    async send() {
      const r = await post(`https://aiplatform.googleapis.com/v1/projects/${project}/locations/global/endpoints/openapi/chat/completions`, {
        model, messages, max_tokens: 4000,
        ...(tools.length ? { tools: tools.map((t) => ({ type: 'function', function: { name: t.name, description: t.description, parameters: t.inputSchema } })) } : {}),
      })
      const m = r.choices?.[0]?.message ?? {}
      count(r.usage?.prompt_tokens, r.usage?.completion_tokens)
      messages.push({ role: 'assistant', content: m.content ?? '', ...(m.tool_calls?.length ? { tool_calls: m.tool_calls } : {}) })
      return {
        text: m.content ?? '',
        calls: (m.tool_calls ?? []).map((c) => {
          let input = {}
          try { input = JSON.parse(c.function.arguments || '{}') } catch { /* unusable arguments: the tool reports what is missing */ }
          return { id: c.id, name: c.function.name, input }
        }),
      }
    },
  }
}

function count(input, output) {
  usage.calls++
  usage.input += input ?? 0
  usage.output += output ?? 0
}
