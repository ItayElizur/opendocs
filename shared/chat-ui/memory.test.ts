import { describe, expect, it } from 'vitest'
import { updateMemory } from '../web-src/app-shell/memory'

function deps(reply: string, notes = '## people\n1. Dana is my manager\n2. Sam is my assistant') {
  const asked: string[] = []
  const calls: Array<{ tool: string; input: Record<string, unknown> }> = []
  return {
    asked, calls,
    ask: async (_system: string, text: string) => { asked.push(text); return reply },
    call: async (tool: string, input: Record<string, unknown>) => {
      if (tool === 'read_memory') return { output: notes }
      calls.push({ tool, input })
      return { output: `${tool} done` }
    },
  }
}

describe('updateMemory', () => {
  it('shows the writer the notes and the typed messages, and applies its plan: removals first, highest number first', async () => {
    const d = deps('Sure:\n```json\n{"save":[{"topic":"people","fact":"Omer is my manager"}],"forget":[{"topic":"people","number":1,"text":"Dana is my manager"},{"topic":"people","number":2,"text":"Sam is my assistant"}]}\n```')
    const r = await updateMemory(['hi', 'my manager is now Omer'], d)
    expect(d.asked[0]).toContain('1. Dana is my manager')
    expect(d.asked[0]).toContain('<message n="2" last="true">\nmy manager is now Omer')
    expect(d.calls).toEqual([
      { tool: 'forget_memory', input: { topic: 'people', number: 2, text: 'Sam is my assistant' } },
      { tool: 'forget_memory', input: { topic: 'people', number: 1, text: 'Dana is my manager' } },
      { tool: 'save_memory', input: { topic: 'people', fact: 'Omer is my manager' } },
    ])
    expect(r.isError).toBe(false)
  })

  it('writes nothing for an empty plan, and says to ask the user', async () => {
    const d = deps('{"save":[],"forget":[]}')
    const r = await updateMemory(['yes, go ahead'], d)
    expect(d.calls).toEqual([])
    expect(r.output).toContain('ask them to type it')
  })

  it.each(['', 'no json here', '{"save":[{"topic":', '[]'])('writes nothing when the reply is not a plan: %j', async (reply) => {
    const d = deps(reply)
    await updateMemory(['remember that x'], d)
    expect(d.calls).toEqual([])
  })

  it('stops when memory cannot be read (or the administrator turned it off), without asking the model', async () => {
    const d = { ...deps('{}'), call: async () => ({ output: 'turned off', isError: true }) }
    expect(await updateMemory(['remember that x'], d)).toEqual({ output: 'turned off', isError: true })
    expect(d.asked).toEqual([])
  })
})
