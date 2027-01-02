import { describe, expect, it } from 'vitest'
import { AgentLoop, COMPLETED_VIA_TOOLS_TEXT, type AgentTransport, type Toolset } from '@officeai/agent-core'

const toolset = { name: 'test', tools: [], executeTool: async () => ({ output: '', isError: false, summary: '' }), getContext: async () => '' } as unknown as Toolset
const idle = { stream: () => ({ cancel() {} }) } as unknown as AgentTransport
const call = { id: 'c1', name: 'edit_table', input: { kind: 'set_cell' } }
const execution = { output: 'ok', isError: false, summary: 'edit_table' }

describe('AgentLoop.recordToolExchange', () => {
  it('adds the typed text, the call, its result and a closing assistant turn, in the order a model run produces', () => {
    const loop = new AgentLoop({ transport: idle, toolset })
    loop.recordToolExchange('!edit_table({"kind":"set_cell"})', call, execution)
    expect(loop.messages.map((m) => m.role)).toEqual(['user', 'assistant', 'tool', 'assistant'])
    expect(loop.messages[1]).toMatchObject({ toolCalls: [call] })
    expect(loop.messages[2]).toMatchObject({ results: [{ id: 'c1', name: 'edit_table', output: 'ok', isError: false }] })
    expect(loop.messages[3]).toMatchObject({ text: COMPLETED_VIA_TOOLS_TEXT })
  })

  it('replaces a trailing user message that never got a reply', () => {
    const loop = new AgentLoop({ transport: idle, toolset })
    loop.recordToolExchange('first', call, execution)
    loop.recordToolExchange('second', call, execution)
    expect(loop.messages.filter((m) => m.role === 'user')).toHaveLength(2)
  })

  it('does nothing while a model run is in flight', () => {
    const loop = new AgentLoop({ transport: idle, toolset })
    loop.run('hello')
    expect(loop.busy).toBe(true)
    const before = loop.messages.length
    loop.recordToolExchange('!x()', call, execution)
    expect(loop.messages.length).toBe(before)
  })
})

describe('AgentLoop stop', () => {
  it('keeps the instruction of a run the user stopped, so the next run still knows the topic', () => {
    let fail: (e: string) => void = () => {}
    const transport = { stream: (_r: unknown, cb: { onError: (e: string) => void }) => { fail = cb.onError; return { cancel() {} } } } as unknown as AgentTransport
    const seen: string[] = []
    const loop = new AgentLoop({ transport, toolset, events: { onError: (e) => seen.push(e) } })
    loop.run('make a deck about The Big Lebowski')
    return Promise.resolve().then(() => Promise.resolve()).then(() => {
      loop.cancel()
      fail('This operation was aborted')
      expect(seen).toHaveLength(1)
      expect(loop.messages.map((m) => m.role)).toEqual(['user', 'assistant'])
      expect(JSON.stringify(loop.messages[0])).toContain('Big Lebowski')
    })
  })
})

describe('tool pictures in the history', () => {
  const pic = (n: number) => ({ output: `slide ${n}`, isError: false, summary: 'view_slide', images: [{ base64: `P${n}`, mime: 'image/png' }] })
  const pictures = (loop: AgentLoop) => loop.messages.flatMap((m) => (m.role === 'tool' ? m.results.flatMap((r) => r.images?.map((i) => i.base64) ?? []) : []))

  it('keeps the newest four and says so where one was dropped, once', () => {
    const loop = new AgentLoop({ transport: idle, toolset })
    for (let n = 1; n <= 6; n++) loop.recordToolExchange(`!view_slide ${n}`, { id: `v${n}`, name: 'view_slide', input: {} }, pic(n))
    expect(pictures(loop)).toEqual(['P3', 'P4', 'P5', 'P6'])
    expect(JSON.stringify(loop.messages).match(/Picture not shown/g)).toHaveLength(2)
  })

  it('sends the picture a tool returned back to the model, and holds one turn to the same limit', async () => {
    const requests: any[] = []
    const calls = [1, 2, 3, 4, 5].map((n) => ({ id: `v${n}`, name: 'view_slide', input: { n } }))
    const transport = {
      stream: (req: any, cb: any) => {
        requests.push(structuredClone(req.messages))
        queueMicrotask(() => {
          if (requests.length === 1) calls.forEach((c) => cb.onToolCall(c))
          else cb.onDelta('looks fine')
          cb.onDone()
        })
        return { cancel() {} }
      },
    } as unknown as AgentTransport
    await new Promise<void>((resolve) => {
      const viewer = { ...toolset, tools: [], executeTool: async (c: any) => pic(c.input.n) } as unknown as Toolset
      new AgentLoop({ transport, toolset: viewer, events: { onDone: () => resolve() } }).run('look')
    })
    const results = requests[1].at(-1).results
    expect(results.map((r: any) => r.images?.[0].base64)).toEqual([undefined, 'P2', 'P3', 'P4', 'P5'])
    expect(results[0].output).toContain('Picture not shown')
  })
})
