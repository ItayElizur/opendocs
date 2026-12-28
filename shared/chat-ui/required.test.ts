import { describe, it, expect } from 'vitest'
import { missingRequired } from '../web-src/agent-core/required'

const tools = [{ name: 'find_text', description: '', inputSchema: { type: 'object', properties: {}, required: ['query', 'mode'] } }, { name: 'free', description: '', inputSchema: { type: 'object' } }]

describe('missingRequired', () => {
  it('names the fields the call leaves out', () => {
    expect(missingRequired(tools, { id: '1', name: 'find_text', input: { mode: 'x' } })).toEqual(['query'])
  })
  it('counts null as given', () => {
    expect(missingRequired(tools, { id: '1', name: 'find_text', input: { query: null, mode: 'x' } })).toEqual([])
  })
  it('passes tools with no required list and tools it does not know', () => {
    expect(missingRequired(tools, { id: '1', name: 'free', input: {} })).toEqual([])
    expect(missingRequired(tools, { id: '1', name: 'load_skill', input: {} })).toEqual([])
  })
})
