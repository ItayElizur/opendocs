import { describe, expect, it } from 'vitest'
import { geminiContents } from '@officeai/ai-provider'

describe('geminiContents', () => {
  it('sends a call back with the signature Gemini gave it', () => {
    const [model] = geminiContents([
      { role: 'assistant', text: '', toolCalls: [{ id: 'c1', name: 'read_blocks', input: { startIndex: 0 }, thoughtSignature: 'sig-1' }] },
    ]) as Array<{ parts: Array<Record<string, unknown>> }>
    expect(model.parts[0]).toEqual({ functionCall: { name: 'read_blocks', args: { startIndex: 0 } }, thoughtSignature: 'sig-1' })
  })

  it('uses the documented bypass for a call that has no signature (history from another model)', () => {
    const [model] = geminiContents([
      { role: 'assistant', text: '', toolCalls: [{ id: 'c1', name: 'get_document_context', input: {} }] },
    ]) as Array<{ parts: Array<Record<string, unknown>> }>
    expect(model.parts[0]!.thoughtSignature).toBe('skip_thought_signature_validator')
  })
})
