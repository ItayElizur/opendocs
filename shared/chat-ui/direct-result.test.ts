import { describe, expect, it } from 'vitest'
import { directResultText } from '../web-src/app-shell/directResult'

describe('directResultText', () => {
  it('names the tool and fences the output', () => {
    expect(directResultText('get_headings', 'A\nB', false)).toBe('**get_headings**\n\n```\nA\nB\n```')
  })
  it('says failed, and shows an empty result', () => {
    expect(directResultText('x', '', true)).toBe('**x failed**\n\n```\n(no output)\n```')
  })
  it('uses a longer fence than any backtick run inside', () => {
    expect(directResultText('x', 'a ``` b', false)).toContain('````\na ``` b\n````')
  })
  it('cuts a very long result and says how much', () => {
    expect(directResultText('x', 'z'.repeat(6100), false)).toContain('... (100 more characters)')
  })
})
