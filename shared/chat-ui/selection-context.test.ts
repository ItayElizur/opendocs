import { describe, expect, it } from 'vitest'
import { defaultDescribeSelection, toSelectionContext } from '../web-src/app-shell/bootstrap'

describe('Word cursor paragraph', () => {
  it('becomes a caret context when nothing is selected', () => {
    expect(toSelectionContext({ hasSelection: false, caretBlockIndex: 7 })).toEqual({ kind: 'caret', blockIndex: 7 })
  })

  it('stays "none" when the host sent no caret (other apps, a footnote, a very large document)', () => {
    expect(toSelectionContext({ hasSelection: false })).toEqual({ kind: 'none' })
    expect(toSelectionContext({ hasSelection: false, caretBlockIndex: -1 })).toEqual({ kind: 'none' })
  })

  it('is described as a hint for "here", with both tools named and the default kept', () => {
    const text = defaultDescribeSelection({ kind: 'caret', blockIndex: 7 })
    expect(text).toContain('paragraph 7')
    expect(text).toContain('afterBlockIndex 7')
    expect(text).toContain('position 7')
    expect(text).toContain('default placement')
  })

  it('a real selection still wins over the caret', () => {
    const ctx = toSelectionContext({ hasSelection: true, caretBlockIndex: 7, fullText: 'abc', startBlockIndex: 2, endBlockIndex: 2 })
    expect(ctx.kind).toBe('text')
  })
})
