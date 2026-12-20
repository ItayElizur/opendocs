import { describe, expect, it } from 'vitest'
import { defaultDescribeSelection, toSelectionContext } from '../web-src/app-shell/bootstrap'

describe('Word text cursor', () => {
  it('becomes a caret context when nothing is selected and the cursor is in the body', () => {
    expect(toSelectionContext({ hasSelection: false, caretInBody: true })).toEqual({ kind: 'caret' })
  })

  it('stays "none" when the host did not say so (other apps, a footnote or text box)', () => {
    expect(toSelectionContext({ hasSelection: false })).toEqual({ kind: 'none' })
    expect(toSelectionContext({ hasSelection: false, caretInBody: false })).toEqual({ kind: 'none' })
  })

  it('is described as a hint to pass atCursor for "here", with the default kept', () => {
    const text = defaultDescribeSelection({ kind: 'caret' })
    expect(text).toContain('atCursor:true')
    expect(text).toContain('insert_content')
    expect(text).toContain('insert_skill_template')
    expect(text).toContain('default placement')
  })

  it('a real selection still wins over the caret', () => {
    const ctx = toSelectionContext({ hasSelection: true, caretInBody: true, fullText: 'abc', startBlockIndex: 2, endBlockIndex: 2 })
    expect(ctx.kind).toBe('text')
  })
})
