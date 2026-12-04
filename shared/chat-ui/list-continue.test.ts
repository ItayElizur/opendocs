import { describe, expect, it } from 'vitest'
import { continueList } from './list-continue'

const at = (v: string, c = v.length) => continueList(v, c, c)

describe('continueList', () => {
  it('continues a numbered item', () => {
    expect(at('1. one')).toMatchObject({ value: '1. one\n2. ', caret: 10 })
  })
  it('continues "1)" style', () => {
    expect(at('3) x')).toMatchObject({ value: '3) x\n4) ', caret: 8 })
  })
  it('continues bullets with the same marker', () => {
    expect(at('- a')).toMatchObject({ value: '- a\n- ', caret: 6 })
    expect(at('* a')).toMatchObject({ value: '* a\n* ', caret: 6 })
  })
  it('exits on an empty item', () => {
    expect(at('1. a\n2. ')).toMatchObject({ value: '1. a\n', caret: 5 })
    expect(at('- ')).toMatchObject({ value: '', caret: 0 })
  })
  it('splits at a mid-line caret', () => {
    expect(at('1. abcd', 5)).toMatchObject({ value: '1. ab\n2. cd', caret: 9 })
  })
  it('carries indentation', () => {
    expect(at('  - a')).toMatchObject({ value: '  - a\n  - ', caret: 10 })
    expect(at('\t1. a')?.value).toBe('\t1. a\n\t2. ')
  })
  it('works with RTL text', () => {
    expect(at('1. שלום')).toMatchObject({ value: '1. שלום\n2. ', caret: 11 })
  })
  it('continues only the caret line in multi-line text', () => {
    expect(at('- a\nplain\n- b', 3)).toMatchObject({ value: '- a\n- \nplain\n- b', caret: 6 })
  })
  it('reports the replaced span so the edit can be applied without diffing', () => {
    const cases: Array<[string, number]> = [['1. one', 6], ['- ', 2], ['1. a\n2. ', 8], ['1. abcd', 5], ['  - a', 5], ['- a\nplain\n- b', 3]]
    for (const [value, caret] of cases) {
      const r = continueList(value, caret, caret)!
      expect(value.slice(0, r.from) + r.text + value.slice(r.to)).toBe(r.value)
    }
    expect(continueList('1. a\n2. ', 8, 8)).toMatchObject({ from: 5, to: 8, text: '' })
  })
  it('returns null for non-list lines, caret inside the marker, or a selection', () => {
    expect(at('hello')).toBeNull()
    expect(at('-dash')).toBeNull()
    expect(at('1. a', 1)).toBeNull()
    expect(continueList('- a', 0, 3)).toBeNull()
  })
})
