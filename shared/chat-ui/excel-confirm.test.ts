import { describe, expect, it } from 'vitest'
import { describeOperation, EXCEL_CONFIRM_ACTIONS } from '../../ExcelAiAddIn/web-src/confirm'

const rule = EXCEL_CONFIRM_ACTIONS[0]!

describe('Excel confirm card', () => {
  it('Hebrew title is Hebrew', () => {
    expect(rule.title.he).toMatch(/^[֐-׿ ?.,'"]+$/)
  })

  it('two different edits give different rows', () => {
    const a = rule.fields!({ operations: [{ kind: 'set_cell', sheet: 'Sales', address: 'B2', value: 42 }] })
    const b = rule.fields!({ operations: [{ kind: 'clear_range', range: 'A1:C9' }] })
    expect(a).toEqual([{ key: 'change', value: 'set cell Sales!B2 = 42' }])
    expect(b).toEqual([{ key: 'change', value: 'clear range A1:C9' }])
  })

  it('caps rows, trims long values, tolerates junk', () => {
    const many = Array.from({ length: 10 }, (_, n) => ({ kind: 'set_cell', address: `A${n}`, value: 'x'.repeat(200) }))
    const rows = rule.fields!({ operations: many })
    expect(rows).toHaveLength(9)
    expect(rows[8]!.value).toBe('+2 more')
    expect(rows[0]!.value.length).toBeLessThan(90)
    expect(rule.fields!({ operations: 'nope' })).toEqual([])
    expect(describeOperation({ kind: 'find_replace', find: 'a', replace: 'b' })).toBe('find replace = a → b')
  })
})
