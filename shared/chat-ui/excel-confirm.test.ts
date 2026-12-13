import { describe, expect, it } from 'vitest'
import { mergeInputs } from '../web-src/app-shell/mergeInputs'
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

  it('asks about each operation on its own card and runs only the approved ones', () => {
    const ops = [{ kind: 'set_cell', address: 'A1', value: 1 }, { kind: 'delete_sheet', sheet: 'Old' }, 'junk']
    expect(rule.split!({ operations: ops })).toEqual([{ operations: [ops[0]] }, { operations: [ops[1]] }])
    expect(rule.split!({ operations: 'nope' })).toEqual([])
    expect(mergeInputs(rule.split!({ operations: ops }))).toEqual({ operations: [ops[0], ops[1]] })
  })

  it('names the target of operations that have no address or range', () => {
    expect(describeOperation({ kind: 'delete_rows', startRow: 5, count: 3 })).toBe('delete rows row 5 ×3')
    expect(describeOperation({ kind: 'delete_cols', startCol: 2, count: 1 })).toBe('delete cols column 2 ×1')
    expect(describeOperation({ kind: 'set_col_width', column: 4, widthPx: 80 })).toBe('set col width column 4')
    expect(describeOperation({ kind: 'delete_cols', startCol: 'D', count: 1 })).toBe('delete cols column D ×1')
    expect(describeOperation({ kind: 'add_conditional_format', range: 'A1:H10', rule: { kind: 'number', operator: 'equal', value: 1, format: { fillColor: '#C6EFCE' } } }))
      .toBe('add conditional format A1:H10 (number equal 1, fill #C6EFCE)')
    expect(describeOperation({ kind: 'copy_range', sourceRange: 'A1:B2', targetCell: 'D1' })).toBe('copy range A1:B2 → D1')
    expect(describeOperation({ kind: 'delete_sheet', sheet: 'Old' })).toBe('delete sheet Old')
    expect(describeOperation({ kind: 'find_replace', find: 'a', replace: 'b' })).toBe('find replace = a → b')
    expect(describeOperation({ kind: 'set_cell', address: 'A1', value: 'x'.repeat(200) }).length).toBeLessThan(90)
  })
})
