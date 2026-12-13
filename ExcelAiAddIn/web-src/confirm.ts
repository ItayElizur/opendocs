import type { ConfirmRule } from '@officeai/app-shell'

// How the Approve/Deny card looks for Excel's one editing tool, propose_operations. Whether a card is shown at all is
// the administrator's call (policy.json requireApproval). Without this rule every call gets the generic card built from
// the tool name, so two different edits read the same. Each operation is asked about on its own card, one after another
// (`split`), so none is approved unseen; only the approved ones run. Cell contents beyond a short preview are not shown.
// See docs/tools/excel.md.
const MAX_VALUE = 60

const short = (v: unknown): string => {
  const s = typeof v === 'string' ? v : JSON.stringify(v) ?? ''
  return s.length > MAX_VALUE ? s.slice(0, MAX_VALUE - 1) + '…' : s
}

const isOp = (o: unknown): o is Record<string, unknown> => !!o && typeof o === 'object'

// "set cell Sheet1!B2 = 42", "clear range A1:C9", "delete rows row 5 ×3", "delete cols column 2 ×1", "copy range A1:B2 → D1".
// "number equal 1, fill #C6EFCE" for a conditional format's rule.
function describeRule(rule: unknown): string {
  if (!isOp(rule)) return ''
  const fmt = isOp(rule.format) ? rule.format : {}
  const test = [rule.kind, rule.operator, rule.value ?? rule.text ?? rule.formula, rule.value2].filter((v) => v !== undefined).map(short).join(' ')
  return [test, fmt.fillColor ? `fill ${short(fmt.fillColor)}` : '', fmt.fontColor ? `font ${short(fmt.fontColor)}` : ''].filter(Boolean).join(', ')
}

export function describeOperation(op: Record<string, unknown>): string {
  const kind = typeof op.kind === 'string' ? op.kind.replace(/_/g, ' ') : 'operation'
  const target = [op.sheet, op.address ?? op.range ?? op.sourceRange].filter((v) => typeof v === 'string' && v).join('!')
  const row = op.startRow ?? op.row
  const col = op.startCol ?? op.column
  const rows = [row === undefined ? '' : `row ${row}`, col === undefined ? '' : `column ${col}`, (row ?? col) === undefined || op.count === undefined ? '' : `×${op.count}`].filter(Boolean).join(' ')
  const to = op.targetCell === undefined ? '' : `→ ${short(op.targetCell)}`
  const what = op.formula ?? op.value ?? op.values ?? op.name ?? op.find
  const replace = op.find !== undefined && op.replace !== undefined ? ` → ${short(op.replace)}` : ''
  const rule = describeRule(op.rule)
  return [kind, target, rows, to, what === undefined ? '' : `= ${short(what)}${replace}`, rule && `(${rule})`].filter(Boolean).join(' ')
}

export const EXCEL_CONFIRM_ACTIONS: ConfirmRule[] = [
  {
    name: 'propose_operations',
    split: (i) => (Array.isArray(i.operations) ? i.operations : []).filter(isOp).map((o) => ({ operations: [o] })),
    fields: (i) => (Array.isArray(i.operations) ? i.operations : []).filter(isOp).map((o) => ({ key: 'change', value: describeOperation(o) })),
    title: { en: 'Make this change to the workbook?', he: 'לבצע את השינוי בחוברת העבודה?' },
  },
]
