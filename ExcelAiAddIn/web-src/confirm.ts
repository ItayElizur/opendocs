import type { ConfirmRule } from '@officeai/app-shell'

// How the Approve/Deny card looks for Excel's one editing tool, propose_operations. Whether a card is shown at all is
// the administrator's call (policy.json requireApproval). Without this rule every call gets the generic card built from
// the tool name, so two different edits read the same. One row per operation: its kind, sheet, target and new value.
// Cell contents beyond a short preview are not shown. See docs/tools/excel.md.
const MAX_ROWS = 8
const MAX_VALUE = 60

const short = (v: unknown): string => {
  const s = typeof v === 'string' ? v : JSON.stringify(v) ?? ''
  return s.length > MAX_VALUE ? s.slice(0, MAX_VALUE - 1) + '…' : s
}

// "set cell Sheet1!B2 = 42", "clear range A1:C9", "rename sheet = Totals".
export function describeOperation(op: Record<string, unknown>): string {
  const kind = typeof op.kind === 'string' ? op.kind.replace(/_/g, ' ') : 'operation'
  const target = [op.sheet, op.address ?? op.range].filter((v) => typeof v === 'string' && v).join('!')
  const what = op.formula ?? op.value ?? op.values ?? op.name ?? op.find
  const replace = op.find !== undefined && op.replace !== undefined ? ` → ${short(op.replace)}` : ''
  return [kind, target, what === undefined ? '' : `= ${short(what)}${replace}`].filter(Boolean).join(' ')
}

export const EXCEL_CONFIRM_ACTIONS: ConfirmRule[] = [
  {
    name: 'propose_operations',
    fields: (i) => {
      const ops = (Array.isArray(i.operations) ? i.operations : []).filter((o): o is Record<string, unknown> => !!o && typeof o === 'object')
      const rows = ops.slice(0, MAX_ROWS).map((o) => ({ key: 'change', value: describeOperation(o) }))
      if (ops.length > MAX_ROWS) rows.push({ key: 'change', value: `+${ops.length - MAX_ROWS} more` })
      return rows
    },
    title: { en: 'Make these changes to the workbook?', he: 'לבצע את השינויים בחוברת העבודה?' },
  },
]
