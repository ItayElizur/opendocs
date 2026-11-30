// Shift+Enter in the composer: continue a "1." / "1)" / "-" / "*" list.
// Returns the new value and caret, or null when the caret line is not a list item.
const ITEM = /^([ \t]*)(?:(\d{1,9})([.)])|([-*]))[ \t]+/

export function continueList(value: string, start: number, end: number): { value: string; caret: number } | null {
  if (start !== end) return null
  const lineStart = value.lastIndexOf('\n', start - 1) + 1
  const nl = value.indexOf('\n', start)
  const lineEnd = nl === -1 ? value.length : nl
  const line = value.slice(lineStart, lineEnd)
  const m = ITEM.exec(line)
  if (!m || start - lineStart < m[0].length) return null
  const indent = m[1]!
  if (line.length === m[0].length) {
    // Empty item: drop the marker and leave the list.
    return { value: value.slice(0, lineStart) + value.slice(lineEnd), caret: lineStart }
  }
  const marker = m[2] !== undefined ? `${Number(m[2]) + 1}${m[3]}` : m[4]!
  const ins = `\n${indent}${marker} `
  return { value: value.slice(0, start) + ins + value.slice(start), caret: start + ins.length }
}
