import { describe, expect, it } from 'vitest'
import { mechanicalDigest } from '@officeai/agent-core'

describe('mechanicalDigest', () => {
  it('keeps one line per tool result and marks failures', () => {
    const d = mechanicalDigest([
      { role: 'tool', results: [
        { id: 'a', name: 'search_emails', output: 'No matching\nmessages in Inbox', isError: false },
        { id: 'b', name: 'get_email', output: 'That message_id does not resolve', isError: true },
      ] },
    ] as any)
    expect(d).toContain('Tool search_emails: No matching messages in Inbox')
    expect(d).toContain('Tool get_email: That message_id does not resolve (failed)')
  })

  it('leaves out long successful tool output so user instructions are kept', () => {
    const d = mechanicalDigest([
      { role: 'user', text: 'make the totals bold' },
      { role: 'tool', results: [{ id: 'a', name: 'read_range', output: 'x'.repeat(5000), isError: false }] },
    ] as any)
    expect(d).toContain('make the totals bold')
    expect(d).not.toContain('read_range')
  })
})
