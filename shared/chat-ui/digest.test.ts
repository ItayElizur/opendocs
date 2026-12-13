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
})
