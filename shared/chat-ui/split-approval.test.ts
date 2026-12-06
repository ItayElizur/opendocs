import { describe, expect, it } from 'vitest'
import { mergeInputs } from '../web-src/app-shell/mergeInputs'
import { OUTLOOK_CONFIRM_ACTIONS, splitFieldChanges } from '../../OutlookAiAddIn/web-src/confirm'

describe('Outlook confirm card titles', () => {
  it('every Hebrew title is Hebrew, not text decoded in the wrong encoding', () => {
    for (const rule of OUTLOOK_CONFIRM_ACTIONS) {
      expect(rule.title.he, rule.name).toMatch(/^[֐-׿ ?.,'"]+$/)
    }
  })
})

describe('mergeInputs', () => {
  it('joins lists, merges objects key by key, and takes the later scalar', () => {
    expect(mergeInputs([
      { add_recipients: { bcc: ['a'] }, remove_recipients: ['x'], subject: 'one' },
      { add_recipients: { bcc: ['b'], to: ['c'] }, remove_recipients: ['y'], subject: 'two' },
    ])).toEqual({ add_recipients: { bcc: ['a', 'b'], to: ['c'] }, remove_recipients: ['x', 'y'], subject: 'two' })
  })

  it('does not change its inputs and handles no parts', () => {
    const a = { add_recipients: { to: ['a'] } }
    mergeInputs([a, { add_recipients: { to: ['b'] } }])
    expect(a).toEqual({ add_recipients: { to: ['a'] } })
    expect(mergeInputs([])).toEqual({})
  })
})

describe('splitFieldChanges', () => {
  it('makes one change per recipient, one for the time, and one per other field', () => {
    const parts = splitFieldChanges({
      subject: 'New', location: 'Room 4', start: '2026-12-01T10:00', end: '2026-12-01T11:00',
      add_recipients: { bcc: ['eve@example.com', 'bob@example.com'], to: ['Dana'] }, remove_recipients: ['Avi', 'Noa'],
    })
    expect(parts).toEqual([
      { add_recipients: { bcc: ['eve@example.com'] } },
      { add_recipients: { bcc: ['bob@example.com'] } },
      { add_recipients: { to: ['Dana'] } },
      { remove_recipients: ['Avi'] },
      { remove_recipients: ['Noa'] },
      { start: '2026-12-01T10:00', end: '2026-12-01T11:00' },
      { subject: 'New' },
      { location: 'Room 4' },
    ])
  })

  it('keeps an empty value that clears a field, and skips things that are not changes', () => {
    expect(splitFieldChanges({ categories: '', remove_recurrence: false, subject: null, location: undefined })).toEqual([{ categories: '' }])
    expect(splitFieldChanges({})).toEqual([])
  })

  it('splitting and merging every part gives back the original call', () => {
    const input = { subject: 'S', add_recipients: { required: ['a', 'b'], optional: ['c'] }, remove_recipients: ['x'], start: 'T' }
    expect(mergeInputs(splitFieldChanges(input))).toEqual(input)
  })
})
