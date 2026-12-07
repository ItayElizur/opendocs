import { beforeAll, describe, expect, it } from 'vitest'
import { initBridge, installSkill, listInstalledSkills, uninstallSkill } from '../web-src/app-shell/bridge'

// A fake WebView2 channel: records what the page posts and lets the test answer as the host would.
const posted: Array<Record<string, unknown>> = []
let deliver: (data: unknown) => void = () => {}
;(globalThis as { chrome?: unknown }).chrome = {
  webview: {
    postMessage: (m: Record<string, unknown>) => posted.push(m),
    addEventListener: (_type: string, listener: (ev: { data: unknown }) => void) => { deliver = (data) => listener({ data }) },
  },
}

beforeAll(() => {
  const noop = () => {}
  initBridge({ onHistoryLoaded: noop, onSelectionChanged: noop, onDocSettingsLoaded: noop, onOfficeThemeLoaded: noop, onOfficeLanguageLoaded: noop, onPromptContextLoaded: noop } as never)
})

describe('skill requests', () => {
  it('posts the request and resolves with the reply that carries its requestId', async () => {
    const pending = installSkill({ id: 'k7f2m9qx4d', name: 'weekly', server: 'https://s', sha256: 'ab', zipBase64: 'UEs=', apps: ['Word', 'Outlook'] })
    const sent = posted.at(-1)!
    expect(sent).toMatchObject({ kind: 'skill-install', id: 'k7f2m9qx4d', name: 'weekly', apps: ['Word', 'Outlook'] })

    deliver({ kind: 'skill-reply', requestId: 'someone-else', ok: true, data: { apps: [] } }) // not ours: ignored
    deliver({ kind: 'skill-reply', requestId: sent.requestId, ok: true, data: { apps: ['Word', 'Outlook'] } })
    expect(await pending).toEqual({ ok: true, data: { apps: ['Word', 'Outlook'] } })
  })

  it('passes a refusal through with its code', async () => {
    const pending = uninstallSkill('mine', ['Word'])
    deliver({ kind: 'skill-reply', requestId: posted.at(-1)!.requestId, ok: false, code: 'not_marketplace', error: 'mine is your own skill' })
    expect(await pending).toEqual({ ok: false, code: 'not_marketplace', error: 'mine is your own skill' })
  })

  it('keeps concurrent requests apart', async () => {
    const a = listInstalledSkills()
    const idA = posted.at(-1)!.requestId
    const b = listInstalledSkills()
    const idB = posted.at(-1)!.requestId
    expect(idA).not.toBe(idB)
    deliver({ kind: 'skill-reply', requestId: idB, ok: true, data: { items: ['b'] } })
    deliver({ kind: 'skill-reply', requestId: idA, ok: true, data: { items: ['a'] } })
    expect([(await a), (await b)]).toEqual([{ ok: true, data: { items: ['a'] } }, { ok: true, data: { items: ['b'] } }])
  })
})
