import { describe, expect, it, vi } from 'vitest'
import { createSkillReloader } from '../web-src/app-shell/skillReload'

function setup(busy: boolean, hostOk = true) {
  const state = { busy }
  const reloadPage = vi.fn()
  const refreshHost = vi.fn(() => Promise.resolve(hostOk ? { ok: true as const, data: {} } : { ok: false as const, code: 'failed', error: 'no pane' }))
  const reloader = createSkillReloader({ isBusy: () => state.busy, refreshHost, reloadPage })
  return { state, reloadPage, refreshHost, reloader }
}

describe('createSkillReloader', () => {
  it('reloads at once when nothing is running', async () => {
    const { reloader, reloadPage, refreshHost } = setup(false)
    expect(await reloader.request()).toEqual({ ok: true, data: { when: 'now' } })
    expect(refreshHost).toHaveBeenCalledTimes(1)
    expect(reloadPage).toHaveBeenCalledTimes(1)
  })

  it('waits for the reply to finish, then reloads once', async () => {
    const { reloader, reloadPage, state } = setup(true)
    expect(await reloader.request()).toEqual({ ok: true, data: { when: 'afterReply' } })
    reloader.onIdle() // still busy: a reload now would cut the reply off
    expect(reloadPage).not.toHaveBeenCalled()
    state.busy = false
    reloader.onIdle()
    reloader.onIdle()
    expect(reloadPage).toHaveBeenCalledTimes(1)
  })

  it('never reloads on idle without a request', () => {
    const { reloader, reloadPage } = setup(false)
    reloader.onIdle()
    expect(reloadPage).not.toHaveBeenCalled()
  })

  it('does not reload when the host could not rebuild the startup script', async () => {
    const { reloader, reloadPage } = setup(false, false)
    expect(await reloader.request()).toEqual({ ok: false, code: 'failed', error: 'no pane' })
    reloader.onIdle()
    expect(reloadPage).not.toHaveBeenCalled()
  })
})
