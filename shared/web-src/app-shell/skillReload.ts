import type { SkillReply } from './bridge'

export interface SkillReloadDeps {
  /** True while a model reply or a direct tool call is running. */
  isBusy(): boolean
  /** Asks the host to re-read the skills and rebuild the page's startup script (bridge.reloadSkills). */
  refreshHost(): Promise<SkillReply<unknown>>
  /** Reloads the page; the chat comes back through load-history, as after an Office restart. */
  reloadPage(): void
}

export interface SkillReloader {
  /** After a skill was installed or removed. Resolves with when it takes effect: now, or once the reply finishes. */
  request(): Promise<SkillReply<{ when: 'now' | 'afterReply' }>>
  /** Called by the shell each time it goes idle with nothing queued; does the reload a busy request put off. */
  onIdle(): void
}

// The skill list and the skill tools are fixed when the page starts (bootstrap.ts), so new skills apply by reloading
// the page - never in the middle of a reply, which a reload would cut off.
export function createSkillReloader(deps: SkillReloadDeps): SkillReloader {
  let pending = false
  return {
    async request() {
      const reply = await deps.refreshHost()
      if (!reply.ok) return reply
      if (deps.isBusy()) {
        pending = true
        return { ok: true, data: { when: 'afterReply' } }
      }
      deps.reloadPage()
      return { ok: true, data: { when: 'now' } }
    },
    onIdle() {
      if (!pending || deps.isBusy()) return
      pending = false
      deps.reloadPage()
    },
  }
}
