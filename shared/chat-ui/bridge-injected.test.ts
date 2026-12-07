import { afterEach, describe, expect, it } from 'vitest'
import { injectedSkillServer } from '../web-src/app-shell/bridge'

const g = globalThis as { __opendocsSkillServer?: unknown }

describe('injectedSkillServer', () => {
  afterEach(() => { delete g.__opendocsSkillServer })

  it('reads what ModePolicy.SkillServerJson writes', () => {
    g.__opendocsSkillServer = { url: 'https://skills.contoso.local', allowUpload: false }
    expect(injectedSkillServer()).toEqual({ url: 'https://skills.contoso.local', allowUpload: false })
  })

  it('is null without a server, or for the wrong shape', () => {
    for (const v of [undefined, null, 'https://x', { url: 5, allowUpload: true }, { url: 'https://x' }, { url: 'https://x', allowUpload: 'true' }]) {
      g.__opendocsSkillServer = v
      expect(injectedSkillServer(), JSON.stringify(v)).toBeNull()
    }
  })
})
