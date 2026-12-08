import { defineConfig } from 'vitest/config'
import { fileURLToPath, URL } from 'node:url'

// chat-ui.ts/stream.ts import via path aliases that each app's esbuild/tsconfig
// resolves, not real npm packages - vitest needs the same aliases explicitly or
// these imports fail to resolve when chat-ui.test.ts runs standalone (see
// `vitest.config.ts.md`).
export default defineConfig({
  test: { environment: 'jsdom', setupFiles: ['./vitest.setup.ts'] },
  resolve: {
    alias: [
      { find: '@officeai/ai-provider', replacement: fileURLToPath(new URL('../web-src/ai-provider/index.ts', import.meta.url)) },
      { find: '@officeai/agent-core', replacement: fileURLToPath(new URL('../web-src/agent-core/index.ts', import.meta.url)) },
      { find: '@officeai/chat-ui', replacement: fileURLToPath(new URL('./chat-ui.ts', import.meta.url)) },
      { find: '@officeai/app-shell', replacement: fileURLToPath(new URL('../web-src/app-shell/index.ts', import.meta.url)) },
    ],
  },
})
