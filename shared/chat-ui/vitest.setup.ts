import { beforeEach } from 'vitest'

// The chat panel keeps an unsent draft in sessionStorage (it survives the pane's own reloads); each test starts empty.
beforeEach(() => sessionStorage.clear())
