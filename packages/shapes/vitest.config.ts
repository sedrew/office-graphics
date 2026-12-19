import { fileURLToPath } from 'node:url'
import { dirname } from 'node:path'
import { defineConfig } from 'vitest/config'
import { sourceResolve } from '../../source-conditions'

const here = dirname(fileURLToPath(import.meta.url))

export default defineConfig({
  root: here,
  ...sourceResolve,
  test: {
    include: ['tests/**/*.test.ts'],
    testTimeout: 30000,
  },
})
