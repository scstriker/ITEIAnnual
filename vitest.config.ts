import { defineConfig } from 'vitest/config';

export default defineConfig({
  define: { __ITEI_CANVAS_STANDALONE__: false },
  test: {
    environment: 'node',
    globals: true,
    include: ['tests/**/*.test.{ts,tsx}'],
    testTimeout: 30000,
  },
});
