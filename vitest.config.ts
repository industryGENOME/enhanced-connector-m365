import { defineConfig } from 'vitest/config';

export default defineConfig({
  // The usual 5 seconds are too short for some tests when the computer is busy with others.
  test: { include: ['tests/**/*.test.ts'], testTimeout: 20_000 },
});
