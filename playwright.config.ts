import { defineConfig } from '@playwright/test';

// Ferestrele de test stau în afara ecranului și nu iau focusul. Ca să le vezi: PATRUFOI_TEST_WINDOW=visible.
process.env.PATRUFOI_TEST_WINDOW ??= 'background';

export default defineConfig({
  testDir: './tests',
  testIgnore: ['**/unit/**'],
  timeout: 45_000,
  expect: {
    timeout: 15_000,
  },
  fullyParallel: false,
  workers: 1,
  retries: 0,
  reporter: [['list']],
});
