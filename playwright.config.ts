import { defineConfig, devices } from '@playwright/test';

export default defineConfig({
  testDir: './tests',

  timeout: 30000,
   retries: 0, // <-- Add this line

    use: {
    trace: 'retain-on-failure',
  },

  reporter: [
    ['html', { open: 'never' }]
  ],
  

  projects: [
    {
      name: 'chromium',
      use: {
        ...devices['Desktop Chrome'],
      },
    },
  ],
});