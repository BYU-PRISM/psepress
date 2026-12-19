import { defineConfig } from '@playwright/test'

export default defineConfig({
  use: { baseURL: 'http://127.0.0.1:4173/psepress/', channel: process.env.BROWSER_CHANNEL || undefined },
  webServer: {
    command: 'npm run preview -- --host 127.0.0.1 --port 4173 --strictPort --base /psepress/',
    url: 'http://127.0.0.1:4173/psepress/',
  },
})
