import { defineConfig, devices } from "@playwright/test";

export default defineConfig({
  testDir: "./tests/e2e",
  timeout: 45_000,
  expect: {
    timeout: 10_000
  },
  use: {
    baseURL: "http://127.0.0.1:3100",
    trace: "on-first-retry"
  },
  webServer: [
    {
      command: "cd ../backend && uv run uvicorn app.main:app --host 127.0.0.1 --port 8001",
      reuseExistingServer: !process.env.CI,
      timeout: 120_000,
      url: "http://127.0.0.1:8001/api/health"
    },
    {
      command: "NEXT_PUBLIC_API_BASE_URL=http://127.0.0.1:8001 ./node_modules/.bin/next dev --hostname 127.0.0.1 --port 3100",
      reuseExistingServer: !process.env.CI,
      timeout: 120_000,
      url: "http://127.0.0.1:3100"
    }
  ],
  projects: [
    {
      name: "chromium",
      use: { ...devices["Desktop Chrome"], channel: "chromium" }
    },
    {
      name: "mobile-chrome",
      use: { ...devices["Pixel 7"], channel: "chromium" }
    }
  ]
});
