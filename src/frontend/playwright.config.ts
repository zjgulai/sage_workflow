import { defineConfig, devices } from "@playwright/test";

export default defineConfig({
  testDir: "./tests/e2e",
  timeout: 45_000,
  expect: {
    timeout: 10_000
  },
  use: {
    baseURL: "http://localhost:3000",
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
      command: "NEXT_PUBLIC_API_BASE_URL=http://127.0.0.1:8001 pnpm dev",
      reuseExistingServer: !process.env.CI,
      timeout: 120_000,
      url: "http://localhost:3000"
    }
  ],
  projects: [
    {
      name: "chromium",
      use: { ...devices["Desktop Chrome"] }
    },
    {
      name: "mobile-chrome",
      use: { ...devices["Pixel 7"] }
    }
  ]
});
