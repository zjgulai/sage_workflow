import { existsSync } from "node:fs";
import { defineConfig } from "@playwright/test";

const hasSystemChrome = existsSync("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome");
const baseURL = process.env.PLAYWRIGHT_BASE_URL || "http://localhost:3000";

export default defineConfig({
  testDir: "./e2e",
  timeout: 30000,
  retries: 1,
  webServer: {
    command: "pnpm dev",
    url: baseURL,
    reuseExistingServer: true,
  },
  use: {
    baseURL,
    locale: "zh-CN",
    ...(hasSystemChrome ? { channel: "chrome" } : {}),
  },
});
