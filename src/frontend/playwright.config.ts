import { existsSync } from "node:fs";
import { defineConfig } from "@playwright/test";

const hasSystemChrome = existsSync("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome");

export default defineConfig({
  testDir: "./e2e",
  timeout: 30000,
  retries: 1,
  webServer: {
    command: "pnpm dev",
    url: "http://localhost:3000",
    reuseExistingServer: true,
  },
  use: {
    baseURL: "http://localhost:3000",
    locale: "zh-CN",
    ...(hasSystemChrome ? { channel: "chrome" } : {}),
  },
});
