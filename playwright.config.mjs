import { defineConfig } from "@playwright/test";

export default defineConfig({
  testDir: "test",
  testMatch: "viewer-browser.spec.mjs",
  timeout: 30000,
  use: { baseURL: "http://127.0.0.1:4173" },
  webServer: {
    command: "node test/serve-docs.mjs",
    url: "http://127.0.0.1:4173",
    reuseExistingServer: true,
  },
});
