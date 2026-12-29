import { defineConfig } from "@playwright/test";

// A port of its own, so the tests never run against another local server.
const port = Number(process.env.SHEETVIEW_TEST_PORT || 4391);

export default defineConfig({
  testDir: "test",
  testMatch: "*.spec.mjs",
  timeout: 30000,
  fullyParallel: true,
  use: { baseURL: `http://127.0.0.1:${port}` },
  webServer: {
    command: "node test/serve-docs.mjs",
    url: `http://127.0.0.1:${port}`,
    env: { PORT: String(port) },
    reuseExistingServer: false,
  },
});
