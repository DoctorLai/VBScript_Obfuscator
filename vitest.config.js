import { defineConfig } from "vitest/config";

export default defineConfig({
  test: {
    coverage: {
      include: ["scripts/build-site.js"],
      reporter: ["text", "json-summary", "json"],
      reportOnFailure: true,
      thresholds: { lines: 80, statements: 80, functions: 80, branches: 80 },
    },
  },
});
