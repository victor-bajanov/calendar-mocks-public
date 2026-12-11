import { defineConfig } from "vitest/config";

// Plain Node: no workerd pool. The fake is runtime-neutral (Request -> Response).
export default defineConfig({
  test: {
    environment: "node",
    include: ["test/**/*.test.ts"],
  },
});
