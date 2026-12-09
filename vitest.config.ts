/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import { fileURLToPath } from "node:url";
import { defineConfig } from "vitest/config";

export default defineConfig({
  resolve: {
    alias: {
      // Tests and examples import the public API by package name, as
      // consumers do. TypeScript sees the same mapping via tsconfig
      // paths (typecheck only; Vitest resolves at runtime).
      calcforge: fileURLToPath(new URL("./src/index.ts", import.meta.url)),
    },
  },
  test: {
    include: ["tests/**/*.test.ts"],
    benchmark: {
      include: ["tests/bench/*.bench.ts"],
    },
  },
});
