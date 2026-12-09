/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
import { fileURLToPath } from "node:url";
import { defineConfig } from "vitest/config";

export default defineConfig({
  resolve: {
    alias: [
      // Tests and examples import the public API by package name, as
      // consumers do. TypeScript sees the same mapping via tsconfig
      // paths (typecheck only; Vitest resolves at runtime).
      {
        find: "calcforge",
        replacement: fileURLToPath(new URL("./src/index.ts", import.meta.url)),
      },
      // Cross-subsystem imports inside src use the @/ alias, resolved
      // by tsup at build time and by tsconfig paths for typechecking.
      {
        find: /^@\/(.+)$/,
        replacement: fileURLToPath(new URL("./src/$1", import.meta.url)),
      },
    ],
  },
  test: {
    include: ["tests/**/*.test.ts"],
    benchmark: {
      include: ["tests/bench/*.bench.ts"],
    },
  },
});
