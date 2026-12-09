// Build configuration: tsup emits the dual ESM/CJS package with
// declarations. TypeScript itself is used only for typechecking
// (tsconfig.json, noEmit).
import { defineConfig } from "tsup";

export default defineConfig({
  entry: ["src/index.ts"],
  format: ["esm", "cjs"],
  dts: true,
  sourcemap: true,
  clean: true,
  target: "es2022",
});
