// The CJS build emits .js files under dist/cjs; the package root is
// "type": "module", so mark the CJS tree as CommonJS for Node.
import { writeFileSync } from "node:fs";
writeFileSync(new URL("../dist/cjs/package.json", import.meta.url), '{"type":"commonjs"}\n');
