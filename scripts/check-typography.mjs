// Typography gate: prose uses dumb ASCII quotes and hyphen-minus only.
// Fails if curly quotes or em/en dashes appear in tracked text files.
// A line may opt out with the marker "typography-exception" when the
// character itself is the subject (for example test data).
import { execSync } from "node:child_process";
import { readFileSync } from "node:fs";

const FORBIDDEN = /[\u2018\u2019\u201C\u201D\u2013\u2014]/;
const TEXT_EXT = /\.(ts|js|mjs|md|json|yml|yaml|txt|py)$/;

const files = execSync("git ls-files", { encoding: "utf8" })
  .split("\n")
  .filter((f) => TEXT_EXT.test(f) && !f.startsWith("tests/corpus"));

let failures = 0;
for (const file of files) {
  const lines = readFileSync(file, "utf8").split("\n");
  lines.forEach((line, i) => {
    if (FORBIDDEN.test(line) && !line.includes("typography-exception")) {
      console.error(`${file}:${i + 1}: forbidden typography character: ${line.trim()}`);
      failures += 1;
    }
  });
}
if (failures > 0) {
  console.error(`typography check failed: ${failures} line(s)`);
  process.exit(1);
}
console.log(`typography check passed (${files.length} files)`);
