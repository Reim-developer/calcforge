// @ts-check
import eslint from "@eslint/js";
import tseslint from "typescript-eslint";
import prettier from "eslint-config-prettier";

export default tseslint.config(
  {
    ignores: [
      "dist/**",
      "node_modules/**",
      "tests/corpus/**",
      "tests/corpus-raw/**",
      "docs/api-reference/**",
    ],
  },
  eslint.configs.recommended,
  ...tseslint.configs.strictTypeChecked,
  ...tseslint.configs.stylisticTypeChecked,
  {
    files: ["**/*.ts"],
    languageOptions: {
      parserOptions: {
        projectService: true,
        tsconfigRootDir: import.meta.dirname,
      },
    },
    plugins: {
      // eslint-plugin-header@3.1.1 declares a legacy rule schema that
      // ESLint 10 flat-config validation rejects, so the header check is
      // implemented as an equivalent local rule.
      local: {
        rules: {
          "license-header": {
            meta: { type: "layout", fixable: "code", schema: [] },
            create(context) {
              const expected =
                "/**\n * @license\n * Copyright 2026 Scheherazade\n * SPDX-License-Identifier: Apache-2.0\n */";
              return {
                Program(node) {
                  const source = context.sourceCode.getText();
                  if (!source.startsWith(expected)) {
                    context.report({
                      node,
                      message: "File must start with the @license header.",
                      fix(fixer) {
                        return fixer.insertTextBeforeRange([0, 0], expected + "\n");
                      },
                    });
                  }
                },
              };
            },
          },
        },
      },
    },
    rules: {
      "local/license-header": "error",
      "@typescript-eslint/no-explicit-any": "error",
      "@typescript-eslint/consistent-type-imports": [
        "error",
        { prefer: "type-imports", fixStyle: "inline-type-imports" },
      ],
      "@typescript-eslint/no-floating-promises": "error",
      "@typescript-eslint/no-misused-promises": "error",
      "@typescript-eslint/switch-exhaustiveness-check": "error",
      "@typescript-eslint/no-unnecessary-condition": "error",
      "@typescript-eslint/restrict-template-expressions": [
        "error",
        { allowNumber: true, allowBoolean: true },
      ],
      "@typescript-eslint/prefer-readonly": "error",
      "@typescript-eslint/explicit-module-boundary-types": "error",
      "@typescript-eslint/no-non-null-assertion": "error",
      // Import convention: relative imports within src. The @/ alias is
      // banned so that imports resolve identically in source, tests,
      // and the published package, with no alias configuration for
      // consumers or tooling to replicate. Deep relative imports
      // beyond ../../ are banned; use Node subpath imports (#...) from
      // the package.json "imports" field instead.
      "no-restricted-imports": [
        "error",
        {
          patterns: [
            {
              group: ["@/*", "@/"],
              message:
                "Do not use the @/ alias: imports must resolve identically in source, tests, and the published package. Use relative imports.",
            },
            {
              group: ["../../../*"],
              message:
                "Relative imports deeper than ../../ are banned. Use a Node subpath import (#...) declared in package.json imports.",
            },
          ],
        },
      ],
    },
  },
  {
    // Tests and examples may use non-null assertions on fixture data and
    // console output; the public API surface rules do not apply there.
    files: ["tests/**/*.ts", "examples/**/*.ts"],
    rules: {
      "@typescript-eslint/no-non-null-assertion": "off",
      "@typescript-eslint/explicit-module-boundary-types": "off",
    },
  },
  {
    // Plain-JS tooling files are not part of the TypeScript project;
    // type-aware rules cannot run on them.
    files: ["**/*.mjs"],
    ...tseslint.configs.disableTypeChecked,
    languageOptions: {
      globals: { URL: "readonly", process: "readonly", console: "readonly" },
      parserOptions: { projectService: false, project: false },
    },
  },
  prettier,
);
