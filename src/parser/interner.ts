/**
 * @license
 * Copyright 2026 Scheherazade
 * SPDX-License-Identifier: Apache-2.0
 */
/**
 * String interner. Function names and sheet names are interned to
 * integer ids so dispatch and comparison are integer operations.
 * Function names canonicalize to upper case at intern time (Excel
 * function names are case-insensitive); sheet names preserve the
 * first-seen casing for display and match case-insensitively.
 */
export class Interner {
  private readonly functionIds = new Map<string, number>();
  private readonly functionNames: string[] = [];
  private readonly sheetIds = new Map<string, number>();
  private readonly sheetNames: string[] = [];

  internFunction(name: string): number {
    const canonical = name.toUpperCase();
    let id = this.functionIds.get(canonical);
    if (id === undefined) {
      id = this.functionNames.length;
      this.functionIds.set(canonical, id);
      this.functionNames.push(canonical);
    }
    return id;
  }

  functionName(id: number): string {
    return this.functionNames[id] ?? "";
  }

  internSheet(name: string): number {
    const key = name.toLowerCase();
    let id = this.sheetIds.get(key);
    if (id === undefined) {
      id = this.sheetNames.length;
      this.sheetIds.set(key, id);
      this.sheetNames.push(name);
    }
    return id;
  }

  sheetName(id: number): string {
    return this.sheetNames[id] ?? "";
  }
}

/** Shared interner: parser and registries must agree on ids. */
export const sharedInterner = new Interner();
