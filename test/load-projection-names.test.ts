/**
 * A collection's `load` names its properties as `items/<name>`; a bare name in the
 * same string loads a property of the COLLECTION, which has no such property, so the
 * items never carry it and a read of it is swallowed as "the host did not answer".
 * `settleByCollectionRead` loaded `items/id,name` and so never matched a chart by name.
 */
import { readdirSync, readFileSync, statSync } from "fs";
import { join } from "path";
import { describe, expect, it } from "vitest";

function sources(dir: string): string[] {
  return readdirSync(dir).flatMap((n) => {
    const p = join(dir, n);
    return statSync(p).isDirectory() ? sources(p) : p.endsWith(".ts") ? [p] : [];
  });
}

describe("load strings", () => {
  it("never mix an `items/` projection with a bare property name", () => {
    const bad: string[] = [];
    for (const file of sources("src")) {
      const text = readFileSync(file, "utf8");
      for (const m of text.matchAll(/(["'`])([A-Za-z0-9_/,]+)\1/g)) {
        const spec = m[2];
        if (!spec.includes("items/")) continue;
        if (spec.split(",").some((part) => !part.includes("items/")))
          bad.push(`${file}:${text.slice(0, m.index).split("\n").length}: ${spec}`);
      }
    }
    expect(bad).toEqual([]);
  });
});
