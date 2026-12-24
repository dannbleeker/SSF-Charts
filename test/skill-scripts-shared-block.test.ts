import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";

/**
 * The two render scripts cannot share a file (render-svg.mjs, which is scripts/render-batch.mjs, travels alone in the
 * skill zip), so the code they hold in common sits between two marker comments in both and must be word for word the
 * same: the kind hints, the value-cell count and the agenda chapter check.
 */
const block = (file: string) => {
  const text = readFileSync(file, "utf8");
  const a = text.indexOf("// BEGIN shared with the other render script");
  const b = text.indexOf("// END shared with the other render script");
  expect(a, `${file} has the begin marker`).toBeGreaterThan(-1);
  expect(b, `${file} has the end marker`).toBeGreaterThan(a);
  return text.slice(a, b);
};

describe("the shared block of the two render scripts", () => {
  it("is the same in both", () => {
    expect(block("skill/scripts/render-pptx.mjs")).toBe(block("scripts/render-batch.mjs"));
  });
});
