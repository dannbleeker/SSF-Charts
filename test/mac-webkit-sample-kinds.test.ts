import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";

/**
 * scripts/mac-webkit.mjs asked for a sample with `sampleConfig(k)`, which passes the `{ kind, label }` object where a kind
 * belongs, so all 25 samples were the stacked one (the fallback for an unknown kind) and the case ids read
 * "sample:[object Object]". The script drives WebKit and cannot run here, so the call is pinned in its text.
 */
describe("mac-webkit samples", () => {
  it("asks for each sample by its kind", () => {
    const text = readFileSync("scripts/mac-webkit.mjs", "utf8");
    expect(text).toContain("mod.sampleConfig(k.kind)");
    expect(text).not.toMatch(/sampleConfig\(k\)/);
    expect(text).toContain("sample:${mod.CHART_KINDS[i].kind}");
  });
});
