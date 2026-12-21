import { describe, expect, it } from "vitest";
import { formatTraceLine, formatTraceValue } from "../src/core/trace";

/**
 * Steps feed the crash log (up to 2,000 of them, in localStorage). `formatTraceValue` capped objects at 140 characters but
 * returned a string value whole, so one step carrying a megabyte of text could fill the quota.
 */
describe("a string value on a step line", () => {
  it("is capped, with an ellipsis marker, for a 1 MB string", () => {
    const out = formatTraceValue("x".repeat(1_000_000))!;
    expect(out.length).toBeLessThanOrEqual(140);
    // Cut in the middle, not at the end: the last words of a string are where a host says what it did (see `test/trace-cap-keeps-the-triage-signature.test.ts`).
    expect(out).toContain("…");
  });

  it("is kept whole when short, and capped on the line", () => {
    expect(formatTraceValue("short")).toBe("short");
    const line = formatTraceLine({ ms: 1, scope: "s", message: "m", data: { blob: "y".repeat(1_000_000) } });
    expect(line.length).toBeLessThan(400);
    expect(line).toContain("…");
  });
});
