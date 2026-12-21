import { describe, expect, it } from "vitest";
import { formatTraceLine, formatTraceValue } from "../src/core/trace";
// @ts-expect-error — a plain .mjs tool, no types; independent of src/ on purpose.
import { knownBug } from "../scripts/triage.mjs";

/**
 * A string value on a step line is capped at 140 characters so one step cannot fill the crash log's quota. The cap kept
 * only the head, and a scenario's `detail` says what it was doing first and what the host did LAST ("... PowerPoint did
 * not respond while drawing shapes 1-10 of 16 (45s)"), so the signature `triage.mjs` `knownBug` looks for was the part
 * the cap cut: a crash log written under the cap lost its "known host bug" note.
 */
describe("a capped string value on a trace step", () => {
  const detail =
    "the host did not finish a draw made while a shape was SELECTED — the only draw in this battery made with a selection standing, and what dropShapeSelection exists to avoid: PowerPoint did not respond while drawing shapes 1-10 of 16 (45s)";

  it("still carries the host-bug signature that sits at its end, so triage names the bug", () => {
    const line = formatTraceLine({
      ms: 1,
      scope: "selftest",
      message: "scenario skipped",
      data: { name: "x", detail },
    });
    expect(knownBug(line), line).toMatch(/office-js#5022/);
  });

  it("keeps the specific selection signature at its end rather than the generic one", () => {
    const text = `${"w".repeat(300)} PowerPoint did not respond while reading the selected chart (90.0s)`;
    const line = formatTraceLine({ ms: 1, scope: "selftest", message: "scenario skipped", data: { detail: text } });
    expect(knownBug(line), line).toMatch(/#3083/);
  });

  it("is still bounded, shows where it was cut, and keeps both its first and its last words", () => {
    const text = `START ${"x".repeat(1_000_000)} FINISH`;
    const out = formatTraceValue(text)!;
    expect(out.length).toBeLessThanOrEqual(140);
    expect(out).toContain("…");
    expect(out.startsWith("START")).toBe(true);
    expect(out.endsWith("FINISH")).toBe(true);
  });

  it("is kept whole at the cap and short of it", () => {
    expect(formatTraceValue("s".repeat(140))).toBe("s".repeat(140));
    expect(formatTraceValue("short")).toBe("short");
  });
});
