import { describe, expect, it } from "vitest";
import { formatTraceValue } from "../src/core/trace";

/**
 * A capped string keeps its first 70 and last 69 UTF-16 units around a `…`. A cut that lands between the two halves of an emoji
 * leaves a lone surrogate, which is not valid text: the crash log's JSON and the pane's step list show it as U+FFFD or reject it.
 */
const lone = /[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/;
const PAIR = "\u{1F600}";

describe("a capped trace string never splits a surrogate pair", () => {
  it("drops a high surrogate that the head cut would leave at its end", () => {
    const text = `${"a".repeat(69)}${PAIR}${"b".repeat(200)}`;
    const out = formatTraceValue(text) ?? "";
    expect(out).not.toMatch(lone);
    expect(out.length).toBeLessThanOrEqual(140);
  });

  it("drops a low surrogate that the tail cut would leave at its start", () => {
    const text = `${"a".repeat(200)}${PAIR}${"b".repeat(68)}`;
    const out = formatTraceValue(text) ?? "";
    expect(out).not.toMatch(lone);
    expect(out.length).toBeLessThanOrEqual(140);
  });

  it("keeps a pair that sits whole inside either half", () => {
    const text = `${"a".repeat(10)}${PAIR}${"b".repeat(200)}${PAIR}${"c".repeat(10)}`;
    const out = formatTraceValue(text) ?? "";
    expect(out).toContain(PAIR);
    expect(out).not.toMatch(lone);
  });

  it("does the same for an object, whose JSON is cut at its head only", () => {
    const out = formatTraceValue({ k: `${"a".repeat(132)}${PAIR}${"b".repeat(50)}` });
    expect(out).not.toMatch(lone);
    expect(out!.length).toBeLessThanOrEqual(140);
  });

  it("keeps 140 whole and caps 141 at 140", () => {
    expect(formatTraceValue("x".repeat(140))).toBe("x".repeat(140));
    expect(formatTraceValue("x".repeat(141))).toHaveLength(140);
  });
});
