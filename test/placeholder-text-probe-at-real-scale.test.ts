import { describe, expect, it } from "vitest";
import { FREE_TEXT_PROBE, MAX_BODY_TEXT_READS, emptyBodyPlaceholders } from "../src/render/free-placeholders";

const MIB = 1024 * 1024;

/** A body placeholder the host calls "unsupported", whose text is `text`; `counter.bytes` is every character a load of `text` would send. */
function placeholder(i: number, text: string, counter: { bytes: number }) {
  const ranged = (from: number, count: number) => {
    const part = text.substr(from, count);
    return {
      text: part,
      load(p: string) {
        if (/(^|,)text($|,)/.test(p)) counter.bytes += part.length;
      },
    };
  };
  return {
    type: "Placeholder",
    name: "Content Placeholder " + i,
    placeholderFormat: { type: "Content", containedType: "Unsupported", load() {} },
    textFrame: {
      textRange: {
        ...ranged(0, text.length),
        length: text.length,
        getSubstring: ranged,
      },
    },
  };
}

describe("the free-placeholder read never asks for a placeholder's whole text", () => {
  it("2000 placeholders of 32 MiB of text each: at most a probe per placeholder is asked, none is free", async () => {
    const counter = { bytes: 0 };
    const text = "x".repeat(32 * MIB);
    const items = Array.from({ length: 2000 }, (_, i) => placeholder(i, text, counter));
    const free = await emptyBodyPlaceholders({ sync: async () => {} } as never, items as never[]);
    expect(counter.bytes).toBeLessThanOrEqual(MAX_BODY_TEXT_READS * FREE_TEXT_PROBE);
    expect(free.size).toBe(0);
  });

  it("a placeholder that is blank is free, whitespace included; one with a long blank run is not", async () => {
    const counter = { bytes: 0 };
    const items = [
      placeholder(0, "", counter),
      placeholder(1, "  \n ", counter),
      placeholder(2, " ".repeat(FREE_TEXT_PROBE + 1), counter),
      placeholder(3, "typed", counter),
    ];
    const free = await emptyBodyPlaceholders({ sync: async () => {} } as never, items as never[]);
    expect([...free.keys()]).toEqual([items[0], items[1]]);
  });
});
