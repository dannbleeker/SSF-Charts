// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { clipDeckText } from "../src/core/deck-text";
import { scanGap, type DeckScan } from "../src/render/deck-scan";
import { tagName } from "../src/taskpane/selection-load";
import { collectRedrawFailures, namesList, unchangedSentences } from "../src/taskpane/same-scale-failures";

describe("text a deck holds is clipped before a note repeats it", () => {
  it("clips to the limit with an ellipsis and leaves a short text alone", () => {
    expect(clipDeckText("Revenue")).toBe("Revenue");
    const out = clipDeckText("x".repeat(2_000_000));
    expect(out).toHaveLength(80);
    expect(out.endsWith("…")).toBe(true);
  });

  it("never cuts a surrogate pair in half", () => {
    const text = "a".repeat(78) + "😀" + "b".repeat(10); // the pair sits across the cut
    const out = clipDeckText(text);
    expect(out).toBe("a".repeat(78) + "…");
    for (const ch of out) expect(ch.length === 2 ? ch.codePointAt(0)! > 0xffff : true).toBe(true);
  });

  it("a tag with a kind of two million characters is named in a line", () => {
    expect(tagName({ kind: "k".repeat(2_000_000) }).length).toBeLessThan(100);
    expect(tagName({ title: "t".repeat(2_000_000) }).length).toBeLessThanOrEqual(80);
    expect(tagName({ title: "Revenue" })).toBe("Revenue");
  });

  it("a scan gap lists five nested charts, clipped, and counts the rest", () => {
    const scan: DeckScan = {
      charts: [],
      unread: 0,
      short: 0,
      tagsUnread: 0,
      slides: 100,
      nested: Array.from({ length: 100 }, (_, i) => ({ slide: i + 1, title: "T".repeat(50_000) })),
    };
    const gap = scanGap(scan);
    expect(gap.length).toBeLessThan(1500);
    expect(gap).toContain("slide 5 ");
    expect(gap).not.toContain("slide 6 ");
    expect(gap).toContain(", and 95 more");
  });

  it("Same scale names at most five charts that would not redraw, and clips each title", () => {
    const names = Array.from({ length: 100 }, (_, i) => `Chart ${i}`);
    expect(namesList(names)).toBe("Chart 0, Chart 1, Chart 2, Chart 3, Chart 4, and 95 more");
    expect(namesList(["A", "B"])).toBe("A, B");
    const f = collectRedrawFailures();
    for (let i = 0; i < 100; i++) {
      f.onFailed(
        { scene: { title: "L".repeat(50_000) }, target: { slideId: "s", shapeId: String(i) } } as never,
        new Error("x"),
      );
    }
    expect(f.stalled.every((s) => s.length <= 80)).toBe(true);
    f.stalled.length = 0;
    f.unchanged.push(...names);
    expect(unchangedSentences({ ...f, stalled: ["x"] }).join(" ").length).toBeLessThan(1000);
  });
});
