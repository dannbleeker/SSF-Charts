// @vitest-environment jsdom
/**
 * The duplicate-nonce check reads each draw tag once per slide, not once per chart.
 *
 * It used to rebuild the slide's draw list and re-read every tag for every anchor: 1000
 * charts cost 0.2 s and 4000 cost 3.8 s. Counted in tag reads, which do not depend on the
 * machine: the reads must grow with the charts, not with their square.
 */
import { describe, expect, it } from "vitest";
import { partsNamedByAnotherChart } from "../src/render/parts-named";

function fakeSlide(n: number) {
  let reads = 0;
  const tag = (v: string | undefined) => ({
    isNullObject: v === undefined,
    get value() {
      reads++;
      return v ?? "";
    },
    load() {},
    untrack() {},
  });
  const items: unknown[] = [];
  const entries: unknown[] = [];
  for (let i = 0; i < n; i++) {
    const anchorId = "a" + i;
    const partId = "p" + i;
    const nonce = "n" + i;
    const mk = (id: string, tags: Record<string, string>) => ({
      id,
      type: "GeometricShape",
      tags: { getItemOrNullObject: (name: string) => tag(tags[name]) },
    });
    items.push(
      mk(anchorId, { POWERCHART_CONFIG: "{}", POWERCHART_DRAW: nonce, POWERCHART_PARTS: JSON.stringify([partId]) }),
    );
    items.push(mk(partId, { POWERCHART_OWNER: anchorId + ":" + nonce }));
    entries.push({ it: { target: { slideId: "s1", shapeId: anchorId, partIds: [partId] } } });
  }
  const context = {
    sync: async () => {},
    presentation: { slides: { getItemOrNullObject: () => ({ shapes: { items, load() {} } }) } },
  };
  return { context, entries, reads: () => reads };
}

describe("the duplicate-nonce check on a slide with many charts", () => {
  it("reads tags linearly in the charts on the slide", async () => {
    const reads: number[] = [];
    for (const n of [100, 400]) {
      const { context, entries, reads: count } = fakeSlide(n);
      const v = await partsNamedByAnotherChart(context as never, entries as never[]);
      reads.push(count());
      expect(v.foreign.size).toBe(0);
    }
    // x4 charts should be about x4 reads; the quadratic check was about x16.
    expect(reads[1], `100 charts: ${reads[0]} tag value reads, 400 charts: ${reads[1]}`).toBeLessThan(reads[0] * 6);
  });
});
