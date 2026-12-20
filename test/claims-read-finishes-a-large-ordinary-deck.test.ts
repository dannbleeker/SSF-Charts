// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { CHART_DRAW_TAG, CHART_OWNER_TAG, CHART_PARTS_TAG, CHART_TAG } from "../src/render/chart-tags";
import {
  CLAIM_SHAPES_PER_SYNC_MAX,
  MAX_CLAIM_BYTES_PER_RUN,
  partsNamedByAnotherChart,
} from "../src/render/parts-named";

const NONCE = "0123456789abcdef0123456789abcdef";
const MIB = 1024 * 1024;

/** `charts` ungrouped charts, one per slide, each listing `parts` parts whose owner tag is `owner(id)`. */
function deck(charts: number, parts: number, owner: (anchor: string) => string) {
  const counter = { bytes: 0 };
  const tag = (v: string | undefined) => ({
    isNullObject: v === undefined,
    value: v ?? "",
    load(spec?: string) {
      if (v !== undefined && (spec === undefined || /(^|[,\s/])value($|[,\s])/.test(spec))) counter.bytes += v.length;
    },
    untrack() {},
  });
  const mk = (id: string, tags: Record<string, string>) => ({
    id,
    type: "GeometricShape",
    name: id,
    tags: { getItemOrNullObject: (n: string) => tag(tags[n]) },
  });
  const slides = new Map<string, unknown[]>();
  const entries: unknown[] = [];
  for (let s = 0; s < charts; s++) {
    const ids = Array.from({ length: parts }, (_, i) => `${s}p${i}`);
    slides.set("s" + s, [
      mk("a", { [CHART_TAG]: "{}", [CHART_DRAW_TAG]: NONCE, [CHART_PARTS_TAG]: JSON.stringify(ids) }),
      ...ids.map((id) => mk(id, { [CHART_OWNER_TAG]: owner("a") })),
    ]);
    entries.push({ it: { target: { slideId: "s" + s, shapeId: "a", partIds: ids } } });
  }
  const context = {
    sync: async () => {},
    presentation: {
      slides: { getItemOrNullObject: (id: string) => ({ shapes: { items: slides.get(id), load() {} } }) },
    },
  };
  return { context, entries, counter };
}

describe("the claims read's sync cap grows with the listed parts, its byte budget does not", () => {
  for (const [charts, parts] of [
    [50, 60],
    [12, 401],
  ] as const) {
    it(`${charts} ungrouped charts of ${parts} parts: every listed part is recognised as the chart's own`, async () => {
      const d = deck(charts, parts, (a) => `${a}:${NONCE}`);
      const v = await partsNamedByAnotherChart(d.context as never, d.entries as never[]);
      expect([...v.leave.values()].reduce((n, set) => n + set.size, 0)).toBe(0);
      expect(v.foreign.size).toBe(0);
    }, 60000);
  }

  it("3,000 listed parts with 32 MiB owner tags: bytes asked stay within the run's budget plus one ramped batch, the parts are left", async () => {
    const big = "1".repeat(32 * MIB);
    const d = deck(50, 60, () => big);
    const v = await partsNamedByAnotherChart(d.context as never, d.entries as never[]);
    expect(d.counter.bytes).toBeLessThanOrEqual(MAX_CLAIM_BYTES_PER_RUN + CLAIM_SHAPES_PER_SYNC_MAX * 32 * MIB);
    expect(v.owned.size).toBe(0);
  }, 60000);
});
