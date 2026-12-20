// @vitest-environment jsdom
/**
 * The claims read (which shapes name a chart's parts) asks for every tag text under ONE budget for the whole read,
 * at the real 32 MiB tag cap. The budget was per slide and the first batch of eight shapes was per slide too, so
 * twelve slides of 32 MiB decoys moved 6,144 MiB; the owner tags of the listed parts and the draw tags of the
 * updated anchors were asked whole in the first sync whatever their length (200 owner tags: 6,400 MiB). A real owner
 * is `<anchor id>:<nonce>`.
 */
import { describe, expect, it } from "vitest";
import { CHART_DRAW_TAG, CHART_OWNER_TAG, CHART_PARTS_TAG, CHART_TAG } from "../src/render/chart-tags";
import { MAX_CLAIM_BYTES_PER_SLIDE } from "../src/render/parts-claims";
import { MAX_CLAIM_VALUE_SYNCS, partsNamedByAnotherChart } from "../src/render/parts-named";

const MIB = 1024 * 1024;
const BIG = "1".repeat(32 * MIB);

type Tags = Record<string, string>;

function deck(slideCount: number, others: (s: number) => Record<string, Tags>, listed: (s: number) => string[]) {
  const counter = { bytes: 0, syncs: 0 };
  const tag = (v: string | undefined) => ({
    isNullObject: v === undefined,
    value: v ?? "",
    load(spec?: string) {
      if (v !== undefined && (spec === undefined || /(^|[,\s/])value($|[,\s])/.test(spec))) counter.bytes += v.length;
    },
    untrack() {},
  });
  const mk = (id: string, tags: Tags) => ({
    id,
    type: "GeometricShape",
    name: id,
    tags: { getItemOrNullObject: (n: string) => tag(tags[n]) },
  });
  const slides = new Map<string, unknown[]>();
  const entries: unknown[] = [];
  for (let s = 0; s < slideCount; s++) {
    const items = [
      mk("a", { [CHART_TAG]: "{}", [CHART_DRAW_TAG]: "n1", [CHART_PARTS_TAG]: JSON.stringify(listed(s)) }),
    ];
    for (const [id, tags] of Object.entries(others(s))) items.push(mk(id, tags));
    slides.set("s" + s, items);
    entries.push({ it: { target: { slideId: "s" + s, shapeId: "a", partIds: listed(s) } } });
  }
  const context = {
    sync: async () => {
      counter.syncs++;
    },
    presentation: {
      slides: { getItemOrNullObject: (id: string) => ({ shapes: { items: slides.get(id), load() {} } }) },
    },
  };
  return { context, entries, counter };
}

describe("the claims read's budget is the whole read's, and covers owner and draw tags", () => {
  it("twelve slides of 32 MiB decoy parts and draw tags: bytes asked stay within one slide's budget + one batch", async () => {
    const decoys = () =>
      Object.fromEntries(
        Array.from({ length: 20 }, (_, i) => ["x" + i, { [CHART_PARTS_TAG]: BIG, [CHART_DRAW_TAG]: BIG }]),
      );
    const d = deck(12, decoys, () => ["p"]);
    const v = await partsNamedByAnotherChart(d.context as never, d.entries as never[]);
    expect(d.counter.bytes).toBeLessThanOrEqual(MAX_CLAIM_BYTES_PER_SLIDE + 8 * 2 * 32 * MIB);
    // The slides it could not read are not called clear: every chart keeps its parts.
    expect(v.owned.size).toBe(0);
  }, 120000);

  it("200 listed shapes with 32 MiB owner tags: bytes asked stay within one slide's budget + one batch, the parts are left", async () => {
    const ids = Array.from({ length: 200 }, (_, i) => "p" + i);
    const d = deck(
      1,
      () => Object.fromEntries(ids.map((id) => [id, { [CHART_OWNER_TAG]: BIG }])),
      () => ids,
    );
    const v = await partsNamedByAnotherChart(d.context as never, d.entries as never[]);
    expect(d.counter.bytes).toBeLessThanOrEqual(MAX_CLAIM_BYTES_PER_SLIDE + 8 * 32 * MIB);
    expect(v.owned.size).toBe(0);
    expect([...v.leave.values()][0]?.size).toBe(200);
  }, 120000);

  it("a 32 MiB draw tag on the updated anchor itself is not asked past the budget and its parts are left", async () => {
    const ids = ["p0", "p1"];
    const d = deck(
      1,
      () => Object.fromEntries(ids.map((id) => [id, { [CHART_OWNER_TAG]: "a:n1" }])),
      () => ids,
    );
    // Replace the anchor's draw tag by a hostile one: a 32 MiB nonce is no nonce.
    const anchor = (
      d.context.presentation.slides.getItemOrNullObject("s0").shapes.items as {
        tags: { getItemOrNullObject: (n: string) => unknown };
      }[]
    )[0];
    const real = anchor.tags.getItemOrNullObject.bind(anchor.tags);
    anchor.tags.getItemOrNullObject = (n: string) =>
      n === CHART_DRAW_TAG ? { isNullObject: false, value: BIG, load() {}, untrack() {} } : real(n);
    const v = await partsNamedByAnotherChart(d.context as never, d.entries as never[]);
    expect(v.owned.size).toBe(0);
    expect([...v.leave.values()][0]?.size).toBe(2);
  });

  it("a slide of 400 other tagged shapes is read in a bounded number of syncs, and a run past the cap fails closed", async () => {
    const many = Object.fromEntries(
      Array.from({ length: 400 }, (_, i) => ["o" + i, { [CHART_DRAW_TAG]: "n" + (i + 9), [CHART_PARTS_TAG]: '["z"]' }]),
    );
    const d = deck(
      1,
      () => ({ p: { [CHART_OWNER_TAG]: "a:n1" }, ...many }),
      () => ["p"],
    );
    await partsNamedByAnotherChart(d.context as never, d.entries as never[]);
    expect(d.counter.syncs).toBeLessThanOrEqual(10);

    // Four thousand shapes cannot be read in MAX_CLAIM_VALUE_SYNCS: the rest is unread, so the chart keeps its parts.
    const huge = Object.fromEntries(
      Array.from({ length: 4000 }, (_, i) => [
        "o" + i,
        { [CHART_DRAW_TAG]: "n" + (i + 9), [CHART_PARTS_TAG]: '["z"]' },
      ]),
    );
    const h = deck(
      1,
      () => ({ p: { [CHART_OWNER_TAG]: "a:n1" }, ...huge }),
      () => ["p"],
    );
    const v = await partsNamedByAnotherChart(h.context as never, h.entries as never[]);
    expect(h.counter.syncs).toBeLessThanOrEqual(MAX_CLAIM_VALUE_SYNCS + 6);
    expect(v.owned.size).toBe(0);
  });
});
