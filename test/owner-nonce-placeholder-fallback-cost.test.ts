// @vitest-environment jsdom
/**
 * One refusing placeholder does not turn the batch into a sync per placeholder.
 *
 * When the sync that reads every placeholder's draw tag was rejected, each placeholder of every
 * slide was re-read in a sync of its own, one after the other and with no shared deadline: 50
 * slides of 3 placeholders cost 150 more syncs, and a hung read cost a full timeout each. The
 * rejected read is now bisected in a bounded number of further syncs inside one batch deadline;
 * what is not read by then counts as holding no nonce, like a refuser.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { partsNamedByAnotherChart } from "../src/render/parts-named";
import { _setBatchTimeoutForTest } from "../src/render/host-timing";
import {
  CHART_DRAW_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { faults, installHost, makeDatePlaceholder, makePlaceholder, makeSlide } from "./helpers/office-host";

afterEach(() => {
  _setBatchTimeoutForTest(45_000);
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});

type Refusal = "reject" | "hang";

/**
 * `slides` slides, each a chart anchor with one part and `placeholders` placeholders, the first of which
 * misbehaves. It is the date placeholder of a Header & Footer deck, named as the host lists it: the known
 * refusers are not asked, so the cost does not grow with the slides.
 */
function deck(slides: number, placeholders: number, refusal: Refusal) {
  let syncs = 0;
  let pending: boolean[] = [];
  const tag = (value: string | undefined, bad: boolean) => ({
    isNullObject: value === undefined,
    value: value ?? "",
    load() {
      if (bad) pending.push(true);
    },
    untrack() {},
  });
  const byId = new Map<string, unknown>();
  const entries: unknown[] = [];
  for (let s = 0; s < slides; s++) {
    const shape = (id: string, type: string, tags: Record<string, string>, bad = false) => ({
      id,
      type,
      name: bad ? "Date Placeholder 3" : "Placeholder",
      tags: { getItemOrNullObject: (n: string) => tag(tags[n], bad && n === CHART_DRAW_TAG) },
    });
    const items = [
      shape("a" + s, "GeometricShape", {
        POWERCHART_CONFIG: "{}",
        POWERCHART_DRAW: "n" + s,
        POWERCHART_PARTS: JSON.stringify(["p" + s]),
      }),
      shape("p" + s, "GeometricShape", { POWERCHART_OWNER: `a${s}:n${s}` }),
    ];
    for (let k = 0; k < placeholders; k++) items.push(shape(`ph${s}_${k}`, "Placeholder", {}, k === 0));
    byId.set("s" + s, { shapes: { items, load() {} } });
    entries.push({ it: { target: { slideId: "s" + s, shapeId: "a" + s, partIds: ["p" + s] } } });
  }
  const context = {
    sync: async () => {
      syncs++;
      const bad = pending.length > 0;
      pending = [];
      if (!bad) return;
      if (refusal === "hang") return new Promise<void>(() => undefined);
      throw new Error("GeneralException: date placeholder");
    },
    presentation: { slides: { getItemOrNullObject: (id: string) => byId.get(id) } },
  };
  return { context, entries, syncs: () => syncs };
}

describe("placeholder draw-tag read cost", () => {
  it("a refuser on every slide of a 50-slide deck costs a handful of syncs, not one per placeholder", async () => {
    const { context, entries, syncs } = deck(50, 3, "reject");
    const verdict = await partsNamedByAnotherChart(context as never, entries as never[]);
    expect(verdict.foreign.size, "a refusing placeholder made a chart foreign").toBe(0);
    expect(syncs(), "context.sync calls for 50 slides x 3 placeholders").toBeLessThan(10);
  });

  it("a hung read is bounded by the one batch deadline, not paid once per placeholder", async () => {
    _setBatchTimeoutForTest(150);
    const { context, entries, syncs } = deck(6, 20, "hang");
    const started = Date.now();
    const verdict = await partsNamedByAnotherChart(context as never, entries as never[]);
    const took = Date.now() - started;
    expect(verdict.foreign.size, "a hung placeholder made a chart foreign").toBe(0);
    expect(took, `120 hung reads took ${took} ms with a 150 ms deadline (${syncs()} syncs)`).toBeLessThan(500);
  });
});

describe("a refuser beside a readable holder on a small slide", () => {
  const cfg = {
    kind: "stacked",
    ...DEFAULT_SIZE,
    data: { categories: ["A", "B"], series: [{ name: "S1", values: [3, 4] }] },
  } as ChartConfig;
  const second = { ...cfg, kind: "clustered", title: "Edited" } as ChartConfig;

  it("still sees the nonce the readable placeholder holds", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    faults.refuseGroups = 1000;
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
    const shapes = slide.created.slice();
    const anchor = shapes.find((s) => s.tagStore.get(CHART_TAG))!;
    const holder = makePlaceholder("Body", { left: 40, top: 300, width: 30, height: 10 });
    holder.tagStore.set(CHART_DRAW_TAG, anchor.tagStore.get(CHART_DRAW_TAG)!);
    slide.created.push(
      makeDatePlaceholder(),
      makePlaceholder("Body", { left: 40, top: 340, width: 30, height: 10 }),
      holder,
    );
    const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchor.id);
    await updateChartsInSlides([
      { scene: buildChart(second), target: found[0].target, opts: { tagData: JSON.stringify(second) } },
    ]);
    const alive = shapes.filter((s) => s !== anchor && !s.deleted).length;
    expect(alive, "the refuser hid the holder behind it").toBe(shapes.length - 1);
  });
});
