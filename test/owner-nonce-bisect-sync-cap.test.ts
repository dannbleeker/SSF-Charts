// @vitest-environment jsdom
/**
 * The placeholder bisect has a sync budget for the whole read.
 *
 * 200 refusing placeholders with a name each on one slide used to cost ~1,390 syncs and 45 s: only the
 * read's deadline bounded the search. The search is capped now (`MAX_BISECT_SYNCS`); what the cap leaves
 * unread fails its slide closed (the parts are kept), never open, and a slide in a group that answered
 * is read in full whatever the refusers of another group cost.
 */
import { describe, expect, it } from "vitest";
import { MAX_BISECT_SYNCS, partsNamedByAnotherChart } from "../src/render/parts-named";

interface SlideSpec {
  placeholders: number;
  refusers: number;
}

function deck(specs: SlideSpec[]) {
  let syncs = 0;
  let bad = false;
  const tag = (v: string | undefined, isBad: boolean) => ({
    isNullObject: v === undefined,
    value: v ?? "",
    load() {
      if (isBad) bad = true;
    },
    untrack() {},
  });
  const shape = (id: string, type: string, tags: Record<string, string>, name: string, isBad = false) => ({
    id,
    type,
    name,
    tags: { getItemOrNullObject: (n: string) => tag(tags[n], isBad && n === "POWERCHART_DRAW") },
  });
  const slides = new Map<string, unknown[]>();
  const entries: unknown[] = [];
  specs.forEach((s, si) => {
    const items = [
      shape(
        `a${si}`,
        "GeometricShape",
        { POWERCHART_CONFIG: "{}", POWERCHART_DRAW: `n${si}`, POWERCHART_PARTS: `["p${si}"]` },
        "chart",
      ),
      shape(`p${si}`, "GeometricShape", { POWERCHART_OWNER: `a${si}:n${si}` }, "part"),
    ];
    for (let k = 0; k < s.placeholders; k++)
      items.push(shape(`ph${si}_${k}`, "Placeholder", {}, `Bild ${si}-${k}`, k < s.refusers));
    slides.set(`s${si}`, items);
    entries.push({ it: { target: { slideId: `s${si}`, shapeId: `a${si}`, partIds: [`p${si}`] } } });
  });
  const context = {
    sync: async () => {
      syncs++;
      const rej = bad;
      bad = false;
      if (rej) throw new Error("GeneralException: rejected");
    },
    presentation: {
      slides: { getItemOrNullObject: (id: string) => ({ shapes: { items: slides.get(id), load() {} } }) },
    },
  };
  return { context, entries, syncs: () => syncs };
}

async function run(specs: SlideSpec[]) {
  const d = deck(specs);
  const v = await partsNamedByAnotherChart(d.context as never, d.entries as never[]);
  return { owned: d.entries.map((e) => (v.owned.get(e as never) ?? new Set()).size), syncs: d.syncs() };
}

describe("the placeholder bisect is capped per read", () => {
  it("200 uniquely named refusers on one slide cost a bounded number of syncs and fail the slide closed", async () => {
    const r = await run([{ placeholders: 200, refusers: 200 }]);
    expect(r.syncs, "syncs").toBeLessThanOrEqual(MAX_BISECT_SYNCS + 10);
    expect(r.owned, "the slide's part is not proven owned: the read failed closed").toEqual([0]);
  });

  it("the cap holds across a deck of such slides", async () => {
    const r = await run(Array.from({ length: 20 }, () => ({ placeholders: 200, refusers: 200 })));
    expect(r.syncs, "syncs").toBeLessThanOrEqual(MAX_BISECT_SYNCS + 20 + 10);
    expect(r.owned.every((n) => n === 0)).toBe(true);
  });

  it("a clean slide in a group that answered is read in full beside a hostile one", async () => {
    const r = await run([
      { placeholders: 200, refusers: 200 },
      { placeholders: 5, refusers: 0 },
    ]);
    expect(r.owned, `${r.syncs} syncs`).toEqual([0, 1]);
  });

  it("a few refusers are still found inside the budget and the slide is read", async () => {
    const r = await run([{ placeholders: 33, refusers: 3 }]);
    expect(r.owned, `${r.syncs} syncs`).toEqual([1]);
    expect(r.syncs).toBeLessThanOrEqual(MAX_BISECT_SYNCS + 10);
  });
});
