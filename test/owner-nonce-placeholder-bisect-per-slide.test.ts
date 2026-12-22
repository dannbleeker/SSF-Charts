// @vitest-environment jsdom
/**
 * The placeholder bisect is not starved, shared between slides, or fooled by a read the host cut short.
 *
 * A budget of 6 bisecting syncs for the whole deck failed a slide closed when one refuser sat among 33
 * placeholders, when 4 refused, when a clean slide came after a hostile one, and when two web slides
 * each held a date and a footer refuser. And the last suspect of a bisect was marked "no nonce"
 * without being asked alone, so a rejection with no refuser in it (a read the host cut for size)
 * hid a readable nonce holder behind it.
 */
import { describe, expect, it } from "vitest";
import { partsNamedByAnotherChart } from "../src/render/parts-named";

interface SlideSpec {
  placeholders: number;
  refusers?: number[];
  holder?: number;
}
interface Opts {
  slides: SlideSpec[];
  rejectAbove?: number;
}

function deck(o: Opts) {
  let syncs = 0;
  let pending = 0;
  let bad = false;
  const tag = (v: string | undefined, isBad: boolean) => ({
    isNullObject: v === undefined,
    value: v ?? "",
    load() {
      pending++;
      if (isBad) bad = true;
    },
    untrack() {},
  });
  const shape = (id: string, type: string, tags: Record<string, string>, isBad = false) => ({
    id,
    type,
    tags: { getItemOrNullObject: (n: string) => tag(tags[n], isBad && n === "POWERCHART_DRAW") },
  });
  const slides = new Map<string, unknown[]>();
  const entries: unknown[] = [];
  o.slides.forEach((s, si) => {
    const items = [
      shape(`a${si}`, "GeometricShape", {
        POWERCHART_CONFIG: "{}",
        POWERCHART_DRAW: `n${si}`,
        POWERCHART_PARTS: `["p${si}"]`,
      }),
      shape(`p${si}`, "GeometricShape", { POWERCHART_OWNER: `a${si}:n${si}` }),
    ];
    for (let k = 0; k < s.placeholders; k++)
      items.push(
        shape(
          `ph${si}_${k}`,
          "Placeholder",
          k === s.holder ? { POWERCHART_DRAW: `n${si}` } : {},
          s.refusers?.includes(k),
        ),
      );
    slides.set(`s${si}`, items);
    entries.push({ it: { target: { slideId: `s${si}`, shapeId: `a${si}`, partIds: [`p${si}`] } } });
  });
  const context = {
    sync: async () => {
      syncs++;
      const rej = bad || (o.rejectAbove !== undefined && pending > o.rejectAbove);
      pending = 0;
      bad = false;
      if (rej) throw new Error("GeneralException: rejected");
    },
    presentation: {
      slides: { getItemOrNullObject: (id: string) => ({ shapes: { items: slides.get(id), load() {} } }) },
    },
  };
  return { context, entries, syncs: () => syncs };
}
async function owned(o: Opts) {
  const d = deck(o);
  const v = await partsNamedByAnotherChart(d.context as never, d.entries as never[]);
  return { owned: d.entries.map((e) => (v.owned.get(e as never) ?? new Set()).size), syncs: d.syncs() };
}

describe("parts-named bisect budget ", () => {
  it("F2a: ONE refusing placeholder among 33 must not fail the slide closed", async () => {
    const r = await owned({ slides: [{ placeholders: 33, refusers: [0] }] });
    expect(r.owned, `owned parts per slide; ${r.syncs} syncs`).toEqual([1]);
  });
  it("F2b: FOUR refusing placeholders fail the slide closed", async () => {
    const r = await owned({ slides: [{ placeholders: 4, refusers: [0, 1, 2, 3] }] });
    expect(r.owned, `${r.syncs} syncs`).toEqual([1]);
  });
  it("F2c: a hostile slide 4 refusers fail a CLEAN slide chart (budget is deck-global)", async () => {
    const r = await owned({ slides: [{ placeholders: 4, refusers: [0, 1, 2, 3] }, { placeholders: 5 }] });
    expect(r.owned[1], `clean slide owned=${r.owned[1]} (hostile=${r.owned[0]}); ${r.syncs} syncs`).toBe(1);
  });
  it("F2d: web deck, 2 slides each with date+footer refusing placeholders", async () => {
    const r = await owned({ slides: [0, 1].map(() => ({ placeholders: 3, refusers: [0, 1] })) });
    expect(r.owned, `${r.syncs} syncs`).toEqual([1, 1]);
  });
  it("F2e: size-limited rejection (no refuser) must not mark the never-asked LAST placeholder as no-nonce", async () => {
    const r = await owned({ slides: [{ placeholders: 60, holder: 59 }], rejectAbove: 30 });
    expect(r.owned, `holder ph59 holds nonce but part counted owned; ${r.syncs} syncs`).toEqual([0]);
  });
});
