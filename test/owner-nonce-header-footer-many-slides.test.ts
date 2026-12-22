// @vitest-environment jsdom
/**
 * A web deck with Header & Footer does not fail closed on every update.
 *
 * Each slide of such a deck holds a title, a body, and the date, footer and slide-number placeholders;
 * the last three reject any call addressed to them and take the whole sync with them (office-js#6237).
 * The draw tags of placeholders were bisected for the refusers across the whole deck with a budget of 6
 * syncs: one slide's three refusers spent it, and every later slide's placeholders were left unread,
 * so with 2 or more slides updated every chart was treated as unprovable and left strays, on every
 * update. The known furniture placeholders are not asked (they count as holding no nonce, as a
 * placeholder rejected alone always did), so the cost no longer depends on the number of slides.
 */
import { describe, expect, it } from "vitest";
import { partsNamedByAnotherChart } from "../src/render/parts-named";

interface Ph {
  name: string;
  bad: boolean;
}

const HEADER_FOOTER: Ph[] = [
  { name: "Title 1", bad: false },
  { name: "Content Placeholder 2", bad: false },
  { name: "Date Placeholder 3", bad: true },
  { name: "Footer Placeholder 4", bad: true },
  { name: "Slide Number Placeholder 5", bad: true },
];

/** `n` slides, each a chart anchor with one part and `layout`'s placeholders, the `bad` ones rejecting any sync that reads them. */
function deck(n: number, layout: Ph[], holder?: { slide: number; at: number }) {
  let syncs = 0;
  let pending = false;
  const tag = (v: string | undefined, bad: boolean) => ({
    isNullObject: v === undefined,
    value: v ?? "",
    load() {
      if (bad) pending = true;
    },
    untrack() {},
  });
  const shape = (id: string, type: string, tags: Record<string, string>, name = "", bad = false) => ({
    id,
    type,
    name,
    tags: { getItemOrNullObject: (t: string) => tag(tags[t], bad && t === "POWERCHART_DRAW") },
  });
  const slideItems = new Map<string, unknown[]>();
  const entries: unknown[] = [];
  for (let s = 0; s < n; s++) {
    const items = [
      shape(`a${s}`, "GeometricShape", {
        POWERCHART_CONFIG: "{}",
        POWERCHART_DRAW: `n${s}`,
        POWERCHART_PARTS: `["p${s}"]`,
      }),
      shape(`p${s}`, "GeometricShape", { POWERCHART_OWNER: `a${s}:n${s}` }),
    ];
    layout.forEach((l, k) => {
      const holds = holder?.slide === s && holder.at === k;
      items.push(shape(`ph${s}_${k}`, "Placeholder", holds ? { POWERCHART_DRAW: `n${s}` } : {}, l.name, l.bad));
    });
    slideItems.set(`s${s}`, items);
    entries.push({ it: { target: { slideId: `s${s}`, shapeId: `a${s}`, partIds: [`p${s}`] } } });
  }
  const context = {
    sync: async () => {
      syncs++;
      const bad = pending;
      pending = false;
      if (bad) throw new Error("GeneralException: date placeholder");
    },
    presentation: {
      slides: { getItemOrNullObject: (id: string) => ({ shapes: { items: slideItems.get(id), load() {} } }) },
    },
  };
  return { context, entries, syncs: () => syncs };
}

async function run(n: number, layout: Ph[], holder?: { slide: number; at: number }) {
  const d = deck(n, layout, holder);
  const verdict = await partsNamedByAnotherChart(d.context as never, d.entries as never[]);
  const owned = d.entries.filter((e) => (verdict.owned.get(e as never)?.size ?? 0) === 1).length;
  return { owned, syncs: d.syncs() };
}

describe("a Header & Footer deck on the web", () => {
  it("every updated chart keeps its proven-owned part, at 1, 2, 12 and 50 slides, in the same number of syncs", async () => {
    const seen: string[] = [];
    const syncs: number[] = [];
    for (const n of [1, 2, 12, 50]) {
      const r = await run(n, HEADER_FOOTER);
      seen.push(`${n} slides: ${r.syncs} syncs, owned ${r.owned}/${n}`);
      syncs.push(r.syncs);
      expect(r.owned, seen.join("; ")).toBe(n);
    }
    // list, ask which shapes carry a tag (keys), read the text of those, read the readable placeholders: four,
    // whatever the deck holds. It was three, with the keys and the text in one sync, which transferred the draw and
    // parts text of every shape of every slide (see test/parts-named-reads-tag-keys-before-values.test.ts).
    // Since round 29 the claims read batches the owner and anchor values under one byte budget (first batch 8 items), so
    // a deck of 12 or 50 slides needs a fifth and a sixth sync. Dann approved raising these bounds on 2026-12-20.
    expect(syncs, seen.join("; ")).toEqual([4, 4, 5, 6]);
  });

  it("Danish placeholder names are furniture too", async () => {
    const danish: Ph[] = [
      { name: "Titel 1", bad: false },
      { name: "Pladsholder til dato 3", bad: true },
      { name: "Pladsholder til sidefod 4", bad: true },
      { name: "Pladsholder til diasnummer 5", bad: true },
    ];
    const r = await run(12, danish);
    expect(r, `${r.syncs} syncs`).toEqual({ owned: 12, syncs: 5 });
  });

  it("a readable placeholder holding the chart's nonce is still seen", async () => {
    const d = deck(12, HEADER_FOOTER, { slide: 7, at: 1 });
    const verdict = await partsNamedByAnotherChart(d.context as never, d.entries as never[]);
    const owned = d.entries.map((e) => verdict.owned.get(e as never)?.size ?? 0);
    expect(owned.filter((n) => n === 1).length, `${d.syncs()} syncs`).toBe(11);
    expect(owned[7]).toBe(0);
  });

  it("an unknown refuser on every slide is searched for once and its name spares the other slides", async () => {
    const odd: Ph[] = [
      { name: "Title 1", bad: false },
      { name: "Zone 9", bad: true },
    ];
    const r = await run(12, odd);
    expect(r.owned, `${r.syncs} syncs`).toBe(12);
    // 12: the 10 it was, the sync that asks which shapes carry a tag before reading their text, and the one more the
    // budgeted claims read needs since round 29 (Dann approved raising 11 to 12 on 2026-12-20).
    expect(r.syncs, "syncs for 12 slides of one unrecognised refuser").toBeLessThanOrEqual(12);
  });
});
