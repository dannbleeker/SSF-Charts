// @vitest-environment jsdom
/**
 * A deck in another language is read in full, not failed closed.
 *
 * Page furniture is recognised by its English and Danish default names only. A German or French web deck's
 * Date, Footer and Slide-number placeholders refuse the tag read under names we do not know, and are found by
 * the bisect. The bisect's budget was 40 syncs for the whole read and shared out after every group had been
 * asked, so one layout of three refusers over 41 slides, two layouts over 30, or one refuser a slide over 10
 * failed EVERY slide closed, and an Update left the old chart's parts as strays. Now a rejected group is
 * searched at once, so the names it finds spare every later group, and the search probes at the refusers'
 * average gap. A readable placeholder that holds a chart's nonce is still seen among the refusers.
 */
import { describe, expect, it } from "vitest";
import { MAX_BISECT_SYNCS, partsNamedByAnotherChart } from "../src/render/parts-named";

interface Slide {
  /** Placeholder names, in order. */
  names: string[];
  /** A readable placeholder (by index) that holds this chart's own nonce, a copy. */
  nonceHolder?: number;
}

function deck(slides: Slide[], refuses: (name: string) => boolean) {
  let syncs = 0;
  let pending = 0;
  const tag = (value: string | undefined, bad: boolean) => ({
    isNullObject: value === undefined,
    value: value ?? "",
    load() {
      if (bad) pending++;
    },
    untrack() {},
  });
  const shape = (id: string, type: string, tags: Record<string, string>, name: string, bad = false) => ({
    id,
    type,
    name,
    tags: { getItemOrNullObject: (n: string) => tag(tags[n], bad && n === "POWERCHART_DRAW") },
  });
  const byId = new Map<string, unknown>();
  const entries: unknown[] = [];
  slides.forEach((s, i) => {
    const items = [
      shape(
        `a${i}`,
        "GeometricShape",
        { POWERCHART_CONFIG: "{}", POWERCHART_DRAW: `n${i}`, POWERCHART_PARTS: `["p${i}"]` },
        "chart",
      ),
      shape("p" + i, "GeometricShape", { POWERCHART_OWNER: `a${i}:n${i}` }, "part"),
    ];
    s.names.forEach((nm, k) => {
      const tags: Record<string, string> = k === s.nonceHolder ? { POWERCHART_DRAW: `n${i}` } : {};
      items.push(shape(`ph${i}_${k}`, "Placeholder", tags, nm, refuses(nm)));
    });
    byId.set("s" + i, { shapes: { items, load() {} } });
    entries.push({ it: { target: { slideId: "s" + i, shapeId: "a" + i, partIds: ["p" + i] } } });
  });
  const context = {
    sync: async () => {
      syncs++;
      const bad = pending > 0;
      pending = 0;
      if (bad) throw new Error("GeneralException: rejected");
    },
    presentation: { slides: { getItemOrNullObject: (id: string) => byId.get(id) } },
  };
  return { context, entries, syncs: () => syncs };
}

async function run(slides: Slide[], refuses: (name: string) => boolean) {
  const d = deck(slides, refuses);
  const v = await partsNamedByAnotherChart(d.context as never, d.entries as never[]);
  return { owned: d.entries.map((e) => (v.owned.get(e as never) ?? new Set()).size), syncs: d.syncs() };
}

const german = (layout: number) => [`Datum-L${layout}`, `Fuss-L${layout}`, `Folie-L${layout}`, "Bild"];
const isGerman = (n: string) => /^(Datum|Fuss|Folie)-/.test(n);

describe("a localized deck is not failed closed", () => {
  for (const n of [41, 100, 400]) {
    it(`one layout of 3 unknown furniture names over ${n} slides: every slide proven owned`, async () => {
      const r = await run(
        Array.from({ length: n }, () => ({ names: german(0) })),
        isGerman,
      );
      expect(r.owned.filter((x) => x === 0).length, `${r.syncs} syncs`).toBe(0);
      expect(r.syncs, "the names are found once").toBeLessThan(60);
    });
  }

  it("two layouts (6 names) over 30 slides", async () => {
    const r = await run(
      Array.from({ length: 30 }, (_, s) => ({ names: [...german(s % 2), ...german(2 + (s % 2))] })),
      isGerman,
    );
    expect(r.owned.filter((x) => x === 0).length, `${r.syncs} syncs`).toBe(0);
  });

  it("twelve distinct refuser names across 100 slides", async () => {
    const names = [...Array.from({ length: 12 }, (_, i) => `Furn${i}`), "Bild"];
    const r = await run(
      Array.from({ length: 100 }, () => ({ names })),
      (n) => n.startsWith("Furn"),
    );
    expect(r.owned.filter((x) => x === 0).length, `${r.syncs} syncs`).toBe(0);
  });

  it("one uniquely named refuser on each of 50 slides stays inside the bound", async () => {
    const r = await run(
      Array.from({ length: 50 }, (_, s) => ({ names: [`Uniq${s}`, "Bild", "Bild2", "Bild3"] })),
      (n) => n.startsWith("Uniq"),
    );
    expect(r.owned.filter((x) => x === 0).length, `${r.syncs} syncs`).toBe(0);
    expect(r.syncs).toBeLessThanOrEqual(MAX_BISECT_SYNCS + 10);
  });

  it("never fails open: a readable placeholder holding the nonce is still seen among the refusers", async () => {
    const slides = Array.from({ length: 60 }, (_, s) => ({
      names: german(0),
      nonceHolder: s === 30 ? 3 : undefined,
    }));
    const r = await run(slides, isGerman);
    expect(r.owned[30], "the copy's slide leaves its part alone").toBe(0);
    expect(r.owned.filter((x) => x === 0).length, "and no other slide fails closed").toBe(1);
  });
});
