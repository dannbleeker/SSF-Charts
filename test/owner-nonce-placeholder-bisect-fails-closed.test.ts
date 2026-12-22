// @vitest-environment jsdom
/**
 * A placeholder the host refuses hides its readable neighbours only when the read gives up.
 *
 * The draw tag of every placeholder is read so a nonce one of them holds is counted. A rejected
 * read is bisected, and when the batch deadline ended with groups unread, those
 * placeholders were recorded as holding NO nonce, so a readable placeholder holding the chart's
 * nonce went unseen and the part was treated as proven-owned. Now: a placeholder rejected ALONE
 * holds no nonce; anything left unread by the deadline fails its slide closed. (There was a count of
 * bisecting syncs too: it starved a slide beside a hostile one, and is gone.)
 */
import { afterEach, describe, expect, it } from "vitest";
import { partsNamedByAnotherChart } from "../src/render/parts-named";
import { _setBatchTimeoutForTest } from "../src/render/host-timing";

afterEach(() => _setBatchTimeoutForTest(45_000));

interface Opts {
  placeholders: number;
  refusers?: number[];
  holder?: number;
  syncMs?: number;
}

/** One slide: anchor a0 (nonce n0), part p0, placeholders of which `refusers` reject any sync that reads them. */
function deck(o: Opts) {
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
  const shape = (id: string, type: string, tags: Record<string, string>, bad = false) => ({
    id,
    type,
    tags: { getItemOrNullObject: (n: string) => tag(tags[n], bad && n === "POWERCHART_DRAW") },
  });
  const items = [
    shape("a0", "GeometricShape", { POWERCHART_CONFIG: "{}", POWERCHART_DRAW: "n0", POWERCHART_PARTS: '["p0"]' }),
    shape("p0", "GeometricShape", { POWERCHART_OWNER: "a0:n0" }),
  ];
  for (let k = 0; k < o.placeholders; k++)
    items.push(
      shape(`ph${k}`, "Placeholder", k === o.holder ? { POWERCHART_DRAW: "n0" } : {}, o.refusers?.includes(k)),
    );
  const entry = { it: { target: { slideId: "s0", shapeId: "a0", partIds: ["p0"] } } };
  const context = {
    sync: async () => {
      syncs++;
      if (o.syncMs) await new Promise((r) => setTimeout(r, o.syncMs));
      const bad = pending;
      pending = false;
      if (bad) throw new Error("GeneralException: date placeholder");
    },
    presentation: { slides: { getItemOrNullObject: () => ({ shapes: { items, load() {} } }) } },
  };
  return { context, entry, syncs: () => syncs };
}

async function owned(o: Opts) {
  const d = deck(o);
  const verdict = await partsNamedByAnotherChart(d.context as never, [d.entry] as never[]);
  return { parts: [...(verdict.owned.get(d.entry as never) ?? [])], syncs: d.syncs() };
}

describe("placeholder reads that end with groups unread", () => {
  it("one refuser among 40 is bisected to and holds no nonce: the part stays proven-owned", async () => {
    const r = await owned({ placeholders: 40, refusers: [7] });
    expect(r.parts, `${r.syncs} syncs`).toEqual(["p0"]);
  });

  it("one refuser does not hide the readable holder beside it", async () => {
    const r = await owned({ placeholders: 40, refusers: [7], holder: 39 });
    expect(r.parts, `${r.syncs} syncs`).toEqual([]);
  });

  it("many refusers are all found, with no sync budget to outrun: the holder behind them is still seen", async () => {
    const r = await owned({ placeholders: 40, refusers: [1, 5, 9, 13, 17, 21, 25, 29, 33], holder: 39 });
    expect(r.parts, `${r.syncs} syncs: the holder was not read and the part counted as owned`).toEqual([]);
  });

  it("the deadline ending the read fails the slide closed", async () => {
    _setBatchTimeoutForTest(300);
    const r = await owned({ placeholders: 4000, holder: 3999, syncMs: 30 });
    expect(r.parts, `${r.syncs} syncs`).toEqual([]);
  }, 20000);
});
