// @vitest-environment jsdom
/**
 * THE CLAIMS READ ASKS FOR A TAG'S KEY FIRST, AND READS THE TEXT OF THE REST UNDER A BYTE BUDGET.
 *
 * `partsNamedByAnotherChart` transferred the draw tag and the parts tag of EVERY shape on a slide (and the config tag
 * of every listed one) and counted what came back against `MAX_CLAIM_BYTES_PER_SLIDE` afterwards. A 32 MiB tag of
 * repeated bytes is about 32 KB in a .pptx, so a small deck made an update of one ungrouped chart receive gigabytes.
 * Counted by the tag loads that asked for the text, never by the clock.
 */
import { describe, expect, it } from "vitest";
import { CHART_DRAW_TAG, CHART_OWNER_TAG, CHART_PARTS_TAG, CHART_TAG } from "../src/render/chart-tags";
import { MAX_CLAIM_BYTES_PER_SLIDE } from "../src/render/parts-claims";
import { partsNamedByAnotherChart } from "../src/render/parts-named";

const MIB = 1024 * 1024;

/** One slide: a chart anchor `a` listing `part`, the part, `plain` untagged shapes and the given extra shapes. */
function slide(extra: Record<string, Record<string, string>>, plain: number, partTags: Record<string, string>) {
  const valueLoads: string[] = [];
  const tag = (name: string, v: string | undefined) => ({
    isNullObject: v === undefined,
    value: v ?? "",
    load(spec?: string) {
      if (spec === undefined || /(^|[,\s/])value($|[,\s])/.test(spec)) valueLoads.push(name);
    },
    untrack() {},
  });
  const mk = (id: string, tags: Record<string, string>) => ({
    id,
    type: "GeometricShape",
    name: id,
    tags: { getItemOrNullObject: (n: string) => tag(n, tags[n]) },
  });
  const items = [
    mk("a", { [CHART_TAG]: "{}", [CHART_DRAW_TAG]: "n1", [CHART_PARTS_TAG]: JSON.stringify(["p"]) }),
    mk("p", partTags),
  ];
  for (let i = 0; i < plain; i++) items.push(mk(`plain${i}`, {}));
  for (const [id, tags] of Object.entries(extra)) items.push(mk(id, tags));
  const context = {
    sync: async () => {},
    presentation: { slides: { getItemOrNullObject: () => ({ shapes: { items, load() {} } }) } },
  };
  const entries = [{ it: { target: { slideId: "s1", shapeId: "a", partIds: ["p"] } } }];
  return { context, entries, valueLoads };
}

const loadsOf = (all: string[], key: string) => all.filter((k) => k === key).length;

describe("the claims read of a slide", () => {
  it("transfers the draw and parts text of the shapes that carry them, and of no other", async () => {
    const owned = { [CHART_OWNER_TAG]: "a:n1" };
    const s = slide({ other: { [CHART_PARTS_TAG]: JSON.stringify(["z"]), [CHART_DRAW_TAG]: "n2" } }, 80, owned);
    const v = await partsNamedByAnotherChart(s.context as never, s.entries as never[]);
    expect(v.owned.get(s.entries[0] as never)).toEqual(new Set(["p"]));
    // The anchor and the one other shape: two parts tags and two draw tags among 83 shapes.
    expect(loadsOf(s.valueLoads, CHART_PARTS_TAG)).toBe(2);
    expect(loadsOf(s.valueLoads, CHART_DRAW_TAG)).toBe(2);
    // The listed part's owner is read, and no config tag is read for its text at all.
    expect(loadsOf(s.valueLoads, CHART_OWNER_TAG)).toBe(1);
    expect(loadsOf(s.valueLoads, CHART_TAG)).toBe(0);
  });

  it("stops asking once a slide's parts tags have used the byte budget, and fails the slide closed", async () => {
    const big = "1".repeat(3 * MIB);
    const extra = Object.fromEntries(Array.from({ length: 40 }, (_, i) => [`x${i}`, { [CHART_PARTS_TAG]: big }]));
    // A legacy part: no owner tag, so only the claims index can clear it.
    const s = slide(extra, 0, {});
    const v = await partsNamedByAnotherChart(s.context as never, s.entries as never[]);
    // Far fewer than the 41 parts tags of the slide: the budget plus the one batch that passed it.
    expect(loadsOf(s.valueLoads, CHART_PARTS_TAG)).toBeLessThanOrEqual(1 + 8);
    expect(loadsOf(s.valueLoads, CHART_PARTS_TAG) * 3 * MIB).toBeGreaterThan(MAX_CLAIM_BYTES_PER_SLIDE);
    // Failed closed: the part nobody can vouch for is left alone, never deleted.
    expect(v.leave.get(s.entries[0] as never)).toEqual(new Set(["p"]));
  });
});
