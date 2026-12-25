/**
 * TWO READS OVER MANY SHAPES MOVED EVERY TAG VALUE AT ONCE, WITH NO BUDGET.
 *
 * A tag may hold 32 MiB and a host moves the whole value before its length is known. `chartPiecesLeft` asked the owner tag of
 * every engine-named shape (up to 2,000) in one sync and the parts list of every shape holding chart settings in another;
 * `removeOldChartIfBack` asked the owner tag of up to 200 shapes the deck's own parts list names in one. Both now go through
 * `readChartTagValues` under a budget, and a closed budget is the answer the read could not be made: false and "unknown".
 * Counted by the characters a value load would have moved, never by the clock.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { CHART_DRAW_TAG, CHART_OWNER_TAG, CHART_PARTS_TAG, CHART_TAG } from "../src/render/chart-tags";
import { removeOldChartIfBack } from "../src/render/old-chart-back";
import { chartPiecesLeft } from "../src/render/pieces-left";

const MIB = 1024 * 1024;

let moved = 0;

afterEach(() => {
  vi.unstubAllGlobals();
  moved = 0;
});

interface MockShape {
  id: string;
  name: string;
  type: string;
  deleted: boolean;
  isNullObject: boolean;
  load(spec?: string): void;
  delete(): void;
  tags: { getItemOrNullObject(key: string): unknown };
}

function shape(id: string, tags: Record<string, string>): MockShape {
  const s: MockShape = {
    id,
    name: id,
    type: "GeometricShape",
    deleted: false,
    get isNullObject() {
      return s.deleted;
    },
    load() {},
    delete() {
      s.deleted = true;
    },
    tags: {
      getItemOrNullObject(key: string) {
        const v = tags[key];
        return {
          isNullObject: v === undefined,
          key,
          value: v ?? "",
          load(spec?: string) {
            if (v !== undefined && (spec === undefined || /(^|,)value($|,)/.test(spec))) moved += v.length;
          },
          untrack() {},
        };
      },
    },
  } as MockShape;
  return s;
}

function host(items: MockShape[]) {
  const shapes = {
    items,
    load() {},
    getItemOrNullObject: (id: string) => items.find((s) => s.id === id) ?? shape(`missing-${id}`, {}),
  };
  const slide = { isNullObject: false, load() {}, shapes };
  const context = { sync: async () => {}, presentation: { slides: { getItemOrNullObject: () => slide } } };
  vi.stubGlobal("PowerPoint", { run: (fn: (c: unknown) => Promise<unknown>) => fn(context) });
}

const gone = { slideId: "s1", shapeId: "gone", nonce: "n1" };

describe("chartPiecesLeft", () => {
  it("control: loose engine shapes with no owner are said to be pieces", async () => {
    host([shape("bar-1", {}), shape("bar-2", {}), shape("bar-3", {})]);
    expect(await chartPiecesLeft(gone)).toBe(true);
  });

  it("control: a parts list of another chart still clears the shapes it names", async () => {
    host([
      shape("bar-1", {}),
      shape("bar-2", {}),
      shape("bar-3", {}),
      shape("other", { [CHART_TAG]: "{}", [CHART_PARTS_TAG]: JSON.stringify(["bar-2", "bar-3"]) }),
    ]);
    expect(await chartPiecesLeft(gone)).toBe(false);
  });

  it("does not ask the parts list of 300 decoy anchors", async () => {
    const decoys = Array.from({ length: 300 }, (_, i) =>
      shape(`d${i}`, { [CHART_TAG]: "{}", [CHART_PARTS_TAG]: "1".repeat(MIB) }),
    );
    host([shape("bar-1", {}), shape("bar-2", {}), shape("bar-3", {}), ...decoys]);
    expect(await chartPiecesLeft(gone)).toBe(false);
    expect(moved).toBeLessThan(8 * MIB);
  });

  it("stops asking a few anchors' large parts lists once the budget has closed, and says false", async () => {
    const decoys = Array.from({ length: 20 }, (_, i) =>
      shape(`d${i}`, { [CHART_TAG]: "{}", [CHART_PARTS_TAG]: "1".repeat(MIB) }),
    );
    host([shape("bar-1", {}), shape("bar-2", {}), shape("bar-3", {}), ...decoys]);
    expect(await chartPiecesLeft(gone)).toBe(false);
    expect(moved).toBeLessThanOrEqual(5 * MIB);
  });

  it("stops asking the owner tags of many engine-named shapes once the budget has closed, and says false", async () => {
    host(Array.from({ length: 100 }, (_, i) => shape(`bar-${i}`, { [CHART_OWNER_TAG]: "1".repeat(MIB) })));
    expect(await chartPiecesLeft(gone)).toBe(false);
    expect(moved).toBeLessThanOrEqual(5 * MIB);
  });
});

describe("removeOldChartIfBack", () => {
  const ids = Array.from({ length: 200 }, (_, i) => `bar-${i}`);
  const old = { slideId: "s1", shapeId: "gone", nonce: "n1", partIds: ids };

  it("control: the owned parts of an old chart that came back are taken out with it", async () => {
    const parts = ids.map((id) => shape(id, { [CHART_OWNER_TAG]: "gone:n1" }));
    const anchor = shape("gone", { [CHART_DRAW_TAG]: "n1" });
    host([anchor, ...parts]);
    expect(await removeOldChartIfBack(old)).toBe("removed");
    expect(parts.every((p) => p.deleted)).toBe(true);
  });

  it("stops asking the owner tags the deck's list names once the budget has closed, and says unknown", async () => {
    const parts = ids.map((id) => shape(id, { [CHART_OWNER_TAG]: "1".repeat(MIB) }));
    const anchor = shape("gone", { [CHART_DRAW_TAG]: "n1" });
    host([anchor, ...parts]);
    expect(await removeOldChartIfBack(old)).toBe("unknown");
    expect(moved).toBeLessThanOrEqual(5 * MIB);
    expect(anchor.deleted).toBe(false);
  });
});
