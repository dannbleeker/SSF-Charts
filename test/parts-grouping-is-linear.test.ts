/**
 * Grouping the listed parts by name (list-fit.ts), by slide (parts-named.ts) and a sweep's sentences by error (failed-draw.ts)
 * costs a number of steps in proportion to the parts, not their square.
 *
 * `map.set(k, [...(map.get(k) ?? []), v])` copies the whole list on every append: 40,000 parts under one name took 12 s. Only
 * "exactly one hit" matters downstream, but the grouping is still built, so it has to be built in one pass.
 *
 * Counted, not timed: every walk of an array goes through `Array.prototype[Symbol.iterator]`, which is what a spread uses, and
 * the elements it is asked to walk are added up. A copy per append makes that n squared over two; one pass makes it a few n.
 */
import { afterEach, describe, expect, it } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { appendTo } from "../src/core/agg";
import { listIsNotThisAnchors } from "../src/render/list-fit";
import { partsNamedByAnotherChart } from "../src/render/parts-named";
import { buildStoredScene } from "../src/render/scene-limit";
import { remainsOf, sayRemains } from "../src/taskpane/failed-draw";

const proto = Array.prototype as unknown as Record<symbol, (this: unknown[]) => unknown>;
const real = proto[Symbol.iterator];
let walked = 0;
afterEach(() => {
  proto[Symbol.iterator] = real;
});

/** The elements arrays were asked to walk while `fn` ran synchronously. */
function walkedBy(fn: () => void): number {
  walked = 0;
  proto[Symbol.iterator] = function (this: unknown[]) {
    walked += this.length;
    return real.call(this);
  };
  try {
    fn();
  } finally {
    proto[Symbol.iterator] = real;
  }
  return walked;
}

const shape = (name: string, left = 0, top = 0): any => ({
  isNullObject: false,
  name,
  left,
  top,
  width: 10,
  height: 10,
});

function listFitCase(n: number, sameName: boolean): number {
  const cfg = sampleConfig("clustered");
  const n0: any = buildStoredScene(cfg as any).nodes[0];
  const parts = Array.from({ length: n }, (_, i) => shape(sameName ? n0.name : `${n0.name}-${i}`, 5, 5));
  const entry: any = {
    old: shape(n0.name, 30, 30),
    wasConfig: { isNullObject: false, value: JSON.stringify(cfg) },
    it: { target: { partIds: Array.from({ length: n }, (_, i) => String(i + 1)) } },
  };
  return walkedBy(() => void listIsNotThisAnchors(entry, parts, [], { foreign: false }));
}

describe("grouping the listed parts is one pass", () => {
  it("list-fit: parts that share one name are walked a few times each, not once per part", () => {
    const n = 3000;
    // The control: every name distinct is linear on the parent too, and sets the scale of "a few times each".
    const control = listFitCase(n, false);
    const shared = listFitCase(n, true);
    expect(control, "control: distinct names").toBeLessThan(n * 12);
    expect(shared, `walked ${shared} elements for ${n} parts under one name`).toBeLessThan(n * 12);
  });

  it("list-fit: doubling the parts under one name about doubles the work", () => {
    const small = listFitCase(2000, true);
    const big = listFitCase(4000, true);
    expect(big / small, `${small} -> ${big}`).toBeLessThan(3);
  });

  it("parts-named: charts that share a slide are grouped in one pass", async () => {
    const entries = (n: number) =>
      Array.from(
        { length: n },
        (_, i) => ({ it: { target: { partIds: ["a"], shapeId: `s${i}`, slideId: "one" } } }) as any,
      );
    const run = (n: number) => {
      const list = entries(n);
      let p: Promise<unknown> = Promise.resolve();
      const steps = walkedBy(() => {
        p = partsNamedByAnotherChart({} as any, list).catch(() => undefined);
      });
      return p.then(() => steps);
    };
    const small = await run(1500);
    const big = await run(3000);
    expect(big / small, `${small} -> ${big}`).toBeLessThan(3);
    expect(big, "a few walks per entry").toBeLessThan(3000 * 12);
  });

  it("failed-draw: the sentences kept for one error come back in order", () => {
    const err = new Error("x");
    for (let i = 0; i < 4; i++) sayRemains(err, `s${i}`);
    expect(remainsOf(err)).toEqual(["s0", "s1", "s2", "s3"]);
    expect(remainsOf(new Error("other"))).toEqual([]);
  });

  it("appendTo keeps the order and returns the list the value went into", () => {
    const m = new Map<string, number[]>();
    appendTo(m, "k", 1);
    const list = appendTo(m, "k", 2);
    expect(list).toBe(m.get("k"));
    expect(list).toEqual([1, 2]);
  });
});
