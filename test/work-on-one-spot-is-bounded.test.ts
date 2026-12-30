import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { BoxHash, type GridBox } from "../src/core/grid";

/** Counted, not timed. Marks that stand on one another made every label be asked of nearly all of them. */
describe("labels over marks that stand on one another are not searched for without end", () => {
  it("lollipops of one value, a thousand categories in a tall narrow chart", () => {
    const n = 1000;
    const cfg = sampleConfig("clustered");
    cfg.width = 120;
    cfg.height = 7199;
    cfg.style = { ...cfg.style, fontSize: 6 };
    cfg.data = {
      categories: Array.from({ length: n }, (_, i) => `C${i}`),
      series: Array.from({ length: 16 }, (_, s) => ({ name: `S${s}`, values: Array.from({ length: n }, () => 50) })),
    };
    cfg.decorations = { barStyle: "lollipop", segmentLabels: true };
    const real = BoxHash.prototype.some;
    let asked = 0;
    BoxHash.prototype.some = function <T>(this: BoxHash<T>, box: GridBox, test: (item: T) => boolean) {
      return real.call(this, box, (item) => {
        asked++;
        return test(item as T);
      });
    };
    try {
      buildChart(cfg);
    } finally {
      BoxHash.prototype.some = real;
    }
    expect(asked).toBeLessThan(8_000_000);
  }, 120000);
});

/** Asked of every column, every spot of every line number made a combo at the size caps take seconds. */
describe("a combo's column tops", () => {
  it("are filed once by place, not searched through for every spot of every number", () => {
    const cfg = sampleConfig("combo");
    cfg.decorations = { segmentLabels: true };
    const columns = buildChart(cfg).nodes.filter((n) => n.kind === "rect" && /^seg-/.test(n.name ?? "")).length;
    const real = BoxHash.prototype.insert;
    let edges = 0;
    BoxHash.prototype.insert = function <T>(this: BoxHash<T>, box: GridBox, item: T) {
      if (box.h === 0) edges++;
      real.call(this, box, item);
    };
    try {
      buildChart(cfg);
    } finally {
      BoxHash.prototype.insert = real;
    }
    expect(columns).toBeGreaterThan(0);
    expect(edges).toBeGreaterThanOrEqual(columns);
  });
});
