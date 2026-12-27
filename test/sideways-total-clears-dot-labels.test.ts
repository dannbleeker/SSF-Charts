import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { textWidth } from "../src/core/scene";

/**
 * A SIDEWAYS range has both its dots on one row, with each label beside its dot along the value axis, and its total stands
 * past the end of the same row: the total was printed over the label of the outer series ("51" and "93" in one place).
 * Upright the total is over the mark and the label beside it, so nothing met. The total now begins after the labels. A dot
 * and a lollipop are on rows of their own and are kept as they were.
 */
type T = {
  kind: "text";
  name: string;
  x: number;
  y: number;
  h: number;
  text: string;
  fontSize: number;
  bold?: boolean;
};

const texts = (cfg: any) => buildChart(cfg).nodes.filter((n: any) => n.kind === "text") as T[];

describe("a sideways total does not stand over the labels of the dots it totals", () => {
  for (const barStyle of ["range", "dot", "lollipop"] as const) {
    for (const [w, h] of [
      [640, 400],
      [480, 300],
      [960, 540],
    ]) {
      it(`${barStyle} ${w}x${h}`, () => {
        const cfg: any = {
          ...sampleConfig("clustered"),
          width: w,
          height: h,
          horizontal: true,
          decorations: { totals: true, barStyle },
        };
        const all = texts(cfg);
        const totals = all.filter((t) => /^total-\d+$/.test(t.name));
        expect(totals.length).toBe(cfg.data.categories.length);
        const bad: string[] = [];
        for (const tot of totals) {
          const c = tot.name.slice("total-".length);
          const mid = (t: T) => t.y + t.h / 2;
          for (const lab of all.filter((t) => new RegExp(`^label-\\d+-${c}$`).test(t.name))) {
            if (Math.abs(mid(lab) - mid(tot)) > tot.fontSize * 0.7) continue;
            const l0 = lab.x;
            const l1 = lab.x + textWidth(lab.text, lab.fontSize);
            const t0 = tot.x;
            const t1 = tot.x + textWidth(tot.text, tot.fontSize, true);
            if (l0 < t1 && t0 < l1) bad.push(`${tot.name} ${tot.text} over ${lab.name} ${lab.text}`);
          }
        }
        expect(bad).toEqual([]);
      });
    }
  }

  it("a plain clustered bar still prints a total for every category", () => {
    const cfg: any = {
      ...sampleConfig("clustered"),
      width: 640,
      height: 400,
      horizontal: true,
      decorations: { totals: true },
    };
    expect(texts(cfg).filter((t) => /^total-\d+$/.test(t.name)).length).toBe(cfg.data.categories.length);
  });
});
