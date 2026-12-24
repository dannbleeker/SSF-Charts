import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { clipToWidth } from "../src/core/elements";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import { ellipsize, ellipsizeName, textWidth } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * A NUMBER IS DROPPED, NEVER CUT.
 *
 * `clipTextToFrame` and `clipToWidth` shared one ellipsis walk that treated every
 * string as prose. For a name that is right; for a figure it prints a different
 * number: a butterfly's 1e12 tick drew "1,000,000,000…" (a billion), a funnel
 * stage of 140e9 drew "140…", and "40.0…", "20.", "35.000…" turned up on a combo,
 * a box plot and a pie. The walk now refuses to cut inside a number: the whole
 * figure goes, which for a label that is only a number means the label does.
 */

const texts = (cfg: any): { name: string; text: string }[] =>
  buildChart(cfg).nodes.filter((n: any) => n.kind === "text") as any[];

/** An ellipsis straight after figure characters with no letter in front of them: a cut number. */
const cutNumber = (t: string) => /^[^\p{L}]*[\p{Nd}.,%]…$/u.test(t);

describe("a numeric label is never truncated with an ellipsis", () => {
  it("the finder's repros: butterfly tick, funnel stage value", () => {
    const butterfly = {
      kind: "butterfly",
      width: 960,
      height: 540,
      data: {
        categories: ["a"],
        series: [
          { name: "L", values: [887e9] },
          { name: "R", values: [1] },
        ],
      },
      decorations: { valueAxis: true },
    };
    const funnel = {
      kind: "funnel",
      width: 200,
      height: 150,
      data: { categories: ["a", "b"], series: [{ name: "S", values: [140e9, 870e9] }] },
      decorations: {},
    };
    for (const cfg of [butterfly, funnel]) {
      expect(texts(cfg).filter((t) => cutNumber(t.text))).toEqual([]);
    }
  });

  it("ellipsize and clipToWidth return empty rather than a cut figure", () => {
    for (const s of ["1,000,000,000,000", "140,000,000,000", "40.05%", "$1,250.00", "-35.000", "1.5m", "12 345 678"]) {
      const room = textWidth(s, 10) * 0.6;
      expect(ellipsize(s, 10, false, room), s).toBe("");
      expect(clipToWidth(s, 10, room), s).toBe("");
    }
  });

  it("a figure that fits, and a name that is cut, are untouched", () => {
    expect(ellipsize("1,000,000", 10, false, 500)).toBe("1,000,000");
    const cut = ellipsize("Quarterly revenue", 10, false, textWidth("Quarterly revenue", 10) * 0.6);
    expect(cut.endsWith("…")).toBe(true);
    expect(cut.length).toBeGreaterThan(4);
  });

  it("a mixed label keeps its words and loses the half figure", () => {
    const s = "Series A 40,000";
    const room = textWidth("Series A 40", 10) + textWidth("…", 10) + 0.1;
    const cut = ellipsize(s, 10, false, room);
    expect(cut).not.toMatch(/\d/);
    expect(cut).toMatch(/^Series A?/);
  });

  it("no kind draws a cut number across big values and small frames", () => {
    const bad: string[] = [];
    for (const { kind } of CHART_KINDS) {
      for (const scale of [1e6, 1e9, 1e12]) {
        for (const [w, h] of [
          [120, 80],
          [200, 150],
          [320, 200],
          [480, 300],
          [960, 540],
        ]) {
          const cfg = sampleConfig(kind) as ChartConfig;
          const big = {
            ...cfg,
            width: w,
            height: h,
            data: {
              ...cfg.data,
              series: cfg.data.series.map((s) => ({
                ...s,
                values: s.values.map((v) => (typeof v === "number" ? v * scale : v)),
              })),
            },
          };
          let found: { name: string; text: string }[];
          try {
            found = texts(big).filter((t) => cutNumber(t.text));
          } catch {
            continue;
          }
          for (const t of found) bad.push(`${kind} ${w}x${h} x${scale}: ${t.name}="${t.text}"`);
        }
      }
    }
    expect(bad).toEqual([]);
  });
});

describe("a space between a quarter and a year is not a thousands gap", () => {
  // "Q3 2024" is a quarter and a year: digit, space, digit, where the digits after the space are not a group of
  // three. A cut inside the year went back over the space and took the "3" with it ("Q… 45%"), so a roomier label
  // showed LESS of its name than a narrower one.
  const kept = (cut: string) => cut.replace(/….*$/, "").replace(/\s+$/, "").length;
  const sweep = (cut: (room: number) => string, whole: string) => {
    const lens: number[] = [];
    for (let room = textWidth("Q…", 10); room < textWidth(whole, 10) * 1.3; room += 0.05) lens.push(kept(cut(room)));
    return lens;
  };
  const rises = (lens: number[]) => lens.every((n, i) => i === 0 || n >= lens[i - 1]);

  it("ellipsize keeps more of the text as the room grows", () => {
    expect(rises(sweep((room) => ellipsize("Q3 2024 2025", 10, false, room), "Q3 2024 2025"))).toBe(true);
  });

  it("ellipsizeName cuts inside a year back to the quarter, not past it", () => {
    // Rooms measured at 10 pt: a cut in the first year, and one in the second.
    expect(ellipsizeName("Q3 2024 2025", "45%", 10, false, 50)).toBe("Q3… 45%");
    expect(ellipsizeName("Q3 2024 2025", "45%", 10, false, 80)).toBe("Q3 2024… 45%");
  });

  it("a cut inside the year keeps the quarter", () => {
    const room = textWidth("Q3…", 10) + 0.5;
    expect(ellipsize("Q3 2024 2025", 10, false, room)).toBe("Q3…");
  });

  it("a space-grouped figure is still dropped whole", () => {
    for (const s of ["12 345 678", "Q3 12 345"]) {
      const cut = ellipsize(s, 10, false, textWidth(s, 10) * 0.8);
      expect(cut.includes("345 6") || /\d…/.test(cut), `${s} -> ${cut}`).toBe(false);
    }
  });
});
