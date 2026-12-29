import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { ellipsizeName, textWidth } from "../src/core/scene";

/** A "name value" label that is too wide loses its NAME's tail, not the number a reader came for. */
describe("name-value labels keep the value", () => {
  it("ellipsizeName cuts the name, and a row with no value is cut at its end", () => {
    const s = ellipsizeName("South America region long name", "40%", 12, false, 120, "value");
    expect(s).toMatch(/^South.*… 40%$/);
    expect(textWidth(s, 12, false)).toBeLessThanOrEqual(120);
    expect(ellipsizeName("Europe", "35%", 12, false, 300, "value")).toBe("Europe 35%");
    expect(ellipsizeName("South America region long name", "", 12, false, 80, "value")).toMatch(/…$/);
  });

  /** Every width from 0 to 260pt, so no cut can hide between the ones a test thought of. */
  const sweep = (name: string, value: string, alone: "name" | "value" = "value"): string[] =>
    Array.from({ length: 261 }, (_, w) => ellipsizeName(name, value, 12, false, w, alone));

  it("never cuts inside a number in the name", () => {
    const rows = sweep("Revenue 1234567 total", "12%");
    // A cut after the whole figure is fine; a cut inside it ("Revenue 123…") is another number.
    expect(rows.filter((r) => /\d…/.test(r) && !/\b1234567…/.test(r))).toEqual([]);
    expect(rows.some((r) => /^Revenue… 12%$/.test(r))).toBe(true);
  });

  it("never splits a flag or a joined emoji in the name", () => {
    const flags = sweep("🇩🇰🇸🇪🇳🇴 Nordic region sales", "9%");
    for (const r of flags) {
      const before = r.split("…")[0].match(/[\u{1F1E6}-\u{1F1FF}]/gu) ?? [];
      expect(before.length % 2, r).toBe(0);
    }
    const family = sweep("Team 👨‍👩‍👧 region sales", "9%");
    expect(family.filter((r) => /\u200d…/.test(r))).toEqual([]);
  });

  it("keeps the mark a right-to-left name's ellipsis carries", () => {
    const rows = sweep("مبيعات المنطقة الشمالية", "9%").filter((r) => r.includes("…") && r.endsWith(" 9%"));
    expect(rows.length).toBeGreaterThan(0);
    for (const r of rows) {
      // The second mark keeps the number on the name's right (see `nameBeside`).
      expect(r).toMatch(/[\u0600-\u06ff]…\u200f\u200e 9%$/);
    }
  });

  it("never leaves an axis row with a value and no name, nor with half a share", () => {
    const rows = sweep("Alpha beta gamma", "(12%)", "name");
    expect(rows.filter((r) => r && !/^A/.test(r))).toEqual([]);
    expect(rows.filter((r) => r.includes("(") && !r.endsWith(" (12%)"))).toEqual([]);
  });

  it("a narrow Mekko column says its name, also where its share finds no room", () => {
    const cats = ["Europe", "Americas", "China", "India", "Africa", "Nordics", "Benelux"];
    const cfg = {
      ...sampleConfig("mekko"),
      width: 480,
      height: 300,
      data: {
        categories: cats,
        series: [
          { name: "A", values: [60, 50, 30, 8, 6, 5, 4] },
          { name: "B", values: [40, 30, 20, 7, 5, 4, 3] },
        ],
      },
    };
    const said = buildChart(cfg).nodes.flatMap((n) => (n.kind === "text" ? [n.text] : []));
    for (const c of cats) expect(said.some((s) => s.startsWith(c.slice(0, 2)))).toBe(true);
  });

  it("a waffle legend row too wide for a 200pt frame keeps its percentage", () => {
    const cfg = sampleConfig("waffle");
    cfg.width = 200;
    cfg.height = 200;
    cfg.data = {
      categories: ["South America region long name", "Europe", "Asia"],
      series: [{ name: "Share", values: [40, 35, 25] }],
    };
    const rows = buildChart(cfg).nodes.flatMap((n) =>
      n.kind === "text" && /^legend-label-/.test(n.name ?? "") ? [n.text] : [],
    );
    expect(rows[0]).toMatch(/… 40%$/);
    expect(rows).toHaveLength(3);
  });

  it("a cascade's remainder caption below a thin block keeps its numbers", () => {
    const cfg = sampleConfig("cascade");
    cfg.width = 300;
    cfg.height = 200;
    const drop = buildChart(cfg).nodes.find((n) => n.kind === "text" && n.name === "drop-label-1");
    expect(drop && drop.kind === "text" && drop.text).toMatch(/370 \(7\.4%\)$/);
  });

  it("a cascade too narrow for a caption's name keeps its number, at every size", () => {
    const texts = (width: number, height: number, name: string) =>
      buildChart({ ...sampleConfig("cascade"), width, height }).nodes.flatMap((n) =>
        n.kind === "text" && (n.name ?? "").startsWith(name) ? [n.text] : [],
      );
    expect(texts(240, 180, "drop-label-1")).toEqual(["370 (7.4%)"]);
    for (const width of [200, 240, 300, 380, 480])
      for (const c of [1, 2, 3]) {
        const said = [...texts(width, 200, `drop-label-${c}`), ...texts(width, 200, `drop-value-${c}`)];
        if (said.length) expect(said.join(" "), `${width}`).toMatch(/\d/);
      }
  });

  it("a cascade's low bar holds its number whole, or none", () => {
    const low = (width: number, height: number, fontSize: number, values: number[]) => {
      const { nodes } = buildChart({
        kind: "cascade",
        width,
        height,
        style: { fontSize },
        data: { categories: values.map((_, i) => `Stage ${i + 1}`), series: [{ name: "Count", values }] },
      });
      const last = values.length - 1;
      const bar = nodes.find((n) => n.kind === "rect" && n.name === `stage-${last}`) as { y: number; h: number };
      expect(bar).toBeDefined();
      for (const n of nodes)
        if (n.kind === "text" && (n.name ?? "").startsWith(`stage-label-${last}-`) && n.color === "#ffffff") {
          const mid = n.y + n.h / 2;
          expect(mid - n.fontSize / 2).toBeGreaterThanOrEqual(bar.y - 0.01);
          expect(mid + n.fontSize / 2, n.text).toBeLessThanOrEqual(bar.y + bar.h + 0.01);
        }
    };
    low(200, 200, 14, [125000, 117500, 110000, 102500, 95000, 87500, 80000, 12500]);
    low(200, 150, 10, [125000, 117500, 110000, 102500, 95000, 87500, 13750]);
    low(200, 150, 18, [125000, 117500, 110000, 102500, 95000, 87500, 13750]);
  });
});
