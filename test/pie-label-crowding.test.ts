import { describe, it, expect } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { textWidth } from "../src/core/scene";
import type { TextNode } from "../src/core/scene";

/**
 * Outside pie labels against their NEIGHBOURS, not just the frame edge.
 *
 * 46 of this project's 75 known text overlaps were one cause: a 24-slice pie has
 * more labels than it has ring. The only fit rule an outside label had was
 * horizontal clipping to the frame edge, which cannot see the label two points
 * above it, so adjacent labels were drawn over each other.
 *
 * De-collision is not the remedy and `collide.ts` says why: it nudges upward
 * only, and pie labels are deliberately absent from `MOVABLE` because a nudge
 * past a neighbour leaves a label beside the wrong wedge with its leader line
 * pointing at it. Shrinking moves nothing, and the slide a label may get keeps its leader on its
 * own wedge, so nothing can end up mislabelled — and it is the order this layout already takes for the whole
 * ring, for inside labels, and that the funnel and butterfly take before it.
 */
const pie = (n: number, width = 480, height = 300): ChartConfig => ({
  kind: "pie",
  width,
  height,
  data: {
    categories: Array.from({ length: n }, (_, i) => `Category ${i + 1}`),
    series: [{ name: "S", values: Array.from({ length: n }, (_, i) => 10 + i) }],
  },
});

const labelsOf = (cfg: ChartConfig): TextNode[] =>
  buildChart(cfg).nodes.filter((n): n is TextNode => n.kind === "text" && /^label-/.test(n.name ?? "") && !!n.text);

/** Painted extent, the same approximation `tightBox` uses. */
const box = (n: TextNode) => ({
  x: n.x,
  y: n.y,
  w: Math.min(n.w, n.text.length * n.fontSize * 0.55),
  h: n.fontSize * 1.25,
});

function overlappingPairs(labels: TextNode[]): number {
  let n = 0;
  for (let i = 0; i < labels.length; i++) {
    for (let j = i + 1; j < labels.length; j++) {
      const a = box(labels[i]);
      const b = box(labels[j]);
      if (a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h) n++;
    }
  }
  return n;
}

describe("a pie with more labels than ring", () => {
  it("draws no label over another at 24 categories", () => {
    // Measured before this rule: 24 labels drawn, 7 overlapping pairs.
    const labels = labelsOf(pie(24));
    expect(overlappingPairs(labels), "outside labels are colliding again").toBe(0);
  });

  it("shrinks the crowded ones to the floor rather than past it, and keeps most of the names", () => {
    // The mechanism has to actually engage — a rule that kept all 24 at full size
    // would pass the floor check below and fail the reader. It did, as
    // drop-the-smallest: 21 of 24 survived and the three lost were the narrowest
    // slices. Since `pie-label-largest-first.test.ts` a dropped label is put
    // back, shrunk to the gap its neighbours leave it, and slid a little along
    // its side with its leader when it has to be: an unnamed wedge is worse than
    // a small label. So the rule now is that the crowd is SHRUNK, not that it
    // is thinned — and what it may not do is go under the floor or touch.
    const labels = labelsOf(pie(24));
    const full = Math.max(...labels.map((l) => l.fontSize));
    expect(
      labels.filter((l) => l.fontSize < full - 0.01).length,
      "nothing was shrunk, so nothing was crowded",
    ).toBeGreaterThan(0);
    expect(labels.length, "too much was dropped to still be a labelled chart").toBeGreaterThan(12);
    // Nothing below the 5pt floor this file already uses for the whole ring.
    for (const l of labels) expect(l.fontSize, `${l.text} is below the legibility floor`).toBeGreaterThanOrEqual(5);
  });

  it("leaves an uncrowded pie alone", () => {
    // THE REGRESSION THAT WOULD MATTER. Five slices have room, and a rule that
    // dropped or shrank any of them would be paying for the 24-slice case out of
    // the everyday one.
    const five = labelsOf(pie(5));
    expect(five.length, "a five-slice pie lost a label").toBe(5);
    expect(overlappingPairs(five)).toBe(0);
  });

  it("keeps every wedge, whatever happens to the labels", () => {
    // Dropping a LABEL loses a name; dropping a slice would lose data. The chart
    // still shows all 24 shares — only the crowded names go.
    const wedges = buildChart(pie(24)).nodes.filter((n) => n.kind === "wedge");
    expect(wedges.length).toBe(24);
  });
});

/**
 * The text a label actually prints, not its box: the model the overlap and frame
 * sweeps measure with (`inkBox` in `frame-fit.test.ts`).
 */
const inkOf = (t: TextNode) => {
  const w = textWidth(t.text, t.fontSize, t.bold);
  const x = t.align === "right" ? t.x + t.w - w : t.align === "center" ? t.x + (t.w - w) / 2 : t.x;
  const base = t.y + t.h / 2 + t.fontSize * 0.36;
  return { x0: x, y0: base - t.fontSize * 0.8, x1: x + w, y1: base + t.fontSize * 0.21 };
};

const inkClashes = (labels: TextNode[]): string[] => {
  const out: string[] = [];
  for (let i = 0; i < labels.length; i++)
    for (let j = i + 1; j < labels.length; j++) {
      const a = inkOf(labels[i]);
      const b = inkOf(labels[j]);
      const w = Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0);
      const h = Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0);
      if (w > 0 && h > 0) out.push(`${labels[i].name} / ${labels[j].name}: ${(w * h).toFixed(0)}pt²`);
    }
  return out;
};

describe("outside labels measured where they are drawn", () => {
  /**
   * Found by the kinds hunt of 2026-12-15. The neighbour budget above judges
   * every label from an anchor on the FULL radius, but a variable-radius slice
   * is drawn at its own radius — anywhere from half of it to all of it — and its
   * label goes with it. Two labels the budget judged clear sat 3pt apart:
   * "Cat 6 1%" and "Cat 7 7%" shared 22pt² of ink.
   */
  const varR: ChartConfig = {
    kind: "pie",
    width: 480,
    height: 300,
    title: "Revenue by segment",
    data: {
      categories: ["Cat 0", "Cat 1", "Cat 2", "Cat 3", "Cat 4", "Cat 5", "Cat 6", "Cat 7"],
      series: [
        { name: "A", values: [97, 27.5, 45.2, 70.9, 90.6, 15.4, 2.6, 25.1] },
        { name: "B", values: [4.2, 98.8, 41.5, 73.1, 47.6, 82.4, 88.1, 78] },
      ],
    },
    pie: { variableRadius: true },
  };

  it("prints no label through another on a variable-radius pie", () => {
    const s = buildChart(varR);
    const radii = new Set(s.nodes.filter((n) => n.kind === "wedge").map((n) => (n as { r: number }).r));
    expect(radii.size, "set-up: the slices share one radius, so this is not a variable-radius pie").toBeGreaterThan(1);
    const labels = labelsOf(varR);
    expect(labels.length, "set-up: fewer than two labels, so nothing can clash").toBeGreaterThan(1);
    expect(inkClashes(labels), "outside labels print through each other").toEqual([]);
  });

  it("prints no label through another when a slice is exploded", () => {
    // The same mistake on an ordinary pie: an exploded slice and its label move
    // out by 8% of the radius along its midline, and the budget measured the
    // label where it would have been. "Cat 3 3%" landed 58pt² into "Cat 4 2%".
    const exploded: ChartConfig = {
      kind: "pie",
      width: 480,
      height: 300,
      title: "Revenue by segment",
      data: {
        categories: Array.from({ length: 13 }, (_, i) => (i % 3 === 2 ? `Category number ${i}` : `Cat ${i}`)),
        series: [{ name: "A", values: [82.3, 76.5, 22.5, 15.4, 8.5, 24.5, 34.5, 47.8, 49.5, 6.3, 32.6, 62.5, 90.6] }],
      },
      pie: { explode: [0, 1, 3] },
    };
    const labels = labelsOf(exploded);
    expect(labels.length, "set-up: fewer than two labels, so nothing can clash").toBeGreaterThan(1);
    expect(inkClashes(labels), "an exploded slice's label prints through its neighbour's").toEqual([]);
  });

  it("leaves no leader line without its label", () => {
    // A leader is a pointer to a name; one pointing at nothing is a stray line.
    const names = new Set(buildChart(varR).nodes.map((n) => n.name ?? ""));
    for (const n of names) {
      if (n.startsWith("leader-")) expect(names.has(n.replace("leader-", "label-")), `${n} names no label`).toBe(true);
    }
  });

  it("keeps every label of a roomy variable-radius pie at the chart font", () => {
    // Three wide slices: every label has room at its own radius, so none is
    // shrunk or dropped by the check and each keeps the ring's own size.
    const roomy: ChartConfig = {
      kind: "pie",
      width: 480,
      height: 300,
      data: {
        categories: ["A", "B", "C"],
        series: [
          { name: "Share", values: [50, 30, 20] },
          { name: "Radius", values: [20, 80, 50] },
        ],
      },
    };
    const labels = labelsOf(roomy);
    expect(labels.map((l) => l.fontSize)).toEqual([10, 10, 10]);
  });
});

/**
 * A label's ink as `pie.ts` models it: 0.44 of the font size above the middle of
 * its box and 0.57 below (`INK_UP` / `INK_DOWN`) — the model the ring's own
 * fit uses, so a clash here is a clash the layout is answerable for.
 */
const drawnInk = (t: TextNode) => {
  const w = textWidth(t.text, t.fontSize, t.bold);
  const x = t.align === "right" ? t.x + t.w - w : t.align === "center" ? t.x + (t.w - w) / 2 : t.x;
  const mid = t.y + t.h / 2;
  return { x0: x, x1: x + w, y0: mid - t.fontSize * 0.44, y1: mid + t.fontSize * 0.57 };
};
const clashes = (labels: TextNode[]): string[] => {
  const out: string[] = [];
  for (let i = 0; i < labels.length; i++)
    for (let j = i + 1; j < labels.length; j++) {
      const a = drawnInk(labels[i]);
      const b = drawnInk(labels[j]);
      const w = Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0);
      const h = Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0);
      if (w > 0 && h > 0)
        out.push(
          `${labels[i].name} "${labels[i].text}" / ${labels[j].name} "${labels[j].text}": ${(w * h).toFixed(2)}pt²`,
        );
    }
  return out;
};

describe("inside labels measured against each other", () => {
  /**
   * Each inside label is fitted to the chord of its own slice and none to the
   * next one's, so on a small frame, where the shared size has hit the floor and
   * the slices sit a few points apart, two names can meet. On a 300x60 pie of
   * 30/25/20/15/10 "De…" and "E…" shared 0.57pt² of ink.
   */
  const small = (width: number, height: number, fontSize = 10, explode?: number[]): ChartConfig => ({
    kind: "pie",
    width,
    height,
    style: { fontSize } as ChartConfig["style"],
    data: {
      categories: ["Alpha", "Beta", "Gamma", "Delta", "Epsilon"],
      series: [{ name: "S", values: [30, 25, 20, 15, 10] }],
    },
    ...(explode ? { pie: { explode } } : {}),
  });
  const inside = (cfg: ChartConfig) => labelsOf(cfg).filter((l) => l.align === "center");

  for (const [w, h] of [
    [300, 60],
    [60, 300],
  ]) {
    // CHANGED EXPECTATION. At these sizes no label lies inside its wedge any more (the wedge is 15pt across and the
    // old chord rule let a name run out of it), so they go OUTSIDE where there is room (300x60) and are not drawn
    // where there is none (60x300); what is claimed — that no label's ink goes through another's — is measured over
    // every label drawn, inside or out.
    it(`prints no label through another at ${w}x${h}`, () => {
      const labels = labelsOf(small(w, h));
      if (w > h) expect(labels.length, "set-up: fewer than two labels, so nothing can clash").toBeGreaterThan(1);
      expect(clashes(labels), "labels print through each other").toEqual([]);
    });
  }

  it("leaves a pie whose inside labels already clear exactly as it was", () => {
    const labels = inside(small(960, 540));
    expect(labels.length, "set-up: no inside labels").toBeGreaterThan(2);
    expect(labels.map((l) => l.fontSize)).toEqual(labels.map(() => 10));
    expect(clashes(labels)).toEqual([]);
  });

  it("keeps the largest share's name", () => {
    // CHANGED EXPECTATION: measured over every label, for the reason given above (the inside ones went outside).
    const labels = labelsOf(small(300, 60));
    const names = labels.map((l) => l.name);
    // 30/25/20/15/10: whichever pair had to give, the biggest slice keeps its name.
    expect(names, "the largest slice lost its inside label").toContain("label-0");
  });
});

describe("a leader line needs its label", () => {
  /**
   * The frame clip empties an outside label that has no room, and it runs after
   * the layout has already drawn the leader that points at it. On a 60x300
   * variable-radius pie that left a line on the slide pointing at nothing.
   */
  const narrow = (fontSize: number): ChartConfig => ({
    kind: "pie",
    width: 60,
    height: 300,
    style: { fontSize } as ChartConfig["style"],
    data: {
      categories: ["Cat 0", "Cat 1", "Cat 2", "Cat 3", "Cat 4", "Cat 5", "Cat 6", "Cat 7"],
      series: [
        { name: "A", values: [97, 27.5, 45.2, 70.9, 90.6, 15.4, 2.6, 25.1] },
        { name: "B", values: [4.2, 98.8, 41.5, 73.1, 47.6, 82.4, 88.1, 78] },
      ],
    },
    pie: { variableRadius: true },
  });

  for (const fs of [10, 18]) {
    it(`draws no leader without a label on a 60x300 variable-radius pie at ${fs}pt`, () => {
      const names = new Set(buildChart(narrow(fs)).nodes.map((n) => n.name ?? ""));
      const leaders = [...names].filter((n) => n.startsWith("leader-"));
      expect(names.size, "set-up: nothing drawn").toBeGreaterThan(0);
      for (const n of leaders) expect(names.has(n.replace("leader-", "label-")), `${n} names no label`).toBe(true);
    });
  }

  it("keeps the leader of every label that is drawn", () => {
    const s = buildChart({ ...narrow(10), width: 480, height: 300 });
    const names = new Set(s.nodes.map((n) => n.name ?? ""));
    const labels = [...names].filter((n) => n.startsWith("label-"));
    expect(labels.length, "set-up: no outside labels").toBeGreaterThan(2);
    for (const n of labels) expect(names.has(n.replace("label-", "leader-")), `${n} lost its leader`).toBe(true);
  });
});

describe("the names beside a breakout bar fit the room beside it", () => {
  /**
   * The names were centred on their segments at the chart font whatever the room
   * beside the bar, so on a narrow frame the frame clip cut them to "Benelux…"
   * or emptied them. They are shrunk to the room, to the floor, like the rest.
   */
  const bar = (width: number, height: number, fontSize: number): ChartConfig => ({
    kind: "pie",
    width,
    height,
    style: { fontSize } as ChartConfig["style"],
    data: {
      categories: [
        "Americas",
        "Europe",
        "Asia Pacific",
        "Middle East and Africa",
        "Benelux",
        "DACH",
        "Nordics",
        "Iberia",
      ],
      series: [{ name: "S", values: [30, 20, 15, 12, 8, 6, 5, 4] }],
    },
    pie: { breakout: [4, 5, 6, 7] },
  });
  const names = (cfg: ChartConfig) =>
    buildChart(cfg).nodes.filter((n): n is TextNode => n.kind === "text" && /^breakout-label-/.test(n.name ?? ""));

  for (const [w, h, fs] of [
    [300, 200, 14],
    [240, 200, 12],
  ] as const) {
    it(`prints each name whole at ${w}x${h}, ${fs}pt`, () => {
      const labels = names(bar(w, h, fs));
      expect(labels.length, "set-up: no breakout names drawn").toBeGreaterThan(1);
      for (const l of labels) {
        expect(l.text, `${l.name} was cut to fit`).not.toMatch(/…$/);
        expect(l.text, `${l.name} is not a whole category name`).toMatch(/^(Benelux|DACH|Nordics|Iberia) \d+%$/);
        expect(l.fontSize, `${l.name} is below the floor`).toBeGreaterThanOrEqual(5);
      }
    });
  }

  it("keeps a name that already fits at the chart font", () => {
    const labels = names(bar(480, 300, 10));
    expect(labels.length, "set-up: no breakout names drawn").toBe(4);
    expect(labels.map((l) => l.fontSize)).toEqual([10, 10, 10, 10]);
  });
});

/** Two names 5 to 8 pt apart were printed that small where they stood, while a smaller chart, which could not hold them there, slid them along. */
describe("a larger pie prints no smaller names", () => {
  const share = (kind: "pie" | "doughnut", height: number) =>
    Math.min(
      ...buildChart({
        kind,
        width: 480,
        height,
        title: "Sales by market",
        data: {
          categories: ["Denmark", "Norway", "Sweden", "Finland", "Iceland", "Germany", "Other EU"],
          series: [{ name: "S", values: [420, 310, 260, 90, 40, 800, 60] }],
        },
      })
        .nodes.filter((n) => n.kind === "text" && /^label-/.test(n.name ?? ""))
        .map((n) => (n as { fontSize: number }).fontSize),
    );
  it.each(["pie", "doughnut"] as const)("%s", (kind) => {
    for (const height of [240, 270, 300, 330, 360, 405])
      expect(share(kind, height), `at ${height}`).toBeGreaterThanOrEqual(8);
  });
});
