import { describe, it, expect } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { textWidth, type LineNode, type SceneNode, type TextNode, type WedgeNode } from "../src/core/scene";
import { MIN_LABEL_FS } from "../src/core/layout/frame";

/**
 * The geometry of a pie's outside labels, asserted over a sweep rather than on a
 * picture: 2 to 24 slices, six share patterns, five frames, a pie, a doughnut,
 * an exploded pie and a variable-radius pie (exploded or not), and long Danish
 * names.
 *
 * What a reader needs of a label that was moved to make room, and what the first
 * version of the move got wrong:
 *  - its leader never runs through ANY label, its own included ("Udland 2%" had
 *    its leader start at the right end of the text and run back through the "%"),
 *  - no two leaders cross,
 *  - the labels keep their slices' order down each side, so no name sits beside
 *    another wedge,
 *  - nothing is drawn under the floor,
 *  - the labels squeezed together read as one group: ONE size ("Category 2" was
 *    full size between 5pt neighbours of the same share),
 *  - no outside label's ink lies on ANY wedge as drawn, its own included, in every pie and doughnut: an exploded
 *    slice stands out past the radius its neighbours' labels hung from, and in a variable-radius pie a small slice's name used to hang from its own, smaller,
 *    edge and print over the larger slice beside it (63 of 200 pies of 3 to 7 slices),
 *  - and an uncrowded pie has none of it: every leader radial,
 *  - and a label is inside its wedge at 8pt or more (or at the chart's own size, if that is smaller): where it would be
 *    drawn smaller it hangs outside with a leader, and only a label whose whole text has no room beside the ring stays
 *    inside under 8pt (`insideSizeViolations`), down to the floor; asked of a pie of up to 6 slices on a frame of 480pt or more,
 *    where the room to stack the labels is not in doubt.
 */
const NAMES = ["Nord", "Syd", "Øst", "Vest", "Udland", "Ukendt", "Andet", "Mere", "Sidste", "Ti"];
const LONG = [
  "Omsætning fra erhvervskunder i Region Hovedstaden",
  "Dækningsbidrag efter fragtomkostninger",
  "Medarbejdertilfredshedsundersøgelsen",
  "Kundeservice og reklamationer",
  "Øvrige driftsomkostninger inkl. leasing",
];

const patterns: Record<string, (n: number) => number[]> = {
  equal: (n) => Array.from({ length: n }, () => 10),
  ramp: (n) => Array.from({ length: n }, (_, i) => 10 + i),
  geometric: (n) => Array.from({ length: n }, (_, i) => 100 * 0.7 ** i),
  dominant: (n) => Array.from({ length: n }, (_, i) => (i === 0 ? 70 : 30 / (n - 1))),
  bigThenSmall: (n) => Array.from({ length: n }, (_, i) => (i < 3 ? 40 : 1 + (i % 3))),
  tailFirst: (n) => Array.from({ length: n }, (_, i) => (i < n - 3 ? 1 + (i % 3) : 40)),
  mixed: (n) => Array.from({ length: n }, (_, i) => [45, 30, 20, 3, 2, 0.5, 8, 1, 12, 0.05][i % 10]),
};
const frames: [number, number][] = [
  [720, 405],
  [480, 300],
  [240, 160],
  [120, 300],
  [300, 120],
];
const kinds = ["pie", "doughnut", "exploded", "variable radius", "variable radius, exploded"] as const;

/** The radius metric of a variable-radius pie: slice by slice it swings between 1 and 9, so neighbours differ at every step. */
const radiusOf = (n: number): number[] => Array.from({ length: n }, (_, i) => 1 + ((i * 7 + 3) % 9));

const cfgOf = (kind: (typeof kinds)[number], values: number[], w: number, h: number, long: boolean): ChartConfig => {
  const varR = kind.startsWith("variable radius");
  const explode = kind === "exploded" || kind === "variable radius, exploded";
  return {
    kind: kind === "doughnut" ? "doughnut" : "pie",
    width: w,
    height: h,
    data: {
      categories: values.map((_, i) => (long ? LONG[i % LONG.length] : (NAMES[i] ?? `Kategori ${i + 1}`))),
      series: [{ name: "V", values }, ...(varR ? [{ name: "Radius", values: radiusOf(values.length) }] : [])],
    },
    ...(explode || varR
      ? {
          pie: {
            ...(explode ? { explode: [0, 3, values.length - 1] } : {}),
            ...(varR ? { variableRadius: true } : {}),
          },
        }
      : {}),
  } as ChartConfig;
};

const textsOf = (nodes: SceneNode[], re: RegExp) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && re.test(n.name ?? "") && !!n.text);
const linesOf = (nodes: SceneNode[]) =>
  nodes.filter((n): n is LineNode => n.kind === "line" && /^leader-/.test(n.name ?? ""));

/** A label's ink, with the heights the sweeps measure it by. */
const ink = (t: TextNode) => {
  const w = textWidth(t.text, t.fontSize, t.bold);
  const x = t.align === "right" ? t.x + t.w - w : t.align === "center" ? t.x + (t.w - w) / 2 : t.x;
  const m = t.y + t.h / 2;
  return { x0: x, x1: x + w, y0: m - t.fontSize * 0.44, y1: m + t.fontSize * 0.57 };
};

/** Whether a segment passes through the inside of a box. */
function through(l: LineNode, b: ReturnType<typeof ink>): boolean {
  const N = 64;
  for (let k = 0; k <= N; k++) {
    const x = l.x1 + ((l.x2 - l.x1) * k) / N;
    const y = l.y1 + ((l.y2 - l.y1) * k) / N;
    if (x > b.x0 && x < b.x1 && y > b.y0 && y < b.y1) return true;
  }
  return false;
}
const orient = (ax: number, ay: number, bx: number, by: number, cx: number, cy: number) =>
  Math.sign((bx - ax) * (cy - ay) - (by - ay) * (cx - ax));
const cross = (a: LineNode, b: LineNode) =>
  orient(a.x1, a.y1, a.x2, a.y2, b.x1, b.y1) * orient(a.x1, a.y1, a.x2, a.y2, b.x2, b.y2) < 0 &&
  orient(b.x1, b.y1, b.x2, b.y2, a.x1, a.y1) * orient(b.x1, b.y1, b.x2, b.y2, a.x2, a.y2) < 0;

/** Whether (x, y) lies inside a wedge or ring segment, `pad` points clear of its edges. */
function inWedge(w: WedgeNode, x: number, y: number, pad: number): boolean {
  const dx = x - w.cx;
  const dy = y - w.cy;
  const d = Math.hypot(dx, dy);
  if (d > w.r - pad || d < w.innerR + pad) return false;
  const span = w.endAngle - w.startAngle;
  if (span >= 359.99) return true;
  const into = ((((Math.atan2(dx, -dy) * 180) / Math.PI - w.startAngle) % 360) + 360) % 360;
  if (into > span) return false;
  // Clear of the two straight edges by `pad`.
  for (const a of [w.startAngle, w.endAngle]) {
    const ex = Math.sin((a * Math.PI) / 180);
    const ey = -Math.cos((a * Math.PI) / 180);
    const off = Math.abs(dx * ey - dy * ex);
    if ((dx * ex + dy * ey > 0 ? off : d) < pad) return false;
  }
  return true;
}

/** Every way the labels of one scene break the wedge rules: ink out of its wedge, a name without its number, a leader through a wedge that is not its own. */
function wedgeViolations(nodes: SceneNode[], labels: TextNode[], leaders: LineNode[]): string[] {
  const out: string[] = [];
  const wedges = nodes.filter((n): n is WedgeNode => n.kind === "wedge");
  const wedgeOf = (name: string) => wedges.find((w) => w.name === name.replace(/^(label|leader)-/, "slice-"));
  for (const l of labels) {
    if (!/\d/.test(l.text)) out.push(`${l.name} "${l.text}" has lost its number`);
    if (l.align !== "center") continue;
    const w = wedgeOf(l.name!);
    const b = ink(l);
    const bad =
      !w ||
      [b.x0, (b.x0 + b.x1) / 2, b.x1].some((x) => [b.y0, (b.y0 + b.y1) / 2, b.y1].some((y) => !inWedge(w, x, y, 0.5)));
    if (bad) out.push(`${l.name} "${l.text}" leaves its wedge`);
  }
  // An outside label's ink lies on no wedge at all, its own included. Sampled on a grid over the ink box.
  // Asked of every pie and doughnut. A plain EXPLODED pie used to print a small neighbour's name over the slice pushed out
  // beside it (about a tenth of the sweep, e.g. n=7 "Ukendt 2%" over slice-3).
  for (const l of labels) {
    if (l.align === "center") continue;
    const b = ink(l);
    const hit = wedges.find((w) =>
      [0, 0.25, 0.5, 0.75, 1].some((fx) =>
        [0, 0.5, 1].some((fy) => inWedge(w, b.x0 + (b.x1 - b.x0) * fx, b.y0 + (b.y1 - b.y0) * fy, 0)),
      ),
    );
    if (hit) out.push(`${l.name} "${l.text}" is printed over ${hit.name}`);
  }
  for (const ld of leaders)
    for (const w of wedges) {
      if (w === wedgeOf(ld.name!)) continue;
      const steps = Math.max(8, Math.ceil(Math.hypot(ld.x2 - ld.x1, ld.y2 - ld.y1) / 0.5));
      for (let k = 1; k <= steps; k++) {
        const x = ld.x1 + ((ld.x2 - ld.x1) * k) / steps;
        const y = ld.y1 + ((ld.y2 - ld.y1) * k) / steps;
        if (inWedge(w, x, y, -0.75)) {
          out.push(`${ld.name} runs into ${w.name}`);
          break;
        }
      }
    }
  return out;
}

/** The chart's own label size, which an inside label never needs to be larger than. */
const CHART_FS = 10;
/** The size an inside label is drawn at least, or the chart's own where smaller (the owner's rule of 2026-12-23). */
const READABLE_INSIDE = 8;

/**
 * An inside label under 8pt is allowed only where the whole of its text has no room outside the ring at its slice's height:
 * the room beside the ring, as the layout reckons it, is what a label that went outside would have had.
 */
function insideSizeViolations(cfg: ChartConfig, nodes: SceneNode[], labels: TextNode[]): string[] {
  const out: string[] = [];
  const wedges = nodes.filter((n): n is WedgeNode => n.kind === "wedge");
  for (const l of labels) {
    if (l.align !== "center" || l.fontSize >= Math.min(READABLE_INSIDE, CHART_FS) - 1e-9 || l.text.includes("…"))
      continue;
    const w = wedges.find((x) => x.name === l.name!.replace("label-", "slice-"))!;
    const mid = ((w.startAngle + w.endAngle) / 2) * (Math.PI / 180);
    const px = w.cx + Math.sin(mid) * (w.r + 8);
    const room = Math.sin(mid) >= 0 ? cfg.width - px : px;
    if (textWidth(l.text, CHART_FS) <= room - 4 - 0.5)
      out.push(`${l.name} "${l.text}" is inside at ${l.fontSize.toFixed(1)}pt, and the whole of it fits outside`);
  }
  return out;
}

/** Every way one scene breaks the rules above. */
function violations(cfg: ChartConfig): string[] {
  const nodes = buildChart(cfg).nodes;
  const labels = textsOf(nodes, /^label-/);
  const leaders = linesOf(nodes);
  const wedge = (name: string) =>
    nodes.find((n) => n.kind === "wedge" && n.name === name) as { cx: number; cy: number };
  const out: string[] = wedgeViolations(nodes, labels, leaders);
  // Asked where the ring leaves the labels room to stack: up to 6 slices on a frame of 480pt or more. A crowd on a small
  // frame can have no room for one more label on its side, and the label then stays inside (see `drawNoWorse`).
  if (cfg.kind === "pie" && !cfg.pie?.variableRadius && cfg.width >= 480 && cfg.data.categories.length <= 6)
    out.push(...insideSizeViolations(cfg, nodes, labels));
  // A label is MOVED when its leader is not a radial line out of its wedge's centre. A leader that
  // lies on the frame's edge is held there by the clamp, not moved, and is left out.
  const moved = new Set<string>();
  for (const ld of leaders) {
    const w = wedge(ld.name!.replace("leader-", "slice-"));
    const [cx, cy, dx, dy] = [ld.x1 - w.cx, ld.y1 - w.cy, ld.x2 - w.cx, ld.y2 - w.cy];
    const onEdge =
      [ld.x1, ld.x2].some((x) => x <= 0.01 || x >= cfg.width - 0.01) ||
      [ld.y1, ld.y2].some((y) => y <= 0.01 || y >= cfg.height - 0.01);
    if (!onEdge && Math.abs(cx * dy - cy * dx) > 0.01 * Math.hypot(cx, cy) * Math.hypot(dx, dy))
      moved.add(ld.name!.replace("leader-", "label-"));
  }
  const movedLeader = (l: LineNode) => moved.has(l.name!.replace("leader-", "label-"));
  // A label moved to make room is no larger than the names inside the wedges, which a narrow chart squeezes.
  const insideMax = Math.max(0, ...labels.filter((l) => l.align === "center").map((l) => l.fontSize));
  if (insideMax)
    for (const l of labels)
      if (moved.has(l.name!) && l.fontSize > insideMax + 0.01)
        out.push(`${l.name} is ${l.fontSize.toFixed(1)}pt outside, the names inside are ${insideMax.toFixed(1)}pt`);
  for (const l of labels)
    if (l.fontSize < MIN_LABEL_FS - 1e-9) out.push(`${l.name} is ${l.fontSize.toFixed(2)}pt, under the floor`);
  // The rules about leaders are about what moving a label can break. A radial leader of an
  // unmoved label that meets another unmoved label is how the pie was drawn before and stays.
  for (const ld of leaders)
    for (const l of labels)
      if ((movedLeader(ld) || moved.has(l.name!)) && through(ld, ink(l)))
        out.push(`${ld.name} runs through ${l.name} "${l.text}"`);
  for (let i = 0; i < leaders.length; i++)
    for (let j = i + 1; j < leaders.length; j++)
      if ((movedLeader(leaders[i]) || movedLeader(leaders[j])) && cross(leaders[i], leaders[j]))
        out.push(`${leaders[i].name} crosses ${leaders[j].name}`);
  // Outside labels only (a label inside its wedge is centred), per side, in slice order. An exploded
  // slice's label hangs from its own, shifted, centre and is left out of the order.
  const exploded = new Set((cfg.pie?.explode ?? []).map((c) => `label-${c}`));
  for (const side of ["left", "right"] as const) {
    const ls = labels
      .filter((l) => l.align === (side === "right" ? "left" : "right"))
      .sort((a, b) => Number(a.name!.replace("label-", "")) - Number(b.name!.replace("label-", "")));
    const ordered = ls.filter((l) => !exploded.has(l.name!));
    const ys = ordered.map((l) => l.y + l.h / 2);
    ys.forEach((y, k) => {
      if (k && (side === "left" ? y > ys[k - 1] + 0.01 : y < ys[k - 1] - 0.01))
        out.push(`${ordered[k].name} is out of order on the ${side}`);
    });
    // One size for a moved label and the labels next to it down the side: a crowd.
    ls.forEach((l, k) => {
      if (!moved.has(l.name!)) return;
      for (const nb of [ls[k - 1], ls[k + 1]])
        if (nb && Math.abs(nb.fontSize - l.fontSize) > 0.01)
          out.push(
            `${l.name} (${l.fontSize.toFixed(1)}pt) and ${nb.name} (${nb.fontSize.toFixed(1)}pt) are one crowd, two sizes`,
          );
    });
  }
  return out;
}

describe("a pie's outside labels, over a sweep", () => {
  for (const kind of kinds)
    for (const [pat, make] of Object.entries(patterns))
      it(`${kind}, ${pat}: no leader through a label, none crossing, order and floor kept, one size per crowd`, () => {
        const bad: string[] = [];
        for (let n = 2; n <= 24; n++)
          for (const [w, h] of frames)
            for (const long of [false, true]) {
              if (long && n > 8) continue;
              for (const v of violations(cfgOf(kind, make(n), w, h, long)))
                bad.push(`n=${n} ${w}x${h}${long ? " long" : ""}: ${v}`);
            }
        expect(bad.slice(0, 8), `${bad.length} violations`).toEqual([]);
      }, 120000);
});

describe("what the sweep must not disturb", () => {
  it("an uncrowded pie has radial leaders and one-size-fits labels, as ever", () => {
    const s = buildChart(cfgOf("pie", [40, 25, 15, 12, 8], 720, 405, false));
    const labels = textsOf(s.nodes, /^label-/);
    expect(labels.length).toBe(5);
    expect(new Set(labels.filter((l) => l.align !== "center").map((l) => l.fontSize)).size).toBeLessThanOrEqual(1);
    const w = s.nodes.find((n) => n.kind === "wedge") as { cx: number; cy: number };
    for (const ld of linesOf(s.nodes)) {
      const c = (ld.x1 - w.cx) * (ld.y2 - w.cy) - (ld.y1 - w.cy) * (ld.x2 - w.cx);
      expect(Math.abs(c), ld.name).toBeLessThan(0.01);
    }
  });
});
