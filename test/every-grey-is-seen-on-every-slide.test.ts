import { expect, it } from "vitest";
import { buildAgendaScene } from "../src/core/agenda";
import { buildChart } from "../src/core/chart";
import { contrastRatio } from "../src/core/color";
import { buildCheckbox, buildHarveyBall, buildKpiTile, buildProcessFlow, buildTableScene } from "../src/core/elements";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import type { Scene, SceneNode } from "../src/core/scene";

/**
 * Greys chosen for a white slide were lost on another one in rounds 100 to 120, each time in a place nobody had looked at. This
 * looks at all of them: every kind and every element, on the slides decks have. A coloured mark is told apart by its hue, and a
 * pale cell of a colour scale means a low value, so only greys are asked.
 */
const SLIDES = ["#ffffff", "#f5f0e1", "#e7e6e6", "#d9d9d9", "#bfbfbf", "#a6a6a6", "#0b1f3a", "#12301f", "#000000"];
const styleOn = (background: string) => {
  const dark = contrastRatio(background, "#ffffff") > 4.5;
  return { background, text: dark ? "#f2f2f2" : "#0b0b0b" };
};
const isGrey = (paint: unknown): paint is string => {
  if (typeof paint !== "string" || !/^#[0-9a-f]{6}$/i.test(paint)) return false;
  const rgb = [1, 3, 5].map((i) => parseInt(paint.slice(i, i + 2), 16));
  return Math.max(...rgb) - Math.min(...rgb) < 16;
};
/** What a mark is painted with: its fill and its outline. */
const paintsOf = (n: SceneNode): unknown[] =>
  ["fill", "stroke"].map((k) => (n as unknown as Record<string, unknown>)[k]).filter((c) => c && c !== "none");
/** Pale on purpose: low values of a colour scale, and the tint behind an agenda's chapter, which has a bar and bold text as well. */
const PALE = /^legend-step|^cell-\d|^tile-(FI|PL)$|^agenda-hl/;
const lost = ({ nodes }: Scene, slide: string): string[] =>
  nodes
    .filter((n) => n.kind !== "text" && !PALE.test(n.name ?? ""))
    .filter((n) => paintsOf(n).length > 0 && paintsOf(n).every((c) => isGrey(c) && contrastRatio(c, slide) < 1.2))
    .map((n) => `${n.name} ${paintsOf(n).join(" ")}`);

it.each(SLIDES)("no grey mark of any chart is lost on a %s slide", (background) => {
  const found = CHART_KINDS.flatMap(({ kind }) =>
    lost(buildChart({ ...sampleConfig(kind), style: styleOn(background) }), background).map((n) => `${kind} ${n}`),
  );
  expect(found).toEqual([]);
});

it.each(SLIDES)("no grey mark of any element is lost on a %s slide", (background) => {
  const style = styleOn(background);
  const scenes = {
    table: buildTableScene(
      [
        ["Region", "Q1"],
        ["North", "[flat] 12"],
        ["South", "[50%] 9"],
      ],
      300,
      { chartStyle: style, totalRow: true },
    ),
    flow: buildProcessFlow(["Plan", "Build", "Ship"], 1, 480, 40, background),
    agenda: buildAgendaScene(["One", "Two"], { highlight: 0, style }),
  };
  for (const [name, scene] of Object.entries(scenes)) expect(lost(scene, background), name).toEqual([]);
  // These stand on a white panel of their own, which their outline or their mark shows.
  for (const scene of [
    buildKpiTile({ label: "Revenue", value: "4.2m", delta: "+3%" }),
    buildHarveyBall(0.5, 24),
    buildCheckbox("partial", 20),
  ])
    expect(scene.nodes.some((n) => (n as { fill?: string }).fill === "#ffffff")).toBe(true);
});
