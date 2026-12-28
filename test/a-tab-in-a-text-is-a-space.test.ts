import { expect, it } from "vitest";
import { buildAgendaScene } from "../src/core/agenda";
import { buildChart } from "../src/core/chart";
import { buildKpiTile, buildProcessFlow, buildTableScene } from "../src/core/elements";
import { CHART_KINDS } from "../src/core/samples";
import { sampleConfig } from "../src/core/samples";
import type { Scene } from "../src/core/scene";

/**
 * A tab was measured and previewed as a space, and handed to PowerPoint as a tab, which jumps to the next tab stop there. A
 * numbered list pasted from Word has one after each number.
 */
const tabbed = (scene: Scene) => scene.nodes.filter((n) => "text" in n && /\t/.test(String(n.text)));

it.each(CHART_KINDS.map((k) => k.kind))("no text of a %s chart holds a tab", (kind) => {
  const sample = sampleConfig(kind);
  const tab = (s: string | undefined) => (s ?? "a").replace(/ |$/, "\t");
  const scene = buildChart({
    ...sample,
    title: "1.\tRevenue",
    footnote: "a\tb",
    valueAxisTitle: "EUR\tk",
    data: { ...sample.data, categories: sample.data.categories.map((c) => tab(String(c))) },
  });
  expect(scene.nodes.length).toBeGreaterThan(2);
  expect(tabbed(scene)).toEqual([]);
});

it("nor does a text of an element", () => {
  const text = "1.\tIntro";
  for (const scene of [
    buildAgendaScene([text], { title: text }),
    buildKpiTile({ label: text, value: text, delta: text }),
    buildProcessFlow([text]),
    buildTableScene([[text]]),
  ])
    expect(tabbed(scene)).toEqual([]);
});
