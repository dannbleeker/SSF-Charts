import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * One long stage name took every name and number of a funnel (and of a sideways
 * Mekko) down to the floor: the labels were shrunk until the WIDEST name fitted its
 * gutter. The gutter is capped to a share of the frame, so the name is cut to it.
 */
const fontsOf = (cfg: ChartConfig, re: RegExp) =>
  buildChart(cfg)
    .nodes.filter((n): n is TextNode => n.kind === "text" && re.test(n.name ?? ""))
    .map((n) => n.fontSize);

describe("one long name does not shrink the others", () => {
  const funnel = (first: string): ChartConfig =>
    ({
      kind: "funnel",
      width: 300,
      height: 200,
      data: {
        categories: [first, "Sales accepted", "Opportunity", "Proposal sent", "Contract negotiation", "Closed won"],
        series: [{ name: "Deals", values: [2400, 1450, 720, 410, 230, 150] }],
      },
      decorations: { segmentLabels: true },
    }) as ChartConfig;

  it("a funnel keeps the size of the stage names and numbers, and cuts the long name", () => {
    const long = funnel("Marketing qualified leads from every channel");
    const short = funnel("Leads");
    expect(fontsOf(long, /^(category|stage-value)-/)).toHaveLength(12);
    expect(fontsOf(long, /^(category|stage-value)-/)).toEqual(fontsOf(short, /^(category|stage-value)-/));
    expect(Math.min(...fontsOf(long, /^category-/))).toBeGreaterThanOrEqual(8);
    const name = buildChart(long).nodes.find((n) => n.name === "category-0") as TextNode;
    expect(name.text.endsWith("…")).toBe(true);
  });

  const mekko = (first: string): ChartConfig =>
    ({
      kind: "mekko",
      horizontal: true,
      width: 300,
      height: 200,
      data: {
        categories: [first, "North America", "Asia Pacific", "LatAm"],
        series: [
          { name: "Enterprise", values: [420, 380, 150, 40] },
          { name: "SMB", values: [140, 190, 160, 70] },
        ],
      },
      decorations: { segmentLabels: true },
    }) as ChartConfig;

  it("a sideways Mekko keeps the size of the row names, and cuts the long name", () => {
    const long = mekko("Europe, Middle East and Africa");
    const short = mekko("Europe");
    const other = (cfg: ChartConfig) =>
      (buildChart(cfg).nodes.find((n) => n.name === "category-1") as TextNode).fontSize;
    expect(other(long)).toBe(other(short));
    const name = buildChart(long).nodes.find((n) => n.name === "category-0") as TextNode;
    // The name is cut and its share kept: "Europe, Middle E… (44%)", not "Europe, Middle East and…".
    expect(name.text).toMatch(/^.+…\s\(\d+%\)$/);
  });
});

describe("a Mekko's cut name keeps its share", () => {
  it("under a narrow column too", () => {
    const cfg = {
      kind: "mekko",
      width: 300,
      height: 200,
      data: {
        categories: ["Europe, Middle East and Africa", "Benelux", "APAC"],
        series: [{ name: "Revenue", values: [30, 44, 26] }],
      },
      decorations: { segmentLabels: true },
    } as ChartConfig;
    const name = buildChart(cfg).nodes.find((n) => n.name === "category-0") as TextNode;
    expect(name.text).toMatch(/…\s\(\d+%\)$/);
  });
});
