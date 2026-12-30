import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { inkBoxOf } from "../src/core/layout/pie-leaders";
import type { SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const texts = (cfg: ChartConfig) => buildChart(cfg).nodes.flatMap((n) => (n.kind === "text" ? [n.text] : []));

describe("background content and labels", () => {
  it("leaves the Gantt's axis alone for a holiday outside the plan", () => {
    const day = (s: string) => Date.parse(s) / 86400000;
    const plan: ChartConfig = {
      kind: "gantt",
      width: 640,
      height: 300,
      data: {
        categories: ["Build", "Ship"],
        dates: true,
        series: [
          { name: "Start", values: [day("2026-01-05"), day("2026-02-02")] },
          { name: "End", values: [day("2026-01-30"), day("2026-03-02")] },
        ],
      },
    };
    const year = [day("2026-01-01"), day("2026-12-25")];
    const holidays: ChartConfig = {
      ...plan,
      data: { ...plan.data, series: [...plan.data.series, { name: "Holiday", values: year }] },
    };
    expect(texts(holidays)).toEqual(texts(plan));
  });

  it("keeps the sign of a butterfly's negative value shown as a share", () => {
    const out = texts({
      kind: "butterfly",
      width: 480,
      height: 300,
      data: {
        categories: ["a"],
        series: [
          { name: "L", values: [-5] },
          { name: "R", values: [3] },
        ],
      },
      decorations: { labelContent: ["percent"] },
    });
    expect(out.some((t) => /^[−-]63/.test(t))).toBe(true);
  });

  it("stops a gauge's leader short of a label at twelve o'clock", () => {
    const base = sampleConfig("doughnut");
    const nodes = buildChart({ ...base, pie: { ...base.pie, semi: true } }).nodes;
    const leaders = nodes.filter((n): n is Extract<SceneNode, { kind: "line" }> => n.kind === "line");
    for (const l of leaders.filter((n) => n.name?.startsWith("leader-"))) {
      const label = nodes.find((n) => n.name === l.name!.replace("leader-", "label-"));
      expect(label?.kind).toBe("text");
      const b = inkBoxOf(label as TextNode);
      const inside = l.x2 >= b.x0 - 0.4 && l.x2 <= b.x1 + 0.4 && l.y2 >= b.y0 - 0.4 && l.y2 <= b.y1 + 0.4;
      expect(inside).toBe(false);
    }
  });
});
