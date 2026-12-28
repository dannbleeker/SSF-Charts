import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { judgeList } from "../src/render/list-fit";

/**
 * The parts of a chart and the nodes of its scene are both the deck's to set. Looked through node by node for each part, a small
 * prepared file held the pane for minutes.
 */
it("a long parts list on a chart of very many shapes is judged in one look at each", async () => {
  const cats = Array.from({ length: 1000 }, (_, c) => `c${c}`);
  const series = Array.from({ length: 20 }, (_, i) => ({ name: `s${i}`, values: cats.map(() => 1) }));
  const cfg = { kind: "stacked", width: 480, height: 300, data: { categories: cats, series } } as ChartConfig;
  expect(buildChart(cfg).nodes.length).toBeGreaterThan(10_000);
  const box = { left: 0, top: 0, width: 5, height: 5, isNullObject: false };
  const ids = Array.from({ length: 20_000 }, (_, k) => `p${k}`);
  const parts = ids.map((id) => ({ ...box, id, name: "seg-0-0" }));
  const tag = (value: string) => ({ isNullObject: false, value });
  const entry = {
    old: { ...box, id: "a", name: "bar" },
    wasConfig: tag(JSON.stringify(cfg)),
    wasDraw: tag("x"),
    it: { target: { partIds: ids } },
  };
  const t0 = performance.now();
  const said = await judgeList(entry as never, parts as never, parts as never, { foreign: false });
  expect(said.strangers?.size).toBe(20_000);
  expect(performance.now() - t0).toBeLessThan(8000);
}, 120_000);
