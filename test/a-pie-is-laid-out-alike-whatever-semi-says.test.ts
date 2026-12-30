import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

it("lays a pie out alike whether or not it says semi, and takes a pull of a slice that is not there for no gap", () => {
  let seed = 11;
  const rnd = () => (seed = (seed * 48271) % 2147483647) / 2147483647;
  for (let run = 0; run < 200; run++) {
    const count = 2 + Math.floor(rnd() * 3);
    const cfg: ChartConfig = {
      kind: "pie",
      width: 120 + Math.floor(rnd() * 300),
      height: 120 + Math.floor(rnd() * 200),
      data: {
        categories: Array.from({ length: count }, (_, i) => `Region ${i}`),
        series: [{ name: "S", values: Array.from({ length: count }, () => 1 + Math.floor(rnd() * rnd() * 100)) }],
      },
    };
    const plain = buildChart(cfg).nodes;
    expect(buildChart({ ...cfg, pie: { semi: true } }).nodes, JSON.stringify(cfg)).toEqual(plain);
    for (const n of buildChart({ ...cfg, pie: { explode: [99] } }).nodes)
      if (n.kind === "wedge") expect(n.backed).toBe(true);
  }
});
