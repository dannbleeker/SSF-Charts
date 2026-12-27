import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

const texts = (start: number[], end: number[]) =>
  buildChart({
    kind: "gantt",
    width: 520,
    height: 300,
    data: {
      categories: ["Build", "Run"],
      series: [
        { name: "Start", values: start },
        { name: "End", values: end },
      ],
    },
  }).nodes.flatMap((n) => (n.kind === "text" ? [n.text] : []));

describe("a Gantt whose Start and End are plain years", () => {
  it("writes them as years", () => {
    const t = texts([2024, 2025], [2027, 2026]);
    expect(t).toContain("2024");
    expect(t.filter((s) => /\d,\d{3}/.test(s))).toEqual([]);
  });
  it("CONTROL: other numbers keep their thousands mark", () => {
    expect(texts([1000, 4000], [5000, 9000]).filter((s) => /\d,\d{3}/.test(s)).length).toBeGreaterThan(0);
  });
});
