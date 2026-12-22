import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

const labels = (values: any[]) =>
  (
    buildChart({
      kind: "clustered",
      width: 640,
      height: 360,
      data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
    } as any).nodes as any[]
  )
    .filter((n) => n.kind === "text" && /^label-/.test(n.name))
    .map((n) => n.text);

describe("series values written as strings", () => {
  it("a finite numeric string is read as the number it spells", () => {
    expect(labels(["10", " 20 ", "3.5", "-4", "1e2"])).toEqual(labels([10, 20, 3.5, -4, 100]));
    expect(labels(["10", "20"]).length).toBe(2);
  });
  it("anything else is a blank cell", () => {
    const bad = ["abc", "", "0x10", "Infinity", "1,5", "NaN"];
    expect(labels(bad)).toEqual([]);
    expect(labels([...bad, "7"])).toEqual(labels([null, null, null, null, null, null, 7]));
    expect(labels([...bad, "7"]).length).toBe(1);
  });
});
