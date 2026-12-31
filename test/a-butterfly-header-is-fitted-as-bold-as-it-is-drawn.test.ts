import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { textWidth } from "../src/core/scene";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

it("keeps a long series name inside its half of the butterfly", () => {
  const headers = buildChart({
    kind: "butterfly",
    width: 720,
    height: 300,
    style: { fontSize: 24 },
    data: {
      categories: ["a", "b", "c"],
      series: [
        { name: "Customers in the northern region and their loyalty programme", values: [1, 2, 3] },
        { name: "Customers in the southern region and their loyalty programme", values: [3, 2, 1] },
      ],
    },
  } as ChartConfig).nodes.filter((n): n is TextNode => n.kind === "text" && !!n.name?.startsWith("header-"));
  expect(headers.length).toBe(2);
  for (const h of headers) expect(textWidth(h.text, h.fontSize, true)).toBeLessThanOrEqual(h.w);
});
