/** The numbers of a combo's close lines are kept off the numbers of the neighbouring categories, as a line chart's are. */
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { TextNode } from "../src/core/scene";

describe("numbers of two close lines on a narrow combo", () => {
  it.each([2, 3])("do not run over one another (step %i)", (k) => {
    const n = 12;
    const lines = [0, 1].map((i) => ({
      name: `l${i}`,
      type: "line" as const,
      values: Array.from({ length: n }, (_, c) => 1000 + ((c * k + i * 7) % 11) * 3),
    }));
    const series = [{ name: "c", values: Array.from({ length: n }, () => 1040) }, ...lines];
    const data = { categories: Array.from({ length: n }, (_, i) => `c${i}`), series };
    const { nodes } = buildChart({
      kind: "combo",
      width: 300,
      height: 300,
      data,
      decorations: { segmentLabels: true },
    });
    const boxes = nodes
      .filter((x): x is TextNode => x.kind === "text" && /^combo-label-/.test(x.name ?? ""))
      .map(tightBox);
    const over = boxes.flatMap((a, i) =>
      boxes
        .slice(i + 1)
        .filter(
          (b) => a.x + 0.5 < b.x + b.w && b.x + 0.5 < a.x + a.w && a.y + 0.5 < b.y + b.h && b.y + 0.5 < a.y + a.h,
        ),
    );
    expect(boxes).toHaveLength(2 * n);
    expect(over).toHaveLength(0);
  });
});
