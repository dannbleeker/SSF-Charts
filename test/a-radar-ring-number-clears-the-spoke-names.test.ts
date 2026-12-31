import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { textWidth } from "../src/core/scene";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** Where the writing is, which a long number carries well past a box of a few letters. */
const ink = (n: TextNode) => {
  const w = textWidth(n.text, n.fontSize, n.bold);
  const x = n.align === "right" ? n.x + n.w - w : n.align === "center" ? n.x + (n.w - w) / 2 : n.x;
  return { x, y: n.y + n.h * 0.2, w, h: n.h * 0.6 };
};

it.each([false, true])("moves or drops a long ring number that would cross a spoke's name (bars %s)", (bars) => {
  for (const [width, height, fontSize] of [
    [360, 240, 10],
    [360, 240, 12],
    [480, 300, 14],
  ]) {
    const texts = buildChart({
      kind: "radar",
      width,
      height,
      style: { fontSize },
      radar: { bars },
      numberFormat: { suffix: " million DKK" },
      data: {
        categories: ["Sales", "Marketing", "Operations", "Finance", "IT", "Human resources"],
        series: [
          { name: "a", values: [9000, 4000, 7000, 2000, 9000, 7000] },
          { name: "b", values: [6000, 9000, 5000, 8000, 9000, 1000] },
        ],
      },
    } as ChartConfig).nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);
    const names = texts.filter((n) => n.name?.startsWith("category-") || n.name?.startsWith("spoke-"));
    expect(names.length).toBeGreaterThan(0);
    for (const tick of texts.filter((n) => n.name?.startsWith("tick-"))) {
      const a = ink(tick);
      const hit = names.filter((n) => {
        const b = ink(n);
        return a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;
      });
      expect(
        hit.map((n) => n.text),
        `${width}x${height} ${tick.text}`,
      ).toEqual([]);
    }
  }
});
