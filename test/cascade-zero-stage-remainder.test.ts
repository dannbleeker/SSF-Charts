import { describe, expect, it } from "vitest";
import { build } from "./text-ink-overlap-helpers";

describe("a cascade's remainder block hangs from the true height of its stage", () => {
  it("a zero stage's drop block ends where the previous stage's bar ends", () => {
    const ns = build({
      kind: "cascade",
      data: { categories: ["Total", "Won", "Lost"], series: [{ name: "v", values: [100, 0, 0] }] },
    });
    const stage0 = ns.find((n) => n.name === "stage-0");
    const drop = ns.find((n) => n.name === "drop-1");
    expect(drop.y + drop.h).toBeLessThanOrEqual(stage0.y + stage0.h + 0.01);
  });
  it("an ordinary stage's block still starts at the foot of its bar", () => {
    const ns = build({
      kind: "cascade",
      data: { categories: ["Total", "Won"], series: [{ name: "v", values: [100, 60] }] },
    });
    const stage1 = ns.find((n) => n.name === "stage-1");
    const drop = ns.find((n) => n.name === "drop-1");
    expect(drop.y).toBeCloseTo(stage1.y + stage1.h, 6);
  });
});
