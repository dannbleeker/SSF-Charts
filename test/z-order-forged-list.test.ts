// @vitest-environment jsdom
/**
 * A forged parts list does not steer where the redrawn chart lands in the stack.
 *
 * `desiredOrder` slots the redrawn chart at the lowest place any LISTED old shape held, and the
 * update passed it the raw parts tag. That tag is deck content: one naming the user's bottom
 * shape (which the owner check rightly leaves alive) put the redrawn chart under every shape
 * the user owns. The slot now comes from the shapes the update actually deleted.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import {
  CHART_PARTS_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { desiredOrder } from "../src/render/z-order";
import { faults, installHost, makeShape, makeSlide } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});

const cfg = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: {
    categories: ["A", "B", "C"],
    series: [
      { name: "S1", values: [3, 4, 5] },
      { name: "S2", values: [1, 2, 3] },
    ],
  },
} as ChartConfig;
const second = { ...cfg, kind: "clustered", title: "Edited" } as ChartConfig;

const user = (name: string) => {
  const s = makeShape("geometricShape", "rectangle", { left: 30, top: 30, width: 60, height: 30 });
  s.name = name;
  return s;
};

describe("the slot of a redrawn chart comes from what was deleted", () => {
  it("desiredOrder: a listed shape the host still lists does not steer", () => {
    const d = desiredOrder(
      ["U0", "U1", "U2", "A"],
      ["U0", "U1", "U2", "A2"],
      [{ oldIds: ["A", "U0"], newIds: ["A2"] }],
    );
    expect(d).toEqual(["U0", "U1", "U2", "A2"]);
  });

  it("an ungrouped chart whose parts tag names the user's bottom shape is redrawn above it", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    const bottom = user("USER_BOTTOM");
    slide.created.push(bottom);
    faults.refuseGroups = 100000;
    await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
    slide.created.push(user("USER_TOP"));
    const found = (await listChartsInDeck()).charts[0];
    const anchor = slide.created.find((s) => s.id === found.target.shapeId)!;
    const listed = JSON.parse(anchor.tagStore.get(CHART_PARTS_TAG)!) as string[];
    anchor.tagStore.set(CHART_PARTS_TAG, JSON.stringify([bottom.id, ...listed]));
    const target = { ...found.target, partIds: [bottom.id, ...(found.target.partIds ?? [])] };
    await updateChartsInSlides([{ scene: buildChart(second), target, opts: { tagData: JSON.stringify(second) } }]);
    const live = slide.created.filter((s) => !s.deleted);
    expect(bottom.deleted, "the user's shape is not the chart's to delete").toBe(false);
    const order = live.map((s) => s.name ?? "part");
    expect(order[0], `order after Update: ${order.join(",")}`).toBe("USER_BOTTOM");
    expect(order[order.length - 1], `order after Update: ${order.join(",")}`).toBe("USER_TOP");
  });
});
