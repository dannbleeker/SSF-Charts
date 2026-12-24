// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * Same scale redraws one chart at a time. When one chart's update THROWS (the host refused a sync) and another lands,
 * the thrown chart was counted among the applied ones and its error dropped, so the note said "applied to 2 charts"
 * over a chart that never changed.
 */
const calls = { n: 0 };
vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartsInSlides: async (items: { target: unknown }[]) => {
      calls.n++;
      if (calls.n === 1) throw new Error("GeneralException: the host refused");
      return Object.defineProperty(
        items.map((i) => ({ ...(i.target as object) })),
        "perItem",
        { value: items.map((i) => ({ ...(i.target as object), shapeId: "new" })) },
      );
    },
    listChartsInDeck: async () => scan,
  };
});

afterAll(async () => {
  await sleep(250);
});

const cfg = (title: string, values: number[]): ChartConfig => ({
  kind: "stacked",
  title,
  width: 400,
  height: 260,
  data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
});
const mk = (title: string, slideId: string, values: number[]) => ({
  configJson: JSON.stringify(cfg(title, values)),
  target: { slideId, shapeId: "a" + slideId, left: 0, top: 0 },
});
const scan = {
  charts: [mk("A", "s1", [1, 2, 3]), mk("B", "s2", [40, 50, 60])],
  unread: 0,
  short: 0,
  tagsUnread: 0,
  slides: 2,
  nested: [],
};
const noteText = () => $("host-note").textContent ?? "";

describe("Same scale when one chart's update throws and another lands", () => {
  it("says how many were reached and that the deck is not on one scale", async () => {
    installHost([makeSlide("s1"), makeSlide("s2")]);
    await bootPane();
    $("same-scale").click();
    for (let i = 0; i < 600 && !/Same scale/.test(noteText()); i++) await sleep(10);
    await sleep(50);
    expect(noteText()).not.toMatch(/applied to 2 charts/);
    expect(noteText()).toMatch(/reached 1 of 2 charts/);
    expect(noteText()).toMatch(/not on one scale/);
  });
});
