// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { readDeckStyleWithReason, writeDeckStyleWithReason } from "../src/render/deck-style";
import { insertSceneIntoSlide } from "../src/render/powerpoint";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep, typeInto } from "./helpers/pane-boot";

afterEach(() => vi.restoreAllMocks());

const chart = (title: string, top: number): ChartConfig => ({
  kind: "stacked",
  title,
  width: 400,
  height: 260,
  data: { categories: ["A", "B"], series: [{ name: "S", values: [3, top] }] },
});
const said = () => $("host-note").textContent ?? "";

/** Two charts on each of two slides, and the write queue held by something else once `hold` is called. */
async function pane() {
  const slides = [makeSlide("s1"), makeSlide("s2")];
  const ctx: any = installHost(slides);
  const drawn: any[] = [];
  for (const [title, top, slideId] of [
    ["P", 4, "s1"],
    ["Q", 50, "s1"],
    ["R", 700, "s2"],
    ["T", 900, "s2"],
  ] as const) {
    const cfg = chart(title, top);
    drawn.push(await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId }));
  }
  await bootPane();
  const select = (slide: 0 | 1, ids: string[]) => {
    ctx.presentation.setSelectedSlides([slides[slide].id]);
    slides[slide].setSelectedShapes(ids);
  };
  const { inWriteTurn } = await import("../src/taskpane/write-turn");
  const hold = () => {
    let end!: () => void;
    const write = inWriteTurn(() => new Promise<void>((r) => (end = r)));
    return { end, write };
  };
  return { slides, drawn, select, hold };
}

const configsOn = async () => {
  const { listChartsInDeck } = await import("../src/render/powerpoint");
  return (await listChartsInDeck()).charts.map((c) => JSON.parse(c.configJson) as ChartConfig);
};

describe("a press that waits", () => {
  it("rescales the charts selected at the press", async () => {
    const { drawn, select, hold } = await pane();
    select(0, [drawn[0].shapeId, drawn[1].shapeId]);
    const { end, write } = hold();
    $("same-scale-sel").click();
    await sleep(50);
    expect(said()).toContain("Waiting for the action before this one");
    select(1, [drawn[2].shapeId, drawn[3].shapeId]);
    end();
    await write;
    await vi.waitFor(() => expect(said()).toContain("Same scale applied to 2 charts"), { timeout: 20000 });
    const scales = Object.fromEntries((await configsOn()).map((c) => [c.title, c.scale?.max]));
    expect(scales.P).toBe(scales.Q);
    expect(scales.P).toBeGreaterThanOrEqual(53);
    expect([scales.R, scales.T]).toEqual([undefined, undefined]);
  }, 60000);

  it("explodes the chart selected at the press, or refuses that one", async () => {
    const { drawn, select, hold } = await pane();
    select(0, [drawn[0].shapeId, drawn[1].shapeId]);
    const { end, write } = hold();
    $("explode").click();
    await sleep(50);
    select(1, [drawn[2].shapeId]);
    end();
    await write;
    await vi.waitFor(() => expect(said()).toContain("2 charts are selected"), { timeout: 20000 });
  }, 60000);

  it("writes the edit it was pressed for though the chart was read back from the slide meanwhile", async () => {
    const { drawn, select, hold } = await pane();
    select(0, [drawn[0].shapeId]);
    $("load-selection").click();
    await vi.waitFor(() => expect($("insert").textContent).toBe("Update chart"), { timeout: 5000 });
    const { end, write } = hold();
    await typeInto($("chart-title"), "Typed edit");
    $("insert").click();
    await sleep(20);
    $("load-selection").click();
    await vi.waitFor(() => expect($<HTMLInputElement>("chart-title").value).toBe("P"), { timeout: 5000 });
    end();
    await write;
    await vi.waitFor(async () => expect((await configsOn()).map((c) => c.title)).toContain("Typed edit"), {
      timeout: 20000,
    });
    expect($<HTMLInputElement>("chart-title").value).toBe("Typed edit");
  }, 60000);
});

it("two saves of the style at once leave one the deck can be read by", async () => {
  const ctx: any = installHost([makeSlide("s1")]);
  const parts = ctx.presentation.customXmlParts;
  const real = parts.getByNamespace.bind(parts);
  // A collection as Office.js hands it over: what it held when it was loaded.
  parts.getByNamespace = (ns: string) => {
    const live = real(ns);
    const loaded = {
      items: [] as unknown[],
      load(p: string) {
        live.load(p);
        loaded.items = [...live.items];
      },
    };
    return loaded;
  };
  const save = (hex: string) => writeDeckStyleWithReason({ palette: [hex, "#445566"] });
  const both = await Promise.all([save("#111111"), save("#222222")]);
  expect(both.map((r) => r.saved)).toEqual([true, true]);
  parts.getByNamespace = real;
  expect((await readDeckStyleWithReason()).style?.palette?.[0]).toBe("#222222");
});

it("a number box shows a hexadecimal text as it was typed, not as a number", async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
  const { boxText } = await import("../src/taskpane/number-box-values");
  expect(boxText("0x10")).toBe("0x10");
  expect(boxText("16")).toBe("16");
});
