// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import type { ChartConfig } from "../src/core/types";

afterAll(async () => {
  await sleep(250);
});

const key = (k: string) =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true }));
const transpose = () =>
  [...document.querySelectorAll<HTMLButtonElement>("#datasheet button")]
    .find((b) => b.textContent === "⇄ Transpose")!
    .click();
const colours = (): (string | undefined)[] =>
  (JSON.parse(($("json-io") as HTMLTextAreaElement).value) as ChartConfig).data.series.map((s) => s.color);

/**
 * A ⇄ Transpose parks the series colours in `seriesMeta[].carry` for the next transpose to give back. A chart swap's undo rebuilt
 * the pane from the chart's config, which has no `carry`, so Transpose, pick another type, Ctrl+Z, Transpose gave back a chart
 * with no series colours - the MANUAL promises they come back.
 */
describe("the series colours a Transpose parked survive a chart swap and its undo", () => {
  const import_ = async (config: ChartConfig) => {
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(config);
    $("json-import").click();
    await sleep(60);
  };
  const setup = async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await import_({
      kind: "clustered",
      data: {
        categories: ["A", "B", "C"],
        series: [
          { name: "S1", values: [1, 2, 3], color: "#ff0000" },
          { name: "S2", values: [4, 5, 6], color: "#00ff00" },
        ],
      },
    } as ChartConfig);
    $("json-export").click();
    expect(colours(), "set-up").toEqual(["#ff0000", "#00ff00"]);
  };
  const pick = async (kind: string) => {
    (document.querySelector(`#gallery .thumb[data-kind="${kind}"]`) as HTMLElement).click();
    await sleep(100);
  };

  it("control: two Transposes alone give the colours back", async () => {
    await setup();
    transpose();
    await sleep(50);
    transpose();
    await sleep(60);
    $("json-export").click();
    expect(colours()).toEqual(["#ff0000", "#00ff00"]);
  });

  it("Transpose, pick another type, Ctrl+Z, Transpose again: the colours are back", async () => {
    await setup();
    transpose();
    await sleep(50);
    await pick("line");
    key("z");
    await sleep(60);
    transpose();
    await sleep(60);
    $("json-export").click();
    expect(colours()).toEqual(["#ff0000", "#00ff00"]);
  });

  it("an Import over a transposed chart, then Ctrl+Z, then Transpose: the colours are back", async () => {
    await setup();
    transpose();
    await sleep(50);
    await import_({
      kind: "pie",
      data: { categories: ["x", "y"], series: [{ name: "P", values: [1, 2] }] },
    } as ChartConfig);
    key("z");
    await sleep(60);
    transpose();
    await sleep(60);
    $("json-export").click();
    expect(colours()).toEqual(["#ff0000", "#00ff00"]);
  });

  it("the same through redo and one more undo", async () => {
    await setup();
    transpose();
    await sleep(50);
    await pick("line");
    key("z");
    await sleep(60);
    key("y");
    await sleep(60);
    key("z");
    await sleep(60);
    transpose();
    await sleep(60);
    $("json-export").click();
    expect(colours()).toEqual(["#ff0000", "#00ff00"]);
  });
});
