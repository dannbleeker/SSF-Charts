// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { faults, installHost, makeSlide, resetDrawBatchCount } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

/**
 * A DRAW 2 THE HOST ANSWERS WITH IDS AND NEVER KEEPS IS NOT A SHAPE LOOSE ON THE SLIDE.
 *
 * Grouping counted the chart's shapes minus the group's members and said "N shapes could not be grouped and sit loose on the slide",
 * though the lost shapes are not on the slide at all (and with a Harvey ball the slide is empty). The shapes the slide's own listing did
 * not show are said as that when the listing agrees with the slide's shape count (a short listing proves nothing), and only the ones
 * it showed are loose.
 */
afterEach(() => {
  faults.loseDrawBatches = [];
});

const note = () => $("host-note").textContent ?? "";
async function press(id: string): Promise<string> {
  const button = $<HTMLButtonElement>(id);
  button.click();
  await sleep(30);
  for (let i = 0; i < 600 && button.disabled; i++) await sleep(10);
  await sleep(50);
  return note();
}

describe("a lost draw batch", () => {
  it("on Insert is said as missing shapes, not as loose ones", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(sampleConfig("clustered"));
    resetDrawBatchCount();
    faults.loseDrawBatches = [2];
    const said = await press("insert-new");
    expect(said).toMatch(/\d+ shapes? of the chart never reached the slide/);
    expect(said).not.toMatch(/sit loose on the slide/);
  }, 60000);

  it("on a Harvey ball is said as missing shapes, not as loose ones", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(sampleConfig("clustered"));
    await press("insert-new");
    resetDrawBatchCount();
    faults.loseDrawBatches = [1];
    const said = await press("harvey-insert");
    expect(said).not.toMatch(/sit loose on the slide/);
    expect(said).toMatch(/\d+ shapes? of the chart never reached the slide/);
  }, 60000);

  it("on Insert batch is said as missing shapes, not as loose ones", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    resetDrawBatchCount();
    faults.loseDrawBatches = [2];
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify([sampleConfig("clustered")]);
    const said = await press("json-insert-batch");
    expect(said).not.toMatch(/sit loose on the slide|sits loose beside/);
    expect(said).toMatch(/\d+ shapes? of the chart never reached the slide/);
  }, 60000);
});
