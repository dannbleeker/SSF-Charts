// @vitest-environment jsdom
/**
 * A combo's columns decide what its column controls can do, a slope chart with `bump` still draws a scale, and a line
 * chart's difference arrow reads the series chosen.
 */
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { sampleConfig } from "../src/core/samples";
import { $, bootPane, sleep } from "./helpers/pane-boot";

const labels = () => [...document.querySelectorAll("#options label")].map((l) => l.textContent?.trim() ?? "");
const has = (text: string) => labels().some((l) => l.startsWith(text));
const number = (key: string) => document.querySelector(`#options [data-number-key="${key}"]`);

async function load(cfg: unknown) {
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(cfg);
  $("json-import").click();
  await sleep(60);
}

describe("the options panel", () => {
  it("offers a combo only the column controls its columns read", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await load(sampleConfig("combo"));
    expect(has("Column totals") && has("Grand total")).toBe(true);
    for (const columns of ["stacked100", "mekko", "area"]) {
      await load({ ...sampleConfig("combo"), combo: { columns } });
      expect(has("Column totals"), columns).toBe(false);
      expect(has("Grand total"), columns).toBe(false);
      expect(number("breakFrom"), columns).toBeNull();
    }
    await load({ ...sampleConfig("combo"), combo: { columns: "waterfall" } });
    expect(has("Column totals")).toBe(true);
    expect(has("Grand total")).toBe(false);
    expect(has("Connector lines")).toBe(false);
  });

  it("offers Axis scale on a slope chart that also says bump, and a series for a line's difference arrow", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await load({ ...sampleConfig("line"), decorations: { slope: true, bump: true } });
    expect(number("scaleMin")).not.toBeNull();
    await load({ ...sampleConfig("line"), decorations: { difference: { from: 0, to: 1 } } });
    expect(has("series")).toBe(true);
  });
});
