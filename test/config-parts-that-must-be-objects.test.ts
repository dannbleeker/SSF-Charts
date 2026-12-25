// @vitest-environment jsdom
import { describe, expect, it, vi } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

/**
 * A STRING OR A LIST WHERE A CONFIG PART MUST BE AN OBJECT WAS SPREAD INTO ONE ENTRY PER CHARACTER.
 *
 * `"numberFormat": "0.0%"` is an easy slip by hand; the pane spread it into {"0":"0","1":".",...}, and 100,000 characters went into the
 * export, the tag, the template and the link as 1.2 MB. Every way in repairs it (`withSafeStyle`), the pane and Insert batch alike.
 * A config past the chart's limits is cut and said once by Insert batch, as the JSON box, a link and a template say it.
 */
const hold = vi.hoisted(() => ({ tags: [] as string[] }));
vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    insertSceneIntoSlide: async (scene: unknown, opts: { tagData?: string } = {}, onPhase?: unknown) => {
      if (opts.tagData) hold.tags.push(opts.tagData);
      return (real.insertSceneIntoSlide as (...a: unknown[]) => unknown)(scene, opts, onPhase);
    },
  };
});

const slipped = (): Record<string, unknown> => ({
  ...sampleConfig("clustered"),
  numberFormat: "0.0%".repeat(2000),
  labels: "x".repeat(2000),
  pie: "y".repeat(2000),
  waterfall: ["z"],
  decorations: "d".repeat(2000),
});

describe("config parts that must be objects", () => {
  it("the pane keeps none of them, so its export stays small", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(slipped());
    const { currentConfig } = await import("../src/taskpane/pane-state");
    const json = JSON.stringify(currentConfig());
    expect(json.length).toBeLessThan(5000);
    expect(json).not.toContain('"0":"0"');
  }, 30000);

  it("Insert batch keeps none of them in the tag", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    hold.tags.length = 0;
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify([slipped()]);
    $("json-insert-batch").click();
    await sleep(2500);
    expect(hold.tags.length).toBe(1);
    expect(hold.tags[0].length).toBeLessThan(5000);
  }, 30000);

  it("Insert batch cuts a config past the limits and says it once for the outcome", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    hold.tags.length = 0;
    const big = (): Record<string, unknown> => ({
      kind: "stacked",
      width: 480,
      height: 300,
      data: {
        categories: Array.from({ length: 4100 }, (_, i) => `c${i}`),
        series: [{ name: "S", values: Array.from({ length: 4100 }, (_, i) => i) }],
      },
    });
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify([big(), big()]);
    $("json-insert-batch").click();
    await sleep(6000);
    const said = $("host-note").textContent ?? "";
    expect(said).toMatch(/2 charts were cut to what a chart holds \(256 series, 4096 categories\)/);
    expect((said.match(/were cut to what a chart holds/g) ?? []).length).toBe(1);
    expect(JSON.parse(hold.tags[0]).data.categories.length).toBe(4096);
  }, 60000);
});
