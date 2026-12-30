// @vitest-environment jsdom
import { beforeEach, expect, it } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

const plan = (kind: ChartConfig["kind"], rows: string[]): ChartConfig => ({
  kind,
  width: 400,
  height: 240,
  data: {
    categories: ["Kickoff", "Design gate", "Launch"],
    series: rows.map((name) => ({ name, values: name === "After" ? [null, 1, 2] : [1, 5, 9] })),
  },
});

beforeEach(async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
});

/** Load `cfg`, put the cursor in the first task's column ("+ Column" adds one after it), press the sheet button, and read the After row back. */
async function after(cfg: ChartConfig, button: string): Promise<(number | null)[]> {
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(cfg);
  $("json-import").click();
  await sleep(30);
  $("datasheet").querySelector<HTMLInputElement>('input[data-row="1"][data-col="1"]')!.focus();
  [...$("datasheet").querySelectorAll<HTMLButtonElement>(".sheet-controls button")]
    .find((b) => b.textContent === button)!
    .click();
  await sleep(30);
  $("json-export").click();
  const out = JSON.parse(($("json-io") as HTMLTextAreaElement).value) as ChartConfig;
  return out.data.series.find((s) => s.name === "After")!.values;
}

it.each([["Milestone"], ["Start", "Milestone"], ["Start", "End"]])(
  "moves a gantt's numbers with their tasks on a plan of %s rows",
  async (...rows) => {
    const cfg = plan("gantt", [...rows, "After"]);
    expect(await after(cfg, "+ Column")).toEqual([null, null, 1, 3]);
    expect(await after(cfg, "− Column")).toEqual([null, 1]);
  },
);

it("leaves a series called After alone on a chart that is no gantt", async () => {
  expect(await after(plan("clustered", ["Start", "End", "After"]), "+ Column")).toEqual([null, null, 1, 2]);
});
