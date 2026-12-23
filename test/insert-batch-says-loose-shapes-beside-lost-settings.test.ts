// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { batchClauses } from "../src/taskpane/batch-insert";
import { faults, installHost, makeSlide, type FakeShape } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A BATCH COUNTED A CHART THAT WAS BOTH UNEDITABLE AND LOOSE AS UNEDITABLE ONLY, AND ITS ADVICE MADE DOUBLES.
 *
 * The tally was an else-if chain, so a chart PowerPoint would neither group nor tag was "not editable from the pane — insert them
 * again", and its loose shapes were said nowhere: inserting again put a second set on the next slides beside the first. The
 * chart is now counted once, as the shapes it is on the slides (the anchor too), with the charts it is about and what to delete
 * first. The same hid loose shapes behind "could not confirm" and behind an unsaved list of shapes.
 */
const F: any = faults;
afterEach(() => {
  vi.unstubAllGlobals();
  F.refuseGroups = 0;
  F.refuseTagWrites = 0;
});

const cfgOf = (title: string, values: number[]) => ({
  ...sampleConfig("clustered"),
  title,
  data: { categories: ["a", "b", "c"], series: [{ name: "S", values }] },
});

async function batch(arm: () => void) {
  const slides = [makeSlide("s1")];
  installHost(slides);
  await bootPane();
  arm();
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify([cfgOf("A", [1, 2, 3]), cfgOf("B", [4, 5, 6])]);
  $("json-insert-batch").click();
  await sleep(30);
  for (let i = 0; i < 1500 && $<HTMLButtonElement>("insert").disabled; i++) await sleep(10);
  await sleep(300);
  const shapes = slides.flatMap((s) => (s.created as FakeShape[]).filter((x) => !x.deleted && x.type !== "group"));
  return { note: $("host-note").textContent ?? "", cls: $("host-note").className, shapes: shapes.length };
}

describe("a batch of charts the host would neither group nor tag", () => {
  it("counts each chart once, as the loose shapes it is on the slides, and says what to delete first", async () => {
    const { note, cls, shapes } = await batch(() => {
      F.refuseGroups = 100000;
      F.refuseTagWrites = 100000;
    });
    expect(shapes, "precondition: shapes landed on the slides").toBeGreaterThan(10);
    expect(note).toContain(
      `Chart(s) 1, 2 went in as ${shapes} loose shapes, and PowerPoint would not save their settings`,
    );
    expect(note).toContain("Delete those shapes before inserting them again, or select them and group them by hand.");
    expect(note, "advice that leaves the first set where it is").not.toMatch(/Insert them again if you need/);
    expect(note, "counted once").not.toMatch(/2 chart\(s\) went in/);
    expect(cls).toMatch(/err/);
  }, 60000);

  it("CONTROL: settings refused and the charts grouped says what it said before", async () => {
    const { note } = await batch(() => (F.refuseTagWrites = 100000));
    expect(note).toContain(
      "2 chart(s) went in, but PowerPoint would not save their settings onto them — they are not editable from the pane. Insert them again if you need to keep editing them.",
    );
  }, 60000);

  it("CONTROL: grouping refused and the settings saved says the loose clause, as before", async () => {
    const { note } = await batch(() => (F.refuseGroups = 100000));
    expect(note).toContain(
      "2 chart(s) went in, but PowerPoint would not group all of their shapes — some sit loose beside the chart.",
    );
    expect(note).not.toMatch(/loose shapes, and/);
  }, 60000);

  it("CONTROL: nothing refused reads as it did", async () => {
    const { note } = await batch(() => undefined);
    expect(note).toBe("Inserted 2 chart(s), one per slide.");
  }, 60000);
});

describe("the clauses of a batch where charts are both", () => {
  const base = {
    landed: 3,
    uneditable: 0,
    crowded: 0,
    skipped: [],
    stranded: 0,
    rescued: 0,
    degraded: 0,
    stopped: false,
  };

  it("a plain uneditable chart and a loose one are each said once, the first with the old advice", () => {
    const said = batchClauses({ ...base, uneditable: 2, uneditableLoose: { charts: [2], shapes: 24 } }, 3).setback;
    expect(said).toContain("1 chart(s) went in, but PowerPoint would not save their settings onto them");
    expect(said).toContain("Chart(s) 2 went in as 24 loose shapes, and PowerPoint would not save their settings");
  });

  it("names the first three charts and counts the rest", () => {
    const said = batchClauses(
      { ...base, uneditable: 5, uneditableLoose: { charts: [1, 2, 3, 4, 5], shapes: 120 } },
      5,
    ).setback;
    expect(said).toContain("Chart(s) 1, 2, 3; and 2 more went in as 120 loose shapes");
    expect(said).not.toMatch(/Insert them again if you need/);
  });

  it("a chart that is loose beside unconfirmed settings is said as loose too", () => {
    const said = batchClauses({ ...base, unconfirmed: 1, loose: 1 }, 3).setback;
    expect(said).toMatch(/would not confirm their settings|would not confirm its settings/);
    expect(said).toContain("would not group all of their shapes");
  });
});
