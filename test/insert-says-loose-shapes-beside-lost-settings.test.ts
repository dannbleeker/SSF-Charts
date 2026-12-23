// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { CHART_PARTS_TAG } from "../src/render/chart-tags";
import { faults, installHost, makeSlide, type FakeShape } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

/**
 * AN INSERT TOLD THE FIRST FACT THAT MATCHED, AND THE ONE IT HID WAS THE ONE THE USER HAD TO ACT ON.
 *
 * PowerPoint would not group the chart and would not save its settings. The chart is then 24 loose shapes on the slide, and
 * the note said only that the pane cannot re-open it and to insert it again: which leaves the 24 where they are and adds 24
 * more. The same first-match rule hid the loose shapes behind "settings not confirmed" and behind "the list of its shapes was
 * not saved", and hid a rasterizer's "will be missing" behind every one of them. Each is said now, in one short note.
 */
const hoisted = vi.hoisted(() => ({ warn: undefined as string | undefined }));
vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...((await orig()) as object),
  chartPicture: async (...a: unknown[]) =>
    hoisted.warn
      ? { warn: hoisted.warn }
      : ((await orig()) as { chartPicture: (...x: unknown[]) => Promise<object> }).chartPicture(...a),
}));

const F: any = faults;
afterEach(() => {
  vi.unstubAllGlobals();
  hoisted.warn = undefined;
  F.refuseGroups = 0;
  F.refuseTagWrites = 0;
  F.refuseIdLeftTopLoads = 0;
  F.tagsUndefinedOn = 0;
  F.refuseTagNames = [];
});

const config = {
  kind: "stacked",
  width: 480,
  height: 300,
  title: "A",
  data: {
    categories: ["A", "B", "C", "D"],
    series: [
      { name: "S1", values: [3, 4, 5, 6] },
      { name: "S2", values: [1, 2, 3, 4] },
    ],
  },
};
const WARN = "Couldn't rasterize the chart — inserted native shapes instead.";
const CANNOT_REOPEN =
  "The chart is on the slide, but PowerPoint would not save its settings onto it — the pane cannot re-open this one. Insert it again if you need to keep editing it.";

/** Insert the chart with `arm` applied after the pane is up; the note, its class, and the shapes now on the slide. */
async function insertWith(arm: () => void) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  await bootPane();
  await importConfig(config);
  arm();
  $("insert").click();
  await sleep(30);
  for (let i = 0; i < 600 && $<HTMLButtonElement>("insert").disabled; i++) await sleep(10);
  await sleep(300);
  const live = slide.created.filter((s: FakeShape) => !s.deleted);
  return { note: $("host-note").textContent ?? "", cls: $("host-note").className, live: live.length, slide };
}

const noGroups = () => (F.refuseGroups = 100000);

describe("a chart no group holds and whose settings were refused", () => {
  for (const writes of [3, 100000])
    it(`says it is ${"N"} loose shapes, that the pane cannot re-open it, and to delete them or group them by hand (${writes} tag writes refused)`, async () => {
      const { note, cls, live } = await insertWith(() => {
        noGroups();
        F.refuseTagWrites = writes;
      });
      expect(note).toContain(`The chart is on the slide as ${live} loose shapes`);
      expect(note).toMatch(/the pane cannot re-open it/);
      expect(note).toMatch(/Delete them and insert it again, or select them and group them by hand\.$/);
      expect(cls).toMatch(/err/);
    }, 30000);

  it("the same with no id read back: untagged is the same note", async () => {
    const { note, live } = await insertWith(() => {
      noGroups();
      F.refuseIdLeftTopLoads = 1;
      F.tagsUndefinedOn = 1;
    });
    expect(note).toContain(`The chart is on the slide as ${live} loose shapes`);
    expect(note).toMatch(/group them by hand\.$/);
  }, 30000);

  it("CONTROL: grouping refused and the settings saved says the loose shapes only, as before", async () => {
    const { note, live } = await insertWith(noGroups);
    expect(note).toBe(
      `${live - 1} shapes could not be grouped with the chart and sit loose beside it — move or delete them with the chart.`,
    );
  }, 30000);

  it("CONTROL: settings refused and the chart grouped says what it said before", async () => {
    const { note } = await insertWith(() => (F.refuseTagWrites = 100000));
    expect(note).toBe(CANNOT_REOPEN);
  }, 30000);

  it("CONTROL: nothing refused is Done.", async () => {
    const { note } = await insertWith(() => undefined);
    expect(note).toBe("Done.");
  }, 30000);
});

describe("loose shapes beside settings that could not be confirmed, or a list of shapes that was not saved", () => {
  it("settings not confirmed: says the chart could not be confirmed and that at least the others sit loose", async () => {
    const { note, live } = await insertWith(() => {
      noGroups();
      F.refuseIdLeftTopLoads = 1;
      F.tagsUndefinedOn = 2;
    });
    expect(note).toMatch(/^The chart is on the slide, but PowerPoint would not confirm its settings were saved/);
    expect(note).toContain(
      `At least ${live - 1} shapes could not be grouped with the chart and sit loose beside it — move or delete them with the chart.`,
    );
  }, 30000);

  it("CONTROL: settings not confirmed and the chart grouped says what it said before", async () => {
    const { note } = await insertWith(() => {
      F.refuseIdLeftTopLoads = 1;
      F.tagsUndefinedOn = 2;
    });
    expect(note).toBe(
      "The chart is on the slide, but PowerPoint would not confirm its settings were saved — if the pane can't reopen it, Undo (Ctrl+Z) and insert again.",
    );
  }, 30000);

  it("list of shapes not saved: says so and then that the others sit loose", async () => {
    const { note, live } = await insertWith(() => {
      noGroups();
      F.refuseTagNames = [CHART_PARTS_TAG];
    });
    expect(note).toMatch(/^The chart is on the slide, but PowerPoint would not save the list of its shapes/);
    expect(note).toMatch(/or insert it again\. /);
    expect(note).toMatch(new RegExp(`${live - 1} shapes could not be grouped with the chart and sit loose beside it`));
  }, 30000);
});

describe("a rasterizer's warning beside the other setbacks", () => {
  it("is said after the loose shapes, not instead of them", async () => {
    hoisted.warn = WARN;
    const { note, live } = await insertWith(noGroups);
    expect(note).toBe(
      `${live - 1} shapes could not be grouped with the chart and sit loose beside it — move or delete them with the chart. ${WARN}`,
    );
  }, 30000);

  it("is said after a chart whose settings were refused", async () => {
    hoisted.warn = WARN;
    const { note } = await insertWith(() => (F.refuseTagWrites = 100000));
    expect(note).toBe(`${CANNOT_REOPEN} ${WARN}`);
  }, 30000);

  it("CONTROL: alone it is said alone, in red", async () => {
    hoisted.warn = WARN;
    const { note, cls } = await insertWith(() => undefined);
    expect(note).toBe(WARN);
    expect(cls).toMatch(/err/);
  }, 30000);
});
