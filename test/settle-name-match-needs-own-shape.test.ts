// @vitest-environment jsdom
/**
 * A chart the settle finds BY NAME may take the config only if this draw created it. A table is also a
 * group named `PowerChart` with no config tag; under a refused id and a short slide read the name search
 * found it and the Insert wrote the mekko's config onto the table.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { buildTableScene } from "../src/core/elements";
import { sampleConfig } from "../src/core/samples";
import { mayTakeConfig } from "../src/render/settle";
import { faults, hostSlideSize, installHost, makeSlide, type FakeShape } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());
const live = (s: FakeShape) => !s.deleted;

describe("mayTakeConfig for a caller that holds its chart's id", () => {
  it("refuses any name match: the shape it holds is not the one that was found", () => {
    expect(mayTakeConfig({ foundById: false, hasConfig: false, idHeld: true })).toBe(false);
  });
  it("is unchanged for a caller with no id, and an id match is always ours", () => {
    expect(mayTakeConfig({ foundById: false, hasConfig: false, frameMatches: true })).toBe(true);
    expect(mayTakeConfig({ foundById: false, hasConfig: undefined })).toBe(false);
    expect(mayTakeConfig({ foundById: true, idHeld: true })).toBe(true);
  });
});

describe("an Insert whose settle can only search by name", () => {
  it("does not stamp its config onto a table element already on the slide", async () => {
    const R = await import("../src/render/powerpoint");
    const slides = [makeSlide("s1")];
    installHost(slides, [], slides[0]);
    faults.groupHidesChildren = true;
    hostSlideSize.cx = 12192000;
    hostSlideSize.cy = 6858000;
    R._resetSlideSizeCache();
    const table = buildTableScene(
      [
        ["A", "B"],
        ["1", "2"],
        ["3", "4"],
      ],
      400,
    );
    await R.insertSceneIntoSlide(table, { left: 178, top: 238, slideId: "s1" });
    const tableGroup = slides[0].created.find((s) => live(s) && s.type === "group")!;
    expect(tableGroup, "precondition: the element is a group").toBeTruthy();
    const before = [...tableGroup.tagStore.keys()];
    const cfg: any = JSON.parse(JSON.stringify(sampleConfig("mekko")));
    cfg.title = "MEKKO";
    cfg.width = 412;
    cfg.height = 300;
    faults.readsMissing = 2;
    faults.tagsUndefinedOn = 2;
    await R.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      left: 20,
      top: 20,
      slideId: "s1",
    }).catch(() => null);
    expect([...tableGroup.tagStore.keys()], "the table element was stamped with the mekko's config").toEqual(before);
  });
});
