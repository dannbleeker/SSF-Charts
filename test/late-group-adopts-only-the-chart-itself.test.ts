// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { adoptLateGroups, type LateChart, type WriteGroupTags } from "../src/render/group-late";
import { CHART_DRAW_TAG, CHART_OWNER_TAG, CHART_TAG } from "../src/render/chart-tags";
import { faults, installHost, makeShape, makeSlide, type FakeShape } from "./helpers/office-host";

/**
 * A GROUP FOUND ON THE SLIDE IS THE CHART ONLY WHEN IT HOLDS THE CHART'S SHAPES AND NO OTHER, AND IT IS NEVER TAKEN APART.
 *
 * `adoptLateGroups` tags the group a grouping sync that nobody answered may have made. It took any one group that held every shape
 * of the chart, so a person who grouped the loose chart with a caption by hand had that group tagged as the chart (the next Update
 * deletes the caption), and when the config write did not land the adoption ungrouped the person's own group.
 */
beforeEach(() => {
  faults.groupHidesChildren = true;
});
afterEach(() => {
  faults.groupHidesChildren = false;
});

const nonce = "n-1";

/** A slide with a loose chart of three shapes grouped by hand, with `extra` shapes in the same group. */
function setup(extra: number) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  const box = { left: 10, top: 10, width: 50, height: 20 };
  const parts = [0, 1, 2].map(() => makeShape("geometricShape", "rectangle", box));
  const others = Array.from({ length: extra }, () => makeShape("textBox", undefined, box));
  const group = makeShape("group", undefined, box);
  group.grouped = [...parts, ...others];
  slide.created.push(...parts, ...others, group);
  parts[0].tagStore.set(CHART_TAG, "{}");
  parts[0].tagStore.set(CHART_DRAW_TAG, nonce);
  for (const p of parts.slice(1)) p.tagStore.set(CHART_OWNER_TAG, `${parts[0].id}:${nonce}`);
  const chart: LateChart = {
    index: 0,
    slideId: "s1",
    anchorId: String(parts[0].id),
    nonce,
    ids: parts.map((p) => String(p.id)),
    opts: {},
  };
  return { slide, parts, group, chart };
}

/** A writer that says the config landed on the group, as the ordinary one does. */
const landed: WriteGroupTags = async (context, group) => {
  group.tags.add(CHART_TAG, "{}");
  group.load("id,left,top");
  await context.sync();
  return { tagged: true, nonce };
};
const refused: WriteGroupTags = async () => ({ tagged: false });

const live = (s: FakeShape[]) => s.filter((x) => !x.deleted);

describe("the late adoption of a group on the slide", () => {
  it("leaves a group that holds the chart and a caption of the person's own", async () => {
    const { slide, parts, group, chart } = setup(1);
    let wrote = 0;
    const out = await adoptLateGroups([chart], async (...a) => {
      wrote++;
      return landed(...a);
    });
    expect(wrote, "the chart's tags were written on a group that is more than the chart").toBe(0);
    expect(out.found.size).toBe(0);
    expect(group.tagStore.get(CHART_TAG)).toBeUndefined();
    expect(parts[0].tagStore.get(CHART_TAG), "the anchor lost its config").toBe("{}");
    expect(live(slide.created)).toContain(group);
    expect((group.grouped as unknown[]).length).toBe(4);
  });

  it("never takes a group apart when the config does not land, and says the chart is unsure", async () => {
    const { slide, parts, group, chart } = setup(0);
    const out = await adoptLateGroups([chart], refused);
    expect(out.found.size).toBe(0);
    expect([...out.unsure], "nothing says the chart may not be editable").toEqual([0]);
    expect(live(slide.created), "the group was taken apart").toContain(group);
    expect(group.grouped as unknown[]).toHaveLength(3);
    expect(parts[0].tagStore.get(CHART_TAG), "the anchor's config was dropped").toBe("{}");
    expect(parts[0].tagStore.get(CHART_DRAW_TAG)).toBe(nonce);
    expect(parts[1].tagStore.get(CHART_OWNER_TAG)).toBeTruthy();
  });

  it("tags a group of exactly the chart's shapes, which a person may have made by hand, and keeps it", async () => {
    const { slide, parts, group, chart } = setup(0);
    const out = await adoptLateGroups([chart], landed);
    expect(out.found.get(0)?.target.id).toBe(group.id);
    expect(out.unsure.size).toBe(0);
    expect(group.tagStore.get(CHART_TAG)).toBe("{}");
    expect(parts[0].tagStore.get(CHART_TAG), "the old config stayed on the anchor").toBeUndefined();
    expect(live(slide.created)).toContain(group);
    expect(group.grouped as unknown[]).toHaveLength(3);
  });
});
