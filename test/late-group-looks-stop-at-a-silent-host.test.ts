// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { adoptLateGroups, groupLate, type LateChart, type WriteGroupTags } from "../src/render/group-late";
import { CHART_DRAW_TAG, CHART_TAG } from "../src/render/chart-tags";
import { _setBatchTimeoutForTest, _setReadbackTimeoutForTest } from "../src/render/host-timing";
import { faults, installHost, makeShape, makeSlide, stallSyncOn, trips } from "./helpers/office-host";

/**
 * A SILENT HOST COSTS ONE DEADLINE, NOT ONE PER CHART.
 *
 * The late stages looked at one chart after another, each with its own full deadline (45 s), so 6 charts on a host that answered
 * nothing waited six deadlines and 8 about six minutes. After the first look that times out, no more are asked and the rest are
 * unsure. A look the host REFUSED (it answered) does not stop the others.
 */
beforeEach(() => {
  faults.groupHidesChildren = true;
  _setBatchTimeoutForTest(25);
  _setReadbackTimeoutForTest(25);
});
afterEach(() => {
  faults.groupHidesChildren = false;
  stallSyncOn.clear();
  _setBatchTimeoutForTest(45_000);
  _setReadbackTimeoutForTest(90_000);
});

/** `n` loose charts of two shapes, each already inside a group of exactly its shapes, on one slide. */
function setup(n: number) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  const box = { left: 10, top: 10, width: 50, height: 20 };
  const charts: LateChart[] = [];
  for (let index = 0; index < n; index++) {
    const parts = [0, 1].map(() => makeShape("geometricShape", "rectangle", box));
    const group = makeShape("group", undefined, box);
    group.grouped = parts;
    slide.created.push(...parts, group);
    parts[0].tagStore.set(CHART_TAG, "{}");
    parts[0].tagStore.set(CHART_DRAW_TAG, `n-${index}`);
    charts.push({
      index,
      slideId: "s1",
      anchorId: String(parts[0].id),
      nonce: `n-${index}`,
      ids: parts.map((p) => String(p.id)),
      opts: {},
    });
  }
  return charts;
}

const landed: WriteGroupTags = async (context, group, chart) => {
  group.tags.add(CHART_TAG, "{}");
  group.load("id,left,top");
  await context.sync();
  return { tagged: true, nonce: chart.nonce };
};

describe("the late stages on a host that does not answer", () => {
  it("adoptLateGroups asks no more charts after a look that timed out, and the rest are unsure", async () => {
    const charts = setup(4);
    const before = trips.contexts;
    stallSyncOn.add(trips.syncs + 1);
    const out = await adoptLateGroups(charts, landed);
    expect(trips.contexts - before, "a chart after the silent one was asked").toBe(1);
    expect(out.found.size).toBe(0);
    expect([...out.unsure].sort()).toEqual([0, 1, 2, 3]);
  });

  it("adoptLateGroups goes on to the next chart after a look the host refused", async () => {
    const charts = setup(3);
    const before = trips.contexts;
    let asked = 0;
    const out = await adoptLateGroups(charts, async (...a) => {
      if (asked++ === 0) throw new Error("InvalidParam passed to GetItem(id) | code=5010");
      return landed(...a);
    });
    expect(trips.contexts - before, "the refused look stopped the others").toBe(3);
    expect([...out.found.keys()]).toEqual([1, 2]);
  });

  it("groupLate asks no more charts after a look that timed out", async () => {
    const charts = setup(4);
    const before = trips.contexts;
    stallSyncOn.add(trips.syncs + 1);
    await groupLate(charts, landed, () => {});
    expect(trips.contexts - before, "a chart after the silent one was asked").toBe(1);
  });
});
