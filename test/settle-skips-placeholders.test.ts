// @vitest-environment jsdom
/**
 * The settle's collection read must not address a date or footer placeholder.
 *
 * On PowerPoint for the web a tag read addressed to one rejects the whole sync (`isPlaceholderShape`). The look for an
 * UNGROUPED chart's anchor queues a tag read on every shape not named `PowerChart`, and the read loaded only `items/id,items/name`, so it
 * could not tell a placeholder from a bar: one date placeholder on the slide (Header & Footer "Apply to All" puts one on every
 * slide) failed the sync, the settle caught it, and the chart that carried its config was reported "no longer editable".
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { settleUntaggedCharts } from "../src/render/settle";
import { installHost, makeDatePlaceholder, makeShape, makeSlide } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

const TAG = "POWERCHART_CONFIG";
const FRAME = { left: 100, top: 80, width: 400, height: 300 };
const OWN = JSON.stringify({ kind: "clustered", title: "new" });

function anchor() {
  const s = makeShape("rect", undefined, { ...FRAME, width: 120, height: 20 });
  s.tagStore.set(TAG, OWN);
  return s;
}

describe("settle on a slide that carries a date placeholder", () => {
  it("settles an ungrouped anchor that already carries its own config", async () => {
    const slide = makeSlide("s1");
    slide.created.push(anchor(), makeDatePlaceholder());
    installHost([slide], [], slide);
    const settled = await settleUntaggedCharts([{ key: "k", slideId: "s1", tagData: OWN, box: FRAME }]);
    expect(settled.has("k")).toBe(true);
  });

  it("settles it with the placeholder first in z-order and several charts pending", async () => {
    const slide = makeSlide("s1");
    slide.created.push(makeDatePlaceholder(), anchor(), makeDatePlaceholder());
    installHost([slide], [], slide);
    const settled = await settleUntaggedCharts([
      { key: "a", slideId: "s1", tagData: OWN, box: FRAME },
      {
        key: "b",
        slideId: "s1",
        tagData: JSON.stringify({ other: 1 }),
        box: { left: 600, top: 400, width: 100, height: 100 },
      },
    ]);
    expect(settled.has("a")).toBe(true);
    expect(settled.has("b")).toBe(false);
  });
});
