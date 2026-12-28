// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * Explode replaces a picture. A host that ignores the delete leaves the picture under the new shapes, and when the listing
 * read behind that delete cannot be believed nobody knows whether it did. Explode's note named five of the fields an update
 * answers with and dropped `oldUnconfirmed`, so it printed "Exploded to native shapes" in green over a picture that may still
 * be on the slide.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseShapeDelete = false;
  faults.slideReadsEmpty = null;
});

async function explodeAPicture(o: { ignored: boolean; emptyListing: boolean }) {
  const slides = [makeSlide("s1")];
  const ctx = installHost(slides, [], slides[0]) as { presentation: { setSelectedSlides(ids: string[]): void } };
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("heatmap")));
  cfg.title = "A";
  cfg.render = "image";
  const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
  const target = (await R.insertSceneIntoSlide(buildChart(cfg), {
    tagData: JSON.stringify(cfg),
    slideId: "s1",
    left: 20,
    top: 20,
    pictureBase64: PNG,
  })) as { shapeId: string };
  const sl = slides[0];
  const { createGuard } = await import("../src/taskpane/action-guard");
  const guard = createGuard(document.createElement("button"));
  const picture = sl.created.find((s) => s.id === target.shapeId)!;
  faults.refuseShapeDelete = o.ignored;
  faults.slideReadsEmpty = o.emptyListing ? "now" : null;
  const EX = await import("../src/taskpane/explode");
  ctx.presentation.setSelectedSlides(["s1"]);
  (sl as unknown as { setSelectedShapes(ids: string[]): void }).setSelectedShapes([target.shapeId]);
  await guard(EX.doExplode, EX.paneAtPress)();
  await sleep(30);
  return { text: $("host-note").textContent ?? "", cls: $("host-note").className, pictureStays: !picture.deleted };
}

describe("Explode of a picture chart through the pane", () => {
  it("a delete nobody could verify is not a clean success", async () => {
    const r = await explodeAPicture({ ignored: true, emptyListing: true });
    expect(r.pictureStays, "precondition: the host ignored the delete").toBe(true);
    expect(r.text).toMatch(/^Exploded to native shapes/);
    expect(r.text).toMatch(/did not confirm the old picture was removed, so it may still be on the slide/);
    expect(r.cls, "in the error colour, not green").toMatch(/err/);
    expect(r.text, "no claim about other shapes of a one-shape picture").not.toMatch(/other (\d+ )?shapes?/);
  }, 60000);

  it("control: a whole listing and an ignored delete says the picture could not be removed", async () => {
    const r = await explodeAPicture({ ignored: true, emptyListing: false });
    expect(r.text).toMatch(/old picture could not be removed/);
    expect(r.text).not.toMatch(/did not confirm/);
  }, 60000);

  it("control: no fault is a clean success", async () => {
    const r = await explodeAPicture({ ignored: false, emptyListing: false });
    expect(r.text).toBe("Exploded to native shapes — press Update chart to change them on the slide.");
    expect(r.cls).not.toMatch(/err/);
  }, 60000);
});
