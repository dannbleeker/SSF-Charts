// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A SAME SCALE ON A HOST THAT FAILS NOTHING SAYS NO DOUBT.
 *
 * On the real PowerPoint for the web, Same Scale on two charts said "Same scale applied to 2 charts (max 113)" and nothing more.
 * The fake host said "PowerPoint did not confirm the old chart was removed" over the same run, and nothing was wrong: the listing the
 * redraw queues behind its delete on a slide handle the host windows (`slides.getItem(id)`) was answered with the slide as it stood
 * when the items were READ, the new chart's shape included, while the count queued with it was taken at the delete. The two
 * disagreed, so the listing was not "proven whole". The measured host answers both at the delete and they agree
 * (docs/evidence/same-sync-listing-after-delete-2026-12-22.json). The fake now does the same, and these runs pin that: one slide
 * with two charts and two slides with one each, grouped and ungrouped listings, a chart of one shape and of many.
 */
afterEach(() => {
  faults.groupHidesChildren = false;
});

const DOUBT = /not confirm|may still|may remain|could not be|did not|not removed/i;

/**
 * The charts are put on slides THIS SESSION ADDED (the batch insert adds one per chart): those are the slides the host hands back
 * windowed, which is where the listing and the count disagreed. A deck's own first slide is not.
 */
async function sameScale(o: { oneSlide: boolean; kind: "clustered" | "stacked"; grouped: boolean }) {
  const slides = [makeSlide("s1")];
  installHost(slides);
  faults.groupHidesChildren = o.grouped;
  await bootPane();
  const mk = (i: number) => {
    const cfg = JSON.parse(JSON.stringify(sampleConfig(o.kind)));
    cfg.title = "T" + i;
    return cfg;
  };
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(o.oneSlide ? [mk(0)] : [mk(0), mk(1)]);
  $("json-insert-batch").click();
  await sleep(30);
  for (let i = 0; i < 1500 && $<HTMLButtonElement>("json-insert-batch").disabled; i++) await sleep(10);
  if (o.oneSlide) {
    // The second chart goes onto the slide the first one is on.
    const R = await import("../src/render/powerpoint");
    const cfg = mk(1);
    await R.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "slide-2",
      left: 420,
      top: 20,
    });
  }
  $("same-scale").click();
  await sleep(30);
  for (let i = 0; i < 1500 && $<HTMLButtonElement>("same-scale").disabled; i++) await sleep(10);
  return { note: $("host-note").textContent ?? "", cls: $("host-note").className, slides };
}

describe("Same Scale on a host that fails nothing", () => {
  for (const oneSlide of [true, false])
    for (const kind of ["clustered", "stacked"] as const)
      for (const grouped of [false, true])
        it(`${oneSlide ? "one slide, two charts" : "two slides"}, ${kind}, ${grouped ? "grouped" : "ungrouped"} listing: applied, no doubt`, async () => {
          const { note, cls } = await sameScale({ oneSlide, kind, grouped });
          expect(note).toMatch(/^Same scale applied to 2 charts \(max \d+\)\.?$/);
          expect(note).not.toMatch(DOUBT);
          expect(cls).not.toMatch(/status-err/);
        }, 120000);
});
