// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

/**
 * A second Insert onto a slide that already holds a chart is waiting for YOU, not hung.
 *
 * The finder saw one sit on "Working…" for 40 seconds against the offline host. Driven
 * through the pane, neither the fake nor the product hangs: a chart's worth of shapes on
 * the slide makes the pane stop at `offerOwnSlide` (`insert-new-chart.ts`, `worthOwnSlide`), which
 * awaits a click on one of its buttons for as long as it takes — by design, a native
 * `confirm()` would freeze PowerPoint. The promise that never resolves is that one, and
 * what resolves it is a click on `#slow-offer-here`, `-own` or `-picture`.
 *
 * What WAS wrong is what the pane said meanwhile: "Working…" over a question, and
 * after 60 seconds "PowerPoint has not answered for 60s ... click Refresh there", the
 * silence watchdog counting the user's own time as the host's.
 *
 * A JOURNEY TEST MUST ANSWER THE OFFER. A script that presses Insert twice and waits for
 * the button to come back never will: the second press ends at the offer, with Insert
 * disabled and the box `#slow-offer` shown. Fake timers do not matter here; the
 * clock is only faked below for the silence, and only the interval and `Date`.
 */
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
const WAITING = "Waiting for your choice below.";

afterEach(() => vi.useRealTimers());

/** A pane on slide s1 that already holds one inserted chart. */
async function paneWithAChart() {
  const slide = makeSlide("s1");
  const ctx: any = installHost([slide], []);
  ctx.presentation.setSelectedSlides(["s1"]);
  await bootPane();
  await importConfig(config);
  $("insert").click();
  for (let i = 0; i < 100 && $("host-note").textContent !== "Done."; i++) await sleep(50);
  expect($("host-note").textContent, "the first insert did not finish").toBe("Done.");
  return slide;
}
const live = (slide: ReturnType<typeof makeSlide>) => slide.created.filter((s: any) => !s.deleted).length;

describe("a second Insert on a slide that holds a chart", () => {
  it("the first Insert onto an empty slide finishes without a question", async () => {
    const slide = await paneWithAChart();
    expect($("slow-offer").hidden).toBe(true);
    expect(live(slide)).toBeGreaterThan(0);
  });

  it("stops at the offer and says it is waiting for the answer", async () => {
    await paneWithAChart();
    $("insert").click();
    await sleep(400);
    expect($("slow-offer").hidden, "the question is not showing").toBe(false);
    expect($("host-note").textContent, "the pane says it is working over a question").toBe(WAITING);
  });

  it("does not blame PowerPoint for the minute it takes to answer", async () => {
    await paneWithAChart();
    vi.useFakeTimers({ toFake: ["setInterval", "clearInterval", "Date"] });
    $("insert").click();
    await sleep(400);
    vi.advanceTimersByTime(61_000);
    expect($("slow-offer").hidden).toBe(false);
    expect($("host-note").textContent, "the silence watchdog fired over a question").toBe(WAITING);
    expect($("status-elapsed").textContent, "the readout counts the wait as silence").not.toMatch(/silent/);
  });

  it("finishes once the offer is answered: Add here anyway", async () => {
    const slide = await paneWithAChart();
    const before = live(slide);
    $("insert").click();
    await sleep(400);
    $("slow-offer-here").click();
    for (let i = 0; i < 100 && ($("insert") as HTMLButtonElement).disabled; i++) await sleep(50);
    // It ends on the placement note ("Placed beside what is on the slide ..."), not on "Done.": the
    // chart did not fit beside the first one and was scaled.
    expect($("host-note").className, "the second insert never finished").not.toMatch(/busy/);
    expect($("host-note").textContent).toMatch(/^Placed beside what is on the slide/);
    expect(($("insert") as HTMLButtonElement).disabled, "Insert is still locked").toBe(false);
    expect($("slow-offer").hidden).toBe(true);
    expect(live(slide), "the second chart was not drawn").toBeGreaterThan(before);
  }, 30000);

  it("finishes once the offer is answered: a slide of its own", async () => {
    const slide = await paneWithAChart();
    const before = live(slide);
    $("insert").click();
    await sleep(400);
    $("slow-offer-own").click();
    for (let i = 0; i < 100 && ($("insert") as HTMLButtonElement).disabled; i++) await sleep(50);
    expect(($("insert") as HTMLButtonElement).disabled, "Insert is still locked").toBe(false);
    expect($("host-note").className, "ended busy").not.toMatch(/busy/);
    expect(live(slide), "the first slide's chart was disturbed").toBe(before);
  }, 30000);

  it("Stop while the offer is open closes it, inserts nothing and says Stopped", async () => {
    const slide = await paneWithAChart();
    const before = live(slide);
    $("insert").click();
    await sleep(400);
    expect($("slow-offer").hidden, "the question is not showing").toBe(false);
    $("status-stop").click();
    for (let i = 0; i < 100 && ($("insert") as HTMLButtonElement).disabled; i++) await sleep(50);
    expect($("slow-offer").hidden, "Stop left the offer open").toBe(true);
    expect($("host-note").textContent, "the note does not say Stopped").toMatch(/^Stopped/);
    expect($("host-note").textContent).not.toMatch(/Failed/);
    expect(($("insert") as HTMLButtonElement).disabled, "Insert is still locked").toBe(false);
    // A click on a button of the closed offer must not bring the chart back.
    $("slow-offer-here").click();
    await sleep(300);
    expect(live(slide), "the stopped insert drew a chart").toBe(before);
    expect($("host-note").textContent).toMatch(/^Stopped/);
  }, 30000);
});
