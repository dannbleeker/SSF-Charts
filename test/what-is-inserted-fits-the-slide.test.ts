// @vitest-environment jsdom
import { expect, it } from "vitest";
import { placeChart } from "../src/core/placement";
import { buildAgendaScene } from "../src/core/agenda";
import { hostSlideSize, installHost, makeShape, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

const ORIGIN = { left: 60, top: 90 };

/** Three times as wide as tall, it would be under the least height of a chart there, and was put in at full size, 555 points past the edge. */
it("a chart much wider than tall is scaled onto a portrait slide", () => {
  const slide = { width: 405, height: 720 };
  const at = placeChart([], { width: 900, height: 300 }, ORIGIN, ORIGIN, slide);
  expect(at.left + at.width).toBeLessThanOrEqual(slide.width - 18);
  expect(at).toMatchObject({ shrunk: true, moved: "none" });
  expect(at.width / at.height).toBeCloseTo(3, 1);
  // Over what is there where the slide is full, and still on it.
  const full = [{ left: 0, top: 0, width: 405, height: 720 }];
  const over = placeChart(full, { width: 480, height: 300 }, ORIGIN, { left: 74, top: 104 }, slide);
  expect(over).toMatchObject({ left: 74, top: 104, moved: "cascade", shrunk: true });
  expect(over.left + over.width).toBeLessThanOrEqual(slide.width - 18);
});

it("says that a step's name is cut short on a narrow slide", async () => {
  const slide = makeSlide("s1");
  const ctx = installHost([slide], []) as any;
  ctx.presentation.setSelectedSlides(["s1"]);
  Object.assign(hostSlideSize, { cx: 405 * 12700, cy: 720 * 12700 });
  await bootPane();
  const box = $("flow-steps") as HTMLInputElement;
  box.value = "Legal review, Quality assurance, Procurement, Onboarding, Go live, Handover";
  box.dispatchEvent(new Event("input"));
  $("flow-insert").click();
  const note = document.getElementById("host-note")!;
  for (let i = 0; i < 40 && !/cut short|Done/.test(note.textContent ?? ""); i++) await sleep(250);
  expect(note.textContent).toBe("1 step's name is cut short. Shorten it, or use fewer steps.");
  expect(note.className).toContain("err");
}, 30000);

it.each([
  [720, 540],
  [405, 720],
  [960, 540],
])(
  "an agenda slide stays inside a slide of %i x %i",
  async (width, height) => {
    const slides = [makeSlide("s1")];
    installHost(slides, []);
    Object.assign(hostSlideSize, { cx: width * 12700, cy: height * 12700 });
    await bootPane();
    const box = $("agenda-chapters") as HTMLTextAreaElement;
    box.value = "Results\nMarket\nPlan";
    box.dispatchEvent(new Event("input"));
    $("agenda-insert").click();
    const note = document.getElementById("host-note")!;
    for (let i = 0; i < 40 && !/Done|missing|could not/i.test(note.textContent ?? ""); i++) await sleep(250);
    expect(note.textContent).toBe("Done.");
    const drawn = slides.slice(1).flatMap((s) => s.created.filter((x: any) => !x.deleted)) as any[];
    expect(drawn.length).toBeGreaterThan(9);
    expect(Math.max(...drawn.map((x) => x.left + x.width))).toBeLessThanOrEqual(width);
    expect(Math.max(...drawn.map((x) => x.top + x.height))).toBeLessThanOrEqual(height);
  },
  30000,
);

/** Over a full slide only a chart that had to be scaled said so; one of the usual size went in under "Done.". */
it.each([
  [480, 300, "No free room on the slide, so the chart was placed over what is there. Drag it where you want it."],
  [900, 500, "Scaled to stay on the slide, and placed over what is there — drag or resize it as you like."],
])(
  "a chart of %i x %i on a full slide is said to stand over what is there",
  async (width, height, said) => {
    const slide = makeSlide("s1");
    slide.created.push(makeShape("GeometricShape", "Rectangle", { left: 0, top: 0, width: 960, height: 540 }));
    const ctx = installHost([slide], []) as any;
    ctx.presentation.setSelectedSlides(["s1"]);
    await bootPane();
    const data = { categories: ["A", "B"], series: [{ name: "S", values: [3, 4] }] };
    await importConfig({ kind: "stacked", width, height, data });
    $("insert").click();
    const note = document.getElementById("host-note")!;
    for (let i = 0; i < 60 && !/Done|over what/.test(note.textContent ?? ""); i++) await sleep(100);
    expect(note.textContent).toBe(said);
  },
  30000,
);

it("a tall table pulled up onto a shape says so", () => {
  const title = { left: 0, top: 0, width: 960, height: 150 };
  const at = placeChart(
    [title],
    { width: 480, height: 424 },
    ORIGIN,
    { left: 120, top: 160 },
    { width: 960, height: 540 },
    { fullSize: true },
  );
  expect(at).toMatchObject({ top: 98, moved: "cascade" });
});

it("an agenda's list stands under the title's rule on a very low slide too", () => {
  for (const [width, height] of [
    [288, 216],
    [960, 540],
  ]) {
    const { nodes } = buildAgendaScene(["Results", "Market"], { width, height, highlight: 0 });
    const rule = nodes.find((n) => n.name === "agenda-rule") as any;
    const bar = nodes.find((n) => n.name === "agenda-hl-0") as any;
    expect(bar.y).toBeGreaterThan(rule.y1);
  }
});
