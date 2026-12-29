// @vitest-environment jsdom
import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { insertSceneIntoSlide, takeChartWentToTheSelectedSlide } from "../src/render/powerpoint";
import { installHost, makeSlide, type FakeSlide } from "./helpers/office-host";

/**
 * A chart for a named slide is drawn over many syncs, and the slide is addressed by its place in the deck. A slide added, moved or
 * deleted ahead of it in between used to send the rest of the chart onto a neighbour.
 */
const live = (s: FakeSlide) => s.created.filter((x) => !x.deleted).length;

async function drawWhile(change: (slides: FakeSlide[]) => void, phase = "commit", nth = 2) {
  const [s0, s1, s2] = [makeSlide("s0"), makeSlide("s1"), makeSlide("s2")];
  const slides = [s0, s1, s2];
  installHost(slides, [], s0, () => true);
  takeChartWentToTheSelectedSlide();
  const cfg = sampleConfig("clustered");
  let seen = 0;
  const at = await insertSceneIntoSlide(
    buildChart(cfg),
    { tagData: JSON.stringify(cfg), slideId: "s1" },
    (p: string) => {
      if (p === phase && ++seen === nth) change(slides);
    },
  );
  expect(seen, "the draw never reached the change").toBeGreaterThanOrEqual(nth);
  return { s0, s1, s2, at };
}

const changes: [string, (slides: FakeSlide[]) => void][] = [
  ["added ahead of it", (d) => void d.unshift(makeSlide("new"))],
  ["deleted ahead of it", (d) => void d.shift()],
  ["moved to the end", (d) => void d.push(...d.splice(1, 1))],
  ["added behind it", (d) => void d.push(makeSlide("new"))],
];
for (const [phase, nth] of [
  ["commit", 2],
  ["group", 1],
] as const)
  for (const [name, change] of changes)
    it(`draws the whole chart on its slide when a slide is ${name} (${phase})`, async () => {
      const { s0, s1, s2, at } = await drawWhile(change, phase, nth);
      expect([live(s0), live(s2)]).toEqual([0, 0]);
      expect(s1.created.filter((x) => x.type === "group" && !x.deleted)).toHaveLength(1);
      expect(at?.slideId).toBe("s1");
      expect([at?.looseShapes, at?.missingShapes, at?.lost]).toEqual([undefined, undefined, undefined]);
    }, 40000);

it("goes to the selected slide, and says so, when its own is deleted from the middle of the deck", async () => {
  const { s0, s2, at } = await drawWhile((d) => void d.splice(1, 1));
  expect(live(s2)).toBe(0);
  expect(s0.created.filter((x) => x.type === "group" && !x.deleted)).toHaveLength(1);
  expect(at?.slideId).toBe("s0");
  expect(takeChartWentToTheSelectedSlide()).toBe("s1");
}, 40000);

it("follows a slide the host lists under a new name", async () => {
  const { s0, s1, s2 } = await drawWhile((d) => void ((d[1] as { id: string }).id = "s1-renamed"));
  expect([live(s0), live(s2)]).toEqual([0, 0]);
  expect(s1.created.filter((x) => x.type === "group" && !x.deleted)).toHaveLength(1);
}, 40000);
