// @vitest-environment jsdom
import { afterEach, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { insertSceneIntoSlide, updateChartInSlide, takeChartWentToTheSelectedSlide } from "../src/render/powerpoint";
import type { InsertOptions } from "../src/render/render-types";
import { faults, installHost, makeSlide, trips, type FakeSlide } from "./helpers/office-host";

/**
 * A chart for a named slide is drawn over many syncs, and the slide is addressed by its place in the deck. A slide added, moved or
 * deleted ahead of it in between used to send the rest of the chart onto a neighbour.
 */
afterEach(() => {
  faults.failSyncOn = 0;
  faults.listsEmptyInTheContextThatChangedTheSlide = false;
});

const live = (s: FakeSlide) => s.created.filter((x) => !x.deleted).length;

async function drawWhile(
  change: (slides: FakeSlide[]) => void,
  phase = "commit",
  nth = 2,
  more: InsertOptions = {},
  prepare = () => {},
) {
  const [s0, s1, s2] = [makeSlide("s0"), makeSlide("s1"), makeSlide("s2")];
  const slides = [s0, s1, s2];
  installHost(slides, [], s0, () => true);
  prepare();
  takeChartWentToTheSelectedSlide();
  const cfg = sampleConfig("clustered");
  let seen = 0;
  const at = await insertSceneIntoSlide(
    buildChart(cfg),
    { tagData: JSON.stringify(cfg), slideId: "s1", ...more },
    (p: string) => {
      if (p === phase && ++seen === nth) change(slides);
    },
  );
  expect(seen, "the draw never reached the change").toBeGreaterThanOrEqual(nth);
  return { s0, s1, s2, at, cfg };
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

for (const [what, phase, nth, more] of [
  ["while its shapes are drawn", "commit", 2, {}],
  ["while they are grouped", "group", 1, {}],
  ["after its one picture is drawn", "group", 1, { pictureBase64: "iVBORw0KGgo=" }],
] as const)
  it(`goes to the selected slide, and says so, when its own is deleted from the middle of the deck ${what}`, async () => {
    const { s0, s2, at } = await drawWhile((d) => void d.splice(1, 1), phase, nth, more);
    expect(live(s2)).toBe(0);
    expect(live(s0)).toBeGreaterThan(0);
    expect(at?.slideId).toBe("s0");
    expect(takeChartWentToTheSelectedSlide()).toBe("s1");
  }, 40000);

/** A loaded property keeps what it was loaded with, where the fake's slide reads its id live. */
function slidesKeepTheIdTheyWereReadWith() {
  const host = PowerPoint as unknown as {
    run: (f: (c: PowerPoint.RequestContext) => Promise<unknown>) => Promise<unknown>;
  };
  const run = host.run.bind(host);
  host.run = (f) =>
    run((context) => {
      const slides = context.presentation.slides;
      const get = slides.getItemAt.bind(slides);
      slides.getItemAt = (i) => {
        const slide = get(i);
        const id = slide.id;
        return new Proxy(slide, { get: (o, k) => (k === "id" ? id : (Reflect.get(o, k) as unknown)) });
      };
      return f(context);
    });
}

it("follows a slide the host lists under a new name, and the chart can be updated there", async () => {
  const { s0, s1, s2, at, cfg } = await drawWhile(
    (d) => void ((d[1] as { id: string }).id = "s1-renamed"),
    "commit",
    2,
    {},
    slidesKeepTheIdTheyWereReadWith,
  );
  expect([live(s0), live(s2)]).toEqual([0, 0]);
  expect(s1.created.filter((x) => x.type === "group" && !x.deleted)).toHaveLength(1);
  expect(at?.slideId).toBe("s1-renamed");
  const next = { ...cfg, title: "Next" };
  expect(await updateChartInSlide(buildChart(next), at!, { tagData: JSON.stringify(next) })).not.toBeNull();
}, 40000);

it("groups the chart late on a slide renamed when its shapes were drawn", async () => {
  const { s1, at } = await drawWhile(
    (d) => void ((d[1] as { id: string }).id = "s1-renamed"),
    "group",
    1,
    {},
    () => {
      slidesKeepTheIdTheyWereReadWith();
      faults.listsEmptyInTheContextThatChangedTheSlide = true;
    },
  );
  expect(at?.slideId).toBe("s1-renamed");
  expect(s1.created.filter((x) => x.type === "group" && !x.deleted)).toHaveLength(1);
}, 40000);

it("is grouped late on the slide the host renamed after the grouping sync", async () => {
  for (let nth = 1; nth <= 14; nth++) {
    let done = trips.syncs;
    const { s1, at } = await drawWhile(
      (d) => {
        const from = trips.syncs + nth;
        done = trips.syncs;
        Object.defineProperty(trips, "syncs", {
          configurable: true,
          enumerable: true,
          get: () => done,
          set: (n: number) => {
            done = n;
            if (n >= from) (d[1] as { id: string }).id = "s1-renamed";
          },
        });
      },
      "group",
      1,
      {},
      () => {
        slidesKeepTheIdTheyWereReadWith();
        faults.listsEmptyInTheContextThatChangedTheSlide = true;
      },
    );
    Object.defineProperty(trips, "syncs", { configurable: true, enumerable: true, writable: true, value: done });
    expect(at?.looseShapes, `renamed at sync ${nth}`).toBeUndefined();
    expect(s1.created.filter((x) => x.type === "group" && !x.deleted)).toHaveLength(1);
  }
}, 40000);

for (const phase of ["commit", "group"])
  it(`takes a listing the host refuses for no answer, and draws the chart (${phase})`, async () => {
    // The sync that asks: the second after a batch is announced, and the first and the third after the drawing.
    for (const nth of phase === "commit" ? [2] : [1, 3]) {
      const { s1, at } = await drawWhile(() => void (faults.failSyncOn = trips.syncs + nth), phase, 1);
      expect(
        s1.created.filter((x) => x.type === "group" && !x.deleted),
        `sync ${nth}`,
      ).toHaveLength(1);
      expect([at?.looseShapes, at?.lost]).toEqual([undefined, undefined]);
    }
  }, 40000);
