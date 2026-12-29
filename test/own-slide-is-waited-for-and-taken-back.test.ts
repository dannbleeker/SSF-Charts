// @vitest-environment jsdom
/**
 * "Put it on a slide of its own" adds a slide and draws on it. Real PowerPoint for the web, 2026-12-23 (docs/evidence/live-2026-12-23.md,
 * section i1): the next listing of the deck did not hold the added slide yet, so the chart was drawn on the slide the user was looking
 * at, the draw timed out, and the added slide stayed in the deck, empty, with nothing said.
 *
 *   - a slide the listing does not hold yet is waited for (up to six seconds) and the chart goes on it;
 *   - a chart that still goes on another slide is said to have gone there;
 *   - a draw that fails on the added slide takes it back out when it is proved ours and empty, or says an empty slide was added.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { faults, installHost, makeShape, makeSlide, stallSyncOn, trips } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

function crowded(id: string) {
  const s = makeSlide(id);
  for (let i = 0; i < 80; i++)
    s.created.push(
      makeShape("geometricShape", "rectangle", {
        left: 40 + (i % 4) * 120,
        top: 70 + Math.floor(i / 4) * 12,
        width: 110,
        height: 10,
      }) as never,
    );
  return s;
}
const offerOpen = async () => {
  for (let i = 0; i < 300 && $("slow-offer").hidden; i++) await sleep(20);
  return !$("slow-offer").hidden;
};
const idle = async () => {
  for (let i = 0; i < 2000 && ($("insert") as HTMLButtonElement).disabled; i++) await sleep(10);
  await sleep(300);
};
const taggedOn = (s: ReturnType<typeof makeSlide>) =>
  (s.created as any[]).filter((x) => !x.deleted && x.tagStore?.get("POWERCHART_CONFIG")).length;

/**
 * Hide the slide the add made from the deck's listing for `ms` after the add's own listing saw it (`ms` of Infinity: for good).
 * The first listing that sees two slides is the add's own diff, which must see it.
 */
function listingLags(deck: unknown[], ms: number) {
  let since: number | undefined;
  Object.defineProperty(faults, "slideListOmits", {
    configurable: true,
    get() {
      if (deck.length < 2) return [];
      if (since === undefined) {
        since = Date.now();
        return [];
      }
      return Date.now() - since < ms ? [(deck[1] as { id: string }).id] : [];
    },
    set() {},
  });
}

afterEach(() => {
  vi.restoreAllMocks();
  Object.defineProperty(faults, "slideListOmits", { value: [], writable: true, configurable: true, enumerable: true });
  faults.refuseShapeAddsTimes = 0;
  faults.deletedSlidesLinger = 0;
});

async function ownSlide(deck: unknown[], arm?: () => void) {
  installHost(deck as never);
  arm?.(); // after installHost, which resets the faults
  await bootPane();
  $("insert").click();
  expect(await offerOpen()).toBe(true);
  $("slow-offer-own").click();
  await idle();
}

describe("a slide added for a chart that the deck's listing does not hold yet", () => {
  it("is waited for, and the chart goes on it", async () => {
    const deck = [crowded("s1")];
    listingLags(deck, 1500);
    await ownSlide(deck);
    expect(deck.length, "precondition: a slide was added").toBe(2);
    expect(taggedOn(deck[1] as never), "the chart is not on the slide that was added").toBe(1);
    expect(taggedOn(deck[0]), "the chart went on the crowded slide").toBe(0);
    expect($("host-note").textContent).not.toMatch(/did not show up/);
  }, 60000);

  it("is said to have been left, when it never shows up and the chart goes on the selected slide", async () => {
    const deck = [crowded("s1")];
    listingLags(deck, Infinity);
    await ownSlide(deck);
    expect(taggedOn(deck[0]), "precondition: the chart went on the selected slide").toBe(1);
    expect($("host-note").textContent).toMatch(
      /The slide added for the chart is not in the deck, so the chart went on the slide you had selected\. If the added slide is there, it is empty — delete it\./,
    );
    expect($("host-note").className).toMatch(/status-err/);
  }, 60000);
});

describe("a draw that fails on the slide added for the chart", () => {
  it("takes the empty slide back out and says so", async () => {
    const deck = [crowded("s1")];
    await ownSlide(deck, () => (faults.refuseShapeAddsTimes = 1000));
    expect(deck.length, "the added slide is still in the deck").toBe(1);
    expect($("host-note").textContent).toMatch(
      /The slide that was added for the chart was empty and has been removed\./,
    );
    expect($("host-note").className).toMatch(/status-err/);
  }, 60000);

  it("says an empty slide was added when it could not be taken out", async () => {
    const deck = [crowded("s1")];
    await ownSlide(deck, () => {
      faults.refuseShapeAddsTimes = 1000;
      faults.deletedSlidesLinger = 1000;
    });
    expect(deck.length, "precondition: the delete did not take").toBe(2);
    expect($("host-note").textContent).toMatch(
      /An empty slide was added for the chart and is still in the deck — delete it\./,
    );
    expect($("host-note").textContent).not.toMatch(/has been removed/);
  }, 60000);
});

describe("a slide that may have been added, which the listing never named", () => {
  const MAY = /An empty slide may have been added for the chart — delete it if it is in the deck\./;
  /** The added slide stays out of every listing from the add on: PowerPoint names none. */
  const neverNamed = (deck: unknown[]) =>
    Object.defineProperty(faults, "slideListOmits", {
      configurable: true,
      get: () => deck.slice(1).map((s) => (s as { id: string }).id),
      set() {},
    });

  it("is said when the draw then fails", async () => {
    const deck = [crowded("s1")];
    neverNamed(deck);
    await ownSlide(deck, () => (faults.refuseShapeAddsTimes = 1000));
    expect(deck.length, "precondition: a slide was added").toBe(2);
    expect($("host-note").textContent).toMatch(MAY);
  }, 60000);

  it("is said when Stop ends the wait for it", async () => {
    const deck = [crowded("s1")];
    neverNamed(deck);
    installHost(deck as never);
    await bootPane();
    $("insert").click();
    expect(await offerOpen()).toBe(true);
    $("slow-offer-own").click();
    await sleep(1500);
    const { requestStop } = await import("../src/render/powerpoint");
    requestStop();
    await idle();
    expect(deck.length, "precondition: a slide was added").toBe(2);
    expect($("host-note").textContent).toMatch(/Stopped/);
    expect($("host-note").textContent).toMatch(MAY);
  }, 60000);

  it("is said by a batch whose chart then fails", async () => {
    const deck = [makeSlide("s1")];
    neverNamed(deck);
    installHost(deck as never);
    await bootPane();
    faults.refuseShapeAddsTimes = 1000;
    const { batchClauses, insertChartBatch } = await import("../src/taskpane/batch-insert");
    const { sampleConfig } = await import("../src/core/samples");
    const out = await insertChartBatch([sampleConfig("clustered")]);
    expect(deck.length, "precondition: a slide was added").toBe(2);
    expect(batchClauses(out, 1).setback).toMatch(/1 skipped chart may have left an empty or half-drawn slide/);
  }, 60000);
});

describe("taking back an added slide", () => {
  async function takeBack(deck: unknown[], id: string) {
    installHost(deck as never);
    await bootPane();
    const R = await import("../src/render/powerpoint");
    return R.takeBackAddedSlide(id);
  }

  it("never deletes a slide that holds shapes", async () => {
    const deck = [crowded("s1")];
    expect(await takeBack(deck, "s1")).toBe("holds-shapes");
    expect(deck).toHaveLength(1);
  });

  it("never deletes a slide the deck does not list", async () => {
    const deck = [makeSlide("s1"), makeSlide("s2")];
    expect(await takeBack(deck, "somebody-elses")).toBe("unknown");
    expect(deck).toHaveLength(2);
  });

  it("says removed when the delete landed on a sync that never answered", async () => {
    const deck = [makeSlide("s1"), makeSlide("s2")];
    installHost(deck as never);
    await bootPane();
    const R = await import("../src/render/powerpoint");
    R._setReadbackTimeoutForTest(15);
    stallSyncOn.add(trips.syncs + 4);
    try {
      expect(await R.takeBackAddedSlide("s2")).toBe("removed");
      expect(deck).toHaveLength(1);
    } finally {
      R._setReadbackTimeoutForTest(90_000);
      stallSyncOn.clear();
    }
  });

  it("control: an empty slide it is asked about is removed", async () => {
    const deck = [makeSlide("s1"), makeSlide("s2")];
    expect(await takeBack(deck, "s2")).toBe("removed");
    expect(deck).toHaveLength(1);
  });
});
