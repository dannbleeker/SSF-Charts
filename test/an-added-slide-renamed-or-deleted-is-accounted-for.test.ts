// @vitest-environment jsdom
/**
 * The slide added for a chart can be renamed by the host or deleted by a person while the chart is drawn. A draw that then fails or is
 * stopped still owes that slide an answer: taken back when it is empty, named when it holds shapes, and when it is gone the note says
 * that what was drawn is on the slide the user had selected.
 */
import { afterEach, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { insertSceneIntoSlide, takeBackAddedSlide, takePictureRefused } from "../src/render/powerpoint";
import { _setBatchTimeoutForTest } from "../src/render/host-timing";
import { faults, installHost, makeShape, makeSlide, trips, type FakeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

const live = (s: FakeSlide) => s.created.filter((x) => !x.deleted).length;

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

afterEach(() => {
  faults.refuseShapeAddsTimes = 0;
  faults.failSyncOn = 0;
});

/** Insert on a slide of its own, with `onSending` called at each "sending to PowerPoint" note, and the note it ends with. */
async function insertOnItsOwnSlide(onSending: (deck: FakeSlide[], nth: number) => void) {
  const deck = [crowded("s1")];
  installHost(deck);
  await bootPane();
  let nth = 0;
  let last = "";
  const watch = new MutationObserver(() => {
    const said = $("host-note").textContent ?? "";
    if (said === last || !/sending to PowerPoint/.test(said)) return;
    last = said;
    onSending(deck, ++nth);
  });
  watch.observe($("host-note"), { childList: true, characterData: true, subtree: true });
  $("insert").click();
  for (let i = 0; i < 300 && $("slow-offer").hidden; i++) await sleep(20);
  $("slow-offer-own").click();
  for (let i = 0; i < 2000 && ($("insert") as HTMLButtonElement).disabled; i++) await sleep(10);
  await sleep(300);
  watch.disconnect();
  expect(nth, "the draw never sent anything").toBeGreaterThan(0);
  return { deck, said: $("host-note").textContent ?? "" };
}

describe("the slide added for a chart", () => {
  it("is taken back out when the draw fails after the host renamed it", async () => {
    const { deck, said } = await insertOnItsOwnSlide((d, nth) => {
      if (nth > 1) return;
      (d[1] as { id: string }).id = "renamed";
      faults.refuseShapeAddsTimes = 1000;
    });
    expect(deck.map((s) => s.id)).toEqual(["s1"]);
    expect(said).toContain("The slide that was added for the chart was empty and has been removed.");
  }, 60000);

  it("is named with the shapes it holds when the draw is stopped after a rename", async () => {
    const { deck, said } = await insertOnItsOwnSlide((d, nth) => {
      if (nth > 1) return;
      (d[1] as { id: string }).id = "renamed";
      $("status-stop").click();
    });
    expect(deck).toHaveLength(2);
    expect(said).toContain("is still in the deck and holds some of its shapes");
  }, 60000);

  it("is said to be gone, and where the chart's shapes are, when it was deleted and the draw then stopped", async () => {
    const { deck, said } = await insertOnItsOwnSlide((d, nth) => {
      if (nth === 1) d.splice(1, 1);
      else if (nth === 2) $("status-stop").click();
    });
    expect(live(deck[0]), "nothing was drawn on the selected slide").toBeGreaterThan(80);
    expect(said).toContain("anything drawn is on the slide you had selected");
    expect(said).not.toContain("check the deck");
  }, 60000);
});

it("a picture that went on the selected slide in the end is not said to be refused", async () => {
  const deck = [makeSlide("s0"), makeSlide("s1")];
  installHost(deck, [], deck[0], () => true);
  const cfg = sampleConfig("clustered");
  const at = await insertSceneIntoSlide(
    buildChart(cfg),
    { tagData: JSON.stringify(cfg), slideId: "s1", pictureBase64: "iVBORw0KGgo=" },
    (phase) => {
      if (phase !== "commit" || deck.length < 2) return;
      deck.pop();
      faults.failSyncOn = trips.syncs + 1;
    },
  );
  expect(at?.slideId).toBe("s0");
  expect(takePictureRefused()).toBe(false);
}, 40000);

it("is taken back out when the host renamed it and then stopped answering", async () => {
  const deck = [makeSlide("s0"), makeSlide("s1")];
  installHost(deck, [], deck[0]);
  const cfg = sampleConfig("clustered");
  let commits = 0;
  try {
    const drawn = insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1" }, (phase) => {
      if (phase !== "commit" || ++commits !== 2) return;
      (deck[1] as { id: string }).id = "renamed";
      _setBatchTimeoutForTest(25);
      faults.stallNextDrawBatch = true;
    });
    await expect(drawn).rejects.toThrow("No shape from the failed draw remains");
    expect(await takeBackAddedSlide("s1")).toBe("removed");
    expect(deck.map((s) => s.id)).toEqual(["s0"]);
  } finally {
    _setBatchTimeoutForTest(45_000);
    faults.stallNextDrawBatch = false;
  }
}, 40000);
