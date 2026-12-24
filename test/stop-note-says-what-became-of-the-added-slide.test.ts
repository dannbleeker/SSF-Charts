// @vitest-environment jsdom
/**
 * A Stop prints `stopNote`, which never read the thrown error's message, so what the Insert did with the slide it had added for the
 * chart ("holds some of its shapes — delete it") was in a message nobody saw. The pane's note carries it for the batch and the
 * single insert.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { faults, installHost, makeShape, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

const hold = vi.hoisted(() => ({ deck: [] as { id: string; created: unknown[] }[], leaveShape: false }));

vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  const { asStopped } = await import("../src/render/run-stop");
  return {
    ...real,
    insertSceneIntoSlide: async (_scene: unknown, opts: { slideId?: string } = {}) => {
      // A draw cut short after a shape of the chart had landed on the slide that was added for it.
      if (hold.leaveShape && opts.slideId)
        hold.deck
          .find((s) => s.id === opts.slideId)
          ?.created.push(makeShape("geometricShape", "rectangle", { left: 1, top: 1, width: 5, height: 5 }));
      real.requestStop();
      throw asStopped(new Error("Stopped."));
    },
  };
});

afterEach(() => {
  vi.unstubAllGlobals();
  hold.leaveShape = false;
  faults.deletedSlidesLinger = 0;
});

const note = () => $("host-note").textContent ?? "";
async function settle() {
  for (let i = 0; i < 300; i++) {
    await sleep(20);
    if (i > 3 && !$("host-note").className.includes("busy") && !($("insert") as HTMLButtonElement).disabled) break;
  }
  await sleep(100);
}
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

describe("the Stop note of an Insert that added a slide for the chart", () => {
  it("says the added slide was taken back, for a batch", async () => {
    const deck = [makeSlide("s1")];
    hold.deck = deck as never;
    installHost(deck);
    await bootPane();
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify([
      { kind: "stacked", data: { categories: ["a"], series: [{ name: "S", values: [1] }] } },
    ]);
    $("json-insert-batch").click();
    await settle();
    expect(note()).toMatch(/The slide that was added for the chart was empty and has been removed\./);
    expect(note()).toMatch(/^Stopped/);
  }, 60000);

  it("says the added slide holds some of the chart's shapes and is to be deleted, for a batch", async () => {
    hold.leaveShape = true;
    const deck = [makeSlide("s1")];
    hold.deck = deck as never;
    installHost(deck);
    await bootPane();
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify([
      { kind: "stacked", data: { categories: ["a"], series: [{ name: "S", values: [1] }] } },
    ]);
    $("json-insert-batch").click();
    await settle();
    expect(note()).toMatch(/is still in the deck and holds some of its shapes — delete it\./);
  }, 60000);

  it("says it for the single insert too", async () => {
    hold.leaveShape = true;
    const deck = [crowded("s1")];
    hold.deck = deck as never;
    installHost(deck as never);
    await bootPane();
    $("insert").click();
    for (let i = 0; i < 300 && $("slow-offer").hidden; i++) await sleep(20);
    $("slow-offer-own").click();
    await settle();
    expect(note()).toMatch(/is still in the deck and holds some of its shapes — delete it\./);
  }, 60000);
});
