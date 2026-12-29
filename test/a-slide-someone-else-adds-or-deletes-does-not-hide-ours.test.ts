/**
 * A chart handed over as a file was taken for "not added" whenever the deck did not grow by exactly one slide. Someone else working in
 * the same deck changes that number too: the pane said "Could not add the slide", drew a second copy, and left the first unmentioned.
 */
import { afterEach, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { buildDeckBase64 } from "../src/render/pptx-deck";
import { chartOnItsOwnSlideAsFile, replaceSlideWithDeck, slideSize } from "../src/render/powerpoint";
import { _setCountSettleDelayForTest } from "../src/render/host-timing";
import { installHost, makeSlide } from "./helpers/office-host";

const cfg = sampleConfig("clustered");
type Host = { run: (f: (c: { presentation: Record<string, unknown> }) => unknown) => Promise<unknown> };

/** Someone else's change to the deck, in the moment the file goes in. */
function whileInserting(change: () => void) {
  const host = (globalThis as unknown as { PowerPoint: Host }).PowerPoint;
  const real = host.run.bind(host);
  host.run = async (f) => {
    let inserted = false;
    const out = await real((context) => {
      const presentation = new Proxy(context.presentation, {
        get: (t, k) => {
          if (k === "insertSlidesFromBase64") inserted = true;
          const v = (t as Record<string | symbol, unknown>)[k];
          return typeof v === "function" ? v.bind(t) : v;
        },
      });
      return f(new Proxy(context, { get: (t, k) => (k === "presentation" ? presentation : Reflect.get(t, k)) }));
    });
    if (inserted) {
      change();
      // The fake counts the deck as the last sync left it.
      await real((context) => (context as unknown as { sync: () => unknown }).sync());
    }
    return out;
  };
}
afterEach(() => _setCountSettleDelayForTest(4_000));

async function deckOf(change: (deck: ReturnType<typeof makeSlide>[]) => void) {
  const deck = [makeSlide("s1"), makeSlide("s2")];
  installHost(deck);
  _setCountSettleDelayForTest(10);
  await slideSize();
  whileInserting(() => change(deck));
  return deck;
}
const base64 = async () =>
  (
    await buildDeckBase64(
      [{ scene: buildChart(cfg), title: "Chart", configJson: JSON.stringify(cfg) }],
      await slideSize(),
    )
  ).base64;

it("a slide added meanwhile: ours is in the deck", async () => {
  await deckOf((deck) => deck.push(makeSlide("theirs")));
  expect(await chartOnItsOwnSlideAsFile(buildChart(cfg), cfg)).toBe(2);
});

it("a slide deleted meanwhile: not told, rather than not added", async () => {
  await deckOf((deck) => deck.splice(0, 1));
  expect(await chartOnItsOwnSlideAsFile(buildChart(cfg), cfg)).toBeNaN();
});

it("CONTROL: a file the host drops adds nothing", async () => {
  await deckOf((deck) => deck.splice(2));
  expect(await chartOnItsOwnSlideAsFile(buildChart(cfg), cfg)).toBe(0);
});

it("a slide rebuilt while another is added is swapped, and only the old one goes", async () => {
  const deck = await deckOf((d) => d.push(makeSlide("theirs")));
  expect(await replaceSlideWithDeck("s2", await base64(), { shapeId: "none" })).toBe("swapped");
  expect(deck.map((s) => s.id)).toEqual(expect.arrayContaining(["s1", "theirs"]));
  expect(deck.map((s) => s.id)).not.toContain("s2");
  expect(deck).toHaveLength(3);
});
