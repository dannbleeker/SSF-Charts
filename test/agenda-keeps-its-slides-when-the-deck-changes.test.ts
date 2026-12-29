// @vitest-environment jsdom
/**
 * The slides an agenda added were drawn on by their PLACE in the deck. A slide added or deleted ahead of them during the draws sent
 * the rest of the chapters onto the wrong slides: the user's own, or two onto one.
 */
import { expect, it } from "vitest";
import { buildAgendaScene } from "../src/core/agenda";
import { insertAgendaSlides } from "../src/render/powerpoint";
import { faults, installHost, makeSlide, trips, type FakeSlide } from "./helpers/office-host";

const CHAPTERS = ["One", "Two", "Three"];
const live = (s: FakeSlide) => s.created.filter((x) => !x.deleted).length;

/** An agenda of three chapters behind three slides of the user's, with the deck changed as sync `nth` is sent. */
async function agendaWhile(change: (deck: FakeSlide[]) => void, nth: number) {
  const mine = [makeSlide("u0"), makeSlide("u1"), makeSlide("u2")];
  const deck = [...mine];
  installHost(deck, [], deck[0], () => true);
  let done = trips.syncs;
  const start = done;
  Object.defineProperty(trips, "syncs", {
    configurable: true,
    enumerable: true,
    get: () => done,
    set: (n: number) => {
      done = n;
      if (n === start + nth) change(deck);
    },
  });
  try {
    const short = await insertAgendaSlides(CHAPTERS.map((_, i) => buildAgendaScene(CHAPTERS, { highlight: i }))).catch(
      (err: unknown) => String(err),
    );
    return { short, deck, mine, syncs: done - start };
  } finally {
    Object.defineProperty(trips, "syncs", { configurable: true, enumerable: true, writable: true, value: done });
  }
}

for (const [what, change] of [
  ["added", (d: FakeSlide[]) => void d.splice(1, 0, makeSlide("coauthor"))],
  ["deleted", (d: FakeSlide[]) => void d.splice(1, 1)],
  ["moved behind the agenda", (d: FakeSlide[]) => void d.push(...d.splice(1, 1))],
] as const)
  it(`draws every chapter on its own slide, or nothing at all, when a slide ahead is ${what}`, async () => {
    const { syncs, deck: calm } = await agendaWhile(() => {}, -1);
    const whole = calm.slice(3).map(live);
    expect(whole).toHaveLength(3);
    let kept = 0;
    for (let nth = 1; nth <= syncs; nth++) {
      const { short, deck, mine } = await agendaWhile(change, nth);
      const theirs = deck.filter((s) => mine.includes(s) || s.id === "coauthor");
      expect(theirs.map(live), `sync ${nth}: ${JSON.stringify(short)}`).toEqual(theirs.map(() => 0));
      const agenda = deck.filter((s) => !theirs.includes(s));
      if (typeof short === "string") continue;
      kept++;
      expect(short).toEqual([]);
      expect(agenda.map(live), `sync ${nth}`).toEqual(whole);
    }
    expect(kept, "the agenda was refused every time").toBeGreaterThan(syncs / 3);
  }, 60000);

it("says so when a slide of the agenda is deleted while it is drawn, and takes the others back", async () => {
  const { syncs } = await agendaWhile(() => {}, -1);
  const { short, deck } = await agendaWhile((d) => void d.pop(), syncs - 2);
  expect(short).toContain("A slide of the agenda was deleted while it was being inserted.");
  expect(short).not.toContain("may still be there");
  expect(deck.map((s) => s.id)).toEqual(["u0", "u1", "u2"]);
}, 60000);

/** An agenda whose new slides the deck's listing leaves out for `ms` after the add, `extra` slides of someone else's appended with them. */
async function agendaListedLate(ms: number, extra = 0) {
  const deck = [makeSlide("u0"), makeSlide("u1")];
  const mine = [...deck];
  installHost(deck, [], deck[0], () => true);
  let since: number | undefined;
  Object.defineProperty(faults, "slideListOmits", {
    configurable: true,
    get: () => {
      if (deck.length === mine.length) return [];
      if (since === undefined) {
        since = Date.now();
        for (let i = 0; i < extra; i++) deck.push(makeSlide(`coauthor${i}`));
      }
      return Date.now() - since < ms ? deck.filter((s) => !mine.includes(s)).map((s) => s.id) : [];
    },
    set: () => {},
  });
  try {
    const scenes = CHAPTERS.map((_, i) => buildAgendaScene(CHAPTERS, { highlight: i }));
    const said = await insertAgendaSlides(scenes).catch((err: unknown) => String(err));
    return { said, deck };
  } finally {
    Object.defineProperty(faults, "slideListOmits", {
      value: [],
      writable: true,
      configurable: true,
      enumerable: true,
    });
  }
}

it("waits for the listing to show the slides the add made", async () => {
  const { said, deck } = await agendaListedLate(700);
  expect(said).toEqual([]);
  expect(deck.slice(2).map(live).every(Boolean)).toBe(true);
});

it("counts the slides the add made, not those a listing happens to show", async () => {
  const never = await agendaListedLate(Infinity);
  expect(never.deck).toHaveLength(5);
  expect(never.said).toContain("Up to 3 agenda slides were already added");
  const more = await agendaListedLate(0, 1);
  expect(more.deck).toHaveLength(6);
  expect(more.said).toContain("Up to 3 agenda slides were already added");
}, 20000);
