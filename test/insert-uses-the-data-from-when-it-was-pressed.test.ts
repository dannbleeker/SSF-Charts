// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { installHost, makeShape, makeSlide } from "./helpers/office-host";
import { $, bootPane, exportCfg, importText, sleep } from "./helpers/pane-boot";

/**
 * AN INSERT DRAWS THE DATA THE PANE HELD WHEN INSERT WAS PRESSED, AND SAYS SO WHEN THE PANE HAS MOVED ON.
 *
 * The slow-insert question stays open as long as the person likes and the pane is live under it. The chart that lands is
 * made from the config read when the button was pressed; edits made while the question was open are not in it. That is
 * kept, and the finishing note carries one clause saying so, only when the pane's chart differs by then.
 */

const CLAUSE = "The chart has the data from when you pressed Insert, not the edits made since.";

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
  for (let i = 0; i < 1000 && ($("insert") as HTMLButtonElement).disabled; i++) await sleep(10);
  await sleep(300);
};
const taggedConfigs = (s: ReturnType<typeof makeSlide>): any[] =>
  (s.created as any[])
    .filter((x) => !x.deleted)
    .map((x) => x.tagStore?.get("POWERCHART_CONFIG"))
    .filter((v) => typeof v === "string")
    .map((v) => JSON.parse(v));

afterEach(() => vi.restoreAllMocks());

describe("an Insert whose pane is edited while the slow-insert question is open", () => {
  it("draws the data from when it was pressed, and the note says the pane has moved on", async () => {
    const deck = [crowded("s1")];
    installHost(deck as never);
    await bootPane();
    const pressed = exportCfg();
    $("insert").click();
    expect(await offerOpen()).toBe(true);
    await importText(
      JSON.stringify({
        kind: "stacked",
        width: 480,
        height: 300,
        data: { categories: ["Edited A", "Edited B"], series: [{ name: "Edited", values: [5, 6] }] },
      }),
    );
    $("slow-offer-here").click();
    await idle();
    const tagged = taggedConfigs(deck[0]);
    expect(tagged).toHaveLength(1);
    expect(tagged[0].data.categories).toEqual(pressed.data.categories);
    expect(JSON.stringify(tagged[0])).not.toContain("Edited");
    const n = $("host-note");
    // The placement sentence the insert had of its own comes first, the clause last.
    expect(n.textContent).toMatch(/^Placed beside what is on the slide/);
    expect(n.textContent?.endsWith(CLAUSE)).toBe(true);
    expect(n.className).toMatch(/status-ok/);
  }, 60000);

  it("leads with Done when the insert had nothing else to say (a slide of its own)", async () => {
    const deck = [crowded("s1")];
    installHost(deck as never);
    await bootPane();
    $("insert").click();
    expect(await offerOpen()).toBe(true);
    await importText(
      JSON.stringify({
        kind: "stacked",
        width: 480,
        height: 300,
        data: { categories: ["Edited A"], series: [{ name: "Edited", values: [5] }] },
      }),
    );
    $("slow-offer-own").click();
    await idle();
    expect($("host-note").textContent).toBe(`Done. ${CLAUSE}`);
    expect($("host-note").className).toMatch(/status-ok/);
  }, 60000);

  it("adds nothing when the pane was not edited meanwhile", async () => {
    const deck = [crowded("s1")];
    installHost(deck as never);
    await bootPane();
    $("insert").click();
    expect(await offerOpen()).toBe(true);
    $("slow-offer-here").click();
    await idle();
    expect(taggedConfigs(deck[0])).toHaveLength(1);
    expect($("host-note").textContent).not.toContain(CLAUSE);
    expect($("host-note").textContent).toMatch(/^Placed beside what is on the slide/);
  }, 60000);

  it("adds nothing to an insert that asked no question, whatever the pane holds when it ends", async () => {
    const deck = [makeSlide("s1")];
    installHost(deck as never);
    await bootPane();
    $("insert").click();
    await idle();
    expect(taggedConfigs(deck[0])).toHaveLength(1);
    expect($("host-note").textContent).not.toContain(CLAUSE);
  }, 60000);
});
