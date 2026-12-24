// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

// "Try again; nothing was changed." is right for a slide that would not answer and wrong for a chart inside a group or one
// past the read budget: a retry changes neither. Each gap says what actually helps.
const host = { scan: null as unknown };
vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return { ...real, listChartsInDeck: async () => host.scan };
});
afterAll(async () => {
  await sleep(250);
});

const scan = (more: object) => ({ charts: [], unread: 0, short: 0, tagsUnread: 0, slides: 2, nested: [], ...more });
async function said(more: object): Promise<string> {
  host.scan = scan(more);
  installHost([makeSlide("s1")]);
  await bootPane();
  $("same-scale").click();
  for (let i = 0; i < 300 && !/see the whole deck/.test($("host-note").textContent ?? ""); i++) await sleep(10);
  return $("host-note").textContent ?? "";
}

describe("Same scale over a deck it could not read whole", () => {
  it("tells a slide that would not answer to try again", async () => {
    expect(await said({ unread: 1 })).toMatch(/Try again; nothing was changed\.$/);
  });
  it("tells a chart inside a group to ungroup it, and does not promise a retry alone works", async () => {
    const text = await said({ nested: [{ slide: 2 }] });
    expect(text).toMatch(/ungroup it first/);
    expect(text).toMatch(/Try again once that is done; nothing was changed\.$/);
  });
  it("points a chart past the read budget at the selection, since a retry leaves it out again", async () => {
    const text = await said({ overBudget: 1 });
    expect(text).toMatch(/use Same scale \(selection\) instead; nothing was changed\.$/);
    expect(text).not.toMatch(/Try again/);
  });
});
