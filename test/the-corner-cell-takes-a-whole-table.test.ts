// @vitest-environment jsdom
import { afterAll, beforeEach, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * The corner is the one cell where a table copied with its headings lands right, and it was disabled: a browser gives a disabled
 * box no focus, and so no paste. The tests sent theirs to the box itself. These paste as a browser does, to whatever holds the focus.
 */
afterAll(async () => {
  await sleep(250);
});
beforeEach(async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
  document.querySelector<HTMLInputElement>('#datasheet input[data-row="0"][data-col="0"]')!.focus();
});
const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!.value;
const corner3 = () => [0, 1, 2].map((r) => [0, 1, 2].map((c) => cell(r, c)));
const paste = (text: string) => {
  const ev = Object.assign(new Event("paste", { bubbles: true, cancelable: true }), {
    clipboardData: { getData: (type: string) => (type.startsWith("text/h") ? "" : text) },
  });
  document.activeElement!.dispatchEvent(ev);
};

it("a table with its headings fills the sheet", () => {
  paste("\tQ1\tQ2\nNorth\t1\t2\nSouth\t4\t5\n");
  expect(corner3()).toEqual([
    ["", "Q1", "Q2"],
    ["North", "1", "2"],
    ["South", "4", "5"],
  ]);
  expect((document.activeElement as HTMLElement).dataset).toMatchObject({ row: "0", col: "0" });
});

it("one value changes nothing, and nothing is typed there", () => {
  const before = JSON.stringify(corner3());
  paste("12\u21b53");
  paste("Region");
  expect(JSON.stringify(corner3())).toBe(before);
  const corner = document.activeElement as HTMLInputElement;
  expect(corner.readOnly).toBe(true);
  expect(corner.getAttribute("aria-label")).toContain("paste a whole table");
});

it("the arrow keys go there and back", () => {
  document.activeElement!.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true }));
  expect((document.activeElement as HTMLElement).dataset).toMatchObject({ row: "0", col: "1" });
  (document.activeElement as HTMLInputElement).setSelectionRange(0, 0);
  document.activeElement!.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowLeft", bubbles: true }));
  expect((document.activeElement as HTMLElement).dataset).toMatchObject({ row: "0", col: "0" });
  expect($("datasheet").contains(document.activeElement)).toBe(true);
});
