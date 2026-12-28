// @vitest-environment jsdom
import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { DEMO_SHAPE_BUDGET } from "../src/render/demo-deck";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";

async function pane() {
  installHost([makeSlide("s1")]);
  await bootPane();
}

it("an action pressed while another runs starts when that one is done, with what the pane held at the press", async () => {
  await pane();
  const { createGuard } = await import("../src/taskpane/action-guard");
  const guard = createGuard(document.createElement("button"));
  const log: string[] = [];
  let finish!: () => void;
  const first = guard(async () => {
    log.push("first starts");
    await new Promise<void>((done) => (finish = done));
    log.push("first ends");
  })();
  let held = "at the press";
  const second = guard(
    async (pressed: string) => void log.push(`second: ${pressed}`),
    () => held,
  )();
  const read = guard(async () => void log.push("a chart is picked up"), undefined, true)();
  held = "later";
  await read;
  finish();
  await Promise.all([first, second]);
  expect(log).toEqual(["first starts", "a chart is picked up", "first ends", "second: at the press"]);
});

it("every button of the elements and the agenda goes through the guard that takes the turn", () => {
  const source = readFileSync("src/taskpane/element-inserts.ts", "utf8");
  expect(source).not.toMatch(/inWriteTurn/);
  expect(source.match(/\$\("[a-z-]+-insert"\)\s*\.addEventListener\(\s*"click",\s*(?!guard\()/g)).toBeNull();
});

it("the picture box explains itself to a pointer and to a screen reader with one text", async () => {
  await pane();
  const box = $("render-image");
  const hint = document.getElementById(box.getAttribute("aria-describedby")!)!;
  expect(hint.textContent!.replace(/\s+/g, " ").trim()).toBe(box.closest("label")!.title);
  expect(box.closest("label")!.title).toMatch(/^Insert one picture .* desktop app\.$/);
  expect(readFileSync("docs/MANUAL.md", "utf8").replace(/\s+/g, " ")).toContain(
    `cannot draw a chart of more than ${DEMO_SHAPE_BUDGET} shapes`,
  );
});

it("the grid's buttons are named in words, and a new size is said", async () => {
  await pane();
  const buttons = Array.from($("datasheet").querySelectorAll<HTMLButtonElement>(".sheet-controls button"));
  expect(buttons.map((b) => b.getAttribute("aria-label"))).toEqual([
    // Each holds the words on it: someone who steers by voice says what they see.
    "+ Row: add a row",
    "+ Column: add a column",
    "− Row: remove the row",
    "− Column: remove the column",
    "Transpose",
  ]);
  const before = $("sheet-said").textContent;
  buttons[0].click();
  expect(before).toBe("");
  expect($("sheet-said").textContent).toMatch(/^The sheet now has \d+ rows? and \d+ columns? of data\.$/);
  expect($("template-delete").getAttribute("aria-label")).toBe("Delete template");
});
