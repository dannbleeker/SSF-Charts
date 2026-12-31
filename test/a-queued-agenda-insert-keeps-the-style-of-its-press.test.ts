// @vitest-environment jsdom
/** An agenda insert waiting its turn took a style chosen after the press when the press had none. */
import { expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

it("draws the agenda in the colours of the press", async () => {
  const slides = [makeSlide("s1")];
  const ctx: any = installHost(slides, []);
  ctx.presentation.setSelectedSlides(["s1"]);
  await bootPane();
  ($("agenda-chapters") as HTMLTextAreaElement).value = "One\nTwo";
  $("agenda-chapters").dispatchEvent(new Event("input"));
  const { inWriteTurn } = await import("../src/taskpane/write-turn");
  let end!: () => void;
  const ahead = inWriteTurn(() => new Promise<void>((resolve) => (end = resolve)));
  $("agenda-insert").click();
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify({ text: "#ff0000" });
  $("style-import").click();
  end();
  await ahead;
  await sleep(30);
  for (let i = 0; i < 400 && $<HTMLButtonElement>("agenda-insert").disabled; i++) await sleep(20);
  const colours = slides
    .slice(1)
    .flatMap((s: any) => s.shapes.items.map((sh: any) => sh.textFrame?.textRange?.font?.color));
  expect(colours.length).toBeGreaterThan(2);
  expect(colours.map((c) => String(c).toLowerCase())).not.toContain("#ff0000");
});
