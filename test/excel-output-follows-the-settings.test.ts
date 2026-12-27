// @vitest-environment jsdom
import { expect, it } from "vitest";
import { generate, installExcel, sheet, table } from "./helpers/excel-fake-sheet";

/** Left in, the text said a chart of the type that is no longer chosen, and Copy handed it over. */
it("lets go of the text when the chart type changes after Generate", async () => {
  await installExcel();
  sheet.reset();
  table(0, 0, 3, 3);
  await generate({ r0: 0, c0: 0, rows: 4, cols: 4 });
  const out = document.getElementById("output") as HTMLTextAreaElement;
  expect(out.value, "set-up").toContain("series");
  document.getElementById("kind")!.dispatchEvent(new Event("change"));
  expect(out.value).toBe("");
  expect(document.getElementById("note")!.textContent).toBe("The settings changed. Press Generate again.");
});
