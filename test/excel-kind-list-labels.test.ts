// @vitest-environment jsdom
import { readFileSync } from "node:fs";
import { describe, expect, it, vi } from "vitest";
import { CHART_KINDS } from "../src/core/samples";

/** The Excel page's chart-type list reads in the pane's own words, not internal ids. */
const IDS = ["stacked", "clustered", "stacked100", "waterfall", "mekko", "line", "area", "combo", "pie", "gantt"];

async function loadPage() {
  const html = readFileSync("src/excel/excel.html", "utf8");
  const page = new DOMParser().parseFromString(html, "text/html");
  for (const script of [...page.querySelectorAll("script")]) script.remove();
  document.body.replaceChildren(...page.body.childNodes);
  vi.resetModules();
  await import("../src/excel/excel");
  return document.getElementById("kind") as HTMLSelectElement;
}

describe("Excel page chart-type list", () => {
  it("shows the pane's labels, from CHART_KINDS", async () => {
    const select = await loadPage();
    const labelOf = (id: string) => CHART_KINDS.find((k) => k.kind === id)!.label;
    expect([...select.options].map((o) => o.textContent)).toEqual(IDS.map(labelOf));
    // The label for 100% is not the id.
    expect([...select.options].map((o) => o.textContent)).not.toContain("stacked100");
  });

  it("keeps the same ten values in the same order (control)", async () => {
    const select = await loadPage();
    expect([...select.options].map((o) => o.value)).toEqual(IDS);
    expect(select.value).toBe("stacked");
  });

  it("keeps its accessible name (control)", async () => {
    const select = await loadPage();
    expect(select.closest("label")?.textContent).toContain("Chart type");
  });

  it("leaves a select that already has options alone (control)", async () => {
    document.body.innerHTML = `<select id="kind"><option value="column">c</option></select><button id="generate"></button><button id="copy"></button><p id="note"></p>`;
    vi.resetModules();
    await import("../src/excel/excel");
    expect(document.getElementById("kind")!.innerHTML).toBe(`<option value="column">c</option>`);
  });
});
