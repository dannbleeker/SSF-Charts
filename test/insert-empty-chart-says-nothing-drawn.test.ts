// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

/**
 * A CHART WITH NO DATA SAYS NOTHING WAS DRAWN, NOT THAT POWERPOINT LOST ITS SETTINGS.
 *
 * An empty pie draws zero shapes. The insert found no shape to read an id from and no config tag
 * to find, and took that for a host that would not save the settings: "The chart is on the slide,
 * but PowerPoint would not save its settings onto it". Nothing is on the slide, and the host did
 * nothing wrong. The batch said the same in its own words.
 */
const EMPTY_PIE = { kind: "pie", data: { categories: [], series: [] } };

const settle = async () => {
  for (let i = 0; i < 300; i++) {
    await sleep(20);
    if (i > 3 && !$("host-note").className.includes("busy") && !($("insert") as HTMLButtonElement).disabled) break;
  }
  await sleep(300);
};
const live = (slide: { created: { deleted?: boolean }[] }) => slide.created.filter((s) => !s.deleted).length;

describe("an insert that draws nothing", () => {
  it("Insert says 'Nothing was drawn — the chart has no values to draw.' in the error colour", async () => {
    const slides = [makeSlide("s1")];
    const ctx: any = installHost(slides);
    await bootPane();
    ctx.presentation.setSelectedSlides(["s1"]);
    await importConfig(EMPTY_PIE);
    $("insert").click();
    await settle();
    expect(live(slides[0]), "precondition: nothing was drawn").toBe(0);
    expect($("host-note").textContent).toBe("Nothing was drawn — the chart has no values to draw.");
    expect($("host-note").className).toContain("status-err");
  }, 60000);

  it("a titled chart of only its frame says so too, and a scatter says what rows it needs", async () => {
    const slides = [makeSlide("s1")];
    const ctx: any = installHost(slides);
    await bootPane();
    ctx.presentation.setSelectedSlides(["s1"]);
    const scatter = (a: string, b: string) => ({
      kind: "scatter",
      title: "Pasted",
      data: {
        categories: ["A", "B", "C"],
        series: [
          { name: a, values: [1, 2, 3] },
          { name: b, values: [3, 2, 5] },
        ],
      },
    });
    await importConfig(scatter("Price", "Margin"));
    $("insert").click();
    await settle();
    // Said truly: the title and the axes are not left on the slide either.
    expect(live(slides[0]), "a frame with no marks was put on the slide").toBe(0);
    expect($("host-note").textContent).toBe("Nothing was drawn — a scatter or bubble chart needs rows named X and Y.");
    expect($("host-note").className).toContain("status-err");
  }, 60000);

  it("Insert batch says how many drew nothing instead of blaming PowerPoint", async () => {
    const slides = [makeSlide("s1")];
    installHost(slides);
    await bootPane();
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify([{ ...EMPTY_PIE, title: "Shares" }]);
    $("json-insert-batch").click();
    await settle();
    expect(slides.length, "a slide was added for a chart that draws nothing").toBe(1);
    expect($("host-note").textContent).toContain("Nothing inserted.");
    expect($("host-note").textContent).toContain("Nothing was drawn for 1 chart — it has no values to draw.");
    expect($("host-note").textContent).not.toMatch(/would not save/);
  }, 60000);

  it("Insert batch says a scatter without X and Y rows needs them, apart from a chart with no values", async () => {
    const slides = [makeSlide("s1")];
    installHost(slides);
    await bootPane();
    const scatter = {
      kind: "scatter",
      data: {
        categories: ["A", "B"],
        series: [
          { name: "Price", values: [1, 2] },
          { name: "Margin", values: [3, 2] },
        ],
      },
    };
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify([scatter, EMPTY_PIE, scatter]);
    $("json-insert-batch").click();
    await settle();
    const said = $("host-note").textContent ?? "";
    // Both reasons are one sentence, each with its own count.
    expect(said).toContain(
      "Nothing was drawn for 3 charts — 1 has no values to draw and 2 are scatter or bubble charts without rows named X and Y.",
    );
    expect(said.match(/Nothing was drawn/g)).toHaveLength(1);
  }, 60000);

  it("Insert batch names the rows a candlestick needs, on its own and beside other reasons", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { kind: _pie, ...rest } = EMPTY_PIE;
    const candle = { ...rest, kind: "candlestick" };
    const said = async (charts: unknown[]) => {
      ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(charts);
      $("json-insert-batch").click();
      await settle();
      return $("host-note").textContent;
    };
    expect(await said([candle])).toContain(
      "Nothing was drawn for 1 chart — a candlestick chart needs rows named Open, High, Low and Close.",
    );
    expect(await said([candle, EMPTY_PIE])).toContain(
      "Nothing was drawn for 2 charts — 1 has no values to draw and 1 is a candlestick chart without rows named Open, High, Low and Close.",
    );
  }, 60000);

  it("Insert batch counts each reason on its own in the one sentence, one chart of each included", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const scatter = {
      kind: "scatter",
      data: {
        categories: ["A", "B"],
        series: [
          { name: "Price", values: [1, 2] },
          { name: "Margin", values: [3, 2] },
        ],
      },
    };
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify([scatter, EMPTY_PIE]);
    $("json-insert-batch").click();
    await settle();
    expect($("host-note").textContent).toContain(
      "Nothing was drawn for 2 charts — 1 has no values to draw and 1 is a scatter or bubble chart without rows named X and Y.",
    );
  }, 60000);

  it("a chart with data still gets no such note", async () => {
    const slides = [makeSlide("s1")];
    const ctx: any = installHost(slides);
    await bootPane();
    ctx.presentation.setSelectedSlides(["s1"]);
    await importConfig({ kind: "pie", data: { categories: ["a", "b"], series: [{ name: "S", values: [1, 2] }] } });
    $("insert").click();
    await settle();
    expect(live(slides[0])).toBeGreaterThan(0);
    expect($("host-note").textContent).not.toMatch(/Nothing was drawn/);
  }, 60000);
});
