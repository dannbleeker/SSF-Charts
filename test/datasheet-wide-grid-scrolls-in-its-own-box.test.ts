// @vitest-environment jsdom
import { readFileSync } from "fs";
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig } from "./helpers/pane-boot";

/**
 * A wide datasheet scrolls sideways inside a box of its own.
 *
 * Squeezed into a 350 px pane, a sheet of 8 columns had cells 20 px wide and one of 24 columns cells 0 px wide: nothing
 * could be read. From seven columns the grid now has readable minimum column widths and scrolls in its own box (never
 * the pane), its label column and header row sticky. jsdom has no layout, so what is checked here is the structure the
 * stylesheet's rules hang on, and the rules themselves as text; the measured widths, the scrolling and the focus
 * scroll are the real-browser script's.
 */
const config = (categories: number) => ({
  kind: "clustered",
  width: 480,
  height: 300,
  title: "t",
  data: {
    categories: Array.from({ length: categories }, (_, i) => `september ${i}`),
    series: [{ name: "Omsætning", values: Array.from({ length: categories }, (_, i) => 123456 + i) }],
  },
});
const box = () => document.querySelector<HTMLElement>("#datasheet .sheet-scroll")!;
const css = readFileSync("src/taskpane/taskpane.css", "utf8");

describe("the datasheet's own scroll box", () => {
  it("holds the table of a wide sheet, with the buttons outside it", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(config(11)); // 12 columns with the label column
    expect(box(), "a scroll box").toBeTruthy();
    expect(box().classList.contains("wide")).toBe(true);
    expect(box().querySelector("table.datasheet")).toBeTruthy();
    expect(box().querySelectorAll("input")).toHaveLength(24);
    expect(box().contains(document.querySelector(".sheet-controls")), "the buttons are not scrolled away").toBe(false);
    expect(document.querySelector<HTMLElement>("#datasheet table")!.style.getPropertyValue("--cols")).toBe("12");
  });

  it("leaves a sheet of up to six columns as it was: no wide mode", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(config(5)); // 6 columns
    expect(box().classList.contains("wide"), "six columns").toBe(false);
    await importConfig(config(6)); // 7 columns
    expect(box().classList.contains("wide"), "seven columns").toBe(true);
  });

  it("turns wide when a column is added past the threshold, and back when one is removed", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(config(5));
    const press = (label: string) =>
      [...document.querySelectorAll<HTMLButtonElement>("#datasheet .sheet-controls button")]
        .find((b) => b.textContent === label)!
        .click();
    document.querySelector<HTMLInputElement>('#datasheet input[data-row="1"][data-col="5"]')!.focus();
    press("+ Column");
    expect(box().classList.contains("wide")).toBe(true);
    document.querySelector<HTMLInputElement>('#datasheet input[data-row="1"][data-col="6"]')!.focus();
    press("− Column");
    expect(box().classList.contains("wide")).toBe(false);
  });

  it("has a readable minimum column width, sticky labels and its own scrolling, in the stylesheet", () => {
    const col = Number(/--sheet-col:\s*(\d+)px/.exec(css)?.[1]);
    const first = Number(/--sheet-first:\s*(\d+)px/.exec(css)?.[1]);
    // A 6-character number and "september" in the header's bold are about 65 px of text with 12 px of padding.
    expect(col, "data columns").toBeGreaterThanOrEqual(76);
    expect(first, "the label column is wider than a data column").toBeGreaterThan(col);
    expect(css).toMatch(/\.wide \.datasheet\s*\{[^}]*min-width:\s*calc\(var\(--sheet-first\)/);
    expect(css).toMatch(/\.sheet-scroll\.wide\s*\{[^}]*overflow:\s*auto/);
    expect(css).toMatch(/\.datasheet td:first-child\s*\{[^}]*position:\s*sticky[^}]*left:\s*0/);
    expect(css).toMatch(/\.datasheet tr:first-child td\s*\{[^}]*position:\s*sticky[^}]*top:\s*0/);
    expect(css, "a focused cell is kept clear of the sticky edges").toMatch(
      /\.sheet-scroll\.wide\s*\{[^}]*scroll-padding/,
    );
  });

  it("keeps the datasheet host itself out of scrolling (the pane never scrolls sideways for it)", () => {
    expect($("datasheet").className).not.toMatch(/scroll/);
    expect(css).not.toMatch(/#datasheet\s*\{[^}]*overflow/);
  });
});
