// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

/**
 * A gallery tile's accessible name was the thumbnail's SVG title ("stacked column chart. 3 data series: Enterprise, ... Stacked")
 * and not its caption. The picture is hidden from assistive technology, so the name is the caption.
 */
/** The text a screen reader takes from a button's content: everything not under aria-hidden. */
function nameOf(el: Element): string {
  if (el.getAttribute("aria-hidden") === "true") return "";
  return [...el.childNodes]
    .map((n) => (n.nodeType === Node.TEXT_NODE ? (n.textContent ?? "") : nameOf(n as Element)))
    .join("");
}

describe("the chart-type gallery", () => {
  it("names each tile by its caption, with the picture hidden", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const tiles = [...document.querySelectorAll<HTMLButtonElement>(".gallery button.thumb")];
    expect(tiles.length).toBeGreaterThan(20);
    for (const tile of tiles) {
      const caption = tile.querySelector(".thumb-cap")!.textContent!;
      expect(tile.querySelector(".thumb-pic")!.getAttribute("aria-hidden"), caption).toBe("true");
      expect(nameOf(tile).trim(), caption).toBe(caption);
    }
  });

  it("gives each tile its full caption as a title, for a narrow pane that cuts the caption", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const tiles = [...document.querySelectorAll<HTMLButtonElement>(".gallery button.thumb")];
    for (const tile of tiles) expect(tile.title, tile.dataset.kind).toBe(tile.querySelector(".thumb-cap")!.textContent);
  });
});
