// @vitest-environment jsdom
import { describe, expect, it, vi } from "vitest";
import { bootPane, importConfig, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

/** Past the preview pause a keystroke may not re-read the sheet: at 256 x 4096 formatted cells that holds the pane for over a second. */
const reads = vi.hoisted(() => ({ n: 0 }));
vi.mock("../src/taskpane/sheet-model", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/taskpane/sheet-model")>();
  return {
    ...real,
    sheetToData: (...args: Parameters<typeof real.sheetToData>) => {
      reads.n++;
      return real.sheetToData(...args);
    },
  };
});

describe("a cell edit on a sheet past the preview pause", () => {
  it.each(["clustered", "sunburst", "tilemap"])(
    "does not read the sheet whole (%s)",
    async (kind) => {
      vi.resetModules();
      installHost([makeSlide("s1")], []);
      await bootPane();
      const categories = Array.from({ length: 4096 }, (_, i) => "c" + i);
      await importConfig({
        kind,
        data: {
          categories,
          series: Array.from({ length: 30 }, (_, s) => ({ name: "s" + s, values: categories.map(() => s) })),
        },
      });
      await sleep(500);
      reads.n = 0;
      const input = document.querySelector<HTMLInputElement>('#datasheet input[data-row="1"][data-col="1"]')!;
      input.focus();
      input.value = "77";
      input.dispatchEvent(new Event("input", { bubbles: true }));
      expect(document.getElementById("host-note")!.textContent).toContain("Preview paused");
      expect(reads.n).toBe(0);
    },
    120000,
  );
});
