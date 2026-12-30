// @vitest-environment jsdom
import { readFileSync } from "fs";
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig } from "./helpers/pane-boot";

/**
 * The pane's accessible names: tabs and panels, option controls, code chips.
 *
 *  - The tab bar had tabs and no panels: no aria-controls, no tabpanel, so a screen reader announced "tab 1 of 4" over
 *    nothing it could name. Each tab now names its panel and the panel its tab.
 *  - A label round several controls names the FIRST of them from the whole label, siblings and values included:
 *    Chrome computed "Labels: decimals suffix locale en-US" for the decimals select and "Axis scale min max" for the
 *    minimum box. Every control in such a label now carries a name of its own.
 *  - The inline code chips in the hint text were the muted grey on the chip's fill, 3.92:1 in the light theme; they
 *    now take --ink-2, 4.5:1 or more in both themes.
 */
const kindConfig = (kind: string) => ({
  kind,
  width: 480,
  height: 300,
  title: "t",
  data: {
    categories: ["a", "b", "c"],
    series: [
      { name: "S1", values: [1, 2, 3] },
      { name: "S2", values: [2, 3, 4] },
    ],
  },
});
const boot = async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
};

describe("tabs and panels", () => {
  it("every tab names its panel, and every panel is a tabpanel named by its tab", async () => {
    await boot();
    const tabs = [...document.querySelectorAll<HTMLElement>('[role="tab"]')];
    expect(tabs).toHaveLength(4);
    for (const tab of tabs) {
      const panel = document.getElementById(tab.getAttribute("aria-controls") ?? "");
      expect(panel, `the panel of tab ${tab.textContent}`).toBeTruthy();
      expect(panel!.getAttribute("role")).toBe("tabpanel");
      expect(panel!.getAttribute("aria-labelledby")).toBe(tab.id);
      expect(panel!.dataset.panel, "the panel the tab switches to").toBe(tab.dataset.tab);
    }
    expect(document.querySelectorAll('[role="tabpanel"]')).toHaveLength(4);
  });

  it("keeps naming the right panel after a switch", async () => {
    await boot();
    $("tabs").querySelector<HTMLElement>('[data-tab="agenda"]')!.click();
    const selected = document.querySelector<HTMLElement>('[role="tab"][aria-selected="true"]')!;
    expect(selected.dataset.tab).toBe("agenda");
    expect(document.getElementById(selected.getAttribute("aria-controls")!)!.classList.contains("active")).toBe(true);
  });
});

describe("option controls", () => {
  it("name themselves, not their label's siblings", async () => {
    await boot();
    await importConfig(kindConfig("clustered"));
    const named = (sel: string) => document.querySelector<HTMLElement>(`#options ${sel}`)?.getAttribute("aria-label");
    expect(named('[data-number-key="scaleMin"]')).toBe("Axis scale minimum");
    expect(named('[data-number-key="scaleMax"]')).toBe("Axis scale maximum");
    expect(named('[data-number-key="breakFrom"]')).toBe("Axis break from value");
    expect(named('[data-number-key="breakTo"]')).toBe("Axis break to value");
    const labelsRow = [...document.querySelectorAll<HTMLLabelElement>("#options label, #options div.wide")].find((l) =>
      l.textContent!.startsWith("Labels:"),
    )!;
    const dec = labelsRow.querySelector("select")!;
    expect(dec.getAttribute("aria-label")).toBe("Labels: decimals");
  });

  it.each(["clustered", "stacked", "line", "pie", "waterfall", "combo"])(
    "in a %s chart: every control in any label round several controls has a name of its own",
    async (kind) => {
      await boot();
      await importConfig(kindConfig(kind));
      document.querySelectorAll("#options details").forEach((d) => ((d as HTMLDetailsElement).open = true));
      const bare: string[] = [];
      for (const label of document.querySelectorAll<HTMLLabelElement>("label")) {
        const controls = [...label.querySelectorAll<HTMLElement>("input, select, textarea")];
        if (controls.length < 2) continue;
        for (const c of controls)
          if (!c.getAttribute("aria-label")) bare.push(`${label.textContent!.trim().slice(0, 40)} -> ${c.tagName}`);
      }
      expect(bare).toEqual([]);
    },
  );
});

describe("code chips in hint text", () => {
  const css = readFileSync("src/taskpane/taskpane.css", "utf8");
  const dark = css.slice(css.indexOf("@media (prefers-color-scheme: dark)"));
  const light = css.slice(0, css.indexOf("@media (prefers-color-scheme: dark)"));
  const token = (block: string, name: string) => new RegExp(`--${name}:\\s*(#[0-9a-fA-F]{6})`).exec(block)![1];
  const lum = (hex: string) => {
    const [r, g, b] = [1, 3, 5].map((i) => {
      const v = parseInt(hex.slice(i, i + 2), 16) / 255;
      return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
    });
    return 0.2126 * r + 0.7152 * g + 0.0722 * b;
  };
  const ratio = (a: string, b: string) => {
    const [hi, lo] = [lum(a), lum(b)].sort((x, y) => y - x);
    return (hi + 0.05) / (lo + 0.05);
  };

  it("take --ink-2 on the chip's --line-2 fill, and that is 4.5:1 in both themes", () => {
    const rule = /(?:^|\})\s*code\s*\{([^}]*)\}/m.exec(light)?.[1] ?? "";
    expect(rule).toMatch(/background:\s*var\(--line-2\)/);
    expect(rule, "a colour of its own, not the hint's muted grey").toMatch(/color:\s*var\(--ink-2\)/);
    expect(ratio(token(light, "ink-2"), token(light, "line-2")), "light").toBeGreaterThanOrEqual(4.5);
    expect(ratio(token(dark, "ink-2"), token(dark, "line-2")), "dark").toBeGreaterThanOrEqual(4.5);
  });
});
