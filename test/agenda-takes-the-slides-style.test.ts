// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { buildAgendaScene } from "../src/core/agenda";
import { contrastRatio as contrast } from "../src/core/color";
import { sceneToSvg } from "../src/render/svg";
import { agendaSlide, renderAgendaPreview, wireAgendaPreview } from "../src/taskpane/agenda-ui";
import { wireTabs } from "../src/taskpane/pane-chrome";
import { state } from "../src/taskpane/pane-state";

/**
 * An agenda on a dark slide was near-black ink on nothing: it took its colours from the defaults. It takes the
 * style a chart takes (text, mutedText, gridline, background, palette), and the pane passes the one its charts use.
 */

const chapters = ["Context", "Market", "Financial case"];
const DARK = {
  background: "#1c1c22",
  text: "#f2f2f2",
  mutedText: "#b8b8c0",
  gridline: "#35353d",
  palette: ["#a9d0ff"],
};
const named = (scene: ReturnType<typeof buildAgendaScene>, name: string) => scene.nodes.find((n) => n.name === name)!;
const ink = (n: unknown) => (n as { color: string }).color;
const fill = (n: unknown) => (n as { fill: string }).fill;

describe("an agenda's style", () => {
  it("inks every row, the title and the rule with the style, and the highlighted row with its text colour", () => {
    const scene = buildAgendaScene(chapters, { highlight: 1, style: DARK });
    expect(ink(named(scene, "agenda-title"))).toBe(DARK.text);
    expect((named(scene, "agenda-rule") as { stroke: string }).stroke).toBe(DARK.gridline);
    expect(ink(named(scene, "agenda-item-0"))).toBe(DARK.mutedText);
    expect(ink(named(scene, "agenda-num-0"))).toBe(DARK.mutedText);
    expect(ink(named(scene, "agenda-item-1"))).toBe(DARK.text);
    expect(ink(named(scene, "agenda-num-1"))).toBe(DARK.palette[0]);
  });

  it("gives the highlighted row a band that reads on the background, with the row's ink readable on it", () => {
    const band = fill(named(buildAgendaScene(chapters, { highlight: 1, style: DARK }), "agenda-hl-1"));
    expect(band).not.toBe("#eaf2fc");
    expect(contrast(DARK.text, band)).toBeGreaterThanOrEqual(4.5);
    expect(contrast(DARK.mutedText, DARK.background)).toBeGreaterThanOrEqual(4.5);
  });

  it("draws exactly what it drew with no style", () => {
    const plain = buildAgendaScene(chapters, { highlight: 1 });
    expect(buildAgendaScene(chapters, { highlight: 1, style: undefined })).toEqual(plain);
    expect(buildAgendaScene(chapters, { highlight: 1, style: {} })).toEqual(plain);
    expect(ink(named(plain, "agenda-title"))).toBe("#0b0b0b");
    expect(fill(named(plain, "agenda-hl-1"))).toBe("#eaf2fc");
  });

  it("reads hostile values as a chart does and still draws every row", () => {
    for (const style of [null, "dark", 5, [], { palette: "Blues" }, { palette: [] }, { palette: ["x"] }, { text: 5 }])
      for (const highlight of [-1, 1]) {
        const scene = buildAgendaScene(chapters, { highlight, style: style as never });
        expect(scene.nodes.filter((n) => /^agenda-item-/.test(n.name ?? ""))).toHaveLength(3);
        expect(() => sceneToSvg(scene, { background: "#ffffff" })).not.toThrow();
      }
    // A palette that is a word is not read letter by letter, as it is not for a chart.
    expect(
      ink(named(buildAgendaScene(chapters, { highlight: 0, style: { palette: "Blues" } as never }), "agenda-num-0")),
    ).toBe("#2a78d6");
  });
});

describe("the pane's agenda", () => {
  it("is drawn in the style the pane's charts are using", () => {
    const before = state.style;
    try {
      state.style = { ...DARK };
      const scene = agendaSlide(chapters, 1);
      expect(ink(named(scene, "agenda-title"))).toBe(DARK.text);
      state.style = undefined;
      expect(ink(named(agendaSlide(chapters, 1), "agenda-title"))).toBe("#0b0b0b");
    } finally {
      state.style = before;
    }
  });

  it("is repainted when its tab is reached with the arrow keys", () => {
    document.body.innerHTML =
      '<div class="tabs"><button class="tab active" data-tab="chart">C</button><button class="tab" data-tab="agenda">A</button></div>' +
      '<textarea id="agenda-chapters">Context\nMarket</textarea><div id="agenda-preview"></div>';
    const before = state.style;
    try {
      state.style = undefined;
      wireTabs();
      wireAgendaPreview();
      state.style = { ...DARK };
      const [chart, agenda] = document.querySelectorAll<HTMLElement>(".tab");
      chart.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true }));
      expect(agenda.classList.contains("active")).toBe(true);
      expect(document.getElementById("agenda-preview")!.innerHTML).toContain(DARK.background);
    } finally {
      state.style = before;
    }
  });

  it("shows its preview on that background", () => {
    document.body.innerHTML =
      '<textarea id="agenda-chapters">Context\nMarket</textarea><div id="agenda-preview"></div>';
    const before = state.style;
    try {
      state.style = { ...DARK };
      renderAgendaPreview();
      const svg = document.getElementById("agenda-preview")!.innerHTML;
      expect(svg).toContain(DARK.background);
      expect(svg).toContain(DARK.text);
      state.style = undefined;
      renderAgendaPreview();
      expect(document.getElementById("agenda-preview")!.innerHTML).not.toContain(DARK.background);
    } finally {
      state.style = before;
    }
  });
});

describe("the highlighted chapter's number", () => {
  it("reads on its bar whatever the accent is", () => {
    for (const background of ["#1b1b1b", "#0b1f3a", "#ffffff"])
      for (const palette of [["#2a78d6"], ["#101010"], ["#f5f5f5"]]) {
        const text = background === "#ffffff" ? "#0b0b0b" : "#f2f1ec";
        const scene = buildAgendaScene(chapters, { highlight: 1, style: { ...DARK, background, text, palette } });
        expect(
          contrast(ink(named(scene, "agenda-num-1")), fill(named(scene, "agenda-hl-1"))),
          `${palette[0]} on ${background}`,
        ).toBeGreaterThanOrEqual(3);
      }
  });
});
