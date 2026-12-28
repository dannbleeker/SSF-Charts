// @vitest-environment jsdom
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { faults, installHost, makeSlide, stallSyncOn, trips } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

afterEach(async () => {
  faults.refuseCustomXmlWrites = false;
  await sleep(100);
});
const note = () => $("host-note").textContent ?? "";
const box = () => $<HTMLTextAreaElement>("json-io");
const css = readFileSync("src/taskpane/taskpane.css", "utf8");
const html = readFileSync("src/taskpane/taskpane.html", "utf8");

async function settle(id: string) {
  $(id).click();
  await sleep(300);
}

describe("a note about what the JSON box holds ends when Export current rewrites it", () => {
  it.each([
    ["not JSON at all", "{ nope", "Invalid JSON"],
    ["JSON that is not a chart", '{"foo": 1}', "valid JSON, but not a chart"],
    ["a style where a chart is wanted", '{"palette": ["#112233"]}', "That is a style, not a chart"],
  ])("%s", async (_name, text, said) => {
    installHost([makeSlide("s1")]);
    await bootPane();
    box().value = text;
    await settle("json-import");
    expect(note()).toContain(said);
    $("json-export").click();
    expect(note(), "the red note about the old text").not.toContain(said);
  });

  it("the pane's own style text, refused by Import, loses its red note at the next Export current (nothing is replaced, so nothing else is said)", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    box().value = JSON.stringify({ palette: ["#112233", "#445566"] });
    await settle("style-import");
    $("style-export").click();
    await settle("json-import");
    expect(note()).toContain("That is a style, not a chart");
    $("json-export").click();
    expect(note()).toBe("");
  });

  it("CONTROL: the red note stands while nothing rewrites the box", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    box().value = "{ nope";
    await settle("json-import");
    expect(note()).toContain("Invalid JSON");
  });
});

describe("Import style failing is about the box too", () => {
  it("Export current takes the failure away", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    box().value = '{"palette": "Blues", "fontSize": 12}';
    await settle("style-import");
    expect(note()).toMatch(/Style import failed|could not be used/);
    $("json-export").click();
    expect(note()).not.toMatch(/Style import failed|could not be used/);
  });
});

describe("Save style to deck", () => {
  const importStyle = async (style: unknown) => {
    box().value = JSON.stringify(style);
    await settle("style-import");
  };
  it("says the host refused, not that it lacks API 1.7, and reads what the deck holds", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importStyle({ palette: ["#112233", "#445566"] });
    faults.refuseCustomXmlWrites = true;
    await settle("style-to-deck");
    expect(note()).toBe("Could not save the style into this deck. Try again.");
    expect(note()).not.toMatch(/API 1\.7/);
    const { styleSources } = await import("../src/taskpane/pane-state");
    expect(styleSources.deck, "the pane does not claim the deck holds the style").toBeFalsy();
  });

  it("a refused write leaves the deck's old style where it was", async () => {
    installHost([makeSlide("s1")]);
    const R = await import("../src/render/powerpoint");
    expect(await R.writeDeckStyle({ palette: ["#111111"] })).toBe(true);
    faults.refuseCustomXmlWrites = true;
    const answer = await R.writeDeckStyleWithReason({ palette: ["#222222"] });
    expect(answer).toEqual({ saved: false });
    faults.refuseCustomXmlWrites = false;
    expect(await R.readDeckStyle()).toEqual({ palette: ["#111111"] });
  });

  it("a write that never answered is not called refused", async () => {
    installHost([makeSlide("s1")]);
    const R = await import("../src/render/powerpoint");
    R._setReadbackTimeoutForTest(15);
    stallSyncOn.add(trips.syncs + 2);
    try {
      expect(await R.writeDeckStyleWithReason({ palette: ["#222222"] })).toEqual({ saved: false, unanswered: true });
    } finally {
      R._setReadbackTimeoutForTest(90_000);
      stallSyncOn.clear();
    }
  });

  it("says a host below API 1.7 is that, and a refused write is not", async () => {
    installHost([makeSlide("s1")], [], undefined, (v) => Number(v) < 1.7);
    const R = await import("../src/render/powerpoint");
    expect(await R.writeDeckStyleWithReason({ fontSize: 12 })).toEqual({ saved: false, unsupported: true });
    installHost([makeSlide("s1")]);
    expect(await R.writeDeckStyleWithReason({ fontSize: 12 })).toEqual({ saved: true });
  });

  it("the pane says it needs API 1.7 only on a host below it", async () => {
    installHost([makeSlide("s1")], [], undefined, (v) => Number(v) < 1.7);
    await bootPane();
    await importStyle({ palette: ["#112233", "#445566"] });
    await settle("style-to-deck");
    expect(note()).toBe("This host cannot store a deck style (needs PowerPoint API 1.7).");
  });

  it("says a palette past what a deck holds was cut, as the import does", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const palette = Array.from({ length: 60 }, (_, i) => `#${(i + 16).toString(16).padStart(2, "0")}3355`);
    await importStyle({ palette });
    await settle("style-to-deck");
    expect(note()).toContain("Style saved into this deck");
    expect(note()).toMatch(/Its palette of 60 colours was cut to the first 48, which is what a deck style holds\./);
  });

  it("CONTROL: a palette within the limit says nothing of cutting", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importStyle({ palette: ["#112233", "#445566"] });
    await settle("style-to-deck");
    expect(note()).toBe("Style saved into this deck — it travels with the file.");
  });
});

describe("what an edit does is said by the Auto-update box", () => {
  it("swaps a standing 'Chart loaded' note when the box is unticked and ticked", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { note: say, inPlaceNote } = await Promise.resolve(await import("../src/taskpane/status")).then((m) => ({
      note: m.note,
      inPlaceNote: m.inPlaceNote,
    }));
    const auto = $<HTMLInputElement>("auto-update");
    auto.checked = true;
    say(inPlaceNote("loaded"), "ok");
    expect(note()).toBe("Chart loaded — edits will update it in place.");
    auto.checked = false;
    auto.dispatchEvent(new Event("change"));
    expect(note()).toBe("Chart loaded — press Update chart to change it on the slide.");
    auto.checked = true;
    auto.dispatchEvent(new Event("change"));
    expect(note()).toBe("Chart loaded — edits will update it in place.");
  });

  it("does the same for the Explode sentence, and leaves any other note alone", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { note: say, inPlaceNote } = await import("../src/taskpane/status");
    const auto = $<HTMLInputElement>("auto-update");
    auto.checked = false;
    say(inPlaceNote("exploded"), "ok");
    expect(note()).toBe("Exploded to native shapes — press Update chart to change them on the slide.");
    auto.checked = true;
    auto.dispatchEvent(new Event("change"));
    expect(note()).toBe("Exploded to native shapes — edits now update them in place.");
    say("Done.", "ok");
    auto.checked = false;
    auto.dispatchEvent(new Event("change"));
    expect(note()).toBe("Done.");
  });
});

describe("shortcuts are worded for the host", () => {
  it("says Cmd+Z and Cmd-click on a Mac, Ctrl on a PC, from the one catalogue entry", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { t } = await import("../src/taskpane/i18n");
    const office = (globalThis as unknown as { Office: { context: { platform?: string } } }).Office;
    const was = office.context.platform;
    try {
      office.context.platform = "PC";
      expect(t("Press Undo (Ctrl+Z) to bring the picture back, then check the slide.")).toContain("Ctrl+Z");
      office.context.platform = "Mac";
      expect(t("Press Undo (Ctrl+Z) to bring the picture back, then check the slide.")).toContain("Cmd+Z");
      expect(t("Press Undo (Ctrl+Z) to bring the picture back, then check the slide.")).not.toContain("Ctrl");
    } finally {
      office.context.platform = was;
    }
  });
});

describe("names of controls in notes are the names on the buttons", () => {
  it("says Update chart, Export current and one spelling of Insert as picture", () => {
    const source = readFileSync("src/taskpane/failed-draw.ts", "utf8");
    expect(source).toContain("Press Update chart again");
    expect(source).not.toMatch(/Press Update again/);
    expect(readFileSync("src/taskpane/export-io.ts", "utf8")).toContain(
      "Export current replaced what was in the JSON box.",
    );
    expect(html).toMatch(/> Insert as picture\s*<\/label/);
    expect(html).toContain('id="slow-offer-picture" hidden>Insert as picture<');
    expect(html.replace(/\s+/g, " ")).toMatch(
      /id="render-image-hint" hidden> Insert one picture[^<]*not editable in PowerPoint itself \(edit it here in the pane\)/,
    );
  });
});

describe("the pane's ordinary button look reaches the offer's and Undo delete's buttons", () => {
  it("is in the rules that style the other buttons", () => {
    for (const rule of [".slow-offer-row button", ".template-undo button"]) {
      expect(css, rule).toMatch(new RegExp(`^${rule.replace(".", "\\.")}[,\\s{]`, "m"));
      expect(css, `${rule}:hover`).toContain(`${rule}:hover`);
      expect(css, `${rule}:focus-visible`).toContain(`${rule}:focus-visible`);
    }
  });
  it("the empty-steps hint uses the code text colour, and the empty rule is gone", () => {
    expect(css).toMatch(/\.steps:empty::before \{[^}]*color: var\(--ink-2\)/);
    expect(css).not.toMatch(/details\.acc \{\s*\}/);
  });
});

describe("accessible names", () => {
  it("the CAGR boxes are named like the difference arrow's, the JSON box says what it takes, each card is a group named by its heading", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    expect(document.querySelector('[aria-label="CAGR arrow from category"]')).not.toBeNull();
    expect(document.querySelector('[aria-label="CAGR arrow to category"]')).not.toBeNull();
    expect(box().getAttribute("aria-label")).toBe("Chart or style JSON");
    expect(html).toContain(">Highlight (0 = none)");
    const cards = [...document.querySelectorAll<HTMLElement>(".el-card")];
    expect(cards.length).toBeGreaterThan(0);
    for (const c of cards) {
      expect(c.getAttribute("role")).toBe("group");
      const heading = document.getElementById(c.getAttribute("aria-labelledby") ?? "");
      expect(heading?.textContent?.trim(), c.outerHTML.slice(0, 60)).toBeTruthy();
    }
  });
});
