// @vitest-environment jsdom
import { readFileSync } from "node:fs";
import { describe, expect, it, vi } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, exportCfg } from "./helpers/pane-boot";

/** A button pressed while another action runs waits for its turn: what it reads, what it says and what it locks. */

const said = () => $("host-note").textContent ?? "";
const settle = () => new Promise((r) => setTimeout(r, 0));

async function pane() {
  installHost([makeSlide("s1")]);
  await bootPane();
  const { createGuard } = await import("../src/taskpane/action-guard");
  const insert = document.createElement("button");
  const guard = createGuard(insert);
  let end!: (err?: Error) => void;
  const held = new Promise<void>((resolve, reject) => (end = (err) => (err ? reject(err) : resolve())));
  return { guard, insert, held, end };
}

describe("an action that waits for the one before it", () => {
  it("says that it waits, and works on its own note with Insert locked when its turn comes", async () => {
    const { guard, insert, held, end } = await pane();
    const { note } = await import("../src/taskpane/status");
    const first = guard(async () => {
      await held;
      note("Updated the chart.", "ok");
    })();
    let during = "";
    let locked = false;
    const second = guard(async () => {
      during = said();
      locked = insert.disabled;
    })();
    await settle();
    expect(said()).toBe("Waiting for the action before this one to finish.");
    end();
    await Promise.all([first, second]);
    expect(during).toBe("Working…");
    expect(locked).toBe(true);
    expect(said()).toBe("Done.");
    expect(insert.disabled).toBe(false);
  });

  it("asks for the answer the one before it waits for", async () => {
    const { guard, held, end } = await pane();
    const { whileUserDecides } = await import("../src/taskpane/status");
    const first = guard(() => whileUserDecides(held))();
    const second = guard(async () => {})();
    await settle();
    expect(said()).toBe("Answer the question below first. This action starts after it.");
    end();
    await Promise.all([first, second]);
    expect(said()).toBe("Done.");
  });

  it("ends with the error the one before it ended on", async () => {
    const { guard, held, end } = await pane();
    const first = guard(() => held)();
    const second = guard(async () => {})();
    await settle();
    end(new Error("the slide is locked"));
    await Promise.all([first, second]);
    expect(said()).toMatch(/^Done\. The action before it: Failed: .*the slide is locked/);
    expect($("host-note").className).toContain("status-err");
  });
});

describe("the buttons that read or write the deck's style", () => {
  it.each(["style-to-deck", "style-from-deck"])("%s waits for the action before it, and says so", async (id) => {
    installHost([makeSlide("s1")]);
    await bootPane();
    ($("insert") as HTMLButtonElement).click();
    $(id).click();
    expect(said()).toBe("Waiting for the action before this one to finish.");
  });

  it("the deck gets the style that was in force at the press", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { inWriteTurn } = await import("../src/taskpane/write-turn");
    const { styleSources } = await import("../src/taskpane/pane-state");
    let end!: () => void;
    const ahead = inWriteTurn(() => new Promise<void>((resolve) => (end = resolve)));
    await settle();
    const take = (palette: string[]) => {
      ($("json-io") as HTMLTextAreaElement).value = JSON.stringify({ palette });
      $("style-import").click();
    };
    take(["#111111"]);
    $("style-to-deck").click();
    take(["#222222"]);
    end();
    await ahead;
    await inWriteTurn(async () => {});
    expect(styleSources.deck?.palette).toEqual(["#111111"]);
    expect(exportCfg().style.palette).toEqual(["#222222"]);
  });

  it("the deck's theme is not picked for a chart that was opened meanwhile", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { state, styleSources } = await import("../src/taskpane/pane-state");
    const slide = { themeColorScheme: { getThemeColor: () => ({ value: "#2a78d6" }) } };
    const context = {
      presentation: { getSelectedSlides: () => ({ getItemAt: () => slide }) },
      sync: async () => {},
    };
    vi.spyOn(PowerPoint, "run").mockImplementationOnce((async (cb: (c: unknown) => unknown) => cb(context)) as never);
    $("style-deck-theme").click();
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(sampleConfig("line"));
    $("json-import").click();
    for (let i = 0; i < 200 && !styleSources.theme; i++) await new Promise((r) => setTimeout(r, 5));
    await settle();
    expect(styleSources.theme).toBeTruthy();
    expect(state.paletteName).not.toBe("Theme");
    const offered = [...document.querySelectorAll<HTMLOptionElement>('[aria-label="Palette"] option')].map(
      (o) => o.value,
    );
    expect(offered).toContain("Theme");
  });

  it("picks the deck's theme as the Palette box does: the chart's own colours and their entry go", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { state } = await import("../src/taskpane/pane-state");
    $<HTMLTextAreaElement>("json-io").value = JSON.stringify({
      ...sampleConfig("stacked"),
      style: { palette: ["#111111", "#222222"] },
    });
    $("json-import").click();
    await settle();
    const box = document.querySelector<HTMLSelectElement>('[aria-label="Palette"]')!;
    const own = box.value;
    const slide = { themeColorScheme: { getThemeColor: () => ({ value: "#2a78d6" }) } };
    const context = { presentation: { getSelectedSlides: () => ({ getItemAt: () => slide }) }, sync: async () => {} };
    vi.spyOn(PowerPoint, "run").mockImplementationOnce((async (cb: (c: unknown) => unknown) => cb(context)) as never);
    $("style-deck-theme").click();
    for (let i = 0; i < 200 && state.paletteName !== "Theme"; i++) await new Promise((r) => setTimeout(r, 5));
    expect(box.value).toBe("Theme");
    expect(state.style?.palette).toBeUndefined();
    expect([...box.options].map((o) => o.value)).not.toContain(own);
  });
});

describe("a button's boxes are read when it is pressed", () => {
  it("an element is the one that stood in the box, not the one typed while it waited", async () => {
    const slide = makeSlide("s1");
    installHost([slide]);
    await bootPane();
    const { inWriteTurn } = await import("../src/taskpane/write-turn");
    let end!: () => void;
    const held = new Promise<void>((resolve) => (end = resolve));
    const ahead = inWriteTurn(() => held);
    const value = $("kpi-value") as HTMLInputElement;
    value.value = "At the press";
    $("kpi-insert").click();
    value.value = "Typed later";
    end();
    await ahead;
    await inWriteTurn(async () => {});
    const drawn = (slide.created as { text?: string }[]).map((s) => s.text);
    expect(drawn).toContain("At the press");
    expect(drawn).not.toContain("Typed later");
  });

  it("a process flow takes the style of the press", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { state } = await import("../src/taskpane/pane-state");
    const { flowScene, flowTyped } = await import("../src/taskpane/elements-ui");
    ($("flow-steps") as HTMLInputElement).value = "One, Two, Three";
    state.style = { background: "#c3c2b7" };
    const typed = flowTyped();
    const before = JSON.stringify(flowScene({ width: 480 }, typed));
    state.style = { background: "#ffffff" };
    expect(JSON.stringify(flowScene({ width: 480 }, typed))).toBe(before);
    expect(JSON.stringify(flowScene())).not.toBe(before);
  });

  it("no guarded action reads a box itself", () => {
    // Every handler with a box of its own takes it from `atPress`; one that reads the pane inside its turn reads what was typed since.
    for (const file of ["src/taskpane/element-inserts.ts"]) {
      const src = readFileSync(file, "utf8");
      const handlers = src.split(/guard\(\s*async \(/).slice(1);
      expect(handlers.length).toBeGreaterThan(1);
      for (const h of handlers) {
        const body = h.slice(0, h.search(/\n {4,6}(?:\},|\}\),)/));
        expect(body).not.toMatch(
          /tableCells\(|flowTyped\(|agendaChapters\(|agendaDroppedCount\(|mergedStyle\(|\)\.value|\.checked/,
        );
      }
    }
  });
});
