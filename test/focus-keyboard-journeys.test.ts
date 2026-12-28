// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { bootPane, sleep, $, selectionListener } from "./helpers/pane-boot";
import { installHost, makeSlide, makeShape } from "./helpers/office-host";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { canTakeFocus } from "../src/taskpane/focus";

/**
 * A keyboard user must never be dropped to the top of the page.
 *
 * Three flows hid the control that held focus (saving a template, answering the
 * slow-insert question, the selection banner's "Edit it"), and the question
 * opened without taking focus into itself while sitting BEFORE Insert in the page.
 * A browser does not move focus off a hidden element, so every check here is
 * "is the focused element one a browser would still give focus to".
 */
afterAll(async () => {
  await sleep(250);
});

const usableFocus = () => document.activeElement !== document.body && canTakeFocus(document.activeElement);
const id = () => (document.activeElement as HTMLElement | null)?.id || document.activeElement?.tagName;

function crowdedSlide() {
  const s1 = makeSlide("s1");
  for (let i = 0; i < 80; i++)
    s1.created.push(
      makeShape("geometricShape", "rectangle", {
        left: 40 + (i % 4) * 120,
        top: 70 + Math.floor(i / 4) * 20,
        width: 110,
        height: 18,
      }) as any,
    );
  return s1;
}
const waitForOffer = async () => {
  for (let i = 0; i < 150 && $("slow-offer").hidden; i++) await sleep(20);
  expect($("slow-offer").hidden, "the offer opened").toBe(false);
};
const waitForRunEnd = async () => {
  for (let i = 0; i < 300 && ($("insert") as HTMLButtonElement).disabled; i++) await sleep(20);
  await sleep(30);
};

describe("template name row", () => {
  it("suggests the chart type's own name for a chart without a title", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { state } = await import("../src/taskpane/pane-state");
    Object.assign(state, { title: "", kind: "stacked100" });
    $("template-save").click();
    await sleep(10);
    expect($<HTMLInputElement>("template-name").value).toBe("100%");
  });
  it("Save by keyboard returns focus to the Save-as-template button", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    $("template-save").focus();
    $("template-save").click();
    await sleep(10);
    expect(document.activeElement).toBe($("template-name"));
    $<HTMLInputElement>("template-name").value = "Kb";
    $("template-name-ok").focus();
    $("template-name-ok").click();
    await sleep(20);
    expect($("template-name-row").hidden).toBe(true);
    expect(id()).toBe("template-save");
  });
  // Seen in a real browser and not in jsdom, which gives a key no default action: focus moved to the button while Enter
  // was going down, the browser gave that Enter to the button, and the name row opened again over a saved template.
  it.each(["Enter", "Escape"])(
    "uses up the %s that answers, so the button it returns to is not pressed",
    async (key) => {
      installHost([makeSlide("s1")]);
      await bootPane();
      $("template-save").click();
      await sleep(10);
      const typed = new KeyboardEvent("keydown", { key: "a", bubbles: true, cancelable: true });
      $("template-name").dispatchEvent(typed);
      expect(typed.defaultPrevented, "an ordinary letter is not swallowed").toBe(false);
      const e = new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true });
      $("template-name").dispatchEvent(e);
      await sleep(20);
      expect(id()).toBe("template-save");
      expect(e.defaultPrevented, "the browser would press the button with the same key").toBe(true);
    },
  );
  it("Escape and Cancel return it too", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    $("template-save").click();
    await sleep(10);
    $("template-name").dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    await sleep(20);
    expect(id()).toBe("template-save");
    $("template-save").click();
    await sleep(10);
    $("template-name-cancel").focus();
    $("template-name-cancel").click();
    await sleep(20);
    expect(id()).toBe("template-save");
  });
  it("control: focus the person has moved elsewhere stays there", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    $("template-save").click();
    await sleep(10);
    $("chart-title").focus();
    $("template-name-ok").click(); // answered by a click that did not move focus
    await sleep(20);
    expect(id()).toBe("chart-title");
  });
});

describe("the slow-insert question", () => {
  it("takes focus when Insert was pressed, and gives it back to a usable control when answered", async () => {
    installHost([crowdedSlide()]);
    await bootPane();
    $("insert").focus();
    $("insert").click();
    await waitForOffer();
    expect(id(), "focus moved into the question").toBe("slow-offer-own");
    $("slow-offer-here").focus();
    $("slow-offer-here").click();
    expect($("slow-offer").hidden).toBe(true);
    expect(usableFocus(), "after answering, focus is on " + id()).toBe(true);
    await waitForRunEnd();
    expect(id(), "after the run the keyboard user is back on Insert").toBe("insert");
  });
  it("Stop returns focus to a usable control", async () => {
    installHost([crowdedSlide()]);
    await bootPane();
    $("insert").focus();
    $("insert").click();
    await waitForOffer();
    $("status-stop").click();
    await sleep(60);
    expect($("slow-offer").hidden).toBe(true);
    expect(usableFocus(), "active " + id()).toBe(true);
    await waitForRunEnd();
    expect(usableFocus(), "active " + id()).toBe(true);
  });
  it("control: focus moved into the datasheet during the wait stays there", async () => {
    installHost([crowdedSlide()]);
    await bootPane();
    $("insert").focus();
    $("insert").click();
    const cell = document.querySelector<HTMLInputElement>("#datasheet input[data-row='1'][data-col='1']")!;
    cell.focus();
    await waitForOffer();
    expect(document.activeElement, "the question did not take focus from the cell").toBe(cell);
    $("slow-offer-here").click();
    await sleep(20);
    expect(document.activeElement, "answering did not either").toBe(cell);
    await waitForRunEnd();
    expect(document.activeElement).toBe(cell);
  });
  it("control: a mouse-only press (focus never moved) leaves focus alone", async () => {
    installHost([crowdedSlide()]);
    await bootPane();
    ($("insert") as HTMLButtonElement).blur();
    $("insert").click();
    await waitForOffer();
    expect(document.activeElement === $("slow-offer-own")).toBe(false);
    $("slow-offer-here").click();
    await waitForRunEnd();
  });
});

describe("the selection banner", () => {
  it("Edit it by keyboard leaves focus on a control that is still there", async () => {
    const slides = [makeSlide("s1")];
    const ctx: any = installHost(slides);
    const renderer = await import("../src/render/powerpoint");
    const cfg: any = sampleConfig("clustered");
    const target: any = await renderer.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
    });
    await bootPane();
    ctx.presentation.setSelectedSlides(["s1"]);
    slides[0].setSelectedShapes([target.shapeId]);
    void selectionListener?.();
    await sleep(200);
    expect($("selection-banner").style.display, "banner shown").not.toBe("none");
    $("selection-banner-load").focus();
    $("selection-banner-load").click();
    await sleep(300);
    expect($("selection-banner").style.display).toBe("none");
    expect(usableFocus(), "active " + id()).toBe(true);
  });
});

describe("the Stop button", () => {
  it("hands focus on when the run it belongs to ends", async () => {
    installHost([crowdedSlide()]);
    await bootPane();
    $("insert").click();
    await waitForOffer();
    $("status-stop").focus();
    $("status-stop").click();
    await waitForRunEnd();
    await sleep(100);
    expect(usableFocus(), "active " + id()).toBe(true);
  });
});
