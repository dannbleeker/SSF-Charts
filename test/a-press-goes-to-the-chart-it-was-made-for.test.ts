// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { insertSceneIntoSlide } from "../src/render/powerpoint";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep, typeInto } from "./helpers/pane-boot";

/** Update pressed while another write runs is about the chart in the pane at the press, whatever the pane holds when its turn comes. */

afterEach(() => vi.restoreAllMocks());

const x: ChartConfig = {
  kind: "stacked",
  title: "X",
  width: 400,
  height: 260,
  data: { categories: ["A", "B"], series: [{ name: "S", values: [3, 4] }] },
};
const said = () => $("host-note").textContent ?? "";
const textsOn = (slide: any): string => JSON.stringify((slide.shapes.items as { text?: string }[]).map((s) => s.text));

/** The pane with chart X on slide 1 and the write queue held by something else. */
async function heldPane() {
  const slides = [makeSlide("s1"), makeSlide("s2")];
  const ctx: any = installHost(slides);
  const drawn: any = await insertSceneIntoSlide(buildChart(x), { tagData: JSON.stringify(x), slideId: "s1" });
  await bootPane();
  ctx.presentation.setSelectedSlides(["s1"]);
  slides[0].setSelectedShapes([drawn.shapeId]);
  $("load-selection").click();
  await vi.waitFor(() => expect($("insert").textContent).toBe("Update chart"), { timeout: 5000 });
  const { inWriteTurn } = await import("../src/taskpane/write-turn");
  const { state } = await import("../src/taskpane/pane-state");
  let end!: () => void;
  const write = inWriteTurn(() => new Promise<void>((r) => (end = r)));
  return { slides, state, end, write };
}

describe("an Update that waits", () => {
  it("writes the chart it was pressed for when the pane has gone to another", async () => {
    const { slides, state, end, write } = await heldPane();
    const held = state.editTarget;
    expect(held).not.toBeNull();
    await typeInto($("chart-title"), "X edited");
    $("insert").click();
    await sleep(20);
    expect(said()).toContain("Waiting for the action before this one");
    state.editTarget = { ...held!, slideId: "s2", shapeId: "another" };
    state.title = "Y";
    end();
    await write;
    await vi.waitFor(() => expect(said()).toContain("Done."), { timeout: 20000 });
    expect(textsOn(slides[0])).toContain("X edited");
    expect(textsOn(slides[0])).not.toContain('"Y"');
    expect(state.editTarget?.shapeId, "the pane keeps the chart it went to").toBe("another");
  }, 60000);

  it("takes the edits typed since when the pane still holds the chart", async () => {
    const { slides, end, write } = await heldPane();
    await typeInto($("chart-title"), "X one");
    $("insert").click();
    await sleep(20);
    await typeInto($("chart-title"), "X two");
    end();
    await write;
    await vi.waitFor(() => expect(said()).toContain("Done."), { timeout: 20000 });
    expect(textsOn(slides[0])).toContain("X two");
  }, 60000);
});

describe("an edit that waits for Auto-update", () => {
  const armed = async () => {
    const pane = await heldPane();
    const { autoUpdateArmed } = await import("../src/taskpane/auto-update");
    ($("auto-update") as HTMLInputElement).checked = true;
    await typeInto($("chart-title"), "X edited");
    await vi.waitFor(() => expect(autoUpdateArmed()).toBe(true), { timeout: 800, interval: 5 });
    const { applyConfig } = await import("../src/taskpane/apply-config");
    return { ...pane, applyConfig };
  };

  it("goes to the slide when the pane goes to another chart first", async () => {
    const { slides, state, end, write, applyConfig } = await armed();
    applyConfig({ ...x, title: "Y" }, { ...state.editTarget!, slideId: "s2", shapeId: "another" });
    end();
    await write;
    await vi.waitFor(() => expect(textsOn(slides[0])).toContain("X edited"), { timeout: 20000 });
    expect(state.title).toBe("Y");
    expect(state.editTarget?.shapeId).toBe("another");
  }, 60000);

  it("is not pushed when the same chart is read again", async () => {
    const { slides, state, end, write, applyConfig } = await armed();
    applyConfig(x, state.editTarget);
    end();
    await write;
    await sleep(1200);
    expect(textsOn(slides[0])).not.toContain("X edited");
  }, 60000);
});

describe("the action after a failed one", () => {
  it("says an auto-update's failure, which came while it waited", async () => {
    const { state } = await heldPane().then(async (p) => {
      p.end();
      await p.write;
      return p;
    });
    const chartInfo = await import("../src/taskpane/chart-picture");
    vi.spyOn(chartInfo, "chartPicture").mockImplementation(async () => {
      await sleep(300);
      throw new Error("the slide is locked");
    });
    const { createGuard } = await import("../src/taskpane/action-guard");
    ($("auto-update") as HTMLInputElement).checked = true;
    await typeInto($("chart-title"), "X pushed");
    expect(state.editTarget).not.toBeNull();
    const { writeInFlight } = await import("../src/taskpane/write-turn");
    await vi.waitFor(() => expect(writeInFlight()).toBe(true), { timeout: 5000, interval: 5 });
    const { note } = await import("../src/taskpane/status");
    await createGuard(document.createElement("button"))(async () => note("Inserted the table.", "ok"))();
    expect(said()).toContain("Inserted the table. The action before it: Auto-update failed:");
  }, 60000);

  it("says it once when several wait behind it", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { createGuard } = await import("../src/taskpane/action-guard");
    const guard = createGuard(document.createElement("button"));
    const runs = [
      guard(async () => {
        await sleep(20);
        throw new Error("the slide is locked");
      })(),
      guard(async () => {})(),
      guard(async () => {})(),
    ];
    await Promise.all(runs);
    expect(said().match(/The action before it/g)).toHaveLength(1);
    expect(said()).toContain("the slide is locked");
  }, 60000);

  it("gives focus back to the button that was pressed last", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { createGuard } = await import("../src/taskpane/action-guard");
    const guard = createGuard(document.createElement("button"));
    const ends: (() => void)[] = [];
    const [a, b] = ["a", "b"].map((name) => {
      const button = document.createElement("button");
      button.id = name;
      document.body.append(button);
      button.addEventListener("click", guard(() => new Promise<void>((r) => ends.push(r))) as EventListener);
      return button;
    });
    for (const button of [a, b]) {
      button.focus();
      button.click();
      // jsdom leaves focus on a disabled button; a browser lets it fall to the page.
      button.disabled = false;
      button.blur();
      button.disabled = true;
    }
    ends[0]();
    await sleep(30);
    expect(document.activeElement).not.toBe(a);
    ends[1]();
    await sleep(30);
    expect(document.activeElement).toBe(b);
  }, 60000);
});
