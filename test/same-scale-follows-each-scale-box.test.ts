// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { EditTarget } from "../src/render/powerpoint";
import { bootPane, sleep, $ } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

const chart = (values: number[]): ChartConfig => ({
  kind: "clustered",
  width: 480,
  height: 320,
  title: `T${values.join("-")}`,
  data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
});

afterAll(async () => {
  await sleep(200);
});

describe("Same scale while the pane holds a half-typed scale", () => {
  /** One number typed and not pushed kept BOTH boxes, so the next Update wrote the old other end back over the new scale. */
  it("keeps the typed end and takes over the other one", async () => {
    installHost([makeSlide("s1"), makeSlide("s2")]);
    const renderer = await import("../src/render/powerpoint");
    const targets: EditTarget[] = [];
    for (const [i, cfg] of [chart([60, 70]), chart([80, 50])].entries())
      targets.push(
        (await renderer.insertSceneIntoSlide(buildChart(cfg), {
          tagData: JSON.stringify(cfg),
          slideId: `s${i + 1}`,
        })) as unknown as EditTarget,
      );
    await bootPane();
    const { applyConfig } = await import("../src/taskpane/apply-config");
    const { state } = await import("../src/taskpane/pane-state");
    applyConfig(chart([60, 70]), targets[0]);
    state.scaleMin = "5";
    $("same-scale").click();
    const note = () => document.getElementById("host-note")?.textContent ?? "";
    for (let i = 0; i < 200 && !/Same scale applied|could not|Failed/i.test(note()); i++) await sleep(25);
    expect(note()).toContain("Same scale applied to 2 charts (max 80).");
    expect([state.scaleMin, state.scaleMax]).toEqual(["5", "80"]);
  });

  it("an undo step follows the same rule", async () => {
    const { recordChartSwap, teachHeld, resetHistory, undoStep } = await import("../src/taskpane/history");
    const at = { slideId: "s1", shapeId: "a", left: 0, top: 0 };
    resetHistory();
    const held = (scale: ChartConfig["scale"]) => ({ json: JSON.stringify({ ...chart([1, 2]), scale }), target: at });
    recordChartSwap(held({ min: 5 }) as never, held(undefined) as never);
    const size = { width: 400, height: 260 };
    teachHeld(at, size, { ...size, scale: { min: 0, max: 80 } });
    expect(JSON.stringify(undoStep())).toContain(JSON.stringify(JSON.stringify({ min: 5, max: 80 })).slice(1, -1));
  });
});

it("the crash record keeps the host's answer sheet however many scenarios follow it", async () => {
  const log = await import("../src/taskpane/crashlog");
  log._resetCrashLogForTest();
  window.localStorage.clear();
  log.beginCrashLog({ build: "abc1234", host: "web", label: "self-test" });
  log.recordCrashFinding("hostAnswers", { yes: 1 });
  for (let i = 0; i < 60; i++) log.recordCrashFinding(`selftest:s${i}`, { ok: true });
  log.flushCrashLog();
  log._resetCrashLogForTest();
  const keys = (log.recoverCrashLog()?.findings ?? []).map((f) => f.key);
  expect(keys[0]).toBe("hostAnswers");
  expect(keys.at(-1)).toBe("selftest:s59");
});
