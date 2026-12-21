// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { _setSelectionTimeoutForTest } from "../src/render/host-timing";
import { deadlinesFired, lastLateSync, onLateSync } from "../src/render/host-deadline";
import { slideHoldsOnlyChart } from "../src/render/powerpoint";
import { installHost, makeSlide } from "./helpers/office-host";

type Host = { run: (f: unknown) => Promise<unknown> };
const host = () => (globalThis as unknown as { PowerPoint: Host }).PowerPoint;
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

afterEach(() => {
  vi.unstubAllGlobals();
  _setSelectionTimeoutForTest(4_000);
  onLateSync(() => undefined);
});

describe("a slide listing that answers after its deadline is recorded, not shown in red", () => {
  it("the swap gate's late listing raises no late-answer note but is still recorded", async () => {
    installHost([makeSlide("s1")]);
    _setSelectionTimeoutForTest(50);
    const real = host().run.bind(host());
    host().run = (f: unknown) => sleep(200).then(() => real(f));
    const msgs: string[] = [];
    onLateSync((m) => msgs.push(m));
    const fired = deadlinesFired;
    expect(await slideHoldsOnlyChart("s1", { shapeId: "none" })).toBe(false);
    await sleep(600);
    expect(msgs).toEqual([]);
    expect(deadlinesFired).toBeGreaterThan(fired);
    expect(lastLateSync).toMatch(/listing a slide's shapes/);
  }, 20000);
});
