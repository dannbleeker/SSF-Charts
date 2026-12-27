// @vitest-environment jsdom
import { beforeAll, describe, expect, it, vi } from "vitest";

/**
 * Two Generate presses overlap when Excel answers the first slowly: the older run must not write its JSON or its note over the
 * newer one's, nor a failure of its own, and Copy hands on what the newer run wrote.
 */
const gates: Array<() => void> = [];
const runs: Array<{ values: unknown }> = [];
beforeAll(async () => {
  document.body.innerHTML = `<select id="kind"><option value="stacked">s</option></select><input id="title" value=""><input type="checkbox" id="transpose"><button id="generate"></button><button id="copy"></button><textarea id="output"></textarea><p id="note"></p>`;
  vi.stubGlobal("Office", { onReady: (cb: () => void) => cb(), context: { host: "Excel" } });
  vi.stubGlobal("Excel", {
    run: async (cb: any) => {
      const mine = runs.shift()!;
      // Every sync of a run waits for its gate: the first press is the slow one.
      const gate = new Promise<void>((r) => gates.push(r));
      return cb({
        workbook: {
          getSelectedRange: () => ({
            load() {},
            get values() {
              return mine.values;
            },
            address: "Sheet1!A1:C3",
          }),
        },
        sync: () => gate,
      });
    },
  });
  await import("../src/excel/excel");
});

const out = () => (document.getElementById("output") as HTMLTextAreaElement).value;
const note = () => document.getElementById("note")!.textContent!;
const press = () => document.getElementById("generate")!.click();
const settle = () => new Promise((r) => setTimeout(r, 0));
const grid = (name: string) => [
  ["", "A", "B"],
  [name, 1, 2],
];

describe("overlapping Generate presses", () => {
  it("takes the last run's note away while the next one reads", async () => {
    document.getElementById("note")!.textContent = "Generated from Sheet1!A1:C3.";
    runs.push({ values: grid("NEW") });
    press();
    await settle();
    expect(out()).toBe("");
    expect(note()).toBe("Reading the selection…");
    document.getElementById("copy")!.click();
    expect(note()).toBe("Reading the selection…");
    gates.splice(0).forEach((open) => open());
    await settle();
    expect(note()).toContain("Generated from");
  });

  it("drops a run whose settings changed while Excel answered", async () => {
    runs.push({ values: grid("OLD") });
    const at = gates.length;
    press();
    await settle();
    document.getElementById("transpose")!.dispatchEvent(new Event("change"));
    gates[at]!();
    await settle();
    expect(out()).toBe("");
    expect(note()).toBe("The settings changed. Press Generate again.");
    gates.length = 0;
  });

  it("lets the older, slower run finish last without overwriting the newer one", async () => {
    runs.push({ values: grid("OLD") }, { values: grid("NEW") });
    press();
    await settle();
    press();
    await settle();
    gates[1]!();
    await settle();
    expect(out()).toContain('"NEW"');
    gates[0]!();
    await settle();
    expect(out()).toContain('"NEW"');
    expect(out()).not.toContain('"OLD"');
    expect(note()).toMatch(/^Generated/);
  });

  it("keeps a failure of the older run out of the newer run's note", async () => {
    gates.length = 0;
    runs.push({ values: null }, { values: grid("NEW") });
    press();
    await settle();
    press();
    await settle();
    gates[1]!();
    await settle();
    gates[0]!();
    await settle();
    expect(note()).toMatch(/^Generated/);
    expect(out()).toContain('"NEW"');
  });
});

describe("Copy while a newer Generate runs", () => {
  it("does not say Copied over the note of the Generate pressed since", async () => {
    let resolveWrite!: () => void;
    vi.stubGlobal("navigator", { clipboard: { writeText: () => new Promise<void>((r) => (resolveWrite = r)) } });
    gates.length = 0;
    runs.push({ values: grid("ONE") });
    press();
    await settle();
    gates[0]!();
    await settle();
    document.getElementById("copy")!.click();
    runs.push({ values: grid("TWO") });
    press();
    await settle();
    resolveWrite();
    await settle();
    expect(note()).not.toMatch(/^Copied/);
  });
});
