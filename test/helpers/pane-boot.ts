import { vi } from "vitest";
import { readFileSync } from "fs";

/** Shared boot for DOM-level pane tests (jsdom): load taskpane.html, import the app, wait for it to be ready. */
export const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;
export const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

export let selectionListener: (() => unknown) | null = null;

/**
 * `seedStorage` runs after the browser storage is cleared and before the pane loads: what a returning user already has stored.
 * `search` is the query the pane is opened with (the ribbon's `?tab=elements&el=harvey`).
 */
export async function bootPane(seedStorage?: () => void, search = ""): Promise<void> {
  const O = (globalThis as any).Office;
  O.onReady = (cb: () => void) => cb();
  O.PlatformType = { OfficeOnline: "OfficeOnline", PC: "PC", Mac: "Mac" };
  O.context.displayLanguage = "en-US";
  O.context.diagnostics = { platform: "PC" };
  selectionListener = null;
  const orig = O.context.document.addHandlerAsync;
  O.context.document.addHandlerAsync = (type: string, h: () => unknown) => {
    selectionListener = h;
    return orig(type, h);
  };
  try {
    window.localStorage.clear();
  } catch {
    /* no storage */
  }
  seedStorage?.();
  window.history.replaceState({}, "", `/taskpane.html${search}`);
  const parsed = new DOMParser().parseFromString(readFileSync("src/taskpane/taskpane.html", "utf8"), "text/html");
  parsed.querySelectorAll("script").forEach((s) => s.remove());
  document.body.innerHTML = parsed.body.innerHTML;
  vi.resetModules();
  const app = await import("../../src/taskpane/app");
  await app.harnessReady;
  await sleep(20);
}

/** Paste a config (or any text) into the JSON box and press Import. */
export async function importText(text: string): Promise<void> {
  ($("json-io") as HTMLTextAreaElement).value = text;
  $("json-import").click();
  await sleep(150);
}
export const importConfig = (c: unknown) => importText(JSON.stringify(c));

export const optionLabel = (text: string): HTMLLabelElement =>
  [...document.querySelectorAll<HTMLLabelElement>("#options label, #options div.wide")].find((l) =>
    l.textContent!.startsWith(text),
  )!;
export const typeInto = async (el: HTMLInputElement, value: string) => {
  el.value = value;
  el.dispatchEvent(new Event("input", { bubbles: true }));
  await sleep(120);
};
export const exportCfg = (): any => {
  $("json-export").click();
  return JSON.parse(($("json-io") as HTMLTextAreaElement).value);
};
