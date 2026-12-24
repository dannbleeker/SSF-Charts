// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * A stored template whose value is null, 0, "" or false was called "already deleted" by Delete, and could never be removed;
 * picking it did nothing, silently. It is a stored entry like any other: a pick says it is not a chart this pane can open, and
 * Delete removes it.
 */
afterAll(async () => {
  await sleep(250);
});
const TKEY = "ssf-charts-templates";

describe("a stored template that holds a falsy value", () => {
  it.each([["null"], ["0"], ['""'], ["false"]])(
    "%s: a pick says it will not open, and Delete removes it",
    async (raw) => {
      installHost([makeSlide("s1")]);
      await bootPane(() => window.localStorage.setItem(TKEY, `{"Odd":${raw}}`));
      const picker = $<HTMLSelectElement>("template-list");
      picker.value = "user:Odd";
      picker.dispatchEvent(new Event("change", { bubbles: true }));
      expect($("host-note").textContent).toMatch(/^That template is not a chart this pane can open: it holds /);
      expect(picker.value, "the entry stays selected, so Delete can act on it").toBe("user:Odd");
      $("template-delete").click();
      expect($("host-note").textContent).toMatch(/^Deleted template “Odd”/);
      expect(JSON.parse(window.localStorage.getItem(TKEY) ?? "{}")).toEqual({});
    },
  );
});
