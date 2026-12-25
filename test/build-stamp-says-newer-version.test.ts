// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";

/**
 * The pane header reads "SITE HAS abc1234 · …" in capitals when the deployed site is newer than the pane (nit 13). It says,
 * in plain words, that a newer version is available and to reopen the pane; the build ids stay in the tooltip.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  vi.resetModules();
  document.body.innerHTML = "";
});

async function stamp(running: string, live: unknown, ok = true): Promise<HTMLElement> {
  vi.stubGlobal("__BUILD_STAMP__", running);
  vi.stubGlobal(
    "fetch",
    vi.fn(async () => ({ ok, json: async () => ({ build: live }) })),
  );
  document.body.innerHTML = '<p id="build-stamp"></p>';
  const { wireBuildStamp } = await import("../src/taskpane/build-stamp");
  wireBuildStamp();
  await new Promise((r) => setTimeout(r, 20));
  return document.getElementById("build-stamp")!;
}

describe("the build line when the site has moved on", () => {
  it("says a newer version is available, in plain words, without the site's build id", async () => {
    const el = await stamp("abc1234 · built", "def5678 · built");
    expect(el.textContent).toBe("abc1234 · built — A newer version is available: reopen the pane");
    expect(el.textContent).not.toMatch(/SITE HAS|def5678/);
    expect(el.classList.contains("stale")).toBe(true);
    expect(el.title, "the id a bug report needs is in the tooltip").toContain("def5678 · built");
  });
  it("CONTROL: an up-to-date pane shows its own stamp only", async () => {
    const el = await stamp("abc1234", "abc1234");
    expect(el.textContent).toBe("abc1234");
    expect(el.classList.contains("stale")).toBe(false);
  });
  it("CONTROL: a site that cannot be read leaves the stamp alone", async () => {
    expect((await stamp("abc1234", "def", false)).textContent).toBe("abc1234");
  });
});
