// @vitest-environment jsdom
import { readdirSync, readFileSync } from "node:fs";
import { afterAll, afterEach, describe, expect, it, vi } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A download's object URL is revoked after the browser has had time to fetch it, not in the click.
 *
 * `a.click()` starts a download; Firefox and Safari read the blob after the handler returns, and a URL revoked in the
 * same turn can cancel it. The SVG and PNG downloads revoked at once; the JSON export had waited 60 s since it was
 * written. One helper (`revokeDownloadUrlLater`) now says how long.
 */
afterAll(async () => {
  await sleep(250);
});
afterEach(() => {
  vi.useRealTimers();
  vi.restoreAllMocks();
});

async function arm() {
  installHost([makeSlide("s1")]);
  await bootPane();
  await sleep(200);
  let n = 0;
  (URL as unknown as { createObjectURL?: unknown }).createObjectURL ??= () => "";
  (URL as unknown as { revokeObjectURL?: unknown }).revokeObjectURL ??= () => {};
  vi.spyOn(URL, "createObjectURL").mockImplementation(() => `blob:file-${++n}`);
  const revoke = vi.spyOn(URL, "revokeObjectURL").mockImplementation(() => {});
  vi.spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(() => {});
  vi.useFakeTimers({ toFake: ["setTimeout", "clearTimeout"] });
  return revoke;
}

describe("downloading a chart", () => {
  it("SVG keeps its URL through the click and gives it back after 60 s", async () => {
    const revoke = await arm();
    $("download").click();
    expect(revoke, "not in the click").not.toHaveBeenCalled();
    vi.advanceTimersByTime(59_000);
    expect(revoke, "not a second before the browser is done").not.toHaveBeenCalled();
    vi.advanceTimersByTime(1_000);
    expect(revoke).toHaveBeenCalledTimes(1);
    expect(revoke).toHaveBeenCalledWith("blob:file-1");
  });

  it("PNG keeps the file's URL through the click and gives it back after 60 s", async () => {
    const revoke = await arm();
    // jsdom draws nothing: an image that loads at once, a canvas that encodes a blob.
    vi.stubGlobal(
      "Image",
      class {
        onload: (() => void) | null = null;
        set src(_: string) {
          queueMicrotask(() => this.onload?.());
        }
      },
    );
    vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue({
      scale() {},
      drawImage() {},
    } as unknown as CanvasRenderingContext2D);
    vi.spyOn(HTMLCanvasElement.prototype, "toBlob").mockImplementation((cb) => cb(new Blob(["png"])));
    $("download-png").click();
    await Promise.resolve();
    await Promise.resolve();
    // The picture the canvas draws from is given back once it has loaded; the file itself is not.
    expect(revoke).toHaveBeenCalledTimes(1);
    expect(revoke).toHaveBeenCalledWith("blob:file-1");
    vi.advanceTimersByTime(59_000);
    expect(revoke, "the file's URL waits").toHaveBeenCalledTimes(1);
    vi.advanceTimersByTime(1_000);
    expect(revoke).toHaveBeenCalledTimes(2);
    expect(revoke).toHaveBeenLastCalledWith("blob:file-2");
    vi.unstubAllGlobals();
  });
});

describe("the source", () => {
  it("never revokes an object URL on the line after a click (control: the image's URL may be)", () => {
    const dir = "src/taskpane";
    const hits: string[] = [];
    for (const f of readdirSync(dir).filter((n) => n.endsWith(".ts"))) {
      const text = readFileSync(`${dir}/${f}`, "utf8");
      if (/\.click\(\);\s*URL\.revokeObjectURL/.test(text)) hits.push(f);
    }
    expect(hits).toEqual([]);
  });
});
