import { describe, expect, it } from "vitest";
import { existsSync, mkdtempSync, mkdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
// @ts-expect-error — a plain .mjs build helper, no types.
import { collectNotices, INSIDE_PREBUILT, noticeText, packageRootOf } from "../scripts/third-party-notices.mjs";

/**
 * The site bundles pptxgenjs and jszip (and the libraries inside jszip's prebuilt file); their licences want the notice to
 * travel with the code. The build step writes `third-party-notices.txt` and fails when a bundled package has no licence text.
 */
const modules = (...names: string[]) => names.map((n) => `${process.cwd()}/node_modules/${n}/index.js`);

describe("third-party notices", () => {
  it("lists the packages in the bundle and the libraries inside jszip's prebuilt file, each with its licence text", () => {
    const entries = collectNotices(modules("pptxgenjs/dist/pptxgen.es.js", "jszip/dist/jszip.min.js"));
    const names = entries.map((e: { name: string }) => e.name);
    expect(names).toEqual(["immediate", "jszip", "lie", "pako", "pptxgenjs", "setimmediate"]);
    const text = noticeText(entries);
    for (const e of entries) {
      expect(text).toContain(`${e.name} ${e.version}`);
      expect(e.text.length).toBeGreaterThan(200);
    }
    expect(text).toMatch(/Permission is hereby granted/);
    expect(text).toContain("SSF Charts uses it under the MIT licence"); // jszip is MIT or GPL: the choice is stated
  });

  it("names the libraries inside jszip by hand, at the version they were read at", () => {
    expect(INSIDE_PREBUILT.jszip.inside).toEqual(expect.arrayContaining(["pako", "lie", "immediate", "setimmediate"]));
    expect(INSIDE_PREBUILT.jszip.version).toBe(
      JSON.parse(readFileSync("node_modules/jszip/package.json", "utf8")).version,
    );
  });

  it("fails the build when a bundled package has no licence text", () => {
    const root = mkdtempSync(join(tmpdir(), "notices-"));
    try {
      mkdirSync(join(root, "node_modules", "nolicence"), { recursive: true });
      writeFileSync(
        join(root, "node_modules", "nolicence", "package.json"),
        JSON.stringify({ name: "nolicence", version: "1.0.0" }),
      );
      expect(() => collectNotices([`${root.replace(/\\/g, "/")}/node_modules/nolicence/x.js`])).toThrow(
        /nolicence.*no licence file/,
      );
    } finally {
      rmSync(root, { recursive: true, force: true });
    }
  });

  it("reads a scoped package's root and ignores project files", () => {
    expect(packageRootOf("/a/node_modules/@scope/pkg/lib/x.js")?.name).toBe("@scope/pkg");
    expect(packageRootOf("/a/node_modules/@scope/pkg/lib/x.js")?.dir).toBe("/a/node_modules/@scope/pkg");
    expect(packageRootOf("/a/src/core/x.ts")).toBeUndefined();
    expect(existsSync("scripts/third-party-notices.mjs")).toBe(true);
  });
});
