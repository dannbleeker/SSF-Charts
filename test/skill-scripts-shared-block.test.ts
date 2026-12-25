import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";

/**
 * The two render scripts cannot share a file (render-svg.mjs, which is scripts/render-batch.mjs, travels alone in the
 * skill zip), so the code they hold in common sits between two marker comments in both and must be word for word the
 * same: the kind hints, the value-cell count and the agenda chapter check.
 */
const block = (file: string) => {
  const text = readFileSync(file, "utf8");
  const a = text.indexOf("// BEGIN shared with the other render script");
  const b = text.indexOf("// END shared with the other render script");
  expect(a, `${file} has the begin marker`).toBeGreaterThan(-1);
  expect(b, `${file} has the end marker`).toBeGreaterThan(a);
  return text.slice(a, b);
};

describe("the shared block of the two render scripts", () => {
  it("is the same in both", () => {
    expect(block("skill/scripts/render-pptx.mjs")).toBe(block("scripts/render-batch.mjs"));
  });
});

describe("windowsNameProblem, the check on the output name that both render scripts share", () => {
  // The block is function declarations and constants, so it can be run on its own to get at the function.
  const load = () =>
    new Function(`${block("scripts/render-batch.mjs")}\nreturn windowsNameProblem;`)() as (
      path: string,
      what: string,
      platform?: string,
    ) => string | null;
  const problem = load();

  it("refuses a name Windows would write as a hidden stream or fail on, naming the file and the character", () => {
    expect(problem("Q4: results.pptx", "file", "win32")).toMatch(/"Q4: results\.pptx".*":" is not allowed/);
    for (const c of ["<", ">", '"', "|", "?", "*"]) expect(problem(`a${c}b.pptx`, "file", "win32")).toContain(`"${c}"`);
    expect(problem("a\tb.pptx", "file", "win32")).toContain("\\u0009");
  });

  it("looks at the folder parts after the drive letter, and the drive letter itself is fine", () => {
    expect(problem("C:\\out\\deck.pptx", "file", "win32")).toBeNull();
    expect(problem("C:/out/deck.pptx", "file", "win32")).toBeNull();
    expect(problem("D:\\a?b\\deck.pptx", "folder", "win32")).toMatch(/folder.*in "a\?b"/);
    expect(problem("out:1/deck.pptx", "file", "win32")).toMatch(/in "out:1"/);
    expect(problem("..\\out\\.\\deck.pptx", "file", "win32")).toBeNull();
  });

  it("refuses a reserved device name, with or without an extension", () => {
    expect(problem("NUL", "file", "win32")).toContain("reserved device name");
    expect(problem("out\\con.pptx", "file", "win32")).toContain("reserved device name");
    expect(problem("com1.txt", "file", "win32")).toContain("reserved device name");
    expect(problem("console.pptx", "file", "win32")).toBeNull();
  });

  it("asks nothing of another system, where a colon in a name is legal", () => {
    expect(problem("Q4: results.pptx", "file", "linux")).toBeNull();
    expect(problem("Q4: results.pptx", "file", "darwin")).toBeNull();
  });

  it("is called on the output name by both scripts, before anything is rendered", () => {
    for (const [file, what] of [
      ["skill/scripts/render-pptx.mjs", "output"],
      ["scripts/render-batch.mjs", "outDir"],
    ]) {
      const text = readFileSync(file, "utf8");
      expect(text, file).toContain(`windowsNameProblem(${what},`);
      expect(text.indexOf(`windowsNameProblem(${what},`), file).toBeLessThan(text.indexOf("readFileSync(input"));
    }
  });
});
