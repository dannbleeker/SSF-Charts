import { expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

it("render-pptx given two config files refuses, and leaves the second as it was", () => {
  const dir = mkdtempSync(join(tmpdir(), "pc-two-"));
  const [a, b] = ["a.json", "b.json"].map((n) => join(dir, n));
  const config = JSON.stringify({ kind: "pie", data: { categories: ["x"], series: [{ name: "s", values: [1] }] } });
  for (const f of [a, b]) writeFileSync(f, config);
  const r = spawnSync(process.execPath, ["skill/scripts/render-pptx.mjs", a, b], { encoding: "utf8" });
  expect(r.status).not.toBe(0);
  expect(r.stderr).toContain("is a file that exists and is no .pptx");
  expect(readFileSync(b, "utf8")).toBe(config);
});
