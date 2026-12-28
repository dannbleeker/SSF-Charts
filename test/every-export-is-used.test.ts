import { readdirSync, readFileSync } from "node:fs";
import { expect, it } from "vitest";

/**
 * A function or value is exported because another file uses it. An `export` nobody uses reads as an entrance that must be kept, and
 * hides code that is dead from the check for unused names. A name in any other file counts as used, so what is listed here is certain.
 */
const filesUnder = (dir: string): string[] =>
  readdirSync(dir, { recursive: true, encoding: "utf8" })
    .map((f) => `${dir}/${f.replace(/\\/g, "/")}`)
    .filter((f) => /\.(ts|mjs)$/.test(f) && !f.includes("node_modules"));

it("no function or value is exported that no other file names", () => {
  const src = filesUnder("src");
  const namedIn = new Map<string, Set<string>>();
  for (const f of [...src, ...["test", "scripts", "skill"].flatMap(filesUnder)])
    for (const [word] of readFileSync(f, "utf8").matchAll(/[A-Za-z_$][\w$]*/g))
      namedIn.set(word, (namedIn.get(word) ?? new Set()).add(f));
  const unused = src.flatMap((f) =>
    [...readFileSync(f, "utf8").matchAll(/^export (?:async )?(?:function\*?|const|let|class) ([\w$]+)/gm)]
      .filter(([, name]) => namedIn.get(name)!.size === 1)
      .map(([, name]) => `${f} ${name}`),
  );
  expect(unused).toEqual([]);
});
