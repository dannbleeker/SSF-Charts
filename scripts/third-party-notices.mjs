/**
 * The licence notices the published site must carry.
 *
 * The site bundles pptxgenjs and jszip, and jszip's prebuilt file carries more libraries inside it. Their licences ask for the
 * copyright and permission notice to travel with the code, so the build writes `third-party-notices.txt` from the licence
 * files in node_modules, and FAILS when a package that reached a bundle has no licence text there, so a new dependency
 * cannot ship unnoticed.
 *
 * What is in a bundle is read from rollup's own module list (`generateBundle`), not guessed. A prebuilt file such as
 * `jszip/dist/jszip.min.js` is one module to rollup, so the libraries inside it are named in `INSIDE_PREBUILT` (read from the
 * file's module map, 2026-12-25) and the build fails when that file's package version changes, so the list is looked at again.
 */
import { existsSync, readdirSync, readFileSync } from "node:fs";
import { join } from "node:path";

/** Libraries inside a prebuilt file, by the package that ships it: what its code contains, and the version this list was read at. */
export const INSIDE_PREBUILT = {
  jszip: {
    version: "3.10.1",
    inside: ["pako", "lie", "immediate", "setimmediate"],
  },
};

/** The package a module id belongs to, as a folder under node_modules (scoped names keep both parts); undefined outside node_modules. */
export function packageRootOf(id, nodeModules = "node_modules") {
  const path = id.replace(/\\/g, "/").replace(/\0/g, "");
  const at = path.lastIndexOf(`/${nodeModules}/`);
  if (at === -1) return undefined;
  const parts = path.slice(at + nodeModules.length + 2).split("/");
  const name = parts[0].startsWith("@") ? `${parts[0]}/${parts[1]}` : parts[0];
  return { name, dir: path.slice(0, at + nodeModules.length + 2) + name };
}

/** The text of the package's licence file, or undefined when it has none. */
function licenceTextOf(dir) {
  if (!existsSync(dir)) return undefined;
  const file = readdirSync(dir).find((f) => /^(licen[cs]e|copying)(\.[a-z]+)?$/i.test(f));
  return file ? readFileSync(join(dir, file), "utf8").trim() : undefined;
}

function entryOf(name, dir) {
  const pkg = JSON.parse(readFileSync(join(dir, "package.json"), "utf8"));
  const text = licenceTextOf(dir);
  if (!text)
    throw new Error(`third-party notices: ${name} is in the site bundle and has no licence file in node_modules`);
  const license = typeof pkg.license === "string" ? pkg.license : (pkg.license?.type ?? "see the licence text");
  return { name, version: pkg.version, license, text };
}

/** The notice entries for every package behind `moduleIds`, plus the libraries inside prebuilt files; throws on a package with no licence text. */
export function collectNotices(moduleIds, nodeModules = "node_modules") {
  const roots = new Map();
  for (const id of moduleIds) {
    const r = packageRootOf(id, nodeModules);
    if (r) roots.set(r.name, r.dir);
  }
  const entries = new Map();
  for (const [name, dir] of roots) {
    entries.set(name, entryOf(name, dir));
    const hand = INSIDE_PREBUILT[name];
    if (!hand) continue;
    const got = entries.get(name).version;
    if (got !== hand.version)
      throw new Error(
        `third-party notices: ${name} is ${got}, the list of libraries inside its prebuilt file was read at ${hand.version}; read the file's module map again and update INSIDE_PREBUILT`,
      );
    for (const inner of hand.inside) {
      const innerDir = join(dir, "..", inner);
      entries.set(inner, { ...entryOf(inner, innerDir), insideOf: name });
    }
  }
  return [...entries.values()].sort((a, b) => a.name.localeCompare(b.name));
}

/** The file's text. */
export function noticeText(entries) {
  const head =
    "Third-party notices\n\nSSF Charts itself is MIT licensed (see LICENSE in the repository). The published add-in bundles the libraries below, each\nunder its own licence, whose text follows.\n";
  const body = entries.map((e) => {
    const note =
      e.name === "jszip"
        ? "\nJSZip is offered under MIT or GPL-3.0-or-later; SSF Charts uses it under the MIT licence.\n"
        : "";
    const where = e.insideOf ? ` (inside ${e.insideOf}'s prebuilt file)` : "";
    return `\n${"=".repeat(72)}\n${e.name} ${e.version} — ${e.license}${where}\n${"=".repeat(72)}\n${note}\n${e.text}\n`;
  });
  return head + body.join("");
}

/** A vite plugin: writes `third-party-notices.txt` into the build from the modules the bundles hold. */
export function thirdPartyNotices() {
  return {
    name: "third-party-notices",
    generateBundle(_options, bundle) {
      const ids = [];
      for (const chunk of Object.values(bundle)) if (chunk.type === "chunk") ids.push(...Object.keys(chunk.modules));
      this.emitFile({ type: "asset", fileName: "third-party-notices.txt", source: noticeText(collectNotices(ids)) });
    },
  };
}
