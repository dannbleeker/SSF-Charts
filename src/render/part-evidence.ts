/**
 * Is a shape named in a chart's parts tag one that chart demonstrably drew?
 *
 * The parts tag is read out of a deck the user may not have written, and its
 * ids were once trusted outright: a tag listing the id of an unrelated text box
 * made "Update chart" delete it, or write a bar's geometry onto it. The tag
 * cannot be authenticated, so the shape itself has to say it is the chart's.
 *
 * What it can say is its name. Every node the layouts emit carries a name, and
 * the live adders write it to the shape (`shape.name = n.name`), possibly with a
 * suffix when one node draws several shapes (`-f0`, `-e1`, `-edge`). A shape
 * PowerPoint names itself ("TextBox 5", "Rectangle 12") or one a person renamed
 * is therefore not drawn by this chart, and is left alone.
 *
 * The comparison is by STEM, not by whole name: an edit that removes a series
 * must still be able to remove `seg-0-2`, which the new scene no longer has, so
 * what counts is that the name has the shape of a name this scene's nodes carry
 * (`seg-<n>-<n>` against `seg-0-0`). A host that did not answer for the name is
 * no evidence either, and the shape stays.
 */
import type { Scene } from "../core/scene";
import { loadedValue } from "./office-proxy-read";

/** A name with its index and suffix segments (`-0`, `-12`, `-f1`, `-e3`, `-edge`) taken off. */
export function drawnNameStem(name: string): string {
  let stem = name;
  for (;;) {
    const next = stem.replace(/-(?:\d+|[ef]\d+|edge)$/, "");
    if (next === stem || !next) return stem;
    stem = next;
  }
}

/** The stems of every name the scene's nodes carry. */
export function sceneNameStems(scene: Scene): Set<string> {
  const out = new Set<string>();
  for (const n of scene.nodes) if (n.name) out.add(drawnNameStem(n.name));
  return out;
}

/** True when the shape's loaded name has the stem of a node this scene draws. */
export function drawnByScene(shape: { name?: string } | undefined, stems: Set<string>): boolean {
  if (!shape) return false;
  const name = loadedValue(() => shape.name);
  return typeof name === "string" && name !== "" && stems.has(drawnNameStem(name));
}
