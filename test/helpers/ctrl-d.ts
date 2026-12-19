/**
 * Ctrl+D (or copy and paste) as desktop PowerPoint does it: every shape is copied
 * under a NEW id with its name, text, fill and EVERY tag verbatim, offset by `dx`.
 *
 * So a copied anchor carries the original's config tag AND its parts list (which
 * names the original's shape ids), and each copied part carries the original's
 * owner tag (the original anchor's id). Nothing about the copy points at itself.
 */
import { makeShape } from "./office-host";

type Copyable = {
  type: string;
  geo?: string;
  name?: string;
  text?: string;
  fillColor?: string | null;
  left: number;
  top: number;
  width: number;
  box: { height: number };
  tagStore: Map<string, string>;
};

/** The slide a copy lands on: its `created` list is the fake's shape list. */
type Slide = { created: unknown[] };

export function ctrlD<S extends Copyable>(slide: Slide, shapes: S[], dx: number, dy = 0) {
  return shapes.map((s) => {
    const c = makeShape(s.type, s.geo, { left: s.left + dx, top: s.top + dy, width: s.width, height: s.box.height });
    c.name = s.name;
    c.text = s.text;
    c.fillColor = s.fillColor ?? null;
    for (const [k, v] of s.tagStore) c.tagStore.set(k, v);
    slide.created.push(c);
    return { from: s, copy: c };
  });
}
