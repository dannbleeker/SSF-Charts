/**
 * What an in-place write leaves on a shape, as values a read of the shape can be compared with.
 *
 * `applyNodeInPlace` writes a closed set of properties per node and per property group (`NodeChange`). When such a write stopped
 * part-way (a sync the host never answered), the only way to know which nodes took it is to read the shapes back and ask, of each
 * attribute the write sets, whether it holds the value of the OLD scene or of the NEW one. An attribute is evidence only where the two
 * scenes differ: a left edge that did not move says nothing about whether the node was written.
 *
 * No host calls here: the values (`writtenAttrs`), the loads a read needs (`queueAttrLoads`), what a loaded shape says (`readAttrs`)
 * and the verdicts over them (`judgeNode`, `judgeChart`). The same statements `applyNodeInPlace` writes, kept in step by the test that
 * writes a node and reads it back (`test/half-written-in-place-update-is-read-back.test.ts`).
 */
import type { SceneNode } from "../core/scene";
import type { NodeChange } from "../core/scene-diff";
import { arrowheadFrame, segmentShape } from "../core/geometry";
import { loadedValue } from "./office-proxy-read";
import { hostText, officeFontPt, officeHex } from "./shape-draw";

export type AttrKey =
  | "left"
  | "top"
  | "width"
  | "height"
  | "rotation"
  | "fill"
  | "fillType"
  | "lineColor"
  | "text"
  | "fontSize"
  | "fontColor"
  | "fontBold";

export type AttrValue = number | string | boolean;
export type Attrs = Partial<Record<AttrKey, AttrValue>>;

/** The box a node is written at. */
function boxAttrs(left: number, top: number, width: number, height: number, rotation?: number): Attrs {
  return { left, top, width, height, ...(rotation === undefined ? {} : { rotation }) };
}

/**
 * The attributes `applyNodeInPlace(shape, n, dx, dy, opts, groups)` sets, by key. A group the read cannot see (alignment, the frame's
 * margins, the outline's weight and visibility) names no attribute, so a node whose changes are only those is `unread`, never "new".
 */
export function writtenAttrs(n: SceneNode, groups: readonly NodeChange[], at: { dx: number; dy: number }): Attrs {
  const wants = (g: NodeChange) => groups.includes(g);
  const out: Attrs = {};
  const { dx, dy } = at;
  if (n.kind === "rect") {
    if (wants("box")) Object.assign(out, boxAttrs(dx + n.x, dy + n.y, Math.max(0.2, n.w), Math.max(0.2, n.h)));
    if (wants("fill")) Object.assign(out, n.fill === "none" ? { fillType: "NoFill" } : { fill: officeHex(n.fill) });
    if (wants("line") && n.stroke && (n.strokeWidth ?? 0) > 0) out.lineColor = officeHex(n.stroke);
  } else if (n.kind === "line") {
    const seg = segmentShape(n.x1, n.y1, n.x2, n.y2, n.strokeWidth, n.dash, true);
    if (wants("box")) Object.assign(out, boxAttrs(dx + seg.left, dy + seg.top, seg.width, seg.height, seg.rotation));
    if (wants("line")) out[seg.kind === "bar" ? "fill" : "lineColor"] = officeHex(n.stroke);
  } else if (n.kind === "arrowhead") {
    const frame = arrowheadFrame(n.x, n.y, n.size, n.angle);
    if (wants("box"))
      Object.assign(out, boxAttrs(dx + frame.left, dy + frame.top, frame.width, frame.height, frame.rotation));
    if (wants("fill")) out.fill = officeHex(n.fill);
  } else if (n.kind === "text") {
    if (wants("box")) Object.assign(out, boxAttrs(dx + n.x, dy + n.y, Math.max(4, n.w), Math.max(4, n.h)));
    if (wants("text")) out.text = hostText(n.text);
    if (wants("font")) {
      out.fontSize = officeFontPt(n.fontSize);
      out.fontColor = officeHex(n.color);
      out.fontBold = !!n.bold;
      // Written, never read back as evidence: a host answers the font it resolved, which is not always the one it was asked for.
    }
  }
  return out;
}

/** How far two numbers may sit apart and be the same: the host stores EMU, and a point is far above its rounding. */
const NUMBER_TOLERANCE = 0.3;

/** Two values as the same attribute value: numbers within the tolerance, text by its letters, colours without case. */
function same(key: AttrKey, a: AttrValue, b: AttrValue): boolean {
  if (typeof a === "number" && typeof b === "number")
    return Math.abs(a - b) <= (key === "fontSize" ? 0.05 : NUMBER_TOLERANCE);
  if (typeof a === "string" && typeof b === "string") {
    const plain = (s: string) => s.replace(/\r\n|\r|\v|\u2028|\u2029/g, "\n").trim();
    // A colour is its six digits: a host may answer "#4472C4", "4472c4" or "#4472c4".
    const colour = (s: string) => s.trim().replace(/^#/, "").toLowerCase();
    return key === "text" ? plain(a) === plain(b) : colour(a) === colour(b);
  }
  return a === b;
}

/** What one node's read says: which scene its attributes are at. */
export type NodeVerdict = "new" | "old" | "both" | "mixed" | "unread";

/**
 * Which scene a node is at, from the attributes this write sets.
 *
 * An attribute counts only where the scenes DIFFER (`both` otherwise: the node agrees with either, so it is no evidence). One the host
 * answered with a value that is NEITHER scene's makes the node `unread`: it is not proven whole, and calling it new would put "the chart
 * is as it should be" over a write the host took in part. The price is a note over a chart that is fine, on a host that normalises a
 * value, and only on the paths where a write already failed. `old` is absent for a chart that was already mixed before this write
 * (healing), where only "is it the new scene" can be asked.
 */
export function judgeNode(next: Attrs, old: Attrs | undefined, live: Attrs): NodeVerdict {
  let fresh = 0;
  let stale = 0;
  let known = 0;
  let third = 0;
  for (const key of Object.keys(next) as AttrKey[]) {
    const want = next[key];
    const got = live[key];
    if (want === undefined || got === undefined) continue;
    const was = old?.[key];
    const isNew = same(key, got, want);
    // With no old scene to compare with (a chart already half written) "not the new value" is all that can be said of it.
    const isOld = old === undefined || was === undefined ? !isNew : same(key, got, was);
    if (was !== undefined && same(key, was, want)) continue;
    if (!isNew && !isOld) {
      third++;
      continue;
    }
    known++;
    if (isNew) fresh++;
    else stale++;
  }
  // Nothing to tell the scenes apart by: either the write changed nothing the read can see, or the host answered for none of it.
  if (fresh && stale) return "mixed";
  // An attribute the host answered with a value that is NEITHER scene's (a write it took in part, or refused and kept something else) is
  // a node nobody can call whole: the read of it proves nothing, whatever the other attributes say.
  if (third) return "unread";
  if (!known) return keysTellApart(next, old) ? "unread" : "both";
  return fresh ? "new" : "old";
}

/** Whether any attribute of the node DIFFERS between the scenes (so that a silent read means "unread" and not "no difference"). */
function keysTellApart(next: Attrs, old: Attrs | undefined): boolean {
  if (!old) return Object.keys(next).length > 0;
  return (Object.keys(next) as AttrKey[]).some((k) => old[k] === undefined || !same(k, old[k]!, next[k]!));
}

/** What a whole chart's nodes say: the scene it is at, or that it is neither whole nor proven. */
export type ChartVerdict = "new" | "old" | "mixed" | "unreadable";

/**
 * The chart's state from its nodes' verdicts. Proof covers EVERY node the write touched: one `unread` node keeps the chart from being
 * called new or old, unless the rest already show it is both (then it is mixed, whatever that node says).
 */
export function judgeChart(nodes: readonly NodeVerdict[]): ChartVerdict {
  const fresh = nodes.some((v) => v === "new");
  const stale = nodes.some((v) => v === "old");
  if (nodes.some((v) => v === "mixed") || (fresh && stale)) return "mixed";
  if (nodes.some((v) => v === "unread") || !nodes.length) return "unreadable";
  return stale ? "old" : "new";
}

/** The property loads a read of these attributes needs, queued on `shape` (`readAttrs` reads what they bring). */
export function queueAttrLoads(shape: PowerPoint.Shape, keys: readonly AttrKey[], rotatable: boolean): void {
  const has = (...ks: AttrKey[]) => ks.some((k) => keys.includes(k));
  const geometry = ["left", "top", "width", "height", ...(rotatable && has("rotation") ? ["rotation"] : [])];
  if (has("left", "top", "width", "height", "rotation")) shape.load(geometry.join(","));
  if (has("fill", "fillType")) shape.fill.load("foregroundColor,type");
  if (has("lineColor")) shape.lineFormat.load("color");
  if (has("text")) shape.textFrame.textRange.load("text");
  if (has("fontSize", "fontColor", "fontBold")) shape.textFrame.textRange.font.load("size,color,bold");
}

/** What a shape whose loads (`queueAttrLoads`) have been synced says of the attributes in `keys`; absent where the host did not answer. */
export function readAttrs(shape: PowerPoint.Shape, keys: readonly AttrKey[]): Attrs {
  const out: Attrs = {};
  const put = (key: AttrKey, v: unknown) => {
    if (keys.includes(key) && v !== undefined && v !== null && !(typeof v === "number" && !Number.isFinite(v)))
      out[key] = v as AttrValue;
  };
  const font = () => shape.textFrame.textRange.font;
  put(
    "left",
    loadedValue(() => shape.left),
  );
  put(
    "top",
    loadedValue(() => shape.top),
  );
  put(
    "width",
    loadedValue(() => shape.width),
  );
  put(
    "height",
    loadedValue(() => shape.height),
  );
  put(
    "rotation",
    loadedValue(() => shape.rotation),
  );
  put(
    "fill",
    loadedValue(() => shape.fill.foregroundColor),
  );
  put(
    "fillType",
    loadedValue(() => shape.fill.type),
  );
  put(
    "lineColor",
    loadedValue(() => shape.lineFormat.color),
  );
  put(
    "text",
    loadedValue(() => shape.textFrame.textRange.text),
  );
  put(
    "fontSize",
    loadedValue(() => font().size),
  );
  put(
    "fontColor",
    loadedValue(() => font().color),
  );
  put(
    "fontBold",
    loadedValue(() => font().bold),
  );
  return out;
}
