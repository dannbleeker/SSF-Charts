/**
 * A chart's anchor as a shape binding (PowerPointApi 1.8): an EXTRA proof beside the draw nonce and the owner tags, never instead of
 * them, and never able to overrule a failed nonce or owner check.
 *
 * WHAT A BINDING IS, as measured on PowerPoint for the web on 2026-12-23 (`docs/evidence/bindings-2026-12-23.md`): it names the shape
 * itself. It survived a reopen (3 of 3 test shapes, 3 of 3 chart bindings). A Ctrl+D copy on the same slide gets a new shape id and the
 * binding stays on the original. A copied slide's shapes keep the original's ids, the binding stays on the original while it exists, and
 * once the original is deleted it resolves to the twin on the other slide (2 of 2). A bound shape that is deleted makes `getShape()` throw
 * `GeneralException`, also after a reopen. When the freed id was handed out again after a reopen the binding did NOT resolve to the
 * stranger, it still threw (1 of 1). Not tried: a copy into another deck, undo, co-authoring, desktop PowerPoint.
 *
 * THE ID SAYS WHICH CHART IT IS. `powerchart-a.<slide>.n<nonce>` for a chart that has a draw nonce (the binding the draw takes, so it
 * costs no sync), `powerchart-a.<slide>.s<shape id>` for a chart that has none (an older build's chart, bound at its first proven
 * touch). The slide id is IN the id, so the chart's own slide, shape id and nonce are all it needs to ask for its binding after a
 * reopen, and:
 *   - a twin on a copied slide computes another id (its slide differs) and finds nothing, which is the slide check the findings ask for;
 *   - a copy on the same slide computes another id from its own shape id, or (nonce) the same id and finds the ORIGINAL's shape;
 *   - a stranger that took a freed id finds a binding that throws.
 * A binding "proves" an anchor only when it resolves AND the shape it resolves to has the anchor's own id. Everything else (absent, a
 * throw, silence, another id) proves nothing and is never read as proof of the opposite: a throw is also what a busy host gives.
 *
 * WHAT IT ADDS, exactly. For a chart with owner tags, nothing: the nonce and the owners decide, as they did. For a chart without them
 * it is the one thing that can say "this anchor is the original, and was dragged away from its parts" (`list-fit.ts` cannot tell that
 * from a Ctrl+D copy by geometry). It protects no part: parts are not bound (a chart of 100 shapes would add 100 bindings), so a listed
 * part id that now names a stranger is protected by what protected it before (the owner tag, the name grammar, and for the dragged anchor
 * the size, name and shift of every part the update deletes, `list-fit.ts`). A chart that was never bound at a proven touch has no binding to
 * look up and is judged as before.
 *
 * NO PILE-UP. A redraw makes a new anchor and a new binding, so the old anchor's binding is deleted with it (`tidyBindings`, ids we
 * derived, listed first so nothing is asked for that is not there). Bindings of this build's older scheme (`powerchart-<n>-<ms>`) cannot
 * be derived from a chart; a bounded sweep removes the ones whose shape is dead (`SWEEP_PER_RUN` a run, only above `PILE_LIMIT`, and
 * only after two reads that both failed while the host answered another). Only ids starting `powerchart-` are ever touched.
 */
import { trace } from "../core/trace";
import { bareSync } from "./host-deadline";
import { ppRun } from "./host-run";
import { supports } from "./host-support";
import { errorText } from "./office-error-text";
import { loadedValue } from "./office-proxy-read";

/** Every binding id this add-in mints starts with this; anything else is somebody else's and is never read, written or deleted. */
export const OUR_BINDING_PREFIX = "powerchart-";
/** The id scheme of this module. */
const ANCHOR_PREFIX = `${OUR_BINDING_PREFIX}a.`;
/** How long a best-effort binding sync may take: a silent host costs this and no error note. */
export const BINDING_BUDGET_MS = 4000;
/** Above this many bindings of ours in a deck, a run looks for dead ones. */
export const PILE_LIMIT = 48;
/** How many candidates one run asks about, each in a sync of its own. */
export const SWEEP_PER_RUN = 2;
/** The most bindings one run releases (deletes), so a deck-wide Same Scale is bounded. */
const RELEASE_PER_RUN = 24;

/** What a chart needs to find its binding. */
export interface AnchorRef {
  slideId: string;
  shapeId: string;
  /** The draw nonce the anchor held, when it had one. */
  nonce?: string;
}

/** A slide id in a binding id: letters and digits stay, anything else is `_<hex>_`, so two slide ids never make one string. */
const safe = (s: string): string => s.replace(/[^A-Za-z0-9]/g, (c) => `_${c.charCodeAt(0).toString(16)}_`);

/** The id of a chart's binding, or undefined when it cannot be made (no slide, no shape, an odd nonce). */
export function anchorBindingId(ref: AnchorRef): string | undefined {
  if (!ref.slideId) return undefined;
  if (ref.nonce !== undefined)
    return /^[0-9a-f]{16,64}$/.test(ref.nonce) ? `${ANCHOR_PREFIX}${safe(ref.slideId)}.n${ref.nonce}` : undefined;
  return ref.shapeId ? `${ANCHOR_PREFIX}${safe(ref.slideId)}.s${safe(ref.shapeId)}` : undefined;
}

/** The draw's own id for a chart whose slide and nonce it knows, or undefined (then the draw keeps its old, underivable one). */
export const drawBindingId = (slideId: string, nonce: string | undefined): string | undefined =>
  nonce ? anchorBindingId({ slideId, shapeId: "", nonce }) : undefined;

/** The bindings API on a host that has it. */
interface Bindings {
  add(shape: PowerPoint.Shape, type: string, id: string): unknown;
  getItem(id: string): { getShape(): PowerPoint.Shape; delete(): void };
  load(props: string): void;
  items?: { id: string }[];
}

const bindingsOf = (context: PowerPoint.RequestContext): Bindings | undefined => {
  try {
    return (context.presentation as unknown as { bindings?: Bindings }).bindings;
  } catch {
    return undefined;
  }
};

/** Ids a read of the bindings found alive in this session, so each is asked about once; and what has been bound, so it is bound once. */
const aliveThisSession = new Set<string>();
const boundThisSession = new Set<string>();
/** Test hook: a new session. */
export function _forgetBindingSession(): void {
  aliveThisSession.clear();
  boundThisSession.clear();
}

/**
 * Is this anchor the shape its own binding names? One bounded sync of its own, only asked where the answer changes what is done.
 * Never throws: a refused, silent or absent binding is "not proven".
 */
export async function anchorIsBoundHere(ref: AnchorRef): Promise<boolean> {
  return (await inOwnContext((context) => askBinding(context, ref))) === true;
}

/**
 * A run of its own, given up on after the budget: a host that never answers a binding call must not hold the update's context, whose
 * next sync would wait behind it. What the run was doing is abandoned, never awaited; a refusal or a throw is "no answer".
 */
async function inOwnContext<T>(fn: (context: PowerPoint.RequestContext) => Promise<T>): Promise<T | undefined> {
  if (!supports("1.8")) return undefined;
  let timer: ReturnType<typeof setTimeout> | undefined;
  const run = ppRun(fn);
  run.catch(() => undefined);
  try {
    return await Promise.race([
      run,
      new Promise<undefined>((done) => {
        timer = setTimeout(() => done(undefined), BINDING_BUDGET_MS + 1000);
      }),
    ]);
  } catch {
    return undefined;
  } finally {
    clearTimeout(timer);
  }
}

async function askBinding(context: PowerPoint.RequestContext, ref: AnchorRef): Promise<boolean> {
  const id = anchorBindingId(ref);
  const bindings = supports("1.8") ? bindingsOf(context) : undefined;
  if (!id || !bindings?.getItem) return false;
  try {
    const shape = bindings.getItem(id).getShape();
    shape.load("id");
    await bareSync(context, BINDING_BUDGET_MS, "asking which shape the chart's binding names");
    const named = loadedValue(() => shape.id);
    if (named !== undefined) aliveThisSession.add(id);
    const proven = named !== undefined && named === ref.shapeId;
    trace(
      "update",
      proven ? "the chart's binding names this anchor" : "the chart's binding does not name this anchor",
      {
        named: named === undefined ? "nothing" : "another shape",
      },
    );
    return proven;
  } catch (err) {
    trace("update", "the chart's binding could not be read: no proof from it", { error: errorText(err) });
    return false;
  }
}

/** What `tidyBindings` is asked to do. */
export interface BindingChores {
  /** Anchors with no binding of ours, to be bound (a legacy chart at its first proven touch). */
  bind: AnchorRef[];
  /** Anchors that were replaced: their bindings are deleted if they are there. */
  release: AnchorRef[];
}

/** Ask the sweep's candidates one at a time: a shape that answers is alive; one that throws twice, while another answered, is dead. */
async function sweepDead(
  context: PowerPoint.RequestContext,
  bindings: Bindings,
  candidates: string[],
): Promise<number> {
  let removed = 0;
  const read = async (id: string): Promise<boolean> => {
    try {
      const shape = bindings.getItem(id).getShape();
      shape.load("id");
      await bareSync(context, BINDING_BUDGET_MS, "asking whether an old binding's shape is still there");
      return loadedValue(() => shape.id) !== undefined;
    } catch {
      return false;
    }
  };
  for (const id of candidates.filter((c) => !aliveThisSession.has(c)).slice(0, SWEEP_PER_RUN)) {
    if (await read(id)) {
      aliveThisSession.add(id);
      continue;
    }
    // One failed read is not proof of death: a busy host throws too. Asked again, and only believed while the host answers others.
    if (!aliveThisSession.size || (await read(id))) continue;
    try {
      bindings.getItem(id).delete();
      await bareSync(context, BINDING_BUDGET_MS, "removing a binding whose shape is gone");
      removed++;
    } catch {
      /* best effort */
    }
  }
  return removed;
}

/**
 * The bindings' housekeeping after an update, best effort and never thrown: bind the legacy anchors that were proven this run, delete
 * the bindings of the anchors it replaced, and look for dead ones of ours when there are many. ONE sync carries the adds and the listing;
 * a second only when there is something of ours to delete. A host that refuses or never answers costs the budget of one sync and no note.
 */
export async function tidyBindings(chores: BindingChores): Promise<void> {
  if (chores.bind.length || chores.release.length) await inOwnContext((context) => tidyIn(context, chores));
}

async function tidyIn(context: PowerPoint.RequestContext, chores: BindingChores): Promise<void> {
  const bindings = supports("1.8") ? bindingsOf(context) : undefined;
  if (!bindings?.add || !bindings.getItem) return;
  const bind = chores.bind
    .map((ref) => ({ ref, id: anchorBindingId(ref) }))
    .filter((b): b is { ref: AnchorRef; id: string } => !!b.id && !boundThisSession.has(b.id));
  const release = chores.release
    .map(anchorBindingId)
    .filter((id): id is string => !!id)
    .slice(0, RELEASE_PER_RUN);
  if (!bind.length && !release.length) return;
  let listed: string[];
  try {
    for (const { ref, id } of bind) {
      const shape = context.presentation.slides
        .getItemOrNullObject(ref.slideId)
        .shapes.getItemOrNullObject(ref.shapeId);
      bindings.add(shape, "Shape", id);
    }
    if (release.length) bindings.load("items/id");
    await bareSync(context, BINDING_BUDGET_MS, "binding the charts' anchors");
    for (const { id } of bind) boundThisSession.add(id);
    listed = release.length ? (loadedValue(() => bindings.items)?.map((b) => b.id) ?? []) : [];
  } catch (err) {
    trace("update", "the host did not take the anchors' bindings (best effort, no note)", { error: errorText(err) });
    return;
  }
  const there = release.filter((id) => listed.includes(id));
  try {
    if (there.length) {
      for (const id of there) bindings.getItem(id).delete();
      await bareSync(context, BINDING_BUDGET_MS, "deleting the bindings of replaced anchors");
      for (const id of there) boundThisSession.delete(id);
    }
    const ours = listed.filter((id) => id.startsWith(OUR_BINDING_PREFIX) && !there.includes(id));
    if (ours.length > PILE_LIMIT) await sweepDead(context, bindings, ours);
  } catch (err) {
    trace("update", "the host did not delete the replaced anchors' bindings (best effort, no note)", {
      error: errorText(err),
    });
  }
}
