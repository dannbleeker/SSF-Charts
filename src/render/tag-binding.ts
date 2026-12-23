/**
 * Minting the ids that bind a tag write to the shape it belongs to.
 */
import { supports } from "./host-support";

/**
 * Settle, then tag — the ordinary path's version of the repair pass's `retag`.
 *
 * `groupAndTagAll` writes the config tag inside the context that drew the
 * chart, through a shape proxy that is by then several syncs old. PowerPoint on
 * the web refuses those: `InvalidParam passed to GetItem(id)`, code 5010, at
 * `ShapeCollection.getItem` — 46 of them in one 38-item run, and the same
 * failure is what the self-test's `same scale across the deck` scenario reports
 * as "3 of 8 charts carry the shared scale; 3 still re-editable".
 *
 * The demo path already survives it, because `insertDemoDeck` re-reads the
 * settled deck afterwards and plans a `retag`. The ordinary insert and update
 * paths had no such pass, so on that host they simply shipped charts with no
 * config — visibly charts, and not re-editable, with nothing to recover them.
 * That is the whole of this function: give those two paths the recovery the
 * demo path has had all along.
 *
 * Not a retry of the write that just failed. The context that failed is gone;
 * this opens a new one and re-reads the slide, which is the same distinction
 * `groupAndTagAll`'s "no retry here on purpose" comment draws — a retry against
 * a host that just dropped a sync is what gave this project duplicate slides,
 * and a settled re-read is not one.
 *
 * The read-then-write shape is copied from `retagSlideChart` deliberately: a
 * shape handle from an `items` read, used in the batch after it, is the ONE
 * proxy pattern this host has been observed to honour — the repair pass landed
 * 23 retags that way in the same run that lost 46 tag writes.
 *
 * Best-effort, and silent about a chart it cannot identify: tagging the wrong
 * shape would make some other chart answer to this one's config.
 */
/**
 * A binding id for one chart, unique within the presentation.
 *
 * The id is OURS to choose — `BindingCollection.add` takes it rather than
 * returning one — so it only has to be unique and to survive being carried from
 * the drawing batch to the settle. It is never parsed.
 */
let bindingSeq = 0;
export function mintBindingId(): string {
  bindingSeq += 1;
  return `powerchart-${bindingSeq}-${Math.floor(performance.now())}`;
}

/**
 * Bind the chart's tag target, so a later pass has a handle that is not an id.
 *
 * THE PROBLEM THIS IS FOR, stated as the rounds measured it. The settle pass
 * exists to put a config tag back on a chart the drawing context could not tag,
 * and it resolves the chart BY ID — but this host gives no usable id back for a
 * shape it has just made. `withId: 0` on every failure across six rounds is that
 * fact as a number: the repair is not failing, it is unreachable.
 *
 * Rounds 068/069 then named the same wall from the other side. The pre-grouping
 * re-read lists a freshly drawn slide's shapes under ids that are NOT the ones
 * it handed back at creation — `withOwnId` 7 of 7 with zero matches — so neither
 * an id nor a collection read reaches our own shapes.
 *
 * `BindingCollection.add` takes the LIVE Shape proxy inside the batch that made
 * it, so it needs neither. The document persists the binding (it survived a reopen,
 * 3 of 3, 2026-12-23), and a deleted shape leaves it behind with a `getShape()` that throws: the id is derived from the slide and the
 * nonce where there is one, so a redraw deletes it and a sweep removes the dead ones (`anchor-binding.ts`).
 *
 * **1.8, and that gate is free.** `addGroup` is already 1.8 and already behind
 * `supports("1.8")`, so any chart reaching this path is on a 1.8 host by
 * construction. The manifest stays pinned at 1.4 — that governs whether the
 * add-in LOADS, and this is a runtime feature check, the same shape grouping
 * already uses.
 *
 * **What is NOT known, and is the whole reason to ship it:** whether
 * `binding.getShape()` returns a handle that dodges `shapes.getItem(id)`, or is
 * that lookup wearing a different name. Nothing here can answer it — the probe
 * asked eight times across eight rounds and never once reached its own question.
 * Production can, which is what the settled retry established as the cheaper
 * route. The trace says `from: "binding"` when it works.
 */
export function bindTagTarget(
  context: PowerPoint.RequestContext,
  target: PowerPoint.Shape,
  bindingId: string,
): boolean {
  if (!supports("1.8")) return false;
  try {
    const bindings = (
      context.presentation as unknown as {
        bindings?: { add(shape: PowerPoint.Shape, type: string, id: string): unknown };
      }
    ).bindings;
    if (!bindings?.add) return false;
    // "Shape" as a literal: `PowerPoint.BindingType.shape` is 1.8 and this file
    // runs against hosts that do not define the enum at all, where reading it
    // would throw before the `supports` guard could help anyone.
    bindings.add(target, "Shape", bindingId);
    return true;
  } catch {
    // Best effort, exactly like the tag write it accompanies. A host that
    // refuses the binding must not cost the chart the tag that was about to be
    // written in the same batch.
    return false;
  }
}

/**
 * The shape a binding names, inside THIS context — or undefined if unavailable.
 *
 * Separate from the repair pass, which opens its own `PowerPoint.run`: this one has to join
 * the batch already in flight so the write lands in the same sync as everything
 * around it.
 */
export function bindingShape(context: PowerPoint.RequestContext, bindingId: string): PowerPoint.Shape | undefined {
  if (!supports("1.8")) return undefined;
  try {
    const bindings = (
      context.presentation as unknown as {
        bindings?: { getItem(id: string): { getShape(): PowerPoint.Shape } };
      }
    ).bindings;
    return bindings?.getItem ? bindings.getItem(bindingId).getShape() : undefined;
  } catch {
    // Best effort, like the binding itself. A host that will not resolve it
    // leaves the caller on the handle it already had.
    return undefined;
  }
}
