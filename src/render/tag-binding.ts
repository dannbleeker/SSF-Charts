import { supports } from "./host-support";

/**
 * A binding id for one chart, unique within the presentation. The id is ours to choose (`BindingCollection.add` takes it), it only
 * has to survive being carried from the drawing batch to the settle, and it is never parsed. Used when the id cannot be derived
 * from the slide and nonce (`drawBindingId`).
 */
let bindingSeq = 0;
export function mintBindingId(): string {
  bindingSeq += 1;
  return `powerchart-${bindingSeq}-${Math.floor(performance.now())}`;
}

/**
 * Bind the chart's tag target, so a later pass has a handle that is not an id. The settle pass puts a config tag back on a chart the
 * drawing context could not tag and resolves the chart by id, but this host gives no usable id back for a shape it has just made, and
 * its pre-grouping re-read lists a fresh slide's shapes under other ids than those handed back at creation (measured), so neither an
 * id nor a collection read reaches our own shapes. `BindingCollection.add` takes the live Shape proxy inside the batch that made it,
 * so it needs neither. The document persists the binding (it survived a reopen, measured), and a deleted shape leaves it behind with
 * a `getShape()` that throws; `anchor-binding.ts` deletes it with a redraw and sweeps the dead ones.
 *
 * Runs only behind `supports("1.8")`, a runtime feature check; the manifest requirement governs whether the add-in loads.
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
    // "Shape" as a literal: `PowerPoint.BindingType` is 1.8, and reading the enum throws on a host that does not define it.
    bindings.add(target, "Shape", bindingId);
    return true;
  } catch {
    // Best effort, like the tag write it accompanies: a refused binding must not cost the chart that tag.
    return false;
  }
}

/** The shape a binding names, inside this context (it joins the batch in flight, unlike the repair pass's own run), or undefined if unavailable. */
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
    // Best effort: the caller stays on the handle it already had.
    return undefined;
  }
}
