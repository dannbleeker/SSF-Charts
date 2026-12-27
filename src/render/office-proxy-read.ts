/**
 * Reading an Office.js proxy without letting it take the draw down.
 *
 * An unloaded property THROWS `PropertyNotLoaded` on access rather than answering undefined, and a host that
 * half-answers is the normal case here. Each function turns a refusal into a value a caller can branch on. No Office.js
 * calls and no module state, so they are testable without a host.
 */

/**
 * Release a proxy's client-side memory once its loaded values have been read: Office.js keeps every proxy touched in a
 * `run` alive until the context is disposed, and a deck-wide scan creates a shape proxy and a tag proxy per shape on
 * every slide. Best-effort: a null-object proxy may not expose untrack.
 */
export function untrack(obj: unknown): void {
  try {
    (obj as { untrack?: () => void })?.untrack?.();
  } catch {
    /* not a tracked proxy on this host */
  }
}

/**
 * Put a `getItemOrNullObject` proxy into the next sync, so that `isNullObject` answers once that sync lands.
 *
 * `load("isNullObject")` is not a reliable way to do this: `isNullObject` is a flag Office.js sets from the RESPONSE to a
 * load of real properties, so asking for it by name can select nothing the host knows, leave the proxy out of the sync,
 * and make the flag throw `PropertyNotLoaded` (with no `errorLocation`). Measured: PowerPoint on the web did populate the
 * flag from `load("isNullObject")`, so there this is a harmless no-op; it stays because loading a real property is
 * correct on every host. `id` because every proxy resolved this way is a Slide or a Shape.
 */
export function queueNullCheck(proxy: { load(propertyNames: string): void }): void {
  proxy.load("id");
}

/**
 * A collection's `items`, or `undefined` when the host never answered the load that was queued for it.
 *
 * PowerPoint on the web answers a shape-collection read short, and at the limit with nothing at all; Office.js then
 * leaves the collection unpopulated and the plain `.items` read throws `PropertyNotLoaded`. A collection that did not
 * answer is one we know nothing about: every caller must decide what to do with the gap, and none may report it as "no
 * charts here" without saying so.
 */
export function loadedItems<T>(collection: { items: T[] }): T[] | undefined {
  try {
    const items = collection.items;
    return Array.isArray(items) ? items : undefined;
  } catch {
    return undefined;
  }
}

/**
 * A loaded property, or `undefined` when the host did not answer for it (a proxy whose load was queued in a failed sync
 * throws on every property read).
 */
export function loadedValue<T>(read: () => T): T | undefined {
  try {
    return read();
  } catch {
    return undefined;
  }
}

/**
 * Whether the host CONFIRMED this object exists. "The host said it is gone" and "the host never answered" are both
 * false: a caller that cannot tell must behave as if the object is absent, since every use guards a delete or a redraw.
 */
export function isLive(proxy: { isNullObject: boolean }): boolean {
  return loadedValue(() => proxy.isNullObject) === false;
}

/**
 * Did the host answer for a shape that arrived as a COLLECTION ITEM? `isLive` needs a `...OrNullObject` lookup; a
 * collection item has no null-object flag and reads `undefined`, so `isLive` would call it dead. Its `id` (loaded by
 * `queueGroupMembers` as `items/id`) is the host's positive answer instead.
 */
export function isConfirmedMember(proxy: { id: string }): boolean {
  return Boolean(loadedValue(() => proxy.id));
}

/**
 * Did the host ANSWER for this object at all, either way? The other half of `isLive`, which folds silence in with
 * absence, right wherever the next step is a delete. An UPDATE that does the same is wrong: a chart the host merely
 * would not resolve is still on the slide, and doing nothing to it is a silent no-op on something the user can see.
 * (Measured: 46 of the 47 recorded `explode a degraded picture` failures carried `idRefusals > 0`.)
 */
export function hostAnswered(proxy: { isNullObject: boolean }): boolean {
  return loadedValue(() => proxy.isNullObject) !== undefined;
}

/**
 * A tag's value, or undefined for "absent, or the host did not say". Either raw read throws `PropertyNotLoaded` if the
 * load did not land; a tag nobody can read degrades to not re-editable, never a throw.
 */
export function tagValue(tag: { isNullObject: boolean; value: string }): string | undefined {
  if (!isLive(tag)) return undefined;
  const v = loadedValue(() => tag.value);
  return typeof v === "string" && v ? v : undefined;
}
