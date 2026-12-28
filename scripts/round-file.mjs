/**
 * A round log or crash record as the archive's readers may take it: its lists are lists and hold only what belongs in them. A record cut short or
 * edited by hand can have anything inside a sound top level, and one odd value must cost that value and not the whole report.
 */
const isObject = (v) => v !== null && typeof v === "object" && !Array.isArray(v);
const objectsOf = (v) => (Array.isArray(v) ? v.filter(isObject) : undefined);

/**
 * An object to count by a name a record holds. A plain `{}` already answers to "constructor" and "__proto__", so a scenario of that
 * name stopped the report or was added to a function.
 */
export const tally = () => Object.create(null);

/** `log` with every list its readers walk made sound, or null when it is no object at all. */
export function soundRound(log) {
  if (!isObject(log)) return null;
  const out = { ...log };
  for (const key of ["findings", "selftest"]) if (key in out) out[key] = objectsOf(out[key]);
  // A crash record's steps are lines of text, a round's are objects.
  if ("steps" in out)
    out.steps = Array.isArray(out.steps) ? out.steps.filter((s) => typeof s === "string" || isObject(s)) : undefined;
  if ("trace" in out)
    out.trace = isObject(out.trace)
      ? { ...out.trace, ...("entries" in out.trace ? { entries: objectsOf(out.trace.entries) } : {}) }
      : undefined;
  if ("deck" in out)
    out.deck = isObject(out.deck)
      ? {
          ...out.deck,
          ...("inventory" in out.deck ? { inventory: objectsOf(out.deck.inventory) } : {}),
          ...("newSlides" in out.deck
            ? { newSlides: Array.isArray(out.deck.newSlides) ? out.deck.newSlides : undefined }
            : {}),
        }
      : undefined;
  return out;
}
