/**
 * A bound on how many scene nodes one build may accumulate, so a build that is going to be refused
 * stops at the bound instead of finishing first.
 *
 * The render layer refuses a scene whose nodes pass `MAX_PART_IDS` (`assertDrawable`), but only after
 * the scene exists, and it admits a config on an ESTIMATE that runs several times over the real count
 * (`PREBUILD_SLACK`). A grid the estimate lets through can therefore be built whole, at up to 22 s a
 * build with +-1e300 values (every label is a 300-digit number), and then thrown away. A caller that
 * will refuse any scene past `max` runs its build inside `withNodeBudget(max, ...)`; the layouts that
 * can grow past it call `checkNodeBudget` with the length of the array they are filling, once per
 * iteration of every loop that adds nodes (a category, a heat-map cell, a box, a line's point, a radar
 * spoke), and the first call past the bound throws `NodeBudgetExceeded`. One iteration adds at most a few
 * hundred nodes (a category of 256 series), so a stopped build holds at most 1,200 over `max`.
 *
 * No budget is installed unless a caller asks, so `buildChart` behaves as it always did. The state is
 * module-level because the build is synchronous: it is set and restored around one call and nothing
 * else runs in between.
 */
export class NodeBudgetExceeded extends Error {
  constructor(
    /** How many nodes the build held when it was stopped. */
    readonly count: number,
    /** The bound it was stopped at. */
    readonly max: number,
  ) {
    super(`scene passed ${max} nodes (${count})`);
    this.name = "NodeBudgetExceeded";
  }
}

let budget = Infinity;

/** Run `build` with at most `max` nodes allowed per scene; an enclosing, tighter bound still applies. */
export function withNodeBudget<T>(max: number, build: () => T): T {
  const outer = budget;
  budget = Math.min(outer, max);
  try {
    return build();
  } finally {
    budget = outer;
  }
}

/** Throw `NodeBudgetExceeded` when `count` nodes are already past the installed bound. */
export function checkNodeBudget(count: number): void {
  if (count > budget) throw new NodeBudgetExceeded(count, budget);
}
