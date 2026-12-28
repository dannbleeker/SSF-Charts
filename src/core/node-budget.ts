import type { SceneNode } from "./scene";
import { mayBeRemovedByEndPass, type EndPassContext } from "./end-pass";

/**
 * A bound on how many scene nodes one build may accumulate, so a build that is going to be refused
 * stops at the bound instead of finishing first. A caller that will refuse any scene past `max` runs
 * its build inside `withNodeBudget(max, ...)`; the layouts that can grow past it call `checkNodeBudget`
 * with the length of the array they are filling, once per iteration of every loop that adds nodes, and
 * the first call past the bound throws `NodeBudgetExceeded`.
 *
 * WHAT IS COUNTED IS WHAT THE SCENE WILL STILL HOLD. `assertDrawable` counts the scene `buildChart`
 * returns, after the passes at its end have taken nodes out (`end-pass.ts`), so a layout passes the
 * array it is filling along with its count and nodes those passes may remove are not counted. The
 * check stops a build only when the nodes certain to stay already pass `max`; `NodeBudgetExceeded.count`
 * is that number. A small-multiples panel's labels and rectangles are counted only once it is placed
 * (`withNodesHeld`), so a build stopped at the end of a panel can hold that panel's nodes on top of `max`.
 *
 * A build holding more than `RAW_CEILING_FACTOR` times `max` is stopped whatever the ledger says is
 * removable; its `count` is then the nodes held.
 *
 * No budget is installed unless a caller asks. The state is module-level because the build is
 * synchronous: it is set and restored around one call.
 */
export class NodeBudgetExceeded extends Error {
  constructor(
    /** How many nodes the build held, not counting those its end may remove (all of them, past the ceiling), when it was stopped. */
    readonly count: number,
    /** The bound it was stopped at. */
    readonly max: number,
  ) {
    super(`scene passed ${max} nodes (${count})`);
    this.name = "NodeBudgetExceeded";
  }
}

/**
 * How many times the bound a build may hold, whatever the ledger says is removable.
 *
 * The ledger counts as removable every node the end of `buildChart` MAY remove, a superset of what
 * is removed (a node with non-finite coordinates is one, `finiteNodes`), so a grid of +-1e300 values
 * has all its marks "removable" and the ledger never stops it. This ceiling stops it without asking.
 * It must never stop a build whose scene fits: the most a build has held beyond what it returned is
 * 2.31 times (a line chart at width 1 with every label on, `node-budget-raw-ceiling.test.ts`), and 4 leaves room.
 */
const RAW_CEILING_FACTOR = 4;

/** What the check has learned about the arrays a build is filling. */
interface Ledger {
  /** Each array a layout has handed in, and how far into it has been looked at. */
  seen: Map<readonly SceneNode[], number>;
  /** The nodes, in those arrays, that the end of `buildChart` may remove. */
  removable: Set<SceneNode>;
}

const newLedger = (): Ledger => ({ seen: new Map(), removable: new Set() });

let budget = Infinity;
/** Nodes already built that count against this build too: the small-multiples panels before this one. */
let carried = 0;
let ledger: Ledger = newLedger();
let endPass: EndPassContext | null = null;
/** Whether the build is one small-multiples panel, which the composition's own passes go over again. */
let inPanel = false;

/** Run `build` with at most `max` nodes allowed per scene; an enclosing, tighter bound still applies. */
export function withNodeBudget<T>(max: number, build: () => T): T {
  const outer = { budget, carried, ledger, inPanel };
  budget = Math.min(budget, max);
  carried = 0;
  inPanel = false;
  ledger = newLedger();
  try {
    return build();
  } finally {
    ({ budget, carried, ledger, inPanel } = outer);
  }
}

/**
 * Run `build` (one small-multiples panel) as a build that already holds `held` nodes that will stay: its
 * count is `held` plus its own, against the same bound, so the budget sees the whole scene and not one panel
 * of it. The panel is a build of its own for everything else: what it has looked at is not the next one's.
 */
export function withNodesHeld<T>(held: number, build: () => T): T {
  const outer = { carried, ledger, endPass, inPanel };
  carried += held;
  inPanel = true;
  ledger = newLedger();
  try {
    return build();
  } finally {
    ({ carried, ledger, endPass, inPanel } = outer);
  }
}

/** How many nodes the small-multiples panels before this one hold; 0 for a chart of its own. */
export const nodesHeldBefore = (): number => carried;

/**
 * Run `build` (a chart's layout) knowing what the end of `buildChart` will do to what it builds. Only while a
 * bound is installed: an unbounded build asks nothing of the context, so it is not made.
 */
export function withEndPass<T>(context: () => EndPassContext, build: () => T): T {
  if (budget === Infinity) return build();
  const outer = endPass;
  endPass = context();
  try {
    return build();
  } finally {
    endPass = outer;
  }
}

/**
 * What the composition does to a panel's nodes after the panel's own end: `keepInCanvas` drops a label that
 * leaves the canvas at its head or foot and a rectangle cut back to nothing, and `clipTextToFrame` and
 * `aboveLabelFloor` run again at the composition's frame. Where each node ends up is not known yet, so the
 * panel being built counts neither labels nor rectangles; the panels placed before it are counted exactly.
 */
function inPanelPassRemoves(n: SceneNode): boolean {
  return inPanel && (n.kind === "text" || n.kind === "rect");
}

/** How many of the nodes handed in so far the end of `buildChart` may remove; looks only at what is new. */
function removableSoFar(): number {
  if (!endPass && !inPanel) return 0;
  for (const [nodes, from] of ledger.seen) {
    // An array that shrank was rebuilt; its nodes are looked at again (the set holds each once).
    for (let i = nodes.length < from ? 0 : from; i < nodes.length; i++)
      if (inPanelPassRemoves(nodes[i]) || (endPass !== null && mayBeRemovedByEndPass(nodes[i], endPass)))
        ledger.removable.add(nodes[i]);
    ledger.seen.set(nodes, nodes.length);
  }
  return ledger.removable.size;
}

/**
 * Throw `NodeBudgetExceeded` when `count` nodes, less the ones the end of `buildChart` may remove, are already
 * past the installed bound. `nodes` is the array the count is the length of (or part of): without it nothing
 * is taken off.
 */
export function checkNodeBudget(count: number, nodes?: readonly SceneNode[]): void {
  if (budget === Infinity) return;
  if (nodes && !ledger.seen.has(nodes)) ledger.seen.set(nodes, 0);
  const held = carried + count;
  if (held <= budget) return;
  if (held > budget * RAW_CEILING_FACTOR) throw new NodeBudgetExceeded(held, budget);
  const kept = held - removableSoFar();
  if (kept > budget) throw new NodeBudgetExceeded(kept, budget);
}
