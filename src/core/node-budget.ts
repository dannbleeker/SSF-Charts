import type { SceneNode } from "./scene";
import { mayBeRemovedByEndPass, type EndPassContext } from "./end-pass";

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
 * WHAT IS COUNTED IS WHAT THE SCENE WILL STILL HOLD. The scene `assertDrawable` counts is the one
 * `buildChart` returns, after the passes at its end have taken nodes out (`end-pass.ts` lists them): a
 * 3202-category column chart builds 131,324 nodes and returns 128,122, and a count of what the layout
 * held refused a scene the render layer admits. So a layout passes the array it is filling along with
 * its count, and nodes in it that those passes may remove are not counted. The check stops a build only
 * when the nodes that are certain to stay already pass `max`, which is when the scene `buildChart` would
 * have returned passes it too (anything added later only adds). `NodeBudgetExceeded.count` is that
 * number, so a stopped build's count is at most 1,200 over `max` as before. The nodes held can be more
 * (every one the end may remove is kept until the build stops); only the count is bounded. The 1,200 is for one
 * chart: a small-multiples build stopped at the end of a panel holds that panel's nodes on top of `max`, because a
 * panel's labels and rectangles are counted only once it is placed (`withNodesHeld`).
 *
 * A build that holds more than `RAW_CEILING_FACTOR` times `max` is stopped whatever the ledger says is removable
 * (see below); its `count` is then the nodes held.
 *
 * No budget is installed unless a caller asks, so `buildChart` behaves as it always did. The state is
 * module-level because the build is synchronous: it is set and restored around one call and nothing
 * else runs in between.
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
 * HOW MANY TIMES THE BOUND THE NODES A BUILD HOLDS MAY REACH, whatever the ledger says is removable.
 *
 * The ledger takes off every node the end of `buildChart` MAY remove, and a node whose coordinates are not finite
 * is one of them (`finiteNodes`), so a grid of +-1e300 values has all of its marks "removable" and the check
 * above never stops it: a 4096 x 16 line chart held 200,691 nodes (1.53 times the bound) and the passes after
 * it took minutes. The ledger is a SUPERSET of what is removed, so it can only be trusted for what it keeps, not
 * for how much it lets pile up. This ceiling is the other half: a build holding more than this many nodes is
 * stopped without asking the ledger.
 *
 * It must never stop a build whose scene fits, so it is set past anything a scene that fits has been built
 * from. What a build may hold beyond what it returns is the text its end passes cut (a name a narrow plot
 * clipped to "", a label under the floor, ...), and the most that has been measured is 2.31 times what was
 * returned (a line chart at width 1 with every label on, `node-budget-raw-ceiling.test.ts`: raw 1,401 held for a
 * scene of 606; 2.0 would have refused it). 4 leaves the next-worst family almost twice that again. A scene
 * that fits is under 1 times the bound, so a build that fits holds at most 4 times it at its peak.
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
