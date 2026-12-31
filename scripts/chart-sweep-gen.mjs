/**
 * Random but sensible chart configs for the sweep (`chart-sweep.mjs`).
 *
 * The test suite's sweeps lay ONE option or ONE data shape over the starter
 * data. This draws several at once, on data of its own, so the rare
 * combinations are asked too. A seed gives the same config every time, which is
 * what makes a finding reproducible.
 */

/** mulberry32: small, seeded, and the same on every machine. */
export function rng(seed) {
  let a = seed >>> 0;
  const next = () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
  return {
    next,
    int: (lo, hi) => lo + Math.floor(next() * (hi - lo + 1)),
    pick: (list) => list[Math.floor(next() * list.length)],
    chance: (p) => next() < p,
  };
}

const SHORT = [
  "North",
  "South",
  "East",
  "West",
  "Retail",
  "Online",
  "Core",
  "Other",
  "APAC",
  "EMEA",
  "Nordics",
  "Benelux",
];
const LONG = [
  "North America",
  "Professional services",
  "Western Europe",
  "Direct to consumer",
  "Research and development",
];
const PERIODS = ["2019", "2020", "2021", "2022", "2023", "2024", "2025", "2026", "2027", "2028", "2029", "2030"];

/** How the numbers of one chart look. `ordinary` is the one where no label has an excuse to be missing. */
const PROFILES = {
  ordinary: (r) => r.int(20, 90),
  "wide range": (r) => r.pick([3, 7, 40, 250, 900]) + r.int(0, 9),
  negatives: (r) => r.int(-60, 90),
  "zeros and blanks": (r) => r.pick([null, 0, 12, 35, 60, 80]),
  decimals: (r) => r.int(10, 900) / 10,
  millions: (r) => r.int(2, 90) * 1234567,
  "under one": (r) => r.int(1, 99) / 100,
};

/** Frames in points that a chart on a 960x540 slide is really given. */
export const SIZES = [
  [240, 180],
  [300, 360],
  [360, 240],
  [480, 300],
  [480, 300],
  [640, 360],
  [720, 405],
  [900, 480],
  [960, 540],
];
const FONTS = [8, 10, 10, 10, 12, 14, 18];

const DECORATIONS = {
  segmentLabels: () => true,
  seriesLabels: () => true,
  totals: () => true,
  grandTotal: () => true,
  categoryAxis: () => true,
  valueAxis: (r) => r.pick([true, "datamarks"]),
  gridlines: () => true,
  labelContent: (r) => r.pick([["percent"], ["value", "percent"], ["series", "value"], ["category", "value"]]),
  cagr: (r, n) => ({ from: 0, to: n - 1 }),
  difference: (r, n) => ({ from: r.int(0, n - 1), to: r.int(0, n - 1), percent: r.chance(0.5) }),
  variance: () => ({ actual: 1, reference: 0 }),
  valueLines: (r) =>
    r.pick([[{ mode: "mean" }], [{ mode: "value", value: 45 }], [{ mode: "mean" }, { mode: "value", value: 60 }]]),
  connectors: () => true,
  callouts: (r, n) => [{ text: r.pick(["Launch", "Price change", "New contract signed"]), category: r.int(0, n - 1) }],
  bands: (r) => [
    { axis: r.pick(["x", "y"]), from: 1, to: r.pick([2, 40, 70]), label: r.pick(["Target", "Forecast period"]) },
  ],
  hundredPercentNote: () => true,
  forecastFrom: (r, n) => r.int(1, n - 1),
  quadrants: () => ({ x: 50, y: 50, labels: ["Stars", "Question marks", "Cash cows", "Dogs"] }),
  marginals: (r) => r.pick(["x", "y", "both"]),
  barStyle: (r) => r.pick(["lollipop", "dot", "range"]),
  fillBetween: () => [0, 1],
  stepped: (r) => r.pick(["before", "after", "center"]),
  smooth: () => true,
  bridgeGaps: () => true,
  bump: () => true,
  slope: () => true,
  trajectory: () => true,
  summaryBars: () => true,
  criticalPath: () => true,
  sparkline: () => true,
};

const OPTIONS = {
  horizontal: () => true,
  scale: (r) => r.pick([{ min: 0, max: 100 }, { max: 500 }, { min: -50 }, { min: 10 }]),
  segmentOrder: (r) => r.pick(["reverse", "ascending", "descending"]),
  categorySort: (r) => r.pick(["ascending", "descending"]),
  secondaryAxis: () => true,
  axisBreak: () => ({ from: 100, to: 800 }),
  valueAxisTitle: (r) => r.pick(["€m", "$m", "Units", "DKK million"]),
  logScale: () => true,
  gapWidth: (r) => r.pick([0, 20, 150, 300]),
  overlap: (r) => r.pick([-20, 30, 80]),
  footnote: () => "Source: company reports",
  pareto: () => true,
  multiples: (r) => ({ columns: r.int(2, 3) }),
  otherBucket: () => ({ max: 3 }),
  pie: (r) => r.pick([{ explode: [0] }, { semi: true }, { variableRadius: true }, { breakout: [2, 3] }]),
  tilemap: (r) => r.pick([{ shape: "hex" }, { glyph: "bars" }]),
  butterfly: () => ({ split: 1 }),
  heatmap: (r) =>
    r.pick([{ totals: "both" }, { mode: "diverging" }, { symbols: "sign" }, { sizeEncode: true }, { cluster: true }]),
  boxplot: (r) => r.pick([{ showMean: true }, { notch: true, jitter: true }, { meanSd: true }]),
  scatter: (r) => r.pick([{ spread: "x" }, { markers: ["circle", "diamond", "star"] }, { trendDegree: 2 }]),
  gantt: (r) => r.pick([{ lanes: "owner" }, { workdays: true }]),
  radar: (r) => r.pick([{ perSpoke: true }, { bars: true }, { stacked: true }]),
  combo: (r) =>
    r.pick([
      { columns: "clustered" },
      { columns: "stacked100" },
      { columns: "area" },
      { columns: "mekko" },
      { columns: "waterfall" },
      { lineAxes: "independent" },
    ]),
};

/** Options that only mean something on one kind; asked only there, so they are not wasted draws. */
const OWN_KIND = {
  pie: ["pie", "doughnut"],
  tilemap: ["tilemap"],
  butterfly: ["butterfly"],
  heatmap: ["heatmap"],
  boxplot: ["boxplot"],
  scatter: ["scatter", "bubble"],
  gantt: ["gantt"],
  radar: ["radar"],
  combo: ["combo"],
};

function names(r, n, pool) {
  const left = [...pool];
  return Array.from({ length: n }, (_, i) =>
    left.length ? left.splice(r.int(0, left.length - 1), 1)[0] : `Item ${i + 1}`,
  );
}

const row = (name, values, more) => ({ name, values, ...more });

/** Data of the shape each kind's layout requires. */
function dataFor(r, kind, sample, value, pool) {
  const list = (n, f) => Array.from({ length: n }, (_, i) => f(i));
  const positive = (i) => {
    const v = value(r, i);
    return v == null ? v : Math.abs(v);
  };
  const periods = (n) => PERIODS.slice(PERIODS.length - n - 2, PERIODS.length - 2);
  const cartesian = (minS, maxS, maxC = 8) => {
    const n = r.int(2, maxC);
    const s = r.int(minS, maxS);
    const series = names(r, s, pool);
    return {
      categories: r.chance(0.5) && n <= 10 ? periods(n) : names(r, n, pool),
      series: list(s, (i) =>
        row(
          series[i],
          list(n, () => value(r)),
        ),
      ),
    };
  };
  switch (kind) {
    case "stacked":
    case "clustered":
    case "stacked100":
    case "mekko":
    case "area":
      return cartesian(1, 4);
    case "line":
      return cartesian(1, 4, 10);
    case "combo": {
      const d = cartesian(2, 3, 7);
      d.series.push(
        row(
          "Margin %",
          list(d.categories.length, () => r.int(8, 45)),
          { type: r.pick(["line", "line", "marker"]) },
        ),
      );
      return d;
    }
    case "waterfall": {
      const n = r.int(4, 9);
      const categories = names(r, n, pool);
      const values = list(n, (i) => (i === 0 ? Math.abs(value(r) ?? 50) : value(r)));
      values[n - 1] = 0;
      return { categories, series: [row("Delta", values)] };
    }
    case "butterfly": {
      const n = r.int(2, 8);
      const s = names(r, 2, pool);
      return { categories: names(r, n, pool), series: s.map((name) => row(name, list(n, positive))) };
    }
    case "pie":
    case "doughnut":
    case "funnel": {
      const n = r.int(2, 8);
      const values = list(n, positive);
      if (kind === "funnel") values.sort((a, b) => (b ?? 0) - (a ?? 0));
      return { categories: names(r, n, pool), series: [row("Revenue", values)] };
    }
    case "cascade": {
      const n = r.int(3, 5);
      let left = r.int(800, 9000);
      return {
        categories: list(n, (i) => `${sample.data.categories[i % 4]}`),
        series: [
          row(
            "Volume",
            list(n, () => (left = Math.round(left * (0.55 + r.next() * 0.4)))),
          ),
        ],
      };
    }
    case "treemap": {
      const n = r.int(3, 10);
      const flat = names(r, n, pool);
      const nested = r.chance(0.4);
      return {
        categories: flat.map((name, i) => (nested ? `${i % 2 ? "Europe" : "Asia"} | ${name}` : name)),
        series: [row("Revenue", list(n, positive))],
      };
    }
    case "sunburst": {
      const n = r.int(4, 10);
      const items = names(r, n, pool);
      return {
        categories: items.map((name, i) => `${["EMEA", "Americas", "APAC"][i % 3]} | ${name}`),
        series: [row("Revenue", list(n, positive))],
      };
    }
    case "waffle": {
      const n = r.int(1, 4);
      return {
        categories: names(r, n, pool),
        series: [
          row(
            "Share",
            list(n, () => r.int(8, 24)),
          ),
        ],
      };
    }
    case "heatmap": {
      const n = r.int(2, 10);
      const s = r.int(2, 6);
      const rows = names(r, s, pool);
      return {
        categories: periods(n),
        series: list(s, (i) =>
          row(
            rows[i],
            list(n, () => value(r)),
          ),
        ),
      };
    }
    case "tilemap": {
      const codes = names(r, r.int(3, 11), sample.data.categories);
      return {
        categories: codes,
        series: [
          row(
            "Revenue",
            list(codes.length, () => value(r)),
          ),
        ],
      };
    }
    case "radar": {
      const n = r.int(3, 8);
      const s = names(r, r.int(1, 3), pool);
      return {
        categories: names(r, n, pool),
        series: s.map((name) =>
          row(
            name,
            list(n, () => r.int(1, 5)),
          ),
        ),
      };
    }
    case "scatter":
    case "bubble": {
      const n = r.int(3, 16);
      const series = [
        row(
          "X",
          list(n, () => r.int(0, 100)),
        ),
        row(
          "Y",
          list(n, () => r.int(0, 100)),
        ),
      ];
      if (kind === "bubble")
        series.push(
          row(
            "Size",
            list(n, () => r.int(5, 100)),
          ),
        );
      if (r.chance(0.6))
        series.push(
          row(
            "Group",
            list(n, () => r.int(1, 3)),
          ),
        );
      return { categories: names(r, n, pool), series };
    }
    case "gantt": {
      const n = r.int(3, 9);
      const start = list(n, (i) => i * 2 + r.int(0, 3));
      const end = start.map((s) => s + r.int(1, 8));
      return {
        categories: names(r, n, pool),
        series: [
          row("Start", start),
          row("End", end),
          row(
            "Milestone",
            start.map((s, i) => (r.chance(0.25) ? end[i] : null)),
          ),
        ],
      };
    }
    case "boxplot": {
      const n = r.int(2, 6);
      const boxes = list(n, () => list(5, () => r.int(1, 90)).sort((a, b) => a - b));
      return {
        categories: names(r, n, pool),
        series: ["Min", "Q1", "Median", "Q3", "Max"].map((name, q) =>
          row(
            name,
            boxes.map((b) => b[q]),
          ),
        ),
      };
    }
    case "violin": {
      const n = r.int(2, 4);
      return {
        categories: names(r, n, pool),
        series: list(r.int(6, 14), (i) =>
          row(
            `s${i + 1}`,
            list(n, (c) => 100 * (c + 1) + r.int(0, 90)),
          ),
        ),
      };
    }
    case "candlestick": {
      const n = r.int(4, 14);
      const days = list(n, () => {
        const q = list(4, () => r.int(30, 90)).sort((a, b) => a - b);
        const up = r.chance(0.5);
        return [up ? q[1] : q[2], q[3], q[0], up ? q[2] : q[1]];
      });
      return {
        categories: list(n, (i) => `D${i + 1}`),
        series: ["Open", "High", "Low", "Close"].map((name, q) =>
          row(
            name,
            days.map((d) => d[q]),
          ),
        ),
      };
    }
    default:
      return sample.data;
  }
}

/**
 * The config for `seed`, with what the checks need to know about how it was drawn.
 * `engine` is the built library: its kinds and starter configs.
 */
export function configFor(seed, engine) {
  const r = rng(seed);
  const kinds = engine.CHART_KINDS.map((k) => k.kind);
  const kind = kinds[seed % kinds.length];
  const sample = engine.sampleConfig(kind);
  const profile = r.chance(0.45) ? "ordinary" : r.pick(Object.keys(PROFILES));
  const longNames = r.chance(0.2);
  const data = dataFor(r, kind, sample, PROFILES[profile], longNames ? [...LONG, ...SHORT] : SHORT);
  const [width, height] = r.pick(SIZES);
  const cfg = {
    kind,
    width,
    height,
    title: r.chance(0.8) ? sample.title : undefined,
    data,
    style: { fontSize: r.pick(FONTS) },
    decorations: { ...sample.decorations },
  };
  for (const key of ["waterfall", "map"]) if (sample[key]) cfg[key] = structuredClone(sample[key]);
  if (kind === "waterfall") cfg.waterfall = { totalIndices: [data.categories.length - 1] };
  // The starter's own CAGR may name categories this data does not have.
  delete cfg.decorations.cagr;

  const n = data.categories.length;
  const pool = [
    ...Object.keys(DECORATIONS).map((k) => ["decorations", k]),
    ...Object.keys(OPTIONS)
      .filter((k) => !OWN_KIND[k] || OWN_KIND[k].includes(kind))
      .map((k) => ["top", k]),
  ];
  const own = pool.filter(([where, k]) => where === "top" && OWN_KIND[k]);
  const count = r.pick([0, 1, 1, 2, 2, 3, 4]);
  for (let i = 0; i < count; i++) {
    const [where, key] = own.length && r.chance(0.3) ? r.pick(own) : r.pick(pool);
    if (where === "top") cfg[key] = OPTIONS[key](r, n);
    else cfg.decorations[key] = DECORATIONS[key](r, n);
  }
  // A bump chart's values are ranks, one of each per period; anything else is not data the option is for.
  if (kind === "line" && cfg.decorations.bump) {
    const ranks = data.categories.map(() => {
      const left = data.series.map((_, i) => i + 1);
      return data.series.map(() => left.splice(r.int(0, left.length - 1), 1)[0]);
    });
    data.series.forEach((s, i) => (s.values = ranks.map((column) => column[i])));
  }
  if (cfg.title === undefined) delete cfg.title;
  return { cfg, profile, longNames };
}
