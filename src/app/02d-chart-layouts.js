// Pure data and layout calculations for the additional chart types: stacked
// and 100%-stacked column/bar/area, radar, bubble, box-and-whisker, funnel,
// treemap and sunburst. Nothing here touches the DOM or React, so the chart
// model (which validates and inspects the data) and the SVG renderer share it
// and it can be unit tested on its own.

const stackedChartKinds = {
    stackedColumn: { orientation: "column", percent: false },
    stackedBar: { orientation: "bar", percent: false },
    stackedArea: { orientation: "area", percent: false },
    percentColumn: { orientation: "column", percent: true },
    percentBar: { orientation: "bar", percent: true },
    percentArea: { orientation: "area", percent: true },
  },
  advancedChartKinds = [
    ...Object.keys(stackedChartKinds),
    "radar",
    "bubble",
    "boxWhisker",
    "funnel",
    "treemap",
    "sunburst",
  ],
  // Kinds that plot exactly one value series.
  singleSeriesChartKinds = [
    "pie",
    "donut",
    "waterfall",
    "histogram",
    "sparkline",
    "funnel",
    "treemap",
    "sunburst",
  ],
  chartKindLabels = {
    column: "Column",
    bar: "Bar",
    line: "Line",
    area: "Area",
    pie: "Pie",
    donut: "Doughnut",
    scatter: "Scatter",
    combo: "Combo",
    waterfall: "Waterfall",
    histogram: "Histogram",
    sparkline: "Sparkline",
    stackedColumn: "Stacked column",
    stackedBar: "Stacked bar",
    stackedArea: "Stacked area",
    percentColumn: "100% stacked column",
    percentBar: "100% stacked bar",
    percentArea: "100% stacked area",
    radar: "Radar",
    bubble: "Bubble",
    boxWhisker: "Box and whisker",
    funnel: "Funnel",
    treemap: "Treemap",
    sunburst: "Sunburst",
  },
  hierarchySeparator = " / ",
  maxHierarchyDepth = 6,
  maxHierarchyNodes = 2000;

/* ---------------------------- stacking ---------------------------- */

/**
 * Stacks series on top of each other per category.
 * `seriesValues[s][p]` is the value (number or null) of series s at point p.
 * Positive values stack upward from zero and negative values downward, as
 * Excel does. With `cumulative` (used for area charts) every value is added
 * to the running sum instead. With `percent`, every category is scaled so its
 * absolute values add up to 100; a category that adds up to zero stays zero.
 */
function stackSeries(seriesValues, percent = false, cumulative = false) {
  const pointCount = Math.max(0, ...seriesValues.map((values) => values.length)),
    segments = [];
  let min = 0,
    max = 0;
  const totals = Array.from({ length: pointCount }, (unused, point) => {
    const absoluteTotal = seriesValues.reduce(
        (sum, values) => sum + Math.abs(values[point] ?? 0),
        0,
      ),
      scale = percent ? (absoluteTotal === 0 ? 0 : 100 / absoluteTotal) : 1;
    let positive = 0,
      negative = 0;
    seriesValues.forEach((values, series) => {
      const raw = values[point];
      if (raw === null || raw === undefined) return;
      const value = raw * scale;
      let start, end;
      if (cumulative) {
        // Area charts stack by running sum, so the layers never cross.
        start = positive;
        end = positive + value;
        positive = end;
      } else if (value >= 0) {
        start = positive;
        end = positive + value;
        positive = end;
      } else {
        start = negative;
        end = negative + value;
        negative = end;
      }
      min = Math.min(min, start, end);
      max = Math.max(max, start, end);
      segments.push({ series, point, start, end, value, raw });
    });
    return { positive, negative, total: positive + negative };
  });
  return { segments, totals, min, max };
}

/* --------------------------- box and whisker ---------------------------- */

/** Quantile of an ascending array; "exclusive" is Excel's default box method. */
function quantile(sortedValues, p, method = "exclusive") {
  const n = sortedValues.length;
  if (!n) return Number.NaN;
  if (n === 1) return sortedValues[0];
  const position =
    method === "inclusive" ? 1 + p * (n - 1) : p * (n + 1);
  if (position <= 1) return sortedValues[0];
  if (position >= n) return sortedValues[n - 1];
  const lower = Math.floor(position),
    fraction = position - lower;
  return (
    sortedValues[lower - 1] +
    fraction * (sortedValues[lower] - sortedValues[lower - 1])
  );
}

/**
 * Five-number summary with Tukey whiskers: the whiskers reach the most
 * extreme values within 1.5 interquartile ranges of the box; values beyond are
 * outliers.
 */
function boxStats(values, method = "exclusive") {
  const sorted = values.filter(Number.isFinite).sort((a, b) => a - b),
    n = sorted.length;
  if (!n) return null;
  const q1 = quantile(sorted, 0.25, method),
    median = quantile(sorted, 0.5, method),
    q3 = quantile(sorted, 0.75, method),
    iqr = q3 - q1,
    lowerFence = q1 - 1.5 * iqr,
    upperFence = q3 + 1.5 * iqr,
    inside = sorted.filter((value) => value >= lowerFence && value <= upperFence);
  return {
    n,
    min: sorted[0],
    max: sorted[n - 1],
    mean: sorted.reduce((sum, value) => sum + value, 0) / n,
    q1,
    median,
    q3,
    iqr,
    lowerWhisker: inside.length ? inside[0] : q1,
    upperWhisker: inside.length ? inside[inside.length - 1] : q3,
    outliers: sorted.filter((value) => value < lowerFence || value > upperFence),
  };
}

/* ------------------------------ funnel ------------------------------- */

/**
 * Centered bars whose widths are proportional to the stage values, in the
 * order given. Returns null when no stage is positive.
 */
function funnelStages(stages, { width, height, gap = 4 }) {
  const maxValue = Math.max(0, ...stages.map((stage) => stage.value));
  if (!(maxValue > 0)) return null;
  const barHeight = (height - gap * (stages.length - 1)) / stages.length,
    first = stages[0].value;
  return stages.map((stage, index) => ({
    ...stage,
    index,
    width: (stage.value / maxValue) * width,
    x: (width - (stage.value / maxValue) * width) / 2,
    y: index * (barHeight + gap),
    height: barHeight,
    percentOfFirst: first > 0 ? stage.value / first : null,
    percentOfPrevious:
      index > 0 && stages[index - 1].value > 0
        ? stage.value / stages[index - 1].value
        : null,
  }));
}

/* ------------------------------ bubble ------------------------------- */

/** Radius that makes the bubble's area proportional to its size. */
function bubbleRadius(size, maxSize, maxRadius, minRadius = 2) {
  if (!(size > 0) || !(maxSize > 0)) return minRadius;
  return Math.max(minRadius, maxRadius * Math.sqrt(size / maxSize));
}

/* ------------------------------ radar -------------------------------- */

/** Point on spoke `index` of `count` at `fraction` (0..1) of the radius; spoke 0 points up. */
function radarPoint(cx, cy, radius, index, count, fraction) {
  const angle = -Math.PI / 2 + (index * 2 * Math.PI) / count;
  return {
    x: cx + Math.cos(angle) * radius * fraction,
    y: cy + Math.sin(angle) * radius * fraction,
  };
}

/* --------------------- hierarchy: treemap and sunburst --------------------- */

/**
 * Builds a tree from labelled values. A label such as "Europe / France" is the
 * path Europe > France; labels without the separator are top-level leaves.
 * Zero, blank and non-finite values are skipped; negative values are reported
 * in `negative`. A label that is both a leaf and the parent of others keeps its
 * own value as an extra child named "<name> (direct)".
 */
function buildHierarchy(entries, separator = hierarchySeparator) {
  const root = { name: "", path: [], children: [], self: 0, value: 0, depth: 0 },
    negative = [];
  let nodeCount = 0,
    tooDeep = false;
  for (const entry of entries) {
    const value = entry.value;
    if (!Number.isFinite(value) || value === 0) continue;
    if (value < 0) {
      negative.push(entry);
      continue;
    }
    const parts = String(entry.label ?? "")
      .split(separator)
      .map((part) => part.trim())
      .filter(Boolean);
    if (!parts.length) parts.push("(blank)");
    if (parts.length > maxHierarchyDepth) {
      tooDeep = true;
      continue;
    }
    let node = root;
    parts.forEach((part, level) => {
      let child = node.children.find(
        (candidate) => candidate.name.toLowerCase() === part.toLowerCase(),
      );
      if (!child) {
        child = {
          name: part,
          path: [...node.path, part],
          children: [],
          self: 0,
          value: 0,
          depth: level + 1,
          rows: [],
        };
        node.children.push(child);
        nodeCount++;
      }
      node = child;
    });
    node.self += value;
    node.rows.push(entry.row);
  }
  const finish = (node) => {
    if (node.children.length && node.self > 0) {
      node.children.push({
        name: `${node.name} (direct)`,
        path: [...node.path, `${node.name} (direct)`],
        children: [],
        self: node.self,
        value: node.self,
        depth: node.depth + 1,
        rows: node.rows,
      });
      node.self = 0;
    }
    node.children.forEach(finish);
    node.value = node.children.length
      ? node.children.reduce((sum, child) => sum + child.value, 0)
      : node.self;
    node.children.sort((a, b) => b.value - a.value);
  };
  finish(root);
  return {
    root,
    negative,
    nodeCount,
    tooDeep,
    tooLarge: nodeCount > maxHierarchyNodes,
    maxDepth: hierarchyDepth(root),
  };
}

function hierarchyDepth(node) {
  return node.children.length
    ? 1 + Math.max(...node.children.map(hierarchyDepth))
    : 0;
}

/**
 * Squarified treemap (Bruls, Huizing and van Wijk). Returns rectangles for
 * every node below the root; `leaf` marks the nodes that have no children.
 * Child rectangles are inset by `padding` inside their parent.
 */
function treemapLayout(root, rect, padding = 2) {
  const rectangles = [];
  const layoutChildren = (node, area) => {
    if (!node.children.length || !(area.w > 0) || !(area.h > 0)) return;
    const total = node.value,
      queue = node.children.filter((child) => child.value > 0),
      scale = (area.w * area.h) / total;
    let free = { ...area },
      row = [];
    const worst = (candidateRow, side) => {
      const areas = candidateRow.map((child) => child.value * scale),
        sum = areas.reduce((a, b) => a + b, 0),
        largest = Math.max(...areas),
        smallest = Math.min(...areas);
      return Math.max(
        (side * side * largest) / (sum * sum),
        (sum * sum) / (side * side * smallest),
      );
    };
    const place = (placedRow) => {
      const sum = placedRow.reduce((a, child) => a + child.value * scale, 0),
        horizontal = free.w >= free.h,
        side = horizontal ? free.h : free.w,
        thickness = side > 0 ? sum / side : 0;
      let offset = 0;
      for (const child of placedRow) {
        const length = side > 0 ? (child.value * scale) / thickness : 0,
          box = horizontal
            ? { x: free.x, y: free.y + offset, w: thickness, h: length }
            : { x: free.x + offset, y: free.y, w: length, h: thickness };
        offset += length;
        const entry = {
          node: child,
          depth: child.depth,
          leaf: !child.children.length,
          ...box,
        };
        rectangles.push(entry);
        const inner = {
          x: box.x + padding,
          y: box.y + padding,
          w: box.w - 2 * padding,
          h: box.h - 2 * padding,
        };
        layoutChildren(child, inner);
      }
      free = horizontal
        ? { x: free.x + thickness, y: free.y, w: free.w - thickness, h: free.h }
        : { x: free.x, y: free.y + thickness, w: free.w, h: free.h - thickness };
    };
    for (const child of queue) {
      const side = Math.min(free.w, free.h);
      if (!row.length || worst([...row, child], side) <= worst(row, side))
        row.push(child);
      else {
        place(row);
        row = [child];
      }
    }
    if (row.length) place(row);
  };
  layoutChildren(root, rect);
  return rectangles;
}

/**
 * Concentric rings: ring `depth` spans [innerRadius + (depth-1)·t,
 * innerRadius + depth·t]; a node's angle is proportional to its value within
 * its parent's angle.
 */
function sunburstLayout(root, { innerRadius, outerRadius }) {
  const levels = hierarchyDepth(root);
  if (!levels) return [];
  const thickness = (outerRadius - innerRadius) / levels,
    arcs = [];
  const walk = (node, startAngle, endAngle) => {
    let cursor = startAngle;
    for (const child of node.children) {
      const span = ((endAngle - startAngle) * child.value) / node.value,
        arc = {
          node: child,
          depth: child.depth,
          startAngle: cursor,
          endAngle: cursor + span,
          r0: innerRadius + (child.depth - 1) * thickness,
          r1: innerRadius + child.depth * thickness,
        };
      arcs.push(arc);
      walk(child, arc.startAngle, arc.endAngle);
      cursor += span;
    }
  };
  walk(root, -Math.PI / 2, (3 * Math.PI) / 2);
  return arcs;
}

/** SVG path for an annular sector; a full turn is drawn as two half arcs. */
function annularSectorPath(cx, cy, r0, r1, startAngle, endAngle) {
  const point = (radius, angle) => [
      cx + Math.cos(angle) * radius,
      cy + Math.sin(angle) * radius,
    ],
    format = (pair) => `${pair[0].toFixed(2)} ${pair[1].toFixed(2)}`;
  if (endAngle - startAngle >= 2 * Math.PI - 1e-9) {
    const middle = startAngle + Math.PI,
      ring = (radius, from, to, sweep) =>
        `A${radius} ${radius} 0 0 ${sweep} ${format(point(radius, to))}`;
    return [
      `M${format(point(r1, startAngle))}`,
      ring(r1, startAngle, middle, 1),
      ring(r1, middle, startAngle + 2 * Math.PI, 1),
      r0 > 0
        ? `M${format(point(r0, startAngle))} ${ring(r0, startAngle, middle, 1)} ${ring(r0, middle, startAngle + 2 * Math.PI, 1)}`
        : "",
      "Z",
    ]
      .filter(Boolean)
      .join(" ");
  }
  const large = endAngle - startAngle > Math.PI ? 1 : 0;
  return [
    `M${format(point(r1, startAngle))}`,
    `A${r1} ${r1} 0 ${large} 1 ${format(point(r1, endAngle))}`,
    r0 > 0
      ? `L${format(point(r0, endAngle))} A${r0} ${r0} 0 ${large} 0 ${format(point(r0, startAngle))}`
      : `L${format([cx, cy])}`,
    "Z",
  ].join(" ");
}

export {
  advancedChartKinds,
  annularSectorPath,
  boxStats,
  bubbleRadius,
  buildHierarchy,
  chartKindLabels,
  funnelStages,
  hierarchyDepth,
  hierarchySeparator,
  quantile,
  radarPoint,
  singleSeriesChartKinds,
  stackSeries,
  stackedChartKinds,
  sunburstLayout,
  treemapLayout,
};
