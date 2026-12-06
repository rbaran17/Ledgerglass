// SVG marks for the additional chart types (stacked and 100%-stacked
// column/bar/area, radar, bubble, box-and-whisker, funnel, treemap, sunburst).
// ChartReportSvg in 31-pivot-explorer-and-charts.js calls
// buildAdvancedChartLayout for these kinds and draws the returned marks inside
// its usual frame (title, description, legend, source line), so the on-screen
// chart, the SVG export, the print preview and the PDF all share one renderer.
import i from "react/jsx-runtime";
import {
  annularSectorPath,
  bubbleRadius,
  funnelStages,
  radarPoint,
  stackedChartKinds,
  sunburstLayout,
  treemapLayout,
} from "./02d-chart-layouts.js";

const plot = { left: 80, right: 610, top: 60, bottom: 270 },
  shorten = (text, length) =>
    text.length > length ? `${text.slice(0, Math.max(1, length - 1))}…` : text;

/**
 * @param report  the chart model from inspectChartSource (no error diagnostics)
 * @param tools   { palette, formatNumber, buildAxisTicks } from the chart module
 * @returns { marks, legend: { labels, colors } }
 */
function buildAdvancedChartLayout(report, tools) {
  const { palette, formatNumber, buildAxisTicks } = tools,
    color = (index) => palette[index % palette.length],
    marks = [],
    width = plot.right - plot.left,
    height = plot.bottom - plot.top,
    includedPoints = report.points.filter((point) => point.included),
    selected = report.series
      .map((series, index) => ({ ...series, index }))
      .filter((series) => series.included),
    unit = report.axes.units ? ` ${report.axes.units}` : "",
    label = (text, x, y, options = {}) =>
      marks.push(
        i.jsx(
          "text",
          {
            x,
            y,
            textAnchor: options.anchor ?? "middle",
            fontSize: options.size ?? "10",
            fill: options.fill ?? "#555",
            ...(options.pointerEvents ? { pointerEvents: "none" } : {}),
            children: text,
          },
          `label-${marks.length}`,
        ),
      ),
    line = (x1, y1, x2, y2, stroke = "#E2E5E8", extra = {}) =>
      marks.push(
        i.jsx(
          "line",
          { x1, y1, x2, y2, stroke, ...extra },
          `line-${marks.length}`,
        ),
      ),
    categoryLabels = includedPoints.map((point) => point.label);

  // Value axis along the left (or bottom when `horizontal`) with gridlines.
  const drawValueAxis = (ticks, horizontal, format = formatNumber) =>
    ticks.ticks.forEach((tick) => {
      const position = ticks.fraction(tick);
      if (horizontal) {
        const x = plot.left + position * width;
        line(x, plot.top, x, plot.bottom);
        label(format(tick), x, plot.bottom + 15);
      } else {
        const y = plot.bottom - position * height;
        line(plot.left, y, plot.right, y);
        label(format(tick), plot.left - 6, y + 3, { anchor: "end" });
      }
    });
  const drawCategoryLabels = (labels, horizontal) =>
    labels.forEach((text, index) => {
      if (index % Math.max(1, Math.ceil(labels.length / (horizontal ? 10 : 8))))
        return;
      if (horizontal)
        label(
          shorten(text, 14),
          plot.left - 7,
          plot.top + ((index + 0.5) * height) / labels.length + 3,
          { anchor: "end" },
        );
      else
        label(
          shorten(text, 14),
          plot.left + ((index + 0.5) * width) / labels.length,
          plot.bottom + 15,
        );
    });
  const axisTitles = (horizontal) => {
    label(horizontal ? report.axes.y.title : report.axes.x.title, 340, 305, {
      size: "11",
      fill: "#222",
    });
    marks.push(
      i.jsx(
        "text",
        {
          transform: "translate(14 168) rotate(-90)",
          textAnchor: "middle",
          fontSize: "11",
          children: horizontal ? report.axes.x.title : report.axes.y.title,
        },
        "y-title",
      ),
    );
  };

  const kind = report.kind;
  let legend = {
    labels: selected.map((series) => series.name),
    colors: selected.map((series, index) => color(index)),
  };

  if (stackedChartKinds[kind] && report.stack) {
    const { orientation, percent } = stackedChartKinds[kind],
      horizontal = orientation === "bar",
      stack = report.stack,
      ticks = buildAxisTicks([stack.min, stack.max]),
      format = percent ? (value) => `${formatNumber(value)}%` : formatNumber,
      position = (value) => ticks.fraction(value),
      pointCount = includedPoints.length;
    drawValueAxis(ticks, horizontal, format);
    drawCategoryLabels(categoryLabels, horizontal);
    axisTitles(horizontal);
    if (orientation === "area") {
      // Levels per series and point: the running sum, carried across blanks.
      selected.forEach((series, seriesPosition) => {
        const upper = [],
          lower = [];
        for (let pointIndex = 0; pointIndex < pointCount; pointIndex++) {
          const segment = stack.segments.find(
              (candidate) =>
                candidate.series === seriesPosition &&
                candidate.point === pointIndex,
            ),
            previous = stack.segments
              .filter(
                (candidate) =>
                  candidate.point === pointIndex &&
                  candidate.series < seriesPosition,
              )
              .at(-1),
            base = previous ? previous.end : 0,
            x =
              plot.left +
              ((pointIndex + 0.5) * width) / Math.max(1, pointCount);
          lower.push([x, plot.bottom - position(segment?.start ?? base) * height]);
          upper.push([x, plot.bottom - position(segment?.end ?? base) * height]);
        }
        marks.push(
          i.jsx(
            "polygon",
            {
              "data-chart-mark": "stacked-area",
              points: [...upper, ...lower.reverse()]
                .map(([x, y]) => `${x.toFixed(2)},${y.toFixed(2)}`)
                .join(" "),
              fill: color(seriesPosition),
              fillOpacity: ".55",
              stroke: color(seriesPosition),
              children: i.jsx("title", {
                children: `${series.name}${percent ? " (share of category)" : ""}`,
              }),
            },
            `area-${seriesPosition}`,
          ),
        );
      });
    } else
      for (const segment of stack.segments) {
        const slot = (horizontal ? height : width) / Math.max(1, pointCount),
          thickness = slot * 0.64,
          offset = slot * (segment.point + 0.18),
          low = Math.min(segment.start, segment.end),
          high = Math.max(segment.start, segment.end),
          lowPosition = position(low),
          highPosition = position(high),
          series = selected[segment.series],
          detail = `${categoryLabels[segment.point]} · ${series.name}: ${formatNumber(segment.raw)}${unit}${percent ? ` (${formatNumber(segment.value)}%)` : ""}`;
        marks.push(
          i.jsx(
            "rect",
            {
              "data-chart-mark": "stacked-bar",
              x: horizontal
                ? plot.left + lowPosition * width
                : plot.left + offset,
              y: horizontal
                ? plot.top + offset
                : plot.bottom - highPosition * height,
              width: horizontal
                ? Math.max(0, (highPosition - lowPosition) * width)
                : thickness,
              height: horizontal
                ? thickness
                : Math.max(0, (highPosition - lowPosition) * height),
              fill: color(segment.series),
              stroke: "white",
              strokeWidth: "0.5",
              children: i.jsx("title", { children: detail }),
            },
            `segment-${segment.series}-${segment.point}`,
          ),
        );
      }
    return { marks, legend };
  }

  if (kind === "radar" && report.radar) {
    const cx = 345,
      cy = 165,
      radius = 100,
      count = includedPoints.length,
      allValues = selected.flatMap((series) =>
        includedPoints
          .map((point) => point.values[series.index].value)
          .filter((value) => typeof value == "number" && Number.isFinite(value)),
      ),
      ticks = buildAxisTicks(allValues);
    // Rings and spokes.
    ticks.ticks.forEach((tick, tickIndex) => {
      if (!tickIndex) return;
      const ring = Array.from({ length: count }, (unused, index) =>
        radarPoint(cx, cy, radius, index, count, ticks.fraction(tick)),
      );
      marks.push(
        i.jsx(
          "polygon",
          {
            points: ring.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(" "),
            fill: "none",
            stroke: "#E2E5E8",
          },
          `ring-${tickIndex}`,
        ),
      );
      label(formatNumber(tick), cx + 3, cy - radius * ticks.fraction(tick) - 2, {
        anchor: "start",
        size: "9",
      });
    });
    for (let index = 0; index < count; index++) {
      const end = radarPoint(cx, cy, radius, index, count, 1),
        text = radarPoint(cx, cy, radius + 12, index, count, 1);
      line(cx, cy, end.x, end.y, "#CBD0D5");
      label(shorten(categoryLabels[index], 14), text.x, text.y + 3, {
        anchor: Math.abs(text.x - cx) < 6 ? "middle" : text.x > cx ? "start" : "end",
      });
    }
    selected.forEach((series, seriesPosition) => {
      const vertices = [];
      includedPoints.forEach((point, index) => {
        const value = point.values[series.index].value;
        if (typeof value != "number" || !Number.isFinite(value)) return;
        const vertex = radarPoint(cx, cy, radius, index, count, ticks.fraction(value));
        vertices.push({ ...vertex, value, index });
      });
      if (!vertices.length) return;
      marks.push(
        i.jsx(
          "polygon",
          {
            "data-chart-mark": "radar",
            points: vertices.map((v) => `${v.x.toFixed(1)},${v.y.toFixed(1)}`).join(" "),
            fill: color(seriesPosition),
            fillOpacity: ".2",
            stroke: color(seriesPosition),
            strokeWidth: "2",
          },
          `radar-${seriesPosition}`,
        ),
      );
      vertices.forEach((v) =>
        marks.push(
          i.jsx(
            "circle",
            {
              cx: v.x,
              cy: v.y,
              r: "3",
              fill: color(seriesPosition),
              children: i.jsx("title", {
                children: `${categoryLabels[v.index]} · ${series.name}: ${formatNumber(v.value)}${unit}`,
              }),
            },
            `radar-${seriesPosition}-${v.index}`,
          ),
        ),
      );
    });
    return { marks, legend };
  }

  if (kind === "bubble" && report.bubbles) {
    const bubbles = report.bubbles,
      maxSize = Math.max(...bubbles.map((bubble) => bubble.size)),
      maxRadius = 26,
      xTicks = buildAxisTicks(bubbles.map((b) => b.x), false, false),
      yTicks = buildAxisTicks(bubbles.map((b) => b.y)),
      inset = maxRadius * 0.8,
      xOf = (value) => plot.left + inset + xTicks.fraction(value) * (width - 2 * inset),
      yOf = (value) => plot.bottom - inset - yTicks.fraction(value) * (height - 2 * inset);
    yTicks.ticks.forEach((tick) => {
      line(plot.left, yOf(tick), plot.right, yOf(tick));
      label(formatNumber(tick), plot.left - 6, yOf(tick) + 3, { anchor: "end" });
    });
    xTicks.ticks.forEach((tick) =>
      label(formatNumber(tick), xOf(tick), plot.bottom + 15),
    );
    axisTitles(false);
    // Largest first so small bubbles stay visible on top.
    [...bubbles]
      .sort((a, b) => b.size - a.size)
      .forEach((bubble) =>
        marks.push(
          i.jsx(
            "circle",
            {
              "data-chart-mark": "bubble",
              cx: xOf(bubble.x),
              cy: yOf(bubble.y),
              r: bubbleRadius(bubble.size, maxSize, maxRadius),
              fill: color(0),
              fillOpacity: ".55",
              stroke: color(0),
              children: i.jsx("title", {
                children: `${bubble.label}: X ${formatNumber(bubble.x)}, Y ${formatNumber(bubble.y)}, size ${formatNumber(bubble.size)}${unit}`,
              }),
            },
            `bubble-${bubble.row}`,
          ),
        ),
      );
    legend = {
      labels: [`${selected[0]?.name ?? "Y"} (bubble size: ${selected[1]?.name ?? "size"})`],
      colors: [color(0)],
    };
    return { marks, legend };
  }

  if (kind === "boxWhisker" && report.boxes) {
    const boxes = report.boxes,
      extremes = boxes.flatMap((box) => [box.min, box.max]),
      ticks = buildAxisTicks(extremes, false, false),
      yOf = (value) => plot.bottom - ticks.fraction(value) * height,
      slot = width / boxes.length;
    drawValueAxis(ticks, false);
    boxes.forEach((box, boxIndex) => {
      const center = plot.left + (boxIndex + 0.5) * slot,
        half = Math.min(slot * 0.28, 40),
        summary = `${box.series}: n=${box.n}, min ${formatNumber(box.min)}, Q1 ${formatNumber(box.q1)}, median ${formatNumber(box.median)}, Q3 ${formatNumber(box.q3)}, max ${formatNumber(box.max)}, mean ${formatNumber(box.mean)} (${report.quartileMethod} quartiles; whiskers to 1.5 IQR)`;
      line(center, yOf(box.upperWhisker), center, yOf(box.q3), "#444");
      line(center, yOf(box.q1), center, yOf(box.lowerWhisker), "#444");
      line(center - half / 2, yOf(box.upperWhisker), center + half / 2, yOf(box.upperWhisker), "#444");
      line(center - half / 2, yOf(box.lowerWhisker), center + half / 2, yOf(box.lowerWhisker), "#444");
      marks.push(
        i.jsx(
          "rect",
          {
            "data-chart-mark": "box",
            x: center - half,
            y: yOf(box.q3),
            width: half * 2,
            height: Math.max(1, yOf(box.q1) - yOf(box.q3)),
            fill: color(boxIndex),
            fillOpacity: ".45",
            stroke: color(boxIndex),
            strokeWidth: "1.5",
            children: i.jsx("title", { children: summary }),
          },
          `box-${boxIndex}`,
        ),
      );
      line(center - half, yOf(box.median), center + half, yOf(box.median), "#222", {
        strokeWidth: "2",
      });
      // Mean marker: a small cross.
      const meanY = yOf(box.mean);
      line(center - 4, meanY - 4, center + 4, meanY + 4, "#222");
      line(center - 4, meanY + 4, center + 4, meanY - 4, "#222");
      box.outliers.forEach((outlier, outlierIndex) =>
        marks.push(
          i.jsx(
            "circle",
            {
              "data-chart-mark": "outlier",
              cx: center,
              cy: yOf(outlier),
              r: "3",
              fill: "none",
              stroke: "#444",
              children: i.jsx("title", {
                children: `${box.series} outlier: ${formatNumber(outlier)}`,
              }),
            },
            `outlier-${boxIndex}-${outlierIndex}`,
          ),
        ),
      );
      label(shorten(box.series, 16), center, plot.bottom + 15);
    });
    axisTitles(false);
    legend = {
      labels: boxes.map((box) => box.series),
      colors: boxes.map((box, boxIndex) => color(boxIndex)),
    };
    return { marks, legend };
  }

  if (kind === "funnel" && report.funnel) {
    const stages = funnelStages(
      report.funnel.map((stage) => ({ ...stage })),
      { width, height: height + 20, gap: 4 },
    );
    stages?.forEach((stage, index) => {
      const percent =
        stage.percentOfFirst === null
          ? ""
          : ` · ${formatNumber(stage.percentOfFirst * 100)}% of first`,
        text = `${stage.label}: ${formatNumber(stage.value)}${percent}`,
        fits = stage.width > Math.min(230, text.length * 5.6 + 12);
      marks.push(
        i.jsx(
          "rect",
          {
            "data-chart-mark": "funnel",
            x: plot.left + stage.x,
            y: plot.top - 6 + stage.y,
            width: Math.max(1, stage.width),
            height: stage.height,
            fill: color(index),
            children: i.jsx("title", {
              children: `${text}${stage.percentOfPrevious === null ? "" : ` · ${formatNumber(stage.percentOfPrevious * 100)}% of previous`}`,
            }),
          },
          `funnel-${index}`,
        ),
      );
      label(
        fits ? shorten(text, Math.floor(stage.width / 5.6)) : "",
        plot.left + width / 2,
        plot.top - 6 + stage.y + stage.height / 2 + 3,
        { fill: "white", size: "11", pointerEvents: true },
      );
    });
    legend = {
      labels: report.funnel.map((stage) => stage.label),
      colors: report.funnel.map((stage, index) => color(index)),
    };
    return { marks, legend };
  }

  if ((kind === "treemap" || kind === "sunburst") && report.hierarchy) {
    const root = report.hierarchy,
      total = root.value,
      topColor = new Map(
        root.children.map((child, index) => [child.name, color(index)]),
      ),
      colorOf = (node) => topColor.get(node.path[0]) ?? color(0),
      pathText = (node) => node.path.join(" / "),
      detail = (node) =>
        `${pathText(node)}: ${formatNumber(node.value)}${unit} (${formatNumber((node.value / total) * 100)}% of total)`;
    legend = {
      labels: root.children.map((child) => child.name),
      colors: root.children.map((child, index) => color(index)),
    };
    if (kind === "treemap") {
      const rectangles = treemapLayout(
        root,
        { x: plot.left, y: plot.top - 4, w: width, h: height + 28 },
        2,
      );
      rectangles
        .filter((entry) => entry.w > 0.5 && entry.h > 0.5)
        .forEach((entry, index) => {
          const { node } = entry;
          marks.push(
            i.jsx(
              "rect",
              {
                "data-chart-mark": "treemap",
                x: entry.x,
                y: entry.y,
                width: entry.w,
                height: entry.h,
                fill: colorOf(node),
                fillOpacity: entry.leaf ? String(Math.max(0.35, 0.9 - 0.15 * (node.depth - 1))) : "0.2",
                stroke: "white",
                children: i.jsx("title", { children: detail(node) }),
              },
              `tile-${index}`,
            ),
          );
          if (entry.leaf && entry.w > 44 && entry.h > 16)
            label(
              shorten(node.name, Math.floor(entry.w / 6)),
              entry.x + 4,
              entry.y + 12,
              { anchor: "start", fill: "#111", size: "10", pointerEvents: true },
            );
        });
    } else {
      const cx = 345,
        cy = 170,
        arcs = sunburstLayout(root, { innerRadius: 26, outerRadius: 122 });
      arcs.forEach((arc, index) => {
        const { node } = arc,
          span = arc.endAngle - arc.startAngle;
        if (span < 1e-4) return;
        marks.push(
          i.jsx(
            "path",
            {
              "data-chart-mark": "sunburst",
              d: annularSectorPath(cx, cy, arc.r0, arc.r1, arc.startAngle, arc.endAngle),
              fill: colorOf(node),
              fillOpacity: String(Math.max(0.35, 0.95 - 0.15 * (node.depth - 1))),
              fillRule: "evenodd",
              stroke: "white",
              children: i.jsx("title", { children: detail(node) }),
            },
            `arc-${index}`,
          ),
        );
        const middleRadius = (arc.r0 + arc.r1) / 2,
          middleAngle = (arc.startAngle + arc.endAngle) / 2;
        if (span * middleRadius > 46 && arc.r1 - arc.r0 > 14)
          label(
            shorten(node.name, 9),
            cx + Math.cos(middleAngle) * middleRadius,
            cy + Math.sin(middleAngle) * middleRadius + 3,
            { fill: "#111", size: "9", pointerEvents: true },
          );
      });
    }
    return { marks, legend };
  }

  // The model reported no drawable data (the caller shows its diagnostics).
  return { marks, legend: { labels: [], colors: [] } };
}

export { buildAdvancedChartLayout };
