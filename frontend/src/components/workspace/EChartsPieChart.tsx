import type { PieSeriesOption } from "echarts/charts";
import { useEffect, useRef, useState } from "react";
import { baseOption, CHART_FONT, isLowPowerDisplay, legendOption, legendSpace, readableTextColor, useEChart } from "./echartsKit";
import type { LegendPosition } from "./echartsKit";

export type EChartsPieChartProps = {
  donut: boolean;
  labels: string[];
  values: number[];
  colors: string[];
  /** Already scaled to the screen. */
  fontSize: number;
  showLegend: boolean;
  legendPosition: LegendPosition;
  /** Pie only: "Label: value" outside the pie with leader lines instead of % inside. */
  valueCallouts?: boolean;
  formatValue: (value: number) => string;
};

// Inner radius of the donut ring as a share of the outer radius.
const DONUT_HOLE = 0.54;

/** Animates a number towards `target`, so the donut total counts up or down when data changes. */
function useCountUp(target: number, duration: number) {
  const [value, setValue] = useState(target);
  const fromRef = useRef(target);
  useEffect(() => {
    const from = fromRef.current;
    if (from === target) return;
    let frame = 0;
    const start = performance.now();
    const step = (now: number) => {
      const progress = Math.min(1, (now - start) / duration);
      const eased = 1 - (1 - progress) ** 3;
      const next = from + (target - from) * eased;
      fromRef.current = next;
      setValue(next);
      if (progress < 1) frame = window.requestAnimationFrame(step);
    };
    frame = window.requestAnimationFrame(step);
    return () => window.cancelAnimationFrame(frame);
  }, [target, duration]);
  return value;
}

export default function EChartsPieChart(props: EChartsPieChartProps) {
  const { donut, labels, values, colors, fontSize, showLegend, legendPosition, valueCallouts = false, formatValue } = props;
  const total = values.reduce((sum, value) => sum + Math.max(0, value), 0);
  const key = JSON.stringify([donut, labels, values, colors, fontSize, showLegend, legendPosition, valueCallouts]);

  // Geometry in pixels so the HTML total in the hole lines up with the ring at any size.
  const geometry = (width: number, height: number) => {
    const legend = legendSpace(fontSize, showLegend, labels, width);
    const gap = Math.round(fontSize * 0.4);
    const plotHeight = Math.max(0, height - legend - gap * 2);
    // Callout labels sit outside the pie and need room around it.
    const outer = Math.max(0, (Math.min(width, plotHeight) / 2) * (valueCallouts ? 0.62 : 0.94));
    const centerY = gap + (legendPosition === "top" ? legend : 0) + plotHeight / 2;
    return { outer, centerX: width / 2, centerY };
  };

  const { hostRef, size } = useEChart((theme, { width, height }) => {
    const base = baseOption(theme, fontSize);
    const { outer, centerX, centerY } = geometry(width, height);
    const inner = donut ? outer * DONUT_HOLE : 0;
    const ringWidth = outer - inner;
    return {
      ...base,
      color: colors,
      legend: legendOption(theme, fontSize, showLegend, legendPosition),
      tooltip: {
        ...(base.tooltip as object),
        trigger: "item",
        formatter: (params: { marker: string; name: string; value: number; percent: number }) =>
          `${params.marker}${params.name}<br/><b>${formatValue(params.value)}</b> (${params.percent.toFixed(1)}%)`,
      },
      series: [{
        type: "pie",
        id: "pie",
        center: [centerX, centerY],
        radius: [inner, outer],
        // Slices grow out from the centre on first draw and glide to new angles on updates.
        animationType: "expansion",
        animationTypeUpdate: "transition",
        padAngle: donut ? 1.5 : 0.8,
        minAngle: 2,
        avoidLabelOverlap: true,
        itemStyle: { borderColor: theme.surface, borderWidth: donut ? 2 : 1.5, borderRadius: donut ? Math.min(10, ringWidth * 0.3) : 4 },
        label: valueCallouts
          ? {
              position: "outside",
              formatter: (params: { name: string; value?: unknown }) => `${params.name}: ${formatValue(Number(params.value) || 0)}`,
              color: theme.strong,
              fontFamily: CHART_FONT,
              fontSize,
              fontWeight: 700,
            }
          : {
              position: "inside",
              // Hide labels that cannot fit in a thin slice.
              formatter: (params: { percent?: number }) => ((params.percent ?? 0) >= 4 ? `${(params.percent ?? 0).toFixed(1)}%` : ""),
              fontFamily: CHART_FONT,
              // "100.0%" is about 3.2em wide; in a donut keep it inside the ring.
              fontSize: donut ? Math.max(9, Math.min(fontSize, ringWidth / 3.1)) : fontSize,
              fontWeight: 800,
            },
        labelLine: valueCallouts ? { show: true, length: Math.round(fontSize * 0.6), length2: Math.round(fontSize * 0.8), lineStyle: { color: theme.axis, width: 1.25 } } : { show: false },
        emphasis: { scale: !donut, scaleSize: 6, itemStyle: { shadowBlur: 12, shadowColor: "rgba(15, 23, 42, 0.25)" } },
        data: labels.map((name, index) => ({
          name,
          value: Math.max(0, values[index] ?? 0),
          // Dark text on light slices (e.g. a pale "Remaining"), white on the rest.
          label: valueCallouts ? undefined : { color: readableTextColor(colors[index % colors.length] ?? "#0080c6") },
        })),
      } satisfies PieSeriesOption],
    };
  }, key);

  const animatedTotal = useCountUp(total, isLowPowerDisplay ? 450 : 800);
  const ring = size.width > 0 ? geometry(size.width, size.height) : null;
  const hole = ring ? ring.outer * DONUT_HOLE * 2 : 0;
  const totalText = Math.round(animatedTotal).toLocaleString("en-US");
  // Fit the number in about 70% of the hole (roughly 0.58em per digit).
  const valueSize = Math.max(10, Math.min(hole * 0.26, (hole * 0.7) / (0.58 * Math.max(4, Math.round(total).toLocaleString("en-US").length))));

  return (
    <div className="relative h-full w-full">
      <div ref={hostRef} className="h-full w-full" />
      {donut && ring && hole > 28 ? (
        <div
          className="pointer-events-none absolute grid -translate-x-1/2 -translate-y-1/2 place-items-center text-center leading-none"
          style={{ left: ring.centerX, top: ring.centerY, width: hole * 0.85 }}
        >
          <span className="font-bold text-slate-500" style={{ fontSize: Math.max(10, valueSize * 0.5) }}>Total</span>
          <span className="mt-[0.15em] font-extrabold tabular-nums text-cj-navy" style={{ fontSize: valueSize }}>{totalText}</span>
        </div>
      ) : null}
    </div>
  );
}
