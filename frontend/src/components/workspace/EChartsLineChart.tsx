import type { LineSeriesOption } from "echarts/charts";
import { axisMax, baseOption, CHART_FONT, echarts, legendOption, legendSpace, withAlpha, useEChart } from "./echartsKit";
import type { LegendPosition } from "./echartsKit";

export type LineAnnotation = { label: string; axis: "x" | "y"; value: string; color: string };

export type EChartsLineChartProps = {
  categories: string[];
  series: Array<{ name: string; data: Array<number | null> }>;
  colors: string[];
  /** Already scaled to the screen. */
  fontSize: number;
  max?: number;
  curve: "smooth" | "straight" | "stepline";
  strokeWidth: number;
  showMarkers: boolean;
  showLegend: boolean;
  legendPosition: LegendPosition;
  annotations?: LineAnnotation[];
  formatValue: (value: number) => string;
};

export default function EChartsLineChart(props: EChartsLineChartProps) {
  const { categories, series, colors, fontSize, max, curve, strokeWidth, showMarkers, showLegend, legendPosition, annotations = [], formatValue } = props;
  const key = JSON.stringify([categories, series, colors, fontSize, max, curve, strokeWidth, showMarkers, showLegend, legendPosition, annotations]);

  const { hostRef } = useEChart((theme, { width }) => {
    const base = baseOption(theme, fontSize);
    const gap = Math.round(fontSize * 0.6);
    const legend = legendSpace(fontSize, showLegend, series.map((item) => item.name), width);
    const markerSize = Math.max(5, Math.round(strokeWidth * 2 + fontSize * 0.15));
    const markLines = annotations
      .filter((item) => item.value && (item.axis === "x" || Number.isFinite(Number(item.value))))
      .map((item) => ({
        ...(item.axis === "x" ? { xAxis: item.value } : { yAxis: Number(item.value) }),
        lineStyle: { color: item.color, type: "dashed" as const, width: 1.5 },
        label: {
          formatter: item.label,
          position: "insideEndTop" as const,
          color: "#ffffff",
          backgroundColor: item.color,
          borderRadius: 6,
          padding: [3, 7],
          fontFamily: CHART_FONT,
          fontSize: Math.round(fontSize * 0.85),
          fontWeight: 700 as const,
        },
      }));

    return {
      ...base,
      color: colors,
      grid: {
        left: gap,
        right: gap + Math.round(fontSize * 0.8),
        top: gap + Math.round(fontSize * 0.6) + (legendPosition === "top" ? legend : 0),
        bottom: gap + (legendPosition === "bottom" ? legend : 0),
        outerBoundsMode: "same",
        outerBoundsContain: "axisLabel",
      },
      legend: legendOption(theme, fontSize, showLegend, legendPosition),
      tooltip: {
        ...(base.tooltip as object),
        trigger: "axis",
        axisPointer: { type: "line", lineStyle: { color: theme.axis, width: 1, type: "dashed" } },
        valueFormatter: (value: unknown) => (typeof value === "number" ? formatValue(value) : "-"),
      },
      xAxis: {
        type: "category",
        data: categories,
        boundaryGap: false,
        axisLine: { lineStyle: { color: theme.axis } },
        axisTick: { show: false },
        axisLabel: { fontFamily: CHART_FONT, fontSize, color: theme.text, hideOverlap: true, margin: Math.round(fontSize * 0.7) },
      },
      yAxis: {
        type: "value",
        min: 0,
        max: axisMax(max),
        splitNumber: 5,
        axisLine: { show: false },
        axisTick: { show: false },
        splitLine: { lineStyle: { color: theme.grid } },
        axisLabel: { fontFamily: CHART_FONT, fontSize, color: theme.text, formatter: (value: number) => formatValue(value) },
      },
      series: series.map((item, index) => {
        const color = colors[index % colors.length] ?? "#0080c6";
        return {
          type: "line",
          // A stable id lets ECharts match each line to its previous state and animate the change.
          id: `series-${index}`,
          name: item.name,
          data: item.data,
          smooth: curve === "smooth" ? 0.35 : false,
          smoothMonotone: "x",
          step: curve === "stepline" ? "end" : false,
          connectNulls: false,
          showSymbol: showMarkers,
          symbol: "circle",
          symbolSize: markerSize,
          lineStyle: { width: strokeWidth, cap: "round", join: "round", shadowColor: withAlpha(color, 0.25), shadowBlur: 6, shadowOffsetY: 2 },
          itemStyle: { color, borderColor: theme.surface, borderWidth: 2 },
          // Soft fade under a single line; with several lines the fills would overlap into a muddy grey.
          areaStyle: series.length === 1
            ? { color: new echarts.graphic.LinearGradient(0, 0, 0, 1, [{ offset: 0, color: withAlpha(color, 0.22) }, { offset: 1, color: withAlpha(color, 0) }]) }
            : { opacity: 0 },
          emphasis: { focus: "series", lineStyle: { width: strokeWidth + 1 } },
          blur: { lineStyle: { opacity: 0.35 } },
          markLine: index === 0 && markLines.length > 0 ? { symbol: "none", silent: true, animation: false, data: markLines } : undefined,
        } satisfies LineSeriesOption;
      }),
    };
  }, key);

  return <div ref={hostRef} className="h-full w-full" />;
}
