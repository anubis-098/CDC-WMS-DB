import type { RadarSeriesOption } from "echarts/charts";
import { baseOption, CHART_FONT, legendOption, legendSpace, useEChart, withAlpha } from "./echartsKit";
import type { LegendPosition } from "./echartsKit";

export type EChartsRadarChartProps = {
  categories: string[];
  series: Array<{ name: string; data: number[] }>;
  colors: string[];
  /** Already scaled to the screen. */
  fontSize: number;
  max: number;
  showLegend: boolean;
  legendPosition: LegendPosition;
  strokeWidth: number;
  fillOpacity: number;
  markerSize: number;
  polygonColors: [string, string];
  polygonStrokeColor: string;
  formatValue: (value: number) => string;
};

export default function EChartsRadarChart(props: EChartsRadarChartProps) {
  const { categories, series, colors, fontSize, max, showLegend, legendPosition, strokeWidth, fillOpacity, markerSize, polygonColors, polygonStrokeColor, formatValue } = props;
  const key = JSON.stringify(props);

  const { hostRef } = useEChart((theme, { width, height }) => {
    const base = baseOption(theme, fontSize);
    const legend = legendSpace(fontSize, showLegend, series.map((item) => item.name), width);
    const plotHeight = Math.max(0, height - legend);
    // Leave room around the web for the category names.
    const radius = Math.max(0, Math.min(width - fontSize * 10, plotHeight - fontSize * 5) / 2);
    const largest = Math.max(0, ...series.flatMap((item) => item.data));
    const scaleMax = Math.max(max, largest) || 1;
    return {
      ...base,
      color: colors,
      legend: legendOption(theme, fontSize, showLegend, legendPosition),
      tooltip: { ...(base.tooltip as object), trigger: "item", valueFormatter: (value: unknown) => (typeof value === "number" ? formatValue(value) : "-") },
      radar: {
        center: [width / 2, (legendPosition === "top" ? legend : 0) + plotHeight / 2],
        radius,
        splitNumber: 5,
        indicator: categories.map((name) => ({ name, max: scaleMax })),
        axisName: { color: theme.strong, fontFamily: CHART_FONT, fontSize, fontWeight: 800 },
        splitArea: { areaStyle: { color: theme.dark ? ["rgba(255,255,255,0.02)", "rgba(255,255,255,0.05)"] : polygonColors } },
        splitLine: { lineStyle: { color: theme.dark ? theme.grid : polygonStrokeColor } },
        axisLine: { lineStyle: { color: theme.dark ? theme.grid : polygonStrokeColor } },
      },
      series: [{
        type: "radar",
        id: "radar",
        symbol: "circle",
        symbolSize: markerSize * 2,
        data: series.map((item, index) => {
          const color = colors[index % colors.length] ?? "#0080c6";
          return {
            name: item.name,
            value: item.data,
            lineStyle: { color, width: strokeWidth },
            itemStyle: { color, borderColor: theme.surface, borderWidth: 2 },
            areaStyle: { color: withAlpha(color, fillOpacity) },
          };
        }),
        emphasis: { lineStyle: { width: strokeWidth + 1 } },
      } satisfies RadarSeriesOption],
    };
  }, key);

  return <div ref={hostRef} className="h-full w-full" />;
}
