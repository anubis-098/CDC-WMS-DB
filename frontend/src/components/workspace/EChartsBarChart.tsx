import type { BarSeriesOption, ScatterSeriesOption } from "echarts/charts";
import type { EChartsCoreOption } from "echarts/core";
import { axisMax, baseOption, CHART_FONT, legendOption, legendSpace, useEChart } from "./echartsKit";
import type { ChartSize, ChartTheme, LegendPosition } from "./echartsKit";

export type BarVariant = "stack-bar" | "stack-100-bar" | "stack-column" | "stack-100-column" | "column" | "markers";

type Common = {
  colors: string[];
  /** Already scaled to the screen. */
  fontSize: number;
  borderRadius: number;
  showLegend: boolean;
  legendPosition: LegendPosition;
  formatValue: (value: number) => string;
};

export type SeriesBarProps = Common & {
  variant: Exclude<BarVariant, "markers">;
  categories: string[];
  series: Array<{ name: string; data: Array<number | null> }>;
  max?: number;
  showDataLabels: boolean;
  /** stack-column: values are already percentages of each category's total. */
  percentValues?: boolean;
  /** Column: label pills behind the values, bar width (% of the slot) and x label rotation in degrees (negative = up to the left). */
  labelBackground?: boolean;
  columnWidth?: number;
  labelRotation?: number;
  formatAxis?: (value: number) => string;
};

export type MarkerBarProps = Common & {
  variant: "markers";
  items: Array<{ label: string; value: number; target: number }>;
  max: number;
  percentMode: boolean;
  marker: { color: string; width: number; height: number; showValue: boolean; valueFontSize: number; showLabel: boolean; labelText: string; labelFontSize: number; labelTextColor: string; labelOffset: number };
  zones?: { lowEnd: number; midEnd: number; lowColor: string; midColor: string; highColor: string; opacity: number };
};

export type EChartsBarChartProps = SeriesBarProps | MarkerBarProps;

function percentLabel(value: number) {
  return `${value.toFixed(1)}%`;
}

function buildSeriesBars(props: SeriesBarProps, theme: ChartTheme, size: ChartSize): EChartsCoreOption {
  const { variant, categories, series, colors, fontSize, borderRadius, showLegend, legendPosition, max, showDataLabels, percentValues, labelBackground = true, columnWidth = 55, labelRotation = -45, formatValue, formatAxis } = props;
  const base = baseOption(theme, fontSize);
  const horizontal = variant === "stack-bar" || variant === "stack-100-bar";
  const stacked = variant !== "column";
  const shareStack = variant === "stack-100-bar" || variant === "stack-100-column";
  const percentAxis = shareStack || Boolean(percentValues);
  const raw = series.map((item) => item.data.map((value) => (value === null ? 0 : Math.max(0, Number(value) || 0))));
  const totals = categories.map((_, categoryIndex) => raw.reduce((sum, values) => sum + (values[categoryIndex] ?? 0), 0));
  // 100% stacks are drawn from each segment's share of its category.
  const plotted = shareStack ? raw.map((values) => values.map((value, index) => (totals[index] > 0 ? (value / totals[index]) * 100 : 0))) : raw;
  const largestTotal = Math.max(1, ...categories.map((_, index) => plotted.reduce((sum, values) => sum + (values[index] ?? 0), 0)));
  const scaleMax = percentAxis ? 100 : Math.max(max ?? 0, largestTotal);
  const gap = Math.round(fontSize * 0.6);
  const legend = legendSpace(fontSize, showLegend, series.map((item) => item.name), size.width);
  // Column charts use the configured tilt; other vertical charts tilt their labels only when they would overlap (about 0.55em per character).
  const longestCategory = Math.max(1, ...categories.map((name) => name.length));
  const slotWidth = (size.width - fontSize * 5) / Math.max(1, categories.length);
  const categoryRotation = variant === "column" ? -labelRotation : !horizontal && longestCategory * fontSize * 0.55 > slotWidth * 0.9 ? 45 : 0;

  // Approximate plot length along the value axis, to tell whether a label fits inside its segment.
  const plotLength = horizontal ? size.width - Math.max(90, fontSize * 8) - gap * 3 : size.height - legend - fontSize * 3 - gap * 2;
  const segmentLabel = (seriesIndex: number, categoryIndex: number) => {
    const value = plotted[seriesIndex]?.[categoryIndex] ?? 0;
    const text = percentAxis
      ? percentLabel(value)
      : variant === "stack-column"
        ? totals[categoryIndex] > 0 ? percentLabel((value / totals[categoryIndex]) * 100) : ""
        : formatValue(value);
    if (!stacked || !text) return text;
    const segment = (value / scaleMax) * plotLength;
    const needed = horizontal ? text.length * fontSize * 0.6 + 6 : fontSize * 1.25;
    return segment >= needed ? text : "";
  };

  const valueAxis = {
    type: "value" as const,
    min: 0,
    max: percentAxis ? 100 : axisMax(max),
    splitNumber: 5,
    axisLine: { show: false },
    axisTick: { show: false },
    splitLine: { lineStyle: { color: theme.grid } },
    axisLabel: {
      fontFamily: CHART_FONT,
      fontSize,
      fontWeight: 700 as const,
      color: theme.text,
      formatter: (value: number) => (percentAxis ? `${Math.round(value)}%` : formatAxis ? formatAxis(value) : formatValue(value)),
    },
  };
  const categoryAxis = {
    type: "category" as const,
    data: categories,
    inverse: horizontal,
    axisLine: { lineStyle: { color: theme.axis } },
    axisTick: { show: false },
    axisLabel: {
      fontFamily: CHART_FONT,
      fontSize,
      fontWeight: horizontal ? (700 as const) : (400 as const),
      color: theme.text,
      interval: 0,
      rotate: categoryRotation,
      width: horizontal ? Math.max(90, fontSize * 8) : undefined,
      overflow: horizontal ? ("truncate" as const) : undefined,
      margin: Math.round(fontSize * 0.6),
    },
  };

  return {
    ...base,
    color: colors,
    grid: {
      left: gap,
      right: gap + Math.round(fontSize * 0.6),
      top: gap + Math.round(fontSize * (variant === "column" && showDataLabels ? 1.6 : 0.6)) + (legendPosition === "top" ? legend : 0),
      bottom: gap + (legendPosition === "bottom" ? legend : 0),
      outerBoundsMode: "same",
      outerBoundsContain: "axisLabel",
    },
    legend: legendOption(theme, fontSize, showLegend, legendPosition),
    tooltip: {
      ...(base.tooltip as object),
      trigger: "axis",
      axisPointer: { type: "shadow", shadowStyle: { color: theme.dark ? "rgba(255,255,255,0.04)" : "rgba(15,23,42,0.04)" } },
      formatter: (params: Array<{ marker: string; seriesName: string; seriesIndex: number; dataIndex: number; name: string }>) => {
        const rows = params.map(({ marker, seriesName, seriesIndex, dataIndex }) => {
          const rawValue = raw[seriesIndex]?.[dataIndex] ?? 0;
          const share = totals[dataIndex] > 0 ? ` (${percentLabel((rawValue / totals[dataIndex]) * 100)})` : "";
          return `${marker}${seriesName}: <b>${percentValues ? percentLabel(rawValue) : formatValue(rawValue)}</b>${stacked && !percentValues ? share : ""}`;
        });
        return [`<b>${params[0]?.name ?? ""}</b>`, ...rows].join("<br/>");
      },
    },
    xAxis: horizontal ? valueAxis : categoryAxis,
    yAxis: horizontal ? categoryAxis : valueAxis,
    series: series.map((item, seriesIndex) => {
      const color = colors[seriesIndex % colors.length] ?? "#0080c6";
      return {
        type: "bar",
        id: `series-${seriesIndex}`,
        name: item.name,
        data: plotted[seriesIndex],
        stack: stacked ? "total" : undefined,
        barWidth: variant === "stack-column" || variant === "stack-100-column" ? "64%" : undefined,
        barCategoryGap: variant === "column" ? `${Math.max(5, 100 - columnWidth)}%` : variant === "stack-100-bar" ? "8%" : "30%",
        barGap: "12%",
        itemStyle: {
          color,
          // Every stacked segment is rounded on its own, with a thin gap, so the pieces read as separate blocks.
          borderRadius: stacked ? borderRadius : (horizontal ? [0, borderRadius, borderRadius, 0] : [borderRadius, borderRadius, 0, 0]),
          borderColor: stacked ? theme.surface : undefined,
          borderWidth: stacked ? 2 : 0,
        },
        label: {
          show: showDataLabels,
          position: variant === "column" ? "top" : "inside",
          formatter: (params: { seriesIndex?: number; dataIndex: number }) => segmentLabel(params.seriesIndex ?? seriesIndex, params.dataIndex),
          fontFamily: CHART_FONT,
          fontSize,
          fontWeight: 800,
          ...(variant === "column"
            ? labelBackground
              ? { backgroundColor: theme.strong, color: theme.surface, borderColor: theme.surface, borderWidth: 1, borderRadius: 999, padding: [Math.round(fontSize * 0.2), Math.round(fontSize * 0.45)], distance: 4 }
              : { color: theme.strong, distance: 4 }
            : { color: "#ffffff", textShadowColor: "rgba(15, 23, 42, 0.35)", textShadowBlur: 2 }),
        },
        labelLayout: { hideOverlap: true },
        emphasis: { focus: "series" },
        blur: { itemStyle: { opacity: 0.4 } },
      } satisfies BarSeriesOption;
    }),
  };
}

function buildMarkerBars(props: MarkerBarProps, theme: ChartTheme, size: ChartSize): EChartsCoreOption {
  const { items, colors, fontSize, borderRadius, max, percentMode, marker, zones, formatValue } = props;
  const base = baseOption(theme, fontSize);
  const gap = Math.round(fontSize * 0.6);
  const format = (value: number) => (percentMode ? percentLabel(value) : formatValue(value));
  const scaleMax = percentMode ? 100 : max;
  // Target ticks reach a little past the bar on both sides; band height comes from the plot height.
  const bandHeight = Math.max(8, (size.height - gap * 2 - fontSize * 2) / Math.max(1, items.length));
  const barHeight = bandHeight * 0.6;
  const zoneBand = (from: number, to: number, color: string) => [
    { xAxis: (from / 100) * scaleMax, itemStyle: { color, opacity: (zones?.opacity ?? 32) / 100 } },
    { xAxis: (to / 100) * scaleMax },
  ];

  return {
    ...base,
    grid: { left: gap, right: gap + fontSize, top: gap + (marker.showLabel ? marker.labelFontSize * 1.6 : 0), bottom: gap, outerBoundsMode: "same", outerBoundsContain: "axisLabel" },
    tooltip: {
      ...(base.tooltip as object),
      trigger: "axis",
      axisPointer: { type: "shadow", shadowStyle: { color: theme.dark ? "rgba(255,255,255,0.04)" : "rgba(15,23,42,0.04)" } },
      formatter: (params: Array<{ dataIndex: number }>) => {
        const item = items[params[0]?.dataIndex ?? 0];
        return item ? `<b>${item.label}</b><br/>Actual: <b>${format(item.value)}</b><br/>${marker.labelText}: <b>${format(item.target)}</b>` : "";
      },
    },
    xAxis: {
      type: "value",
      min: 0,
      max: scaleMax,
      splitNumber: 4,
      axisLine: { show: false },
      axisTick: { show: false },
      splitLine: { lineStyle: { color: theme.grid } },
      axisLabel: { fontFamily: CHART_FONT, fontSize, color: theme.text, formatter: (value: number) => (percentMode ? `${Math.round(value)}%` : formatValue(value)) },
    },
    yAxis: {
      type: "category",
      data: items.map((item) => item.label),
      inverse: true,
      axisLine: { lineStyle: { color: theme.axis } },
      axisTick: { show: false },
      axisLabel: { fontFamily: CHART_FONT, fontSize, fontWeight: 700, color: theme.text, width: Math.max(90, fontSize * 8), overflow: "truncate" },
    },
    series: [
      {
        type: "bar",
        id: "actual",
        name: "Actual",
        barWidth: barHeight,
        data: items.map((item, index) => ({ value: item.value, itemStyle: { color: colors[index % colors.length] } })),
        itemStyle: { borderRadius: [0, borderRadius, borderRadius, 0] },
        label: {
          show: true,
          // Centred, so it rarely collides with the target tick near the bar's end.
          position: "inside",
          formatter: (params: { dataIndex: number }) => {
            const item = items[params.dataIndex];
            if (!item) return "";
            return marker.showValue ? `${format(item.value)} | T:${format(item.target)}` : format(item.value);
          },
          color: "#ffffff",
          fontFamily: CHART_FONT,
          fontSize: marker.valueFontSize,
          fontWeight: 800,
          textShadowColor: "rgba(15, 23, 42, 0.35)",
          textShadowBlur: 2,
        },
        labelLayout: { hideOverlap: true },
        markArea: zones
          ? { silent: true, data: [zoneBand(0, zones.lowEnd, zones.lowColor), zoneBand(zones.lowEnd, zones.midEnd, zones.midColor), zoneBand(zones.midEnd, 100, zones.highColor)] as never }
          : undefined,
      } satisfies BarSeriesOption,
      {
        type: "scatter",
        id: "target",
        name: marker.labelText,
        data: items.map((item, index) => [Math.min(scaleMax, Math.max(0, item.target)), index]),
        symbol: "rect",
        symbolSize: [marker.width, barHeight + marker.height * 2],
        itemStyle: { color: marker.color },
        z: 5,
        label: {
          show: marker.showLabel,
          position: "top",
          distance: marker.labelOffset,
          formatter: marker.labelText,
          color: marker.labelTextColor,
          backgroundColor: marker.color,
          borderRadius: 4,
          padding: [2, 5],
          fontFamily: CHART_FONT,
          fontSize: marker.labelFontSize,
          fontWeight: 800,
        },
      } satisfies ScatterSeriesOption,
    ],
  };
}

export default function EChartsBarChart(props: EChartsBarChartProps) {
  // JSON.stringify skips the formatter functions, which are recreated on every render.
  const key = JSON.stringify(props);
  const { hostRef } = useEChart(
    (theme, size) => (props.variant === "markers" ? buildMarkerBars(props, theme, size) : buildSeriesBars(props, theme, size)),
    key,
  );
  return <div ref={hostRef} className="h-full w-full" />;
}
