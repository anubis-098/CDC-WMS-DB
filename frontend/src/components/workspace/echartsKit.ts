import { BarChart, LineChart, PieChart, RadarChart, ScatterChart } from "echarts/charts";
import { GridComponent, LegendComponent, MarkAreaComponent, MarkLineComponent, RadarComponent, TooltipComponent } from "echarts/components";
import * as echarts from "echarts/core";
import type { EChartsCoreOption } from "echarts/core";
import { CanvasRenderer } from "echarts/renderers";
import { useEffect, useRef, useState } from "react";

echarts.use([BarChart, LineChart, PieChart, RadarChart, ScatterChart, GridComponent, LegendComponent, MarkAreaComponent, MarkLineComponent, RadarComponent, TooltipComponent, CanvasRenderer]);

export { echarts };

export const CHART_FONT = "Sarabun, Tahoma, sans-serif";

/** Slow TV browsers get shorter animations. */
export const isLowPowerDisplay = /SMART-TV|Tizen|SamsungBrowser/i.test(window.navigator.userAgent);

export type ChartTheme = {
  dark: boolean;
  text: string;
  strong: string;
  grid: string;
  axis: string;
  surface: string;
  tooltip: string;
  tooltipBorder: string;
};

const lightTheme: ChartTheme = { dark: false, text: "#475569", strong: "#122033", grid: "#e8edf3", axis: "#cbd5e1", surface: "#ffffff", tooltip: "rgba(255,255,255,0.97)", tooltipBorder: "#e2e8f0" };
const darkTheme: ChartTheme = { dark: true, text: "#c7d3df", strong: "#e7eef6", grid: "#22313f", axis: "#3a4b5c", surface: "#14222e", tooltip: "rgba(20,34,46,0.97)", tooltipBorder: "#2a3a4a" };

export type ChartSize = { width: number; height: number };

export function withAlpha(hex: string, alpha: number) {
  const match = /^#?([0-9a-f]{6})$/i.exec(hex.trim());
  if (!match) return hex;
  const value = Number.parseInt(match[1], 16);
  return `rgba(${(value >> 16) & 255}, ${(value >> 8) & 255}, ${value & 255}, ${alpha})`;
}

/** Rounds up to a tidy axis maximum, e.g. 1,164 -> 1,200 and 2,340 -> 2,500. */
export function niceCeil(value: number) {
  if (!Number.isFinite(value) || value <= 0) return 1;
  const power = 10 ** Math.floor(Math.log10(value));
  const step = [1, 1.2, 1.5, 2, 2.5, 3, 4, 5, 6, 8, 10].find((factor) => factor * power >= value) ?? 10;
  return step * power;
}

/** Configured maximum, grown to a tidy number when the data goes past it so nothing is cut off. */
export function axisMax(max: number | undefined) {
  if (!max || max <= 0) return undefined;
  return (extent: { max: number }) => (extent.max > max ? niceCeil(extent.max) : max);
}

/** Shared animation, font and tooltip look for every chart. */
export function baseOption(theme: ChartTheme, fontSize: number): EChartsCoreOption {
  return {
    animationDuration: isLowPowerDisplay ? 500 : 1000,
    animationEasing: "cubicOut",
    // Data updates move from the old values to the new ones instead of redrawing.
    animationDurationUpdate: isLowPowerDisplay ? 450 : 800,
    animationEasingUpdate: "cubicInOut",
    textStyle: { fontFamily: CHART_FONT, color: theme.text },
    tooltip: {
      backgroundColor: theme.tooltip,
      borderColor: theme.tooltipBorder,
      borderWidth: 1,
      padding: [8, 12],
      extraCssText: "border-radius: 10px; box-shadow: 0 8px 24px rgba(15, 23, 42, 0.16);",
      textStyle: { fontFamily: CHART_FONT, fontSize: Math.max(12, fontSize * 0.9), color: theme.strong },
      confine: true,
    },
  };
}

export type LegendPosition = "top" | "bottom";

/** Legend sized from the (screen-scaled) font so it keeps its proportions on any display. */
export function legendOption(theme: ChartTheme, fontSize: number, show: boolean, position: LegendPosition) {
  return {
    show,
    // Plain legends wrap onto more lines when they do not fit; legendSpace reserves room for them.
    type: "plain" as const,
    [position]: 2,
    left: "center",
    padding: [2, 4],
    icon: "circle",
    itemWidth: Math.round(fontSize * 0.6),
    itemHeight: Math.round(fontSize * 0.6),
    itemGap: Math.round(fontSize * 0.9),
    textStyle: { fontFamily: CHART_FONT, fontSize, fontWeight: 700 as const, color: theme.strong },
  };
}

/** Height the legend takes, counting the lines it wraps onto at this width (about 0.58em per character). */
export function legendSpace(fontSize: number, show: boolean, names: string[] = [], width = Infinity) {
  if (!show) return 0;
  const itemWidths = names.map((name) => name.length * fontSize * 0.58 + fontSize * 1.1 + fontSize * 0.9);
  let lines = 1;
  let used = 0;
  for (const itemWidth of itemWidths) {
    if (used > 0 && used + itemWidth > width - 8) {
      lines += 1;
      used = 0;
    }
    used += itemWidth;
  }
  return Math.round(fontSize * (0.8 + lines * 1.35));
}

/** Black or white text, whichever reads better on `hex`. */
export function readableTextColor(hex: string) {
  const match = /^#?([0-9a-f]{6})$/i.exec(hex.trim());
  if (!match) return "#ffffff";
  const value = Number.parseInt(match[1], 16);
  const [r, g, b] = [(value >> 16) & 255, (value >> 8) & 255, value & 255];
  return (0.299 * r + 0.587 * g + 0.114 * b) / 255 > 0.62 ? "#334155" : "#ffffff";
}

/** Follows the dashboard's light/dark class, which can change while the chart is open. */
function useChartTheme(host: React.RefObject<HTMLElement>) {
  const [dark, setDark] = useState(false);
  useEffect(() => {
    const themed = host.current?.closest(".theme-dark, .theme-light") ?? null;
    const update = () => setDark(Boolean(host.current?.closest(".theme-dark")));
    update();
    if (!themed) return;
    const observer = new MutationObserver(update);
    observer.observe(themed, { attributeFilter: ["class"] });
    return () => observer.disconnect();
  }, [host]);
  return dark ? darkTheme : lightTheme;
}

/**
 * Mounts an ECharts instance in the returned ref and keeps it in sync.
 * `build` is called whenever `key` (a string of everything the option depends on), the theme or the size changes.
 * Options are merged, so existing bars, slices and lines animate to their new values;
 * series are matched by id, and ones that are gone are removed.
 */
export function useEChart(build: (theme: ChartTheme, size: ChartSize) => EChartsCoreOption, key: string) {
  const hostRef = useRef<HTMLDivElement>(null);
  const chartRef = useRef<echarts.ECharts | null>(null);
  const buildRef = useRef(build);
  buildRef.current = build;
  const theme = useChartTheme(hostRef);
  const [size, setSize] = useState<ChartSize>({ width: 0, height: 0 });

  useEffect(() => {
    const host = hostRef.current;
    if (!host) return;
    // Create the chart only once the element has a size (a widget can mount while hidden).
    const observer = new ResizeObserver(() => {
      const width = host.clientWidth;
      const height = host.clientHeight;
      if (width === 0 || height === 0) return;
      if (!chartRef.current) chartRef.current = echarts.init(host, undefined, { renderer: "canvas" });
      else chartRef.current.resize({ animation: { duration: 0 } });
      setSize((current) => (current.width === width && current.height === height ? current : { width, height }));
    });
    observer.observe(host);
    return () => {
      observer.disconnect();
      chartRef.current?.dispose();
      chartRef.current = null;
    };
  }, []);

  useEffect(() => {
    if (!chartRef.current || size.width === 0 || size.height === 0) return;
    chartRef.current.setOption(buildRef.current(theme, size), { replaceMerge: ["series"] });
  }, [key, theme, size]);

  return { hostRef, size };
}
