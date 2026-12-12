import type ApexCharts from "apexcharts";
import type { ApexChartEventOpts, ApexOptions } from "apexcharts";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import Chart from "react-apexcharts";

type DonutCenter = { label: string; value: string };

type ApexPieChartProps = {
  type: "pie" | "donut";
  data: number[];
  options: ApexOptions;
  /** Text shown in the hole of a donut. Drawn as HTML at the measured ring centre, so it stays centred at any size or aspect ratio. */
  center?: DonutCenter;
};

type RingBox = { x: number; y: number; diameter: number };

// Must match plotOptions.pie.donut.size in the editor.
const DONUT_HOLE_RATIO = 0.56;

export default function ApexPieChart({ type, data, options, center }: ApexPieChartProps) {
  const hostRef = useRef<HTMLDivElement>(null);
  const frameRef = useRef(0);
  const [ring, setRing] = useState<RingBox | null>(null);
  const showCenter = type === "donut" && Boolean(center);

  const measure = useCallback(() => {
    const host = hostRef.current;
    if (!host) return;
    let left = Infinity;
    let top = Infinity;
    let right = -Infinity;
    let bottom = -Infinity;
    host.querySelectorAll<SVGGraphicsElement>(".apexcharts-pie-area").forEach((slice) => {
      const rect = slice.getBoundingClientRect();
      if (rect.width === 0 && rect.height === 0) return;
      left = Math.min(left, rect.left);
      top = Math.min(top, rect.top);
      right = Math.max(right, rect.right);
      bottom = Math.max(bottom, rect.bottom);
    });
    if (!Number.isFinite(left)) return;
    const hostRect = host.getBoundingClientRect();
    const next = { x: (left + right) / 2 - hostRect.left, y: (top + bottom) / 2 - hostRect.top, diameter: Math.min(right - left, bottom - top) };
    setRing((current) => current && Math.abs(current.x - next.x) < 0.5 && Math.abs(current.y - next.y) < 0.5 && Math.abs(current.diameter - next.diameter) < 0.5 ? current : next);
  }, []);

  const scheduleMeasure = useCallback(() => {
    window.cancelAnimationFrame(frameRef.current);
    frameRef.current = window.requestAnimationFrame(measure);
  }, [measure]);

  useEffect(() => {
    if (!showCenter || !hostRef.current) return;
    const observer = new ResizeObserver(scheduleMeasure);
    observer.observe(hostRef.current);
    // Slices grow while the chart animates; measure again once it has settled.
    const settle = window.setTimeout(scheduleMeasure, 1200);
    return () => {
      observer.disconnect();
      window.clearTimeout(settle);
      window.cancelAnimationFrame(frameRef.current);
    };
  }, [showCenter, scheduleMeasure, data]);

  const chartOptions = useMemo<ApexOptions>(() => {
    if (!showCenter) return options;
    const events = options.chart?.events ?? {};
    return {
      ...options,
      chart: {
        ...options.chart,
        events: {
          ...events,
          mounted: (chart: ApexCharts, config?: ApexChartEventOpts) => { events.mounted?.(chart, config); scheduleMeasure(); },
          updated: (chart: ApexCharts, config?: ApexChartEventOpts) => { events.updated?.(chart, config); scheduleMeasure(); },
          animationEnd: (chart: ApexCharts, config?: ApexChartEventOpts) => { events.animationEnd?.(chart, config); scheduleMeasure(); },
        },
      },
      plotOptions: {
        ...options.plotOptions,
        pie: {
          ...options.plotOptions?.pie,
          donut: { ...options.plotOptions?.pie?.donut, labels: { show: false } },
        },
      },
    };
  }, [options, showCenter, scheduleMeasure]);

  const hole = ring ? ring.diameter * DONUT_HOLE_RATIO : 0;
  // Fit the number in the middle 65% of the hole (about 0.58em per digit) so it clears the % labels on the ring.
  const valueSize = center ? Math.max(10, Math.min(hole * 0.24, (hole * 0.65) / (0.58 * Math.max(4, center.value.length)))) : 0;

  return (
    <div ref={hostRef} className="relative h-full w-full">
      <Chart type={type} width="100%" height="100%" options={chartOptions} series={data} />
      {showCenter && ring && center && hole > 24 ? (
        <div
          className="pointer-events-none absolute grid -translate-x-1/2 -translate-y-1/2 place-items-center text-center leading-none"
          style={{ left: ring.x, top: ring.y, width: hole * 0.9 }}
        >
          <span className="font-bold text-slate-500" style={{ fontSize: Math.max(11, valueSize * 0.55) }}>{center.label}</span>
          <span className="mt-[0.15em] font-extrabold tabular-nums text-cj-navy" style={{ fontSize: valueSize }}>{center.value}</span>
        </div>
      ) : null}
    </div>
  );
}
