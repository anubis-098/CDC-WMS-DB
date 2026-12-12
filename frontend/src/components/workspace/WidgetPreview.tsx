// Small static pictures of each widget, shown when hovering a widget in the Edit tool tray.
// Plain SVG (no chart library) so dozens of them cost nothing to render.
import { Package, Truck, Warehouse } from "lucide-react";
import type { ReactNode } from "react";

const BLUE = "#0080c6";
const ORANGE = "#ec8922";
const RED = "#e42f44";
const NAVY = "#122033";
const GRID = "#e2e8f0";
const MUTED = "#94a3b8";

export const widgetDescriptions: Record<string, string> = {
  title: "Large heading for a Box",
  clock: "Live time, updates every second",
  date: "Today's date and weekday",
  text: "Free text you type",
  "text-query": "Shows one Excel cell, updates with the file",
  icon: "Warehouse icon with a label",
  "gradient-color": "Colour band to decorate a Box",
  chart: "Columns from Excel cells",
  bar: "Horizontal bars from Excel cells",
  "bar-markers": "Bars with a target marker",
  "stack-bar": "Horizontal bars split by series",
  "stack-column": "Columns split by series",
  "stack-100-bar": "Share of each series, 100% wide",
  "stack-100-column": "Share of each series, 100% tall",
  "column-rotated-labels": "Columns with slanted labels for long names",
  "basic-line": "Trend over time",
  "line-annotations": "Trend with a target line",
  "radar-polygon": "Compare several measures at once",
  "simple-pie": "Parts of a whole",
  "simple-donut": "Parts of a whole with a total in the middle",
  "excel-table": "A range of Excel cells as a table",
};

function Frame({ children }: { children: ReactNode }) {
  return (
    <svg viewBox="0 0 160 90" className="block h-full w-full" aria-hidden="true">
      {children}
    </svg>
  );
}

function Axis() {
  return <line x1="14" y1="78" x2="150" y2="78" stroke={GRID} strokeWidth="1.5" />;
}

function Columns({ stacks, full = false }: { stacks: number[][]; full?: boolean }) {
  const width = 16;
  const gap = (136 - stacks.length * width) / (stacks.length + 1);
  const colors = [BLUE, ORANGE, RED];
  return (
    <Frame>
      <Axis />
      {stacks.map((stack, index) => {
        const total = stack.reduce((sum, value) => sum + value, 0);
        let top = 78;
        const x = 14 + gap + index * (width + gap);
        return stack.map((value, part) => {
          const height = (full ? value / total : value) * 64;
          top -= height;
          return <rect key={`${index}-${part}`} x={x} y={top} width={width} height={height} rx={part === stack.length - 1 ? 2 : 0} fill={colors[part]} />;
        });
      })}
    </Frame>
  );
}

function Bars({ stacks, full = false, markers = false }: { stacks: number[][]; full?: boolean; markers?: boolean }) {
  const height = 11;
  const colors = [BLUE, ORANGE, RED];
  return (
    <Frame>
      <line x1="30" y1="8" x2="30" y2="82" stroke={GRID} strokeWidth="1.5" />
      {stacks.map((stack, index) => {
        const total = stack.reduce((sum, value) => sum + value, 0);
        const y = 12 + index * 18;
        let left = 30;
        return (
          <g key={index}>
            <rect x="6" y={y + 3} width="18" height="5" rx="2" fill={GRID} />
            {stack.map((value, part) => {
              const width = (full ? value / total : value) * 120;
              const x = left;
              left += width;
              return <rect key={part} x={x} y={y} width={width} height={height} rx={part === stack.length - 1 ? 2 : 0} fill={colors[part]} />;
            })}
            {markers ? <rect x={30 + [0.8, 0.6, 0.9, 0.5][index] * 120} y={y - 2} width="3" height={height + 4} rx="1" fill={NAVY} /> : null}
          </g>
        );
      })}
    </Frame>
  );
}

function Line({ annotated = false }: { annotated?: boolean }) {
  const points = [[16, 62], [38, 48], [60, 54], [82, 30], [104, 38], [126, 20], [148, 26]];
  return (
    <Frame>
      <Axis />
      {[30, 54].map((y) => <line key={y} x1="14" y1={y} x2="150" y2={y} stroke={GRID} strokeDasharray="2 3" />)}
      {annotated ? (
        <g>
          <line x1="14" y1="40" x2="150" y2="40" stroke={RED} strokeWidth="1.5" strokeDasharray="5 3" />
          <rect x="112" y="31" width="36" height="12" rx="3" fill={RED} />
          <text x="130" y="40" textAnchor="middle" fontSize="8" fontWeight="800" fill="#fff">Target</text>
        </g>
      ) : null}
      <polyline points={points.map((point) => point.join(",")).join(" ")} fill="none" stroke={BLUE} strokeWidth="3" strokeLinejoin="round" strokeLinecap="round" />
      {points.map(([x, y]) => <circle key={x} cx={x} cy={y} r="3" fill="#fff" stroke={BLUE} strokeWidth="2" />)}
    </Frame>
  );
}

function slicePath(cx: number, cy: number, radius: number, start: number, end: number) {
  const point = (angle: number) => [cx + radius * Math.sin(angle * 2 * Math.PI), cy - radius * Math.cos(angle * 2 * Math.PI)];
  const [x1, y1] = point(start);
  const [x2, y2] = point(end);
  return `M${cx},${cy} L${x1},${y1} A${radius},${radius} 0 ${end - start > 0.5 ? 1 : 0} 1 ${x2},${y2} Z`;
}

function Pie({ donut = false }: { donut?: boolean }) {
  const shares = [0.45, 0.3, 0.25];
  const colors = [BLUE, ORANGE, RED];
  let start = 0;
  return (
    <Frame>
      {shares.map((share, index) => {
        const path = slicePath(58, 45, 36, start, start + share);
        start += share;
        return <path key={index} d={path} fill={colors[index]} stroke="#fff" strokeWidth="2" />;
      })}
      {donut ? (
        <g>
          <circle cx="58" cy="45" r="20" fill="#fff" />
          <text x="58" y="49" textAnchor="middle" fontSize="11" fontWeight="800" fill={NAVY}>1,245</text>
        </g>
      ) : null}
      {["Inbound", "Pick", "Outbound"].map((label, index) => (
        <g key={label}>
          <rect x="106" y={28 + index * 14} width="8" height="8" rx="2" fill={colors[index]} />
          <text x="118" y={35 + index * 14} fontSize="8" fontWeight="700" fill={NAVY}>{label}</text>
        </g>
      ))}
    </Frame>
  );
}

function Radar() {
  const ring = (scale: number) => Array.from({ length: 6 }, (_, index) => {
    const angle = (index / 6) * 2 * Math.PI;
    return `${80 + 38 * scale * Math.sin(angle)},${46 - 38 * scale * Math.cos(angle)}`;
  }).join(" ");
  const values = [0.9, 0.6, 0.8, 0.45, 0.75, 0.55];
  const shape = values.map((value, index) => {
    const angle = (index / 6) * 2 * Math.PI;
    return `${80 + 38 * value * Math.sin(angle)},${46 - 38 * value * Math.cos(angle)}`;
  }).join(" ");
  return (
    <Frame>
      {[1, 0.66, 0.33].map((scale) => <polygon key={scale} points={ring(scale)} fill="none" stroke={GRID} strokeWidth="1.2" />)}
      <polygon points={shape} fill={BLUE} fillOpacity="0.3" stroke={BLUE} strokeWidth="2" strokeLinejoin="round" />
    </Frame>
  );
}

function RotatedLabels() {
  const heights = [0.55, 0.8, 0.4, 0.95, 0.65];
  return (
    <Frame>
      <line x1="14" y1="58" x2="150" y2="58" stroke={GRID} strokeWidth="1.5" />
      {heights.map((height, index) => {
        const x = 24 + index * 26;
        return (
          <g key={index}>
            <rect x={x} y={58 - height * 48} width="14" height={height * 48} rx="2" fill={index === 3 ? ORANGE : BLUE} />
            <rect x={x - 8} y="66" width="24" height="5" rx="2" fill={MUTED} transform={`rotate(-35 ${x + 7} 66)`} />
          </g>
        );
      })}
    </Frame>
  );
}

function Panel({ children }: { children: ReactNode }) {
  return <div className="flex h-full w-full flex-col items-center justify-center gap-1 text-cj-navy">{children}</div>;
}

function ExcelTable() {
  const rows = [["Zone", "Orders", "Done"], ["A", "320", "92%"], ["B", "275", "81%"], ["C", "198", "67%"]];
  return (
    <div className="grid h-full w-full place-items-center px-3">
      <table className="w-full border-collapse text-[9px] font-bold text-cj-navy">
        <tbody>
          {rows.map((row, rowIndex) => (
            <tr key={rowIndex} className={rowIndex === 0 ? "bg-cj-navy text-white" : rowIndex % 2 ? "bg-white" : "bg-slate-50"}>
              {row.map((cell, cellIndex) => <td key={cellIndex} className="border border-slate-200 px-1.5 py-0.5">{cell}</td>)}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

export function WidgetPreviewArt({ type }: { type: string }) {
  switch (type) {
    case "title":
      return <Panel><span className="text-xl font-black tracking-wide">Inbound Today</span><span className="h-1 w-16 rounded bg-cj-blue" /></Panel>;
    case "clock":
      return <Panel><span className="text-4xl font-black tabular-nums">21:14</span></Panel>;
    case "date":
      return <Panel><span className="text-lg font-black">11 Friday</span><span className="text-xs font-bold tracking-widest text-slate-400">December 2026</span></Panel>;
    case "text":
      return <Panel><span className="text-sm font-bold">Shift A: unload dock 3 first</span><span className="h-1.5 w-28 rounded bg-slate-200" /><span className="h-1.5 w-20 rounded bg-slate-200" /></Panel>;
    case "text-query":
      return (
        <Panel>
          <span className="rounded bg-emerald-50 px-1.5 py-0.5 text-[10px] font-black text-emerald-700">Sheet1!B12</span>
          <span className="text-3xl font-black tabular-nums">1,245</span>
        </Panel>
      );
    case "icon":
      return (
        <Panel>
          <span className="flex items-center gap-3 text-cj-blue"><Warehouse className="h-8 w-8" /><Truck className="h-8 w-8 text-cj-yellow" /><Package className="h-8 w-8 text-cj-red" /></span>
          <span className="text-xs font-black">Choose an icon</span>
        </Panel>
      );
    case "gradient-color":
      return <div className="h-full w-full rounded" style={{ background: `linear-gradient(90deg, ${BLUE}, ${ORANGE} 60%, ${RED})` }} />;
    case "chart":
      return <Columns stacks={[[0.5], [0.8], [0.35], [0.95], [0.65]]} />;
    case "stack-column":
      return <Columns stacks={[[0.3, 0.2, 0.1], [0.4, 0.25, 0.15], [0.2, 0.15, 0.1], [0.45, 0.3, 0.2], [0.35, 0.2, 0.1]]} />;
    case "stack-100-column":
      return <Columns full stacks={[[5, 3, 2], [4, 4, 2], [6, 2, 2], [3, 4, 3], [5, 2, 3]]} />;
    case "bar":
      return <Bars stacks={[[0.85], [0.6], [0.95], [0.45]]} />;
    case "bar-markers":
      return <Bars markers stacks={[[0.7], [0.65], [0.75], [0.55]]} />;
    case "stack-bar":
      return <Bars stacks={[[0.4, 0.25, 0.15], [0.3, 0.2, 0.1], [0.45, 0.3, 0.15], [0.2, 0.15, 0.1]]} />;
    case "stack-100-bar":
      return <Bars full stacks={[[5, 3, 2], [4, 4, 2], [6, 2, 2], [3, 4, 3]]} />;
    case "column-rotated-labels":
      return <RotatedLabels />;
    case "basic-line":
      return <Line />;
    case "line-annotations":
      return <Line annotated />;
    case "radar-polygon":
      return <Radar />;
    case "simple-pie":
      return <Pie />;
    case "simple-donut":
      return <Pie donut />;
    case "excel-table":
      return <ExcelTable />;
    default:
      return null;
  }
}
