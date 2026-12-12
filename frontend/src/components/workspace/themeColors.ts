import { useEffect, useState } from "react";

/**
 * Widget colors are picked on the light theme. On the dark theme some of them disappear into the
 * background (navy, black) or glare (near-white "remaining" slices), so they are adjusted there.
 * The saved widget settings are never changed.
 */

const DARK_SURFACE_LUMINANCE = 0.015; // #14222e, the dark widget background
const MIN_CONTRAST = 3;

type Rgb = [number, number, number];

function parseColor(color: string): Rgb | null {
  const value = color.trim();
  let match = /^#([0-9a-f]{3})$/i.exec(value);
  if (match) return [...match[1]].map((digit) => Number.parseInt(digit + digit, 16)) as Rgb;
  match = /^#([0-9a-f]{6})([0-9a-f]{2})?$/i.exec(value);
  if (match) {
    const number = Number.parseInt(match[1], 16);
    return [(number >> 16) & 255, (number >> 8) & 255, number & 255];
  }
  match = /^rgba?\(\s*(\d+)[\s,]+(\d+)[\s,]+(\d+)/i.exec(value);
  if (match) return [Number(match[1]), Number(match[2]), Number(match[3])];
  return null;
}

function toHex([r, g, b]: Rgb) {
  return `#${[r, g, b].map((channel) => Math.round(Math.max(0, Math.min(255, channel))).toString(16).padStart(2, "0")).join("")}`;
}

function luminance([r, g, b]: Rgb) {
  const linear = (channel: number) => {
    const value = channel / 255;
    return value <= 0.03928 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4;
  };
  return 0.2126 * linear(r) + 0.7152 * linear(g) + 0.0722 * linear(b);
}

function contrastOnDark(rgb: Rgb) {
  return (luminance(rgb) + 0.05) / (DARK_SURFACE_LUMINANCE + 0.05);
}

function rgbToHsl([r, g, b]: Rgb): Rgb {
  const [red, green, blue] = [r / 255, g / 255, b / 255];
  const max = Math.max(red, green, blue);
  const min = Math.min(red, green, blue);
  const lightness = (max + min) / 2;
  if (max === min) return [0, 0, lightness];
  const delta = max - min;
  const saturation = lightness > 0.5 ? delta / (2 - max - min) : delta / (max + min);
  const hue = max === red ? (green - blue) / delta + (green < blue ? 6 : 0) : max === green ? (blue - red) / delta + 2 : (red - green) / delta + 4;
  return [hue / 6, saturation, lightness];
}

function hslToRgb([hue, saturation, lightness]: Rgb): Rgb {
  if (saturation === 0) return [lightness * 255, lightness * 255, lightness * 255];
  const q = lightness < 0.5 ? lightness * (1 + saturation) : lightness + saturation - lightness * saturation;
  const p = 2 * lightness - q;
  const channel = (offset: number) => {
    let t = hue + offset;
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  return [channel(1 / 3) * 255, channel(0) * 255, channel(-1 / 3) * 255];
}

/** Text and icon color for the dark theme: too-dark colors are lightened (same hue) until they read. */
export function darkInk(color: string) {
  const rgb = parseColor(color);
  if (!rgb || contrastOnDark(rgb) >= MIN_CONTRAST + 1.5) return color;
  const [hue, saturation, lightness] = rgbToHsl(rgb);
  for (let next = lightness; next <= 0.95; next += 0.03) {
    const candidate = hslToRgb([hue, saturation, next]);
    if (contrastOnDark(candidate) >= MIN_CONTRAST + 1.5) return toHex(candidate);
  }
  return "#e7eef6";
}

/**
 * Chart fill color for the dark theme.
 * Dark colors are lightened, light greys ("remaining", empty) become a quiet slate,
 * and pastels get their color back instead of turning into a grey wash.
 */
export function darkFill(color: string) {
  const rgb = parseColor(color);
  if (!rgb) return color;
  const [hue, saturation, lightness] = rgbToHsl(rgb);
  // Chroma, not HSL saturation: HSL calls near-white greys such as #e2e8f0 fairly saturated.
  const chroma = (Math.max(...rgb) - Math.min(...rgb)) / 255;
  if (lightness >= 0.8) return chroma < 0.08 ? "#3a4d61" : toHex(hslToRgb([hue, Math.min(0.75, saturation), 0.55]));
  if (contrastOnDark(rgb) >= MIN_CONTRAST) return color;
  for (let next = lightness; next <= 0.85; next += 0.03) {
    const candidate = hslToRgb([hue, saturation, next]);
    if (contrastOnDark(candidate) >= MIN_CONTRAST + 1.5) return toHex(candidate);
  }
  return "#94a3b8";
}

/** True while the dashboard shows its dark theme (the dashboard page puts a "dark" class on <html>). */
export function useDarkTheme() {
  const read = () => document.documentElement.classList.contains("dark");
  const [dark, setDark] = useState(read);
  useEffect(() => {
    const observer = new MutationObserver(() => setDark(read()));
    observer.observe(document.documentElement, { attributeFilter: ["class"] });
    setDark(read());
    return () => observer.disconnect();
  }, []);
  return dark;
}
