import { useEffect, useState } from "react";

/** Event fired on window after the dashboard changes --wms-display-scale. */
export const DISPLAY_SCALE_EVENT = "wms-display-scale";

/** Dashboard is designed at 1920x1080; smaller or larger screens scale everything by this factor. */
export function computeDisplayScale(width = window.innerWidth, height = window.innerHeight) {
  return Math.max(0.5, Math.min(2, width / 1920, height / 1080));
}

function readDisplayScale() {
  const value = Number.parseFloat(getComputedStyle(document.documentElement).getPropertyValue("--wms-display-scale"));
  return Number.isFinite(value) && value > 0 ? value : 1;
}

/**
 * Current --wms-display-scale as a number. Charts need it in JS because ApexCharts lays out
 * axes, labels and the plot area from the font sizes it is given, so scaling text afterwards
 * with CSS leaves labels too big for the shrunken chart on laptop screens.
 */
export function useDisplayScale() {
  const [scale, setScale] = useState(readDisplayScale);
  useEffect(() => {
    const update = () => setScale(readDisplayScale());
    update();
    window.addEventListener(DISPLAY_SCALE_EVENT, update);
    return () => window.removeEventListener(DISPLAY_SCALE_EVENT, update);
  }, []);
  return scale;
}
