export interface StageMeasureInput {
  containerWidth: number;
  containerHeight?: number;
  slideWidthIn: number;
  slideHeightIn: number;
  isExpanded?: boolean;
  zoomFactor?: 'fit' | number;
  reserveHeightPx?: number;
}

/**
 * Computes a responsive 16:9 / wide slide stage width in CSS pixels that fits
 * cleanly inside mobile, tablet, and desktop viewports without horizontal or vertical clipping.
 */
export function computeResponsiveStageWidth({
  containerWidth,
  containerHeight,
  slideWidthIn,
  slideHeightIn,
  isExpanded = false,
  zoomFactor = 'fit',
  reserveHeightPx = 36,
}: StageMeasureInput): number {
  const safeW = Math.max(240, containerWidth || 320);
  const ratio = (slideWidthIn || 10) / (slideHeightIn || 5.625);
  const horizontalPad = safeW < 480 ? 20 : 36;
  const maxByCap = isExpanded ? 1120 : 760;
  let maxStageW = Math.min(maxByCap, Math.max(220, safeW - horizontalPad));

  if (typeof containerHeight === 'number' && containerHeight > 0) {
    const usableH = Math.max(120, containerHeight - reserveHeightPx);
    const maxWFromHeight = Math.floor(usableH * ratio);
    if (zoomFactor === 'fit') {
      maxStageW = Math.min(maxStageW, Math.max(200, maxWFromHeight));
    }
  }

  if (zoomFactor === 'fit') {
    return Math.max(200, Math.round(maxStageW));
  }

  return Math.max(200, Math.round(maxStageW * zoomFactor));
}
