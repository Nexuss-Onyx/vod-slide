import test from 'node:test';
import assert from 'node:assert/strict';
import { computeResponsiveStageWidth } from './responsiveStage';

test('computeResponsiveStageWidth fits mobile, tablet, desktop, and expanded viewports without overflow', () => {
  // Mobile 390px container
  const mobileW = computeResponsiveStageWidth({
    containerWidth: 390,
    containerHeight: 540,
    slideWidthIn: 10,
    slideHeightIn: 5.625,
  });
  assert.ok(mobileW <= 370 && mobileW >= 320, `unexpected mobileW: ${mobileW}`);

  // Landscape phone (short height: 320px tall, 780px wide) clamps by height so it fits without scroll clipping
  const landscapePhoneW = computeResponsiveStageWidth({
    containerWidth: 780,
    containerHeight: 280,
    slideWidthIn: 10,
    slideHeightIn: 5.625,
    reserveHeightPx: 40,
  });
  assert.ok(landscapePhoneW <= 430, `expected height-clamped width, got ${landscapePhoneW}`);

  // Desktop side pane (~640px wide, 740px tall)
  const desktopW = computeResponsiveStageWidth({
    containerWidth: 640,
    containerHeight: 740,
    slideWidthIn: 10,
    slideHeightIn: 5.625,
  });
  assert.equal(desktopW, 604);

  // Expanded fullscreen on 1440x900
  const expandedW = computeResponsiveStageWidth({
    containerWidth: 1440,
    containerHeight: 760,
    slideWidthIn: 10,
    slideHeightIn: 5.625,
    isExpanded: true,
    reserveHeightPx: 48,
  });
  assert.equal(expandedW, 1120);

  // Zoom factor multiplies fit width cleanly
  const zoomedW = computeResponsiveStageWidth({
    containerWidth: 640,
    containerHeight: 740,
    slideWidthIn: 10,
    slideHeightIn: 5.625,
    zoomFactor: 1.25,
  });
  assert.equal(zoomedW, 755);
});
