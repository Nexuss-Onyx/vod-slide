import type { ParsedSlide, SlideElement } from '../types/vod';

const CHART_FALLBACK_COLORS = ['EA580C', '2E2252', 'FB923C', '0F766E', 'D97706'];

export function hexToRgba(hex: string, opacity = 1): string {
  const clean = hex.replace(/^#/, '');
  if (clean.length !== 6) return `#${clean}`;
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  return `rgba(${r}, ${g}, ${b}, ${opacity})`;
}

export function isDarkHex(hex: string): boolean {
  const clean = hex.replace(/^#/, '');
  if (clean.length !== 6) return false;
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  const luminance = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
  return luminance < 0.48;
}

export function SvgSlideChart({
  element,
  compact = false,
}: {
  element: Extract<SlideElement, { kind: 'chart' }>;
  compact?: boolean;
}) {
  const { chartType, title, categories, series } = element;
  const palette = series.map(
    (s, idx) => `#${s.color || CHART_FALLBACK_COLORS[idx % CHART_FALLBACK_COLORS.length]}`,
  );

  if (chartType === 'pie' || chartType === 'doughnut') {
    const firstSeries = series[0]?.values ?? [];
    const total = Math.max(
      1,
      firstSeries.reduce((acc, v) => acc + Math.max(0, v), 0),
    );
    const cx = 135;
    const cy = 128;
    const r = 80;
    const innerR = chartType === 'doughnut' ? 42 : 0;
    let angle = -Math.PI / 2;

    const slices = firstSeries.map((val, idx) => {
      const sliceAngle = (Math.max(0, val) / total) * Math.PI * 2;
      const start = angle;
      const end = angle + sliceAngle;
      angle = end;

      const x1 = cx + r * Math.cos(start);
      const y1 = cy + r * Math.sin(start);
      const x2 = cx + r * Math.cos(end);
      const y2 = cy + r * Math.sin(end);
      const largeArc = sliceAngle > Math.PI ? 1 : 0;

      const path =
        innerR > 0
          ? [
              `M ${cx + innerR * Math.cos(start)} ${cy + innerR * Math.sin(start)}`,
              `L ${x1} ${y1}`,
              `A ${r} ${r} 0 ${largeArc} 1 ${x2} ${y2}`,
              `L ${cx + innerR * Math.cos(end)} ${cy + innerR * Math.sin(end)}`,
              `A ${innerR} ${innerR} 0 ${largeArc} 0 ${cx + innerR * Math.cos(start)} ${cy + innerR * Math.sin(start)}`,
              'Z',
            ].join(' ')
          : `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${largeArc} 1 ${x2} ${y2} Z`;

      return {
        path,
        color: `#${CHART_FALLBACK_COLORS[idx % CHART_FALLBACK_COLORS.length]}`,
        label: categories[idx] || `Item ${idx + 1}`,
        val,
      };
    });

    return (
      <div className="w-full h-full bg-white rounded border border-[#E7DFD6] p-2 flex flex-col overflow-hidden">
        {title && !compact && (
          <div className="text-[11px] font-bold text-[#1E1935] text-center truncate mb-1">
            {title}
          </div>
        )}
        <svg viewBox="0 0 420 240" className="w-full h-full">
          {slices.map((sl, i) => (
            <path key={i} d={sl.path} fill={sl.color} stroke="#FFFFFF" strokeWidth={1.5} />
          ))}
          {!compact &&
            slices.slice(0, 6).map((sl, i) => (
              <g key={i} transform={`translate(245, ${44 + i * 26})`}>
                <rect width="11" height="11" rx="2" fill={sl.color} />
                <text x="17" y="10" fontSize="11" fill="#1E1935" fontFamily="DM Sans, sans-serif">
                  {sl.label} ({sl.val})
                </text>
              </g>
            ))}
        </svg>
      </div>
    );
  }

  const allVals = series.flatMap((s) => s.values);
  const rawMax = Math.max(10, ...allVals);
  const rawMin = Math.min(0, ...allVals);
  const span = Math.max(1, rawMax - rawMin);

  const svgW = 480;
  const svgH = 266;
  const padL = compact ? 18 : 44;
  const padR = 16;
  const padT = title && !compact ? 42 : 24;
  const padB = compact ? 16 : series.length > 1 ? 48 : 32;
  const plotW = svgW - padL - padR;
  const plotH = svgH - padT - padB;
  const catCount = Math.max(1, categories.length);
  const serCount = Math.max(1, series.length);

  return (
    <div className="w-full h-full bg-white rounded border border-[#E7DFD6] flex flex-col overflow-hidden">
      <svg viewBox={`0 0 ${svgW} ${svgH}`} className="w-full h-full">
        {title && !compact && (
          <text
            x={svgW / 2}
            y={18}
            textAnchor="middle"
            fontSize="12.5"
            fontWeight="700"
            fill="#1E1935"
            fontFamily="Plus Jakarta Sans, sans-serif"
          >
            {title}
          </text>
        )}

        {[0, 0.25, 0.5, 0.75, 1].map((t) => {
          const gy = padT + plotH * (1 - t);
          const tickVal = Math.round((rawMin + span * t) * 10) / 10;
          return (
            <g key={t}>
              <line x1={padL} y1={gy} x2={padL + plotW} y2={gy} stroke="#ECE6DF" strokeWidth={1} />
              {!compact && (
                <text
                  x={padL - 6}
                  y={gy + 3.5}
                  textAnchor="end"
                  fontSize="10"
                  fill="#5C5368"
                  fontFamily="JetBrains Mono, monospace"
                >
                  {tickVal}
                </text>
              )}
            </g>
          );
        })}

        {chartType === 'line' ? (
          series.map((ser, sIdx) => {
            const pts = categories.map((_, cIdx) => {
              const x = padL + ((cIdx + 0.5) / catCount) * plotW;
              const v = ser.values[cIdx] ?? 0;
              const y = padT + plotH * (1 - (v - rawMin) / span);
              return { x, y, v };
            });
            const poly = pts.map((p) => `${p.x},${p.y}`).join(' ');
            return (
              <g key={ser.name}>
                <polyline fill="none" stroke={palette[sIdx]} strokeWidth={2.5} points={poly} />
                {pts.map((p, i) => (
                  <g key={i}>
                    <circle cx={p.x} cy={p.y} r={4} fill={palette[sIdx]} stroke="#FFFFFF" strokeWidth={1.5} />
                    {!compact && (
                      <text
                        x={p.x}
                        y={p.y - 8}
                        textAnchor="middle"
                        fontSize="9.5"
                        fill="#1E1935"
                        fontFamily="JetBrains Mono, monospace"
                      >
                        {p.v}
                      </text>
                    )}
                  </g>
                ))}
              </g>
            );
          })
        ) : chartType === 'bar' ? (
          categories.map((cat, cIdx) => {
            const groupH = plotH / catCount;
            const barH = Math.max(5, (groupH * 0.68) / serCount);
            const groupTop = padT + cIdx * groupH + groupH * 0.16;
            return (
              <g key={cat}>
                {series.map((ser, sIdx) => {
                  const v = ser.values[cIdx] ?? 0;
                  const bw = Math.max(2, ((v - rawMin) / span) * plotW);
                  const by = groupTop + sIdx * barH;
                  return (
                    <rect
                      key={ser.name}
                      x={padL}
                      y={by}
                      width={bw}
                      height={Math.max(3, barH - 2)}
                      rx={2}
                      fill={palette[sIdx]}
                    />
                  );
                })}
                {!compact && (
                  <text
                    x={padL - 5}
                    y={groupTop + groupH * 0.34}
                    textAnchor="end"
                    fontSize="9.5"
                    fill="#5C5368"
                  >
                    {cat}
                  </text>
                )}
              </g>
            );
          })
        ) : (
          categories.map((cat, cIdx) => {
            const groupW = plotW / catCount;
            const barW = Math.max(6, (groupW * 0.66) / serCount);
            const groupLeft = padL + cIdx * groupW + groupW * 0.17;
            return (
              <g key={cat}>
                {series.map((ser, sIdx) => {
                  const v = ser.values[cIdx] ?? 0;
                  const bh = Math.max(2, ((v - rawMin) / span) * plotH);
                  const bx = groupLeft + sIdx * barW;
                  const by = padT + plotH - bh;
                  return (
                    <g key={ser.name}>
                      <rect
                        x={bx}
                        y={by}
                        width={Math.max(4, barW - 2)}
                        height={bh}
                        rx={2.5}
                        fill={palette[sIdx]}
                      />
                      {!compact && (
                        <text
                          x={bx + (barW - 2) / 2}
                          y={by - 5}
                          textAnchor="middle"
                          fontSize="8.5"
                          fontWeight="600"
                          fill="#1E1935"
                          fontFamily="JetBrains Mono, monospace"
                        >
                          {v}
                        </text>
                      )}
                    </g>
                  );
                })}
                {!compact && (
                  <text
                    x={padL + (cIdx + 0.5) * groupW}
                    y={padT + plotH + 14}
                    textAnchor="middle"
                    fontSize="10.5"
                    fill="#5C5368"
                    fontFamily="DM Sans, sans-serif"
                  >
                    {cat}
                  </text>
                )}
              </g>
            );
          })
        )}

        {!compact && series.length > 1 && (
          <g transform={`translate(${padL}, ${svgH - 14})`}>
            {series.map((ser, sIdx) => (
              <g key={ser.name} transform={`translate(${sIdx * 125}, 0)`}>
                <rect x="0" y="-8" width="9" height="9" rx="2" fill={palette[sIdx]} />
                <text x="14" y="0" fontSize="10" fill="#5C5368" fontFamily="DM Sans, sans-serif">
                  {ser.name}
                </text>
              </g>
            ))}
          </g>
        )}
      </svg>
    </div>
  );
}

interface SlideCanvasProps {
  slide: ParsedSlide;
  slideWidthIn: number;
  slideHeightIn: number;
  stageWidthPx: number;
  compact?: boolean;
  editable?: boolean;
  selectedTextTarget?: string | null;
  onSelectEditableText?: (text: string) => void;
}

export function SlideCanvas({
  slide,
  slideWidthIn,
  slideHeightIn,
  stageWidthPx,
  compact = false,
  editable = false,
  selectedTextTarget = null,
  onSelectEditableText,
}: SlideCanvasProps) {
  const safeWIn = slideWidthIn || 10;
  const safeHIn = slideHeightIn || 5.625;
  const stageHeightPx = (stageWidthPx * safeHIn) / safeWIn;
  const ptScale = stageWidthPx / (safeWIn * 72);
  const darkSlide = isDarkHex(slide.backgroundColor);

  return (
    <div
      style={{
        width: `${stageWidthPx}px`,
        height: `${stageHeightPx}px`,
        backgroundColor: `#${slide.backgroundColor || 'FFFFFF'}`,
      }}
      className="relative overflow-hidden select-text"
    >
      {slide.elements.map((el, idx) => {
        const leftPct = `${(el.x / safeWIn) * 100}%`;
        const topPct = `${(el.y / safeHIn) * 100}%`;
        const widthPct = `${(el.w / safeWIn) * 100}%`;
        const heightPct = `${(el.h / safeHIn) * 100}%`;

        if (el.kind === 'image') {
          return (
            <img
              key={idx}
              src={el.dataUrl}
              alt={el.alt || 'Slide graphic'}
              style={{ left: leftPct, top: topPct, width: widthPct, height: heightPct }}
              className="absolute object-contain pointer-events-none"
            />
          );
        }

        if (el.kind === 'chart') {
          return (
            <div
              key={idx}
              style={{ left: leftPct, top: topPct, width: widthPct, height: heightPct }}
              className="absolute"
            >
              <SvgSlideChart element={el} compact={compact} />
            </div>
          );
        }

        if (el.kind === 'table') {
          const tableFontPx = Math.max(compact ? 3.5 : 8, 11.5 * ptScale);
          const cellPadY = Math.max(1, 4.5 * ptScale);
          const cellPadX = Math.max(2, 6 * ptScale);
          return (
            <div
              key={idx}
              style={{ left: leftPct, top: topPct, width: widthPct, minHeight: heightPct }}
              className="absolute"
            >
              <table className="w-full border-collapse">
                <tbody>
                  {el.rows.map((row, rIdx) => (
                    <tr key={rIdx}>
                      {row.map((cell, cIdx) => {
                        const isSelectedCell = editable && selectedTextTarget === cell.text;
                        return (
                          <td
                            key={cIdx}
                            onClick={
                              editable && cell.text && onSelectEditableText
                                ? () => onSelectEditableText(cell.text)
                                : undefined
                            }
                            style={{
                              backgroundColor: cell.fillColor ? `#${cell.fillColor}` : '#FFFFFF',
                              color: cell.textColor ? `#${cell.textColor}` : '#1E1935',
                              fontWeight: cell.bold ? 700 : 400,
                              fontSize: `${tableFontPx}px`,
                              textAlign: cell.align || 'left',
                              padding: `${cellPadY}px ${cellPadX}px`,
                              border: isSelectedCell ? '1.5px solid #EA580C' : '1px solid #E7DFD6',
                              lineHeight: 1.25,
                            }}
                            className={`align-middle break-words ${
                              editable && cell.text ? 'cursor-text hover:outline-1 hover:outline-dashed hover:outline-[#EA580C]' : ''
                            }`}
                          >
                            {cell.text}
                          </td>
                        );
                      })}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          );
        }

        if (el.shapeType === 'line') {
          return (
            <div
              key={idx}
              style={{
                left: leftPct,
                top: topPct,
                width: widthPct,
                height: `${Math.max(1, (el.lineWidthPt || 1.5) * ptScale)}px`,
                backgroundColor: el.lineColor ? `#${el.lineColor}` : '#D6C9BA',
              }}
              className="absolute"
            />
          );
        }

        const radius =
          el.shapeType === 'ellipse'
            ? '9999px'
            : el.shapeType === 'roundRect'
              ? `${Math.max(2, 9 * ptScale)}px`
              : '0px';

        const justifyClass =
          el.valign === 'middle'
            ? 'justify-center'
            : el.valign === 'bottom'
              ? 'justify-end'
              : 'justify-start';

        const shapeBgDark = el.fillColor ? isDarkHex(el.fillColor) : darkSlide;
        const fallbackTextColor = shapeBgDark ? '#FFFFFF' : '#1E1935';

        return (
          <div
            key={idx}
            style={{
              left: leftPct,
              top: topPct,
              width: widthPct,
              height: heightPct,
              backgroundColor: el.fillColor
                ? hexToRgba(el.fillColor, el.fillOpacity ?? 1)
                : 'transparent',
              border: el.lineColor
                ? `${Math.max(1, (el.lineWidthPt || 1) * ptScale)}px solid #${el.lineColor}`
                : undefined,
              borderRadius: radius,
            }}
            className={`absolute flex flex-col ${justifyClass} overflow-hidden`}
          >
            {el.paragraphs.map((p, pIdx) => {
              const fontSizePx = Math.max(compact ? 3 : 8.5, (p.fontSizePt || 13) * ptScale);
              const isSelected = editable && selectedTextTarget === p.text;
              return (
                <p
                  key={pIdx}
                  onClick={
                    editable && onSelectEditableText
                      ? (e) => {
                          e.stopPropagation();
                          onSelectEditableText(p.text);
                        }
                      : undefined
                  }
                  style={{
                    fontSize: `${fontSizePx}px`,
                    fontWeight: p.bold ? 700 : 400,
                    fontStyle: p.italic ? 'italic' : 'normal',
                    color: p.color ? `#${p.color}` : fallbackTextColor,
                    textAlign: p.align || 'left',
                    lineHeight: 1.24,
                    marginBottom:
                      pIdx < el.paragraphs.length - 1 ? `${Math.max(1, 5 * ptScale)}px` : 0,
                  }}
                  className={`break-words ${
                    editable
                      ? `cursor-text rounded-xs transition-shadow ${
                          isSelected
                            ? 'ring-2 ring-[#EA580C] bg-[#EA580C]/10'
                            : 'hover:ring-1 hover:ring-dashed hover:ring-[#EA580C]/75'
                        }`
                      : ''
                  }`}
                >
                  {p.bullet ? `• ${p.text}` : p.text}
                </p>
              );
            })}
          </div>
        );
      })}
    </div>
  );
}
