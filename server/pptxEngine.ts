import JSZip from 'jszip';
import PptxGenJS from 'pptxgenjs';
import type {
  ParsedSlide,
  PptxInspection,
  PptxThemePalette,
  SlideAttachment,
  SlideChartSeries,
  SlideComment,
  SlideElement,
  SlideTableCell,
  SlideTextParagraph,
} from '../src/types/vod.ts';
import {
  applyThemeToThemeXml,
  escapeXml,
  extractCommentsFromPptxXml,
  extractNotesTextFromXml,
  normalizeHexColor,
  type PptxThemeInput,
  replaceTextInSlideXml,
  sanitizeEmbeddedXlsxEntries,
  sanitizePptxFilename,
  sanitizePptxXmlEntries,
  unescapeXml,
  validatePptxPackageEntries,
} from './pptxUtils.ts';

export type PptxThemePresetName =
  | 'solar_amber'
  | 'midnight_executive'
  | 'warm_terracotta'
  | 'forest_moss'
  | 'teal_trust'
  | 'charcoal_minimal';

export interface SlideStatItem {
  value: string;
  label: string;
  delta?: string;
}

export interface SlideCardItem {
  title: string;
  body: string;
  tag?: string;
}

export interface SlideTimelineStep {
  step: string;
  title: string;
  detail: string;
}

export interface SlideSpecInput {
  layout:
    | 'cover'
    | 'section'
    | 'content'
    | 'two_column'
    | 'stats'
    | 'cards'
    | 'table'
    | 'chart'
    | 'timeline'
    | 'closing';
  title: string;
  subtitle?: string;
  eyebrow?: string;
  bullets?: string[];
  body?: string;
  leftTitle?: string;
  leftBullets?: string[];
  rightTitle?: string;
  rightBullets?: string[];
  stats?: SlideStatItem[];
  cards?: SlideCardItem[];
  headers?: string[];
  rows?: string[][];
  chartType?: 'bar' | 'col' | 'line' | 'pie' | 'doughnut';
  chartTitle?: string;
  chartCategories?: string[];
  chartSeries?: Array<{ name: string; values: number[]; color?: string }>;
  timeline?: SlideTimelineStep[];
  calloutTitle?: string;
  calloutText?: string;
  notes?: string;
  darkBackground?: boolean;
}

export interface CreatePptxInput {
  filename: string;
  title: string;
  subtitle?: string;
  author?: string;
  layout?: '16x9' | 'wide';
  themePreset?: PptxThemePresetName;
  startSlideNumber?: number;
  customPalette?: {
    name?: string;
    primary?: string;
    secondary?: string;
    accent?: string;
    background?: string;
    surface?: string;
    text?: string;
    muted?: string;
  };
  slides: SlideSpecInput[];
}

interface ResolvedPalette {
  name: string;
  primary: string;
  secondary: string;
  accent: string;
  darkBg: string;
  lightBg: string;
  surface: string;
  border: string;
  text: string;
  muted: string;
  chartColors: string[];
}

const THEME_PRESETS: Record<PptxThemePresetName, ResolvedPalette> = {
  solar_amber: {
    name: 'Vod Solar Amber',
    primary: 'EA580C',
    secondary: '2E2252',
    accent: 'FB923C',
    darkBg: '231B3D',
    lightBg: 'FFFFFF',
    surface: 'FFF7F0',
    border: 'FDBA74',
    text: '1E1935',
    muted: '5C5368',
    chartColors: ['EA580C', '2E2252', 'FB923C', '0F766E', 'D97706'],
  },
  midnight_executive: {
    name: 'Midnight Executive',
    primary: '1E2761',
    secondary: '334155',
    accent: '3B82F6',
    darkBg: '151C48',
    lightBg: 'FFFFFF',
    surface: 'F1F5F9',
    border: 'CBD5E1',
    text: '0F172A',
    muted: '475569',
    chartColors: ['1E2761', '3B82F6', '0EA5E9', '64748B', 'F59E0B'],
  },
  warm_terracotta: {
    name: 'Warm Terracotta',
    primary: 'B85042',
    secondary: '3D4B41',
    accent: 'D97757',
    darkBg: '2D2422',
    lightBg: 'FFFFFF',
    surface: 'F7F3EF',
    border: 'E2D5C8',
    text: '231F1E',
    muted: '645853',
    chartColors: ['B85042', '5E7A69', 'D97757', '8C6D62', 'C28D4E'],
  },
  forest_moss: {
    name: 'Forest & Moss',
    primary: '2C5F2D',
    secondary: '4A7C59',
    accent: '84A94C',
    darkBg: '1C3A1E',
    lightBg: 'FFFFFF',
    surface: 'F3F7F2',
    border: 'C9DEC6',
    text: '182619',
    muted: '526353',
    chartColors: ['2C5F2D', '84A94C', '4A7C59', '1E4620', 'D97706'],
  },
  teal_trust: {
    name: 'Teal Trust',
    primary: '028090',
    secondary: '05668D',
    accent: '00A896',
    darkBg: '0B3948',
    lightBg: 'FFFFFF',
    surface: 'F0F9FA',
    border: 'BBE6EA',
    text: '0F2933',
    muted: '4D6A73',
    chartColors: ['028090', '00A896', '05668D', '02C39A', '475569'],
  },
  charcoal_minimal: {
    name: 'Charcoal Minimal',
    primary: '36454F',
    secondary: '212121',
    accent: 'EA580C',
    darkBg: '1F2429',
    lightBg: 'FFFFFF',
    surface: 'F4F5F6',
    border: 'D4D8DD',
    text: '181C20',
    muted: '5A626B',
    chartColors: ['36454F', 'EA580C', '64748B', '94A3B8', '0F766E'],
  },
};

export interface PptxThemePresetSummary {
  id: PptxThemePresetName;
  name: string;
  primary: string;
  secondary: string;
  accent: string;
  darkBg: string;
  surface: string;
}

export function listThemePresets(): PptxThemePresetSummary[] {
  return (Object.keys(THEME_PRESETS) as PptxThemePresetName[]).map((id) => ({
    id,
    name: THEME_PRESETS[id].name,
    primary: THEME_PRESETS[id].primary,
    secondary: THEME_PRESETS[id].secondary,
    accent: THEME_PRESETS[id].accent,
    darkBg: THEME_PRESETS[id].darkBg,
    surface: THEME_PRESETS[id].surface,
  }));
}

function resolvePalette(input: CreatePptxInput): ResolvedPalette {
  const base = THEME_PRESETS[input.themePreset || 'solar_amber'] || THEME_PRESETS.solar_amber;
  if (!input.customPalette) return base;
  const cp = input.customPalette;
  const primary = normalizeHexColor(cp.primary, base.primary);
  const secondary = normalizeHexColor(cp.secondary, base.secondary);
  const accent = normalizeHexColor(cp.accent, base.accent);
  return {
    name: cp.name || base.name,
    primary,
    secondary,
    accent,
    darkBg: secondary,
    lightBg: normalizeHexColor(cp.background, base.lightBg),
    surface: normalizeHexColor(cp.surface, base.surface),
    border: base.border,
    text: normalizeHexColor(cp.text, base.text),
    muted: normalizeHexColor(cp.muted, base.muted),
    chartColors: [primary, secondary, accent, '0F766E', 'D97706'],
  };
}

function toThemeInput(palette: ResolvedPalette): PptxThemeInput {
  return {
    name: palette.name,
    colors: {
      dk1: palette.text,
      lt1: palette.lightBg,
      dk2: palette.secondary,
      lt2: palette.surface,
      accent1: palette.primary,
      accent2: palette.accent,
      accent3: palette.secondary,
      accent4: palette.chartColors[3] || '0F766E',
      accent5: palette.chartColors[4] || 'D97706',
      accent6: palette.muted,
      hlink: palette.primary,
      folHlink: palette.secondary,
    },
  };
}

function addBulletsOrBody(
  slide: PptxGenJS.Slide,
  items: string[],
  pos: { x: number; y: number; w: number; h: number },
  color: string,
  fontSize = 15,
) {
  if (items.length === 0) return;
  const textItems = items.map((item, idx) => ({
    text: item.replace(/^[•\-*]\s+/, ''),
    options: {
      bullet: true as const,
      breakLine: idx < items.length - 1,
      paraSpaceAfter: 8,
    },
  }));
  slide.addText(textItems, {
    x: pos.x,
    y: pos.y,
    w: pos.w,
    h: pos.h,
    fontFace: 'Calibri',
    fontSize,
    color,
    valign: 'top',
    isTextBox: true,
    margin: 0,
  });
}

function addSlideHeader(
  slide: PptxGenJS.Slide,
  title: string,
  subtitle: string | undefined,
  eyebrow: string | undefined,
  palette: ResolvedPalette,
  darkMode: boolean,
  slideW: number,
  slideNumber: number,
) {
  const titleColor = darkMode ? 'FFFFFF' : palette.text;
  const subColor = darkMode ? 'D8D4E8' : palette.muted;
  const eyebrowColor = darkMode ? palette.accent : palette.primary;

  if (eyebrow) {
    slide.addText(eyebrow.toUpperCase(), {
      x: 0.6,
      y: 0.32,
      w: slideW - 1.8,
      h: 0.25,
      fontFace: 'Calibri',
      fontSize: 10,
      bold: true,
      charSpacing: 1.8,
      color: eyebrowColor,
      isTextBox: true,
      margin: 0,
    });
  }

  // Clean title at consistent top anchor (no decorative underline per SKILL.md)
  slide.addText(title.replace(/\.$/, ''), {
    x: 0.6,
    y: eyebrow ? 0.54 : 0.4,
    w: slideW - 1.5,
    h: 0.58,
    fontFace: 'Calibri',
    fontSize: 28,
    bold: true,
    color: titleColor,
    isTextBox: true,
    margin: 0,
  });

  if (subtitle) {
    slide.addText(subtitle, {
      x: 0.6,
      y: eyebrow ? 1.12 : 0.98,
      w: slideW - 1.4,
      h: 0.34,
      fontFace: 'Calibri',
      fontSize: 13,
      color: subColor,
      isTextBox: true,
      margin: 0,
    });
  }

  // Subtle top-right slide counter
  slide.addText(String(slideNumber).padStart(2, '0'), {
    x: slideW - 1.1,
    y: 0.4,
    w: 0.5,
    h: 0.3,
    fontFace: 'Calibri',
    fontSize: 11,
    bold: true,
    align: 'right',
    color: subColor,
    isTextBox: true,
    margin: 0,
  });
}

export async function sanitizeEmbeddedXlsxBuffer(rawXlsx: Uint8Array | Buffer): Promise<Buffer> {
  const xlsxZip = await JSZip.loadAsync(rawXlsx);
  const rawEntries: Record<string, string | Uint8Array> = {};

  for (const [name, fileObj] of Object.entries(xlsxZip.files)) {
    if (fileObj.dir || name.endsWith('/')) continue;
    const isText = name.endsWith('.xml') || name.endsWith('.rels');
    rawEntries[name] = isText ? await fileObj.async('string') : await fileObj.async('uint8array');
  }

  const sanitizedEntries = sanitizeEmbeddedXlsxEntries(rawEntries);
  const cleanXlsx = new JSZip();
  for (const [name, content] of Object.entries(sanitizedEntries)) {
    cleanXlsx.file(name, content, { createFolders: false });
  }

  return Buffer.from(
    await cleanXlsx.generateAsync({
      type: 'nodebuffer',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
    }),
  );
}

async function sanitizePackageEntriesAndEmbeddings(
  rawEntries: Record<string, string | Uint8Array>,
): Promise<Record<string, string | Uint8Array>> {
  const normalized = sanitizePptxXmlEntries(rawEntries);
  for (const [name, content] of Object.entries(normalized)) {
    if (
      /^ppt\/embeddings\/[^/]+\.xlsx$/i.test(name) &&
      typeof content !== 'string'
    ) {
      normalized[name] = await sanitizeEmbeddedXlsxBuffer(content);
    }
  }
  return normalized;
}

export async function repackPptxBuffer(rawBuffer: Buffer, theme?: PptxThemeInput): Promise<Buffer> {
  const zip = await JSZip.loadAsync(rawBuffer);
  const rawEntries: Record<string, string | Uint8Array> = {};

  for (const [name, fileObj] of Object.entries(zip.files)) {
    if (fileObj.dir || name.endsWith('/')) {
      continue;
    }
    const isText = name.endsWith('.xml') || name.endsWith('.rels');
    if (isText) {
      let content = await fileObj.async('string');
      if (name === 'ppt/theme/theme1.xml' && theme) {
        content = applyThemeToThemeXml(content, theme);
      }
      rawEntries[name] = content;
    } else {
      rawEntries[name] = await fileObj.async('uint8array');
    }
  }

  return packAndValidateEntries(rawEntries);
}

export async function createPptxFromSpec(input: CreatePptxInput): Promise<{
  buffer: Buffer;
  filename: string;
  slideCount: number;
  wordCount: number;
}> {
  const filename = sanitizePptxFilename(input.filename || input.title);
  const palette = resolvePalette(input);
  const isWide = input.layout === 'wide';
  const slideW = isWide ? 13.333 : 10;
  const slideH = isWide ? 7.5 : 5.625;

  const pres = new PptxGenJS();
  pres.layout = isWide ? 'LAYOUT_WIDE' : 'LAYOUT_16x9';
  pres.title = input.title || 'Vod Slide Presentation';
  pres.subject = input.subtitle || 'Presentation Deck';
  pres.author = input.author || 'Vod Slide';

  let totalWords = 0;
  const countWords = (s: string | undefined) => {
    if (!s) return;
    const m = s.trim().match(/\S+/g);
    if (m) totalWords += m.length;
  };

  const slidesToBuild: SlideSpecInput[] =
    input.slides.length > 0
      ? input.slides
      : [
          {
            layout: 'cover',
            title: input.title,
            subtitle: input.subtitle || 'Executive Presentation',
          },
        ];

  const baseSlideNum = Math.max(1, Math.floor(input.startSlideNumber || 1));
  slidesToBuild.forEach((spec, idx) => {
    const slideNum = baseSlideNum + idx;
    const slide = pres.addSlide();
    const isDark =
      spec.darkBackground ??
      (spec.layout === 'cover' || spec.layout === 'section' || spec.layout === 'closing');

    slide.background = { color: isDark ? palette.darkBg : palette.lightBg };
    countWords(spec.title);
    countWords(spec.subtitle);
    countWords(spec.eyebrow);
    countWords(spec.body);
    countWords(spec.notes);

    if (spec.notes) {
      slide.addNotes(spec.notes);
    }

    if (spec.layout === 'cover') {
      // Geometric ambient visual motif (rounded accent card on right)
      slide.addShape('roundRect', {
        x: slideW - 2.6,
        y: 0.85,
        w: 2.0,
        h: slideH - 1.7,
        rectRadius: 0.14,
        fill: { color: palette.primary, transparency: 14 },
        line: { color: palette.accent, width: 1 },
      });
      slide.addShape('ellipse', {
        x: slideW - 2.15,
        y: 1.5,
        w: 1.1,
        h: 1.1,
        fill: { color: palette.accent },
      });

      if (spec.eyebrow) {
        slide.addText(spec.eyebrow.toUpperCase(), {
          x: 0.75,
          y: 1.15,
          w: slideW - 3.8,
          h: 0.3,
          fontFace: 'Calibri',
          fontSize: 11,
          bold: true,
          charSpacing: 2.2,
          color: palette.accent,
          isTextBox: true,
          margin: 0,
        });
      }

      slide.addText(spec.title.replace(/\.$/, ''), {
        x: 0.75,
        y: 1.55,
        w: slideW - 3.7,
        h: 1.6,
        fontFace: 'Calibri',
        fontSize: 40,
        bold: true,
        color: 'FFFFFF',
        valign: 'top',
        isTextBox: true,
        margin: 0,
      });

      if (spec.subtitle) {
        slide.addText(spec.subtitle, {
          x: 0.75,
          y: 3.35,
          w: slideW - 3.8,
          h: 0.8,
          fontFace: 'Calibri',
          fontSize: 17,
          color: 'DDD6EE',
          isTextBox: true,
          margin: 0,
        });
      }

      slide.addText(`${input.author || 'Vod Slide'} · ${new Date().toLocaleDateString('en-US', { month: 'short', year: 'numeric' })}`, {
        x: 0.75,
        y: slideH - 0.75,
        w: 5.5,
        h: 0.3,
        fontFace: 'Calibri',
        fontSize: 11,
        color: 'B8B0CF',
        isTextBox: true,
        margin: 0,
      });
      return;
    }

    if (spec.layout === 'section' || spec.layout === 'closing') {
      const hasSubtitle = Boolean(spec.subtitle || spec.body);
      const hasBullets = Boolean(spec.bullets && spec.bullets.length > 0);
      const topAnchor = hasBullets ? 0.95 : slideH * 0.28;

      slide.addShape('roundRect', {
        x: 0.75,
        y: topAnchor,
        w: 0.85,
        h: 0.34,
        rectRadius: 0.12,
        fill: { color: palette.primary },
      });
      slide.addText(String(slideNum).padStart(2, '0'), {
        x: 0.75,
        y: topAnchor,
        w: 0.85,
        h: 0.34,
        fontFace: 'Calibri',
        fontSize: 12,
        bold: true,
        align: 'center',
        valign: 'middle',
        color: 'FFFFFF',
        isTextBox: true,
        margin: 0,
      });

      const titleY = topAnchor + 0.52;
      slide.addText(spec.title.replace(/\.$/, ''), {
        x: 0.75,
        y: titleY,
        w: slideW - 1.5,
        h: 0.85,
        fontFace: 'Calibri',
        fontSize: 36,
        bold: true,
        color: 'FFFFFF',
        isTextBox: true,
        margin: 0,
      });

      const subY = titleY + 0.9;
      if (hasSubtitle) {
        slide.addText(spec.subtitle || spec.body || '', {
          x: 0.75,
          y: subY,
          w: slideW - 1.8,
          h: 0.55,
          fontFace: 'Calibri',
          fontSize: 16,
          color: 'DDD6EE',
          isTextBox: true,
          margin: 0,
        });
      }

      if (hasBullets && spec.bullets) {
        spec.bullets.forEach((b) => countWords(b));
        addBulletsOrBody(
          slide,
          spec.bullets,
          {
            x: 0.75,
            y: hasSubtitle ? subY + 0.68 : subY,
            w: slideW - 1.6,
            h: Math.max(1.2, slideH - (hasSubtitle ? subY + 1.0 : subY + 0.4)),
          },
          'F3EFEA',
          15,
        );
      }
      return;
    }

    // Standard content header
    addSlideHeader(slide, spec.title, spec.subtitle, spec.eyebrow, palette, isDark, slideW, slideNum);
    const contentTop = spec.subtitle ? 1.55 : 1.32;
    const contentH = slideH - contentTop - 0.5;
    const textColor = isDark ? 'F8FAFC' : palette.text;
    const cardFill = isDark ? '2E254D' : palette.surface;
    const cardBorder = isDark ? '4C3F78' : palette.border;

    if (spec.layout === 'stats' && spec.stats && spec.stats.length > 0) {
      const stats = spec.stats.slice(0, 4);
      const gap = 0.28;
      const totalW = slideW - 1.2;
      const cardW = (totalW - gap * (stats.length - 1)) / stats.length;
      const cardH = spec.calloutText || spec.body ? 2.15 : 2.7;

      stats.forEach((st, sIdx) => {
        countWords(st.value);
        countWords(st.label);
        countWords(st.delta);
        const cx = 0.6 + sIdx * (cardW + gap);
        slide.addShape('roundRect', {
          x: cx,
          y: contentTop,
          w: cardW,
          h: cardH,
          rectRadius: 0.08,
          fill: { color: cardFill },
          line: { color: cardBorder, width: 1 },
        });
        slide.addText(st.value, {
          x: cx + 0.22,
          y: contentTop + 0.3,
          w: cardW - 0.44,
          h: 0.85,
          fontFace: 'Calibri',
          fontSize: 38,
          bold: true,
          color: palette.primary,
          isTextBox: true,
          margin: 0,
        });
        slide.addText(st.label, {
          x: cx + 0.22,
          y: contentTop + 1.18,
          w: cardW - 0.44,
          h: 0.5,
          fontFace: 'Calibri',
          fontSize: 14,
          bold: true,
          color: textColor,
          isTextBox: true,
          margin: 0,
        });
        if (st.delta) {
          slide.addText(st.delta, {
            x: cx + 0.22,
            y: contentTop + 1.65,
            w: cardW - 0.44,
            h: 0.35,
            fontFace: 'Calibri',
            fontSize: 12,
            color: palette.muted,
            isTextBox: true,
            margin: 0,
          });
        }
      });

      const bottomText = spec.calloutText || spec.body;
      if (bottomText) {
        countWords(bottomText);
        slide.addShape('roundRect', {
          x: 0.6,
          y: contentTop + cardH + 0.3,
          w: totalW,
          h: Math.max(0.85, slideH - (contentTop + cardH + 0.7)),
          rectRadius: 0.08,
          fill: { color: isDark ? '251D40' : 'FFFFFF' },
          line: { color: cardBorder, width: 1 },
        });
        slide.addText(bottomText, {
          x: 0.85,
          y: contentTop + cardH + 0.44,
          w: totalW - 0.5,
          h: 0.75,
          fontFace: 'Calibri',
          fontSize: 14,
          color: textColor,
          isTextBox: true,
          margin: 0,
        });
      }
      return;
    }

    if (spec.layout === 'cards' && spec.cards && spec.cards.length > 0) {
      const cards = spec.cards.slice(0, 6);
      const cols = cards.length <= 3 ? cards.length : cards.length === 4 ? 2 : 3;
      const rows = Math.ceil(cards.length / cols);
      const gapX = 0.28;
      const gapY = 0.24;
      const totalW = slideW - 1.2;
      const cardW = (totalW - gapX * (cols - 1)) / cols;
      const cardH = (contentH - gapY * (rows - 1)) / rows;

      cards.forEach((c, cIdx) => {
        countWords(c.title);
        countWords(c.body);
        const col = cIdx % cols;
        const row = Math.floor(cIdx / cols);
        const cx = 0.6 + col * (cardW + gapX);
        const cy = contentTop + row * (cardH + gapY);

        slide.addShape('roundRect', {
          x: cx,
          y: cy,
          w: cardW,
          h: cardH,
          rectRadius: 0.08,
          fill: { color: cardFill },
          line: { color: cardBorder, width: 1 },
        });

        // Circular icon badge
        slide.addShape('ellipse', {
          x: cx + 0.22,
          y: cy + 0.22,
          w: 0.34,
          h: 0.34,
          fill: { color: palette.primary },
        });
        slide.addText(String(cIdx + 1), {
          x: cx + 0.22,
          y: cy + 0.22,
          w: 0.34,
          h: 0.34,
          fontFace: 'Calibri',
          fontSize: 12,
          bold: true,
          align: 'center',
          valign: 'middle',
          color: 'FFFFFF',
          isTextBox: true,
          margin: 0,
        });

        slide.addText(c.title, {
          x: cx + 0.68,
          y: cy + 0.22,
          w: cardW - 0.9,
          h: 0.38,
          fontFace: 'Calibri',
          fontSize: 16,
          bold: true,
          color: textColor,
          isTextBox: true,
          margin: 0,
        });

        slide.addText(c.body, {
          x: cx + 0.22,
          y: cy + 0.68,
          w: cardW - 0.44,
          h: Math.max(0.5, cardH - 0.85),
          fontFace: 'Calibri',
          fontSize: 14,
          color: isDark ? 'DDD6EE' : palette.muted,
          valign: 'top',
          isTextBox: true,
          margin: 0,
        });
      });
      return;
    }

    if (spec.layout === 'table' && spec.headers && spec.rows) {
      const headers = spec.headers;
      const rows = spec.rows;
      headers.forEach((h) => countWords(h));
      rows.forEach((r) => r.forEach((c) => countWords(c)));

      const tableRows: PptxGenJS.TableRow[] = [
        headers.map((h) => ({
          text: h,
          options: {
            bold: true,
            color: 'FFFFFF',
            fill: { color: palette.secondary },
            fontFace: 'Calibri',
            fontSize: 13,
            align: 'left' as const,
            valign: 'middle' as const,
          },
        })),
        ...rows.map((r, rIdx) =>
          headers.map((_, cIdx) => ({
            text: r[cIdx] ?? '',
            options: {
              color: palette.text,
              fill: { color: rIdx % 2 === 1 ? palette.surface : 'FFFFFF' },
              fontFace: 'Calibri',
              fontSize: 12.5,
              align: 'left' as const,
              valign: 'middle' as const,
            },
          })),
        ),
      ];

      const hasCommentary = Boolean(spec.calloutText || spec.body);
      const tableW = hasCommentary ? (slideW - 1.2) * 0.67 : slideW - 1.2;
      const firstColW = headers.length > 2 ? Number((tableW * 0.27).toFixed(2)) : Number((tableW / Math.max(1, headers.length)).toFixed(2));
      const restColW =
        headers.length > 1
          ? Number(((tableW - firstColW) / (headers.length - 1)).toFixed(2))
          : tableW;
      const colW = headers.map((_, idx) => (idx === 0 ? firstColW : restColW));
      const rowH = Math.min(0.56, Math.max(0.44, (contentH - 0.2) / Math.max(2, tableRows.length)));

      slide.addTable(tableRows, {
        x: 0.6,
        y: contentTop,
        w: tableW,
        h: Number((rowH * tableRows.length).toFixed(2)),
        colW,
        rowH,
        border: { type: 'solid', pt: 0.75, color: palette.border },
        margin: [6, 8, 6, 8],
      });

      if (hasCommentary) {
        const rightX = 0.6 + tableW + 0.3;
        const rightW = slideW - 0.6 - rightX;
        slide.addShape('roundRect', {
          x: rightX,
          y: contentTop,
          w: rightW,
          h: contentH - 0.15,
          rectRadius: 0.08,
          fill: { color: cardFill },
          line: { color: cardBorder, width: 1 },
        });
        slide.addText(spec.calloutTitle || 'Key Takeaways', {
          x: rightX + 0.22,
          y: contentTop + 0.22,
          w: rightW - 0.44,
          h: 0.35,
          fontFace: 'Calibri',
          fontSize: 16,
          bold: true,
          color: palette.primary,
          isTextBox: true,
          margin: 0,
        });
        slide.addText(spec.calloutText || spec.body || '', {
          x: rightX + 0.22,
          y: contentTop + 0.65,
          w: rightW - 0.44,
          h: contentH - 0.95,
          fontFace: 'Calibri',
          fontSize: 14,
          color: textColor,
          valign: 'top',
          isTextBox: true,
          margin: 0,
        });
      }
      return;
    }

    if (spec.layout === 'chart' && spec.chartCategories && spec.chartSeries && spec.chartSeries.length > 0) {
      const chartTypeMap: Record<string, PptxGenJS.CHART_NAME> = {
        bar: pres.ChartType.bar,
        col: pres.ChartType.bar,
        line: pres.ChartType.line,
        pie: pres.ChartType.pie,
        doughnut: pres.ChartType.doughnut,
      };
      const chartKind = spec.chartType || 'col';
      const hasNotesPanel = Boolean(spec.calloutText || spec.body || (spec.bullets && spec.bullets.length > 0));
      const chartW = hasNotesPanel ? (slideW - 1.2) * 0.64 : slideW - 1.2;

      const chartData = spec.chartSeries.map((s) => {
        countWords(s.name);
        return {
          name: s.name,
          labels: spec.chartCategories!,
          values: s.values,
        };
      });

      const seriesColors = spec.chartSeries.map((s, sIdx) =>
        normalizeHexColor(s.color, palette.chartColors[sIdx % palette.chartColors.length]),
      );

      slide.addChart(chartTypeMap[chartKind] || pres.ChartType.bar, chartData, {
        x: 0.6,
        y: contentTop,
        w: chartW,
        h: contentH - 0.1,
        barDir: chartKind === 'bar' ? 'bar' : 'col',
        showTitle: Boolean(spec.chartTitle),
        title: spec.chartTitle || '',
        titleColor: palette.text,
        titleFontFace: 'Calibri',
        titleFontSize: 13,
        showValue: true,
        dataLabelPosition: chartKind === 'pie' || chartKind === 'doughnut' ? 'bestFit' : 'outEnd',
        dataLabelColor: palette.text,
        dataLabelFontSize: 10,
        chartColors: seriesColors,
        showLegend: spec.chartSeries.length > 1 || chartKind === 'pie' || chartKind === 'doughnut',
        legendPos: 'b',
        catAxisLabelColor: palette.muted,
        valAxisLabelColor: palette.muted,
        catGridLine: { style: 'none' },
        valGridLine: { color: 'E5E7EB', size: 0.5 },
      });

      if (hasNotesPanel) {
        const panelX = 0.6 + chartW + 0.3;
        const panelW = slideW - 0.6 - panelX;
        slide.addShape('roundRect', {
          x: panelX,
          y: contentTop,
          w: panelW,
          h: contentH - 0.1,
          rectRadius: 0.08,
          fill: { color: cardFill },
          line: { color: cardBorder, width: 1 },
        });
        slide.addText(spec.calloutTitle || 'Chart Insights', {
          x: panelX + 0.22,
          y: contentTop + 0.22,
          w: panelW - 0.44,
          h: 0.35,
          fontFace: 'Calibri',
          fontSize: 16,
          bold: true,
          color: palette.primary,
          isTextBox: true,
          margin: 0,
        });
        if (spec.bullets && spec.bullets.length > 0) {
          spec.bullets.forEach((b) => countWords(b));
          addBulletsOrBody(
            slide,
            spec.bullets,
            { x: panelX + 0.22, y: contentTop + 0.65, w: panelW - 0.44, h: contentH - 0.9 },
            textColor,
            14,
          );
        } else {
          slide.addText(spec.calloutText || spec.body || '', {
            x: panelX + 0.22,
            y: contentTop + 0.65,
            w: panelW - 0.44,
            h: contentH - 0.9,
            fontFace: 'Calibri',
            fontSize: 14,
            color: textColor,
            valign: 'top',
            isTextBox: true,
            margin: 0,
          });
        }
      }
      return;
    }

    if (spec.layout === 'timeline' && spec.timeline && spec.timeline.length > 0) {
      const steps = spec.timeline.slice(0, 5);
      const gap = 0.24;
      const totalW = slideW - 1.2;
      const stepW = (totalW - gap * (steps.length - 1)) / steps.length;

      // Connector line
      slide.addShape('line', {
        x: 0.9,
        y: contentTop + 0.32,
        w: totalW - 0.6,
        h: 0,
        line: { color: palette.border, width: 2 },
      });

      steps.forEach((st, stIdx) => {
        countWords(st.step);
        countWords(st.title);
        countWords(st.detail);
        const sx = 0.6 + stIdx * (stepW + gap);
        slide.addShape('roundRect', {
          x: sx,
          y: contentTop + 0.1,
          w: 0.72,
          h: 0.42,
          rectRadius: 0.1,
          fill: { color: palette.primary },
        });
        slide.addText(st.step || `0${stIdx + 1}`, {
          x: sx,
          y: contentTop + 0.1,
          w: 0.72,
          h: 0.42,
          fontFace: 'Calibri',
          fontSize: 12,
          bold: true,
          align: 'center',
          valign: 'middle',
          color: 'FFFFFF',
          isTextBox: true,
          margin: 0,
        });

        slide.addShape('roundRect', {
          x: sx,
          y: contentTop + 0.7,
          w: stepW,
          h: contentH - 0.85,
          rectRadius: 0.08,
          fill: { color: cardFill },
          line: { color: cardBorder, width: 1 },
        });
        slide.addText(st.title, {
          x: sx + 0.18,
          y: contentTop + 0.88,
          w: stepW - 0.36,
          h: 0.45,
          fontFace: 'Calibri',
          fontSize: 15,
          bold: true,
          color: textColor,
          isTextBox: true,
          margin: 0,
        });
        slide.addText(st.detail, {
          x: sx + 0.18,
          y: contentTop + 1.38,
          w: stepW - 0.36,
          h: contentH - 1.65,
          fontFace: 'Calibri',
          fontSize: 13.5,
          color: isDark ? 'DDD6EE' : palette.muted,
          valign: 'top',
          isTextBox: true,
          margin: 0,
        });
      });
      return;
    }

    if (spec.layout === 'two_column') {
      const colW = (slideW - 1.5) / 2;
      const rightX = 0.6 + colW + 0.3;

      slide.addShape('roundRect', {
        x: 0.6,
        y: contentTop,
        w: colW,
        h: contentH - 0.15,
        rectRadius: 0.08,
        fill: { color: cardFill },
        line: { color: cardBorder, width: 1 },
      });
      slide.addText(spec.leftTitle || 'Current State', {
        x: 0.84,
        y: contentTop + 0.24,
        w: colW - 0.48,
        h: 0.38,
        fontFace: 'Calibri',
        fontSize: 18,
        bold: true,
        color: palette.primary,
        isTextBox: true,
        margin: 0,
      });
      const leftItems = spec.leftBullets || spec.bullets || [];
      leftItems.forEach((b) => countWords(b));
      addBulletsOrBody(
        slide,
        leftItems,
        { x: 0.84, y: contentTop + 0.72, w: colW - 0.48, h: contentH - 1.05 },
        textColor,
        14,
      );

      slide.addShape('roundRect', {
        x: rightX,
        y: contentTop,
        w: colW,
        h: contentH - 0.15,
        rectRadius: 0.08,
        fill: { color: cardFill },
        line: { color: cardBorder, width: 1 },
      });
      slide.addText(spec.rightTitle || 'Target State', {
        x: rightX + 0.24,
        y: contentTop + 0.24,
        w: colW - 0.48,
        h: 0.38,
        fontFace: 'Calibri',
        fontSize: 18,
        bold: true,
        color: palette.secondary,
        isTextBox: true,
        margin: 0,
      });
      const rightItems = spec.rightBullets || [];
      rightItems.forEach((b) => countWords(b));
      addBulletsOrBody(
        slide,
        rightItems,
        { x: rightX + 0.24, y: contentTop + 0.72, w: colW - 0.48, h: contentH - 1.05 },
        textColor,
        14,
      );
      return;
    }

    // Default 'content' layout: structured card + optional callout
    const hasCallout = Boolean(spec.calloutText);
    const mainW = hasCallout ? (slideW - 1.2) * 0.62 : slideW - 1.2;
    slide.addShape('roundRect', {
      x: 0.6,
      y: contentTop,
      w: mainW,
      h: contentH - 0.15,
      rectRadius: 0.08,
      fill: { color: cardFill },
      line: { color: cardBorder, width: 1 },
    });

    if (spec.body) {
      slide.addText(spec.body, {
        x: 0.85,
        y: contentTop + 0.24,
        w: mainW - 0.5,
        h: spec.bullets?.length ? 0.9 : contentH - 0.6,
        fontFace: 'Calibri',
        fontSize: 15,
        color: textColor,
        valign: 'top',
        isTextBox: true,
        margin: 0,
      });
    }

    if (spec.bullets && spec.bullets.length > 0) {
      spec.bullets.forEach((b) => countWords(b));
      addBulletsOrBody(
        slide,
        spec.bullets,
        {
          x: 0.85,
          y: spec.body ? contentTop + 1.15 : contentTop + 0.28,
          w: mainW - 0.5,
          h: contentH - (spec.body ? 1.4 : 0.6),
        },
        textColor,
        15,
      );
    }

    if (hasCallout) {
      const cX = 0.6 + mainW + 0.28;
      const cW = slideW - 0.6 - cX;
      slide.addShape('roundRect', {
        x: cX,
        y: contentTop,
        w: cW,
        h: contentH - 0.15,
        rectRadius: 0.08,
        fill: { color: palette.secondary },
      });
      slide.addText(spec.calloutTitle || 'Executive Note', {
        x: cX + 0.24,
        y: contentTop + 0.26,
        w: cW - 0.48,
        h: 0.36,
        fontFace: 'Calibri',
        fontSize: 16,
        bold: true,
        color: palette.accent,
        isTextBox: true,
        margin: 0,
      });
      slide.addText(spec.calloutText || '', {
        x: cX + 0.24,
        y: contentTop + 0.72,
        w: cW - 0.48,
        h: contentH - 1.0,
        fontFace: 'Calibri',
        fontSize: 14,
        color: 'FFFFFF',
        valign: 'top',
        isTextBox: true,
        margin: 0,
      });
    }
  });

  const rawBuffer = Buffer.from((await pres.write({ outputType: 'nodebuffer' })) as Uint8Array);
  const buffer = await repackPptxBuffer(rawBuffer, toThemeInput(palette));

  return {
    buffer,
    filename,
    slideCount: slidesToBuild.length,
    wordCount: Math.max(1, totalWords),
  };
}

// ---------- OOXML PPTX Parser & Inspector ----------

const EMU_PER_INCH = 914400;

function emuToIn(raw: string | undefined): number {
  const n = Number(raw);
  if (!Number.isFinite(n)) return 0;
  return Number((n / EMU_PER_INCH).toFixed(4));
}

function parseThemeColors(themeXml: string): PptxThemePalette {
  const nameMatch = themeXml.match(/<a:clrScheme\b[^>]*name="([^"]*)"/) || themeXml.match(/<a:theme\b[^>]*name="([^"]*)"/);
  const colors: Record<string, string> = {
    dk1: '1E1935',
    lt1: 'FFFFFF',
    dk2: '2E2252',
    lt2: 'FAF8F6',
    accent1: 'EA580C',
    accent2: 'C2410C',
    accent3: 'FB923C',
    accent4: '0F766E',
    accent5: '2563EB',
    accent6: 'D97706',
  };

  const slots = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
  for (const slot of slots) {
    const m = themeXml.match(new RegExp(`<a:${slot}>[\\s\\S]*?<a:(?:srgbClr\\s+val|sysClr[^>]*lastClr)="([0-9A-Fa-f]{6})"`, 'i'));
    if (m) {
      colors[slot] = m[1].toUpperCase();
    }
  }
  return {
    name: unescapeXml(nameMatch?.[1] || 'Presentation Theme'),
    colors,
  };
}

function resolveColorFromXml(fragment: string, themeColors: Record<string, string>): string | undefined {
  const srgb = fragment.match(/<a:srgbClr\s+val="([0-9A-Fa-f]{6})"/);
  if (srgb) return srgb[1].toUpperCase();
  const scheme = fragment.match(/<a:schemeClr\s+val="([^"]+)"/);
  if (scheme) {
    const key = scheme[1];
    const mapped =
      key === 'tx1' ? 'dk1' : key === 'bg1' ? 'lt1' : key === 'tx2' ? 'dk2' : key === 'bg2' ? 'lt2' : key;
    if (themeColors[mapped]) return themeColors[mapped];
  }
  return undefined;
}

function parseRelsMap(relsXml: string | undefined, baseDir: string): Record<string, string> {
  const map: Record<string, string> = {};
  if (!relsXml) return map;
  const relRegex = /<Relationship\b([^>]*)\/?>/g;
  let m: RegExpExecArray | null;
  while ((m = relRegex.exec(relsXml)) !== null) {
    const attrs = m[1];
    const id = attrs.match(/\bId="([^"]*)"/)?.[1];
    const target = attrs.match(/\bTarget="([^"]*)"/)?.[1];
    if (!id || !target) continue;
    // Normalize relative targets like ../notesSlides/notesSlide1.xml
    const joined = target.startsWith('/')
      ? target.slice(1)
      : `${baseDir ? `${baseDir}/` : ''}${target}`;
    const parts: string[] = [];
    for (const seg of joined.split('/')) {
      if (!seg || seg === '.') continue;
      if (seg === '..') parts.pop();
      else parts.push(seg);
    }
    map[id] = parts.join('/');
  }
  return map;
}

function parseParagraphsFromTxBody(txBodyXml: string, themeColors: Record<string, string>): SlideTextParagraph[] {
  const out: SlideTextParagraph[] = [];
  const pMatches = Array.from(txBodyXml.matchAll(/<a:p\b[^>]*>([\s\S]*?)<\/a:p>/g));
  for (const pm of pMatches) {
    const pInner = pm[1];
    const pPr = pInner.match(/<a:pPr\b([^>]*)>([\s\S]*?)<\/a:pPr>/) || pInner.match(/<a:pPr\b([^>]*)\/>/);
    const pAttrs = pPr?.[1] || '';
    const pPrBody = pPr?.[2] || '';
    const algn = pAttrs.match(/\balgn="([^"]*)"/)?.[1];
    const align: 'left' | 'center' | 'right' =
      algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : 'left';
    const hasBullet = /<a:buChar\b|<a:buAutoNum\b/.test(pPrBody) && !/<a:buNone\b/.test(pPrBody);

    const runMatches = Array.from(pInner.matchAll(/<a:r\b[^>]*>([\s\S]*?)<\/a:r>/g));
    const textParts: string[] = [];
    let bold = false;
    let italic = false;
    let fontSizePt: number | undefined;
    let color: string | undefined;

    for (const rm of runMatches) {
      const rInner = rm[1];
      const rPr = rInner.match(/<a:rPr\b([^>]*)>([\s\S]*?)<\/a:rPr>/) || rInner.match(/<a:rPr\b([^>]*)\/>/);
      if (rPr) {
        const rAttrs = rPr[1] || '';
        const rBody = rPr[2] || '';
        if (/\bb="1"/.test(rAttrs)) bold = true;
        if (/\bi="1"/.test(rAttrs)) italic = true;
        const szMatch = rAttrs.match(/\bsz="(\d+)"/);
        if (szMatch && !fontSizePt) {
          fontSizePt = Number(szMatch[1]) / 100;
        }
        if (!color && rBody) {
          color = resolveColorFromXml(rBody, themeColors);
        }
      }
      const tMatches = Array.from(rInner.matchAll(/<a:t\b[^>]*>([\s\S]*?)<\/a:t>/g));
      for (const tm of tMatches) {
        textParts.push(unescapeXml(tm[1]));
      }
    }

    const combinedText = textParts.join('');
    if (combinedText.trim() || out.length === 0) {
      out.push({
        text: combinedText,
        bold,
        italic,
        fontSizePt,
        color,
        align,
        bullet: hasBullet,
      });
    }
  }
  return out.filter((p) => p.text.length > 0);
}

function parseChartXml(
  chartXml: string,
  bounds: { x: number; y: number; w: number; h: number },
  themeColors: Record<string, string>,
): SlideElement | null {
  let chartType: 'bar' | 'col' | 'line' | 'pie' | 'doughnut' = 'col';
  if (/<c:pieChart\b/.test(chartXml)) chartType = 'pie';
  else if (/<c:doughnutChart\b/.test(chartXml)) chartType = 'doughnut';
  else if (/<c:lineChart\b/.test(chartXml)) chartType = 'line';
  else if (/<c:barChart\b/.test(chartXml)) {
    const dir = chartXml.match(/<c:barDir\s+val="([^"]*)"/)?.[1];
    chartType = dir === 'bar' ? 'bar' : 'col';
  }

  const titleMatch = chartXml.match(/<c:title>[\s\S]*?<a:t[^>]*>([\s\S]*?)<\/a:t>[\s\S]*?<\/c:title>/);
  const title = titleMatch ? unescapeXml(titleMatch[1]).trim() : undefined;

  const categories: string[] = [];
  const series: SlideChartSeries[] = [];

  const serMatches = Array.from(chartXml.matchAll(/<c:ser>([\s\S]*?)<\/c:ser>/g));
  for (const sm of serMatches) {
    const sXml = sm[1];
    const nameMatch =
      sXml.match(/<c:tx>[\s\S]*?<c:v>([\s\S]*?)<\/c:v>[\s\S]*?<\/c:tx>/) ||
      sXml.match(/<c:tx>[\s\S]*?<a:t[^>]*>([\s\S]*?)<\/a:t>[\s\S]*?<\/c:tx>/);
    const name = unescapeXml(nameMatch?.[1] || `Series ${series.length + 1}`).trim();

    if (categories.length === 0) {
      const catBlock = sXml.match(/<c:cat>([\s\S]*?)<\/c:cat>/)?.[1] || '';
      const catPts = Array.from(catBlock.matchAll(/<c:pt\b[^>]*>\s*<c:v>([\s\S]*?)<\/c:v>\s*<\/c:pt>/g));
      for (const cp of catPts) {
        categories.push(unescapeXml(cp[1]).trim());
      }
    }

    const valBlock = sXml.match(/<c:val>([\s\S]*?)<\/c:val>/)?.[1] || '';
    const valPts = Array.from(valBlock.matchAll(/<c:pt\b[^>]*>\s*<c:v>([\s\S]*?)<\/c:v>\s*<\/c:pt>/g));
    const values = valPts.map((vp) => {
      const n = Number(vp[1]);
      return Number.isFinite(n) ? n : 0;
    });

    const spPr = sXml.match(/<c:spPr>([\s\S]*?)<\/c:spPr>/)?.[1] || '';
    const color = resolveColorFromXml(spPr, themeColors);

    series.push({ name, values, color });
  }

  return {
    kind: 'chart',
    ...bounds,
    chartType,
    title,
    categories,
    series,
  };
}

function parseTableXml(
  tblXml: string,
  bounds: { x: number; y: number; w: number; h: number },
  themeColors: Record<string, string>,
): SlideElement {
  const rows: SlideTableCell[][] = [];
  let sumRowHeightIn = 0;
  const trMatches = Array.from(tblXml.matchAll(/<a:tr\b([^>]*)>([\s\S]*?)<\/a:tr>/g));
  for (const trm of trMatches) {
    const trHMatch = trm[1].match(/\bh="(\d+)"/);
    if (trHMatch) {
      sumRowHeightIn += emuToIn(trHMatch[1]);
    }
    const rowCells: SlideTableCell[] = [];
    const tcMatches = Array.from(trm[2].matchAll(/<a:tc\b[^>]*>([\s\S]*?)<\/a:tc>/g));
    for (const tcm of tcMatches) {
      const tcInner = tcm[1];
      const txBody = tcInner.match(/<a:txBody>([\s\S]*?)<\/a:txBody>/)?.[1] || '';
      const paras = parseParagraphsFromTxBody(txBody, themeColors);
      const text = paras.map((p) => p.text).join(' ').trim();
      const tcPr = tcInner.match(/<a:tcPr\b[^>]*>([\s\S]*?)<\/a:tcPr>/)?.[1] || '';
      const tcPrWithoutLines = tcPr.replace(/<a:ln[LTRB]?\b[\s\S]*?<\/a:ln[LTRB]?>/g, '');
      const fillColor = resolveColorFromXml(tcPrWithoutLines, themeColors);

      rowCells.push({
        text,
        fillColor,
        textColor: paras[0]?.color,
        bold: paras[0]?.bold,
        align: paras[0]?.align || 'left',
      });
    }
    if (rowCells.length > 0) {
      rows.push(rowCells);
    }
  }
  return {
    kind: 'table',
    ...bounds,
    h: Math.max(bounds.h, sumRowHeightIn, rows.length * 0.45),
    rows,
  };
}

export async function inspectPptxBuffer(
  buffer: Buffer,
  fileMeta: SlideAttachment,
): Promise<PptxInspection> {
  const zip = await JSZip.loadAsync(buffer);
  const entries: Record<string, string | Uint8Array> = {};

  for (const [name, fileObj] of Object.entries(zip.files)) {
    if (fileObj.dir || name.endsWith('/')) {
      entries[name] = new Uint8Array();
      continue;
    }
    if (name.endsWith('.xml') || name.endsWith('.rels')) {
      entries[name] = await fileObj.async('string');
    } else {
      entries[name] = await fileObj.async('uint8array');
    }
  }

  const validation = validatePptxPackageEntries(entries);
  const presXml = typeof entries['ppt/presentation.xml'] === 'string' ? entries['ppt/presentation.xml'] : '';
  const presRelsXml =
    typeof entries['ppt/_rels/presentation.xml.rels'] === 'string'
      ? entries['ppt/_rels/presentation.xml.rels']
      : '';
  const themeXml =
    typeof entries['ppt/theme/theme1.xml'] === 'string' ? entries['ppt/theme/theme1.xml'] : '';
  const commentAuthorsXml =
    typeof entries['ppt/commentAuthors.xml'] === 'string' ? entries['ppt/commentAuthors.xml'] : '';

  const theme = parseThemeColors(themeXml);

  // Slide size from <p:sldSz cx="..." cy="..."/>
  const sldSzMatch = presXml.match(/<p:sldSz\b([^>]*)/);
  const cxRaw = sldSzMatch?.[1].match(/cx="(\d+)"/)?.[1];
  const cyRaw = sldSzMatch?.[1].match(/cy="(\d+)"/)?.[1];
  const slideWidthIn = cxRaw ? emuToIn(cxRaw) : 10;
  const slideHeightIn = cyRaw ? emuToIn(cyRaw) : 5.625;

  const presRels = parseRelsMap(presRelsXml, 'ppt');
  const orderedSlideParts: string[] = [];
  const sldIdMatches = Array.from(presXml.matchAll(/<p:sldId\b[^>]*r:id="([^"]+)"/g));
  for (const sm of sldIdMatches) {
    const target = presRels[sm[1]];
    if (target && typeof entries[target] === 'string') {
      orderedSlideParts.push(target);
    }
  }
  if (orderedSlideParts.length === 0) {
    orderedSlideParts.push(
      ...Object.keys(entries)
        .filter((k) => /^ppt\/slides\/slide\d+\.xml$/i.test(k))
        .sort(),
    );
  }

  const authorNamesById: Record<string, string> = {};
  for (const am of Array.from(commentAuthorsXml.matchAll(/<p:cmAuthor\b([^>]*)/g))) {
    const id = am[1].match(/\bid="([^"]*)"/)?.[1];
    const name = am[1].match(/\bname="([^"]*)"/)?.[1];
    if (id && name) authorNamesById[id] = unescapeXml(name);
  }

  const slides: ParsedSlide[] = [];
  const allComments: SlideComment[] = [];
  let totalWords = 0;
  let tableCount = 0;
  let chartCount = 0;

  for (let i = 0; i < orderedSlideParts.length; i++) {
    const partName = orderedSlideParts[i];
    const slideIndex = i + 1;
    const slideXml = typeof entries[partName] === 'string' ? (entries[partName] as string) : '';
    const slideFilename = partName.split('/').pop() || '';
    const relsPart = `ppt/slides/_rels/${slideFilename}.rels`;
    const slideRels = parseRelsMap(
      typeof entries[relsPart] === 'string' ? (entries[relsPart] as string) : undefined,
      'ppt/slides',
    );

    const bgSection = slideXml.match(/<p:bg>([\s\S]*?)<\/p:bg>/)?.[1] || '';
    const backgroundColor = resolveColorFromXml(bgSection, theme.colors) || 'FFFFFF';

    const elements: SlideElement[] = [];
    const slideTextSnippets: string[] = [];

    const spTree = slideXml.match(/<p:spTree>([\s\S]*)<\/p:spTree>/)?.[1] || slideXml;

    // Parse shapes (<p:sp>)
    const spMatches = Array.from(spTree.matchAll(/<p:sp\b[^>]*>([\s\S]*?)<\/p:sp>/g));
    for (const spm of spMatches) {
      const spXml = spm[1];
      const xfrm = spXml.match(/<a:xfrm\b[^>]*>([\s\S]*?)<\/a:xfrm>/)?.[1] || '';
      const off = xfrm.match(/<a:off\b([^>]*)/)?.[1] || '';
      const ext = xfrm.match(/<a:ext\b([^>]*)/)?.[1] || '';
      const x = emuToIn(off.match(/\bx="(-?\d+)"/)?.[1]);
      const y = emuToIn(off.match(/\by="(-?\d+)"/)?.[1]);
      const w = emuToIn(ext.match(/\bcx="(\d+)"/)?.[1]);
      const h = emuToIn(ext.match(/\bcy="(\d+)"/)?.[1]);

      const prst = spXml.match(/<a:prstGeom\s+prst="([^"]*)"/)?.[1] || 'rect';
      const shapeType: 'rect' | 'roundRect' | 'ellipse' | 'line' =
        prst === 'roundRect'
          ? 'roundRect'
          : prst === 'ellipse'
            ? 'ellipse'
            : prst === 'line' || prst === 'straightConnector1'
              ? 'line'
              : 'rect';

      const spPr = spXml.match(/<p:spPr\b[^>]*>([\s\S]*?)<\/p:spPr>/)?.[1] || '';
      const spPrWithoutLn = spPr.replace(/<a:ln\b[\s\S]*?<\/a:ln>/g, '');
      const fillColor = /<a:noFill\/>/.test(spPrWithoutLn)
        ? undefined
        : resolveColorFromXml(spPrWithoutLn, theme.colors);
      const alphaMatch = spPrWithoutLn.match(/<a:alpha\s+val="(\d+)"/);
      const fillOpacity = alphaMatch ? Number(alphaMatch[1]) / 100000 : 1;

      const lnBlock = spPr.match(/<a:ln\b([^>]*)>([\s\S]*?)<\/a:ln>/);
      const lineColor = lnBlock ? resolveColorFromXml(lnBlock[2], theme.colors) : undefined;
      const lineWMatch = lnBlock?.[1].match(/\bw="(\d+)"/);
      const lineWidthPt = lineWMatch ? Math.max(0.5, Number(lineWMatch[1]) / 12700) : undefined;

      const txBody = spXml.match(/<p:txBody>([\s\S]*?)<\/p:txBody>/)?.[1] || '';
      const valignAttr = txBody.match(/<a:bodyPr\b[^>]*\banchor="([^"]*)"/)?.[1];
      const valign: 'top' | 'middle' | 'bottom' =
        valignAttr === 'ctr' ? 'middle' : valignAttr === 'b' ? 'bottom' : 'top';

      const paragraphs = parseParagraphsFromTxBody(txBody, theme.colors);
      for (const p of paragraphs) {
        slideTextSnippets.push(p.text);
      }

      if (w > 0 || h > 0 || paragraphs.length > 0) {
        elements.push({
          kind: 'shape',
          x,
          y,
          w,
          h,
          shapeType,
          fillColor,
          fillOpacity,
          lineColor,
          lineWidthPt,
          valign,
          paragraphs,
        });
      }
    }

    // Parse graphicFrames (tables and charts)
    const gfMatches = Array.from(spTree.matchAll(/<p:graphicFrame\b[^>]*>([\s\S]*?)<\/p:graphicFrame>/g));
    for (const gfm of gfMatches) {
      const gfXml = gfm[1];
      const xfrm = gfXml.match(/<p:xfrm\b[^>]*>([\s\S]*?)<\/p:xfrm>/)?.[1] || '';
      const off = xfrm.match(/<a:off\b([^>]*)/)?.[1] || '';
      const ext = xfrm.match(/<a:ext\b([^>]*)/)?.[1] || '';
      const bounds = {
        x: emuToIn(off.match(/\bx="(-?\d+)"/)?.[1]),
        y: emuToIn(off.match(/\by="(-?\d+)"/)?.[1]),
        w: emuToIn(ext.match(/\bcx="(\d+)"/)?.[1]),
        h: emuToIn(ext.match(/\bcy="(\d+)"/)?.[1]),
      };

      const tblMatch = gfXml.match(/<a:tbl\b[^>]*>([\s\S]*?)<\/a:tbl>/);
      if (tblMatch) {
        tableCount++;
        const tblEl = parseTableXml(tblMatch[1], bounds, theme.colors);
        elements.push(tblEl);
        if (tblEl.kind === 'table') {
          for (const row of tblEl.rows) {
            slideTextSnippets.push(row.map((c) => c.text).join(' | '));
          }
        }
        continue;
      }

      const chartRelMatch = gfXml.match(/<c:chart\b[^>]*r:id="([^"]+)"/);
      if (chartRelMatch) {
        const chartPart = slideRels[chartRelMatch[1]];
        const chartXml = chartPart && typeof entries[chartPart] === 'string' ? (entries[chartPart] as string) : '';
        if (chartXml) {
          const chartEl = parseChartXml(chartXml, bounds, theme.colors);
          if (chartEl) {
            chartCount++;
            elements.push(chartEl);
            if (chartEl.kind === 'chart' && chartEl.title) {
              slideTextSnippets.push(chartEl.title);
            }
          }
        }
      }
    }

    // Parse embedded pictures (<p:pic>)
    const picMatches = Array.from(spTree.matchAll(/<p:pic\b[^>]*>([\s\S]*?)<\/p:pic>/g));
    for (const pm of picMatches) {
      const picXml = pm[1];
      const xfrm = picXml.match(/<a:xfrm\b[^>]*>([\s\S]*?)<\/a:xfrm>/)?.[1] || '';
      const off = xfrm.match(/<a:off\b([^>]*)/)?.[1] || '';
      const ext = xfrm.match(/<a:ext\b([^>]*)/)?.[1] || '';
      const embedId = picXml.match(/<a:blip\b[^>]*r:embed="([^"]+)"/)?.[1];
      if (!embedId) continue;
      const mediaPart = slideRels[embedId];
      const mediaBytes = mediaPart ? entries[mediaPart] : undefined;
      if (mediaBytes instanceof Uint8Array) {
        const lower = mediaPart.toLowerCase();
        const mime = lower.endsWith('.png')
          ? 'image/png'
          : lower.endsWith('.svg')
            ? 'image/svg+xml'
            : lower.endsWith('.gif')
              ? 'image/gif'
              : 'image/jpeg';
        const dataUrl = `data:${mime};base64,${Buffer.from(mediaBytes).toString('base64')}`;
        elements.push({
          kind: 'image',
          x: emuToIn(off.match(/\bx="(-?\d+)"/)?.[1]),
          y: emuToIn(off.match(/\by="(-?\d+)"/)?.[1]),
          w: emuToIn(ext.match(/\bcx="(\d+)"/)?.[1]),
          h: emuToIn(ext.match(/\bcy="(\d+)"/)?.[1]),
          dataUrl,
        });
      }
    }

    // Parse speaker notes & slide comments via slide .rels
    let notes = '';
    for (const relTarget of Object.values(slideRels)) {
      if (relTarget.includes('notesSlides/notesSlide') && typeof entries[relTarget] === 'string') {
        notes = extractNotesTextFromXml(entries[relTarget] as string);
      } else if (relTarget.includes('comments/comment') && typeof entries[relTarget] === 'string') {
        allComments.push(
          ...extractCommentsFromPptxXml(entries[relTarget] as string, slideIndex, authorNamesById),
        );
      }
    }

    const combinedText = `${slideTextSnippets.join(' ')} ${notes}`.trim();
    const slideWordCount = (combinedText.match(/\S+/g) ?? []).length;
    totalWords += slideWordCount;

    // Derive slide title from the largest bold headline paragraph (skipping eyebrows, counters, and pure KPI metrics)
    const allShapeParagraphs = elements
      .filter((el): el is Extract<SlideElement, { kind: 'shape' }> => el.kind === 'shape')
      .filter((el) => el.y < 2.2)
      .flatMap((el) => el.paragraphs)
      .filter((p) => {
        const t = p.text.trim();
        return t.length > 2 && !/^\d{1,2}$/.test(t) && !/^[$+\-€£]?\d[\d.,%kKmMbB]*$/.test(t);
      });

    const sortedByHeadlineProminence = [...allShapeParagraphs].sort((a, b) => {
      const aScore = (a.fontSizePt ?? 12) + (a.bold ? 6 : 0);
      const bScore = (b.fontSizePt ?? 12) + (b.bold ? 6 : 0);
      return bScore - aScore;
    });

    const candidateTitle = sortedByHeadlineProminence[0]?.text || `Slide ${slideIndex}`;

    slides.push({
      index: slideIndex,
      partName,
      title: candidateTitle.slice(0, 90),
      backgroundColor,
      elements,
      notes,
      wordCount: slideWordCount,
      xml: slideXml,
    });
  }

  const markdownSections = slides.map(
    (s) =>
      `<!-- Slide ${s.index}: ${s.title} -->\n` +
      s.elements
        .flatMap((el) =>
          el.kind === 'shape'
            ? el.paragraphs.map((p) => (p.bullet ? `- ${p.text}` : p.text))
            : el.kind === 'table'
              ? el.rows.map((r) => `| ${r.map((c) => c.text).join(' | ')} |`)
              : el.kind === 'chart'
                ? [`[Chart: ${el.title || el.chartType} (${el.categories.join(', ')})]`]
                : [],
        )
        .join('\n') +
      (s.notes ? `\n\nNotes: ${s.notes}` : ''),
  );

  const markdownPreview = markdownSections.join('\n\n---\n\n');

  return {
    file: fileMeta,
    slideWidthIn,
    slideHeightIn,
    slideCount: slides.length,
    wordCount: totalWords,
    tableCount,
    chartCount,
    theme,
    slides,
    comments: allComments,
    plainText: markdownPreview,
    markdownPreview,
    presentationXml: presXml,
    validation,
  };
}

export async function searchPptxBuffer(
  buffer: Buffer,
  query: string,
): Promise<{ matches: Array<{ slideIndex: number; slideTitle: string; excerpt: string }> }> {
  const dummyMeta: SlideAttachment = {
    id: 'search',
    sessionId: 'search',
    filename: 'Presentation.pptx',
    title: 'Presentation',
    sizeBytes: buffer.length,
    createdAt: '',
    updatedAt: '',
    version: 1,
    summary: '',
    slideCount: 1,
    wordCount: 0,
    source: 'uploaded',
  };
  const inspection = await inspectPptxBuffer(buffer, dummyMeta);
  const needle = query.trim().toLowerCase();
  if (!needle) return { matches: [] };

  const matches: Array<{ slideIndex: number; slideTitle: string; excerpt: string }> = [];
  for (const slide of inspection.slides) {
    const texts = slide.elements
      .flatMap((el) =>
        el.kind === 'shape'
          ? el.paragraphs.map((p) => p.text)
          : el.kind === 'table'
            ? el.rows.map((r) => r.map((c) => c.text).join(' '))
            : [],
      )
      .concat(slide.notes ? [`Notes: ${slide.notes}`] : []);

    for (const line of texts) {
      if (line.toLowerCase().includes(needle)) {
        matches.push({
          slideIndex: slide.index,
          slideTitle: slide.title,
          excerpt: line.slice(0, 220),
        });
      }
    }
  }
  return { matches: matches.slice(0, 30) };
}

function buildNotesSlideXml(notesText: string): string {
  const paragraphs = notesText
    .split(/\r?\n/)
    .map(
      (line) =>
        `<a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>${escapeXml(line)}</a:t></a:r></a:p>`,
    )
    .join('');

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
    '<p:cSld><p:spTree>' +
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>' +
    '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/>' +
    `<p:txBody><a:bodyPr/><a:lstStyle/>${paragraphs || '<a:p><a:endParaRPr lang="en-US"/></a:p>'}</p:txBody></p:sp>` +
    '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Slide Number Placeholder 3"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" sz="quarter" idx="10"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:fld id="{A1B2C3D4-0001-0001-0001-000000000001}" type="slidenum"><a:rPr lang="en-US"/><a:t>1</a:t></a:fld><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>' +
    '</p:spTree></p:cSld>' +
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>' +
    '</p:notes>'
  );
}

function nextPartNumber(entries: Record<string, string | Uint8Array>, regex: RegExp): number {
  const nums = Object.keys(entries)
    .map((k) => k.match(regex)?.[1])
    .filter(Boolean)
    .map(Number)
    .filter(Number.isFinite);
  return nums.length > 0 ? Math.max(...nums) + 1 : 1;
}

function nextRelationshipId(relsXml: string): string {
  const ids = Array.from(relsXml.matchAll(/Id="rId(\d+)"/g)).map((m) => Number(m[1]));
  return `rId${ids.length > 0 ? Math.max(...ids) + 1 : 1}`;
}

function ensureContentTypeOverride(
  entries: Record<string, string | Uint8Array>,
  partPath: string,
  contentType: string,
): void {
  const ctXml =
    typeof entries['[Content_Types].xml'] === 'string'
      ? (entries['[Content_Types].xml'] as string)
      : '';
  if (!ctXml) return;
  const partName = partPath.startsWith('/') ? partPath : `/${partPath}`;
  if (ctXml.includes(`PartName="${partName}"`)) return;
  entries['[Content_Types].xml'] = ctXml.replace(
    '</Types>',
    `<Override PartName="${partName}" ContentType="${contentType}"/></Types>`,
  );
}

async function loadEntriesFromBuffer(
  buffer: Buffer,
): Promise<Record<string, string | Uint8Array>> {
  const zip = await JSZip.loadAsync(buffer);
  const entries: Record<string, string | Uint8Array> = {};
  for (const [name, fileObj] of Object.entries(zip.files)) {
    if (fileObj.dir || name.endsWith('/')) continue;
    entries[name] =
      name.endsWith('.xml') || name.endsWith('.rels')
        ? await fileObj.async('string')
        : await fileObj.async('uint8array');
  }
  return entries;
}

async function packAndValidateEntries(
  rawEntries: Record<string, string | Uint8Array>,
): Promise<Buffer> {
  const entries = await sanitizePackageEntriesAndEmbeddings(rawEntries);
  const validation = validatePptxPackageEntries(entries);
  if (!validation.valid) {
    throw new Error(`PPTX OOXML validation failed: ${validation.errors.join('; ')}`);
  }
  const cleanZip = new JSZip();
  for (const [name, content] of Object.entries(entries)) {
    cleanZip.file(name, content, { createFolders: false });
  }
  return Buffer.from(
    await cleanZip.generateAsync({
      type: 'nodebuffer',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
    }),
  );
}

function getOrderedSlideParts(entries: Record<string, string | Uint8Array>): {
  presXml: string;
  presRelsXml: string;
  orderedSlideParts: string[];
  sldIdTags: string[];
} {
  const presXml =
    typeof entries['ppt/presentation.xml'] === 'string'
      ? (entries['ppt/presentation.xml'] as string)
      : '';
  const presRelsXml =
    typeof entries['ppt/_rels/presentation.xml.rels'] === 'string'
      ? (entries['ppt/_rels/presentation.xml.rels'] as string)
      : '';
  const presRels = parseRelsMap(presRelsXml, 'ppt');
  const sldIdTags = Array.from(presXml.matchAll(/<p:sldId\b[^>]*\/>/g)).map((m) => m[0]);
  const orderedSlideParts = sldIdTags
    .map((tag) => {
      const rId = tag.match(/r:id="([^"]+)"/)?.[1] || '';
      return presRels[rId];
    })
    .filter((p): p is string => Boolean(p && typeof entries[p] === 'string'));

  return { presXml, presRelsXml, orderedSlideParts, sldIdTags };
}

export async function editPptxBuffer(
  sourceBuffer: Buffer,
  options: {
    replacements?: Array<{ find: string; replace: string; slideIndex?: number }>;
    notesUpdates?: Array<{ slideIndex: number; notes: string }>;
  },
): Promise<{
  buffer: Buffer;
  totalReplacements: number;
  updatedNotesCount: number;
  slideCount: number;
  wordCount: number;
}> {
  const entries = await loadEntriesFromBuffer(sourceBuffer);
  const { orderedSlideParts } = getOrderedSlideParts(entries);

  let totalReplacements = 0;
  for (const rep of options.replacements ?? []) {
    const targets = rep.slideIndex
      ? [orderedSlideParts[rep.slideIndex - 1]].filter(Boolean)
      : orderedSlideParts;

    for (const part of targets) {
      const xml = entries[part];
      if (typeof xml !== 'string') continue;
      const res = replaceTextInSlideXml(xml, rep.find, rep.replace);
      entries[part] = res.xml;
      totalReplacements += res.replacements;
    }
  }

  let updatedNotesCount = 0;
  for (const nu of options.notesUpdates ?? []) {
    const slidePart = orderedSlideParts[nu.slideIndex - 1];
    if (!slidePart) continue;
    const slideFilename = slidePart.split('/').pop() || 'slide1.xml';
    const relsPart = `ppt/slides/_rels/${slideFilename}.rels`;
    let relsXml =
      typeof entries[relsPart] === 'string'
        ? (entries[relsPart] as string)
        : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    const slideRels = parseRelsMap(relsXml, 'ppt/slides');
    const notesPart = Object.values(slideRels).find((t) => t.includes('notesSlides/notesSlide'));

    if (notesPart && typeof entries[notesPart] === 'string') {
      const nXml = entries[notesPart] as string;
      const paragraphsXml = nu.notes
        .split(/\r?\n/)
        .map(
          (line) =>
            `<a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>${escapeXml(line)}</a:t></a:r></a:p>`,
        )
        .join('');
      const updated = nXml.replace(
        /(<p:sp\b[\s\S]*?<p:ph\b[^>]*type="body"[\s\S]*?<p:txBody>[\s\S]*?<a:lstStyle\s*\/>|<p:sp\b[\s\S]*?<p:ph\b[^>]*type="body"[\s\S]*?<p:txBody><a:bodyPr\s*\/>)([\s\S]*?)(<\/p:txBody>)/,
        `$1${paragraphsXml || '<a:p><a:endParaRPr lang="en-US"/></a:p>'}$3`,
      );
      if (updated !== nXml) {
        entries[notesPart] = updated;
      } else {
        entries[notesPart] = buildNotesSlideXml(nu.notes);
      }
      updatedNotesCount++;
    } else {
      const nextNotesNum = nextPartNumber(entries, /^ppt\/notesSlides\/notesSlide(\d+)\.xml$/i);
      const newNotesPart = `ppt/notesSlides/notesSlide${nextNotesNum}.xml`;
      const newNotesRelsPart = `ppt/notesSlides/_rels/notesSlide${nextNotesNum}.xml.rels`;
      entries[newNotesPart] = buildNotesSlideXml(nu.notes);
      entries[newNotesRelsPart] =
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/${slideFilename}"/>` +
        '</Relationships>';

      const nextRId = nextRelationshipId(relsXml);
      relsXml = relsXml.replace(
        '</Relationships>',
        `<Relationship Id="${nextRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide${nextNotesNum}.xml"/></Relationships>`,
      );
      entries[relsPart] = relsXml;

      ensureContentTypeOverride(
        entries,
        newNotesPart,
        'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml',
      );
      updatedNotesCount++;
    }
  }

  const buffer = await packAndValidateEntries(entries);
  const inspected = await inspectPptxBuffer(buffer, {
    id: 'edit',
    sessionId: 'edit',
    filename: 'Edited.pptx',
    title: 'Edited',
    sizeBytes: buffer.length,
    createdAt: '',
    updatedAt: '',
    version: 1,
    summary: '',
    slideCount: 1,
    wordCount: 0,
    source: 'edited',
  });

  return {
    buffer,
    totalReplacements,
    updatedNotesCount,
    slideCount: inspected.slideCount,
    wordCount: inspected.wordCount,
  };
}

export async function addSlideToPptxBuffer(
  sourceBuffer: Buffer,
  slideSpec: SlideSpecInput,
  insertAfterIndex?: number,
): Promise<{
  buffer: Buffer;
  slideCount: number;
  wordCount: number;
  insertedSlideIndex: number;
}> {
  const entries = await loadEntriesFromBuffer(sourceBuffer);
  const { presXml, presRelsXml, sldIdTags } = getOrderedSlideParts(entries);

  const sldSzMatch = presXml.match(/<p:sldSz\b([^>]*)/);
  const cxRaw = sldSzMatch?.[1].match(/cx="(\d+)"/)?.[1];
  const slideWidthIn = cxRaw ? emuToIn(cxRaw) : 10;
  const isWide = slideWidthIn > 11.5;

  const themeXml =
    typeof entries['ppt/theme/theme1.xml'] === 'string'
      ? (entries['ppt/theme/theme1.xml'] as string)
      : '';
  const theme = parseThemeColors(themeXml);
  const matchedPreset = (Object.keys(THEME_PRESETS) as PptxThemePresetName[]).find(
    (k) => THEME_PRESETS[k].name.toLowerCase() === theme.name.toLowerCase(),
  );

  const clampedAfter =
    typeof insertAfterIndex === 'number' && Number.isFinite(insertAfterIndex)
      ? Math.max(0, Math.min(sldIdTags.length, Math.floor(insertAfterIndex)))
      : sldIdTags.length;

  const singleDeck = await createPptxFromSpec({
    filename: 'Inserted_Slide.pptx',
    title: slideSpec.title || 'Slide',
    layout: isWide ? 'wide' : '16x9',
    themePreset: matchedPreset,
    startSlideNumber: clampedAfter + 1,
    customPalette: matchedPreset
      ? undefined
      : {
          name: theme.name,
          primary: theme.colors.accent1,
          secondary: theme.colors.dk2,
          accent: theme.colors.accent2,
          background: theme.colors.lt1,
          surface: theme.colors.lt2,
          text: theme.colors.dk1,
          muted: theme.colors.accent6,
        },
    slides: [slideSpec],
  });

  const singleEntries = await loadEntriesFromBuffer(singleDeck.buffer);
  const newSlideXml = singleEntries['ppt/slides/slide1.xml'];
  if (typeof newSlideXml !== 'string') {
    throw new Error('Failed to build new slide OOXML part.');
  }

  const nextSlideNum = nextPartNumber(entries, /^ppt\/slides\/slide(\d+)\.xml$/i);
  const newSlideFilename = `slide${nextSlideNum}.xml`;
  const newSlidePart = `ppt/slides/${newSlideFilename}`;
  const newSlideRelsPart = `ppt/slides/_rels/${newSlideFilename}.rels`;
  entries[newSlidePart] = newSlideXml;
  ensureContentTypeOverride(
    entries,
    newSlidePart,
    'application/vnd.openxmlformats-officedocument.presentationml.slide+xml',
  );

  // Clone and renumber slide1 relationships (slideLayout, notesSlide, chart, media)
  const rawSingleRels =
    typeof singleEntries['ppt/slides/_rels/slide1.xml.rels'] === 'string'
      ? (singleEntries['ppt/slides/_rels/slide1.xml.rels'] as string)
      : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

  const rewrittenRels: string[] = [];
  const relMatches = Array.from(rawSingleRels.matchAll(/<Relationship\b([^>]*)\/?>/g));
  for (const rm of relMatches) {
    const attrs = rm[1];
    const rId = attrs.match(/\bId="([^"]*)"/)?.[1] || 'rId1';
    const type = attrs.match(/\bType="([^"]*)"/)?.[1] || '';
    const target = attrs.match(/\bTarget="([^"]*)"/)?.[1] || '';

    if (type.endsWith('/slideLayout')) {
      const existingLayout =
        Object.keys(entries).find((k) => /^ppt\/slideLayouts\/slideLayout1\.xml$/i.test(k)) ||
        Object.keys(entries).find((k) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/i.test(k));
      const layoutTarget = existingLayout
        ? `../slideLayouts/${existingLayout.split('/').pop()}`
        : target;
      rewrittenRels.push(
        `<Relationship Id="${rId}" Type="${type}" Target="${layoutTarget}"/>`,
      );
    } else if (type.endsWith('/notesSlide')) {
      const srcNotesPart = target.startsWith('../')
        ? `ppt/${target.slice(3)}`
        : `ppt/slides/${target}`;
      const srcNotesXml = singleEntries[srcNotesPart];
      if (typeof srcNotesXml === 'string') {
        const nextNotesNum = nextPartNumber(entries, /^ppt\/notesSlides\/notesSlide(\d+)\.xml$/i);
        const destNotesPart = `ppt/notesSlides/notesSlide${nextNotesNum}.xml`;
        entries[destNotesPart] = srcNotesXml;
        entries[`ppt/notesSlides/_rels/notesSlide${nextNotesNum}.xml.rels`] =
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/${newSlideFilename}"/>` +
          '</Relationships>';
        ensureContentTypeOverride(
          entries,
          destNotesPart,
          'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml',
        );
        rewrittenRels.push(
          `<Relationship Id="${rId}" Type="${type}" Target="../notesSlides/notesSlide${nextNotesNum}.xml"/>`,
        );
      }
    } else if (type.endsWith('/chart')) {
      const srcChartPart = target.startsWith('../')
        ? `ppt/${target.slice(3)}`
        : `ppt/slides/${target}`;
      const srcChartXml = singleEntries[srcChartPart];
      if (typeof srcChartXml === 'string') {
        const nextChartNum = nextPartNumber(entries, /^ppt\/charts\/chart(\d+)\.xml$/i);
        const destChartPart = `ppt/charts/chart${nextChartNum}.xml`;
        entries[destChartPart] = srcChartXml;
        ensureContentTypeOverride(
          entries,
          destChartPart,
          'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
        );
        rewrittenRels.push(
          `<Relationship Id="${rId}" Type="${type}" Target="../charts/chart${nextChartNum}.xml"/>`,
        );
      }
    } else {
      rewrittenRels.push(`<Relationship Id="${rId}" Type="${type}" Target="${target}"/>`);
    }
  }

  entries[newSlideRelsPart] =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rewrittenRels.join('')}</Relationships>`;

  const nextPresRId = nextRelationshipId(presRelsXml);
  entries['ppt/_rels/presentation.xml.rels'] = presRelsXml.replace(
    '</Relationships>',
    `<Relationship Id="${nextPresRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/${newSlideFilename}"/></Relationships>`,
  );

  const existingSldNums = sldIdTags
    .map((t) => Number(t.match(/\bid="(\d+)"/)?.[1] || 0))
    .filter(Number.isFinite);
  const nextSldNumId = Math.max(256, ...(existingSldNums.length ? existingSldNums : [255])) + 1;
  const newTag = `<p:sldId id="${nextSldNumId}" r:id="${nextPresRId}"/>`;

  const updatedTags = [...sldIdTags];
  updatedTags.splice(clampedAfter, 0, newTag);
  entries['ppt/presentation.xml'] = presXml.replace(
    /<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/,
    `<p:sldIdLst>${updatedTags.join('')}</p:sldIdLst>`,
  );

  const buffer = await packAndValidateEntries(entries);
  const inspected = await inspectPptxBuffer(buffer, {
    id: 'add',
    sessionId: 'add',
    filename: 'Updated.pptx',
    title: 'Updated',
    sizeBytes: buffer.length,
    createdAt: '',
    updatedAt: '',
    version: 1,
    summary: '',
    slideCount: updatedTags.length,
    wordCount: 0,
    source: 'edited',
  });

  return {
    buffer,
    slideCount: inspected.slideCount,
    wordCount: inspected.wordCount,
    insertedSlideIndex: clampedAfter + 1,
  };
}

export async function duplicateSlideInPptxBuffer(
  sourceBuffer: Buffer,
  slideIndex: number,
): Promise<{
  buffer: Buffer;
  slideCount: number;
  wordCount: number;
  duplicatedSlideIndex: number;
}> {
  const entries = await loadEntriesFromBuffer(sourceBuffer);
  const { presXml, presRelsXml, orderedSlideParts, sldIdTags } = getOrderedSlideParts(entries);

  if (slideIndex < 1 || slideIndex > orderedSlideParts.length) {
    throw new Error(`Slide index ${slideIndex} is out of bounds (1-${orderedSlideParts.length}).`);
  }

  const srcSlidePart = orderedSlideParts[slideIndex - 1];
  const srcSlideXml = entries[srcSlidePart];
  if (typeof srcSlideXml !== 'string') {
    throw new Error(`Source slide ${slideIndex} XML missing.`);
  }

  const nextSlideNum = nextPartNumber(entries, /^ppt\/slides\/slide(\d+)\.xml$/i);
  const newSlideFilename = `slide${nextSlideNum}.xml`;
  const newSlidePart = `ppt/slides/${newSlideFilename}`;
  const newSlideRelsPart = `ppt/slides/_rels/${newSlideFilename}.rels`;
  entries[newSlidePart] = srcSlideXml;
  ensureContentTypeOverride(
    entries,
    newSlidePart,
    'application/vnd.openxmlformats-officedocument.presentationml.slide+xml',
  );

  const srcSlideFilename = srcSlidePart.split('/').pop() || 'slide1.xml';
  const srcRelsPart = `ppt/slides/_rels/${srcSlideFilename}.rels`;
  const srcRelsXml =
    typeof entries[srcRelsPart] === 'string'
      ? (entries[srcRelsPart] as string)
      : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

  const rewrittenRels: string[] = [];
  for (const rm of Array.from(srcRelsXml.matchAll(/<Relationship\b([^>]*)\/?>/g))) {
    const attrs = rm[1];
    const rId = attrs.match(/\bId="([^"]*)"/)?.[1] || 'rId1';
    const type = attrs.match(/\bType="([^"]*)"/)?.[1] || '';
    const target = attrs.match(/\bTarget="([^"]*)"/)?.[1] || '';

    if (type.endsWith('/comments')) {
      continue;
    }
    if (type.endsWith('/notesSlide')) {
      const srcNotesPart = target.startsWith('../')
        ? `ppt/${target.slice(3)}`
        : `ppt/slides/${target}`;
      const srcNotesXml = entries[srcNotesPart];
      if (typeof srcNotesXml === 'string') {
        const nextNotesNum = nextPartNumber(entries, /^ppt\/notesSlides\/notesSlide(\d+)\.xml$/i);
        const destNotesPart = `ppt/notesSlides/notesSlide${nextNotesNum}.xml`;
        entries[destNotesPart] = srcNotesXml;
        entries[`ppt/notesSlides/_rels/notesSlide${nextNotesNum}.xml.rels`] =
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/${newSlideFilename}"/>` +
          '</Relationships>';
        ensureContentTypeOverride(
          entries,
          destNotesPart,
          'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml',
        );
        rewrittenRels.push(
          `<Relationship Id="${rId}" Type="${type}" Target="../notesSlides/notesSlide${nextNotesNum}.xml"/>`,
        );
      }
      continue;
    }
    if (type.endsWith('/chart')) {
      const srcChartPart = target.startsWith('../')
        ? `ppt/${target.slice(3)}`
        : `ppt/slides/${target}`;
      const srcChartXml = entries[srcChartPart];
      if (typeof srcChartXml === 'string') {
        const nextChartNum = nextPartNumber(entries, /^ppt\/charts\/chart(\d+)\.xml$/i);
        const destChartPart = `ppt/charts/chart${nextChartNum}.xml`;
        entries[destChartPart] = srcChartXml;
        ensureContentTypeOverride(
          entries,
          destChartPart,
          'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
        );
        rewrittenRels.push(
          `<Relationship Id="${rId}" Type="${type}" Target="../charts/chart${nextChartNum}.xml"/>`,
        );
      }
      continue;
    }

    rewrittenRels.push(`<Relationship Id="${rId}" Type="${type}" Target="${target}"/>`);
  }

  entries[newSlideRelsPart] =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rewrittenRels.join('')}</Relationships>`;

  const nextPresRId = nextRelationshipId(presRelsXml);
  entries['ppt/_rels/presentation.xml.rels'] = presRelsXml.replace(
    '</Relationships>',
    `<Relationship Id="${nextPresRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/${newSlideFilename}"/></Relationships>`,
  );

  const existingSldNums = sldIdTags
    .map((t) => Number(t.match(/\bid="(\d+)"/)?.[1] || 0))
    .filter(Number.isFinite);
  const nextSldNumId = Math.max(256, ...(existingSldNums.length ? existingSldNums : [255])) + 1;
  const newTag = `<p:sldId id="${nextSldNumId}" r:id="${nextPresRId}"/>`;

  const updatedTags = [...sldIdTags];
  updatedTags.splice(slideIndex, 0, newTag);
  entries['ppt/presentation.xml'] = presXml.replace(
    /<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/,
    `<p:sldIdLst>${updatedTags.join('')}</p:sldIdLst>`,
  );

  const buffer = await packAndValidateEntries(entries);
  const inspected = await inspectPptxBuffer(buffer, {
    id: 'dup',
    sessionId: 'dup',
    filename: 'Updated.pptx',
    title: 'Updated',
    sizeBytes: buffer.length,
    createdAt: '',
    updatedAt: '',
    version: 1,
    summary: '',
    slideCount: updatedTags.length,
    wordCount: 0,
    source: 'edited',
  });

  return {
    buffer,
    slideCount: inspected.slideCount,
    wordCount: inspected.wordCount,
    duplicatedSlideIndex: slideIndex + 1,
  };
}

export async function reorderSlidesInPptxBuffer(
  sourceBuffer: Buffer,
  fromIndex: number,
  toIndex: number,
): Promise<{
  buffer: Buffer;
  slideCount: number;
  wordCount: number;
}> {
  const entries = await loadEntriesFromBuffer(sourceBuffer);
  const { presXml, sldIdTags } = getOrderedSlideParts(entries);

  if (fromIndex < 1 || fromIndex > sldIdTags.length || toIndex < 1 || toIndex > sldIdTags.length) {
    throw new Error(`Slide reorder indices (${fromIndex} -> ${toIndex}) out of bounds (1-${sldIdTags.length}).`);
  }

  const reordered = [...sldIdTags];
  const [moved] = reordered.splice(fromIndex - 1, 1);
  reordered.splice(toIndex - 1, 0, moved);

  entries['ppt/presentation.xml'] = presXml.replace(
    /<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/,
    `<p:sldIdLst>${reordered.join('')}</p:sldIdLst>`,
  );

  const buffer = await packAndValidateEntries(entries);
  const inspected = await inspectPptxBuffer(buffer, {
    id: 'reorder',
    sessionId: 'reorder',
    filename: 'Reordered.pptx',
    title: 'Reordered',
    sizeBytes: buffer.length,
    createdAt: '',
    updatedAt: '',
    version: 1,
    summary: '',
    slideCount: reordered.length,
    wordCount: 0,
    source: 'edited',
  });

  return {
    buffer,
    slideCount: inspected.slideCount,
    wordCount: inspected.wordCount,
  };
}

export async function applyThemePresetToPptxBuffer(
  sourceBuffer: Buffer,
  themePreset: PptxThemePresetName,
): Promise<{
  buffer: Buffer;
  slideCount: number;
  wordCount: number;
  themeName: string;
}> {
  const nextPalette = THEME_PRESETS[themePreset];
  if (!nextPalette) {
    throw new Error(`Unknown PowerPoint theme preset: ${themePreset}`);
  }

  const entries = await loadEntriesFromBuffer(sourceBuffer);
  const themeXml =
    typeof entries['ppt/theme/theme1.xml'] === 'string'
      ? (entries['ppt/theme/theme1.xml'] as string)
      : '';

  if (!themeXml) {
    throw new Error('Presentation is missing ppt/theme/theme1.xml.');
  }

  const oldTheme = parseThemeColors(themeXml);
  const oldPreset = (Object.keys(THEME_PRESETS) as PptxThemePresetName[])
    .map((k) => THEME_PRESETS[k])
    .find((p) => p.name.toLowerCase() === oldTheme.name.toLowerCase());

  const colorMap = new Map<string, string>();
  const registerSwap = (fromHex: string | undefined, toHex: string) => {
    if (!fromHex) return;
    const cleanFrom = fromHex.toUpperCase();
    const cleanTo = toHex.toUpperCase();
    if (cleanFrom !== 'FFFFFF' && cleanFrom !== '000000' && cleanFrom !== cleanTo) {
      colorMap.set(cleanFrom, cleanTo);
    }
  };

  registerSwap(oldTheme.colors.accent1, nextPalette.primary);
  registerSwap(oldTheme.colors.accent2, nextPalette.accent);
  registerSwap(oldTheme.colors.dk2, nextPalette.secondary);
  registerSwap(oldTheme.colors.lt2, nextPalette.surface);
  registerSwap(oldTheme.colors.dk1, nextPalette.text);
  registerSwap(oldTheme.colors.accent6, nextPalette.muted);

  if (oldPreset) {
    registerSwap(oldPreset.primary, nextPalette.primary);
    registerSwap(oldPreset.secondary, nextPalette.secondary);
    registerSwap(oldPreset.accent, nextPalette.accent);
    registerSwap(oldPreset.darkBg, nextPalette.darkBg);
    registerSwap(oldPreset.surface, nextPalette.surface);
    registerSwap(oldPreset.border, nextPalette.border);
    registerSwap(oldPreset.text, nextPalette.text);
    registerSwap(oldPreset.muted, nextPalette.muted);
  }

  entries['ppt/theme/theme1.xml'] = applyThemeToThemeXml(themeXml, toThemeInput(nextPalette));

  if (colorMap.size > 0) {
    for (const [name, content] of Object.entries(entries)) {
      if (
        typeof content === 'string' &&
        (/^ppt\/slides\/slide\d+\.xml$/i.test(name) || /^ppt\/charts\/chart\d+\.xml$/i.test(name))
      ) {
        entries[name] = content.replace(
          /<a:srgbClr\s+val="([0-9A-Fa-f]{6})"/g,
          (full, hex: string) => {
            const replacement = colorMap.get(hex.toUpperCase());
            return replacement ? `<a:srgbClr val="${replacement}"` : full;
          },
        );
      }
    }
  }

  const buffer = await packAndValidateEntries(entries);
  const inspected = await inspectPptxBuffer(buffer, {
    id: 'theme',
    sessionId: 'theme',
    filename: 'Themed.pptx',
    title: 'Themed',
    sizeBytes: buffer.length,
    createdAt: '',
    updatedAt: '',
    version: 1,
    summary: '',
    slideCount: 1,
    wordCount: 0,
    source: 'edited',
  });

  return {
    buffer,
    slideCount: inspected.slideCount,
    wordCount: inspected.wordCount,
    themeName: nextPalette.name,
  };
}

export async function addCommentToPptxBuffer(
  sourceBuffer: Buffer,
  slideIndex: number,
  commentText: string,
  author = 'Vod Slide',
): Promise<{ buffer: Buffer; commentId: string }> {
  const entries = await loadEntriesFromBuffer(sourceBuffer);
  const { orderedSlideParts } = getOrderedSlideParts(entries);

  const clampedIdx = Math.max(1, Math.min(orderedSlideParts.length, slideIndex || 1));
  const slidePart = orderedSlideParts[clampedIdx - 1];
  if (!slidePart) {
    throw new Error(`Slide ${slideIndex} not found in presentation.`);
  }

  if (typeof entries['ppt/commentAuthors.xml'] !== 'string') {
    entries['ppt/commentAuthors.xml'] =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<p:cmAuthorLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
      `<p:cmAuthor id="0" name="${escapeXml(author)}" initials="VS" lastIdx="1" clrIdx="0"/>` +
      '</p:cmAuthorLst>';
  }

  const slideFilename = slidePart.split('/').pop() || 'slide1.xml';
  const relsPath = `ppt/slides/_rels/${slideFilename}.rels`;
  let relsXml =
    typeof entries[relsPath] === 'string'
      ? (entries[relsPath] as string)
      : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

  const slideRels = parseRelsMap(relsXml, 'ppt/slides');
  let commentPart = Object.values(slideRels).find((t) => t.includes('comments/comment'));

  if (!commentPart) {
    const nextNum = nextPartNumber(entries, /^ppt\/comments\/comment(\d+)\.xml$/i);
    commentPart = `ppt/comments/comment${nextNum}.xml`;
    const nextRId = nextRelationshipId(relsXml);
    const commentRelTag = `<Relationship Id="${nextRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments/comment${nextNum}.xml"/>`;
    relsXml = relsXml.replace('</Relationships>', `${commentRelTag}</Relationships>`);
    entries[relsPath] = relsXml;

    entries[commentPart] =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<p:cmLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"></p:cmLst>';
  }

  let cmXml = entries[commentPart] as string;
  const existingIdx = Array.from(cmXml.matchAll(/idx="(\d+)"/g)).map((m) => Number(m[1]));
  const nextIdx = existingIdx.length > 0 ? Math.max(...existingIdx) + 1 : 1;
  const nowIso = new Date().toISOString().replace(/\.\d{3}Z$/, '.000');

  const cmNode =
    `<p:cm authorId="0" dt="${nowIso}" idx="${nextIdx}">` +
    `<p:pos x="1200000" y="900000"/>` +
    `<p:text>${escapeXml(commentText)}</p:text>` +
    `</p:cm>`;
  cmXml = cmXml.replace('</p:cmLst>', `${cmNode}</p:cmLst>`);
  entries[commentPart] = cmXml;

  ensureContentTypeOverride(
    entries,
    'ppt/commentAuthors.xml',
    'application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml',
  );
  ensureContentTypeOverride(
    entries,
    commentPart,
    'application/vnd.openxmlformats-officedocument.presentationml.comments+xml',
  );

  if (
    typeof entries['ppt/_rels/presentation.xml.rels'] === 'string' &&
    !entries['ppt/_rels/presentation.xml.rels'].includes('commentAuthors.xml')
  ) {
    const pRels = entries['ppt/_rels/presentation.xml.rels'] as string;
    const nextPRId = nextRelationshipId(pRels);
    entries['ppt/_rels/presentation.xml.rels'] = pRels.replace(
      '</Relationships>',
      `<Relationship Id="${nextPRId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors" Target="commentAuthors.xml"/></Relationships>`,
    );
  }

  const buffer = await packAndValidateEntries(entries);
  return { buffer, commentId: `${clampedIdx}-${nextIdx}` };
}

export async function deleteSlideFromPptxBuffer(
  sourceBuffer: Buffer,
  slideIndex: number,
): Promise<{ buffer: Buffer; slideCount: number; wordCount: number }> {
  const entries = await loadEntriesFromBuffer(sourceBuffer);
  const { presXml, sldIdTags } = getOrderedSlideParts(entries);

  if (sldIdTags.length <= 1) {
    throw new Error('Cannot delete the only slide in a presentation.');
  }
  if (slideIndex < 1 || slideIndex > sldIdTags.length) {
    throw new Error(`Slide index ${slideIndex} is out of bounds (1-${sldIdTags.length}).`);
  }

  const targetTag = sldIdTags[slideIndex - 1];
  entries['ppt/presentation.xml'] = presXml.replace(targetTag, '');

  const buffer = await packAndValidateEntries(entries);
  const inspected = await inspectPptxBuffer(buffer, {
    id: 'del',
    sessionId: 'del',
    filename: 'Updated.pptx',
    title: 'Updated',
    sizeBytes: buffer.length,
    createdAt: '',
    updatedAt: '',
    version: 1,
    summary: '',
    slideCount: 1,
    wordCount: 0,
    source: 'edited',
  });

  return {
    buffer,
    slideCount: inspected.slideCount,
    wordCount: inspected.wordCount,
  };
}
