import path from 'node:path';

export interface ParsedPptxComment {
  id: string;
  slideIndex: number;
  author: string;
  date: string;
  text: string;
}

export interface PptxThemeInput {
  name: string;
  colors: {
    dk1: string;
    lt1: string;
    dk2: string;
    lt2: string;
    accent1: string;
    accent2: string;
    accent3: string;
    accent4: string;
    accent5: string;
    accent6: string;
    hlink: string;
    folHlink: string;
  };
}

const THEME_COLOR_SLOTS = [
  'dk1',
  'lt1',
  'dk2',
  'lt2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
] as const;

const VALID_PRST_DASHES = new Set([
  'solid',
  'dot',
  'dash',
  'lgDash',
  'dashDot',
  'lgDashDot',
  'lgDashDotDot',
  'sysDash',
  'sysDot',
  'sysDashDot',
  'sysDashDotDot',
]);

export function sanitizePptxFilename(input: string, fallback = 'Presentation.pptx'): string {
  const base = path.basename(input || '').replace(/[\x00-\x1f<>:"/\\|?*]+/g, '_').trim();
  if (!base || /^\.+$/.test(base)) {
    return fallback;
  }
  const normalized = base.replace(/\s+/g, '_');
  if (normalized.toLowerCase().endsWith('.pptx') || normalized.toLowerCase().endsWith('.potx')) {
    return normalized;
  }
  return `${normalized}.pptx`;
}

export function formatBytes(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes <= 0) return '0 B';
  if (bytes < 1024) return `${bytes} B`;
  const kb = bytes / 1024;
  if (kb < 1024) return `${kb.toFixed(2)} KB`;
  const mb = kb / 1024;
  return `${mb.toFixed(2)} MB`;
}

export function escapeXml(text: string): string {
  return text
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

export function unescapeXml(text: string): string {
  return text
    .replace(/&apos;/g, "'")
    .replace(/&quot;/g, '"')
    .replace(/&gt;/g, '>')
    .replace(/&lt;/g, '<')
    .replace(/&amp;/g, '&');
}

export function isValidEntityId(id: string): boolean {
  return /^[a-zA-Z0-9_-]{2,80}$/.test(id);
}

/**
 * Normalizes any CSS/hex color into a strict 6-digit uppercase hex string without '#'
 * as required by pptxgenjs & skills/pptx/SKILL.md (never '#', never 8-digit RGBA).
 */
export function normalizeHexColor(input: string | undefined, fallback = '1E293B'): string {
  if (!input) return fallback;
  const cleaned = input.trim().replace(/^#/, '');
  if (/^[0-9A-Fa-f]{6}$/.test(cleaned)) {
    return cleaned.toUpperCase();
  }
  if (/^[0-9A-Fa-f]{8}$/.test(cleaned)) {
    return cleaned.slice(0, 6).toUpperCase();
  }
  if (/^[0-9A-Fa-f]{3}$/.test(cleaned)) {
    return cleaned
      .split('')
      .map((c) => c + c)
      .join('')
      .toUpperCase();
  }
  return fallback;
}

/**
 * Writes a custom theme name and 12-slot color scheme into ppt/theme/theme1.xml,
 * mirroring skills/pptx/scripts/apply_theme.js.
 */
export function applyThemeToThemeXml(themeXml: string, theme: PptxThemeInput): string {
  const safeName = escapeXml(theme.name || 'VodSlideTheme');
  for (const slot of THEME_COLOR_SLOTS) {
    const val = theme.colors[slot];
    if (!/^[0-9A-Fa-f]{6}$/.test(val)) {
      throw new Error(`Invalid theme color for ${slot}: "${val}". Must be 6 hex digits without '#'.`);
    }
  }

  const schemeXml =
    `<a:clrScheme name="${safeName}">` +
    THEME_COLOR_SLOTS.map(
      (slot) => `<a:${slot}><a:srgbClr val="${theme.colors[slot].toUpperCase()}"/></a:${slot}>`,
    ).join('') +
    '</a:clrScheme>';

  const updated = themeXml
    .replace(/<a:clrScheme\b[\s\S]*?<\/a:clrScheme>/, () => schemeXml)
    .replace(/(<a:(?:theme|fontScheme)\b[^>]*?\bname=")[^"]*"/g, (_m, head: string) => `${head}${safeName}"`);

  if (!updated.includes(schemeXml)) {
    throw new Error('ppt/theme/theme1.xml is missing <a:clrScheme> element.');
  }
  return updated;
}

/**
 * Replaces text cleanly inside DrawingML <a:t> elements while preserving xml:space="preserve"
 * when leading or trailing whitespace is present (per skills/pptx/SKILL.md).
 */
export function replaceTextInSlideXml(
  slideXml: string,
  findText: string,
  replaceText: string,
): { xml: string; replacements: number } {
  if (!findText) {
    return { xml: slideXml, replacements: 0 };
  }

  const escapedFind = escapeXml(findText);
  const escapedReplace = escapeXml(replaceText);
  let replacements = 0;

  const updated = slideXml.replace(
    /<a:t(\s+[^>]*)?>([\s\S]*?)<\/a:t>/g,
    (full, _attrs = '', rawText: string) => {
      if (!rawText.includes(escapedFind)) {
        return full;
      }
      const parts = rawText.split(escapedFind);
      replacements += parts.length - 1;
      const nextText = parts.join(escapedReplace);
      const needsPreserve = /^\s|\s$/.test(nextText);
      return `<a:t${needsPreserve ? ' xml:space="preserve"' : ''}>${nextText}</a:t>`;
    },
  );

  return { xml: updated, replacements };
}

export function extractNotesTextFromXml(notesXml: string): string {
  if (!notesXml) return '';
  // Skip the slide-number placeholder shape (<p:ph type="sldNum"/>) and collect body notes paragraphs
  const shapes = Array.from(notesXml.matchAll(/<p:sp\b[\s\S]*?<\/p:sp>/g)).map((m) => m[0]);
  const lines: string[] = [];

  for (const sp of shapes) {
    if (/type="sldNum"|type="sldImg"/.test(sp)) {
      continue;
    }
    const paragraphs = Array.from(sp.matchAll(/<a:p\b[\s\S]*?<\/a:p>/g)).map((m) => m[0]);
    for (const p of paragraphs) {
      const text = Array.from(p.matchAll(/<a:t\b[^>]*>([\s\S]*?)<\/a:t>/g))
        .map((t) => unescapeXml(t[1]))
        .join('')
        .trim();
      if (text) {
        lines.push(text);
      }
    }
  }
  return lines.join('\n').trim();
}

export function extractCommentsFromPptxXml(
  commentsXml: string,
  slideIndex: number,
  authorNamesById: Record<string, string> = {},
): ParsedPptxComment[] {
  if (!commentsXml) return [];
  const results: ParsedPptxComment[] = [];
  const cmRegex = /<p:cm\b([^>]*)>([\s\S]*?)<\/p:cm>/g;
  let m: RegExpExecArray | null;
  while ((m = cmRegex.exec(commentsXml)) !== null) {
    const attrs = m[1];
    const body = m[2];
    const idx = attrs.match(/idx="([^"]*)"/)?.[1] ?? String(results.length + 1);
    const authorId = attrs.match(/authorId="([^"]*)"/)?.[1] ?? '0';
    const dt = attrs.match(/dt="([^"]*)"/)?.[1] ?? '';
    const textMatch = body.match(/<p:text>([\s\S]*?)<\/p:text>/);
    const text = unescapeXml(textMatch?.[1] ?? '').trim();
    if (text) {
      results.push({
        id: `${slideIndex}-${idx}`,
        slideIndex,
        author: authorNamesById[authorId] || 'Vod Slide',
        date: dt,
        text,
      });
    }
  }
  return results;
}

function toRelativeOpcTarget(relsFilePath: string, target: string): string {
  if (!target.startsWith('/')) {
    return target;
  }
  const relsDir = path.posix.dirname(relsFilePath);
  const sourceDir = relsDir === '_rels' ? '' : relsDir.replace(/\/_rels$/, '');
  const cleanTarget = target.replace(/^\/+/, '');
  const rel = path.posix.relative(sourceDir || '.', cleanTarget);
  return rel || cleanTarget;
}

/**
 * Normalizes embedded chart XLSX XML entries generated by pptxgenjs so Excel and
 * LibreOffice Calc open them without schema or table-reference errors.
 */
export function sanitizeEmbeddedXlsxEntries(
  rawEntries: Record<string, string | Uint8Array>,
): Record<string, string | Uint8Array> {
  const entries: Record<string, string | Uint8Array> = {};
  for (const [name, content] of Object.entries(rawEntries)) {
    if (!name.endsWith('/')) {
      entries[name] = content;
    }
  }

  for (const [name, content] of Object.entries(entries)) {
    if (typeof content !== 'string') continue;

    // Fix pptxgenjs bug: xl/tables/table1.xml emits ref="A1:C4'" with a trailing apostrophe
    if (/^xl\/tables\/table\d+\.xml$/i.test(name)) {
      entries[name] = content.replace(
        /\bref="([A-Za-z]+\d+:[A-Za-z]+\d+)'+"/g,
        'ref="$1"',
      );
      continue;
    }

    // Fix xl/styles.xml: remove reserved built-in numFmtId (< 164) redefinitions & ensure cellXfs
    if (name === 'xl/styles.xml') {
      let stylesXml = content.replace(/<numFmts\b[^>]*>([\s\S]*?)<\/numFmts>/g, (_full, inner: string) => {
        const customFmts = Array.from(inner.matchAll(/<numFmt\b[^>]*>/g))
          .map((m) => m[0])
          .filter((tag) => {
            const idMatch = tag.match(/numFmtId="(\d+)"/);
            return idMatch ? Number(idMatch[1]) >= 164 : false;
          });
        if (customFmts.length === 0) {
          return '';
        }
        return `<numFmts count="${customFmts.length}">${customFmts.join('')}</numFmts>`;
      });

      if (!stylesXml.includes('<cellStyleXfs')) {
        if (stylesXml.includes('</borders>')) {
          stylesXml = stylesXml.replace(
            '</borders>',
            '</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>',
          );
        } else if (/<borders\b[^>]*\/>/.test(stylesXml)) {
          stylesXml = stylesXml.replace(
            /<borders\b[^>]*\/>/,
            (m) => `${m}<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>`,
          );
        }
      }
      if (!stylesXml.includes('<cellXfs')) {
        if (stylesXml.includes('</cellStyleXfs>')) {
          stylesXml = stylesXml.replace(
            '</cellStyleXfs>',
            '</cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>',
          );
        } else if (stylesXml.includes('</borders>')) {
          stylesXml = stylesXml.replace(
            '</borders>',
            '</borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>',
          );
        }
      }
      entries[name] = stylesXml;
      continue;
    }
  }

  // Ensure worksheets with table relationships reference their <tableParts> cleanly
  for (const [relsName, relsContent] of Object.entries(entries)) {
    const match = relsName.match(/^xl\/worksheets\/_rels\/(sheet\d+\.xml)\.rels$/i);
    if (!match || typeof relsContent !== 'string') continue;
    const sheetPath = `xl/worksheets/${match[1]}`;
    const sheetXml = entries[sheetPath];
    if (typeof sheetXml !== 'string' || sheetXml.includes('<tableParts')) continue;

    const tableRelIds = Array.from(
      relsContent.matchAll(
        /<Relationship\b[^>]*\bId="([^"]+)"[^>]*Type="[^"]*\/table"[^>]*>/gi,
      ),
    ).map((m) => m[1]);

    if (tableRelIds.length > 0 && sheetXml.includes('</worksheet>')) {
      const partsXml =
        `<tableParts count="${tableRelIds.length}">` +
        tableRelIds.map((rId) => `<tablePart r:id="${rId}"/>`).join('') +
        '</tableParts>';
      entries[sheetPath] = sheetXml.replace('</worksheet>', `${partsXml}</worksheet>`);
    }
  }

  return entries;
}

/**
 * Normalizes PPTX XML entries for strict LibreOffice / PowerPoint compatibility:
 * - Strips directory entries
 * - Fixes chart <c:crossesAt> typo and removes orphan <c:axId> references
 * - Converts absolute /ppt/... relationship targets into relative OPC URIs
 * - Strips phantom [Content_Types].xml <Override> entries pointing to missing parts
 */
export function sanitizePptxXmlEntries(
  rawEntries: Record<string, string | Uint8Array>,
): Record<string, string | Uint8Array> {
  const entries: Record<string, string | Uint8Array> = {};
  for (const [name, content] of Object.entries(rawEntries)) {
    if (!name.endsWith('/')) {
      entries[name] = content;
    }
  }

  for (const [name, content] of Object.entries(entries)) {
    if (typeof content !== 'string') continue;

    if (/^ppt\/charts\/chart\d+\.xml$/i.test(name)) {
      let chartXml = content.replaceAll('<c:crossesAt val="autoZero"/>', '<c:crosses val="autoZero"/>');
      // Collect valid axis IDs declared directly in plotArea axes (<c:catAx>, <c:valAx>, <c:dateAx>, <c:serAx>)
      const declaredAxisIds = new Set<string>();
      for (const axMatch of chartXml.matchAll(
        /<c:(?:catAx|valAx|dateAx|serAx)\b[\s\S]*?<c:axId\s+val="([^"]+)"\s*\/>/g,
      )) {
        declaredAxisIds.add(axMatch[1]);
      }
      if (declaredAxisIds.size > 0) {
        chartXml = chartXml.replace(
          /(<c:(?:barChart|lineChart|areaChart|scatterChart|radarChart)\b[\s\S]*?<\/c:(?:barChart|lineChart|areaChart|scatterChart|radarChart)>)/g,
          (chartBlock: string) =>
            chartBlock.replace(/<c:axId\s+val="([^"]+)"\s*\/>/g, (tag, axId: string) =>
              declaredAxisIds.has(axId) ? tag : '',
            ),
        );
      }
      entries[name] = chartXml;
      continue;
    }

    if (/^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/i.test(name)) {
      entries[name] = content.replace(
        /\bTarget="(\/[^"]+)"/g,
        (_full, absTarget: string) => `Target="${toRelativeOpcTarget(name, absTarget)}"`,
      );
      continue;
    }
  }

  const ctXml = entries['[Content_Types].xml'];
  if (typeof ctXml === 'string') {
    let cleanedCt = ctXml.replace(/<Override\b[^>]*\bPartName="([^"]+)"[^>]*\/>/g, (tag, partName: string) => {
      const cleanPath = partName.replace(/^\/+/, '');
      return cleanPath in entries ? tag : '';
    });

    const hasEmbeddedXlsx = Object.keys(entries).some((n) => n.toLowerCase().endsWith('.xlsx'));
    if (hasEmbeddedXlsx && !/Extension="xlsx"/i.test(cleanedCt)) {
      cleanedCt = cleanedCt.replace(
        '</Types>',
        '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/></Types>',
      );
    }
    entries['[Content_Types].xml'] = cleanedCt;
  }

  return entries;
}

export function validatePptxPackageEntries(
  entries: Record<string, string | Uint8Array>,
): { valid: boolean; errors: string[] } {
  const errors: string[] = [];
  const names = Object.keys(entries);

  for (const name of names) {
    if (name.endsWith('/')) {
      errors.push(`ZIP archive contains directory entry "${name}" which violates cloud PPTX compatibility.`);
    }
  }

  const requiredParts = ['[Content_Types].xml', '_rels/.rels', 'ppt/presentation.xml'];
  for (const req of requiredParts) {
    if (!(req in entries)) {
      errors.push(`Missing required PPTX part: ${req}`);
    }
  }

  const ctXml = entries['[Content_Types].xml'];
  if (typeof ctXml === 'string') {
    for (const ov of ctXml.matchAll(/<Override\b[^>]*\bPartName="([^"]+)"/g)) {
      const partPath = ov[1].replace(/^\/+/, '');
      if (!(partPath in entries)) {
        errors.push(`[Content_Types].xml references missing part "${ov[1]}".`);
      }
    }
  }

  const presXml = entries['ppt/presentation.xml'];
  if (typeof presXml === 'string') {
    if (!presXml.includes('<p:presentation') || !presXml.includes('<p:sldIdLst')) {
      errors.push('ppt/presentation.xml is missing <p:presentation> or <p:sldIdLst>.');
    }
  }

  const slideFiles = names.filter((n) => /^ppt\/slides\/slide\d+\.xml$/i.test(n));
  if (slideFiles.length === 0) {
    errors.push('Presentation contains zero slide XML parts.');
  }

  for (const name of names) {
    if (!name.endsWith('.xml') && !name.endsWith('.rels')) continue;
    const xml = entries[name];
    if (typeof xml !== 'string') continue;

    if (/^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/i.test(name)) {
      const absTarget = xml.match(/\bTarget="(\/[^"]+)"/);
      if (absTarget) {
        errors.push(`${name} contains non-relative Target="${absTarget[1]}".`);
      }
      continue;
    }

    if (!name.endsWith('.xml')) continue;

    const badColor = xml.match(/<a:srgbClr\s+val="((?![0-9A-Fa-f]{6}")[^"]*)"/);
    if (badColor) {
      errors.push(`${name} contains invalid <a:srgbClr val="${badColor[1]}"> (must be 6 hex digits).`);
    }

    const dashMatches = Array.from(xml.matchAll(/<a:prstDash\s+val="([^"]*)"/g));
    for (const dm of dashMatches) {
      if (!VALID_PRST_DASHES.has(dm[1].trim())) {
        errors.push(`${name} contains invalid <a:prstDash val="${dm[1]}">.`);
      }
    }

    if (/^ppt\/slides\/slide\d+\.xml$/i.test(name)) {
      const openSld = (xml.match(/<p:sld\b/g) ?? []).length;
      const closeSld = (xml.match(/<\/p:sld>/g) ?? []).length;
      if (openSld !== closeSld || openSld === 0) {
        errors.push(`Invalid or unbalanced <p:sld> root in ${name}.`);
      }
    }
  }

  return { valid: errors.length === 0, errors };
}
