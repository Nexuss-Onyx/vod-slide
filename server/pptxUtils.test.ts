import test from 'node:test';
import assert from 'node:assert/strict';
import {
  applyThemeToThemeXml,
  extractCommentsFromPptxXml,
  extractNotesTextFromXml,
  formatBytes,
  normalizeHexColor,
  replaceTextInSlideXml,
  sanitizeEmbeddedXlsxEntries,
  sanitizePptxFilename,
  sanitizePptxXmlEntries,
  validatePptxPackageEntries,
} from './pptxUtils';

test('sanitizePptxFilename normalizes spaces, strips traversal, and ensures .pptx extension', () => {
  assert.equal(sanitizePptxFilename('../my deck 2026'), 'my_deck_2026.pptx');
  assert.equal(sanitizePptxFilename('Board_Deck.pptx'), 'Board_Deck.pptx');
  assert.equal(sanitizePptxFilename('Template.potx'), 'Template.potx');
  assert.equal(sanitizePptxFilename('...'), 'Presentation.pptx');
});

test('normalizeHexColor strips # and alpha channels strictly to 6 hex chars', () => {
  assert.equal(normalizeHexColor('#ea580c'), 'EA580C');
  assert.equal(normalizeHexColor('1e2761ff'), '1E2761');
  assert.equal(normalizeHexColor('#abc'), 'AABBCC');
  assert.equal(normalizeHexColor('invalid', 'FFFFFF'), 'FFFFFF');
});

test('formatBytes formats bytes, kilobytes, and megabytes cleanly', () => {
  assert.equal(formatBytes(512), '512 B');
  assert.equal(formatBytes(2048), '2.00 KB');
  assert.equal(formatBytes(2 * 1024 * 1024), '2.00 MB');
});

test('applyThemeToThemeXml updates theme name and 12 color slots', () => {
  const sampleTheme =
    '<a:theme name="Office Theme"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:srgbClr val="000000"/></a:dk1></a:clrScheme><a:fontScheme name="Office"></a:fontScheme></a:themeElements></a:theme>';
  const updated = applyThemeToThemeXml(sampleTheme, {
    name: 'Solar & Amber',
    colors: {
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
      hlink: 'EA580C',
      folHlink: '9A3412',
    },
  });
  assert.ok(updated.includes('name="Solar &amp; Amber"'));
  assert.ok(updated.includes('<a:accent1><a:srgbClr val="EA580C"/></a:accent1>'));
});

test('replaceTextInSlideXml replaces text and preserves leading/trailing whitespace', () => {
  const xml = '<p:txBody><a:p><a:r><a:t>Q3 Target: $400k</a:t></a:r></a:p></p:txBody>';
  const res = replaceTextInSlideXml(xml, 'Q3 Target', 'Q4 Actual ');
  assert.equal(res.replacements, 1);
  assert.ok(res.xml.includes('<a:t>Q4 Actual : $400k</a:t>'));

  const spaceRes = replaceTextInSlideXml(xml, 'Q3 Target: $400k', ' Leading');
  assert.ok(spaceRes.xml.includes('xml:space="preserve"'));
});

test('extractNotesTextFromXml ignores slide number placeholders and parses notes', () => {
  const notesXml = `
    <p:notes>
      <p:cSld><p:spTree>
        <p:sp><p:nvSpPr><p:nvPr><p:ph type="sldNum"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>1</a:t></a:r></a:p></p:txBody></p:sp>
        <p:sp><p:nvSpPr><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>Mention 14% growth.</a:t></a:r></a:p></p:txBody></p:sp>
      </p:spTree></p:cSld>
    </p:notes>`;
  assert.equal(extractNotesTextFromXml(notesXml), 'Mention 14% growth.');
});

test('extractCommentsFromPptxXml parses slide comments cleanly', () => {
  const xml =
    '<p:cmLst><p:cm authorId="0" dt="2026-11-26T12:00:00Z" idx="1"><p:text>Tighten headline copy</p:text></p:cm></p:cmLst>';
  const parsed = extractCommentsFromPptxXml(xml, 2, { '0': 'Vod Slide' });
  assert.equal(parsed.length, 1);
  assert.equal(parsed[0].slideIndex, 2);
  assert.equal(parsed[0].author, 'Vod Slide');
  assert.equal(parsed[0].text, 'Tighten headline copy');
});

test('validatePptxPackageEntries rejects directory entries, phantom overrides, absolute targets, and invalid hex colors', () => {
  const bad = validatePptxPackageEntries({
    '[Content_Types].xml':
      '<Types><Override PartName="/ppt/slideMasters/slideMaster2.xml" ContentType="test"/></Types>',
    '_rels/.rels': '<Relationships/>',
    'ppt/presentation.xml': '<p:presentation><p:sldIdLst/></p:presentation>',
    'ppt/slides/': new Uint8Array(),
    'ppt/slides/slide1.xml': '<p:sld><a:srgbClr val="bg2"/></p:sld>',
    'ppt/slides/_rels/slide1.xml.rels':
      '<Relationships><Relationship Id="rId1" Type="t" Target="/ppt/charts/chart1.xml"/></Relationships>',
  });
  assert.equal(bad.valid, false);
  assert.ok(bad.errors.some((e) => e.includes('directory entry')));
  assert.ok(bad.errors.some((e) => e.includes('missing part')));
  assert.ok(bad.errors.some((e) => e.includes('non-relative Target')));
  assert.ok(bad.errors.some((e) => e.includes('invalid <a:srgbClr')));
});

test('sanitizeEmbeddedXlsxEntries fixes pptxgenjs table ref apostrophe, styles, and sheet tableParts', () => {
  const sanitized = sanitizeEmbeddedXlsxEntries({
    'xl/': new Uint8Array(),
    'xl/tables/table1.xml':
      '<table id="1" name="Table1" ref="A1:C4\'" totalsRowShown="0"><tableColumns count="3"/></table>',
    'xl/styles.xml':
      '<styleSheet><numFmts count="1"><numFmt numFmtId="0" formatCode="General"/></numFmts><fonts count="1"/><fills count="1"/><borders count="1"/><dxfs count="0"/></styleSheet>',
    'xl/worksheets/sheet1.xml':
      '<worksheet><sheetData/><pageMargins left="0.7"/></worksheet>',
    'xl/worksheets/_rels/sheet1.xml.rels':
      '<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
  });

  assert.equal('xl/' in sanitized, false);
  assert.ok((sanitized['xl/tables/table1.xml'] as string).includes('ref="A1:C4"'));
  assert.equal((sanitized['xl/tables/table1.xml'] as string).includes("A1:C4'"), false);
  assert.equal((sanitized['xl/styles.xml'] as string).includes('numFmtId="0" formatCode'), false);
  assert.ok((sanitized['xl/styles.xml'] as string).includes('<cellXfs count="1">'));
  assert.ok((sanitized['xl/worksheets/sheet1.xml'] as string).includes('<tableParts count="1"><tablePart r:id="rId1"/></tableParts>'));
});

test('sanitizePptxXmlEntries removes phantom overrides, relativizes slide chart targets, and drops orphan chart axIds', () => {
  const sanitized = sanitizePptxXmlEntries({
    '[Content_Types].xml':
      '<Types><Override PartName="/ppt/slides/slide1.xml" ContentType="a"/><Override PartName="/ppt/slideMasters/slideMaster2.xml" ContentType="b"/></Types>',
    'ppt/slides/slide1.xml': '<p:sld/>',
    'ppt/slides/_rels/slide1.xml.rels':
      '<Relationships><Relationship Id="rId1" Type="chart" Target="/ppt/charts/chart1.xml"/></Relationships>',
    'ppt/charts/chart1.xml':
      '<c:chartSpace><c:chart><c:plotArea><c:barChart><c:axId val="10"/><c:axId val="20"/><c:axId val="99"/></c:barChart><c:catAx><c:axId val="10"/></c:catAx><c:valAx><c:axId val="20"/></c:valAx></c:plotArea></c:chart></c:chartSpace>',
  });

  const ct = sanitized['[Content_Types].xml'] as string;
  assert.ok(ct.includes('/ppt/slides/slide1.xml'));
  assert.equal(ct.includes('slideMaster2.xml'), false);
  assert.ok((sanitized['ppt/slides/_rels/slide1.xml.rels'] as string).includes('Target="../charts/chart1.xml"'));
  const chart = sanitized['ppt/charts/chart1.xml'] as string;
  assert.ok(chart.includes('<c:axId val="10"/>'));
  assert.ok(chart.includes('<c:axId val="20"/>'));
  assert.equal(chart.includes('val="99"'), false);
});
