import test from 'node:test';
import assert from 'node:assert/strict';
import {
  addCommentToPptxBuffer,
  addSlideToPptxBuffer,
  applyThemePresetToPptxBuffer,
  createPptxFromSpec,
  deleteSlideFromPptxBuffer,
  duplicateSlideInPptxBuffer,
  editPptxBuffer,
  inspectPptxBuffer,
  listThemePresets,
  reorderSlidesInPptxBuffer,
  searchPptxBuffer,
} from './pptxEngine';
import type { SlideAttachment } from '../src/types/vod';

test('pptxEngine creates, inspects, searches, edits, adds, duplicates, reorders, themes, comments, and deletes slides end-to-end', async () => {
  const presets = listThemePresets();
  assert.ok(presets.length >= 6);

  const created = await createPptxFromSpec({
    filename: 'Q4 Executive Deck',
    title: 'Q4 Operations & Growth Review',
    subtitle: 'Board Briefing · 2026',
    themePreset: 'solar_amber',
    slides: [
      {
        layout: 'cover',
        eyebrow: 'Executive Review',
        title: 'Q4 Operations & Growth Review',
        subtitle: 'Regional throughput, cost efficiency, and 2027 priorities',
        notes: 'Open with the 14.2% velocity improvement across all hubs.',
      },
      {
        layout: 'stats',
        eyebrow: 'Key Metrics',
        title: 'Quarterly Performance Highlights',
        stats: [
          { value: '97.8%', label: 'On-Time Dispatch', delta: '+1.8 pts vs target' },
          { value: '$1.85', label: 'Unit Cost Savings', delta: 'Per fulfilled order' },
          { value: '3.1 hrs', label: 'Enterprise SLA', delta: 'Down from 4.2 hrs' },
        ],
        calloutText: 'All three regional fulfillment hubs outperformed baseline throughput targets.',
        notes: 'Highlight unit cost savings driven by route consolidation.',
      },
      {
        layout: 'chart',
        eyebrow: 'Trend',
        title: 'Regional Fulfillment Velocity',
        chartType: 'col',
        chartTitle: 'On-Time Dispatch (%)',
        chartCategories: ['West', 'Central', 'East'],
        chartSeries: [
          { name: 'Q3 Actual', values: [94.8, 95.2, 96.1] },
          { name: 'Q4 Actual', values: [97.4, 97.9, 98.1] },
        ],
        bullets: ['East hub reached 98.1% peak SLA', 'Central reduced turnaround by 18%'],
      },
      {
        layout: 'table',
        eyebrow: 'Comparison',
        title: 'Department Budget vs Actuals',
        headers: ['Department', 'Target', 'Actual'],
        rows: [
          ['Fulfillment', '$400k', '$384k'],
          ['Support', '$210k', '$198k'],
        ],
      },
    ],
  });

  assert.equal(created.filename, 'Q4_Executive_Deck.pptx');
  assert.equal(created.slideCount, 4);
  assert.ok(created.buffer.length > 5000);

  const meta: SlideAttachment = {
    id: 'file_test_pptx',
    sessionId: 'session_test',
    filename: created.filename,
    title: 'Q4 Operations & Growth Review',
    sizeBytes: created.buffer.length,
    createdAt: new Date().toISOString(),
    updatedAt: new Date().toISOString(),
    version: 1,
    summary: 'Executive deck',
    slideCount: created.slideCount,
    wordCount: created.wordCount,
    source: 'generated',
  };

  const inspected = await inspectPptxBuffer(created.buffer, meta);
  assert.equal(inspected.slideCount, 4);
  assert.equal(inspected.validation.valid, true, inspected.validation.errors.join('; '));
  assert.equal(inspected.chartCount, 1);
  assert.equal(inspected.tableCount, 1);
  assert.equal(inspected.theme.name, 'Vod Solar Amber');
  assert.ok(inspected.slides[0].notes.includes('14.2% velocity'));
  assert.ok(inspected.slides[2].elements.some((el) => el.kind === 'chart'));
  assert.ok(inspected.slides[3].elements.some((el) => el.kind === 'table'));

  const searchRes = await searchPptxBuffer(created.buffer, '97.8%');
  assert.ok(searchRes.matches.some((m) => m.slideIndex === 2));

  // Edit text AND create brand-new speaker notes on slide 4 (which initially had no notesSlide)
  const edited = await editPptxBuffer(created.buffer, {
    replacements: [{ find: '97.8%', replace: '98.4%', slideIndex: 2 }],
    notesUpdates: [
      { slideIndex: 1, notes: 'Updated speaker note for slide 1.' },
      { slideIndex: 4, notes: 'Freshly created speaker note on slide 4.' },
    ],
  });
  assert.equal(edited.totalReplacements, 1);
  assert.equal(edited.updatedNotesCount, 2);

  const inspectedEdited = await inspectPptxBuffer(edited.buffer, meta);
  assert.ok(inspectedEdited.slides[0].notes.includes('Updated speaker note'));
  assert.ok(inspectedEdited.slides[3].notes.includes('Freshly created speaker note'));
  assert.ok(inspectedEdited.plainText.includes('98.4%'));

  // Add a new slide with bullets + notes right after slide 2
  const added = await addSlideToPptxBuffer(
    edited.buffer,
    {
      layout: 'content',
      eyebrow: 'Expansion',
      title: '2027 Automation Roadmap',
      bullets: ['Deploy automated sorters in Central Hub', 'Expand same-day carrier coverage'],
      notes: 'Inserted slide notes.',
    },
    2,
  );
  assert.equal(added.slideCount, 5);
  assert.equal(added.insertedSlideIndex, 3);
  const inspectedAdded = await inspectPptxBuffer(added.buffer, meta);
  assert.equal(inspectedAdded.validation.valid, true, inspectedAdded.validation.errors.join('; '));
  assert.ok(inspectedAdded.slides[2].title.includes('2027 Automation Roadmap'));
  assert.ok(inspectedAdded.slides[2].notes.includes('Inserted slide notes'));

  // Duplicate slide 3 -> total 6 slides
  const duplicated = await duplicateSlideInPptxBuffer(added.buffer, 3);
  assert.equal(duplicated.slideCount, 6);
  assert.equal(duplicated.duplicatedSlideIndex, 4);

  // Reorder slide 6 to position 2
  const reordered = await reorderSlidesInPptxBuffer(duplicated.buffer, 6, 2);
  assert.equal(reordered.slideCount, 6);
  const inspectedReordered = await inspectPptxBuffer(reordered.buffer, meta);
  assert.equal(inspectedReordered.validation.valid, true);
  assert.ok(inspectedReordered.slides[1].title.includes('Department Budget vs Actuals'));

  // Apply Midnight Executive theme preset
  const themed = await applyThemePresetToPptxBuffer(reordered.buffer, 'midnight_executive');
  assert.equal(themed.themeName, 'Midnight Executive');
  const inspectedThemed = await inspectPptxBuffer(themed.buffer, meta);
  assert.equal(inspectedThemed.theme.name, 'Midnight Executive');
  assert.equal(inspectedThemed.theme.colors.accent1, '1E2761');
  assert.equal(inspectedThemed.validation.valid, true);

  const commented = await addCommentToPptxBuffer(themed.buffer, 2, 'Verify Q4 margin slide');
  const inspectedCommented = await inspectPptxBuffer(commented.buffer, meta);
  assert.equal(inspectedCommented.comments.length, 1);
  assert.equal(inspectedCommented.comments[0].text, 'Verify Q4 margin slide');

  const deleted = await deleteSlideFromPptxBuffer(commented.buffer, 4);
  assert.equal(deleted.slideCount, 5);

  // Verify embedded Excel worksheet inside chart deck is sanitized for Excel/LibreOffice
  const { default: JSZip } = await import('jszip');
  const pptxZip = await JSZip.loadAsync(created.buffer);
  const embeddedXlsxFile = pptxZip.file('ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx');
  assert.ok(embeddedXlsxFile, 'Expected embedded chart workbook inside chart PPTX');
  const xlsxZip = await JSZip.loadAsync(await embeddedXlsxFile.async('uint8array'));
  const xlsxDirs = Object.values(xlsxZip.files).filter((f) => f.dir || f.name.endsWith('/'));
  assert.equal(xlsxDirs.length, 0, 'Embedded .xlsx must not contain ZIP directory entries');

  const tableXml = await xlsxZip.file('xl/tables/table1.xml')?.async('string');
  assert.ok(tableXml && tableXml.includes('ref="A1:C4"'), 'Expected clean table1.xml range ref="A1:C4"');
  assert.equal(tableXml.includes("A1:C4'"), false);

  const stylesXml = await xlsxZip.file('xl/styles.xml')?.async('string');
  assert.ok(stylesXml && stylesXml.includes('<cellXfs'), 'Expected <cellXfs> in embedded xl/styles.xml');
  assert.equal(stylesXml.includes('<numFmt numFmtId="0"'), false);

  const sheetXml = await xlsxZip.file('xl/worksheets/sheet1.xml')?.async('string');
  assert.ok(sheetXml && sheetXml.includes('<tableParts'), 'Expected <tableParts> in embedded xl/worksheets/sheet1.xml');

  const slide3Rels = await pptxZip.file('ppt/slides/_rels/slide3.xml.rels')?.async('string');
  assert.ok(slide3Rels && slide3Rels.includes('Target="../charts/chart1.xml"'));
  assert.equal(slide3Rels.includes('Target="/ppt/'), false);
});

