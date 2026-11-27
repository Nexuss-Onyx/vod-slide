import test from 'node:test';
import assert from 'node:assert/strict';
import http from 'node:http';
import type { AddressInfo } from 'node:net';
import { createApiApp } from './app.ts';
import { loadPptxSkillDocument } from './systemPrompt.ts';

test('loadPptxSkillDocument locates skills/pptx/SKILL.md', () => {
  const doc = loadPptxSkillDocument();
  assert.ok(doc.length > 100);
  assert.ok(!doc.includes('unavailable on disk'));
  assert.ok(doc.includes('pptxgenjs'));
});

test('createApiApp serves health, workspace, and PPTX inspect endpoints', async () => {
  const app = createApiApp();
  const server = http.createServer(app);
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));

  try {
    const port = (server.address() as AddressInfo).port;
    const baseUrl = `http://127.0.0.1:${port}`;

    const healthRes = await fetch(`${baseUrl}/api/health`);
    assert.equal(healthRes.status, 200);
    const health = (await healthRes.json()) as { ok: boolean; service: string };
    assert.equal(health.ok, true);
    assert.equal(health.service, 'vod-slide');

    const wsRes = await fetch(`${baseUrl}/api/workspace`);
    assert.equal(wsRes.status, 200);
    const ws = (await wsRes.json()) as {
      sessions: unknown[];
      files: Array<{ id: string; filename: string; slideCount: number }>;
    };
    assert.ok(Array.isArray(ws.sessions));
    assert.ok(ws.sessions.length >= 1);
    assert.ok(Array.isArray(ws.files));
    assert.ok(ws.files[0].filename.endsWith('.pptx'));
    assert.ok(ws.files[0].slideCount >= 1);

    const inspectRes = await fetch(`${baseUrl}/api/files/${ws.files[0].id}/inspect`);
    assert.equal(inspectRes.status, 200);
    const inspected = (await inspectRes.json()) as {
      slideCount: number;
      validation: { valid: boolean };
    };
    assert.ok(inspected.slideCount >= 1);
    assert.equal(inspected.validation.valid, true);

    const themesRes = await fetch(`${baseUrl}/api/pptx/themes`);
    assert.equal(themesRes.status, 200);
    const themesData = (await themesRes.json()) as { themes: Array<{ id: string; name: string }> };
    assert.ok(themesData.themes.length >= 6);

    const createRes = await fetch(`${baseUrl}/api/files/create`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        sessionId: 'session_api_test',
        filename: 'API_Studio_Deck.pptx',
        title: 'API Studio Test Deck',
        themePreset: 'solar_amber',
        slides: [
          { layout: 'cover', title: 'API Studio Test Deck', subtitle: 'Automated test deck' },
          { layout: 'content', title: 'Overview', bullets: ['First bullet point', 'Second point'] },
        ],
      }),
    });
    assert.equal(createRes.status, 201);
    const createdPayload = (await createRes.json()) as {
      file: { id: string; version: number; slideCount: number };
      inspection: { slideCount: number; validation: { valid: boolean } };
    };
    assert.equal(createdPayload.file.slideCount, 2);
    assert.equal(createdPayload.inspection.validation.valid, true);

    const editRes = await fetch(`${baseUrl}/api/files/${createdPayload.file.id}/edit`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        addSlide: {
          layout: 'stats',
          title: 'Key Numbers',
          stats: [{ value: '99.9%', label: 'Uptime' }],
        },
        insertAfterIndex: 2,
        notesUpdates: [{ slideIndex: 2, notes: 'Notes added via API' }],
        themePreset: 'teal_trust',
      }),
    });
    assert.equal(editRes.status, 200);
    const editedPayload = (await editRes.json()) as {
      file: { id: string; version: number; slideCount: number };
      inspection: { slideCount: number; theme: { name: string }; slides: Array<{ notes: string }>; validation: { valid: boolean } };
    };
    assert.equal(editedPayload.file.slideCount, 3);
    assert.equal(editedPayload.file.version, 2);
    assert.equal(editedPayload.inspection.theme.name, 'Teal Trust');
    assert.ok(editedPayload.inspection.slides[1].notes.includes('Notes added via API'));
    assert.equal(editedPayload.inspection.validation.valid, true);

    const commentRes = await fetch(`${baseUrl}/api/files/${editedPayload.file.id}/comments`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ slideIndex: 1, commentText: 'Great cover visual', author: 'QA Reviewer' }),
    });
    assert.equal(commentRes.status, 201);
    const commentPayload = (await commentRes.json()) as {
      file: { id: string };
      inspection: { comments: Array<{ text: string; author: string }> };
    };
    assert.equal(commentPayload.inspection.comments.length, 1);
    assert.equal(commentPayload.inspection.comments[0].text, 'Great cover visual');

    const searchRes = await fetch(`${baseUrl}/api/files/${commentPayload.file.id}/search?q=99.9%25`);
    assert.equal(searchRes.status, 200);
    const searchPayload = (await searchRes.json()) as { matches: Array<{ slideIndex: number }> };
    assert.ok(searchPayload.matches.some((m) => m.slideIndex === 3));

    const dlRes = await fetch(`${baseUrl}/api/files/${ws.files[0].id}/download`);
    assert.equal(dlRes.status, 200);
    assert.equal(
      dlRes.headers.get('content-type'),
      'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    );
    const dlBuf = Buffer.from(await dlRes.arrayBuffer());
    assert.ok(dlBuf.length > 5000);
    assert.equal(dlBuf[0], 0x50);
    assert.equal(dlBuf[1], 0x4b);

    // Clean up test session
    await fetch(`${baseUrl}/api/sessions/session_api_test`, { method: 'DELETE' });
  } finally {
    await new Promise<void>((resolve) => server.close(() => resolve()));
  }
});

