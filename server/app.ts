import express from 'express';
import { runAutonomousSlideAgent } from './geminiAgent.ts';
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
  type PptxThemePresetName,
  reorderSlidesInPptxBuffer,
  searchPptxBuffer,
  type SlideSpecInput,
} from './pptxEngine.ts';
import { isValidEntityId, sanitizePptxFilename } from './pptxUtils.ts';
import { workspaceStore } from './store.ts';

const MAX_UPLOAD_BYTES = 16 * 1024 * 1024;
const IS_SERVERLESS = process.env.VERCEL === '1';

export function createApiApp(): express.Express {
  const app = express();
  app.use(express.json({ limit: '24mb' }));

  // Ensure store is initialized before handling any API route (essential on serverless cold starts)
  app.use('/api', async (_req, _res, next) => {
    try {
      await workspaceStore.init();
      next();
    } catch (err) {
      next(err);
    }
  });

  app.get('/api/health', (_req, res) => {
    res.json({ ok: true, service: 'vod-slide' });
  });

  app.get('/api/workspace', (_req, res) => {
    res.json(workspaceStore.getWorkspaceSnapshot());
  });

  app.get('/api/events', (req, res) => {
    res.setHeader('Content-Type', 'text/event-stream');
    res.setHeader('Cache-Control', 'no-cache, no-transform');
    res.setHeader('Connection', 'keep-alive');
    res.flushHeaders();

    if (IS_SERVERLESS) {
      res.write('retry: 30000\n');
      res.write(`event: connected\ndata: ${JSON.stringify({ ok: true, serverless: true })}\n\n`);
      res.end();
      return;
    }

    res.write(`event: connected\ndata: ${JSON.stringify({ ok: true })}\n\n`);

    workspaceStore.subscribeSse(res);
    const keepAlive = setInterval(() => {
      try {
        res.write(': ping\n\n');
      } catch {
        clearInterval(keepAlive);
      }
    }, 25000);

    req.on('close', () => {
      clearInterval(keepAlive);
      workspaceStore.unsubscribeSse(res);
    });
  });

  app.post('/api/sessions', async (req, res) => {
    const title = typeof req.body?.title === 'string' ? req.body.title : 'New Chat';
    const requestedId =
      typeof req.body?.id === 'string' && isValidEntityId(req.body.id) ? req.body.id : undefined;
    const session = workspaceStore.createSession(title, requestedId);
    if (IS_SERVERLESS) {
      await workspaceStore.flush();
    }
    res.status(201).json({ session });
  });

  app.get('/api/sessions/:sessionId', (req, res) => {
    const { sessionId } = req.params;
    if (!isValidEntityId(sessionId)) {
      res.status(400).json({ error: 'Invalid session ID.' });
      return;
    }
    const session = workspaceStore.getSession(sessionId);
    if (!session) {
      res.status(404).json({ error: 'Session not found.' });
      return;
    }
    res.json({
      session,
      messages: workspaceStore.getSessionMessages(sessionId),
      files: workspaceStore.getSessionFiles(sessionId),
    });
  });

  app.delete('/api/sessions/:sessionId', async (req, res) => {
    const { sessionId } = req.params;
    if (!isValidEntityId(sessionId)) {
      res.status(400).json({ error: 'Invalid session ID.' });
      return;
    }
    const deleted = workspaceStore.deleteSession(sessionId);
    if (!deleted) {
      res.status(404).json({ error: 'Session not found.' });
      return;
    }
    if (IS_SERVERLESS) {
      await workspaceStore.flush();
    }
    res.json({ ok: true });
  });

  app.post('/api/files/upload', async (req, res) => {
    try {
      const sessionId = typeof req.body?.sessionId === 'string' ? req.body.sessionId : '';
      const requestedFileId =
        typeof req.body?.fileId === 'string' && isValidEntityId(req.body.fileId)
          ? req.body.fileId
          : undefined;
      const rawFilename =
        typeof req.body?.filename === 'string' ? req.body.filename : 'Uploaded.pptx';
      const base64Data = typeof req.body?.base64Data === 'string' ? req.body.base64Data : '';

      if (!isValidEntityId(sessionId)) {
        res.status(400).json({ error: 'Invalid target session ID.' });
        return;
      }
      if (!workspaceStore.getSession(sessionId)) {
        workspaceStore.createSession('New Chat', sessionId);
      }

      const cleanBase64 = base64Data.replace(/^data:[^;]+;base64,/, '');
      const buffer = Buffer.from(cleanBase64, 'base64');
      if (buffer.length === 0 || buffer.length > MAX_UPLOAD_BYTES) {
        res.status(400).json({ error: 'Uploaded file must be between 1 byte and 16 MB.' });
        return;
      }
      if (buffer[0] !== 0x50 || buffer[1] !== 0x4b) {
        res.status(400).json({ error: 'File is not a valid .pptx ZIP archive.' });
        return;
      }

      const safeFilename = sanitizePptxFilename(rawFilename);
      const tempMeta = {
        id: 'temp_inspect',
        sessionId,
        filename: safeFilename,
        title: safeFilename.replace(/\.(pptx|potx)$/i, '').replace(/_/g, ' '),
        sizeBytes: buffer.length,
        createdAt: new Date().toISOString(),
        updatedAt: new Date().toISOString(),
        version: 1,
        summary: 'Uploaded PowerPoint presentation',
        slideCount: 1,
        wordCount: 0,
        source: 'uploaded' as const,
      };

      const inspection = await inspectPptxBuffer(buffer, tempMeta);
      if (inspection.slideCount === 0) {
        res.status(400).json({ error: 'Uploaded .pptx file contains no slides.' });
        return;
      }

      const saved = workspaceStore.savePptxFile({
        sessionId,
        filename: safeFilename,
        title: tempMeta.title,
        buffer,
        summary: `${inspection.slideCount} slide(s) · ${inspection.wordCount} words`,
        slideCount: inspection.slideCount,
        wordCount: inspection.wordCount,
        source: 'uploaded',
        requestedId: requestedFileId,
      });

      if (IS_SERVERLESS) {
        await workspaceStore.flush();
      }
      res.status(201).json({ file: saved, inspection: { ...inspection, file: saved } });
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Failed to process uploaded .pptx file.';
      res.status(400).json({ error: msg });
    }
  });

  app.get('/api/files/:fileId/download', async (req, res) => {
    try {
      const { fileId } = req.params;
      if (!isValidEntityId(fileId)) {
        res.status(400).json({ error: 'Invalid file ID.' });
        return;
      }
      const meta = workspaceStore.getFileMeta(fileId);
      if (!meta) {
        res.status(404).json({ error: 'File not found.' });
        return;
      }
      const buffer = await workspaceStore.getFileBufferAsync(fileId);
      if (buffer.length < 22 || buffer[0] !== 0x50 || buffer[1] !== 0x4b) {
        res.status(500).json({ error: 'Stored PowerPoint archive is corrupted.' });
        return;
      }
      const inline = req.query.inline === '1';
      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      );
      res.setHeader(
        'Content-Disposition',
        `${inline ? 'inline' : 'attachment'}; filename="${meta.filename}"`,
      );
      res.setHeader('Content-Length', String(buffer.length));
      res.setHeader('X-Content-Type-Options', 'nosniff');
      res.setHeader('Cache-Control', 'no-cache, must-revalidate');
      res.setHeader('ETag', `"${fileId}-v${meta.version}-${buffer.length}"`);
      res.send(buffer);
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'File read error.';
      res.status(500).json({ error: msg });
    }
  });

  app.get('/api/pptx/themes', (_req, res) => {
    res.json({ themes: listThemePresets() });
  });

  app.post('/api/files/create', async (req, res) => {
    try {
      const sessionId = typeof req.body?.sessionId === 'string' ? req.body.sessionId : '';
      const rawFilename =
        typeof req.body?.filename === 'string' ? req.body.filename : 'New_Presentation.pptx';
      const title =
        typeof req.body?.title === 'string' && req.body.title.trim()
          ? req.body.title.trim()
          : 'New Presentation';
      const subtitle = typeof req.body?.subtitle === 'string' ? req.body.subtitle.trim() : undefined;
      const layout = req.body?.layout === 'wide' ? 'wide' : '16x9';
      const themePreset =
        typeof req.body?.themePreset === 'string'
          ? (req.body.themePreset as PptxThemePresetName)
          : 'solar_amber';
      const slides = Array.isArray(req.body?.slides) ? (req.body.slides as SlideSpecInput[]) : [];

      if (!isValidEntityId(sessionId)) {
        res.status(400).json({ error: 'Invalid target session ID.' });
        return;
      }
      if (!workspaceStore.getSession(sessionId)) {
        workspaceStore.createSession(title, sessionId);
      }

      const created = await createPptxFromSpec({
        filename: rawFilename,
        title,
        subtitle,
        layout,
        themePreset,
        slides,
      });

      const saved = workspaceStore.savePptxFile({
        sessionId,
        filename: created.filename,
        title,
        buffer: created.buffer,
        summary: `${created.slideCount} slide(s) · ${created.wordCount} words`,
        slideCount: created.slideCount,
        wordCount: created.wordCount,
        source: 'generated',
      });

      const inspection = await inspectPptxBuffer(created.buffer, saved);
      if (IS_SERVERLESS) {
        await workspaceStore.flush();
      }
      res.status(201).json({ file: saved, inspection });
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Failed to create PowerPoint deck.';
      res.status(400).json({ error: msg });
    }
  });

  app.post('/api/files/:fileId/edit', async (req, res) => {
    try {
      const { fileId } = req.params;
      if (!isValidEntityId(fileId)) {
        res.status(400).json({ error: 'Invalid file ID.' });
        return;
      }
      const meta = workspaceStore.getFileMeta(fileId);
      if (!meta) {
        res.status(404).json({ error: 'File not found.' });
        return;
      }

      let workingBuffer = await workspaceStore.getFileBufferAsync(fileId);
      let targetSlideIndex: number | undefined;
      const changeNotes: string[] = [];

      const replacements = Array.isArray(req.body?.replacements) ? req.body.replacements : undefined;
      const notesUpdates = Array.isArray(req.body?.notesUpdates) ? req.body.notesUpdates : undefined;
      if ((replacements && replacements.length > 0) || (notesUpdates && notesUpdates.length > 0)) {
        const edited = await editPptxBuffer(workingBuffer, { replacements, notesUpdates });
        workingBuffer = edited.buffer;
        if (edited.totalReplacements > 0) {
          changeNotes.push(`${edited.totalReplacements} text update(s)`);
        }
        if (edited.updatedNotesCount > 0) {
          changeNotes.push(`${edited.updatedNotesCount} speaker note update(s)`);
        }
      }

      if (req.body?.addSlide && typeof req.body.addSlide === 'object') {
        const insertAfter =
          typeof req.body.insertAfterIndex === 'number' ? req.body.insertAfterIndex : undefined;
        const added = await addSlideToPptxBuffer(
          workingBuffer,
          req.body.addSlide as SlideSpecInput,
          insertAfter,
        );
        workingBuffer = added.buffer;
        targetSlideIndex = added.insertedSlideIndex;
        changeNotes.push(`inserted slide ${added.insertedSlideIndex}`);
      }

      if (typeof req.body?.duplicateSlideIndex === 'number') {
        const dup = await duplicateSlideInPptxBuffer(workingBuffer, req.body.duplicateSlideIndex);
        workingBuffer = dup.buffer;
        targetSlideIndex = dup.duplicatedSlideIndex;
        changeNotes.push(`duplicated slide ${req.body.duplicateSlideIndex}`);
      }

      if (
        req.body?.moveSlide &&
        typeof req.body.moveSlide.fromIndex === 'number' &&
        typeof req.body.moveSlide.toIndex === 'number'
      ) {
        const moved = await reorderSlidesInPptxBuffer(
          workingBuffer,
          req.body.moveSlide.fromIndex,
          req.body.moveSlide.toIndex,
        );
        workingBuffer = moved.buffer;
        targetSlideIndex = req.body.moveSlide.toIndex;
        changeNotes.push(`moved slide ${req.body.moveSlide.fromIndex} to ${req.body.moveSlide.toIndex}`);
      }

      if (typeof req.body?.deleteSlideIndex === 'number') {
        const del = await deleteSlideFromPptxBuffer(workingBuffer, req.body.deleteSlideIndex);
        workingBuffer = del.buffer;
        targetSlideIndex = Math.max(1, Math.min(del.slideCount, req.body.deleteSlideIndex));
        changeNotes.push(`deleted slide ${req.body.deleteSlideIndex}`);
      }

      if (typeof req.body?.themePreset === 'string' && req.body.themePreset.trim()) {
        const themed = await applyThemePresetToPptxBuffer(
          workingBuffer,
          req.body.themePreset as PptxThemePresetName,
        );
        workingBuffer = themed.buffer;
        changeNotes.push(`applied theme ${themed.themeName}`);
      }

      const nextFilename =
        typeof req.body?.newFilename === 'string' && req.body.newFilename.trim()
          ? sanitizePptxFilename(req.body.newFilename)
          : meta.filename;

      const tempInspect = await inspectPptxBuffer(workingBuffer, meta);
      const summaryText =
        typeof req.body?.summary === 'string' && req.body.summary.trim()
          ? req.body.summary.trim()
          : changeNotes.length > 0
            ? changeNotes.join(' · ')
            : `Updated (${tempInspect.slideCount} slides · ${tempInspect.wordCount} words)`;

      const saved = workspaceStore.savePptxFile({
        sessionId: meta.sessionId,
        filename: nextFilename,
        title: meta.title,
        buffer: workingBuffer,
        summary: summaryText,
        slideCount: tempInspect.slideCount,
        wordCount: tempInspect.wordCount,
        source: 'edited',
      });

      const inspection = { ...tempInspect, file: saved };
      if (IS_SERVERLESS) {
        await workspaceStore.flush();
      }
      res.json({ file: saved, inspection, targetSlideIndex });
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Failed to edit .pptx file.';
      res.status(400).json({ error: msg });
    }
  });

  app.post('/api/files/:fileId/comments', async (req, res) => {
    try {
      const { fileId } = req.params;
      if (!isValidEntityId(fileId)) {
        res.status(400).json({ error: 'Invalid file ID.' });
        return;
      }
      const meta = workspaceStore.getFileMeta(fileId);
      if (!meta) {
        res.status(404).json({ error: 'File not found.' });
        return;
      }
      const slideIndex = Number(req.body?.slideIndex) || 1;
      const commentText = typeof req.body?.commentText === 'string' ? req.body.commentText.trim() : '';
      const author = typeof req.body?.author === 'string' && req.body.author.trim() ? req.body.author.trim() : 'Vod Slide';
      if (!commentText) {
        res.status(400).json({ error: 'Comment text is required.' });
        return;
      }

      const sourceBuffer = await workspaceStore.getFileBufferAsync(fileId);
      const commented = await addCommentToPptxBuffer(sourceBuffer, slideIndex, commentText, author);
      const tempInspect = await inspectPptxBuffer(commented.buffer, meta);

      const saved = workspaceStore.savePptxFile({
        sessionId: meta.sessionId,
        filename: meta.filename,
        title: meta.title,
        buffer: commented.buffer,
        summary: `Comment added on slide ${slideIndex}`,
        slideCount: tempInspect.slideCount,
        wordCount: tempInspect.wordCount,
        source: 'edited',
      });

      const inspection = { ...tempInspect, file: saved };
      if (IS_SERVERLESS) {
        await workspaceStore.flush();
      }
      res.status(201).json({ file: saved, inspection, commentId: commented.commentId });
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Failed to add comment.';
      res.status(400).json({ error: msg });
    }
  });

  app.get('/api/files/:fileId/search', async (req, res) => {
    try {
      const { fileId } = req.params;
      if (!isValidEntityId(fileId)) {
        res.status(400).json({ error: 'Invalid file ID.' });
        return;
      }
      const meta = workspaceStore.getFileMeta(fileId);
      if (!meta) {
        res.status(404).json({ error: 'File not found.' });
        return;
      }
      const query = typeof req.query.q === 'string' ? req.query.q : '';
      const buffer = await workspaceStore.getFileBufferAsync(fileId);
      const result = await searchPptxBuffer(buffer, query);
      res.json(result);
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Failed to search .pptx file.';
      res.status(500).json({ error: msg });
    }
  });

  app.get('/api/files/:fileId/inspect', async (req, res) => {
    try {
      const { fileId } = req.params;
      if (!isValidEntityId(fileId)) {
        res.status(400).json({ error: 'Invalid file ID.' });
        return;
      }
      const meta = workspaceStore.getFileMeta(fileId);
      if (!meta) {
        res.status(404).json({ error: 'File not found.' });
        return;
      }
      const buffer = await workspaceStore.getFileBufferAsync(fileId);
      const inspection = await inspectPptxBuffer(buffer, meta);
      res.setHeader('Cache-Control', 'public, max-age=31536000, immutable');
      res.json(inspection);
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Failed to inspect .pptx file.';
      res.status(500).json({ error: msg });
    }
  });

  // Real-time SSE token + thought + tool streaming chat endpoint
  app.post('/api/chat/stream', async (req, res) => {
    const sessionId = typeof req.body?.sessionId === 'string' ? req.body.sessionId : '';
    const promptInput = typeof req.body?.prompt === 'string' ? req.body.prompt.trim() : '';
    const attachedFileId =
      typeof req.body?.attachedFileId === 'string' && isValidEntityId(req.body.attachedFileId)
        ? req.body.attachedFileId
        : undefined;
    const regenerateAssistantId =
      typeof req.body?.regenerateAssistantId === 'string' &&
      isValidEntityId(req.body.regenerateAssistantId)
        ? req.body.regenerateAssistantId
        : undefined;

    if (!isValidEntityId(sessionId)) {
      res.status(400).json({ error: 'Invalid session ID.' });
      return;
    }
    if (!workspaceStore.getSession(sessionId)) {
      workspaceStore.createSession('New Chat', sessionId);
    }

    let prompt = promptInput;
    let effectiveAttachedFileId = attachedFileId;

    if (regenerateAssistantId) {
      const msgs = workspaceStore.getSessionMessages(sessionId);
      const targetIdx = msgs.findIndex((m) => m.id === regenerateAssistantId);
      if (targetIdx > 0 && msgs[targetIdx - 1].role === 'user') {
        const prevUser = msgs[targetIdx - 1];
        prompt = prevUser.content;
        effectiveAttachedFileId = prevUser.attachments?.[0]?.id;
        workspaceStore.deleteMessage(sessionId, regenerateAssistantId);
      }
    }

    if (!prompt) {
      res.status(400).json({ error: 'Message prompt is required.' });
      return;
    }

    req.socket?.setNoDelay?.(true);
    res.setHeader('Content-Type', 'text/event-stream; charset=utf-8');
    res.setHeader('Cache-Control', 'no-cache, no-transform');
    res.setHeader('Connection', 'keep-alive');
    res.setHeader('X-Accel-Buffering', 'no');
    res.flushHeaders();

    const abortController = new AbortController();
    let clientDisconnected = false;
    res.on('close', () => {
      if (!res.writableEnded) {
        clientDisconnected = true;
        abortController.abort();
      }
    });

    const sendSse = (event: string, data: unknown) => {
      if (clientDisconnected || res.writableEnded || res.destroyed) return;
      res.write(`event: ${event}\ndata: ${JSON.stringify(data)}\n\n`);
    };

    const heartbeat = setInterval(() => {
      if (clientDisconnected || res.writableEnded || res.destroyed) {
        clearInterval(heartbeat);
        return;
      }
      res.write(': ping\n\n');
    }, 12000);

    if (!regenerateAssistantId) {
      const attachedMeta = effectiveAttachedFileId
        ? workspaceStore.getFileMeta(effectiveAttachedFileId)
        : undefined;
      const userMessage = workspaceStore.appendMessage({
        sessionId,
        role: 'user',
        content: prompt,
        attachments: attachedMeta ? [attachedMeta] : undefined,
      });
      workspaceStore.renameSessionIfDefault(sessionId, prompt);
      sendSse('user_message', userMessage);
    }

    try {
      const result = await runAutonomousSlideAgent({
        sessionId,
        userPrompt: prompt,
        attachedFileId: effectiveAttachedFileId,
        abortSignal: abortController.signal,
        onEvent: (ev) => {
          sendSse(ev.type, ev.payload);
        },
      });

      if (clientDisconnected) {
        res.end();
        return;
      }

      const assistantMessage = workspaceStore.appendMessage({
        sessionId,
        role: 'assistant',
        content: result.assistantText,
        thoughtText: result.thoughtText || undefined,
        toolSteps: result.toolSteps.length > 0 ? result.toolSteps : undefined,
        attachments: result.attachments.length > 0 ? result.attachments : undefined,
      });

      if (IS_SERVERLESS) {
        await workspaceStore.flush();
      }

      sendSse('done', { message: assistantMessage });
      res.end();
    } catch (err) {
      if (clientDisconnected) {
        res.end();
        return;
      }
      const errorMsg = err instanceof Error ? err.message : 'Unexpected agent error.';
      const errorMessage = workspaceStore.appendMessage({
        sessionId,
        role: 'assistant',
        content: `Error: ${errorMsg}`,
        error: errorMsg,
      });
      if (IS_SERVERLESS) {
        await workspaceStore.flush();
      }
      sendSse('error', { error: errorMsg, message: errorMessage });
      res.end();
    } finally {
      clearInterval(heartbeat);
    }
  });

  return app;
}
