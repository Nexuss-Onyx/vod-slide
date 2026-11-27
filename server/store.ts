import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import type { Response } from 'express';
import type {
  ChatMessage,
  ChatSession,
  SlideAttachment,
  WorkspaceSnapshot,
} from '../src/types/vod.ts';
import { createPptxFromSpec, repackPptxBuffer } from './pptxEngine.ts';
import { isValidEntityId, sanitizePptxFilename } from './pptxUtils.ts';

export function resolveWritableDataDir(preferredOverride?: string): string {
  const candidates = [
    preferredOverride,
    process.env.VOD_DATA_DIR,
    path.resolve(process.cwd(), 'data'),
    path.resolve(os.tmpdir(), 'vod-slide-data'),
  ].filter((v): v is string => Boolean(v && v.trim()));

  for (const dir of candidates) {
    try {
      fs.mkdirSync(dir, { recursive: true });
      fs.accessSync(dir, fs.constants.W_OK);
      return dir;
    } catch {
      // Try next writable location
    }
  }
  return path.resolve(os.tmpdir(), 'vod-slide-data');
}

interface PersistedIndex {
  version: 3;
  engine: 'pptx';
  ooxmlSanitized?: boolean;
  sessions: ChatSession[];
  files: SlideAttachment[];
}

interface LegacyWorkspace {
  sessions?: ChatSession[];
  messages?: ChatMessage[];
  files?: SlideAttachment[];
}

async function atomicWriteText(targetPath: string, content: string): Promise<void> {
  const tmpPath = `${targetPath}.${process.pid}.${Date.now()}.tmp`;
  await fs.promises.writeFile(tmpPath, content, 'utf8');
  await fs.promises.rename(tmpPath, targetPath);
}

export class WorkspaceStore {
  private readonly dataDir: string;
  private readonly filesDir: string;
  private readonly sessionsDir: string;
  private readonly indexPath: string;
  private readonly legacyStatePath: string;

  private sessions: ChatSession[] = [];
  private files: SlideAttachment[] = [];
  private messagesBySession = new Map<string, ChatMessage[]>();

  private sseClients = new Set<Response>();
  private initialized = false;

  // Lightweight background disk write scheduling (coalesces bursts, never blocks HTTP)
  private indexDirty = false;
  private dirtySessions = new Set<string>();
  private deletedSessionIds = new Set<string>();
  private flushTimer: NodeJS.Timeout | null = null;
  private activeFlushPromise: Promise<void> | null = null;

  constructor(customDataDir?: string) {
    this.dataDir = resolveWritableDataDir(customDataDir);
    this.filesDir = path.resolve(this.dataDir, 'files');
    this.sessionsDir = path.resolve(this.dataDir, 'sessions');
    this.indexPath = path.resolve(this.dataDir, 'index.json');
    this.legacyStatePath = path.resolve(this.dataDir, 'workspace.json');
  }

  getDataDir(): string {
    return this.dataDir;
  }

  private ensureStorageDirs(): void {
    fs.mkdirSync(this.dataDir, { recursive: true });
    fs.mkdirSync(this.filesDir, { recursive: true });
    fs.mkdirSync(this.sessionsDir, { recursive: true });
  }

  private resolveSafeFilePath(fileId: string): string {
    if (!isValidEntityId(fileId)) {
      throw new Error('Invalid file identifier.');
    }
    const resolved = path.resolve(this.filesDir, `${fileId}.pptx`);
    if (!resolved.startsWith(this.filesDir + path.sep)) {
      throw new Error('Path traversal rejected.');
    }
    return resolved;
  }

  private resolveSafeSessionPath(sessionId: string): string {
    if (!isValidEntityId(sessionId)) {
      throw new Error('Invalid session identifier.');
    }
    const resolved = path.resolve(this.sessionsDir, `${sessionId}.json`);
    if (!resolved.startsWith(this.sessionsDir + path.sep)) {
      throw new Error('Path traversal rejected.');
    }
    return resolved;
  }

  async init(): Promise<void> {
    if (this.initialized) return;
    this.ensureStorageDirs();

    if (fs.existsSync(this.indexPath)) {
      try {
        const raw = await fs.promises.readFile(this.indexPath, 'utf8');
        const parsed = JSON.parse(raw) as Partial<PersistedIndex> & { version?: number };
        if (parsed.version === 3 && parsed.engine === 'pptx') {
          this.sessions = Array.isArray(parsed.sessions) ? parsed.sessions : [];
          this.files = Array.isArray(parsed.files) ? parsed.files : [];

          if (!parsed.ooxmlSanitized && this.files.length > 0) {
            for (const fileMeta of this.files) {
              try {
                const targetPath = this.resolveSafeFilePath(fileMeta.id);
                if (!fs.existsSync(targetPath)) continue;
                const rawBuf = await fs.promises.readFile(targetPath);
                if (rawBuf.length < 22 || rawBuf[0] !== 0x50 || rawBuf[1] !== 0x4b) continue;
                const cleanBuf = await repackPptxBuffer(rawBuf);
                await fs.promises.writeFile(targetPath, cleanBuf);
                fileMeta.sizeBytes = cleanBuf.length;
              } catch {
                // Skip non-standard or test fixture files cleanly
              }
            }
            this.indexDirty = true;
            await this.flush();
          }
        } else {
          // Reset pre-PPTX (v2 Word) workspace seed cleanly so Vod Slide starts with valid .pptx decks
          this.sessions = [];
          this.files = [];
        }
      } catch {
        this.sessions = [];
        this.files = [];
      }
    } else if (fs.existsSync(this.legacyStatePath)) {
      try {
        const raw = await fs.promises.readFile(this.legacyStatePath, 'utf8');
        const legacy = JSON.parse(raw) as LegacyWorkspace;
        this.sessions = Array.isArray(legacy.sessions) ? legacy.sessions : [];
        this.files = Array.isArray(legacy.files) ? legacy.files : [];
        const legacyMsgs = Array.isArray(legacy.messages) ? legacy.messages : [];
        for (const msg of legacyMsgs) {
          const list = this.messagesBySession.get(msg.sessionId) ?? [];
          list.push(msg);
          this.messagesBySession.set(msg.sessionId, list);
        }
        this.indexDirty = true;
        for (const s of this.sessions) {
          this.dirtySessions.add(s.id);
        }
        await this.flush();
      } catch {
        this.sessions = [];
        this.files = [];
      }
    }

    if (this.sessions.length === 0) {
      await this.seedInitialWorkspace();
    }
    this.initialized = true;
  }

  private schedulePersist(options: { index?: boolean; sessionId?: string; deleteSessionId?: string }): void {
    if (options.index) this.indexDirty = true;
    if (options.sessionId) {
      this.deletedSessionIds.delete(options.sessionId);
      this.dirtySessions.add(options.sessionId);
    }
    if (options.deleteSessionId) {
      this.dirtySessions.delete(options.deleteSessionId);
      this.deletedSessionIds.add(options.deleteSessionId);
    }

    if (this.flushTimer) return;
    this.flushTimer = setTimeout(() => {
      this.flushTimer = null;
      void this.flush();
    }, 30);
  }

  async flush(): Promise<void> {
    if (this.flushTimer) {
      clearTimeout(this.flushTimer);
      this.flushTimer = null;
    }
    if (this.activeFlushPromise) {
      await this.activeFlushPromise;
    }

    const doFlush = async () => {
      this.ensureStorageDirs();
      const tasks: Promise<void>[] = [];

      if (this.indexDirty) {
        this.indexDirty = false;
        const payload: PersistedIndex = {
          version: 3,
          engine: 'pptx',
          ooxmlSanitized: true,
          sessions: this.sessions,
          files: this.files,
        };
        tasks.push(atomicWriteText(this.indexPath, JSON.stringify(payload)));
      }

      const sessionIds = Array.from(this.dirtySessions);
      this.dirtySessions.clear();
      for (const sid of sessionIds) {
        const msgs = this.messagesBySession.get(sid) ?? [];
        try {
          const target = this.resolveSafeSessionPath(sid);
          tasks.push(atomicWriteText(target, JSON.stringify({ sessionId: sid, messages: msgs })));
        } catch {
          // Ignore invalid IDs
        }
      }

      const toDelete = Array.from(this.deletedSessionIds);
      this.deletedSessionIds.clear();
      for (const sid of toDelete) {
        try {
          const target = this.resolveSafeSessionPath(sid);
          tasks.push(
            fs.promises.unlink(target).catch(() => {
              // File may not exist on disk yet
            }),
          );
        } catch {
          // Ignore invalid IDs
        }
      }

      if (tasks.length > 0) {
        await Promise.all(tasks);
      }
    };

    this.activeFlushPromise = doFlush().finally(() => {
      this.activeFlushPromise = null;
    });
    await this.activeFlushPromise;
  }

  private ensureSessionMessagesLoaded(sessionId: string): ChatMessage[] {
    const cached = this.messagesBySession.get(sessionId);
    if (cached) return cached;

    try {
      const target = this.resolveSafeSessionPath(sessionId);
      if (fs.existsSync(target)) {
        const raw = fs.readFileSync(target, 'utf8');
        const parsed = JSON.parse(raw) as { messages?: ChatMessage[] };
        const msgs = Array.isArray(parsed.messages) ? parsed.messages : [];
        this.messagesBySession.set(sessionId, msgs);
        return msgs;
      }
    } catch {
      // Fallback to empty message list
    }
    const empty: ChatMessage[] = [];
    this.messagesBySession.set(sessionId, empty);
    return empty;
  }

  private async seedInitialWorkspace(): Promise<void> {
    const todayIso = new Date(Date.now() - 1000 * 60 * 35).toISOString();
    const yesterdayIso = new Date(Date.now() - 1000 * 60 * 60 * 26).toISOString();
    const earlierIso = new Date(Date.now() - 1000 * 60 * 60 * 96).toISOString();

    const sessionId = 'session_q4_deck';
    const fileId1 = 'file_q4_ops_deck';
    const fileId2 = 'file_launch_keynote';
    const fileId3 = 'file_incident_deck';

    const deck1 = await createPptxFromSpec({
      filename: 'Q4_Operations_Review.pptx',
      title: 'Q4 Operations & Budget Review',
      subtitle: 'Executive Briefing · Operations Leadership',
      themePreset: 'solar_amber',
      slides: [
        {
          layout: 'cover',
          eyebrow: 'Executive Deck',
          title: 'Q4 Operations & Budget Review',
          subtitle: 'Fulfillment throughput, unit economics, and priority roadmap',
          notes: 'Welcome leadership. This deck covers Q4 operational gains and December staffing readiness.',
        },
        {
          layout: 'stats',
          eyebrow: 'Executive Summary',
          title: 'Headline Operational Gains',
          subtitle: 'Regional consolidation drove double-digit velocity and cost improvements',
          stats: [
            { value: '+14.2%', label: 'Fulfillment Velocity', delta: 'Across 3 regional hubs' },
            { value: '97.8%', label: 'On-Time Dispatch', delta: '+1.8 pts vs 96.0% target' },
            { value: '$1.85', label: 'Unit Cost Reduction', delta: 'Savings per shipped order' },
          ],
          calloutText:
            'Two vendor SLA renewals require commercial sign-off before November 30 to lock in Q1 peak capacity.',
          notes: 'Emphasize that on-time dispatch beat target in all three hubs.',
        },
        {
          layout: 'chart',
          eyebrow: 'Hub Velocity',
          title: 'Regional On-Time Dispatch Performance',
          subtitle: 'Q3 baseline compared against Q4 actuals across hubs',
          chartType: 'col',
          chartTitle: 'On-Time Dispatch (%)',
          chartCategories: ['West Hub', 'Central Hub', 'East Hub'],
          chartSeries: [
            { name: 'Q3 Baseline', values: [94.8, 95.3, 96.1] },
            { name: 'Q4 Actual', values: [97.4, 97.9, 98.2] },
          ],
          calloutTitle: 'Key Drivers',
          bullets: [
            'Automated carrier routing cut dock dwell time by 22%',
            'East Hub achieved 98.2% peak SLA adherence',
            'Central Hub turnaround dropped from 6.0 to 3.4 days',
          ],
          notes: 'Point out the consistent lift in every region.',
        },
        {
          layout: 'table',
          eyebrow: 'KPI Scorecard',
          title: 'Department Variance Summary',
          headers: ['Department', 'Q3 Baseline', 'Q4 Target', 'Q4 Actual', 'Variance'],
          rows: [
            ['Fulfillment Ops', '95.4%', '96.0%', '97.8%', '+1.8%'],
            ['Procurement', '$412,000', '$395,000', '$384,500', '-$10,500'],
            ['Enterprise Support', '4.2 hrs', '3.5 hrs', '3.1 hrs', '-0.4 hrs'],
            ['Contract Cycle', '6.0 days', '4.0 days', '3.4 days', '-0.6 days'],
          ],
          calloutTitle: 'Budget Note',
          calloutText:
            'Procurement closed $10.5k under budget while shortening vendor contract cycle times by 43%.',
          notes: 'Walk through each department row briefly before moving to next steps.',
        },
        {
          layout: 'closing',
          title: 'Priority Next Steps',
          subtitle: 'Immediate actions before peak December volume',
          bullets: [
            'Finalize Vendor MSA indemnity cap before November 28',
            'Circulate peak December regional shift roster to hub leads',
            'Distribute final Q4 board appendix metrics packet',
          ],
          notes: 'Confirm owners and deadlines with VPs before closing.',
        },
      ],
    });
    fs.writeFileSync(this.resolveSafeFilePath(fileId1), deck1.buffer);

    const deck2 = await createPptxFromSpec({
      filename: 'Product_Launch_Keynote.pptx',
      title: 'Q1 Product Launch Keynote',
      subtitle: 'Go-To-Market & Release Timeline',
      themePreset: 'midnight_executive',
      slides: [
        {
          layout: 'cover',
          eyebrow: 'Product Keynote',
          title: 'Q1 Platform Launch',
          subtitle: 'Positioning, rollout milestones, and enterprise enablement',
        },
        {
          layout: 'timeline',
          eyebrow: 'Rollout Plan',
          title: 'Three-Phase Launch Schedule',
          timeline: [
            { step: 'P1', title: 'Design Preview', detail: 'Early access with 15 design partners and telemetry audit.' },
            { step: 'P2', title: 'Public Beta', detail: 'Self-serve onboarding, migration guide, and SLA monitoring.' },
            { step: 'P3', title: 'General Release', detail: 'Global availability, press announcement, and sales kickoff.' },
          ],
        },
      ],
    });
    fs.writeFileSync(this.resolveSafeFilePath(fileId2), deck2.buffer);

    const deck3 = await createPptxFromSpec({
      filename: 'Incident_Response_Playbook.pptx',
      title: 'Incident Escalation Playbook',
      subtitle: 'Engineering & Operations · v2.1',
      themePreset: 'teal_trust',
      slides: [
        {
          layout: 'cover',
          eyebrow: 'Operations SOP',
          title: 'Incident Escalation Playbook',
          subtitle: 'Severity tiers, response SLAs, and post-incident review workflow',
        },
        {
          layout: 'table',
          eyebrow: 'SLA Matrix',
          title: 'Severity Classification',
          headers: ['Severity', 'Response SLA', 'Escalation Owner'],
          rows: [
            ['SEV-1 Critical', '15 minutes', 'On-Call Engineering Lead'],
            ['SEV-2 Major', '60 minutes', 'Service Desk Manager'],
          ],
        },
      ],
    });
    fs.writeFileSync(this.resolveSafeFilePath(fileId3), deck3.buffer);

    const att1: SlideAttachment = {
      id: fileId1,
      sessionId,
      filename: deck1.filename,
      title: 'Q4 Operations & Budget Review',
      sizeBytes: deck1.buffer.length,
      createdAt: todayIso,
      updatedAt: todayIso,
      version: 1,
      summary: '5-slide executive deck with KPI stat cards, regional bar chart, scorecard table, and speaker notes.',
      slideCount: deck1.slideCount,
      wordCount: deck1.wordCount,
      source: 'generated',
    };

    const att2: SlideAttachment = {
      id: fileId2,
      sessionId,
      filename: deck2.filename,
      title: 'Q1 Product Launch Keynote',
      sizeBytes: deck2.buffer.length,
      createdAt: yesterdayIso,
      updatedAt: yesterdayIso,
      version: 1,
      summary: '2-slide launch keynote template with phased rollout timeline.',
      slideCount: deck2.slideCount,
      wordCount: deck2.wordCount,
      source: 'uploaded',
    };

    const att3: SlideAttachment = {
      id: fileId3,
      sessionId,
      filename: deck3.filename,
      title: 'Incident Escalation Playbook',
      sizeBytes: deck3.buffer.length,
      createdAt: earlierIso,
      updatedAt: earlierIso,
      version: 1,
      summary: '2-slide incident response SLA matrix deck.',
      slideCount: deck3.slideCount,
      wordCount: deck3.wordCount,
      source: 'generated',
    };

    const userMsg: ChatMessage = {
      id: 'msg_seed_1',
      sessionId,
      role: 'user',
      content:
        'Prepare a 5-slide Q4 Operations & Budget Review presentation (.pptx) with headline KPI stat cards, a regional performance chart, a department variance table, and speaker notes.',
      createdAt: todayIso,
    };

    const assistantMsg: ChatMessage = {
      id: 'msg_seed_2',
      sessionId,
      role: 'assistant',
      content: `I have prepared **Q4_Operations_Review.pptx** with 5 structured widescreen slides: cover slide, headline KPI stat cards, a native regional comparison chart, a department variance scorecard, and priority next steps with speaker notes.\n\nClick the deck card below to inspect every slide in the PowerPoint viewer, review speaker notes, inspect OOXML, or download the \`.pptx\` file.`,
      createdAt: todayIso,
      thoughtText:
        'Structuring Q4 Operations & Budget Review as a 16:9 widescreen presentation (10" x 5.625") using the Vod Solar Amber palette.\n1. Dark cover slide with geometric visual motif.\n2. 3-card KPI highlight slide (+14.2% velocity, 97.8% dispatch, $1.85 unit savings).\n3. Native PowerPoint column chart comparing Q3 baseline vs Q4 actuals + key driver bullets.\n4. Department KPI variance table with budget takeaway callout.\n5. Closing next-steps slide with presenter notes.',
      toolSteps: [
        {
          id: 'step_seed_1',
          toolName: 'create_pptx',
          label: 'Created Q4_Operations_Review.pptx',
          status: 'finished',
          summary: `${deck1.slideCount} slides · ${deck1.wordCount} words`,
          timestamp: todayIso,
        },
      ],
      attachments: [att1],
    };

    const session: ChatSession = {
      id: sessionId,
      title: 'Q4 Operations & Budget Review',
      createdAt: todayIso,
      updatedAt: todayIso,
      messageCount: 2,
      fileCount: 1,
    };

    this.sessions = [session];
    this.files = [att1, att2, att3];
    this.messagesBySession.set(sessionId, [userMsg, assistantMsg]);
    this.indexDirty = true;
    this.dirtySessions.add(sessionId);
    await this.flush();
  }

  subscribeSse(res: Response): void {
    this.sseClients.add(res);
  }

  unsubscribeSse(res: Response): void {
    this.sseClients.delete(res);
  }

  broadcast(eventType: string, payload: unknown): void {
    const data = `event: ${eventType}\ndata: ${JSON.stringify(payload)}\n\n`;
    for (const client of this.sseClients) {
      try {
        client.write(data);
      } catch {
        this.sseClients.delete(client);
      }
    }
  }

  getWorkspaceSnapshot(): WorkspaceSnapshot {
    return {
      sessions: [...this.sessions].sort((a, b) => b.updatedAt.localeCompare(a.updatedAt)),
      files: [...this.files].sort((a, b) => b.updatedAt.localeCompare(a.updatedAt)),
    };
  }

  getSession(sessionId: string): ChatSession | undefined {
    return this.sessions.find((s) => s.id === sessionId);
  }

  getSessionMessages(sessionId: string): ChatMessage[] {
    const msgs = this.ensureSessionMessagesLoaded(sessionId);
    return [...msgs].sort((a, b) => a.createdAt.localeCompare(b.createdAt));
  }

  getSessionFiles(sessionId: string): SlideAttachment[] {
    return this.files
      .filter((f) => f.sessionId === sessionId)
      .sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
  }

  getAllFiles(): SlideAttachment[] {
    return [...this.files].sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
  }

  getFileMeta(fileId: string): SlideAttachment | undefined {
    return this.files.find((f) => f.id === fileId);
  }

  getFileBuffer(fileId: string): Buffer {
    const targetPath = this.resolveSafeFilePath(fileId);
    if (!fs.existsSync(targetPath)) {
      throw new Error('PPTX file binary not found on disk.');
    }
    return fs.readFileSync(targetPath);
  }

  async getFileBufferAsync(fileId: string): Promise<Buffer> {
    const targetPath = this.resolveSafeFilePath(fileId);
    try {
      return await fs.promises.readFile(targetPath);
    } catch {
      throw new Error('PPTX file binary not found on disk.');
    }
  }

  createSession(title: string, requestedId?: string): ChatSession {
    const cleanId = requestedId && isValidEntityId(requestedId) ? requestedId : undefined;
    if (cleanId) {
      const existing = this.sessions.find((s) => s.id === cleanId);
      if (existing) {
        return existing;
      }
    }

    const now = new Date().toISOString();
    const session: ChatSession = {
      id: cleanId || `session_${crypto.randomBytes(6).toString('hex')}`,
      title: (title || 'New Chat').trim().slice(0, 120),
      createdAt: now,
      updatedAt: now,
      messageCount: 0,
      fileCount: 0,
    };
    this.sessions.unshift(session);
    this.messagesBySession.set(session.id, []);
    this.schedulePersist({ index: true, sessionId: session.id });
    this.broadcast('workspace_updated', { kind: 'session_created', session });
    return session;
  }

  renameSessionIfDefault(sessionId: string, firstPrompt: string): void {
    const session = this.sessions.find((s) => s.id === sessionId);
    if (!session) return;
    if (session.title === 'New Chat' || session.title === 'Untitled Slide Deck') {
      const cleaned = firstPrompt.replace(/\s+/g, ' ').trim();
      session.title = cleaned.length > 52 ? `${cleaned.slice(0, 49)}...` : cleaned || 'Presentation';
      this.schedulePersist({ index: true });
      this.broadcast('workspace_updated', { kind: 'session_updated', session });
    }
  }

  deleteSession(sessionId: string): boolean {
    const idx = this.sessions.findIndex((s) => s.id === sessionId);
    if (idx === -1) return false;
    this.sessions.splice(idx, 1);
    this.messagesBySession.delete(sessionId);

    const removedFiles = this.files.filter((f) => f.sessionId === sessionId);
    this.files = this.files.filter((f) => f.sessionId !== sessionId);
    for (const f of removedFiles) {
      try {
        const p = this.resolveSafeFilePath(f.id);
        void fs.promises.unlink(p).catch(() => {});
      } catch {
        // Ignore cleanup errors
      }
    }

    this.schedulePersist({ index: true, deleteSessionId: sessionId });
    this.broadcast('workspace_updated', { kind: 'session_deleted', sessionId });
    return true;
  }

  appendMessage(
    message: Omit<ChatMessage, 'id' | 'createdAt'> & { id?: string; createdAt?: string },
  ): ChatMessage {
    const now = message.createdAt || new Date().toISOString();
    const fullMessage: ChatMessage = {
      ...message,
      id: message.id || `msg_${crypto.randomBytes(6).toString('hex')}`,
      createdAt: now,
    };

    const msgs = this.ensureSessionMessagesLoaded(message.sessionId);
    if (!msgs.some((m) => m.id === fullMessage.id)) {
      msgs.push(fullMessage);
    }

    const session = this.sessions.find((s) => s.id === message.sessionId);
    if (session) {
      session.updatedAt = now;
      session.messageCount = msgs.length;
    }

    this.schedulePersist({ index: true, sessionId: message.sessionId });
    this.broadcast('workspace_updated', { kind: 'message_added', sessionId: message.sessionId });
    return fullMessage;
  }

  deleteMessage(sessionId: string, messageId: string): void {
    const msgs = this.ensureSessionMessagesLoaded(sessionId);
    const filtered = msgs.filter((m) => m.id !== messageId);
    this.messagesBySession.set(sessionId, filtered);

    const session = this.sessions.find((s) => s.id === sessionId);
    if (session) {
      session.messageCount = filtered.length;
    }
    this.schedulePersist({ index: true, sessionId });
  }

  savePptxFile(params: {
    sessionId: string;
    filename: string;
    title: string;
    buffer: Buffer;
    summary: string;
    slideCount: number;
    wordCount: number;
    source: 'generated' | 'uploaded' | 'edited';
    requestedId?: string;
  }): SlideAttachment {
    const cleanId =
      params.requestedId && isValidEntityId(params.requestedId) ? params.requestedId : undefined;
    if (cleanId) {
      const existing = this.files.find((f) => f.id === cleanId);
      if (existing) {
        return existing;
      }
    }

    const now = new Date().toISOString();
    const safeName = sanitizePptxFilename(params.filename);
    const fileId = cleanId || `file_${crypto.randomBytes(6).toString('hex')}`;
    this.ensureStorageDirs();
    fs.writeFileSync(this.resolveSafeFilePath(fileId), params.buffer);

    const existingSameName = this.files.filter(
      (f) => f.sessionId === params.sessionId && f.filename.toLowerCase() === safeName.toLowerCase(),
    );

    const attachment: SlideAttachment = {
      id: fileId,
      sessionId: params.sessionId,
      filename: safeName,
      title: params.title || safeName.replace(/\.pptx$/i, ''),
      sizeBytes: params.buffer.length,
      createdAt: now,
      updatedAt: now,
      version: existingSameName.length + 1,
      summary: params.summary,
      slideCount: params.slideCount,
      wordCount: params.wordCount,
      source: params.source,
    };

    this.files.unshift(attachment);
    const session = this.sessions.find((s) => s.id === params.sessionId);
    if (session) {
      session.updatedAt = now;
      session.fileCount = this.files.filter((f) => f.sessionId === session.id).length;
    }

    this.schedulePersist({ index: true });
    this.broadcast('workspace_updated', { kind: 'file_created', file: attachment });
    return attachment;
  }
}

export const workspaceStore = new WorkspaceStore();
