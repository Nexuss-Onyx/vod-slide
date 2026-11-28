import {
  type Content,
  type FunctionCall,
  type FunctionDeclaration,
  GoogleGenAI,
  type Part,
  Type,
} from '@google/genai';
import type { AgentToolStep, SlideAttachment } from '../src/types/vod.ts';
import {
  addCommentToPptxBuffer,
  createPptxFromSpec,
  deleteSlideFromPptxBuffer,
  editPptxBuffer,
  inspectPptxBuffer,
  type PptxThemePresetName,
  searchPptxBuffer,
  type SlideSpecInput,
} from './pptxEngine.ts';
import { formatBytes } from './pptxUtils.ts';
import {
  buildThinkingConfigForModel,
  classifyModelError,
  extractErrorMessage,
  ModelCooldownTracker,
  type ModelSpec,
} from './modelRouter.ts';
import { workspaceStore } from './store.ts';
import { buildVodSlideSystemPrompt } from './systemPrompt.ts';

const modelCooldownTracker = new ModelCooldownTracker();

function getGeminiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    throw new Error('GEMINI_API_KEY is not configured in server secrets.');
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

const TOOL_DECLARATIONS: FunctionDeclaration[] = [
  {
    name: 'list_files',
    description:
      'List available .pptx presentations in the current session or across the workspace with file IDs, slide counts, word counts, and summaries.',
    parameters: {
      type: Type.OBJECT,
      properties: {
        includeAllSessions: {
          type: Type.BOOLEAN,
          description: 'If true, lists all presentation files ever created or attached.',
        },
      },
    },
  },
  {
    name: 'inspect_pptx',
    description:
      'Inspect a .pptx file: extracts slide dimensions, theme colors, per-slide shapes/tables/charts, speaker notes, review comments, and OOXML validation.',
    parameters: {
      type: Type.OBJECT,
      properties: {
        fileId: { type: Type.STRING, description: 'The ID of the .pptx file to inspect.' },
      },
      required: ['fileId'],
    },
  },
  {
    name: 'search_pptx',
    description:
      'Search inside a .pptx presentation across slide text, tables, and speaker notes by keyword or phrase.',
    parameters: {
      type: Type.OBJECT,
      properties: {
        fileId: { type: Type.STRING, description: 'The ID of the .pptx file to search.' },
        query: { type: Type.STRING, description: 'Search phrase or keyword.' },
      },
      required: ['fileId', 'query'],
    },
  },
  {
    name: 'create_pptx',
    description:
      'Create a polished Microsoft PowerPoint (.pptx) presentation using the under-the-hood PPTX engine with curated themes, diverse layouts, native PowerPoint charts, tables, KPI cards, and speaker notes.',
    parameters: {
      type: Type.OBJECT,
      properties: {
        filename: { type: Type.STRING, description: 'Filename ending in .pptx.' },
        title: { type: Type.STRING, description: 'Presentation title.' },
        subtitle: { type: Type.STRING, description: 'Optional subtitle or presenter line.' },
        layout: {
          type: Type.STRING,
          description: '"16x9" (default widescreen 10x5.625 in) or "wide" (13.333x7.5 in).',
        },
        themePreset: {
          type: Type.STRING,
          description:
            'One of: solar_amber, midnight_executive, warm_terracotta, forest_moss, teal_trust, charcoal_minimal.',
        },
        summary: { type: Type.STRING, description: 'Short 1-sentence summary of the presentation.' },
        slides: {
          type: Type.ARRAY,
          description: 'Ordered slide specifications.',
          items: {
            type: Type.OBJECT,
            properties: {
              layout: {
                type: Type.STRING,
                description:
                  'One of: cover, section, content, two_column, stats, cards, table, chart, timeline, closing.',
              },
              title: { type: Type.STRING, description: 'Concise slide headline.' },
              subtitle: { type: Type.STRING, description: 'Optional subheadline.' },
              eyebrow: { type: Type.STRING, description: 'Optional short section eyebrow label.' },
              body: { type: Type.STRING, description: 'Optional concise body paragraph.' },
              bullets: {
                type: Type.ARRAY,
                items: { type: Type.STRING },
                description: 'Concise bullet points for content, chart, or closing slides.',
              },
              leftTitle: { type: Type.STRING, description: 'Left column title for two_column layout.' },
              leftBullets: {
                type: Type.ARRAY,
                items: { type: Type.STRING },
                description: 'Left column bullets for two_column layout.',
              },
              rightTitle: { type: Type.STRING, description: 'Right column title for two_column layout.' },
              rightBullets: {
                type: Type.ARRAY,
                items: { type: Type.STRING },
                description: 'Right column bullets for two_column layout.',
              },
              stats: {
                type: Type.ARRAY,
                description: 'Up to 4 KPI stat cards for stats layout.',
                items: {
                  type: Type.OBJECT,
                  properties: {
                    value: { type: Type.STRING },
                    label: { type: Type.STRING },
                    delta: { type: Type.STRING },
                  },
                  required: ['value', 'label'],
                },
              },
              cards: {
                type: Type.ARRAY,
                description: 'Up to 6 structured cards for cards layout.',
                items: {
                  type: Type.OBJECT,
                  properties: {
                    title: { type: Type.STRING },
                    body: { type: Type.STRING },
                    tag: { type: Type.STRING },
                  },
                  required: ['title', 'body'],
                },
              },
              headers: {
                type: Type.ARRAY,
                items: { type: Type.STRING },
                description: 'Table header columns for table layout.',
              },
              rows: {
                type: Type.ARRAY,
                items: { type: Type.ARRAY, items: { type: Type.STRING } },
                description: 'Table data rows for table layout.',
              },
              chartType: {
                type: Type.STRING,
                description: 'One of: col, bar, line, pie, doughnut (for chart layout).',
              },
              chartTitle: { type: Type.STRING, description: 'Chart title.' },
              chartCategories: {
                type: Type.ARRAY,
                items: { type: Type.STRING },
                description: 'X-axis categories or slice labels.',
              },
              chartSeries: {
                type: Type.ARRAY,
                description: 'Data series for chart layout.',
                items: {
                  type: Type.OBJECT,
                  properties: {
                    name: { type: Type.STRING },
                    values: { type: Type.ARRAY, items: { type: Type.NUMBER } },
                    color: { type: Type.STRING },
                  },
                  required: ['name', 'values'],
                },
              },
              timeline: {
                type: Type.ARRAY,
                description: 'Up to 5 milestones for timeline layout.',
                items: {
                  type: Type.OBJECT,
                  properties: {
                    step: { type: Type.STRING },
                    title: { type: Type.STRING },
                    detail: { type: Type.STRING },
                  },
                  required: ['step', 'title', 'detail'],
                },
              },
              calloutTitle: { type: Type.STRING, description: 'Optional callout panel heading.' },
              calloutText: { type: Type.STRING, description: 'Optional callout panel takeaway.' },
              notes: { type: Type.STRING, description: 'Presenter speaker notes for this slide.' },
              darkBackground: {
                type: Type.BOOLEAN,
                description: 'Optional override to render slide on dark theme surface.',
              },
            },
            required: ['layout', 'title'],
          },
        },
      },
      required: ['filename', 'title', 'slides'],
    },
  },
  {
    name: 'edit_pptx',
    description:
      'Edit an existing .pptx presentation: perform targeted OOXML text replacements across slides (or on a specific slideIndex) and update presenter speaker notes.',
    parameters: {
      type: Type.OBJECT,
      properties: {
        fileId: { type: Type.STRING, description: 'Source .pptx file ID.' },
        newFilename: { type: Type.STRING, description: 'Optional updated filename.' },
        replacements: {
          type: Type.ARRAY,
          items: {
            type: Type.OBJECT,
            properties: {
              find: { type: Type.STRING },
              replace: { type: Type.STRING },
              slideIndex: { type: Type.NUMBER, description: 'Optional 1-based slide index to scope replacement.' },
            },
            required: ['find', 'replace'],
          },
        },
        notesUpdates: {
          type: Type.ARRAY,
          items: {
            type: Type.OBJECT,
            properties: {
              slideIndex: { type: Type.NUMBER, description: '1-based slide index.' },
              notes: { type: Type.STRING, description: 'Updated speaker notes text.' },
            },
            required: ['slideIndex', 'notes'],
          },
        },
        summary: { type: Type.STRING, description: 'Short summary of changes applied.' },
      },
      required: ['fileId'],
    },
  },
  {
    name: 'add_pptx_comment',
    description:
      'Attach a Microsoft PowerPoint review comment onto a specific slide inside ppt/comments/commentN.xml.',
    parameters: {
      type: Type.OBJECT,
      properties: {
        fileId: { type: Type.STRING, description: 'Target .pptx file ID.' },
        slideIndex: { type: Type.NUMBER, description: '1-based slide number to comment on.' },
        commentText: { type: Type.STRING, description: 'Review comment text.' },
      },
      required: ['fileId', 'slideIndex', 'commentText'],
    },
  },
  {
    name: 'delete_pptx_slide',
    description:
      'Remove a slide by 1-based slide index from a .pptx presentation.',
    parameters: {
      type: Type.OBJECT,
      properties: {
        fileId: { type: Type.STRING, description: 'Target .pptx file ID.' },
        slideIndex: { type: Type.NUMBER, description: '1-based slide number to delete.' },
      },
      required: ['fileId', 'slideIndex'],
    },
  },
];

export interface AgentStreamEvent {
  type: 'thought_delta' | 'text_delta' | 'tool_update' | 'done' | 'error';
  payload: unknown;
}

interface StreamIterationResult {
  model: ModelSpec;
  collectedModelParts: Part[];
  collectedFunctionCalls: FunctionCall[];
  turnText: string;
  thoughtDeltaText: string;
}

async function streamIterationWithFallback(params: {
  ai: GoogleGenAI;
  contents: Content[];
  systemInstruction: string;
  abortSignal?: AbortSignal;
  onEvent: (ev: AgentStreamEvent) => void;
}): Promise<StreamIterationResult> {
  const candidates = modelCooldownTracker.getOrderedCandidates();
  let lastError: unknown = null;

  for (const candidate of candidates) {
    if (params.abortSignal?.aborted) {
      throw new Error("Request aborted by client.");
    }

    const baseThinkingConfig = buildThinkingConfigForModel(candidate);
    const thinkingAttempts: Array<ReturnType<typeof buildThinkingConfigForModel>> =
      baseThinkingConfig ? [baseThinkingConfig, undefined] : [undefined];

    for (const thinkingConfig of thinkingAttempts) {
      let emittedAnyChunk = false;
      const collectedModelParts: Part[] = [];
      const collectedFunctionCalls: FunctionCall[] = [];
      let turnText = "";
      let thoughtDeltaText = "";

      try {
        const stream = await params.ai.models.generateContentStream({
          model: candidate.id,
          contents: params.contents,
          config: {
            systemInstruction: params.systemInstruction,
            ...(thinkingConfig ? { thinkingConfig } : {}),
            tools: [{ functionDeclarations: TOOL_DECLARATIONS }],
            abortSignal: params.abortSignal,
          },
        });

        for await (const chunk of stream) {
          if (params.abortSignal?.aborted) {
            break;
          }
          const candidateParts = chunk.candidates?.[0]?.content?.parts ?? [];
          for (const part of candidateParts) {
            // Preserve thoughtSignature and functionCall parts faithfully for multi-turn continuity
            if (part.functionCall) {
              emittedAnyChunk = true;
              collectedFunctionCalls.push(part.functionCall);
              collectedModelParts.push(part);
            } else if (part.thought && part.text) {
              emittedAnyChunk = true;
              thoughtDeltaText += part.text;
              params.onEvent({
                type: "thought_delta",
                payload: { delta: part.text },
              });
            } else if (part.text) {
              emittedAnyChunk = true;
              turnText += part.text;
              params.onEvent({
                type: "text_delta",
                payload: { delta: part.text },
              });
              collectedModelParts.push(part);
            } else if (part.thoughtSignature) {
              collectedModelParts.push(part);
            }
          }
        }

        if (emittedAnyChunk || collectedModelParts.length > 0 || params.abortSignal?.aborted) {
          modelCooldownTracker.clearCooldown(candidate.id);
          return {
            model: candidate,
            collectedModelParts,
            collectedFunctionCalls,
            turnText,
            thoughtDeltaText,
          };
        }

        return {
          model: candidate,
          collectedModelParts,
          collectedFunctionCalls,
          turnText,
          thoughtDeltaText,
        };
      } catch (err) {
        if (params.abortSignal?.aborted) {
          return {
            model: candidate,
            collectedModelParts,
            collectedFunctionCalls,
            turnText,
            thoughtDeltaText,
          };
        }

        if (emittedAnyChunk) {
          throw err;
        }

        lastError = err;
        const disposition = classifyModelError(err, Boolean(thinkingConfig));
        if (disposition.action === "fail_immediately") {
          throw new Error(disposition.reason);
        }
        if (disposition.action === "retry_without_thinking") {
          continue;
        }

        modelCooldownTracker.markCooldown(candidate.id, disposition.cooldownMs);
        break;
      }
    }
  }

  throw new Error(
    `All configured Gemini models failed. Last error: ${extractErrorMessage(lastError)}`,
  );
}


const VALID_THEME_PRESETS = new Set<PptxThemePresetName>([
  'solar_amber',
  'midnight_executive',
  'warm_terracotta',
  'forest_moss',
  'teal_trust',
  'charcoal_minimal',
]);

export async function runAutonomousSlideAgent(params: {
  sessionId: string;
  userPrompt: string;
  attachedFileId?: string;
  abortSignal?: AbortSignal;
  onEvent: (ev: AgentStreamEvent) => void;
}): Promise<{
  assistantText: string;
  thoughtText: string;
  toolSteps: AgentToolStep[];
  attachments: SlideAttachment[];
}> {
  const ai = getGeminiClient();
  const systemInstruction = buildVodSlideSystemPrompt();

  const historyMessages = workspaceStore.getSessionMessages(params.sessionId);
  const contents: Content[] = [];

  for (const msg of historyMessages.slice(-14)) {
    let text = msg.content;
    if (msg.attachments && msg.attachments.length > 0) {
      const fileList = msg.attachments
        .map((a) => `[PPTX: "${a.filename}", fileId="${a.id}", ${a.slideCount} slides, ${a.wordCount} words]`)
        .join(' ');
      text = `${text}\n\n${fileList}`;
    }
    contents.push({
      role: msg.role === 'user' ? 'user' : 'model',
      parts: [{ text }],
    });
  }

  let promptWithContext = params.userPrompt;
  if (params.attachedFileId) {
    const fileMeta = workspaceStore.getFileMeta(params.attachedFileId);
    if (fileMeta) {
      promptWithContext = `${params.userPrompt}\n\n[Attached PPTX deck: filename="${fileMeta.filename}", fileId="${fileMeta.id}", ${fileMeta.slideCount} slides, size=${formatBytes(fileMeta.sizeBytes)}. Inspect it with inspect_pptx before answering or editing.]`;
    }
  }

  const lastMsg = historyMessages[historyMessages.length - 1];
  if (!lastMsg || lastMsg.role !== 'user' || lastMsg.content !== params.userPrompt) {
    contents.push({ role: 'user', parts: [{ text: promptWithContext }] });
  } else if (params.attachedFileId) {
    contents[contents.length - 1] = { role: 'user', parts: [{ text: promptWithContext }] };
  }

  const toolSteps: AgentToolStep[] = [];
  const producedAttachments: SlideAttachment[] = [];
  let accumulatedThoughts = '';
  let accumulatedAssistantText = '';

  const maxIterations = 10;

  for (let iteration = 0; iteration < maxIterations; iteration++) {
    if (params.abortSignal?.aborted) break;

    const iterationResult = await streamIterationWithFallback({
      ai,
      contents,
      systemInstruction,
      abortSignal: params.abortSignal,
      onEvent: params.onEvent,
    });

    accumulatedThoughts += iterationResult.thoughtDeltaText;
    if (iterationResult.turnText) {
      accumulatedAssistantText += iterationResult.turnText;
    }

    const collectedModelParts = iterationResult.collectedModelParts;
    if (collectedModelParts.length > 0) {
      contents.push({ role: 'model', parts: collectedModelParts });
    }

    if (params.abortSignal?.aborted) {
      break;
    }

    const collectedFunctionCalls = iterationResult.collectedFunctionCalls;
    if (collectedFunctionCalls.length === 0) {
      break;
    }

    const functionResponseParts: Part[] = [];

    for (const call of collectedFunctionCalls) {
      const stepId = `step_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
      const toolName = call.name || 'tool';
      const args = (call.args ?? {}) as Record<string, unknown>;

      const labelMap: Record<string, string> = {
        list_files: 'Listing presentations',
        inspect_pptx: 'Inspecting PPTX deck',
        search_pptx: `Searching "${String(args.query || '')}"`,
        create_pptx: `Building ${String(args.filename || 'Presentation.pptx')}`,
        edit_pptx: 'Editing PPTX deck',
        add_pptx_comment: `Commenting on Slide ${String(args.slideIndex || 1)}`,
        delete_pptx_slide: `Removing Slide ${String(args.slideIndex || '')}`,
      };

      const step: AgentToolStep = {
        id: stepId,
        toolName,
        label: labelMap[toolName] || toolName,
        status: 'started',
        timestamp: new Date().toISOString(),
      };
      toolSteps.push(step);
      params.onEvent({ type: 'tool_update', payload: { ...step } });

      step.status = 'processing';
      params.onEvent({ type: 'tool_update', payload: { ...step } });

      let toolOutput: Record<string, unknown>;

      try {
        if (toolName === 'list_files') {
          const files = args.includeAllSessions
            ? workspaceStore.getAllFiles()
            : workspaceStore.getSessionFiles(params.sessionId);
          toolOutput = {
            files: files.map((f) => ({
              fileId: f.id,
              filename: f.filename,
              title: f.title,
              size: formatBytes(f.sizeBytes),
              slideCount: f.slideCount,
              wordCount: f.wordCount,
              version: f.version,
              summary: f.summary,
            })),
          };
          step.summary = `${files.length} deck(s)`;
        } else if (toolName === 'inspect_pptx') {
          const fileId = String(args.fileId || '');
          const meta = workspaceStore.getFileMeta(fileId);
          if (!meta) throw new Error(`File "${fileId}" not found.`);
          const buffer = workspaceStore.getFileBuffer(fileId);
          const inspection = await inspectPptxBuffer(buffer, meta);
          toolOutput = {
            fileId: meta.id,
            filename: meta.filename,
            slideCount: inspection.slideCount,
            wordCount: inspection.wordCount,
            tableCount: inspection.tableCount,
            chartCount: inspection.chartCount,
            theme: inspection.theme,
            slidesOutline: inspection.slides.map((s) => ({
              index: s.index,
              title: s.title,
              notes: s.notes,
              wordCount: s.wordCount,
            })),
            comments: inspection.comments,
            validation: inspection.validation,
            deckPreview: inspection.markdownPreview.slice(0, 14000),
          };
          step.summary = `${inspection.slideCount} slides · ${inspection.wordCount} words`;
        } else if (toolName === 'search_pptx') {
          const fileId = String(args.fileId || '');
          const meta = workspaceStore.getFileMeta(fileId);
          if (!meta) throw new Error(`File "${fileId}" not found.`);
          const buffer = workspaceStore.getFileBuffer(fileId);
          const found = await searchPptxBuffer(buffer, String(args.query || ''));
          toolOutput = found;
          step.summary = `${found.matches.length} match(es)`;
        } else if (toolName === 'create_pptx') {
          const slides = Array.isArray(args.slides) ? (args.slides as SlideSpecInput[]) : [];
          const requestedTheme = String(args.themePreset || 'solar_amber') as PptxThemePresetName;
          const themePreset = VALID_THEME_PRESETS.has(requestedTheme) ? requestedTheme : 'solar_amber';

          const created = await createPptxFromSpec({
            filename: String(args.filename || 'Presentation.pptx'),
            title: String(args.title || 'Presentation'),
            subtitle: args.subtitle ? String(args.subtitle) : undefined,
            layout: args.layout === 'wide' ? 'wide' : '16x9',
            themePreset,
            slides,
          });

          const saved = workspaceStore.savePptxFile({
            sessionId: params.sessionId,
            filename: created.filename,
            title: String(args.title || created.filename),
            buffer: created.buffer,
            summary: String(args.summary || `${created.slideCount}-slide presentation`),
            slideCount: created.slideCount,
            wordCount: created.wordCount,
            source: 'generated',
          });
          producedAttachments.push(saved);
          step.summary = `${created.slideCount} slides · ${formatBytes(saved.sizeBytes)}`;
          toolOutput = {
            success: true,
            fileId: saved.id,
            filename: saved.filename,
            size: formatBytes(saved.sizeBytes),
            slideCount: created.slideCount,
            wordCount: created.wordCount,
          };
        } else if (toolName === 'edit_pptx') {
          const fileId = String(args.fileId || '');
          const meta = workspaceStore.getFileMeta(fileId);
          if (!meta) throw new Error(`File "${fileId}" not found.`);
          const srcBuffer = workspaceStore.getFileBuffer(fileId);
          const edited = await editPptxBuffer(srcBuffer, {
            replacements: Array.isArray(args.replacements)
              ? (args.replacements as Array<{ find: string; replace: string; slideIndex?: number }>)
              : [],
            notesUpdates: Array.isArray(args.notesUpdates)
              ? (args.notesUpdates as Array<{ slideIndex: number; notes: string }>)
              : [],
          });

          const nextFilename = args.newFilename ? String(args.newFilename) : meta.filename;
          const saved = workspaceStore.savePptxFile({
            sessionId: params.sessionId,
            filename: nextFilename,
            title: meta.title,
            buffer: edited.buffer,
            summary: String(
              args.summary ||
                `Applied ${edited.totalReplacements} replacement(s) and ${edited.updatedNotesCount} note update(s).`,
            ),
            slideCount: edited.slideCount,
            wordCount: edited.wordCount,
            source: 'edited',
          });
          producedAttachments.push(saved);
          step.summary = `${edited.totalReplacements} edit(s) · ${edited.slideCount} slides`;
          toolOutput = {
            success: true,
            fileId: saved.id,
            filename: saved.filename,
            totalReplacements: edited.totalReplacements,
            updatedNotesCount: edited.updatedNotesCount,
            slideCount: edited.slideCount,
            wordCount: edited.wordCount,
          };
        } else if (toolName === 'add_pptx_comment') {
          const fileId = String(args.fileId || '');
          const meta = workspaceStore.getFileMeta(fileId);
          if (!meta) throw new Error(`File "${fileId}" not found.`);
          const srcBuffer = workspaceStore.getFileBuffer(fileId);
          const slideIndex = Number(args.slideIndex) || 1;
          const commented = await addCommentToPptxBuffer(
            srcBuffer,
            slideIndex,
            String(args.commentText || ''),
            'Vod Slide',
          );
          const saved = workspaceStore.savePptxFile({
            sessionId: params.sessionId,
            filename: meta.filename.includes('Commented')
              ? meta.filename
              : meta.filename.replace(/\.pptx$/i, '_Commented.pptx'),
            title: meta.title,
            buffer: commented.buffer,
            summary: `Added slide ${slideIndex} review comment #${commented.commentId}`,
            slideCount: meta.slideCount,
            wordCount: meta.wordCount,
            source: 'edited',
          });
          producedAttachments.push(saved);
          step.summary = `Slide ${slideIndex} · #${commented.commentId}`;
          toolOutput = {
            success: true,
            fileId: saved.id,
            filename: saved.filename,
            commentId: commented.commentId,
          };
        } else if (toolName === 'delete_pptx_slide') {
          const fileId = String(args.fileId || '');
          const meta = workspaceStore.getFileMeta(fileId);
          if (!meta) throw new Error(`File "${fileId}" not found.`);
          const srcBuffer = workspaceStore.getFileBuffer(fileId);
          const slideIndex = Number(args.slideIndex);
          const deleted = await deleteSlideFromPptxBuffer(srcBuffer, slideIndex);
          const saved = workspaceStore.savePptxFile({
            sessionId: params.sessionId,
            filename: meta.filename,
            title: meta.title,
            buffer: deleted.buffer,
            summary: `Removed slide ${slideIndex}; ${deleted.slideCount} slides remaining.`,
            slideCount: deleted.slideCount,
            wordCount: deleted.wordCount,
            source: 'edited',
          });
          producedAttachments.push(saved);
          step.summary = `${deleted.slideCount} slides remaining`;
          toolOutput = {
            success: true,
            fileId: saved.id,
            filename: saved.filename,
            slideCount: deleted.slideCount,
            wordCount: deleted.wordCount,
          };
        } else {
          throw new Error(`Unsupported tool "${toolName}".`);
        }

        step.status = 'finished';
      } catch (err) {
        const msg = err instanceof Error ? err.message : 'Tool error';
        step.status = 'error';
        step.summary = msg;
        toolOutput = { error: msg };
      }

      params.onEvent({ type: 'tool_update', payload: { ...step } });

      functionResponseParts.push({
        functionResponse: {
          id: call.id,
          name: toolName,
          response: toolOutput,
        },
      });
    }

    contents.push({
      role: 'user',
      parts: functionResponseParts,
    });
  }

  const finalAssistantText =
    accumulatedAssistantText.trim() ||
    (producedAttachments.length > 0
      ? `Ready: **${producedAttachments.map((f) => f.filename).join(', ')}**.`
      : 'Completed.');

  return {
    assistantText: finalAssistantText,
    thoughtText: accumulatedThoughts.trim(),
    toolSteps,
    attachments: producedAttachments,
  };
}
