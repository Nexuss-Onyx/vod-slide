import {
  ArrowDown,
  ArrowUp,
  BarChart3,
  Check,
  ChevronDown,
  ChevronRight,
  Copy,
  Layers,
  LayoutTemplate,
  Loader2,
  Paperclip,
  Plus,
  Presentation,
  RotateCcw,
  Square,
  X,
} from 'lucide-react';
import { type FormEvent, type KeyboardEvent, useEffect, useRef, useState } from 'react';
import ReactMarkdown from 'react-markdown';
import remarkGfm from 'remark-gfm';
import type {
  AgentToolStep,
  ChatMessage,
  SlideAttachment,
} from '../types/vod';
import { formatBytes, formatClockTime, readFileAsBase64 } from '../utils/format';
import { saveLocalFileBlob } from '../utils/localWorkspaceDb';
import { AttachmentPopover } from './AttachmentPopover';
import { InlineToolTiles } from './InlineToolTiles';
import { SlideAttachmentRow } from './SlideAttachmentCard';
import { ThinkingCard } from './ThinkingCard';
import { SlideDeckIcon, VodLogo } from './VodBrandMarks';

interface ChatPaneProps {
  sessionId: string;
  messages: ChatMessage[];
  allFiles: SlideAttachment[];
  activeFileId: string | null;
  isStreaming: boolean;
  liveThoughtText: string;
  liveSteps: AgentToolStep[];
  liveText: string;
  pendingFileAttachment: SlideAttachment | null;
  onClearPendingFile: () => void;
  onSelectPendingFile: (file: SlideAttachment) => void;
  onAttachUploadedFile: (file: SlideAttachment) => void;
  onSendMessage: (prompt: string) => void;
  onStopStreaming: () => void;
  onRegenerateMessage: (assistantMessageId: string) => void;
  onOpenFile: (file: SlideAttachment) => void;
  onViewAllFiles: () => void;
  onCreateNewDeck: () => void;
}

const STARTER_PROMPTS = [
  {
    title: 'Executive Briefing',
    summary: 'Cover, key metrics, chart & next steps',
    icon: Presentation,
    prompt:
      'Create an Executive Q1 Board Presentation (.pptx) with a dark cover slide, headline KPI stat cards, regional revenue chart, and strategic roadmap timeline.',
  },
  {
    title: 'Product Launch',
    summary: 'Positioning cards, timeline & comparison',
    icon: LayoutTemplate,
    prompt:
      'Build a 6-slide Product Launch Keynote (.pptx) with positioning cards, phased rollout timeline, feature comparison table, and speaker notes.',
  },
  {
    title: 'Sales Pitch',
    summary: 'Value highlights, pricing tiers & CTA',
    icon: BarChart3,
    prompt:
      'Create an Enterprise Sales Pitch & Pricing deck (.pptx) covering uptime KPIs, tiered pricing table, implementation timeline, and closing call to action.',
  },
  {
    title: 'Ops Review',
    summary: 'Performance chart, scorecard & priorities',
    icon: Layers,
    prompt:
      'Generate a Quarterly Operations Review presentation (.pptx) with fulfillment performance bar chart, department SLA scorecard table, and next-step priorities.',
  },
];

export function ChatPane({
  sessionId,
  messages,
  allFiles,
  activeFileId,
  isStreaming,
  liveThoughtText,
  liveSteps,
  liveText,
  pendingFileAttachment,
  onClearPendingFile,
  onSelectPendingFile,
  onAttachUploadedFile,
  onSendMessage,
  onStopStreaming,
  onRegenerateMessage,
  onOpenFile,
  onViewAllFiles,
  onCreateNewDeck,
}: ChatPaneProps) {
  const [input, setInput] = useState('');
  const [isAttachmentMenuOpen, setIsAttachmentMenuOpen] = useState(false);
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [isUploading, setIsUploading] = useState(false);
  const [showScrollBottom, setShowScrollBottom] = useState(false);
  const [copiedId, setCopiedId] = useState<string | null>(null);
  const [expandedDetailIds, setExpandedDetailIds] = useState<Record<string, boolean>>({});

  const toggleMessageDetails = (id: string) => {
    setExpandedDetailIds((prev) => ({ ...prev, [id]: !prev[id] }));
  };

  const scrollContainerRef = useRef<HTMLDivElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const textareaRef = useRef<HTMLTextAreaElement>(null);

  const scrollToBottom = (smooth = true) => {
    const el = scrollContainerRef.current;
    if (!el) return;
    el.scrollTo({
      top: el.scrollHeight,
      behavior: smooth ? 'smooth' : 'auto',
    });
  };

  useEffect(() => {
    scrollToBottom(false);
  }, [sessionId]);

  useEffect(() => {
    const el = scrollContainerRef.current;
    if (!el) return;
    const distanceFromBottom = el.scrollHeight - el.scrollTop - el.clientHeight;
    if (distanceFromBottom < 260) {
      scrollToBottom(true);
    }
  }, [messages.length, liveText, liveThoughtText, liveSteps.length]);

  const handleScroll = () => {
    const el = scrollContainerRef.current;
    if (!el) return;
    const distanceFromBottom = el.scrollHeight - el.scrollTop - el.clientHeight;
    setShowScrollBottom(distanceFromBottom > 140);
  };

  const handleSubmit = (e?: FormEvent) => {
    if (e) e.preventDefault();
    const trimmed = input.trim();
    if (!trimmed || isStreaming) return;
    setInput('');
    onSendMessage(trimmed);
  };

  const handleKeyDown = (e: KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      handleSubmit();
    }
  };

  const handleCopy = async (id: string, text: string) => {
    try {
      await navigator.clipboard.writeText(text);
      setCopiedId(id);
      setTimeout(() => setCopiedId((curr) => (curr === id ? null : curr)), 1500);
    } catch {
      // Ignore clipboard failures
    }
  };

  const handleFileSelected = async (file: File | undefined) => {
    if (!file) return;
    setUploadError(null);
    const lowerName = file.name.toLowerCase();
    if (!lowerName.endsWith('.pptx') && !lowerName.endsWith('.potx')) {
      setUploadError('Please select a supported .pptx or .potx PowerPoint presentation file.');
      return;
    }

    setIsUploading(true);
    try {
      const [base64Data, arrayBuffer] = await Promise.all([
        readFileAsBase64(file),
        file.arrayBuffer(),
      ]);
      const res = await fetch('/api/files/upload', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          sessionId,
          filename: file.name,
          base64Data,
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data.error || 'Upload failed.');
      }
      await saveLocalFileBlob(data.file.id, arrayBuffer, data.inspection);
      onAttachUploadedFile(data.file);
      setIsAttachmentMenuOpen(false);
      textareaRef.current?.focus();
    } catch (err) {
      setUploadError(err instanceof Error ? err.message : 'Failed to upload presentation.');
    } finally {
      setIsUploading(false);
      if (fileInputRef.current) fileInputRef.current.value = '';
    }
  };

  return (
    <section
      aria-label="Vod Slide Chat"
      className="flex-1 flex flex-col min-w-0 bg-[#FAF8F6] relative"
    >
      <div
        ref={scrollContainerRef}
        onScroll={handleScroll}
        className="flex-1 overflow-y-auto px-3 sm:px-6 py-4 sm:py-6"
      >
        <div className="max-w-3xl mx-auto space-y-5 sm:space-y-6">
          {messages.length === 0 && !isStreaming && (
            <div className="py-6 sm:py-12">
              <h1 className="font-display text-2xl sm:text-3xl font-bold text-[#1E1935] tracking-tight text-balance">
                What presentation would you like to make?
              </h1>
              <p className="mt-2 text-sm text-[#5C5368] max-w-lg leading-relaxed">
                Describe a topic or attach a PowerPoint file to create, edit, and present slides.
              </p>

              <div className="mt-6 sm:mt-7 grid grid-cols-1 sm:grid-cols-2 gap-3">
                {STARTER_PROMPTS.map((item) => {
                  const Icon = item.icon;
                  return (
                    <button
                      key={item.title}
                      type="button"
                      onClick={() => onSendMessage(item.prompt)}
                      className="group p-3.5 rounded-xl border border-[#E7DFD6] bg-white hover:border-[#EA580C] hover:bg-[#FFF3E8]/55 text-left transition-all cursor-pointer shadow-[0_1px_2px_rgba(46,34,82,0.03)] focus-visible:outline-2 focus-visible:outline-[#EA580C]"
                    >
                      <div className="flex items-center gap-3">
                        <span className="w-8 h-8 rounded-lg bg-[#FFF3E8] text-[#EA580C] flex items-center justify-center shrink-0">
                          <Icon className="w-4 h-4" />
                        </span>
                        <div className="min-w-0">
                          <div className="text-sm font-semibold text-[#1E1935] group-hover:text-[#C2410C]">
                            {item.title}
                          </div>
                          <div className="text-xs text-[#5C5368] truncate">{item.summary}</div>
                        </div>
                      </div>
                    </button>
                  );
                })}
              </div>

              <div className="mt-5">
                <button
                  type="button"
                  onClick={onCreateNewDeck}
                  className="inline-flex items-center gap-2 px-3.5 py-2 rounded-lg bg-white border border-[#D6C9BA] hover:border-[#EA580C] hover:bg-[#FFF3E8]/70 text-xs font-semibold text-[#2E2252] hover:text-[#C2410C] transition-colors cursor-pointer"
                >
                  <Plus className="w-3.5 h-3.5 text-[#EA580C]" />
                  <span>New Blank or Template Deck</span>
                </button>
              </div>
            </div>
          )}

          {messages.map((msg) => {
            if (msg.role === 'user') {
              return (
                <div key={msg.id} className="flex flex-col items-end">
                  <div className="max-w-[92%] sm:max-w-xl rounded-xl border border-[#FDBA74] bg-[#FFF3E8]/80 px-3.5 sm:px-4 py-2.5 sm:py-3 text-[14.5px] sm:text-[15px] leading-relaxed text-[#1E1935] break-words">
                    <p className="whitespace-pre-wrap">{msg.content}</p>
                    {msg.attachments && msg.attachments.length > 0 && (
                      <div className="mt-2.5 flex flex-wrap gap-2">
                        {msg.attachments.map((att) => (
                          <button
                            key={att.id}
                            type="button"
                            onClick={() => onOpenFile(att)}
                            className="max-w-full inline-flex items-center gap-2 rounded-lg bg-white border border-[#FDBA74] px-2.5 py-1.5 text-xs font-medium text-[#1E1935] hover:border-[#EA580C] cursor-pointer"
                          >
                            <Presentation className="w-3.5 h-3.5 text-[#EA580C] shrink-0" />
                            <span className="truncate">{att.filename}</span>
                            <span className="text-[#5C5368] font-mono-tabular shrink-0">
                              {att.slideCount}s · {formatBytes(att.sizeBytes)}
                            </span>
                          </button>
                        ))}
                      </div>
                    )}
                    <div className="mt-2 text-right text-[11px] text-[#5C5368] font-mono-tabular whitespace-nowrap">
                      You · {formatClockTime(msg.createdAt)}
                    </div>
                  </div>
                </div>
              );
            }

            return (
              <article key={msg.id} className="flex items-start gap-2.5 sm:gap-3">
                <div
                  aria-hidden="true"
                  className="hidden sm:flex w-9 h-9 rounded-xl bg-white border border-[#E7DFD6] items-center justify-center shrink-0 mt-0.5 shadow-[0_1px_3px_rgba(46,34,82,0.06)]"
                >
                  <VodLogo className="w-5 h-5" />
                </div>

                <div className="flex-1 min-w-0 rounded-xl bg-white border border-[#E7DFD6] px-3.5 py-3 sm:px-5 sm:py-4 shadow-[0_1px_3px_rgba(46,34,82,0.04)]">
                  {(msg.thoughtText || (msg.toolSteps && msg.toolSteps.length > 0)) && (
                    <div className="mb-2.5">
                      <button
                        type="button"
                        aria-expanded={Boolean(expandedDetailIds[msg.id])}
                        onClick={() => toggleMessageDetails(msg.id)}
                        className="inline-flex items-center gap-1 text-xs font-medium text-[#5C5368] hover:text-[#C2410C] transition-colors cursor-pointer"
                      >
                        {expandedDetailIds[msg.id] ? (
                          <ChevronDown className="w-3.5 h-3.5" />
                        ) : (
                          <ChevronRight className="w-3.5 h-3.5" />
                        )}
                        <span>
                          {expandedDetailIds[msg.id]
                            ? 'Hide steps'
                            : msg.toolSteps && msg.toolSteps.length > 0
                              ? `Show ${msg.toolSteps.length} step${msg.toolSteps.length === 1 ? '' : 's'}`
                              : 'Show reasoning'}
                        </span>
                      </button>

                      {expandedDetailIds[msg.id] && (
                        <div className="mt-2 pt-2 border-t border-[#F3EFEA] space-y-2">
                          {msg.toolSteps && msg.toolSteps.length > 0 && (
                            <div className="flex flex-wrap gap-1.5">
                              {msg.toolSteps.map((step) => (
                                <span
                                  key={step.id}
                                  className="inline-flex items-center gap-1.5 px-2 py-1 rounded-md bg-[#FAF8F6] border border-[#E7DFD6] text-[11px] text-[#1E1935]"
                                >
                                  <Check className="w-3 h-3 text-[#16A34A] shrink-0" />
                                  <span className="font-medium">{step.label}</span>
                                  {step.summary && (
                                    <span className="text-[#5C5368]">· {step.summary}</span>
                                  )}
                                </span>
                              ))}
                            </div>
                          )}
                          {msg.thoughtText && (
                            <p className="rounded-lg bg-[#FAF8F6] border border-[#E7DFD6] px-3 py-2 text-xs leading-relaxed text-[#5C5368] whitespace-pre-wrap">
                              {msg.thoughtText}
                            </p>
                          )}
                        </div>
                      )}
                    </div>
                  )}

                  <div className="text-[14.5px] sm:text-[15px] leading-[1.65] text-[#1E1935] space-y-2.5 break-words [&_p]:my-1.5 [&_ul]:list-disc [&_ul]:pl-5 [&_ol]:list-decimal [&_ol]:pl-5 [&_li]:my-1 [&_strong]:font-semibold [&_code]:font-mono-tabular [&_code]:text-[13px] [&_code]:bg-[#FAF8F6] [&_code]:border [&_code]:border-[#E7DFD6] [&_code]:px-1.5 [&_code]:py-0.5 [&_code]:rounded [&_h1]:text-lg [&_h1]:font-bold [&_h2]:text-base [&_h2]:font-semibold [&_table]:block [&_table]:overflow-x-auto [&_table]:w-full [&_table]:border-collapse [&_th]:bg-[#F3EFEA] [&_th]:text-left [&_th]:px-3 [&_th]:py-2 [&_th]:text-xs [&_th]:font-semibold [&_td]:border-t [&_td]:border-[#E7DFD6] [&_td]:px-3 [&_td]:py-2 [&_td]:text-xs">
                    <ReactMarkdown remarkPlugins={[remarkGfm]}>{msg.content}</ReactMarkdown>
                  </div>

                  {msg.error && (
                    <div className="mt-3 rounded-lg border border-red-200 bg-red-50 px-3.5 py-2 text-xs text-red-700">
                      {msg.error}
                    </div>
                  )}

                  {msg.attachments && msg.attachments.length > 0 && (
                    <SlideAttachmentRow
                      attachments={msg.attachments}
                      activeFileId={activeFileId}
                      onOpenFile={onOpenFile}
                      onViewAllFiles={onViewAllFiles}
                    />
                  )}

                  <div className="mt-4 pt-2.5 border-t border-[#F3EFEA] flex items-center justify-between gap-3 text-[11px] text-[#5C5368]">
                    <span className="font-mono-tabular whitespace-nowrap">
                      Vod Slide · {formatClockTime(msg.createdAt)}
                    </span>

                    <div className="flex items-center gap-3 shrink-0">
                      <button
                        type="button"
                        onClick={() => handleCopy(msg.id, msg.content)}
                        className="inline-flex items-center gap-1 hover:text-[#EA580C] transition-colors cursor-pointer whitespace-nowrap"
                      >
                        {copiedId === msg.id ? (
                          <Check className="w-3.5 h-3.5 text-[#16A34A]" />
                        ) : (
                          <Copy className="w-3.5 h-3.5" />
                        )}
                        <span>{copiedId === msg.id ? 'Copied' : 'Copy'}</span>
                      </button>

                      <button
                        type="button"
                        disabled={isStreaming}
                        onClick={() => onRegenerateMessage(msg.id)}
                        className="inline-flex items-center gap-1 hover:text-[#EA580C] transition-colors cursor-pointer disabled:opacity-40 whitespace-nowrap"
                      >
                        <RotateCcw className="w-3.5 h-3.5" />
                        <span>Regenerate</span>
                      </button>
                    </div>
                  </div>
                </div>
              </article>
            );
          })}

          {isStreaming && (
            <div className="flex items-start gap-2.5 sm:gap-3" aria-live="polite">
              <div
                aria-hidden="true"
                className="hidden sm:flex w-9 h-9 rounded-xl bg-white border border-[#E7DFD6] items-center justify-center shrink-0 mt-0.5"
              >
                <Loader2 className="w-4 h-4 animate-spin text-[#EA580C]" />
              </div>

              <div className="flex-1 min-w-0 rounded-xl bg-white border border-[#E7DFD6] px-3.5 py-3 sm:px-5 sm:py-4 shadow-[0_1px_3px_rgba(46,34,82,0.04)]">
                <ThinkingCard
                  thoughtText={liveThoughtText}
                  isStreaming={!liveText && liveSteps.length === 0}
                />

                <InlineToolTiles steps={liveSteps} isTurnActive={true} />

                {liveText ? (
                  <div className="text-[15px] leading-[1.65] text-[#1E1935] space-y-2.5 [&_p]:my-1.5 [&_ul]:list-disc [&_ul]:pl-5 [&_ol]:list-decimal [&_ol]:pl-5 [&_li]:my-1 [&_strong]:font-semibold">
                    <ReactMarkdown remarkPlugins={[remarkGfm]}>{liveText}</ReactMarkdown>
                    <span
                      aria-hidden="true"
                      className="inline-block w-1.5 h-4 align-middle bg-[#EA580C] animate-pulse rounded-xs"
                    />
                  </div>
                ) : (
                  !liveThoughtText &&
                  liveSteps.length === 0 && (
                    <div className="text-xs text-[#5C5368]">Thinking...</div>
                  )
                )}
              </div>
            </div>
          )}
        </div>
      </div>

      {showScrollBottom && (
        <button
          type="button"
          onClick={() => scrollToBottom(true)}
          aria-label="Scroll to latest message"
          className="absolute right-4 sm:right-6 bottom-24 sm:bottom-28 z-20 w-10 h-10 rounded-full bg-white border border-[#E7DFD6] shadow-[0_4px_14px_rgba(46,34,82,0.12)] flex items-center justify-center text-[#2E2252] hover:text-[#EA580C] hover:border-[#EA580C] transition-colors cursor-pointer"
        >
          <ArrowDown className="w-4 h-4" />
        </button>
      )}

      <div className="bg-[#FAF8F6] px-3 sm:px-6 pb-3 sm:pb-4 pt-2 shrink-0">
        <form onSubmit={handleSubmit} className="max-w-3xl mx-auto relative">
          <AttachmentPopover
            isOpen={isAttachmentMenuOpen}
            files={allFiles}
            isUploading={isUploading}
            uploadError={uploadError}
            onClose={() => setIsAttachmentMenuOpen(false)}
            onTriggerUpload={() => fileInputRef.current?.click()}
            onCreateNewDeck={onCreateNewDeck}
            onSelectFileToAttach={(file) => onSelectPendingFile(file)}
            onPreviewFile={(file) => onOpenFile(file)}
          />

          <input
            ref={fileInputRef}
            type="file"
            accept=".pptx,.potx"
            className="hidden"
            onChange={(e) => handleFileSelected(e.target.files?.[0])}
          />

          {pendingFileAttachment && (
            <div className="mb-2 max-w-full inline-flex items-center gap-2 rounded-lg border border-[#FDBA74] bg-white px-3 py-1.5 text-xs text-[#1E1935] shadow-xs">
              <SlideDeckIcon className="w-5 h-5 shrink-0" />
              <span className="font-medium truncate">{pendingFileAttachment.filename}</span>
              <span className="text-[#5C5368] font-mono-tabular shrink-0">
                {pendingFileAttachment.slideCount}s · {formatBytes(pendingFileAttachment.sizeBytes)}
              </span>
              <button
                type="button"
                onClick={onClearPendingFile}
                aria-label={`Remove ${pendingFileAttachment.filename}`}
                className="ml-0.5 text-[#5C5368] hover:text-[#2E2252] cursor-pointer shrink-0"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            </div>
          )}

          <div className="rounded-xl border border-[#D6C9BA] bg-white shadow-[0_2px_10px_rgba(46,34,82,0.05)] focus-within:border-[#EA580C] focus-within:ring-2 focus-within:ring-[#EA580C]/15 transition-all flex items-end gap-2 px-3 py-2.5">
            <button
              type="button"
              data-attachment-trigger="true"
              aria-label="Attachments"
              aria-expanded={isAttachmentMenuOpen}
              disabled={isStreaming}
              onClick={() => setIsAttachmentMenuOpen((v) => !v)}
              className={`w-9 h-9 rounded-lg flex items-center justify-center transition-colors cursor-pointer shrink-0 disabled:opacity-50 ${
                isAttachmentMenuOpen
                  ? 'bg-[#FFF3E8] text-[#EA580C]'
                  : 'text-[#5C5368] hover:text-[#EA580C] hover:bg-[#FFF3E8]/70'
              }`}
            >
              <Paperclip className="w-4 h-4" />
            </button>

            <label htmlFor="vod-chat-input" className="sr-only">
              Message Vod Slide
            </label>
            <textarea
              id="vod-chat-input"
              ref={textareaRef}
              rows={1}
              value={input}
              onChange={(e) => setInput(e.target.value)}
              onKeyDown={handleKeyDown}
              placeholder="Message Vod Slide..."
              className="flex-1 resize-none bg-transparent py-2 text-sm text-[#1E1935] placeholder:text-[#7A6F85] focus:outline-none max-h-36"
            />

            {isStreaming ? (
              <button
                type="button"
                aria-label="Stop generating"
                onClick={onStopStreaming}
                className="w-9 h-9 rounded-lg bg-[#EA580C] hover:bg-[#C2410C] text-white flex items-center justify-center transition-colors cursor-pointer shrink-0"
              >
                <Square className="w-3.5 h-3.5 fill-current" />
              </button>
            ) : (
              <button
                type="submit"
                aria-label="Send message"
                disabled={!input.trim()}
                className="w-9 h-9 rounded-lg bg-[#EA580C] hover:bg-[#C2410C] disabled:bg-[#EFE9E2] disabled:text-[#A0968C] text-white flex items-center justify-center transition-colors cursor-pointer shrink-0"
              >
                <ArrowUp className="w-4 h-4" />
              </button>
            )}
          </div>
        </form>
      </div>
    </section>
  );
}
