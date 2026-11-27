import {
  ArrowLeft,
  ArrowRight,
  Check,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  CopyPlus,
  Download,
  FileText,
  Loader2,
  Maximize2,
  MessageSquare,
  Minimize2,
  MoreHorizontal,
  Palette,
  Pencil,
  Play,
  Plus,
  Presentation,
  Search,
  Send,
  SlidersHorizontal,
  Trash2,
  X,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { type FormEvent, useEffect, useMemo, useRef, useState } from 'react';
import type {
  PptxInspection,
  PptxThemePreset,
  SlideAttachment,
  SlideViewerMode,
} from '../types/vod';
import { downloadPptxFile } from '../utils/downloadPptx';
import { formatBytes } from '../utils/format';
import { loadLocalFileBlob, prefetchFileToLocalCache, saveLocalFileBlob } from '../utils/localWorkspaceDb';
import { computeResponsiveStageWidth } from '../utils/responsiveStage';
import { SlideCanvas } from './SlideCanvas';
import { SlideshowModal } from './SlideshowModal';
import { SlideDeckIcon } from './VodBrandMarks';

interface SlideViewerPaneProps {
  file: SlideAttachment;
  onClose: () => void;
  onAskToEdit: (file: SlideAttachment) => void;
  onFileUpdated: (nextFile: SlideAttachment, nextInspection: PptxInspection) => void;
}

type AddSlideLayout =
  | 'content'
  | 'stats'
  | 'two_column'
  | 'cards'
  | 'table'
  | 'chart'
  | 'timeline'
  | 'section'
  | 'closing';

const DEFAULT_THEMES: PptxThemePreset[] = [
  { id: 'solar_amber', name: 'Vod Solar Amber', primary: 'EA580C', secondary: '2E2252', accent: 'FB923C', darkBg: '231B3D', surface: 'FFF7F0' },
  { id: 'midnight_executive', name: 'Midnight Executive', primary: '1E2761', secondary: '334155', accent: '3B82F6', darkBg: '151C48', surface: 'F1F5F9' },
  { id: 'warm_terracotta', name: 'Warm Terracotta', primary: 'B85042', secondary: '3D4B41', accent: 'D97757', darkBg: '2D2422', surface: 'F7F3EF' },
  { id: 'forest_moss', name: 'Forest & Moss', primary: '2C5F2D', secondary: '4A7C59', accent: '84A94C', darkBg: '1C3A1E', surface: 'F3F7F2' },
  { id: 'teal_trust', name: 'Teal Trust', primary: '028090', secondary: '05668D', accent: '00A896', darkBg: '0B3948', surface: 'F0F9FA' },
  { id: 'charcoal_minimal', name: 'Charcoal Minimal', primary: '36454F', secondary: '212121', accent: 'EA580C', darkBg: '1F2429', surface: 'F4F5F6' },
];

export function SlideViewerPane({
  file,
  onClose,
  onAskToEdit,
  onFileUpdated,
}: SlideViewerPaneProps) {
  const [mode, setMode] = useState<SlideViewerMode>('slides');
  const [isExpanded, setIsExpanded] = useState(false);
  const [isLoadingDeck, setIsLoadingDeck] = useState(true);
  const [isMutating, setIsMutating] = useState(false);
  const [isDownloading, setIsDownloading] = useState(false);
  const [studioStatus, setStudioStatus] = useState<string | null>(null);
  const [renderError, setRenderError] = useState<string | null>(null);
  const [inspection, setInspection] = useState<PptxInspection | null>(null);
  const [activeSlideIdx, setActiveSlideIdx] = useState(0);
  const [zoomFactor, setZoomFactor] = useState<'fit' | number>('fit');
  const [containerSize, setContainerSize] = useState({ width: 520, height: 480 });
  const [selectedXmlPart, setSelectedXmlPart] = useState<string>('presentation');
  const [themes, setThemes] = useState<PptxThemePreset[]>(DEFAULT_THEMES);

  // Progressive disclosure UI states
  const [isToolsOpen, setIsToolsOpen] = useState(false);
  const [isNotesOpen, setIsNotesOpen] = useState(false);
  const [isMoreMenuOpen, setIsMoreMenuOpen] = useState(false);
  const [isSlideshowOpen, setIsSlideshowOpen] = useState(false);
  const [isEditingNotes, setIsEditingNotes] = useState(false);
  const [notesDraft, setNotesDraft] = useState('');
  const [isInlineTextMode, setIsInlineTextMode] = useState(false);
  const [selectedTextOriginal, setSelectedTextOriginal] = useState<string | null>(null);
  const [inlineTextDraft, setInlineTextDraft] = useState('');

  // Add slide drawer state
  const [isAddSlideOpen, setIsAddSlideOpen] = useState(false);
  const [newSlideLayout, setNewSlideLayout] = useState<AddSlideLayout>('content');
  const [newSlideTitle, setNewSlideTitle] = useState('');
  const [newSlideSubtitle, setNewSlideSubtitle] = useState('');
  const [newSlideItems, setNewSlideItems] = useState('');
  const [newSlideNotes, setNewSlideNotes] = useState('');

  // Search state
  const [searchQuery, setSearchQuery] = useState('');
  const [searchMatches, setSearchMatches] = useState<
    Array<{ slideIndex: number; slideTitle: string; excerpt: string }>
  >([]);
  const [isSearching, setIsSearching] = useState(false);

  // Add comment state
  const [commentSlideIndex, setCommentSlideIndex] = useState(1);
  const [commentText, setCommentText] = useState('');

  const stageHostRef = useRef<HTMLDivElement>(null);
  const moreMenuRef = useRef<HTMLDivElement>(null);
  const lastDeckLineageRef = useRef<string>('');
  const lastMutatedIdRef = useRef<string>('');

  useEffect(() => {
    if (!isMoreMenuOpen) return;
    const handleOutside = (event: MouseEvent) => {
      if (moreMenuRef.current && !moreMenuRef.current.contains(event.target as Node)) {
        setIsMoreMenuOpen(false);
      }
    };
    const handleEscape = (event: globalThis.KeyboardEvent) => {
      if (event.key === 'Escape') setIsMoreMenuOpen(false);
    };
    document.addEventListener('mousedown', handleOutside);
    document.addEventListener('keydown', handleEscape);
    return () => {
      document.removeEventListener('mousedown', handleOutside);
      document.removeEventListener('keydown', handleEscape);
    };
  }, [isMoreMenuOpen]);

  useEffect(() => {
    fetch('/api/pptx/themes')
      .then((r) => (r.ok ? r.json() : null))
      .then((data: { themes?: PptxThemePreset[] } | null) => {
        if (data?.themes && data.themes.length > 0) {
          setThemes(data.themes);
        }
      })
      .catch(() => {
        // Keep default presets
      });
  }, []);

  useEffect(() => {
    const el = stageHostRef.current;
    if (!el) return;
    const measure = () => {
      setContainerSize({
        width: el.clientWidth,
        height: el.clientHeight,
      });
    };
    measure();
    window.addEventListener('resize', measure);
    let observer: ResizeObserver | null = null;
    if (typeof ResizeObserver !== 'undefined') {
      observer = new ResizeObserver(measure);
      observer.observe(el);
    }
    return () => {
      window.removeEventListener('resize', measure);
      observer?.disconnect();
    };
  }, [isExpanded, mode, isAddSlideOpen, isToolsOpen, isNotesOpen, inspection?.slideCount]);

  useEffect(() => {
    let cancelled = false;
    const deckLineage = `${file.sessionId}:${file.filename}`;
    const isNewDeck = lastDeckLineageRef.current !== deckLineage;
    lastDeckLineageRef.current = deckLineage;

    if (isNewDeck) {
      setActiveSlideIdx(0);
      setSelectedXmlPart('presentation');
      setSearchQuery('');
      setSearchMatches([]);
    }

    setIsEditingNotes(false);
    setSelectedTextOriginal(null);

    if (lastMutatedIdRef.current === file.id) {
      setIsLoadingDeck(false);
      return;
    }

    async function loadPresentation() {
      setIsLoadingDeck(true);
      setRenderError(null);
      try {
        const cached = await loadLocalFileBlob(file.id);
        let resolvedInspection = cached?.inspection ?? null;
        let arrayBuffer = cached?.buffer;

        if (!resolvedInspection) {
          const [binRes, inspectRes] = await Promise.all([
            arrayBuffer && arrayBuffer.byteLength > 0
              ? Promise.resolve(null)
              : fetch(`/api/files/${encodeURIComponent(file.id)}/download?inline=1`),
            fetch(`/api/files/${encodeURIComponent(file.id)}/inspect`),
          ]);

          if (binRes && binRes.ok) {
            arrayBuffer = await binRes.arrayBuffer();
          }
          if (!inspectRes.ok) {
            throw new Error('Could not inspect PowerPoint deck.');
          }
          resolvedInspection = (await inspectRes.json()) as PptxInspection;
          if (arrayBuffer && arrayBuffer.byteLength >= 22) {
            void saveLocalFileBlob(file.id, arrayBuffer, resolvedInspection);
          }
        } else if (!arrayBuffer || arrayBuffer.byteLength < 22) {
          void prefetchFileToLocalCache(file.id);
        }

        if (!cancelled && resolvedInspection) {
          setInspection(resolvedInspection);
        }
      } catch (err) {
        if (!cancelled) {
          setRenderError(err instanceof Error ? err.message : 'Failed to render PowerPoint deck.');
        }
      } finally {
        if (!cancelled) setIsLoadingDeck(false);
      }
    }

    void loadPresentation();
    return () => {
      cancelled = true;
    };
  }, [file.id, file.version, file.updatedAt, file.sessionId, file.filename]);

  const slides = inspection?.slides ?? [];
  const safeSlideIdx = Math.min(activeSlideIdx, Math.max(0, slides.length - 1));
  const activeSlide = slides[safeSlideIdx];

  useEffect(() => {
    if (activeSlide) {
      setCommentSlideIndex(activeSlide.index);
    }
  }, [activeSlide?.index]);

  const activeThemeId = useMemo(() => {
    if (!inspection?.theme?.name) return 'solar_amber';
    const match = themes.find(
      (t) => t.name.toLowerCase() === inspection.theme.name.toLowerCase(),
    );
    return match?.id || 'solar_amber';
  }, [inspection?.theme?.name, themes]);

  const fitWidthPx = useMemo(() => {
    return computeResponsiveStageWidth({
      containerWidth: containerSize.width,
      containerHeight: containerSize.height,
      slideWidthIn: inspection?.slideWidthIn || 10,
      slideHeightIn: inspection?.slideHeightIn || 5.625,
      isExpanded,
      zoomFactor,
      reserveHeightPx: isNotesOpen ? 104 : 18,
    });
  }, [
    containerSize.width,
    containerSize.height,
    inspection?.slideWidthIn,
    inspection?.slideHeightIn,
    isExpanded,
    zoomFactor,
    isNotesOpen,
  ]);

  const displayedXml = useMemo(() => {
    if (!inspection) return 'Loading OOXML...';
    if (selectedXmlPart === 'presentation') return inspection.presentationXml || 'Unavailable';
    const found = inspection.slides.find((s) => s.partName === selectedXmlPart);
    return found?.xml || inspection.presentationXml;
  }, [inspection, selectedXmlPart]);

  const slideComments = useMemo(
    () => (inspection?.comments ?? []).filter((c) => c.slideIndex === (activeSlide?.index ?? -1)),
    [inspection?.comments, activeSlide?.index],
  );

  const showTransientStatus = (msg: string) => {
    setStudioStatus(msg);
    setTimeout(() => {
      setStudioStatus((curr) => (curr === msg ? null : curr));
    }, 2600);
  };

  const applyStudioMutation = async (
    payload: Record<string, unknown>,
    statusMessage: string,
    desiredSlideIdx?: number,
  ) => {
    if (isMutating) return;
    setIsMutating(true);
    setRenderError(null);
    try {
      const res = await fetch(`/api/files/${encodeURIComponent(file.id)}/edit`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload),
      });
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data.error || 'Failed to update presentation.');
      }

      const nextFile = data.file as SlideAttachment;
      const nextInspection = data.inspection as PptxInspection;
      lastMutatedIdRef.current = nextFile.id;
      setInspection(nextInspection);

      if (typeof desiredSlideIdx === 'number') {
        setActiveSlideIdx(Math.max(0, Math.min(nextInspection.slides.length - 1, desiredSlideIdx)));
      } else if (typeof data.targetSlideIndex === 'number') {
        setActiveSlideIdx(
          Math.max(0, Math.min(nextInspection.slides.length - 1, data.targetSlideIndex - 1)),
        );
      }

      onFileUpdated(nextFile, nextInspection);
      showTransientStatus(statusMessage);
    } catch (err) {
      setRenderError(err instanceof Error ? err.message : 'Slide engine edit failed.');
    } finally {
      setIsMutating(false);
    }
  };

  const handleSaveNotes = async () => {
    if (!activeSlide) return;
    await applyStudioMutation(
      {
        notesUpdates: [{ slideIndex: activeSlide.index, notes: notesDraft }],
        summary: `Updated speaker notes on Slide ${activeSlide.index}`,
      },
      `Saved notes on Slide ${activeSlide.index}`,
      safeSlideIdx,
    );
    setIsEditingNotes(false);
  };

  const handleApplyInlineText = async (e: FormEvent) => {
    e.preventDefault();
    if (!activeSlide || !selectedTextOriginal || !inlineTextDraft.trim()) return;
    await applyStudioMutation(
      {
        replacements: [
          {
            find: selectedTextOriginal,
            replace: inlineTextDraft.trim(),
            slideIndex: activeSlide.index,
          },
        ],
        summary: `Edited text on Slide ${activeSlide.index}`,
      },
      `Updated text on Slide ${activeSlide.index}`,
      safeSlideIdx,
    );
    setSelectedTextOriginal(null);
    setInlineTextDraft('');
  };

  const handleInsertSlide = async (e: FormEvent) => {
    e.preventDefault();
    if (!newSlideTitle.trim() || isMutating) return;

    const lines = newSlideItems
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean);

    const spec: Record<string, unknown> = {
      layout: newSlideLayout,
      title: newSlideTitle.trim(),
      subtitle: newSlideSubtitle.trim() || undefined,
      notes: newSlideNotes.trim() || undefined,
    };

    if (newSlideLayout === 'stats') {
      spec.stats = (lines.length > 0 ? lines : ['+18% · Growth Rate · YoY lift', '99.4% · Uptime · Enterprise SLA']).slice(0, 4).map((line) => {
        const [value = '+12%', label = 'Key Metric', delta] = line.split(/[|·]/).map((s) => s.trim());
        return { value, label, delta };
      });
    } else if (newSlideLayout === 'cards') {
      spec.cards = (lines.length > 0 ? lines : ['Core Initiative | Execution milestone details', 'Customer Impact | Measurable adoption outcome']).slice(0, 6).map((line) => {
        const [title = 'Highlight', body = line] = line.split('|').map((s) => s.trim());
        return { title, body: body || title };
      });
    } else if (newSlideLayout === 'timeline') {
      spec.timeline = (lines.length > 0 ? lines : ['Phase 1 | Discovery | Stakeholder alignment', 'Phase 2 | Rollout | Regional launch']).slice(0, 5).map((line, i) => {
        const parts = line.split('|').map((s) => s.trim());
        return {
          step: parts[0] || `P${i + 1}`,
          title: parts[1] || parts[0] || `Step ${i + 1}`,
          detail: parts[2] || parts[1] || '',
        };
      });
    } else if (newSlideLayout === 'table') {
      const parsedRows = (lines.length > 0 ? lines : ['Item | Baseline | Current', 'Throughput | 84% | 96%', 'Cycle Time | 4.2d | 2.9d']).map((r) =>
        r.split('|').map((c) => c.trim()),
      );
      spec.headers = parsedRows[0] || ['Metric', 'Target', 'Actual'];
      spec.rows = parsedRows.slice(1);
    } else if (newSlideLayout === 'chart') {
      const parsed = (lines.length > 0 ? lines : ['Q1 | 62', 'Q2 | 78', 'Q3 | 91', 'Q4 | 104']).map((l) => {
        const [cat, valRaw] = l.split(/[|:]/).map((s) => s.trim());
        return { cat: cat || 'Item', val: Number(valRaw) || 50 };
      });
      spec.chartType = 'col';
      spec.chartTitle = newSlideSubtitle.trim() || newSlideTitle.trim();
      spec.chartCategories = parsed.map((p) => p.cat);
      spec.chartSeries = [{ name: 'Value', values: parsed.map((p) => p.val) }];
    } else if (newSlideLayout === 'two_column') {
      const mid = Math.ceil(lines.length / 2);
      spec.leftTitle = 'Current State';
      spec.leftBullets = lines.slice(0, Math.max(1, mid));
      spec.rightTitle = 'Target State';
      spec.rightBullets = lines.slice(mid).length > 0 ? lines.slice(mid) : ['Automated workflow rollout'];
    } else {
      spec.bullets = lines.length > 0 ? lines : ['Key insight or supporting takeaway'];
    }

    await applyStudioMutation(
      {
        addSlide: spec,
        insertAfterIndex: activeSlide ? activeSlide.index : slides.length,
        summary: `Added ${newSlideLayout} slide "${newSlideTitle.trim()}"`,
      },
      `Inserted Slide ${(activeSlide?.index ?? slides.length) + 1}`,
    );

    setIsAddSlideOpen(false);
    setNewSlideTitle('');
    setNewSlideSubtitle('');
    setNewSlideItems('');
    setNewSlideNotes('');
  };

  const handleDuplicateSlide = async () => {
    if (!activeSlide) return;
    await applyStudioMutation(
      {
        duplicateSlideIndex: activeSlide.index,
        summary: `Duplicated Slide ${activeSlide.index}`,
      },
      `Duplicated Slide ${activeSlide.index}`,
    );
  };

  const handleMoveSlide = async (delta: -1 | 1) => {
    if (!activeSlide) return;
    const fromIdx = activeSlide.index;
    const toIdx = fromIdx + delta;
    if (toIdx < 1 || toIdx > slides.length) return;
    await applyStudioMutation(
      {
        moveSlide: { fromIndex: fromIdx, toIndex: toIdx },
        summary: `Moved Slide ${fromIdx} to position ${toIdx}`,
      },
      `Moved slide to #${toIdx}`,
      toIdx - 1,
    );
  };

  const handleDeleteSlide = async () => {
    if (!activeSlide || slides.length <= 1) return;
    await applyStudioMutation(
      {
        deleteSlideIndex: activeSlide.index,
        summary: `Deleted Slide ${activeSlide.index}`,
      },
      `Deleted Slide ${activeSlide.index}`,
    );
  };

  const handleThemeChange = async (themePreset: string) => {
    await applyStudioMutation(
      {
        themePreset,
        summary: `Applied theme preset ${themePreset}`,
      },
      'Updated deck theme',
      safeSlideIdx,
    );
  };

  const handleAddComment = async (e: FormEvent) => {
    e.preventDefault();
    if (!commentText.trim() || isMutating) return;
    setIsMutating(true);
    setRenderError(null);
    try {
      const res = await fetch(`/api/files/${encodeURIComponent(file.id)}/comments`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          slideIndex: commentSlideIndex,
          commentText: commentText.trim(),
          author: 'Vod Slide Reviewer',
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data.error || 'Could not add comment.');
      }
      const nextFile = data.file as SlideAttachment;
      const nextInspection = data.inspection as PptxInspection;
      lastMutatedIdRef.current = nextFile.id;
      setInspection(nextInspection);
      onFileUpdated(nextFile, nextInspection);
      setCommentText('');
      showTransientStatus(`Added comment on Slide ${commentSlideIndex}`);
    } catch (err) {
      setRenderError(err instanceof Error ? err.message : 'Failed to add review comment.');
    } finally {
      setIsMutating(false);
    }
  };

  const handleSearch = async (q: string) => {
    setSearchQuery(q);
    if (!q.trim()) {
      setSearchMatches([]);
      return;
    }
    setIsSearching(true);
    try {
      const res = await fetch(
        `/api/files/${encodeURIComponent(file.id)}/search?q=${encodeURIComponent(q.trim())}`,
      );
      if (res.ok) {
        const data = (await res.json()) as {
          matches: Array<{ slideIndex: number; slideTitle: string; excerpt: string }>;
        };
        setSearchMatches(data.matches || []);
      }
    } catch {
      // Ignore transient search failures
    } finally {
      setIsSearching(false);
    }
  };

  return (
    <aside
      aria-label="Slide Viewer"
      className={
        isExpanded
          ? 'fixed inset-0 z-50 bg-[#F6F0E8] flex flex-col'
          : 'w-full lg:w-[500px] xl:w-[620px] 2xl:w-[700px] lg:border-l border-[#E7DFD6] bg-[#F6F0E8] flex flex-col shrink-0 min-h-0'
      }
    >
      {/* Single Minimal Header Bar */}
      <div className="px-3 sm:px-4 py-2.5 bg-white border-b border-[#E7DFD6] flex items-center justify-between gap-2 shrink-0">
        <div className="flex items-center gap-2 sm:gap-2.5 min-w-0">
          <SlideDeckIcon className="w-7 h-7 shrink-0" />
          <div className="min-w-0">
            <h2 className="font-display text-sm font-semibold text-[#1E1935] truncate">
              {file.filename}
            </h2>
            <p className="text-[11px] text-[#5C5368] font-mono-tabular truncate">
              {inspection?.slideCount ?? file.slideCount} slides · {formatBytes(file.sizeBytes)}
              {isMutating && ' · Saving...'}
              {!isMutating && studioStatus && ` · ${studioStatus}`}
            </p>
          </div>
        </div>

        <div className="flex items-center gap-1 sm:gap-1.5 shrink-0">
          {inspection && (
            <button
              type="button"
              aria-label="Present slideshow"
              onClick={() => setIsSlideshowOpen(true)}
              className="px-2 sm:px-2.5 py-1.5 rounded-lg text-xs font-medium text-[#2E2252] bg-[#FAF8F6] hover:bg-[#FFF3E8] hover:text-[#C2410C] border border-[#E7DFD6] inline-flex items-center gap-1 cursor-pointer whitespace-nowrap"
            >
              <Play className="w-3.5 h-3.5 text-[#EA580C]" />
              <span className="hidden sm:inline">Present</span>
            </button>
          )}

          {inspection && (
            <button
              type="button"
              aria-expanded={isToolsOpen}
              onClick={() => {
                setIsToolsOpen((v) => !v);
                if (mode !== 'slides') setMode('slides');
              }}
              className={`px-2.5 py-1.5 rounded-lg text-xs font-medium border inline-flex items-center gap-1 cursor-pointer whitespace-nowrap transition-colors ${
                isToolsOpen
                  ? 'bg-[#FFF3E8] text-[#C2410C] border-[#FDBA74]'
                  : 'text-[#2E2252] bg-[#FAF8F6] hover:bg-[#FFF3E8] hover:text-[#C2410C] border-[#E7DFD6]'
              }`}
            >
              <SlidersHorizontal className="w-3.5 h-3.5" />
              <span className="hidden sm:inline">Tools</span>
            </button>
          )}

          <button
            type="button"
            disabled={isDownloading}
            onClick={async () => {
              if (isDownloading) return;
              setIsDownloading(true);
              setRenderError(null);
              try {
                await downloadPptxFile(file);
                showTransientStatus(`Downloaded ${file.filename}`);
              } catch (err) {
                setRenderError(
                  err instanceof Error ? err.message : 'Failed to download PowerPoint file.',
                );
              } finally {
                setIsDownloading(false);
              }
            }}
            className="px-2.5 py-1.5 rounded-lg text-xs font-medium text-white bg-[#EA580C] hover:bg-[#C2410C] disabled:opacity-60 inline-flex items-center gap-1 whitespace-nowrap cursor-pointer"
          >
            {isDownloading ? (
              <Loader2 className="w-3.5 h-3.5 animate-spin" />
            ) : (
              <Download className="w-3.5 h-3.5" />
            )}
            <span className="hidden sm:inline">{isDownloading ? 'Saving...' : 'Download'}</span>
          </button>

          <div ref={moreMenuRef} className="relative">
            <button
              type="button"
              aria-label="More deck options"
              aria-expanded={isMoreMenuOpen}
              onClick={() => setIsMoreMenuOpen((v) => !v)}
              className={`p-1.5 rounded-lg cursor-pointer transition-colors ${
                isMoreMenuOpen || mode !== 'slides'
                  ? 'bg-[#FFF3E8] text-[#C2410C]'
                  : 'text-[#5C5368] hover:text-[#2E2252] hover:bg-[#F3EFEA]'
              }`}
            >
              <MoreHorizontal className="w-4 h-4" />
            </button>

            {isMoreMenuOpen && (
              <div
                role="menu"
                aria-label="Deck options"
                className="absolute right-0 top-full mt-1.5 w-56 rounded-xl border border-[#E7DFD6] bg-white shadow-[0_12px_30px_rgba(46,34,82,0.14)] z-40 py-1.5 text-xs text-[#1E1935]"
              >
                <button
                  type="button"
                  role="menuitem"
                  onClick={() => {
                    onAskToEdit(file);
                    setIsMoreMenuOpen(false);
                  }}
                  className="w-full px-3 py-2 text-left hover:bg-[#FFF3E8] hover:text-[#C2410C] flex items-center gap-2.5 cursor-pointer"
                >
                  <Pencil className="w-3.5 h-3.5 text-[#EA580C]" />
                  <span>Ask AI to Edit Deck</span>
                </button>

                <button
                  type="button"
                  role="menuitem"
                  onClick={() => {
                    setMode('structure');
                    setIsMoreMenuOpen(false);
                  }}
                  className="w-full px-3 py-2 text-left hover:bg-[#FFF3E8] hover:text-[#C2410C] flex items-center justify-between gap-2 cursor-pointer"
                >
                  <span className="flex items-center gap-2.5">
                    <MessageSquare className="w-3.5 h-3.5 text-[#EA580C]" />
                    <span>Outline &amp; Comments</span>
                  </span>
                  {inspection && inspection.comments.length > 0 && (
                    <span className="text-[11px] font-mono-tabular text-[#5C5368]">
                      {inspection.comments.length}
                    </span>
                  )}
                </button>

                <button
                  type="button"
                  role="menuitem"
                  onClick={() => {
                    setIsExpanded((v) => !v);
                    setIsMoreMenuOpen(false);
                  }}
                  className="w-full px-3 py-2 text-left hover:bg-[#FFF3E8] hover:text-[#C2410C] flex items-center gap-2.5 cursor-pointer"
                >
                  {isExpanded ? (
                    <Minimize2 className="w-3.5 h-3.5 text-[#5C5368]" />
                  ) : (
                    <Maximize2 className="w-3.5 h-3.5 text-[#5C5368]" />
                  )}
                  <span>{isExpanded ? 'Exit Fullscreen' : 'Expand Workspace'}</span>
                </button>

                <div className="my-1 border-t border-[#F3EFEA]" />

                <button
                  type="button"
                  role="menuitem"
                  onClick={() => {
                    setMode('xml');
                    setIsMoreMenuOpen(false);
                  }}
                  className="w-full px-3 py-2 text-left hover:bg-[#FFF3E8] hover:text-[#C2410C] flex items-center gap-2.5 text-[#5C5368] cursor-pointer"
                >
                  <FileText className="w-3.5 h-3.5" />
                  <span>Inspect Slide XML</span>
                </button>

                {inspection && (
                  <div className="px-3 py-1.5 mt-0.5 border-t border-[#F3EFEA] text-[11px] text-[#5C5368] flex items-center justify-between gap-2">
                    <span className="font-mono-tabular">
                      v{file.version} · {inspection.slideWidthIn}&quot;×{inspection.slideHeightIn}&quot;
                    </span>
                    {inspection.validation && (
                      <span className="inline-flex items-center gap-1">
                        <CheckCircle2
                          className={`w-3 h-3 ${
                            inspection.validation.valid ? 'text-[#16A34A]' : 'text-[#D97706]'
                          }`}
                        />
                        <span>{inspection.validation.valid ? 'Valid' : 'Check'}</span>
                      </span>
                    )}
                  </div>
                )}
              </div>
            )}
          </div>

          <button
            type="button"
            onClick={onClose}
            aria-label="Close slide viewer"
            className="p-2 sm:p-1.5 rounded-lg text-[#5C5368] hover:text-[#2E2252] hover:bg-[#F3EFEA] cursor-pointer"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      </div>

      {/* Subview Return Bar (only visible when viewing Outline/Comments or XML) */}
      {mode !== 'slides' && (
        <div className="px-4 py-2 bg-[#FAF8F6] border-b border-[#E7DFD6] flex items-center justify-between gap-2 shrink-0">
          <button
            type="button"
            onClick={() => setMode('slides')}
            className="inline-flex items-center gap-1.5 text-xs font-medium text-[#C2410C] hover:underline cursor-pointer"
          >
            <ArrowLeft className="w-3.5 h-3.5" />
            <span>Back to Slides</span>
          </button>
          <span className="text-xs font-medium text-[#5C5368]">
            {mode === 'structure' ? 'Outline & Comments' : 'Slide XML Source'}
          </span>
        </div>
      )}

      {/* Discoverable Deck Tools Drawer (hidden by default for minimal calm view) */}
      {inspection && mode === 'slides' && isToolsOpen && (
        <div className="px-3 sm:px-4 py-2.5 bg-[#FAF8F6] border-b border-[#E7DFD6] space-y-2 shrink-0 relative">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex flex-wrap items-center gap-1.5">
              <button
                type="button"
                onClick={() => {
                  setIsInlineTextMode((v) => !v);
                  setSelectedTextOriginal(null);
                }}
                className={`px-2.5 py-1 rounded-md text-xs font-medium border inline-flex items-center gap-1 cursor-pointer whitespace-nowrap ${
                  isInlineTextMode
                    ? 'bg-[#2E2252] text-white border-[#2E2252]'
                    : 'bg-white text-[#2E2252] border-[#E7DFD6] hover:border-[#EA580C]'
                }`}
              >
                <Pencil className="w-3 h-3" />
                <span>{isInlineTextMode ? 'Editing Text' : 'Edit Text'}</span>
              </button>

              <button
                type="button"
                disabled={isMutating || !activeSlide}
                onClick={handleDuplicateSlide}
                title="Duplicate current slide"
                className="px-2 py-1 rounded-md text-xs font-medium text-[#2E2252] bg-white hover:bg-[#FFF3E8] border border-[#E7DFD6] inline-flex items-center gap-1 cursor-pointer whitespace-nowrap disabled:opacity-40"
              >
                <CopyPlus className="w-3.5 h-3.5 text-[#EA580C]" />
                <span className="hidden sm:inline">Duplicate</span>
              </button>

              <div className="inline-flex items-center rounded-md border border-[#E7DFD6] bg-white overflow-hidden">
                <button
                  type="button"
                  disabled={isMutating || safeSlideIdx === 0}
                  onClick={() => handleMoveSlide(-1)}
                  aria-label="Move slide earlier"
                  title="Move slide earlier"
                  className="px-1.5 py-1 text-[#2E2252] hover:bg-[#FFF3E8] hover:text-[#C2410C] disabled:opacity-35 cursor-pointer"
                >
                  <ArrowLeft className="w-3.5 h-3.5" />
                </button>
                <button
                  type="button"
                  disabled={isMutating || safeSlideIdx >= slides.length - 1}
                  onClick={() => handleMoveSlide(1)}
                  aria-label="Move slide later"
                  title="Move slide later"
                  className="px-1.5 py-1 text-[#2E2252] hover:bg-[#FFF3E8] hover:text-[#C2410C] border-l border-[#E7DFD6] disabled:opacity-35 cursor-pointer"
                >
                  <ArrowRight className="w-3.5 h-3.5" />
                </button>
              </div>

              <button
                type="button"
                disabled={isMutating || slides.length <= 1}
                onClick={handleDeleteSlide}
                aria-label="Delete current slide"
                title={slides.length <= 1 ? 'Deck requires at least one slide' : 'Delete current slide'}
                className="p-1.5 rounded-md bg-white text-[#5C5368] hover:text-red-600 hover:bg-red-50 border border-[#E7DFD6] disabled:opacity-35 cursor-pointer"
              >
                <Trash2 className="w-3.5 h-3.5" />
              </button>
            </div>

            <div className="flex items-center gap-2 shrink-0">
              <div className="inline-flex items-center gap-0.5 text-xs text-[#5C5368]">
                <button
                  type="button"
                  aria-label="Zoom out slide"
                  onClick={() =>
                    setZoomFactor((curr) =>
                      Math.max(0.6, Number(((curr === 'fit' ? 1 : curr) - 0.15).toFixed(2))),
                    )
                  }
                  className="p-1 rounded hover:bg-[#E7DFD6]/60 text-[#5C5368] hover:text-[#1E1935] cursor-pointer"
                >
                  <ZoomOut className="w-3.5 h-3.5" />
                </button>
                <button
                  type="button"
                  onClick={() => setZoomFactor('fit')}
                  className="px-1.5 py-0.5 rounded hover:bg-[#E7DFD6]/60 font-mono-tabular text-[11px] text-[#1E1935] cursor-pointer"
                  title="Reset to Fit Stage"
                >
                  {zoomFactor === 'fit' ? 'Fit' : `${Math.round(zoomFactor * 100)}%`}
                </button>
                <button
                  type="button"
                  aria-label="Zoom in slide"
                  onClick={() =>
                    setZoomFactor((curr) =>
                      Math.min(1.6, Number(((curr === 'fit' ? 1 : curr) + 0.15).toFixed(2))),
                    )
                  }
                  className="p-1 rounded hover:bg-[#E7DFD6]/60 text-[#5C5368] hover:text-[#1E1935] cursor-pointer"
                >
                  <ZoomIn className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="relative flex-1 min-w-[140px] max-w-full sm:max-w-xs">
              <Search className="w-3.5 h-3.5 text-[#7A6F85] absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="search"
                value={searchQuery}
                onChange={(e) => void handleSearch(e.target.value)}
                placeholder="Search slides & notes..."
                aria-label="Search slides and speaker notes"
                className="w-full pl-8 pr-2.5 py-1 rounded-md border border-[#E7DFD6] bg-white text-xs text-[#1E1935] placeholder:text-[#7A6F85] focus:outline-none focus:border-[#EA580C]"
              />
            </div>

            <div className="flex items-center gap-2 shrink-0 w-full sm:w-auto">
              <label htmlFor="studio-theme-select" className="sr-only">
                Theme Palette
              </label>
              <select
                id="studio-theme-select"
                aria-label="Theme Palette"
                disabled={isMutating}
                value={activeThemeId}
                onChange={(e) => handleThemeChange(e.target.value)}
                className="w-full sm:w-auto max-w-full rounded-md border border-[#E7DFD6] bg-white px-2 py-1 text-xs font-medium text-[#1E1935] focus:outline-none focus:border-[#EA580C] cursor-pointer"
              >
                {themes.map((th) => (
                  <option key={th.id} value={th.id}>
                    Theme: {th.name}
                  </option>
                ))}
              </select>
            </div>
          </div>

          {searchQuery.trim() && (searchMatches.length > 0 || isSearching) && (
            <div className="rounded-xl border border-[#E7DFD6] bg-white shadow-[0_8px_20px_rgba(46,34,82,0.1)] p-1.5 space-y-1 max-h-48 overflow-y-auto">
              {isSearching ? (
                <div className="px-2.5 py-1.5 text-[11px] text-[#5C5368]">Searching...</div>
              ) : (
                searchMatches.map((m, i) => (
                  <button
                    key={`${m.slideIndex}-${i}`}
                    type="button"
                    onClick={() => {
                      setActiveSlideIdx(Math.max(0, m.slideIndex - 1));
                      setSearchQuery('');
                      setSearchMatches([]);
                    }}
                    className="w-full text-left px-2.5 py-1.5 rounded-lg hover:bg-[#FFF3E8] transition-colors cursor-pointer"
                  >
                    <div className="text-[11px] font-semibold text-[#C2410C]">
                      Slide {m.slideIndex} · {m.slideTitle}
                    </div>
                    <div className="text-[11px] text-[#5C5368] truncate">{m.excerpt}</div>
                  </button>
                ))
              )}
            </div>
          )}
        </div>
      )}

      {/* Inline Add Slide Builder Drawer */}
      {isAddSlideOpen && (
        <form
          onSubmit={handleInsertSlide}
          className="px-4 py-3 bg-[#FFF8F2] border-b border-[#FDBA74] space-y-2.5 shrink-0"
        >
          <div className="flex items-center justify-between gap-2">
            <span className="text-xs font-semibold text-[#C2410C]">
              Insert New Slide After Slide {activeSlide?.index ?? slides.length}
            </span>
            <button
              type="button"
              onClick={() => setIsAddSlideOpen(false)}
              className="text-xs text-[#5C5368] hover:text-[#1E1935] cursor-pointer"
            >
              Close
            </button>
          </div>
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
            <select
              aria-label="New slide layout"
              value={newSlideLayout}
              onChange={(e) => setNewSlideLayout(e.target.value as AddSlideLayout)}
              className="rounded-lg border border-[#D6C9BA] bg-white px-2.5 py-1.5 text-xs text-[#1E1935]"
            >
              <option value="content">Bullets / Content</option>
              <option value="stats">KPI Stat Cards</option>
              <option value="two_column">Two-Column Split</option>
              <option value="cards">Grid Feature Cards</option>
              <option value="table">Data Table</option>
              <option value="chart">Column Chart</option>
              <option value="timeline">Roadmap Timeline</option>
              <option value="section">Dark Section Break</option>
              <option value="closing">Dark Closing Slide</option>
            </select>
            <input
              type="text"
              required
              placeholder="Slide title..."
              value={newSlideTitle}
              onChange={(e) => setNewSlideTitle(e.target.value)}
              className="sm:col-span-2 rounded-lg border border-[#D6C9BA] bg-white px-2.5 py-1.5 text-xs text-[#1E1935]"
            />
          </div>
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
            <input
              type="text"
              placeholder="Optional subtitle..."
              value={newSlideSubtitle}
              onChange={(e) => setNewSlideSubtitle(e.target.value)}
              className="rounded-lg border border-[#D6C9BA] bg-white px-2.5 py-1.5 text-xs text-[#1E1935]"
            />
            <input
              type="text"
              placeholder="Optional speaker notes..."
              value={newSlideNotes}
              onChange={(e) => setNewSlideNotes(e.target.value)}
              className="rounded-lg border border-[#D6C9BA] bg-white px-2.5 py-1.5 text-xs text-[#1E1935]"
            />
          </div>
          <textarea
            rows={2}
            placeholder={
              newSlideLayout === 'stats'
                ? 'One KPI per line: +18% | Growth | YoY lift'
                : newSlideLayout === 'table'
                  ? 'First row headers, pipe-separated: Metric | Target | Actual'
                  : newSlideLayout === 'chart'
                    ? 'Category | Value per line: Q1 | 84'
                    : 'One bullet or item per line (use Title | Detail for cards/timeline)...'
            }
            value={newSlideItems}
            onChange={(e) => setNewSlideItems(e.target.value)}
            className="w-full rounded-lg border border-[#D6C9BA] bg-white px-2.5 py-1.5 text-xs text-[#1E1935] resize-none"
          />
          <div className="flex justify-end gap-2">
            <button
              type="submit"
              disabled={!newSlideTitle.trim() || isMutating}
              className="px-3.5 py-1.5 rounded-lg bg-[#EA580C] hover:bg-[#C2410C] text-white text-xs font-semibold cursor-pointer disabled:opacity-50"
            >
              Insert Slide
            </button>
          </div>
        </form>
      )}

      {/* Main Content */}
      <div className="flex-1 overflow-auto relative flex flex-col">
        {isLoadingDeck && (
          <div className="absolute inset-0 bg-[#F6F0E8]/85 z-10 flex items-center justify-center gap-2 text-sm text-[#2E2252]">
            <Loader2 className="w-4 h-4 animate-spin text-[#EA580C]" />
            <span>Loading presentation...</span>
          </div>
        )}

        {renderError && (
          <div className="m-4 rounded-xl border border-red-200 bg-red-50 p-3 text-xs text-red-700 flex items-center justify-between gap-2">
            <span>{renderError}</span>
            <button
              type="button"
              onClick={() => setRenderError(null)}
              className="text-red-800 hover:underline cursor-pointer shrink-0"
            >
              Dismiss
            </button>
          </div>
        )}

        {mode === 'slides' && activeSlide && inspection && (
          <div className="flex-1 flex flex-col min-h-0">
            {/* Minimal Slide Navigation & Everyday Actions Bar */}
            <div className="px-3 sm:px-4 py-2 flex items-center justify-between gap-2 shrink-0">
              <div className="flex items-center gap-1.5 min-w-0">
                <button
                  type="button"
                  disabled={safeSlideIdx === 0}
                  onClick={() => setActiveSlideIdx((i) => Math.max(0, i - 1))}
                  aria-label="Previous slide"
                  className="p-1.5 rounded-lg bg-white border border-[#E7DFD6] text-[#2E2252] hover:border-[#EA580C] hover:text-[#EA580C] disabled:opacity-40 cursor-pointer shrink-0"
                >
                  <ChevronLeft className="w-4 h-4" />
                </button>
                <span className="px-2.5 py-1 rounded-md bg-white border border-[#E7DFD6] font-mono-tabular text-xs font-semibold text-[#1E1935] whitespace-nowrap">
                  {safeSlideIdx + 1} / {slides.length}
                </span>
                <button
                  type="button"
                  disabled={safeSlideIdx >= slides.length - 1}
                  onClick={() => setActiveSlideIdx((i) => Math.min(slides.length - 1, i + 1))}
                  aria-label="Next slide"
                  className="p-1.5 rounded-lg bg-white border border-[#E7DFD6] text-[#2E2252] hover:border-[#EA580C] hover:text-[#EA580C] disabled:opacity-40 cursor-pointer shrink-0"
                >
                  <ChevronRight className="w-4 h-4" />
                </button>
                <span className="ml-1 text-xs font-medium text-[#5C5368] truncate">
                  {activeSlide.title}
                </span>
              </div>

              <div className="flex items-center gap-1.5 shrink-0">
                {studioStatus && !isMutating && (
                  <span className="hidden sm:inline-flex items-center gap-1 text-[11px] font-medium text-[#16A34A] mr-1">
                    <Check className="w-3 h-3" />
                    <span>Saved</span>
                  </span>
                )}

                <button
                  type="button"
                  disabled={isMutating}
                  onClick={() => setIsAddSlideOpen((v) => !v)}
                  className="px-2 py-1 rounded-md bg-white border border-[#E7DFD6] text-xs font-medium text-[#2E2252] hover:border-[#EA580C] hover:text-[#C2410C] inline-flex items-center gap-1 cursor-pointer whitespace-nowrap"
                >
                  <Plus className="w-3.5 h-3.5 text-[#EA580C]" />
                  <span className="hidden sm:inline">Add Slide</span>
                </button>

                <button
                  type="button"
                  aria-expanded={isNotesOpen}
                  onClick={() => setIsNotesOpen((v) => !v)}
                  className={`px-2 py-1 rounded-md border text-xs font-medium inline-flex items-center gap-1 cursor-pointer whitespace-nowrap transition-colors ${
                    isNotesOpen
                      ? 'bg-[#FFF3E8] border-[#FDBA74] text-[#C2410C]'
                      : 'bg-white border-[#E7DFD6] text-[#2E2252] hover:border-[#EA580C]'
                  }`}
                >
                  <FileText className="w-3.5 h-3.5 text-[#EA580C]" />
                  <span>Notes</span>
                </button>

                {slideComments.length > 0 && (
                  <button
                    type="button"
                    aria-label={`View ${slideComments.length} slide comments`}
                    onClick={() => setMode('structure')}
                    className="inline-flex items-center gap-1 px-2 py-1 rounded-md bg-[#FFF3E8] border border-[#FDBA74] text-[11px] font-medium text-[#C2410C] shrink-0 cursor-pointer"
                  >
                    <MessageSquare className="w-3 h-3" />
                    <span>{slideComments.length}</span>
                  </button>
                )}
              </div>
            </div>

            {isInlineTextMode && (
              <div className="mx-3 sm:mx-4 mb-2 rounded-lg border border-[#FDBA74] bg-[#FFF8F2] px-3 py-2 text-xs text-[#2E2252]">
                {selectedTextOriginal ? (
                  <form onSubmit={handleApplyInlineText} className="flex flex-wrap items-center gap-2">
                    <span className="font-semibold text-[#C2410C] shrink-0">Edit Text:</span>
                    <input
                      type="text"
                      value={inlineTextDraft}
                      onChange={(e) => setInlineTextDraft(e.target.value)}
                      aria-label="Selected slide text replacement"
                      className="flex-1 min-w-[140px] rounded border border-[#D6C9BA] bg-white px-2.5 py-1 text-xs text-[#1E1935]"
                    />
                    <button
                      type="submit"
                      disabled={isMutating || !inlineTextDraft.trim()}
                      className="px-2.5 py-1 rounded bg-[#EA580C] hover:bg-[#C2410C] text-white font-semibold cursor-pointer"
                    >
                      Apply
                    </button>
                    <button
                      type="button"
                      onClick={() => setSelectedTextOriginal(null)}
                      className="px-2 py-1 rounded text-[#5C5368] hover:text-[#1E1935] cursor-pointer"
                    >
                      Cancel
                    </button>
                  </form>
                ) : (
                  <span>Click any headline, stat, bullet, or table cell on the slide below to edit it.</span>
                )}
              </div>
            )}

            {/* 16:9 Slide Stage */}
            <div
              ref={stageHostRef}
              className="flex-1 overflow-auto px-3 sm:px-4 pb-2 sm:pb-4 flex flex-col items-center"
            >
              <div className="my-auto flex flex-col items-center max-w-full">
              <div className="rounded-lg overflow-hidden shadow-[0_8px_28px_rgba(46,34,82,0.14)] ring-1 ring-[#D6C9BA] bg-white shrink-0">
                <SlideCanvas
                  slide={activeSlide}
                  slideWidthIn={inspection.slideWidthIn}
                  slideHeightIn={inspection.slideHeightIn}
                  stageWidthPx={fitWidthPx}
                  editable={isInlineTextMode}
                  selectedTextTarget={selectedTextOriginal}
                  onSelectEditableText={(text) => {
                    setSelectedTextOriginal(text);
                    setInlineTextDraft(text);
                  }}
                />
              </div>

              {/* Discoverable Speaker Notes Drawer (shown when Notes toggled open) */}
              {isNotesOpen && (
                <div
                  style={{ width: `${fitWidthPx}px`, maxWidth: '100%' }}
                  className="mt-3 rounded-xl border border-[#E7DFD6] bg-white px-3.5 py-2.5 text-xs shrink-0"
                >
                  <div className="flex items-center justify-between gap-2 text-[11px] font-semibold text-[#C2410C] mb-1">
                    <span className="inline-flex items-center gap-1.5 whitespace-nowrap">
                      <FileText className="w-3.5 h-3.5 shrink-0" />
                      <span>Speaker Notes · Slide {activeSlide.index}</span>
                    </span>
                    {!isEditingNotes && (
                      <button
                        type="button"
                        onClick={() => {
                          setNotesDraft(activeSlide.notes || '');
                          setIsEditingNotes(true);
                        }}
                        className="px-2 py-0.5 rounded bg-[#FAF8F6] border border-[#E7DFD6] text-[#2E2252] hover:border-[#EA580C] hover:text-[#EA580C] cursor-pointer whitespace-nowrap shrink-0"
                      >
                        Edit Notes
                      </button>
                    )}
                  </div>

                  {isEditingNotes ? (
                    <div className="space-y-2 mt-1.5">
                      <textarea
                        rows={2}
                        aria-label={`Speaker notes for Slide ${activeSlide.index}`}
                        value={notesDraft}
                        onChange={(e) => setNotesDraft(e.target.value)}
                        placeholder="Enter speaker talking points..."
                        className="w-full rounded-lg border border-[#D6C9BA] px-2.5 py-1.5 text-xs text-[#1E1935] focus:outline-none focus:border-[#EA580C]"
                      />
                      <div className="flex justify-end gap-2">
                        <button
                          type="button"
                          onClick={() => setIsEditingNotes(false)}
                          className="px-2.5 py-1 rounded-md text-[#5C5368] hover:text-[#1E1935] cursor-pointer"
                        >
                          Cancel
                        </button>
                        <button
                          type="button"
                          disabled={isMutating}
                          onClick={() => void handleSaveNotes()}
                          className="px-3 py-1 rounded-md bg-[#EA580C] hover:bg-[#C2410C] text-white font-semibold cursor-pointer disabled:opacity-50"
                        >
                          Save Notes
                        </button>
                      </div>
                    </div>
                  ) : (
                    <p className="text-[#2E2252] leading-relaxed">
                      {activeSlide.notes || 'No speaker notes recorded for this slide.'}
                    </p>
                  )}
                </div>
              )}
              </div>
            </div>

            {/* Horizontal Slide Filmstrip */}
            <div className="px-3 sm:px-4 py-1.5 sm:py-2 bg-white border-t border-[#E7DFD6] shrink-0">
              <div className="flex items-center gap-2 sm:gap-2.5 overflow-x-auto pb-0.5">
                {slides.map((sl, idx) => {
                  const isActive = idx === safeSlideIdx;
                  const thumbW = containerSize.width < 480 || containerSize.height < 220 ? 76 : 104;
                  return (
                    <button
                      key={sl.partName}
                      type="button"
                      onClick={() => setActiveSlideIdx(idx)}
                      aria-label={`Jump to Slide ${sl.index}: ${sl.title}`}
                      className={`group shrink-0 rounded-lg p-1 transition-all cursor-pointer text-left ${
                        isActive
                          ? 'ring-2 ring-[#EA580C] bg-[#FFF3E8]'
                          : 'ring-1 ring-[#E7DFD6] bg-[#FAF8F6] hover:ring-[#FDBA74]'
                      }`}
                    >
                      <div
                        style={{ width: `${thumbW}px` }}
                        className="rounded overflow-hidden border border-[#E7DFD6]"
                      >
                        <SlideCanvas
                          slide={sl}
                          slideWidthIn={inspection.slideWidthIn}
                          slideHeightIn={inspection.slideHeightIn}
                          stageWidthPx={thumbW}
                          compact={true}
                        />
                      </div>
                      <div
                        style={{ maxWidth: `${thumbW}px` }}
                        className="mt-1 flex items-center justify-between gap-1 px-0.5"
                      >
                        <span
                          className={`font-mono-tabular text-[10px] font-bold ${
                            isActive ? 'text-[#C2410C]' : 'text-[#5C5368]'
                          }`}
                        >
                          {String(sl.index).padStart(2, '0')}
                        </span>
                        <span className="text-[10px] text-[#5C5368] truncate">{sl.title}</span>
                      </div>
                    </button>
                  );
                })}
              </div>
            </div>
          </div>
        )}

        {mode === 'structure' && (
          <div className="p-3.5 sm:p-5 space-y-4 sm:space-y-5 max-w-3xl mx-auto w-full">
            {!inspection ? (
              <p className="text-sm text-[#5C5368]">Loading presentation structure...</p>
            ) : (
              <>
                <div className="grid grid-cols-2 sm:grid-cols-3 xl:grid-cols-5 gap-2.5">
                  <div className="rounded-xl border border-[#E7DFD6] bg-white p-3">
                    <div className="text-[11px] text-[#5C5368]">Slides</div>
                    <div className="text-lg font-semibold text-[#1E1935] font-mono-tabular mt-0.5">
                      {inspection.slideCount}
                    </div>
                  </div>
                  <div className="rounded-xl border border-[#E7DFD6] bg-white p-3">
                    <div className="text-[11px] text-[#5C5368]">Words</div>
                    <div className="text-lg font-semibold text-[#1E1935] font-mono-tabular mt-0.5">
                      {inspection.wordCount}
                    </div>
                  </div>
                  <div className="rounded-xl border border-[#E7DFD6] bg-white p-3">
                    <div className="text-[11px] text-[#5C5368]">Charts</div>
                    <div className="text-lg font-semibold text-[#1E1935] font-mono-tabular mt-0.5">
                      {inspection.chartCount}
                    </div>
                  </div>
                  <div className="rounded-xl border border-[#E7DFD6] bg-white p-3">
                    <div className="text-[11px] text-[#5C5368]">Tables</div>
                    <div className="text-lg font-semibold text-[#1E1935] font-mono-tabular mt-0.5">
                      {inspection.tableCount}
                    </div>
                  </div>
                  <div className="rounded-xl border border-[#E7DFD6] bg-white p-3">
                    <div className="text-[11px] text-[#5C5368]">Comments</div>
                    <div className="text-lg font-semibold text-[#1E1935] font-mono-tabular mt-0.5">
                      {inspection.comments.length}
                    </div>
                  </div>
                </div>

                {/* Theme Palette */}
                <div className="rounded-xl border border-[#E7DFD6] bg-white p-4">
                  <h3 className="text-xs font-semibold text-[#1E1935] mb-3 flex items-center gap-1.5">
                    <Palette className="w-3.5 h-3.5 text-[#EA580C]" />
                    <span>Theme Palette: {inspection.theme.name}</span>
                  </h3>
                  <div className="flex flex-wrap gap-2">
                    {['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4'].map(
                      (slot) => {
                        const hex = inspection.theme.colors[slot];
                        if (!hex) return null;
                        return (
                          <div
                            key={slot}
                            className="flex items-center gap-1.5 rounded-lg border border-[#E7DFD6] bg-[#FAF8F6] px-2 py-1 text-[11px]"
                          >
                            <span
                              style={{ backgroundColor: `#${hex}` }}
                              className="w-3.5 h-3.5 rounded border border-black/15 shrink-0"
                            />
                            <span className="font-semibold text-[#2E2252]">{slot}</span>
                            <span className="font-mono-tabular text-[#5C5368]">#{hex}</span>
                          </div>
                        );
                      },
                    )}
                  </div>
                </div>

                {/* Slide-by-Slide Outline */}
                <div className="rounded-xl border border-[#E7DFD6] bg-white p-4">
                  <h3 className="text-xs font-semibold text-[#1E1935] mb-3 flex items-center gap-1.5">
                    <Presentation className="w-3.5 h-3.5 text-[#EA580C]" />
                    <span>Slide Deck Outline</span>
                  </h3>
                  <div className="space-y-2">
                    {inspection.slides.map((sl, idx) => (
                      <button
                        key={sl.partName}
                        type="button"
                        onClick={() => {
                          setActiveSlideIdx(idx);
                          setMode('slides');
                        }}
                        className="w-full text-left rounded-lg border border-[#E7DFD6] hover:border-[#EA580C] hover:bg-[#FFF3E8]/50 p-3 transition-colors cursor-pointer"
                      >
                        <div className="flex items-center justify-between gap-2">
                          <span className="text-xs font-semibold text-[#1E1935]">
                            <span className="font-mono-tabular text-[#EA580C] mr-2">
                              {String(sl.index).padStart(2, '0')}
                            </span>
                            {sl.title}
                          </span>
                          <span className="text-[11px] font-mono-tabular text-[#5C5368] shrink-0">
                            {sl.wordCount} words
                          </span>
                        </div>
                        {sl.notes && (
                          <p className="mt-1 text-[11.5px] text-[#5C5368] line-clamp-2">
                            Notes: {sl.notes}
                          </p>
                        )}
                      </button>
                    ))}
                  </div>
                </div>

                {/* Interactive Reviewer Comments */}
                <div className="rounded-xl border border-[#E7DFD6] bg-white p-4 space-y-3">
                  <h3 className="text-xs font-semibold text-[#1E1935] flex items-center gap-1.5">
                    <MessageSquare className="w-3.5 h-3.5 text-[#EA580C]" />
                    <span>Slide Review Comments ({inspection.comments.length})</span>
                  </h3>

                  <form onSubmit={handleAddComment} className="flex flex-wrap items-center gap-2">
                    <select
                      aria-label="Comment target slide"
                      value={commentSlideIndex}
                      onChange={(e) => setCommentSlideIndex(Number(e.target.value))}
                      className="rounded-lg border border-[#D6C9BA] bg-[#FAF8F6] px-2.5 py-1.5 text-xs text-[#1E1935]"
                    >
                      {inspection.slides.map((sl) => (
                        <option key={sl.partName} value={sl.index}>
                          Slide {sl.index}
                        </option>
                      ))}
                    </select>
                    <input
                      type="text"
                      value={commentText}
                      onChange={(e) => setCommentText(e.target.value)}
                      placeholder="Add a PowerPoint review comment..."
                      aria-label="Review comment text"
                      className="flex-1 min-w-[160px] rounded-lg border border-[#D6C9BA] px-3 py-1.5 text-xs text-[#1E1935] focus:outline-none focus:border-[#EA580C]"
                    />
                    <button
                      type="submit"
                      disabled={!commentText.trim() || isMutating}
                      className="px-3 py-1.5 rounded-lg bg-[#EA580C] hover:bg-[#C2410C] text-white text-xs font-semibold inline-flex items-center gap-1 cursor-pointer disabled:opacity-50"
                    >
                      <Send className="w-3 h-3" />
                      <span>Add Comment</span>
                    </button>
                  </form>

                  {inspection.comments.length === 0 ? (
                    <p className="text-xs text-[#5C5368]">No review comments attached yet.</p>
                  ) : (
                    <div className="space-y-2">
                      {inspection.comments.map((c) => (
                        <div
                          key={c.id}
                          className="rounded-lg border border-[#E7DFD6] bg-[#FAF8F6] p-3 text-xs"
                        >
                          <div className="flex items-center justify-between text-[#5C5368] mb-1">
                            <span className="font-semibold text-[#1E1935]">
                              {c.author} · Slide {c.slideIndex}
                            </span>
                            <span className="font-mono-tabular">#{c.id}</span>
                          </div>
                          <p className="text-[#2E2252] leading-relaxed">{c.text}</p>
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              </>
            )}
          </div>
        )}

        {mode === 'xml' && (
          <div className="p-4 space-y-3">
            {inspection && (
              <div className="flex flex-wrap items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => setSelectedXmlPart('presentation')}
                  className={`px-2.5 py-1 rounded-md text-xs font-mono-tabular border cursor-pointer ${
                    selectedXmlPart === 'presentation'
                      ? 'bg-[#EA580C] text-white border-[#EA580C]'
                      : 'bg-white text-[#2E2252] border-[#E7DFD6] hover:border-[#EA580C]'
                  }`}
                >
                  presentation.xml
                </button>
                {inspection.slides.map((s) => (
                  <button
                    key={s.partName}
                    type="button"
                    onClick={() => setSelectedXmlPart(s.partName)}
                    className={`px-2.5 py-1 rounded-md text-xs font-mono-tabular border cursor-pointer ${
                      selectedXmlPart === s.partName
                        ? 'bg-[#EA580C] text-white border-[#EA580C]'
                        : 'bg-white text-[#2E2252] border-[#E7DFD6] hover:border-[#EA580C]'
                    }`}
                  >
                    slide{s.index}.xml
                  </button>
                ))}
              </div>
            )}

            <div className="rounded-xl border border-[#E7DFD6] bg-white p-4 overflow-x-auto">
              <div className="text-xs font-semibold text-[#C2410C] mb-2">
                {selectedXmlPart === 'presentation' ? 'ppt/presentation.xml' : selectedXmlPart}
              </div>
              <pre className="font-mono-tabular text-[11px] leading-relaxed text-[#2E2252] whitespace-pre-wrap break-all">
                {displayedXml}
              </pre>
            </div>
          </div>
        )}
      </div>

      {inspection && (
        <SlideshowModal
          isOpen={isSlideshowOpen}
          inspection={inspection}
          initialSlideIdx={safeSlideIdx}
          filename={file.filename}
          onClose={() => setIsSlideshowOpen(false)}
        />
      )}
    </aside>
  );
}
