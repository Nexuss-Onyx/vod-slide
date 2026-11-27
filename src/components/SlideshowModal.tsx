import { ChevronLeft, ChevronRight, FileText, X } from 'lucide-react';
import { useEffect, useRef, useState } from 'react';
import type { PptxInspection } from '../types/vod';
import { computeResponsiveStageWidth } from '../utils/responsiveStage';
import { SlideCanvas } from './SlideCanvas';

interface SlideshowModalProps {
  isOpen: boolean;
  inspection: PptxInspection;
  initialSlideIdx: number;
  filename: string;
  onClose: () => void;
}

export function SlideshowModal({
  isOpen,
  inspection,
  initialSlideIdx,
  filename,
  onClose,
}: SlideshowModalProps) {
  const [slideIdx, setSlideIdx] = useState(initialSlideIdx);
  const [showNotes, setShowNotes] = useState(false);
  const [stageWidthPx, setStageWidthPx] = useState(920);
  const hostRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    setSlideIdx(initialSlideIdx);
  }, [initialSlideIdx, isOpen]);

  useEffect(() => {
    if (!isOpen) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        onClose();
      } else if (e.key === 'ArrowRight' || e.key === ' ' || e.key === 'PageDown') {
        e.preventDefault();
        setSlideIdx((curr) => Math.min(inspection.slides.length - 1, curr + 1));
      } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
        e.preventDefault();
        setSlideIdx((curr) => Math.max(0, curr - 1));
      }
    };
    window.addEventListener('keydown', handleKey);
    return () => window.removeEventListener('keydown', handleKey);
  }, [isOpen, inspection.slides.length, onClose]);

  useEffect(() => {
    if (!isOpen) return;
    const measure = () => {
      const el = hostRef.current;
      if (!el) return;
      const fitW = computeResponsiveStageWidth({
        containerWidth: el.clientWidth,
        containerHeight: el.clientHeight,
        slideWidthIn: inspection.slideWidthIn || 10,
        slideHeightIn: inspection.slideHeightIn || 5.625,
        isExpanded: true,
        reserveHeightPx: showNotes ? 140 : 40,
      });
      setStageWidthPx(Math.min(1280, fitW));
    };
    measure();
    window.addEventListener('resize', measure);
    return () => window.removeEventListener('resize', measure);
  }, [isOpen, showNotes, inspection.slideWidthIn, inspection.slideHeightIn]);

  if (!isOpen || inspection.slides.length === 0) return null;

  const safeIdx = Math.max(0, Math.min(inspection.slides.length - 1, slideIdx));
  const activeSlide = inspection.slides[safeIdx];

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label={`Presenting ${filename}`}
      className="fixed inset-0 z-50 bg-[#140F24] text-white flex flex-col"
    >
      {/* Presentation Top Bar */}
      <div className="px-3 sm:px-5 py-2.5 sm:py-3 bg-[#1E1736] border-b border-white/10 flex items-center justify-between gap-2 sm:gap-4 shrink-0">
        <div className="min-w-0">
          <div className="text-xs sm:text-sm font-semibold text-white truncate">{filename}</div>
          <div className="text-[11px] sm:text-xs text-white/70 font-mono-tabular truncate">
            Slide {safeIdx + 1} / {inspection.slides.length} · {activeSlide.title}
          </div>
        </div>

        <div className="flex items-center gap-1.5 sm:gap-2 shrink-0">
          <button
            type="button"
            onClick={() => setShowNotes((v) => !v)}
            aria-label="Toggle presenter notes"
            className={`px-2.5 sm:px-3 py-1.5 rounded-lg text-xs font-medium border inline-flex items-center gap-1.5 cursor-pointer whitespace-nowrap ${
              showNotes
                ? 'bg-[#EA580C] border-[#EA580C] text-white'
                : 'bg-white/5 border-white/15 text-white/90 hover:bg-white/10'
            }`}
          >
            <FileText className="w-3.5 h-3.5" />
            <span className="hidden sm:inline">Presenter Notes</span>
            <span className="sm:hidden">Notes</span>
          </button>

          <button
            type="button"
            onClick={onClose}
            aria-label="Exit slideshow"
            className="px-2.5 sm:px-3 py-1.5 rounded-lg text-xs font-medium bg-white/10 hover:bg-white/20 text-white inline-flex items-center gap-1.5 cursor-pointer whitespace-nowrap"
          >
            <X className="w-3.5 h-3.5" />
            <span>Exit</span>
          </button>
        </div>
      </div>

      {/* Stage */}
      <div
        ref={hostRef}
        className="flex-1 flex flex-col items-center justify-center p-2.5 sm:p-4 overflow-hidden"
      >
        <div className="rounded-lg overflow-hidden shadow-[0_24px_60px_rgba(0,0,0,0.55)] ring-1 ring-white/15 max-w-full">
          <SlideCanvas
            slide={activeSlide}
            slideWidthIn={inspection.slideWidthIn}
            slideHeightIn={inspection.slideHeightIn}
            stageWidthPx={stageWidthPx}
          />
        </div>

        {showNotes && (
          <div
            style={{ width: `${stageWidthPx}px`, maxWidth: '100%' }}
            className="mt-3 sm:mt-4 rounded-xl bg-[#1E1736] border border-white/15 px-3.5 sm:px-4 py-2.5 sm:py-3 text-xs text-white/90 max-h-28 overflow-y-auto"
          >
            <span className="font-semibold text-[#FB923C] mr-2">Notes:</span>
            {activeSlide.notes || 'No speaker notes for this slide.'}
          </div>
        )}
      </div>

      {/* Bottom Controls */}
      <div className="px-3 sm:px-5 py-2.5 sm:py-3 bg-[#1E1736] border-t border-white/10 flex items-center justify-center gap-2.5 sm:gap-4 shrink-0">
        <button
          type="button"
          disabled={safeIdx === 0}
          onClick={() => setSlideIdx((c) => Math.max(0, c - 1))}
          aria-label="Previous slideshow slide"
          className="px-2.5 sm:px-3 py-1.5 rounded-lg bg-white/10 hover:bg-white/20 disabled:opacity-35 text-xs font-medium inline-flex items-center gap-1 cursor-pointer shrink-0"
        >
          <ChevronLeft className="w-4 h-4" />
          <span className="hidden min-[420px]:inline">Previous</span>
        </button>

        <div className="flex items-center gap-1.5 overflow-x-auto max-w-[48vw] px-1">
          {inspection.slides.map((sl, idx) => (
            <button
              key={sl.partName}
              type="button"
              aria-label={`Present Slide ${sl.index}`}
              onClick={() => setSlideIdx(idx)}
              className={`h-2 shrink-0 rounded-full transition-all cursor-pointer ${
                idx === safeIdx ? 'w-6 bg-[#EA580C]' : 'w-2 bg-white/30 hover:bg-white/55'
              }`}
            />
          ))}
        </div>

        <button
          type="button"
          disabled={safeIdx >= inspection.slides.length - 1}
          onClick={() => setSlideIdx((c) => Math.min(inspection.slides.length - 1, c + 1))}
          aria-label="Next slideshow slide"
          className="px-2.5 sm:px-3 py-1.5 rounded-lg bg-[#EA580C] hover:bg-[#C2410C] disabled:opacity-35 text-xs font-medium inline-flex items-center gap-1 cursor-pointer shrink-0"
        >
          <span className="hidden min-[420px]:inline">Next</span>
          <ChevronRight className="w-4 h-4" />
        </button>
      </div>
    </div>
  );
}
