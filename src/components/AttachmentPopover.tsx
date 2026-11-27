import { Eye, Loader2, Plus, Upload, X } from 'lucide-react';
import { useEffect, useRef } from 'react';
import type { SlideAttachment } from '../types/vod';
import { categorizeFilesByTime, formatBytes, formatClockTime } from '../utils/format';
import { SlideDeckIcon } from './VodBrandMarks';

interface AttachmentPopoverProps {
  isOpen: boolean;
  files: SlideAttachment[];
  isUploading: boolean;
  uploadError: string | null;
  onClose: () => void;
  onTriggerUpload: () => void;
  onCreateNewDeck: () => void;
  onSelectFileToAttach: (file: SlideAttachment) => void;
  onPreviewFile: (file: SlideAttachment) => void;
}

export function AttachmentPopover({
  isOpen,
  files,
  isUploading,
  uploadError,
  onClose,
  onTriggerUpload,
  onCreateNewDeck,
  onSelectFileToAttach,
  onPreviewFile,
}: AttachmentPopoverProps) {
  const popoverRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!isOpen) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    const handleClickOutside = (e: MouseEvent) => {
      const target = e.target as HTMLElement | null;
      if (target?.closest('[data-attachment-trigger="true"]')) {
        return;
      }
      if (popoverRef.current && !popoverRef.current.contains(target)) {
        onClose();
      }
    };
    window.addEventListener('keydown', handleKey);
    window.addEventListener('mousedown', handleClickOutside);
    return () => {
      window.removeEventListener('keydown', handleKey);
      window.removeEventListener('mousedown', handleClickOutside);
    };
  }, [isOpen, onClose]);

  if (!isOpen) return null;

  const groups = categorizeFilesByTime(files);

  return (
    <div
      ref={popoverRef}
      role="dialog"
      aria-label="Recent presentations and upload"
      className="absolute bottom-full left-0 mb-2 w-[min(calc(100vw-2rem),24rem)] rounded-xl border border-[#E7DFD6] bg-white shadow-[0_12px_32px_rgba(46,34,82,0.14)] z-30 overflow-hidden"
    >
      <div className="px-3.5 py-2.5 border-b border-[#E7DFD6] flex items-center justify-between gap-2 bg-[#FAF8F6]">
        <div className="flex items-center gap-1.5">
          <button
            type="button"
            disabled={isUploading}
            onClick={onTriggerUpload}
            className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg bg-[#EA580C] hover:bg-[#C2410C] text-white text-xs font-medium transition-colors cursor-pointer whitespace-nowrap shrink-0 disabled:opacity-50 focus-visible:outline-2 focus-visible:outline-[#EA580C]"
          >
            {isUploading ? (
              <Loader2 className="w-3.5 h-3.5 animate-spin" />
            ) : (
              <Upload className="w-3.5 h-3.5" />
            )}
            <span>{isUploading ? 'Uploading...' : 'Upload .pptx'}</span>
          </button>

          <button
            type="button"
            onClick={() => {
              onClose();
              onCreateNewDeck();
            }}
            className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg bg-white hover:bg-[#FFF3E8] text-[#2E2252] hover:text-[#C2410C] border border-[#D6C9BA] text-xs font-medium transition-colors cursor-pointer whitespace-nowrap shrink-0"
          >
            <Plus className="w-3.5 h-3.5 text-[#EA580C]" />
            <span>New Deck</span>
          </button>
        </div>

        <button
          type="button"
          onClick={onClose}
          aria-label="Close attachments menu"
          className="p-1.5 rounded-lg text-[#5C5368] hover:text-[#2E2252] hover:bg-[#E7DFD6]/60 cursor-pointer"
        >
          <X className="w-3.5 h-3.5" />
        </button>
      </div>

      {uploadError && (
        <div className="px-3.5 py-2 bg-red-50 border-b border-red-200 text-xs text-red-700">
          {uploadError}
        </div>
      )}

      <div className="max-h-72 overflow-y-auto p-2.5 space-y-3">
        {groups.length === 0 ? (
          <div className="py-6 text-center text-xs text-[#5C5368]">
            No presentations yet. Upload a .pptx deck to begin.
          </div>
        ) : (
          groups.map((group) => (
            <div key={group.label}>
              <div className="px-2 pb-1 text-[11px] font-semibold text-[#5C5368]">
                {group.label}
              </div>
              <div className="space-y-1">
                {group.files.map((file) => (
                  <div
                    key={file.id}
                    className="flex items-center gap-2 rounded-lg px-2 py-1.5 hover:bg-[#FFF3E8]/70 transition-colors"
                  >
                    <button
                      type="button"
                      onClick={() => {
                        onSelectFileToAttach(file);
                        onClose();
                      }}
                      className="flex-1 min-w-0 flex items-center gap-2.5 text-left cursor-pointer"
                    >
                      <SlideDeckIcon className="w-8 h-8 shrink-0" />
                      <div className="min-w-0">
                        <div className="text-xs font-semibold text-[#1E1935] truncate">
                          {file.filename}
                        </div>
                        <div className="text-[11px] text-[#5C5368] font-mono-tabular truncate">
                          {file.slideCount} slides · {formatBytes(file.sizeBytes)} · {formatClockTime(file.updatedAt)}
                        </div>
                      </div>
                    </button>

                    <button
                      type="button"
                      onClick={() => {
                        onPreviewFile(file);
                        onClose();
                      }}
                      aria-label={`Preview ${file.filename}`}
                      className="p-1.5 rounded-lg text-[#5C5368] hover:text-[#EA580C] hover:bg-white cursor-pointer shrink-0"
                    >
                      <Eye className="w-3.5 h-3.5" />
                    </button>
                  </div>
                ))}
              </div>
            </div>
          ))
        )}
      </div>
    </div>
  );
}
