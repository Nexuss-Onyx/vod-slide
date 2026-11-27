import { Download, Eye, Loader2, Plus, X } from 'lucide-react';
import { useState } from 'react';
import type { SlideAttachment } from '../types/vod';
import { downloadPptxFile } from '../utils/downloadPptx';
import { categorizeFilesByTime, formatBytes, formatClockTime } from '../utils/format';
import { SlideDeckIcon } from './VodBrandMarks';

interface AllFilesModalProps {
  isOpen: boolean;
  title: string;
  files: SlideAttachment[];
  onClose: () => void;
  onOpenFile: (file: SlideAttachment) => void;
  onCreateNewDeck?: () => void;
}

export function AllFilesModal({
  isOpen,
  title,
  files,
  onClose,
  onOpenFile,
  onCreateNewDeck,
}: AllFilesModalProps) {
  const [downloadingId, setDownloadingId] = useState<string | null>(null);
  const [downloadError, setDownloadError] = useState<string | null>(null);

  if (!isOpen) return null;

  const groups = categorizeFilesByTime(files);

  const handleDownload = async (file: SlideAttachment) => {
    if (downloadingId) return;
    setDownloadingId(file.id);
    setDownloadError(null);
    try {
      await downloadPptxFile(file);
    } catch (err) {
      setDownloadError(
        err instanceof Error ? err.message : `Failed to download ${file.filename}.`,
      );
    } finally {
      setDownloadingId(null);
    }
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label={title}
      className="fixed inset-0 z-50 bg-[#2E2252]/40 backdrop-blur-[1px] flex items-center justify-center p-4"
    >
      <div className="bg-white border border-[#E7DFD6] rounded-xl shadow-[0_20px_50px_rgba(46,34,82,0.2)] w-full max-w-2xl max-h-[88dvh] flex flex-col overflow-hidden">
        <div className="px-4 sm:px-5 py-3 sm:py-4 border-b border-[#E7DFD6] flex items-center justify-between gap-3 sm:gap-4 bg-[#FAF8F6]">
          <div className="min-w-0">
            <h2 className="font-display text-sm sm:text-base font-bold text-[#1E1935] truncate">{title}</h2>
            <p className="text-xs text-[#5C5368] font-mono-tabular mt-0.5">
              {files.length} presentation deck{files.length === 1 ? '' : 's'}
            </p>
          </div>
          <div className="flex items-center gap-1.5 sm:gap-2 shrink-0">
            {onCreateNewDeck && (
              <button
                type="button"
                onClick={() => {
                  onClose();
                  onCreateNewDeck();
                }}
                className="px-2.5 sm:px-3 py-1.5 rounded-lg text-xs font-medium text-white bg-[#EA580C] hover:bg-[#C2410C] inline-flex items-center gap-1.5 cursor-pointer whitespace-nowrap"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>New Deck</span>
              </button>
            )}
            <button
              type="button"
              onClick={onClose}
              aria-label="Close files dialog"
              className="p-2 rounded-lg text-[#5C5368] hover:text-[#2E2252] hover:bg-[#E7DFD6]/60 cursor-pointer"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </div>

        <div className="flex-1 overflow-y-auto p-3 sm:p-4 space-y-4">
          {downloadError && (
            <div className="px-3 py-2 rounded-lg border border-red-200 bg-red-50 text-xs text-red-700">
              {downloadError}
            </div>
          )}

          {groups.length === 0 ? (
            <div className="p-8 text-center text-sm text-[#5C5368]">
              No presentation files in this task yet.
            </div>
          ) : (
            groups.map((group) => (
              <div key={group.label}>
                <div className="px-1 pb-1.5 text-xs font-semibold text-[#5C5368]">
                  {group.label}
                </div>
                <div className="divide-y divide-[#F3EFEA] border border-[#E7DFD6] rounded-xl overflow-hidden">
                  {group.files.map((file) => {
                    const isBusy = downloadingId === file.id;
                    return (
                      <div
                        key={file.id}
                        className="px-3 sm:px-4 py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-2.5 sm:gap-4 hover:bg-[#FAF8F6] transition-colors"
                      >
                        <div className="flex items-center gap-3 min-w-0">
                          <SlideDeckIcon className="w-9 h-9 shrink-0" />
                          <div className="min-w-0">
                            <div className="text-sm font-semibold text-[#1E1935] truncate">
                              {file.filename}
                            </div>
                            <div className="text-xs text-[#5C5368] font-mono-tabular mt-0.5 truncate">
                              PPTX · {file.slideCount} {file.slideCount === 1 ? 'slide' : 'slides'} · {formatBytes(file.sizeBytes)} · {formatClockTime(file.updatedAt)}
                            </div>
                          </div>
                        </div>

                        <div className="flex items-center justify-end gap-2 shrink-0">
                          <button
                            type="button"
                            onClick={() => {
                              onOpenFile(file);
                              onClose();
                            }}
                            className="px-3 py-1.5 rounded-lg text-xs font-medium text-[#2E2252] bg-white border border-[#E7DFD6] hover:border-[#EA580C] hover:text-[#EA580C] inline-flex items-center gap-1.5 cursor-pointer whitespace-nowrap"
                          >
                            <Eye className="w-3.5 h-3.5" />
                            <span>Open</span>
                          </button>
                          <button
                            type="button"
                            disabled={Boolean(downloadingId)}
                            onClick={() => void handleDownload(file)}
                            className="px-3 py-1.5 rounded-lg text-xs font-medium text-white bg-[#EA580C] hover:bg-[#C2410C] disabled:opacity-60 inline-flex items-center gap-1.5 whitespace-nowrap cursor-pointer"
                          >
                            {isBusy ? (
                              <Loader2 className="w-3.5 h-3.5 animate-spin" />
                            ) : (
                              <Download className="w-3.5 h-3.5" />
                            )}
                            <span>{isBusy ? 'Saving...' : 'Download'}</span>
                          </button>
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            ))
          )}
        </div>
      </div>
    </div>
  );
}
