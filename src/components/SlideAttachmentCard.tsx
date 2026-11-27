import { FileSearch } from 'lucide-react';
import type { SlideAttachment } from '../types/vod';
import { formatBytes } from '../utils/format';
import { SlideDeckIcon } from './VodBrandMarks';

interface SlideAttachmentRowProps {
  attachments: SlideAttachment[];
  activeFileId: string | null;
  onOpenFile: (file: SlideAttachment) => void;
  onViewAllFiles: () => void;
}

export function SlideAttachmentRow({
  attachments,
  activeFileId,
  onOpenFile,
  onViewAllFiles,
}: SlideAttachmentRowProps) {
  if (!attachments || attachments.length === 0) {
    return null;
  }

  return (
    <div className="mt-4 flex flex-wrap items-center gap-3">
      {attachments.map((file) => {
        const isActive = activeFileId === file.id;
        return (
          <button
            key={file.id}
            type="button"
            onClick={() => onOpenFile(file)}
            aria-label={`Open ${file.filename} in PowerPoint slide viewer`}
            className={`group max-w-full rounded-xl border px-3 sm:px-3.5 py-2.5 flex items-center gap-2.5 sm:gap-3 text-left transition-all cursor-pointer focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-[#EA580C] ${
              isActive
                ? 'border-[#EA580C] bg-[#FFF3E8]/80 shadow-[0_1px_3px_rgba(234,88,12,0.14)]'
                : 'border-[#E7DFD6] bg-[#FAF8F6] hover:bg-[#FFF3E8]/55 hover:border-[#FDBA74]'
            }`}
          >
            <SlideDeckIcon className="w-9 h-9 sm:w-10 sm:h-10 shrink-0" />
            <div className="min-w-0 pr-1">
              <div className="text-[13px] sm:text-[13.5px] font-semibold text-[#1E1935] leading-tight truncate max-w-[180px] sm:max-w-[230px]">
                {file.filename}
              </div>
              <div className="text-[11.5px] sm:text-[12px] text-[#5C5368] font-mono-tabular mt-0.5 whitespace-nowrap">
                PPTX · {file.slideCount} {file.slideCount === 1 ? 'slide' : 'slides'} · {formatBytes(file.sizeBytes)}
              </div>
            </div>
          </button>
        );
      })}

      <button
        type="button"
        onClick={onViewAllFiles}
        className="rounded-xl border border-[#E7DFD6] bg-white hover:bg-[#FAF8F6] hover:border-[#FDBA74] px-3.5 py-2.5 flex items-center gap-2 text-[12.5px] font-medium text-[#2E2252] hover:text-[#C2410C] transition-colors cursor-pointer whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-[#EA580C]"
      >
        <FileSearch className="w-4 h-4 text-[#EA580C] shrink-0" />
        <span>All decks</span>
      </button>
    </div>
  );
}
