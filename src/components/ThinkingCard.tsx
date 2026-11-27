import { Brain, ChevronDown, ChevronRight } from 'lucide-react';
import { useEffect, useRef, useState } from 'react';

interface ThinkingCardProps {
  thoughtText: string;
  isStreaming: boolean;
}

export function ThinkingCard({ thoughtText, isStreaming }: ThinkingCardProps) {
  const [isOpen, setIsOpen] = useState(isStreaming);
  const prevStreamingRef = useRef(isStreaming);
  const scrollRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (isStreaming && !prevStreamingRef.current) {
      setIsOpen(true);
    } else if (!isStreaming && prevStreamingRef.current) {
      setIsOpen(false);
    }
    prevStreamingRef.current = isStreaming;
  }, [isStreaming]);

  useEffect(() => {
    if (isOpen && isStreaming && scrollRef.current) {
      scrollRef.current.scrollTop = scrollRef.current.scrollHeight;
    }
  }, [thoughtText, isOpen, isStreaming]);

  if (!thoughtText) return null;

  return (
    <div className="mb-2.5">
      <button
        type="button"
        aria-expanded={isOpen}
        onClick={() => setIsOpen((v) => !v)}
        className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-md bg-[#FAF8F6] hover:bg-[#FFF3E8] border border-[#E7DFD6] text-xs font-medium text-[#2E2252] hover:text-[#C2410C] transition-colors cursor-pointer whitespace-nowrap"
      >
        <Brain className="w-3.5 h-3.5 text-[#EA580C]" />
        <span>{isStreaming ? 'Thinking...' : 'Thought process'}</span>
        {isOpen ? (
          <ChevronDown className="w-3 h-3 text-[#5C5368]" />
        ) : (
          <ChevronRight className="w-3 h-3 text-[#5C5368]" />
        )}
      </button>

      {isOpen && (
        <div
          ref={scrollRef}
          className="mt-1.5 max-h-48 overflow-y-auto rounded-lg border border-[#E7DFD6] bg-[#FAF8F6] px-3.5 py-2.5 text-xs leading-relaxed text-[#5C5368] font-mono-tabular whitespace-pre-wrap"
        >
          {thoughtText}
        </div>
      )}
    </div>
  );
}
