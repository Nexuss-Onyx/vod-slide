import { Menu, Plus } from 'lucide-react';
import { VodLogo } from './VodBrandMarks';

interface TopBarProps {
  onToggleSidebar: () => void;
  onNewChat: () => void;
}

export function TopBar({ onToggleSidebar, onNewChat }: TopBarProps) {
  return (
    <header className="relative h-14 border-b border-[#E7DFD6] bg-white px-3 sm:px-6 flex items-center justify-between gap-2 sm:gap-4 shrink-0">
      {/* Dual-Brand Top Accent Hairline: Vod Plum -> Solar Tangerine -> Sunlit Apricot */}
      <div
        aria-hidden="true"
        className="absolute inset-x-0 top-0 h-[2.5px] bg-gradient-to-r from-[#2E2252] via-[#EA580C] to-[#FB923C]"
      />

      {/* Left: Chat History Drawer Toggle */}
      <button
        type="button"
        onClick={onToggleSidebar}
        aria-label="Toggle chat history"
        className="w-10 h-10 sm:w-9 sm:h-9 rounded-lg border border-[#E7DFD6] bg-white hover:bg-[#FFF3E8] hover:border-[#FDBA74] text-[#2E2252] flex items-center justify-center transition-colors cursor-pointer shrink-0 focus-visible:outline-2 focus-visible:outline-[#EA580C]"
      >
        <Menu className="w-4 h-4" />
      </button>

      {/* Center: Abstract Vod Logo + Slide App Lockup */}
      <div className="flex items-center gap-2 sm:gap-2.5 whitespace-nowrap shrink-0">
        <VodLogo className="w-7 h-7 shrink-0" />
        <div className="flex items-center gap-1.5">
          <span className="font-display text-[15px] font-bold tracking-tight text-[#2E2252]">
            Vod
          </span>
          <span aria-hidden="true" className="text-[#D6C9BA] font-normal">
            /
          </span>
          <span className="font-display text-[15px] font-semibold tracking-tight text-[#EA580C]">
            Slide
          </span>
        </div>
      </div>

      {/* Right: Primary New Chat CTA in Vod Sovereign Plum */}
      <button
        type="button"
        onClick={onNewChat}
        className="px-3 sm:px-4 py-2 text-xs font-medium text-white bg-[#2E2252] hover:bg-[#3E2E6E] rounded-lg transition-colors whitespace-nowrap shrink-0 inline-flex items-center gap-1.5 cursor-pointer focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-[#EA580C]"
      >
        <Plus className="w-3.5 h-3.5" />
        <span className="hidden min-[360px]:inline">New Chat</span>
        <span className="min-[360px]:hidden">New</span>
      </button>
    </header>
  );
}
