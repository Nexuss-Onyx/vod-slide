interface MarkProps {
  className?: string;
}

/**
 * Abstract Vod Brand Logo: interlocking folded prism ribbons representing
 * Vod's unified suite architecture (plum master planes + Vod Slide tangerine ribbon).
 */
export function VodLogo({ className = 'w-7 h-7' }: MarkProps) {
  return (
    <svg
      viewBox="0 0 36 36"
      fill="none"
      aria-hidden="true"
      className={className}
    >
      {/* Left ascending structural plane — Vod Sovereign Plum */}
      <path
        d="M5.5 8.5L13.5 6L18.5 23.5L11.5 28.5L5.5 8.5Z"
        fill="#2E2252"
      />
      {/* Upper intersecting facet — Deep Amethyst */}
      <path
        d="M13.5 6L21.5 11.5L18.5 23.5L13.5 6Z"
        fill="#4A3680"
      />
      {/* Right kinetic ribbon — Vod Slide Solar Tangerine */}
      <path
        d="M23.5 7.5L31 10L23.5 29.5L16.5 26.5L23.5 7.5Z"
        fill="var(--app-accent, #EA580C)"
      />
      {/* Crystalline highlight fold — Sunlit Apricot */}
      <path
        d="M23.5 7.5L26.5 15.5L19.8 18.2L23.5 7.5Z"
        fill="var(--app-accent-light, #FB923C)"
        fillOpacity="0.9"
      />
    </svg>
  );
}

/**
 * Distinct Vod Slide layered widescreen deck badge (warm tangerine-amber, distinct from PowerPoint brick-red)
 */
export function SlideDeckIcon({ className = 'w-10 h-10' }: MarkProps) {
  return (
    <svg
      viewBox="0 0 40 40"
      fill="none"
      aria-hidden="true"
      className={className}
    >
      {/* Back stacked slide frame */}
      <rect
        x="8"
        y="6"
        width="28"
        height="22"
        rx="4"
        fill="#FFF3E8"
        stroke="#FDBA74"
        strokeWidth="1.25"
      />
      {/* Main widescreen slide canvas */}
      <rect
        x="6"
        y="10"
        width="28"
        height="22"
        rx="4"
        fill="#FFFFFF"
        stroke="#FB923C"
        strokeWidth="1.25"
      />
      {/* Header accent bar */}
      <rect x="10" y="14" width="14" height="3.2" rx="1" fill="#EA580C" />
      {/* Sub-caption line */}
      <rect x="10" y="19" width="9" height="2" rx="1" fill="#FDBA74" />
      {/* Mini slide chart / visual bars */}
      <rect x="22" y="19.5" width="3" height="8" rx="0.9" fill="#FB923C" />
      <rect x="26" y="16.5" width="3" height="11" rx="0.9" fill="#F97316" />
      <rect x="30" y="21.5" width="2" height="6" rx="0.9" fill="#C2410C" />
      {/* Foreground Slide Monogram Tile */}
      <rect x="3" y="21" width="16" height="14" rx="3.5" fill="#C2410C" />
      <path
        d="M13.3 25.4C13.3 24.8 12.6 24.4 11.4 24.4C10.1 24.4 9.5 24.9 9.5 25.5C9.5 26.1 10.1 26.4 11.5 26.7C13.3 27.1 14.2 27.7 14.2 29.1C14.2 30.6 12.9 31.5 11.1 31.5C9.4 31.5 8.1 30.7 8 29.4H9.7C9.8 30 10.4 30.3 11.2 30.3C12.1 30.3 12.6 29.9 12.6 29.2C12.6 28.6 12 28.3 10.7 28C8.9 27.6 8 27 8 25.6C8 24.2 9.2 23.3 11.1 23.3C12.8 23.3 13.9 24.1 14 25.4H13.3Z"
        fill="#FFFFFF"
      />
    </svg>
  );
}
