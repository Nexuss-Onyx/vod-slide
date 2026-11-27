import { Loader2, Presentation, X } from 'lucide-react';
import { type FormEvent, useEffect, useState } from 'react';
import type { PptxInspection, PptxThemePreset, SlideAttachment } from '../types/vod';
import { SlideDeckIcon } from './VodBrandMarks';

interface CreateDeckModalProps {
  isOpen: boolean;
  sessionId: string;
  onClose: () => void;
  onCreated: (file: SlideAttachment, inspection: PptxInspection) => void;
}

type DeckTemplateKey = 'executive' | 'keynote' | 'kpi_data' | 'blank';

const TEMPLATE_OPTIONS: Array<{
  id: DeckTemplateKey;
  label: string;
  desc: string;
}> = [
  { id: 'executive', label: 'Executive Briefing (4 slides)', desc: 'Cover, KPI stats, performance chart & next steps' },
  { id: 'keynote', label: 'Product Keynote (4 slides)', desc: 'Cover, positioning cards, rollout timeline & closing' },
  { id: 'kpi_data', label: 'Data & Scorecard (3 slides)', desc: 'Cover, revenue bar chart & comparison table' },
  { id: 'blank', label: 'Blank Starter Deck (2 slides)', desc: 'Clean title slide + blank content slide ready to customize' },
];

const DEFAULT_THEMES: PptxThemePreset[] = [
  { id: 'solar_amber', name: 'Vod Solar Amber', primary: 'EA580C', secondary: '2E2252', accent: 'FB923C', darkBg: '231B3D', surface: 'FFF7F0' },
  { id: 'midnight_executive', name: 'Midnight Executive', primary: '1E2761', secondary: '334155', accent: '3B82F6', darkBg: '151C48', surface: 'F1F5F9' },
  { id: 'warm_terracotta', name: 'Warm Terracotta', primary: 'B85042', secondary: '3D4B41', accent: 'D97757', darkBg: '2D2422', surface: 'F7F3EF' },
  { id: 'forest_moss', name: 'Forest & Moss', primary: '2C5F2D', secondary: '4A7C59', accent: '84A94C', darkBg: '1C3A1E', surface: 'F3F7F2' },
  { id: 'teal_trust', name: 'Teal Trust', primary: '028090', secondary: '05668D', accent: '00A896', darkBg: '0B3948', surface: 'F0F9FA' },
  { id: 'charcoal_minimal', name: 'Charcoal Minimal', primary: '36454F', secondary: '212121', accent: 'EA580C', darkBg: '1F2429', surface: 'F4F5F6' },
];

function buildSlidesForTemplate(template: DeckTemplateKey, title: string, subtitle: string) {
  if (template === 'blank') {
    return [
      {
        layout: 'cover',
        eyebrow: 'Presentation',
        title,
        subtitle: subtitle || 'Prepared with Vod Slide Engine',
        notes: 'Opening title slide.',
      },
      {
        layout: 'content',
        eyebrow: 'Overview',
        title: 'Key Agenda & Takeaways',
        bullets: [
          'Replace or edit these points directly inside the Slide Studio',
          'Add KPI stats, tables, charts, or timeline slides from the toolbar',
          'Record speaker notes for presenters below each slide',
        ],
        notes: 'Add speaker talking points here.',
      },
    ];
  }

  if (template === 'keynote') {
    return [
      {
        layout: 'cover',
        eyebrow: 'Product Keynote',
        title,
        subtitle: subtitle || 'Vision, differentiation, and phased rollout',
        notes: 'Set the stage with our core customer promise.',
      },
      {
        layout: 'cards',
        eyebrow: 'Capabilities',
        title: 'Three Core Pillars',
        cards: [
          { title: 'Speed at Scale', body: 'Sub-second orchestration across distributed teams and regions.' },
          { title: 'Enterprise Security', body: 'Role-based controls, audit logging, and SOC2 compliance.' },
          { title: 'Native Workflows', body: 'Zero-friction handoffs directly inside existing toolchains.' },
        ],
        notes: 'Highlight how all three pillars reinforce enterprise adoption.',
      },
      {
        layout: 'timeline',
        eyebrow: 'Roadmap',
        title: 'Release Milestones',
        timeline: [
          { step: 'M1', title: 'Design Partners', detail: 'Validate core workflows with 12 pilot accounts.' },
          { step: 'M2', title: 'Public Beta', detail: 'Self-serve onboarding and telemetry dashboards.' },
          { step: 'M3', title: 'General Release', detail: 'Global launch, pricing tiers, and enablement.' },
        ],
        notes: 'Review target dates and readiness criteria.',
      },
      {
        layout: 'closing',
        title: 'Thank You & Q&A',
        subtitle: 'Next steps for pilot onboarding',
        bullets: [
          'Schedule technical architecture review with solutions engineering',
          'Confirm pilot success criteria and rollout timeline',
        ],
        notes: 'Open the floor for stakeholder questions.',
      },
    ];
  }

  if (template === 'kpi_data') {
    return [
      {
        layout: 'cover',
        eyebrow: 'Performance Report',
        title,
        subtitle: subtitle || 'Quarterly metrics, variance tracking, and outlook',
        notes: 'Introduce the reporting period and scope.',
      },
      {
        layout: 'chart',
        eyebrow: 'Trajectory',
        title: 'Quarterly Revenue & Margin Trend',
        chartType: 'col',
        chartTitle: 'Quarterly Results ($M)',
        chartCategories: ['Q1', 'Q2', 'Q3', 'Q4'],
        chartSeries: [
          { name: 'Target', values: [12.0, 13.5, 15.0, 17.5] },
          { name: 'Actual', values: [12.4, 14.1, 15.8, 18.2] },
        ],
        calloutTitle: 'Key Signal',
        bullets: ['Four consecutive quarters above plan', 'Q4 closed +4.0% ahead of forecast'],
        notes: 'Highlight consistent execution across all four quarters.',
      },
      {
        layout: 'table',
        eyebrow: 'Scorecard',
        title: 'Metric Variance Summary',
        headers: ['Metric', 'Target', 'Actual', 'Variance'],
        rows: [
          ['Net Retention', '114%', '118%', '+4 pts'],
          ['Gross Margin', '72.0%', '74.5%', '+2.5 pts'],
          ['Onboarding Time', '14 days', '9 days', '-5 days'],
        ],
        calloutTitle: 'Summary',
        calloutText: 'Faster onboarding directly accelerated net expansion in enterprise cohorts.',
        notes: 'Confirm alignment on Q1 targets.',
      },
    ];
  }

  // executive
  return [
    {
      layout: 'cover',
      eyebrow: 'Executive Briefing',
      title,
      subtitle: subtitle || 'Strategic priorities, performance highlights, and next steps',
      notes: 'Welcome stakeholders to the executive review.',
    },
    {
      layout: 'stats',
      eyebrow: 'Performance',
      title: 'Headline Metrics',
      stats: [
        { value: '+18.4%', label: 'YoY Growth', delta: 'Ahead of 15% plan' },
        { value: '98.2%', label: 'SLA Reliability', delta: '+1.4 pts vs Q3' },
        { value: '$1.4M', label: 'Cost Efficiency', delta: 'Annualized run-rate' },
      ],
      calloutText: 'Operational initiatives delivered ahead of schedule across core teams.',
      notes: 'Call out the reliability lift alongside margin expansion.',
    },
    {
      layout: 'chart',
      eyebrow: 'Regional Breakdown',
      title: 'Output Comparison by Region',
      chartType: 'col',
      chartTitle: 'Throughput Index',
      chartCategories: ['North America', 'EMEA', 'APAC'],
      chartSeries: [
        { name: 'Prior Quarter', values: [88, 82, 79] },
        { name: 'Current Quarter', values: [96, 91, 89] },
      ],
      bullets: ['Every region improved by 8+ index points', 'EMEA posted strongest enterprise expansion'],
      notes: 'Walk through regional performance drivers.',
    },
    {
      layout: 'closing',
      title: 'Priority Next Steps',
      subtitle: 'Decisions required this week',
      bullets: [
        'Approve Q1 regional headcount allocation',
        'Lock in vendor renewal pricing before quarter close',
        'Distribute finalized board packet to leadership',
      ],
      notes: 'Confirm owners and dates before wrapping up.',
    },
  ];
}

export function CreateDeckModal({
  isOpen,
  sessionId,
  onClose,
  onCreated,
}: CreateDeckModalProps) {
  const [title, setTitle] = useState('Q2 Strategy & Operations Review');
  const [filename, setFilename] = useState('Q2_Strategy_Review.pptx');
  const [subtitle, setSubtitle] = useState('Executive Briefing · Leadership Team');
  const [template, setTemplate] = useState<DeckTemplateKey>('executive');
  const [themePreset, setThemePreset] = useState('solar_amber');
  const [themes, setThemes] = useState<PptxThemePreset[]>(DEFAULT_THEMES);
  const [isCreating, setIsCreating] = useState(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    if (!isOpen) return;
    fetch('/api/pptx/themes')
      .then((r) => (r.ok ? r.json() : null))
      .then((data: { themes?: PptxThemePreset[] } | null) => {
        if (data?.themes && data.themes.length > 0) {
          setThemes(data.themes);
        }
      })
      .catch(() => {
        // Keep defaults on transient fetch issues
      });
  }, [isOpen]);

  if (!isOpen) return null;

  const handleSubmit = async (e: FormEvent) => {
    e.preventDefault();
    if (!title.trim() || isCreating) return;
    setIsCreating(true);
    setError(null);
    try {
      const res = await fetch('/api/files/create', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          sessionId,
          title: title.trim(),
          subtitle: subtitle.trim(),
          filename: filename.trim() || `${title.trim().replace(/\s+/g, '_')}.pptx`,
          themePreset,
          slides: buildSlidesForTemplate(template, title.trim(), subtitle.trim()),
        }),
      });
      const data = await res.json();
      if (!res.ok) {
        throw new Error(data.error || 'Could not create presentation.');
      }
      onCreated(data.file, data.inspection);
      onClose();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to create deck.');
    } finally {
      setIsCreating(false);
    }
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="New Presentation"
      className="fixed inset-0 z-50 bg-[#2E2252]/40 backdrop-blur-[1px] flex items-center justify-center p-4"
    >
      <form
        onSubmit={handleSubmit}
        className="bg-white border border-[#E7DFD6] rounded-xl shadow-[0_20px_50px_rgba(46,34,82,0.2)] w-full max-w-xl max-h-[92dvh] flex flex-col overflow-hidden"
      >
        <div className="px-4 sm:px-5 py-3.5 sm:py-4 border-b border-[#E7DFD6] flex items-center justify-between gap-3 sm:gap-4 bg-[#FAF8F6]">
          <div className="flex items-center gap-3 min-w-0">
            <SlideDeckIcon className="w-8 h-8 shrink-0" />
            <div className="min-w-0">
              <h2 className="font-display text-sm sm:text-base font-bold text-[#1E1935]">
                New Presentation
              </h2>
              <p className="text-xs text-[#5C5368] truncate">
                Choose a layout and color theme to start editing.
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close new deck dialog"
            className="p-2 rounded-lg text-[#5C5368] hover:text-[#2E2252] hover:bg-[#E7DFD6]/60 cursor-pointer shrink-0"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-4 sm:p-5 space-y-4">
          {error && (
            <div className="rounded-lg border border-red-200 bg-red-50 px-3.5 py-2 text-xs text-red-700">
              {error}
            </div>
          )}

          <div>
            <label htmlFor="new-deck-title" className="block text-xs font-semibold text-[#1E1935] mb-1">
              Presentation Title
            </label>
            <input
              id="new-deck-title"
              type="text"
              required
              value={title}
              onChange={(e) => setTitle(e.target.value)}
              className="w-full rounded-lg border border-[#D6C9BA] px-3 py-2 text-sm text-[#1E1935] focus:outline-none focus:border-[#EA580C]"
            />
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
            <div>
              <label htmlFor="new-deck-subtitle" className="block text-xs font-semibold text-[#1E1935] mb-1">
                Subtitle
              </label>
              <input
                id="new-deck-subtitle"
                type="text"
                value={subtitle}
                onChange={(e) => setSubtitle(e.target.value)}
                className="w-full rounded-lg border border-[#D6C9BA] px-3 py-2 text-sm text-[#1E1935] focus:outline-none focus:border-[#EA580C]"
              />
            </div>

            <div>
              <label htmlFor="new-deck-filename" className="block text-xs font-semibold text-[#1E1935] mb-1">
                File Name
              </label>
              <input
                id="new-deck-filename"
                type="text"
                value={filename}
                onChange={(e) => setFilename(e.target.value)}
                className="w-full rounded-lg border border-[#D6C9BA] px-3 py-2 text-sm font-mono-tabular text-[#1E1935] focus:outline-none focus:border-[#EA580C]"
              />
            </div>
          </div>

          <div>
            <div className="text-xs font-semibold text-[#1E1935] mb-2">Starter Structure</div>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
              {TEMPLATE_OPTIONS.map((opt) => (
                <button
                  key={opt.id}
                  type="button"
                  onClick={() => setTemplate(opt.id)}
                  className={`p-3 rounded-lg border text-left transition-colors cursor-pointer ${
                    template === opt.id
                      ? 'border-[#EA580C] bg-[#FFF3E8]/70'
                      : 'border-[#E7DFD6] bg-white hover:border-[#FDBA74]'
                  }`}
                >
                  <div className="text-xs font-semibold text-[#1E1935]">{opt.label}</div>
                  <div className="text-[11px] text-[#5C5368] mt-0.5 leading-snug">{opt.desc}</div>
                </button>
              ))}
            </div>
          </div>

          <div>
            <div className="text-xs font-semibold text-[#1E1935] mb-2">Theme Palette</div>
            <div className="grid grid-cols-1 min-[380px]:grid-cols-2 sm:grid-cols-3 gap-2">
              {themes.map((th) => (
                <button
                  key={th.id}
                  type="button"
                  onClick={() => setThemePreset(th.id)}
                  className={`px-2.5 py-2 rounded-lg border flex items-center gap-2 text-left transition-colors cursor-pointer ${
                    themePreset === th.id
                      ? 'border-[#EA580C] bg-[#FFF3E8]/70'
                      : 'border-[#E7DFD6] bg-white hover:border-[#FDBA74]'
                  }`}
                >
                  <span className="flex items-center -space-x-1 shrink-0">
                    <span
                      style={{ backgroundColor: `#${th.primary}` }}
                      className="w-3.5 h-3.5 rounded-full border border-white"
                    />
                    <span
                      style={{ backgroundColor: `#${th.secondary}` }}
                      className="w-3.5 h-3.5 rounded-full border border-white"
                    />
                    <span
                      style={{ backgroundColor: `#${th.accent}` }}
                      className="w-3.5 h-3.5 rounded-full border border-white"
                    />
                  </span>
                  <span className="text-[11.5px] font-medium text-[#1E1935] truncate">{th.name}</span>
                </button>
              ))}
            </div>
          </div>
        </div>

        <div className="px-5 py-3.5 border-t border-[#E7DFD6] bg-[#FAF8F6] flex items-center justify-end gap-2">
          <button
            type="button"
            onClick={onClose}
            className="px-3.5 py-2 rounded-lg text-xs font-medium text-[#5C5368] hover:text-[#1E1935] hover:bg-[#E7DFD6]/50 cursor-pointer"
          >
            Cancel
          </button>
          <button
            type="submit"
            disabled={!title.trim() || isCreating}
            className="px-4 py-2 rounded-lg text-xs font-semibold text-white bg-[#EA580C] hover:bg-[#C2410C] disabled:opacity-50 inline-flex items-center gap-1.5 cursor-pointer"
          >
            {isCreating ? (
              <Loader2 className="w-3.5 h-3.5 animate-spin" />
            ) : (
              <Presentation className="w-3.5 h-3.5" />
            )}
            <span>{isCreating ? 'Building Deck...' : 'Create Deck'}</span>
          </button>
        </div>
      </form>
    </div>
  );
}
