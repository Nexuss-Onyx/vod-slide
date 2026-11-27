export type SlideViewerMode = 'slides' | 'structure' | 'xml';

export interface SlideAttachment {
  id: string;
  sessionId: string;
  filename: string;
  title: string;
  sizeBytes: number;
  createdAt: string;
  updatedAt: string;
  version: number;
  summary: string;
  slideCount: number;
  wordCount: number;
  source: 'generated' | 'uploaded' | 'edited';
}

export interface AgentToolStep {
  id: string;
  toolName: string;
  label: string;
  status: 'started' | 'processing' | 'finished' | 'error';
  summary?: string;
  timestamp: string;
}

export interface ChatMessage {
  id: string;
  sessionId: string;
  role: 'user' | 'assistant';
  content: string;
  createdAt: string;
  thoughtText?: string;
  toolSteps?: AgentToolStep[];
  attachments?: SlideAttachment[];
  error?: string;
}

export interface ChatSession {
  id: string;
  title: string;
  createdAt: string;
  updatedAt: string;
  messageCount: number;
  fileCount: number;
}

export interface SlideComment {
  id: string;
  slideIndex: number;
  author: string;
  date: string;
  text: string;
}

export interface SlideTextParagraph {
  text: string;
  bold?: boolean;
  italic?: boolean;
  fontSizePt?: number;
  color?: string;
  align?: 'left' | 'center' | 'right';
  bullet?: boolean;
}

export interface SlideTableCell {
  text: string;
  fillColor?: string;
  textColor?: string;
  bold?: boolean;
  align?: 'left' | 'center' | 'right';
}

export interface SlideChartSeries {
  name: string;
  values: number[];
  color?: string;
}

export type SlideElement =
  | {
      kind: 'shape';
      x: number;
      y: number;
      w: number;
      h: number;
      shapeType: 'rect' | 'roundRect' | 'ellipse' | 'line';
      fillColor?: string;
      fillOpacity?: number;
      lineColor?: string;
      lineWidthPt?: number;
      valign?: 'top' | 'middle' | 'bottom';
      paragraphs: SlideTextParagraph[];
    }
  | {
      kind: 'table';
      x: number;
      y: number;
      w: number;
      h: number;
      rows: SlideTableCell[][];
    }
  | {
      kind: 'chart';
      x: number;
      y: number;
      w: number;
      h: number;
      chartType: 'bar' | 'col' | 'line' | 'pie' | 'doughnut';
      title?: string;
      categories: string[];
      series: SlideChartSeries[];
    }
  | {
      kind: 'image';
      x: number;
      y: number;
      w: number;
      h: number;
      dataUrl: string;
      alt?: string;
    };

export interface ParsedSlide {
  index: number;
  partName: string;
  title: string;
  backgroundColor: string;
  elements: SlideElement[];
  notes: string;
  wordCount: number;
  xml: string;
}

export interface PptxThemePalette {
  name: string;
  colors: Record<string, string>;
}

export interface PptxInspection {
  file: SlideAttachment;
  slideWidthIn: number;
  slideHeightIn: number;
  slideCount: number;
  wordCount: number;
  tableCount: number;
  chartCount: number;
  theme: PptxThemePalette;
  slides: ParsedSlide[];
  comments: SlideComment[];
  plainText: string;
  markdownPreview: string;
  presentationXml: string;
  validation: {
    valid: boolean;
    errors: string[];
  };
}

export interface PptxThemePreset {
  id: string;
  name: string;
  primary: string;
  secondary: string;
  accent: string;
  darkBg: string;
  surface: string;
}

export interface WorkspaceSnapshot {
  sessions: ChatSession[];
  files: SlideAttachment[];
}

