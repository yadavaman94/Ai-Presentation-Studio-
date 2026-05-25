export type SlideLayout = "title" | "bullets" | "two-column" | "quote" | "stat" | "image-grid";

export interface Slide {
  id: string;
  title: string;
  subtitle?: string;
  layout: SlideLayout;
  content?: string[]; // Bullet lists or paragraphs
  column1?: string[]; // Split list left
  column2?: string[]; // Split list right
  quote?: string;
  quoteAuthor?: string;
  statNumber?: string;
  statLabel?: string;
  visualHint: string;
  // Optional client-only visual details
  accentColor?: string;
  backgroundImage?: string;
  backgroundImageOpacity?: number;
}

export type TemplateId = 
  | "carbon" 
  | "oceanic" 
  | "warm-editorial" 
  | "creative-bold" 
  | "forest-calm" 
  | "midnight-royal";

export interface TemplateStyle {
  id: TemplateId;
  name: string;
  description: string;
  bgColor: string;
  slideBgColor: string;
  textColor: string;
  primaryAccent: string;
  secondaryAccent: string;
  fontFamily: string;
  headingFont: string;
  badgeStyle: string;
  cardStyle: string;
  borderStyle: string;
}

export interface Presentation {
  title: string;
  subtitle: string;
  slides: Slide[];
}
