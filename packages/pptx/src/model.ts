/**
 * Normalized PresentationML model built on shared OOXML core, DrawingML, and OMML types.
 */

import type { RelationshipMap, SafeXmlNode, SafeZipPackage } from '@ooxml-renderer/core';
import type {
  BoxTransform2D,
  DrawingFill,
  DrawingStroke,
  DrawingTheme,
  OuterShadowEffect,
  PresetAdjustments,
  TextBodyProps,
} from '@ooxml-renderer/drawingml';
import type { OmmlParseResult } from '@ooxml-renderer/omml';

export interface PptxPlaceholderInfo {
  type?: string;
  idx?: number;
}

export interface PptxRunStyle {
  fontFamily?: string;
  fontSizePt?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  href?: string;
}

export interface PptxTextRun {
  kind: 'text';
  text: string;
  style: PptxRunStyle;
}

export interface PptxTextMath {
  kind: 'math';
  parsed: OmmlParseResult;
}

export interface PptxTextBreak {
  kind: 'break';
}

export type PptxParagraphItem = PptxTextRun | PptxTextMath | PptxTextBreak;

export interface PptxTextParagraph {
  alignment?: 'left' | 'center' | 'right' | 'justify';
  bulletChar?: string;
  /** Optional auto-numbering format (a:buAutoNum@type). */
  autoNumType?: string;
  autoNumStartAt?: number;
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  /** CSS line-height multiplier (PowerPoint single spacing is 1.2em). */
  lineHeight?: number;
  /** Effective default font size for this paragraph (used for empty paragraphs and spacing). */
  fontSizePt?: number;
  items: PptxParagraphItem[];
}

/** Raw paragraph-level properties from a:lvlNpPr (a:pPr) defaults, inherited across master/layout/shape. */
export interface PptxParagraphStyle {
  alignment?: PptxTextParagraph['alignment'];
  bulletChar?: string;
  autoNumType?: string;
  autoNumStartAt?: number;
  /** Absolute spacing from a:spcBef/a:spcAft/a:spcPts (points). */
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  /** Relative spacing from a:spcBef/a:spcAft/a:spcPct (fraction of single line height, 0.2 = 20%). */
  spaceBeforePct?: number;
  spaceAfterPct?: number;
  /** Line spacing from a:lnSpc/a:spcPct (fraction of single line spacing, 0.9 = 90%). */
  lineHeightPct?: number;
  /** Line spacing from a:lnSpc/a:spcPts (absolute points). */
  lineHeightPt?: number;
  /** Default run style from a:defRPr. */
  runStyle?: PptxRunStyle;
}

export interface PptxTextBody {
  props: TextBodyProps;
  fontScale?: number; // 0..1 from a:normAutofit@fontScale
  /** Inherited level-1 default run style from placeholder lstStyle (for layout/master matching). */
  placeholderRunStyle?: PptxRunStyle;
  /** Inherited level-1 paragraph style from placeholder lstStyle (for layout/master matching). */
  placeholderParagraphStyle?: PptxParagraphStyle;
  paragraphs: PptxTextParagraph[];
}

export interface PptxBaseNode {
  id: string;
  path: string;
  name?: string;
  hidden?: boolean;
  transform: BoxTransform2D;
  placeholder?: PptxPlaceholderInfo;
}

export interface PptxShapeNode extends PptxBaseNode {
  kind: 'shape';
  preset: string;
  adjustments: PresetAdjustments;
  customPaths?: string[];
  fill: DrawingFill | null;
  stroke: DrawingStroke | null;
  shadow: OuterShadowEffect | null;
  textBody?: PptxTextBody;
}

export interface PptxPicNode extends PptxBaseNode {
  kind: 'pic';
  packagePath?: string;
  externalUrl?: string;
  preset?: string;
  srcRect?: { l: number; t: number; r: number; b: number };
  alt?: string;
  stroke: DrawingStroke | null;
}

export interface PptxTableCell {
  colSpan: number;
  rowSpan: number;
  hMerge?: boolean;
  vMerge?: boolean;
  fillColor?: string;
  textColor?: string;
  bold?: boolean;
  textBody?: PptxTextBody;
  borders?: {
    top?: DrawingStroke | null;
    right?: DrawingStroke | null;
    bottom?: DrawingStroke | null;
    left?: DrawingStroke | null;
  };
}

export interface PptxTableRow {
  heightPx: number;
  cells: PptxTableCell[];
}

export interface PptxTableNode extends PptxBaseNode {
  kind: 'table';
  colWidthsPx: number[];
  rows: PptxTableRow[];
}

export interface PptxGroupNode extends PptxBaseNode {
  kind: 'group';
  children: PptxNode[];
}

export interface PptxMathNode extends PptxBaseNode {
  kind: 'math';
  parsed: OmmlParseResult;
}

export type PptxNode =
  | PptxShapeNode
  | PptxPicNode
  | PptxTableNode
  | PptxGroupNode
  | PptxMathNode;

export interface PptxBackground {
  fill: DrawingFill | null;
  basePartPath: string;
  rels: RelationshipMap;
}

export interface PptxMaster {
  path: string;
  theme: DrawingTheme;
  background: PptxBackground | null;
  nodes: PptxNode[];
  placeholders: PptxShapeNode[];
  titleStyle?: PptxRunStyle;
  bodyStyle?: PptxRunStyle;
  titleParagraphStyle?: PptxParagraphStyle;
  bodyParagraphStyle?: PptxParagraphStyle;
}

export interface PptxLayout {
  path: string;
  masterPath?: string;
  showMasterSp: boolean;
  background: PptxBackground | null;
  nodes: PptxNode[];
  placeholders: PptxShapeNode[];
}

export interface PptxSlide {
  index: number;
  path: string;
  layoutPath?: string;
  masterPath?: string;
  showMasterSp: boolean;
  background: PptxBackground | null;
  /** True while nodes have not yet been parsed (when lazySlides is enabled). */
  nodesLazy: boolean;
  getNodes(): Promise<PptxNode[]>;
  getLoadedNodes(): PptxNode[] | null;
}

export interface PptxPresentation {
  pkg: SafeZipPackage;
  slideWidthPx: number;
  slideHeightPx: number;
  tableStyles: Map<string, SafeXmlNode>;
  masters: Map<string, PptxMaster>;
  layouts: Map<string, PptxLayout>;
  slides: PptxSlide[];
}
