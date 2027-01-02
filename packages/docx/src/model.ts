/**
 * Normalized WordprocessingML document model built on shared OOXML core types.
 */

import type {
  DrawingFill,
  DrawingStroke,
  DrawingTheme,
  OuterShadowEffect,
  PresetAdjustments,
} from '@ooxml-renderer/drawingml';
import type { OmmlParseResult } from '@ooxml-renderer/omml';
import type { SafeZipPackage } from '@ooxml-renderer/core';
import type { DocGridProps } from './doc-grid';
import type { DocxNumbering, ResolvedListMarker } from './numbering';
import type { SectionBreakKind } from './pagination-policy';

export interface DocxLength {
  widthPx: number;
  heightPx: number;
}

export interface DocxMargins {
  topPx: number;
  rightPx: number;
  bottomPx: number;
  leftPx: number;
  headerPx: number;
  footerPx: number;
}

export interface DocxSectionProps {
  pageSize: DocxLength;
  margins: DocxMargins;
  headerRelId?: string;
  footerRelId?: string;
  type?: SectionBreakKind;
  pageNumberStart?: number;
  cols?: { num: number; spacePx: number };
  docGrid?: DocGridProps;
}

export interface DocxRunStyle {
  fontFamily?: string;
  eastAsiaFont?: string;
  fontSizePt?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  backgroundColor?: string;
  vertAlign?: 'superscript' | 'subscript';
}

export interface DocxParagraphStyle {
  alignment?: 'left' | 'center' | 'right' | 'justify';
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  beforeAutospacing?: boolean;
  afterAutospacing?: boolean;
  contextualSpacing?: boolean;
  lineHeight?: number | string;
  lineTwip?: number;
  lineRule?: 'auto' | 'exact' | 'atLeast';
  hasOwnLineRule?: boolean;
  snapToGrid?: boolean;
  indentLeftPx?: number;
  indentRightPx?: number;
  firstLineIndentPx?: number;
  shadingColor?: string;
  borderBottom?: string;
  pageBreakBefore?: boolean;
  lastRenderedPageBreakBefore?: boolean;
  keepWithNext?: boolean;
  outlineLevel?: number;
  numId?: string;
  ilvl?: number;
  hasDotLeaderTab?: boolean;
}

export interface DocxTableBorders {
  top?: DocxBorder;
  right?: DocxBorder;
  bottom?: DocxBorder;
  left?: DocxBorder;
  insideH?: DocxBorder;
  insideV?: DocxBorder;
}

export interface DocxTableStylePart {
  rPr?: DocxRunStyle;
  shadingColor?: string;
  borders?: DocxTableBorders;
}

export interface DocxStyleDef {
  id: string;
  type: 'paragraph' | 'character' | 'table' | 'numbering';
  name?: string;
  basedOn?: string;
  isDefault?: boolean;
  pPr?: DocxParagraphStyle;
  rPr?: DocxRunStyle;
  tblBorders?: DocxTableBorders;
  tblCellShading?: string;
  tblStyleParts?: Record<string, DocxTableStylePart>;
}

export type DocxInline =
  | { kind: 'text'; text: string; style: DocxRunStyle }
  | { kind: 'field'; fieldName: 'PAGE' | 'NUMPAGES'; fallbackText: string; style: DocxRunStyle }
  | { kind: 'break'; breakType: 'line' | 'page' }
  | { kind: 'tab' }
  | { kind: 'footnoteRef'; id: string }
  | { kind: 'deleted'; text: string; style: DocxRunStyle }
  | { kind: 'hyperlink'; href: string; children: DocxInline[] }
  | {
      kind: 'image';
      relId?: string;
      packagePath?: string;
      externalUrl?: string;
      widthPx: number;
      heightPx: number;
      rotationDeg?: number;
      flipH?: boolean;
      flipV?: boolean;
      srcRect?: { l: number; t: number; r: number; b: number };
      alt?: string;
      floating?: boolean;
      posXPx?: number;
      posYPx?: number;
      relativeH?: string;
      relativeV?: string;
      wrapMode?: 'none' | 'square' | 'tight' | 'topAndBottom';
      behindDoc?: boolean;
    }
  | {
      kind: 'shape';
      preset: string;
      widthPx: number;
      heightPx: number;
      adjustments?: PresetAdjustments;
      customPaths?: string[];
      fill: DrawingFill | null;
      stroke: DrawingStroke | null;
      shadow?: OuterShadowEffect | null;
      text?: string;
      floating?: boolean;
      posXPx?: number;
      posYPx?: number;
    }
  | { kind: 'math'; parsed: OmmlParseResult };

export interface DocxParagraph {
  kind: 'paragraph';
  path: string;
  styleId?: string;
  pPr: DocxParagraphStyle;
  rPr: DocxRunStyle;
  listMarker?: ResolvedListMarker;
  inlines: DocxInline[];
}

export interface DocxBorder {
  color: string;
  widthPx: number;
  style: string;
}

export interface DocxTableCell {
  path: string;
  colSpan: number;
  rowSpan: number;
  vMergeContinue?: boolean;
  widthPx?: number;
  shadingColor?: string;
  rPrOverride?: DocxRunStyle;
  borders?: DocxTableBorders;
  blocks: DocxBlock[];
}

export interface DocxTableRow {
  isHeader?: boolean;
  heightPx?: number;
  cells: DocxTableCell[];
}

export interface DocxTable {
  kind: 'table';
  path: string;
  widthPx?: number;
  colWidthsPx: number[];
  rows: DocxTableRow[];
}

export interface DocxPageBreak {
  kind: 'pageBreak';
  path: string;
}

export interface DocxSectionBreak {
  kind: 'sectionBreak';
  path: string;
  section: DocxSectionProps;
}

export type DocxBlock = DocxParagraph | DocxTable | DocxPageBreak | DocxSectionBreak;

export interface DocxHeaderFooter {
  relId: string;
  path: string;
  blocks: DocxBlock[];
}

export interface DocxFootnote {
  id: string;
  blocks: DocxBlock[];
}

export interface DocxDocument {
  pkg: SafeZipPackage;
  documentPath: string;
  theme: DrawingTheme;
  numbering: DocxNumbering;
  styles: Map<string, DocxStyleDef>;
  defaultPPr: DocxParagraphStyle;
  defaultRPr: DocxRunStyle;
  backgroundColor?: string;
  section: DocxSectionProps;
  blocks: DocxBlock[];
  headers: Map<string, DocxHeaderFooter>;
  footers: Map<string, DocxHeaderFooter>;
  footnotes: Map<string, DocxFootnote>;
}
