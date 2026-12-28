/**
 * Normalized WordprocessingML document model built on shared OOXML core types.
 */

import type { DrawingFill, DrawingStroke, DrawingTheme } from '@ooxml-renderer/drawingml';
import type { OmmlParseResult } from '@ooxml-renderer/omml';
import type { SafeZipPackage } from '@ooxml-renderer/core';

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
}

export interface DocxRunStyle {
  fontFamily?: string;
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
  lineHeight?: number | string;
  indentLeftPx?: number;
  indentRightPx?: number;
  firstLineIndentPx?: number;
  shadingColor?: string;
  borderBottom?: string;
  pageBreakBefore?: boolean;
  keepWithNext?: boolean;
  outlineLevel?: number;
}

export interface DocxStyleDef {
  id: string;
  type: 'paragraph' | 'character' | 'table' | 'numbering';
  name?: string;
  basedOn?: string;
  pPr?: DocxParagraphStyle;
  rPr?: DocxRunStyle;
}

export type DocxInline =
  | { kind: 'text'; text: string; style: DocxRunStyle }
  | { kind: 'break'; breakType: 'line' | 'page' }
  | { kind: 'tab' }
  | { kind: 'hyperlink'; href: string; children: DocxInline[] }
  | {
      kind: 'image';
      relId?: string;
      packagePath?: string;
      externalUrl?: string;
      widthPx: number;
      heightPx: number;
      alt?: string;
      floating?: boolean;
    }
  | {
      kind: 'shape';
      preset: string;
      widthPx: number;
      heightPx: number;
      fill: DrawingFill | null;
      stroke: DrawingStroke | null;
      text?: string;
    }
  | { kind: 'math'; parsed: OmmlParseResult };

export interface DocxParagraph {
  kind: 'paragraph';
  path: string;
  styleId?: string;
  pPr: DocxParagraphStyle;
  rPr: DocxRunStyle;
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
  borders?: {
    top?: DocxBorder;
    right?: DocxBorder;
    bottom?: DocxBorder;
    left?: DocxBorder;
  };
  blocks: DocxBlock[];
}

export interface DocxTableRow {
  isHeader?: boolean;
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

export type DocxBlock = DocxParagraph | DocxTable | DocxPageBreak;

export interface DocxHeaderFooter {
  relId: string;
  path: string;
  blocks: DocxBlock[];
}

export interface DocxDocument {
  pkg: SafeZipPackage;
  documentPath: string;
  theme: DrawingTheme;
  styles: Map<string, DocxStyleDef>;
  defaultPPr: DocxParagraphStyle;
  defaultRPr: DocxRunStyle;
  section: DocxSectionProps;
  blocks: DocxBlock[];
  headers: Map<string, DocxHeaderFooter>;
  footers: Map<string, DocxHeaderFooter>;
}
