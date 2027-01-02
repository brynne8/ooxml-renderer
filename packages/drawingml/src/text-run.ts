/**
 * Shared text run style normalization and DOM application for DOCX and PPTX.
 */

import { cssFontFamilyStack } from './font-resolver';

export interface TextRunStyleLike {
  fontFamily?: string;
  eastAsiaFont?: string;
  fontSizePt?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  backgroundColor?: string;
}

export function expandedTextFontStack(
  style: Pick<TextRunStyleLike, 'fontFamily' | 'eastAsiaFont'>,
): string | undefined {
  if (!style.fontFamily && !style.eastAsiaFont) return undefined;
  const list = [style.fontFamily, style.eastAsiaFont].filter((f): f is string => Boolean(f));
  return list.length > 0 ? cssFontFamilyStack(list) : undefined;
}

export function applyTextRunStyle(el: HTMLElement, style: TextRunStyleLike): void {
  const stack = expandedTextFontStack(style);
  if (stack) el.style.fontFamily = stack;
  if (style.fontSizePt) el.style.fontSize = `${Math.round(style.fontSizePt * 100) / 100}pt`;
  if (style.bold) el.style.fontWeight = 'bold';
  if (style.italic) el.style.fontStyle = 'italic';
  const decorations: string[] = [];
  if (style.underline) decorations.push('underline');
  if (style.strike) decorations.push('line-through');
  if (decorations.length > 0) el.style.textDecoration = decorations.join(' ');
  if (style.color) el.style.color = style.color;
  if (style.backgroundColor) el.style.backgroundColor = style.backgroundColor;
}
