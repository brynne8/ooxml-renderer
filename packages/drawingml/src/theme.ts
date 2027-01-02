/**
 * Shared OOXML DrawingML Theme model and parser (used by both Word and PowerPoint).
 */

import type { SafeXmlNode } from '@ooxml-renderer/core';
import type { ColorThemeContext } from './color';

export interface ThemeFontEntry {
  latin: string;
  ea: string;
  cs: string;
  scripts: Record<string, string>;
}

export interface DrawingTheme extends ColorThemeContext {
  name: string;
  majorFont: ThemeFontEntry;
  minorFont: ThemeFontEntry;
}

const DEFAULT_COLORS: Record<string, string> = {
  dk1: '000000',
  lt1: 'FFFFFF',
  dk2: '44546A',
  lt2: 'E7E6E6',
  accent1: '4472C4',
  accent2: 'ED7D31',
  accent3: 'A5A5A5',
  accent4: 'FFC000',
  accent5: '5B9BD5',
  accent6: '70AD47',
  hlink: '0563C1',
  folHlink: '954F72',
};

function emptyFontEntry(): ThemeFontEntry {
  return { latin: '', ea: '', cs: '', scripts: {} };
}

function parseFontEntry(node: SafeXmlNode): ThemeFontEntry {
  const entry = emptyFontEntry();
  if (!node.exists) return entry;
  entry.latin = node.child('latin').attr('typeface') ?? '';
  entry.ea = node.child('ea').attr('typeface') ?? '';
  entry.cs = node.child('cs').attr('typeface') ?? '';
  for (const font of node.children('font')) {
    const script = font.attr('script');
    const typeface = font.attr('typeface');
    if (script && typeface) {
      entry.scripts[script] = typeface;
    }
  }
  return entry;
}

export function createDefaultTheme(): DrawingTheme {
  return {
    name: 'Default',
    colors: { ...DEFAULT_COLORS },
    majorFont: { latin: 'Calibri Light', ea: '', cs: '', scripts: {} },
    minorFont: { latin: 'Calibri', ea: '', cs: '', scripts: {} },
  };
}

export function parseDrawingTheme(root: SafeXmlNode): DrawingTheme {
  const theme = createDefaultTheme();
  if (!root.exists) return theme;
  theme.name = root.attr('name') ?? theme.name;

  const themeElements = root.child('themeElements');
  if (!themeElements.exists) return theme;

  const clrScheme = themeElements.child('clrScheme');
  if (clrScheme.exists) {
    for (const entry of clrScheme.children()) {
      const srgb = entry.child('srgbClr').attr('val');
      const sys = entry.child('sysClr').attr('lastClr') ?? entry.child('sysClr').attr('val');
      const hex = srgb ?? sys;
      if (hex) {
        theme.colors[entry.localName] = hex;
      }
    }
  }

  const fontScheme = themeElements.child('fontScheme');
  if (fontScheme.exists) {
    const major = fontScheme.child('majorFont');
    const minor = fontScheme.child('minorFont');
    if (major.exists) theme.majorFont = parseFontEntry(major);
    if (minor.exists) theme.minorFont = parseFontEntry(minor);
  }

  return theme;
}

/** Resolve theme font tokens such as `+mj-lt`, `+mn-lt`, `+mn-ea`, `+mj-cs`. */
export function resolveThemeFontToken(
  token: string | undefined,
  theme?: DrawingTheme,
  eastAsiaScript?: string,
): string | undefined {
  if (!token) return undefined;
  if (!token.startsWith('+') || !theme) return token;
  const entry = token.startsWith('+mj') ? theme.majorFont : theme.minorFont;
  if (token.endsWith('-ea')) {
    return entry.ea || (eastAsiaScript ? entry.scripts[eastAsiaScript] : undefined) || undefined;
  }
  if (token.endsWith('-cs')) {
    return entry.cs || undefined;
  }
  return entry.latin || undefined;
}

const WORD_THEME_FONT_MAP: Record<string, string> = {
  majorHAnsi: '+mj-lt',
  minorHAnsi: '+mn-lt',
  majorAscii: '+mj-lt',
  minorAscii: '+mn-lt',
  majorEastAsia: '+mj-ea',
  minorEastAsia: '+mn-ea',
  majorBidi: '+mj-cs',
  minorBidi: '+mn-cs',
};

/** Resolve WordprocessingML theme font attributes (e.g. `minorHAnsi`) through the shared theme. */
export function resolveWordThemeFont(
  token: string | undefined,
  theme: DrawingTheme,
  eastAsiaScript?: string,
): string | undefined {
  if (!token) return undefined;
  return resolveThemeFontToken(WORD_THEME_FONT_MAP[token] ?? token, theme, eastAsiaScript);
}
