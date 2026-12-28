/**
 * OOXML DrawingML color parsing, theme color-map resolution, and color modifiers.
 */

import { pctToDecimal, type SafeXmlNode } from '@ooxml-renderer/core';

export interface RgbaColor {
  r: number; // 0..255
  g: number; // 0..255
  b: number; // 0..255
  a: number; // 0..1
}

export interface ColorThemeContext {
  colors: Record<string, string>;
  colorMap?: Record<string, string>;
}

const PRESET_COLORS: Record<string, string> = {
  black: '000000',
  white: 'FFFFFF',
  red: 'FF0000',
  green: '008000',
  blue: '0000FF',
  yellow: 'FFFF00',
  cyan: '00FFFF',
  magenta: 'FF00FF',
  gray: '808080',
  grey: '808080',
  darkGray: 'A9A9A9',
  lightGray: 'D3D3D3',
  silver: 'C0C0C0',
  maroon: '800000',
  navy: '000080',
  olive: '808000',
  purple: '800080',
  teal: '008080',
  orange: 'FFA500',
  brown: 'A52A2A',
  gold: 'FFD700',
  dkBlue: '00008B',
  dkCyan: '008B8B',
  dkGray: 'A9A9A9',
  dkGreen: '006400',
  dkMagenta: '8B008B',
  dkRed: '8B0000',
  dkYellow: 'BDB76B',
  ltBlue: 'ADD8E6',
  ltCyan: 'E0FFFF',
  ltGray: 'D3D3D3',
  ltGreen: '90EE90',
  ltMagenta: 'FFB6C1',
  ltRed: 'F08080',
  ltYellow: 'FFFFE0',
};

const SCHEME_ALIASES: Record<string, string> = {
  tx1: 'dk1',
  tx2: 'dk2',
  bg1: 'lt1',
  bg2: 'lt2',
};

function clamp(v: number, min: number, max: number): number {
  return v < min ? min : v > max ? max : v;
}

export function hexToRgba(hex: string, alpha = 1): RgbaColor | null {
  const clean = hex.trim().replace(/^#/, '');
  if (!/^[0-9a-fA-F]{6}$/.test(clean)) return null;
  return {
    r: Number.parseInt(clean.slice(0, 2), 16),
    g: Number.parseInt(clean.slice(2, 4), 16),
    b: Number.parseInt(clean.slice(4, 6), 16),
    a: clamp(alpha, 0, 1),
  };
}

export function rgbaToCss(color: RgbaColor): string {
  const r = Math.round(clamp(color.r, 0, 255));
  const g = Math.round(clamp(color.g, 0, 255));
  const b = Math.round(clamp(color.b, 0, 255));
  if (color.a >= 0.999) {
    return `#${r.toString(16).padStart(2, '0')}${g.toString(16).padStart(2, '0')}${b.toString(16).padStart(2, '0')}`;
  }
  const a = Math.round(clamp(color.a, 0, 1) * 1000) / 1000;
  return `rgba(${r}, ${g}, ${b}, ${a})`;
}

function rgbToHsl(r: number, g: number, b: number): [h: number, s: number, l: number] {
  const rn = r / 255;
  const gn = g / 255;
  const bn = b / 255;
  const max = Math.max(rn, gn, bn);
  const min = Math.min(rn, gn, bn);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h = 0;
  if (max === rn) h = (gn - bn) / d + (gn < bn ? 6 : 0);
  else if (max === gn) h = (bn - rn) / d + 2;
  else h = (rn - gn) / d + 4;
  return [h * 60, s, l];
}

function hslToRgb(h: number, s: number, l: number): [r: number, g: number, b: number] {
  const hn = ((h % 360) + 360) % 360;
  const sn = clamp(s, 0, 1);
  const ln = clamp(l, 0, 1);
  const c = (1 - Math.abs(2 * ln - 1)) * sn;
  const x = c * (1 - Math.abs(((hn / 60) % 2) - 1));
  const m = ln - c / 2;
  let rn = 0;
  let gn = 0;
  let bn = 0;
  if (hn < 60) [rn, gn, bn] = [c, x, 0];
  else if (hn < 120) [rn, gn, bn] = [x, c, 0];
  else if (hn < 180) [rn, gn, bn] = [0, c, x];
  else if (hn < 240) [rn, gn, bn] = [0, x, c];
  else if (hn < 300) [rn, gn, bn] = [x, 0, c];
  else [rn, gn, bn] = [c, 0, x];
  return [
    Math.round((rn + m) * 255),
    Math.round((gn + m) * 255),
    Math.round((bn + m) * 255),
  ];
}

function srgbToLinear(c: number): number {
  const s = c / 255;
  return s <= 0.04045 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
}

function linearToSrgb(c: number): number {
  const s = c <= 0.0031308 ? c * 12.92 : 1.055 * c ** (1 / 2.4) - 0.055;
  return clamp(Math.round(s * 255), 0, 255);
}

function applyColorModifiers(base: RgbaColor, colorNode: SafeXmlNode): RgbaColor {
  let { r, g, b, a } = base;
  for (const mod of colorNode.children()) {
    const val = mod.numAttr('val');
    switch (mod.localName) {
      case 'lumMod': {
        if (val === undefined) break;
        const [h, s, l] = rgbToHsl(r, g, b);
        [r, g, b] = hslToRgb(h, s, clamp(l * pctToDecimal(val), 0, 1));
        break;
      }
      case 'lumOff': {
        if (val === undefined) break;
        const [h, s, l] = rgbToHsl(r, g, b);
        [r, g, b] = hslToRgb(h, s, clamp(l + pctToDecimal(val), 0, 1));
        break;
      }
      case 'tint': {
        if (val === undefined) break;
        // Blend toward white in linear RGB space (IEC 61966-2-1), matching PowerPoint.
        const t = clamp(pctToDecimal(val), 0, 1);
        r = linearToSrgb(srgbToLinear(r) * t + (1 - t));
        g = linearToSrgb(srgbToLinear(g) * t + (1 - t));
        b = linearToSrgb(srgbToLinear(b) * t + (1 - t));
        break;
      }
      case 'shade': {
        if (val === undefined) break;
        // Blend toward black in linear RGB space (IEC 61966-2-1), matching PowerPoint.
        const s = clamp(pctToDecimal(val), 0, 1);
        r = linearToSrgb(srgbToLinear(r) * s);
        g = linearToSrgb(srgbToLinear(g) * s);
        b = linearToSrgb(srgbToLinear(b) * s);
        break;
      }
      case 'satMod': {
        if (val === undefined) break;
        const [h, s, l] = rgbToHsl(r, g, b);
        [r, g, b] = hslToRgb(h, clamp(s * pctToDecimal(val), 0, 1), l);
        break;
      }
      case 'satOff': {
        if (val === undefined) break;
        const [h, s, l] = rgbToHsl(r, g, b);
        [r, g, b] = hslToRgb(h, clamp(s + pctToDecimal(val), 0, 1), l);
        break;
      }
      case 'hueMod': {
        if (val === undefined) break;
        const [h, s, l] = rgbToHsl(r, g, b);
        [r, g, b] = hslToRgb(h * pctToDecimal(val), s, l);
        break;
      }
      case 'hueOff': {
        if (val === undefined) break;
        const [h, s, l] = rgbToHsl(r, g, b);
        [r, g, b] = hslToRgb(h + val / 60000, s, l);
        break;
      }
      case 'alpha': {
        if (val === undefined) break;
        a = clamp(pctToDecimal(val), 0, 1);
        break;
      }
      case 'alphaMod': {
        if (val === undefined) break;
        a = clamp(a * pctToDecimal(val), 0, 1);
        break;
      }
      case 'alphaOff': {
        if (val === undefined) break;
        a = clamp(a + pctToDecimal(val), 0, 1);
        break;
      }
      case 'inv': {
        r = 255 - r;
        g = 255 - g;
        b = 255 - b;
        break;
      }
      case 'comp': {
        const [h, s, l] = rgbToHsl(r, g, b);
        [r, g, b] = hslToRgb(h + 180, s, l);
        break;
      }
      case 'gray': {
        const lum = Math.round(0.2126 * r + 0.7152 * g + 0.0722 * b);
        r = lum;
        g = lum;
        b = lum;
        break;
      }
      default:
        break;
    }
  }
  return { r: clamp(r, 0, 255), g: clamp(g, 0, 255), b: clamp(b, 0, 255), a };
}

export function resolveSchemeColorHex(
  schemeName: string,
  theme?: ColorThemeContext,
): string | null {
  if (!theme) return null;
  const mapped = theme.colorMap?.[schemeName] ?? schemeName;
  if (theme.colors[mapped]) return theme.colors[mapped];
  const alias = SCHEME_ALIASES[mapped] ?? SCHEME_ALIASES[schemeName];
  if (alias && theme.colors[alias]) return theme.colors[alias];
  return null;
}

/**
 * Resolve any DrawingML color child inside a container element (e.g. a:solidFill, a:gs, a:ln).
 */
export function resolveDrawingColor(
  container: SafeXmlNode,
  theme?: ColorThemeContext,
  phColor?: RgbaColor,
): RgbaColor | null {
  if (!container.exists) return null;

  const srgb = container.child('srgbClr');
  if (srgb.exists) {
    const base = hexToRgba(srgb.attr('val') ?? '');
    return base ? applyColorModifiers(base, srgb) : null;
  }

  const scheme = container.child('schemeClr');
  if (scheme.exists) {
    const name = scheme.attr('val') ?? '';
    if (name === 'phClr' && phColor) {
      return applyColorModifiers(phColor, scheme);
    }
    const hex = resolveSchemeColorHex(name, theme);
    const base = hex ? hexToRgba(hex) : null;
    return base ? applyColorModifiers(base, scheme) : null;
  }

  const sys = container.child('sysClr');
  if (sys.exists) {
    const hex = sys.attr('lastClr') ?? sys.attr('val') ?? '';
    const base = hexToRgba(hex);
    return base ? applyColorModifiers(base, sys) : null;
  }

  const prst = container.child('prstClr');
  if (prst.exists) {
    const hex = PRESET_COLORS[prst.attr('val') ?? ''];
    const base = hex ? hexToRgba(hex) : null;
    return base ? applyColorModifiers(base, prst) : null;
  }

  const hsl = container.child('hslClr');
  if (hsl.exists) {
    const h = (hsl.numAttr('hue') ?? 0) / 60000;
    const s = pctToDecimal(hsl.numAttr('sat') ?? 0);
    const l = pctToDecimal(hsl.numAttr('lum') ?? 0);
    const [r, g, b] = hslToRgb(h, s, l);
    return applyColorModifiers({ r, g, b, a: 1 }, hsl);
  }

  const scrgb = container.child('scrgbClr');
  if (scrgb.exists) {
    const r = Math.round(clamp(pctToDecimal(scrgb.numAttr('r') ?? 0), 0, 1) * 255);
    const g = Math.round(clamp(pctToDecimal(scrgb.numAttr('g') ?? 0), 0, 1) * 255);
    const b = Math.round(clamp(pctToDecimal(scrgb.numAttr('b') ?? 0), 0, 1) * 255);
    return applyColorModifiers({ r, g, b, a: 1 }, scrgb);
  }

  return null;
}

export function resolveDrawingColorCss(
  container: SafeXmlNode,
  theme?: ColorThemeContext,
  phColor?: RgbaColor,
): string | null {
  const rgba = resolveDrawingColor(container, theme, phColor);
  return rgba ? rgbaToCss(rgba) : null;
}
