/**
 * Format-independent OOXML list/outline counter formatter shared by DOCX numbering
 * (w:numFmt) and PPTX auto-numbering bullets (a:buAutoNum).
 */

const ROMAN_TABLE: readonly [number, string][] = [
  [1000, 'm'],
  [900, 'cm'],
  [500, 'd'],
  [400, 'cd'],
  [100, 'c'],
  [90, 'xc'],
  [50, 'l'],
  [40, 'xl'],
  [10, 'x'],
  [9, 'ix'],
  [5, 'v'],
  [4, 'iv'],
  [1, 'i'],
];

const CN_DIGITS = ['零', '一', '二', '三', '四', '五', '六', '七', '八', '九'];
const CN_UNITS = ['', '十', '百', '千'];

export function toRoman(value: number, upper = false): string {
  if (!Number.isFinite(value) || value <= 0) return String(value);
  let remaining = Math.floor(value);
  let out = '';
  for (const [n, sym] of ROMAN_TABLE) {
    while (remaining >= n) {
      out += sym;
      remaining -= n;
    }
  }
  return upper ? out.toUpperCase() : out;
}

export function toAlpha(value: number, upper = false): string {
  if (!Number.isFinite(value) || value <= 0) return String(value);
  let n = Math.floor(value);
  let out = '';
  while (n > 0) {
    n -= 1;
    out = String.fromCharCode(97 + (n % 26)) + out;
    n = Math.floor(n / 26);
  }
  return upper ? out.toUpperCase() : out;
}

export function toChineseNumber(value: number): string {
  const n = Math.floor(value);
  if (n <= 0) return String(n);
  if (n < 10) return CN_DIGITS[n];
  if (n < 20) return `十${n === 10 ? '' : CN_DIGITS[n % 10]}`;
  if (n < 10000) {
    const str = String(n);
    let out = '';
    let pendingZero = false;
    for (let i = 0; i < str.length; i++) {
      const d = Number(str[i]);
      const unit = str.length - 1 - i;
      if (d === 0) {
        pendingZero = out.length > 0;
      } else {
        if (pendingZero) {
          out += '零';
          pendingZero = false;
        }
        out += CN_DIGITS[d] + CN_UNITS[unit];
      }
    }
    return out;
  }
  return String(n);
}

/** Format a 1-based counter value according to an OOXML w:numFmt or simplified token. */
export function formatCounter(value: number, format: string): string {
  switch (format) {
    case 'decimal':
    case 'arabicPeriod':
    case 'arabicParenR':
    case 'arabicParenBoth':
      return String(value);
    case 'decimalZero':
      return value < 10 ? `0${value}` : String(value);
    case 'lowerLetter':
    case 'alphaLcPeriod':
    case 'alphaLcParenR':
    case 'alphaLcParenBoth':
      return toAlpha(value, false);
    case 'upperLetter':
    case 'alphaUcPeriod':
    case 'alphaUcParenR':
    case 'alphaUcParenBoth':
      return toAlpha(value, true);
    case 'lowerRoman':
    case 'romanLcPeriod':
    case 'romanLcParenR':
    case 'romanLcParenBoth':
      return toRoman(value, false);
    case 'upperRoman':
    case 'romanUcPeriod':
    case 'romanUcParenR':
    case 'romanUcParenBoth':
      return toRoman(value, true);
    case 'chineseCounting':
    case 'chineseCountingThousand':
    case 'ideographDigital':
    case 'japaneseCounting':
      return toChineseNumber(value);
    case 'none':
      return '';
    default:
      return String(value);
  }
}
