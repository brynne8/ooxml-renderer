/**
 * Unified font resolution & fallback stack combining proven rules from:
 *   - docx-renderer (src/shared/font-fallbacks.ts)
 *   - aiden0z/pptx-renderer (src/renderer/fontResolver.ts)
 */

const EAST_ASIAN_SCRIPT_FALLBACKS = ['Hans', 'Hant', 'Jpan', 'Hang'];

const CSS_GENERIC_FONT_FAMILIES = new Set([
  'serif',
  'sans-serif',
  'monospace',
  'cursive',
  'fantasy',
  'system-ui',
  'ui-serif',
  'ui-sans-serif',
  'ui-monospace',
  'emoji',
  'math',
  'fangsong',
]);

// Korean platform fonts precede generic Unicode fallback so mixed CJK/Hangul keeps native metrics.
const CJK_SANS_FALLBACKS = [
  'PingFang SC',
  'Hiragino Sans GB',
  'Noto Sans CJK SC',
  'Source Han Sans SC',
  'Malgun Gothic',
  'AppleGothic',
  'Apple SD Gothic Neo',
  'Noto Sans CJK KR',
  'Noto Sans KR',
  'Arial Unicode MS',
  'sans-serif',
];

const CJK_FONT_FAMILY_ALIAS_KEYS = new Set([
  'microsoft yahei',
  'microsoft yahei ui',
  '微软雅黑',
  'dengxian',
  '等线',
  'simhei',
  '黑体',
  'heiti sc',
]);

const FONT_FAMILY_ALIASES: Record<string, readonly string[]> = {
  calibri: ['Calibri', 'Aptos', 'Carlito', 'system-ui', 'Arial', 'Helvetica', 'sans-serif'],
  'calibri light': [
    'Calibri Light',
    'Aptos Display',
    'Aptos',
    'Carlito',
    'system-ui',
    'Arial',
    'Helvetica',
    'sans-serif',
  ],
  aptos: ['Aptos', 'system-ui', 'Arial', 'Helvetica', 'sans-serif'],
  'aptos display': ['Aptos Display', 'Aptos', 'system-ui', 'Arial', 'Helvetica', 'sans-serif'],
  'microsoft yahei': ['Microsoft YaHei', '微软雅黑'],
  'microsoft yahei ui': ['Microsoft YaHei UI', 'Microsoft YaHei', '微软雅黑'],
  微软雅黑: ['微软雅黑', 'Microsoft YaHei'],
  // DengXian (等线) is a sans-serif / light Heiti style; on macOS use Heiti SC (sans) rather than a Songti serif.
  dengxian: ['DengXian', '等线', 'Heiti SC', 'PingFang SC', 'Hiragino Sans GB', 'sans-serif'],
  等线: ['等线', 'DengXian', 'Heiti SC', 'PingFang SC', 'Hiragino Sans GB', 'sans-serif'],
  simhei: ['SimHei', '黑体'],
  黑体: ['黑体', 'SimHei'],
  'heiti sc': ['Heiti SC', '黑体', 'SimHei'],
  // Windows 隶书 (LiSu) is absent on macOS; 报隶-简 (Baoli SC) is the closest clerical-script match.
  // LiSu uses PowerPoint's standard 1.2em single line height (verified against the native reference).
  隶书: ['报隶-简', 'Baoli SC', '隶变-简', 'Libian SC', 'LiSu', 'STLiti', '楷体', 'Kaiti SC', 'serif'],
  lisu: ['隶书', '报隶-简', 'Baoli SC', '隶变-简', 'Libian SC', 'LiSu', 'STLiti', '楷体', 'Kaiti SC', 'serif'],
  simli: ['SimLi', '隶书', '报隶-简', 'Baoli SC', '隶变-简', 'Libian SC', 'STLiti', '楷体', 'Kaiti SC', 'serif'],
  stliti: ['STLiti', '隶书', '报隶-简', 'Baoli SC', '隶变-简', 'Libian SC', 'LiSu', '楷体', 'Kaiti SC', 'serif'],
};

export function normalizeFontFamily(name: string): string {
  return name
    .trim()
    .replace(/^['"]|['"]$/g, '')
    .toLowerCase()
    .replace(/[-_]+/g, ' ')
    .replace(/\s+/g, ' ');
}

const CJK_TEXT =
  /[\u2E80-\u9FFF\u3000-\u303F\u31C0-\u31EF\u3200-\u32FF\uFE10-\uFE4F\uFF00-\uFFEF\u{20000}-\u{2FA1F}]/u;

export function hasEastAsianText(text: string): boolean {
  return CJK_TEXT.test(text);
}

function cssFontFamilyToken(fontFamily: string): string {
  const normalized = normalizeFontFamily(fontFamily);
  if (CSS_GENERIC_FONT_FAMILIES.has(normalized)) return normalized;
  return `"${fontFamily.trim().replace(/\\/g, '\\\\').replace(/"/g, '\\"')}"`;
}

export function scriptFromLanguage(lang: string | undefined): string | undefined {
  if (!lang) return undefined;
  const normalized = lang.toLowerCase();
  if (normalized.startsWith('zh')) {
    return /-(tw|hk|mo)\b/.test(normalized) || normalized.includes('hant') ? 'Hant' : 'Hans';
  }
  if (normalized.startsWith('ja')) return 'Jpan';
  if (normalized.startsWith('ko')) return 'Hang';
  if (normalized.startsWith('ar')) return 'Arab';
  if (normalized.startsWith('he')) return 'Hebr';
  if (normalized.startsWith('th')) return 'Thai';
  if (normalized.startsWith('hi') || normalized.startsWith('mr') || normalized.startsWith('ne')) {
    return 'Deva';
  }
  return undefined;
}

export function resolveScriptFont(
  scripts: Record<string, string> | undefined,
  languageHints?: string | readonly string[],
): string | undefined {
  if (!scripts) return undefined;
  const hints = Array.isArray(languageHints)
    ? languageHints
    : typeof languageHints === 'string' && languageHints.length > 0
      ? [languageHints]
      : [];
  for (const hint of hints) {
    const script = scriptFromLanguage(hint);
    if (script && scripts[script]) return scripts[script];
  }
  for (const script of EAST_ASIAN_SCRIPT_FALLBACKS) {
    if (scripts[script]) return scripts[script];
  }
  return undefined;
}

export function expandFontFamilyAliases(fontFamily: string): readonly string[] {
  const normalized = normalizeFontFamily(fontFamily);
  return FONT_FAMILY_ALIASES[normalized] ?? [fontFamily.trim()];
}

export function cssFontFamilyStack(fontFamily: string | readonly string[]): string {
  const inputs = Array.isArray(fontFamily) ? fontFamily : [fontFamily];
  const baseFonts = inputs.flatMap((f) => expandFontFamilyAliases(f));
  const needsCjk = baseFonts.some((font) => CJK_FONT_FAMILY_ALIAS_KEYS.has(normalizeFontFamily(font)));
  const combined = needsCjk ? [...baseFonts, ...CJK_SANS_FALLBACKS] : baseFonts;

  const seen = new Set<string>();
  const unique: string[] = [];
  for (const font of combined) {
    const key = normalizeFontFamily(font);
    if (!font || seen.has(key)) continue;
    seen.add(key);
    unique.push(font);
  }
  return unique.map(cssFontFamilyToken).join(', ');
}
