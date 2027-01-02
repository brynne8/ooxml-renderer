/**
 * WordprocessingML parser built on @ooxml-renderer/core, drawingml, and omml.
 */

import {
  eighthPtToPt,
  emuToPx,
  expandMceChildren,
  findRelationshipByType,
  halfPtToPt,
  pctToDecimal,
  resolveRelationshipTarget,
  SafeZipPackage,
  sanitizeLinkHref,
  twipToPt,
  twipToPx,
  type RelationshipMap,
  type SafeXmlNode,
  type ZipParseLimits,
} from '@ooxml-renderer/core';
import {
  createDefaultTheme,
  customGeometryToSvgPaths,
  parseDrawingFill,
  parseDrawingStroke,
  parseDrawingTheme,
  parseOuterShadow,
  parsePresetAdjustments,
  resolveDrawingColorCss,
  resolveSchemeColorHex,
  resolveThemeFontToken,
  type DrawingFill,
  type DrawingStroke,
  type DrawingTheme,
} from '@ooxml-renderer/drawingml';
import { parseOmml } from '@ooxml-renderer/omml';
import { NumberingCounterState, parseNumberingXml } from './numbering';
import type {
  DocxBlock,
  DocxBorder,
  DocxDocument,
  DocxFootnote,
  DocxHeaderFooter,
  DocxInline,
  DocxParagraph,
  DocxParagraphStyle,
  DocxRunStyle,
  DocxSectionProps,
  DocxStyleDef,
  DocxTable,
  DocxTableBorders,
  DocxTableCell,
  DocxTableRow,
  DocxTableStylePart,
} from './model';

const WPS_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const WPG_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
const DOCX_MCE_OPTIONS = {
  supportedNamespaces: new Set([WPS_NS, WPG_NS]),
};

/** Expand mc:AlternateContent AND unwrap w:sdt/w:sdtContent (TOC, footer fields, etc.). */
function expandDocxChildren(parent: SafeXmlNode): SafeXmlNode[] {
  const out: SafeXmlNode[] = [];
  for (const child of expandMceChildren(parent, DOCX_MCE_OPTIONS)) {
    if (child.localName === 'sdt') {
      const content = child.child('sdtContent');
      if (content.exists) out.push(...expandDocxChildren(content));
    } else {
      out.push(child);
    }
  }
  return out;
}

export interface DocxParseOptions {
  zipLimits?: ZipParseLimits;
  lazyMedia?: boolean;
}

const DEFAULT_SECTION: DocxSectionProps = {
  pageSize: { widthPx: twipToPx(11906), heightPx: twipToPx(16838) }, // A4
  margins: {
    topPx: twipToPx(1440),
    rightPx: twipToPx(1440),
    bottomPx: twipToPx(1440),
    leftPx: twipToPx(1440),
    headerPx: twipToPx(720),
    footerPx: twipToPx(720),
  },
};

function normalizeHex(raw: string | undefined, theme?: DrawingTheme, themeColor?: string): string | undefined {
  // Prefer Word's pre-computed explicit hex (w:fill / w:val) over raw themeColor,
  // because w:fill already bakes in w:themeFillTint / w:themeFillShade.
  if (raw && raw !== 'auto') {
    const clean = raw.replace(/^#/, '');
    if (/^[0-9a-fA-F]{6}$/.test(clean)) return `#${clean}`;
  }
  if (themeColor) {
    const resolved = resolveSchemeColorHex(themeColor, theme);
    if (resolved) return `#${resolved}`;
  }
  return undefined;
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

function langToEastAsiaScript(lang: string | undefined): string | undefined {
  if (!lang) return undefined;
  const lower = lang.toLowerCase();
  if (lower.startsWith('ja')) return 'Jpan';
  if (lower.startsWith('ko')) return 'Hang';
  if (lower === 'zh-tw' || lower === 'zh-hk' || lower === 'zh-mo' || lower.includes('hant')) return 'Hant';
  if (lower.startsWith('zh')) return 'Hans';
  return undefined;
}

function resolveWordThemeFont(
  token: string | undefined,
  theme: DrawingTheme,
  eastAsiaScript?: string,
): string | undefined {
  if (!token) return undefined;
  const mapped = WORD_THEME_FONT_MAP[token] ?? token;
  return resolveThemeFontToken(mapped, theme, eastAsiaScript);
}

function parseRunProps(
  node: SafeXmlNode,
  theme: DrawingTheme,
  eastAsiaScript?: string,
): DocxRunStyle {
  const style: DocxRunStyle = {};
  if (!node.exists) return style;

  const fonts = node.child('rFonts');
  if (fonts.exists) {
    const eastAsia =
      fonts.attr('w:eastAsia') ??
      resolveWordThemeFont(fonts.attr('w:eastAsiaTheme'), theme, eastAsiaScript);
    if (eastAsia) style.eastAsiaFont = eastAsia;
    const raw =
      fonts.attr('w:ascii') ??
      fonts.attr('w:hAnsi') ??
      resolveWordThemeFont(fonts.attr('w:asciiTheme') ?? fonts.attr('w:hAnsiTheme'), theme, eastAsiaScript) ??
      eastAsia;
    if (raw) style.fontFamily = raw;
  }

  const sz = node.child('sz').numAttr('w:val');
  if (sz !== undefined && sz > 0) {
    style.fontSizePt = halfPtToPt(sz);
  }

  const b = node.child('b');
  if (b.exists) style.bold = b.boolAttr('w:val', true);

  const i = node.child('i');
  if (i.exists) style.italic = i.boolAttr('w:val', true);

  const u = node.child('u');
  if (u.exists) {
    const val = u.attr('w:val');
    style.underline = val !== 'none';
  }

  const strike = node.child('strike');
  if (strike.exists) style.strike = strike.boolAttr('w:val', true);

  const color = node.child('color');
  if (color.exists) {
    const hex = normalizeHex(color.attr('w:val'), theme, color.attr('w:themeColor'));
    if (hex) style.color = hex;
  }

  const shd = node.child('shd');
  if (shd.exists) {
    const fill = normalizeHex(shd.attr('w:fill'), theme, shd.attr('w:themeFill'));
    if (fill) style.backgroundColor = fill;
  }

  const highlight = node.child('highlight').attr('w:val');
  if (highlight && highlight !== 'none') {
    style.backgroundColor = highlight;
  }

  const vert = node.child('vertAlign').attr('w:val');
  if (vert === 'superscript' || vert === 'subscript') {
    style.vertAlign = vert;
  }

  return style;
}

function parseBorder(node: SafeXmlNode, theme: DrawingTheme): DocxBorder | undefined {
  if (!node.exists) return undefined;
  const val = node.attr('w:val');
  if (!val || val === 'none' || val === 'nil') return undefined;
  const sz = node.numAttr('w:sz') ?? 4;
  const color = normalizeHex(node.attr('w:color'), theme, node.attr('w:themeColor')) ?? '#000000';
  const style = val === 'dashed' || val === 'dashSmallGap' ? 'dashed' : val === 'dotted' ? 'dotted' : val === 'double' ? 'double' : 'solid';
  return { color, widthPx: Math.max(0.75, eighthPtToPt(sz) * (96 / 72)), style };
}

function computeLineHeightValue(
  lineTwip: number | undefined,
  lineRule: 'auto' | 'exact' | 'atLeast' | undefined,
): number | string | undefined {
  if (lineTwip === undefined) return undefined;
  const effectiveRule = lineRule ?? 'auto';
  if (effectiveRule === 'auto') {
    return Math.round((lineTwip / 240) * 1000) / 1000;
  }
  return `${twipToPt(lineTwip)}pt`;
}

function parseParagraphProps(node: SafeXmlNode, theme: DrawingTheme): DocxParagraphStyle {
  const style: DocxParagraphStyle = {};
  if (!node.exists) return style;

  const jc = node.child('jc').attr('w:val');
  if (jc === 'center' || jc === 'right' || jc === 'end') {
    style.alignment = jc === 'end' ? 'right' : jc;
  } else if (jc === 'both' || jc === 'distribute') {
    style.alignment = 'justify';
  } else if (jc === 'left' || jc === 'start') {
    style.alignment = 'left';
  }

  const spacing = node.child('spacing');
  if (spacing.exists) {
    const before = spacing.numAttr('w:before');
    const after = spacing.numAttr('w:after');
    const line = spacing.numAttr('w:line');
    const rawRule = spacing.attr('w:lineRule');
    if (before !== undefined) style.spaceBeforePt = twipToPt(before);
    if (after !== undefined) style.spaceAfterPt = twipToPt(after);
    if (spacing.attr('w:beforeAutospacing') !== undefined) {
      style.beforeAutospacing = spacing.boolAttr('w:beforeAutospacing', false);
    }
    if (spacing.attr('w:afterAutospacing') !== undefined) {
      style.afterAutospacing = spacing.boolAttr('w:afterAutospacing', false);
    }
    // Leave lineRule undefined when omitted in XML so merging attribute-by-attribute
    // does not clobber an inherited exact/atLeast rule with an implicit "auto".
    if (rawRule === 'exact' || rawRule === 'atLeast' || rawRule === 'auto') {
      style.lineRule = rawRule;
    }
    if (line !== undefined) {
      style.lineTwip = line;
      style.lineHeight = computeLineHeightValue(line, style.lineRule);
    }
  }
  if (node.child('contextualSpacing').exists) {
    style.contextualSpacing = node.child('contextualSpacing').boolAttr('w:val', true);
  }
  if (node.child('snapToGrid').exists) {
    style.snapToGrid = node.child('snapToGrid').boolAttr('w:val', true);
  }

  const ind = node.child('ind');
  if (ind.exists) {
    const left = ind.numAttr('w:left') ?? ind.numAttr('w:start');
    const right = ind.numAttr('w:right') ?? ind.numAttr('w:end');
    const firstLine = ind.numAttr('w:firstLine');
    const hanging = ind.numAttr('w:hanging');
    if (left !== undefined) style.indentLeftPx = twipToPx(left);
    if (right !== undefined) style.indentRightPx = twipToPx(right);
    if (firstLine !== undefined) style.firstLineIndentPx = twipToPx(firstLine);
    else if (hanging !== undefined) style.firstLineIndentPx = -twipToPx(hanging);
  }

  const shd = node.child('shd');
  if (shd.exists) {
    const fill = normalizeHex(shd.attr('w:fill'), theme, shd.attr('w:themeFill'));
    if (fill) style.shadingColor = fill;
  }

  const bottom = parseBorder(node.path('pBdr', 'bottom'), theme);
  if (bottom) {
    style.borderBottom = `${bottom.widthPx}px ${bottom.style} ${bottom.color}`;
  }

  if (node.child('pageBreakBefore').exists) {
    style.pageBreakBefore = node.child('pageBreakBefore').boolAttr('w:val', true);
  }
  if (node.child('keepNext').exists) {
    style.keepWithNext = node.child('keepNext').boolAttr('w:val', true);
  }
  const outlineLvl = node.child('outlineLvl').intAttr('w:val');
  if (outlineLvl !== undefined) style.outlineLevel = outlineLvl;

  const tabs = node.child('tabs');
  if (tabs.exists) {
    if (tabs.children('tab').some((t) => t.attr('w:leader') === 'dot')) {
      style.hasDotLeaderTab = true;
    }
  }

  const numPr = node.child('numPr');
  if (numPr.exists) {
    const numId = numPr.child('numId').attr('w:val');
    const ilvl = numPr.child('ilvl').intAttr('w:val') ?? 0;
    if (numId && numId !== '0') {
      style.numId = numId;
      style.ilvl = ilvl;
    }
  }

  return style;
}

function parseTableBorders(node: SafeXmlNode, theme: DrawingTheme): DocxTableBorders | undefined {
  if (!node.exists) return undefined;
  return {
    top: parseBorder(node.child('top'), theme),
    right: parseBorder(node.child('right'), theme),
    bottom: parseBorder(node.child('bottom'), theme),
    left: parseBorder(node.child('left'), theme),
    insideH: parseBorder(node.child('insideH'), theme),
    insideV: parseBorder(node.child('insideV'), theme),
  };
}

function parseStyles(root: SafeXmlNode | null, theme: DrawingTheme, eastAsiaScript?: string): {
  styles: Map<string, DocxStyleDef>;
  defaultPPr: DocxParagraphStyle;
  defaultRPr: DocxRunStyle;
} {
  const styles = new Map<string, DocxStyleDef>();
  if (!root) return { styles, defaultPPr: {}, defaultRPr: {} };

  const defaultPPr = parseParagraphProps(root.path('docDefaults', 'pPrDefault', 'pPr'), theme);
  const defaultRPr = parseRunProps(root.path('docDefaults', 'rPrDefault', 'rPr'), theme, eastAsiaScript);

  for (const el of root.children('style')) {
    const id = el.attr('w:styleId');
    if (!id) continue;
    const rawType = el.attr('w:type');
    const type: DocxStyleDef['type'] =
      rawType === 'character' || rawType === 'table' || rawType === 'numbering'
        ? rawType
        : 'paragraph';

    let tblBorders: DocxTableBorders | undefined;
    let tblCellShading: string | undefined;
    let tblStyleParts: Record<string, DocxTableStylePart> | undefined;

    if (type === 'table') {
      tblBorders = parseTableBorders(el.path('tblPr', 'tblBorders'), theme);
      const tcShd = el.path('tcPr', 'shd');
      if (tcShd.exists) {
        tblCellShading = normalizeHex(tcShd.attr('w:fill'), theme, tcShd.attr('w:themeFill'));
      }
      const parts = el.children('tblStylePr');
      if (parts.length > 0) {
        tblStyleParts = {};
        for (const part of parts) {
          const pType = part.attr('w:type');
          if (!pType) continue;
          const pShd = part.path('tcPr', 'shd');
          tblStyleParts[pType] = {
            rPr: part.child('rPr').exists ? parseRunProps(part.child('rPr'), theme, eastAsiaScript) : undefined,
            shadingColor: pShd.exists
              ? normalizeHex(pShd.attr('w:fill'), theme, pShd.attr('w:themeFill'))
              : undefined,
            borders: parseTableBorders(part.path('tcPr', 'tcBorders'), theme),
          };
        }
      }
    }

    styles.set(id, {
      id,
      type,
      name: el.child('name').attr('w:val'),
      basedOn: el.child('basedOn').attr('w:val'),
      isDefault: el.boolAttr('w:default', false) || undefined,
      pPr: parseParagraphProps(el.child('pPr'), theme),
      rPr: parseRunProps(el.child('rPr'), theme, eastAsiaScript),
      tblBorders,
      tblCellShading,
      tblStyleParts,
    });
  }

  return { styles, defaultPPr, defaultRPr };
}

function resolveStyleChain(
  styleId: string | undefined,
  styles: Map<string, DocxStyleDef>,
  basePPr: DocxParagraphStyle,
  baseRPr: DocxRunStyle,
): { pPr: DocxParagraphStyle; rPr: DocxRunStyle; resolvedStyleId?: string } {
  // Paragraphs without an explicit w:pStyle inherit from the default paragraph style (e.g. Normal).
  let startId = styleId;
  if (!startId) {
    for (const def of styles.values()) {
      if (def.type === 'paragraph' && def.isDefault) {
        startId = def.id;
        break;
      }
    }
  }
  const chain: DocxStyleDef[] = [];
  const seen = new Set<string>();
  let cur = startId;
  while (cur && !seen.has(cur)) {
    seen.add(cur);
    const def = styles.get(cur);
    if (!def) break;
    chain.push(def);
    cur = def.basedOn;
  }
  chain.reverse();

  let pPr: DocxParagraphStyle = { ...basePPr };
  let rPr: DocxRunStyle = { ...baseRPr };
  for (const def of chain) {
    if (def.pPr) pPr = { ...pPr, ...def.pPr };
    if (def.rPr) rPr = { ...rPr, ...def.rPr };
  }
  if (pPr.lineTwip !== undefined) {
    pPr.lineHeight = computeLineHeightValue(pPr.lineTwip, pPr.lineRule);
  }
  return { pPr, rPr, resolvedStyleId: startId };
}

function parseSectionProps(sectPr: SafeXmlNode): DocxSectionProps {
  if (!sectPr.exists) return structuredClone(DEFAULT_SECTION);
  const pgSz = sectPr.child('pgSz');
  const pgMar = sectPr.child('pgMar');
  const headerRefs = sectPr.children('headerReference');
  const footerRefs = sectPr.children('footerReference');
  const headerRef =
    headerRefs.find((r) => r.attr('w:type') === 'default') ?? headerRefs[0];
  const footerRef =
    footerRefs.find((r) => r.attr('w:type') === 'default') ?? footerRefs[0];
  const colsNode = sectPr.child('cols');
  const colsNum = colsNode.exists ? (colsNode.intAttr('w:num') ?? 1) : 1;
  const cols =
    colsNum > 1
      ? { num: colsNum, spacePx: twipToPx(colsNode.numAttr('w:space') ?? 720) }
      : undefined;
  const typeAttr = sectPr.child('type').attr('w:val');
  const sectionType =
    typeAttr === 'continuous' ||
    typeAttr === 'evenPage' ||
    typeAttr === 'oddPage' ||
    typeAttr === 'nextColumn'
      ? typeAttr
      : typeAttr === 'nextPage'
        ? 'nextPage'
        : undefined;
  const pageNumberStart = sectPr.child('pgNumType').intAttr('w:start');
  const dgNode = sectPr.child('docGrid');
  const dgTypeRaw = dgNode.attr('w:type');
  const dgType: 'default' | 'lines' | 'linesAndChars' | 'snapToChars' =
    dgTypeRaw === 'lines' ||
    dgTypeRaw === 'linesAndChars' ||
    dgTypeRaw === 'snapToChars'
      ? dgTypeRaw
      : 'default';
  const docGrid = dgNode.exists
    ? {
        type: dgType,
        linePitchTwip: dgNode.numAttr('w:linePitch') ?? 360,
        charSpace: dgNode.numAttr('w:charSpace'),
      }
    : undefined;

  return {
    pageSize: {
      widthPx: twipToPx(pgSz.numAttr('w:w') ?? 11906),
      heightPx: twipToPx(pgSz.numAttr('w:h') ?? 16838),
    },
    margins: {
      topPx: twipToPx(pgMar.numAttr('w:top') ?? 1440),
      rightPx: twipToPx(pgMar.numAttr('w:right') ?? 1440),
      bottomPx: twipToPx(pgMar.numAttr('w:bottom') ?? 1440),
      leftPx: twipToPx(pgMar.numAttr('w:left') ?? 1440),
      headerPx: twipToPx(pgMar.numAttr('w:header') ?? 720),
      footerPx: twipToPx(pgMar.numAttr('w:footer') ?? 720),
    },
    headerRelId: headerRef?.attr('r:id'),
    footerRelId: footerRef?.attr('r:id'),
    type: sectionType,
    pageNumberStart,
    cols,
    docGrid,
  };
}

interface ParseContext {
  basePartPath: string;
  rels: RelationshipMap;
  theme: DrawingTheme;
  eastAsiaScript?: string;
  styles: Map<string, DocxStyleDef>;
  defaultPPr: DocxParagraphStyle;
  defaultRPr: DocxRunStyle;
  counters: NumberingCounterState;
}

function parseDrawingInline(drawingNode: SafeXmlNode, ctx: ParseContext): DocxInline | null {
  const container = drawingNode.child('inline').exists
    ? drawingNode.child('inline')
    : drawingNode.child('anchor');
  if (!container.exists) return null;

  const isFloating = container.localName === 'anchor';
  const extent = container.child('extent');
  const widthPx = emuToPx(extent.numAttr('cx') ?? 914400);
  const heightPx = emuToPx(extent.numAttr('cy') ?? 914400);

  let posXPx: number | undefined;
  let posYPx: number | undefined;
  let relativeH: string | undefined;
  let relativeV: string | undefined;
  let wrapMode: 'none' | 'square' | 'tight' | 'topAndBottom' | undefined;
  const behindDoc = isFloating ? container.boolAttr('behindDoc', false) : undefined;
  if (isFloating) {
    const posH = container.child('positionH');
    const posV = container.child('positionV');
    if (posH.exists) {
      relativeH = posH.attr('relativeFrom');
      const off = posH.child('posOffset');
      if (off.exists) {
        const val = Number(off.textContent);
        if (Number.isFinite(val)) posXPx = emuToPx(val);
      }
    }
    if (posV.exists) {
      relativeV = posV.attr('relativeFrom');
      const off = posV.child('posOffset');
      if (off.exists) {
        const val = Number(off.textContent);
        if (Number.isFinite(val)) posYPx = emuToPx(val);
      }
    }
    if (container.child('wrapSquare').exists) wrapMode = 'square';
    else if (container.child('wrapTight').exists || container.child('wrapThrough').exists) wrapMode = 'tight';
    else if (container.child('wrapTopAndBottom').exists) wrapMode = 'topAndBottom';
    else wrapMode = 'none';
  }

  const graphicData = container.path('graphic', 'graphicData');
  const pic = graphicData.child('pic');
  if (pic.exists) {
    const blipFill = pic.child('blipFill');
    const blip = blipFill.child('blip');
    const embedId = blip.attr('r:embed');
    const linkId = blip.attr('r:link');
    const relId = embedId ?? linkId;
    const rel = relId ? ctx.rels.get(relId) : undefined;
    if (!rel) return null;
    const alt = pic.path('nvPicPr', 'cNvPr').attr('descr');
    const sr = blipFill.child('srcRect');
    const srcRect = sr.exists
      ? {
          l: pctToDecimal(sr.numAttr('l') ?? 0),
          t: pctToDecimal(sr.numAttr('t') ?? 0),
          r: pctToDecimal(sr.numAttr('r') ?? 0),
          b: pctToDecimal(sr.numAttr('b') ?? 0),
        }
      : undefined;
    const xfrm = pic.path('spPr', 'xfrm');
    const rotRaw = xfrm.exists ? (xfrm.numAttr('rot') ?? 0) : 0;
    const rotationDeg = rotRaw ? rotRaw / 60000 : undefined;
    const flipH = xfrm.exists ? xfrm.boolAttr('flipH', false) || undefined : undefined;
    const flipV = xfrm.exists ? xfrm.boolAttr('flipV', false) || undefined : undefined;

    if (rel.targetMode === 'External') {
      return {
        kind: 'image',
        relId,
        externalUrl: rel.target,
        widthPx,
        heightPx,
        rotationDeg,
        flipH,
        flipV,
        srcRect,
        alt,
        floating: isFloating,
        posXPx,
        posYPx,
        relativeH,
        relativeV,
        wrapMode,
        behindDoc,
      };
    }
    return {
      kind: 'image',
      relId,
      packagePath: resolveRelationshipTarget(ctx.basePartPath, rel.target),
      widthPx,
      heightPx,
      rotationDeg,
      flipH,
      flipV,
      srcRect,
      alt,
      floating: isFloating,
      posXPx,
      posYPx,
      relativeH,
      relativeV,
      wrapMode,
      behindDoc,
    };
  }

  const wsp = graphicData.child('wsp');
  if (wsp.exists) {
    const spPr = wsp.child('spPr');
    const prstGeom = spPr.child('prstGeom');
    const custGeom = spPr.child('custGeom');
    const preset = prstGeom.exists ? (prstGeom.attr('prst') ?? 'rect') : 'rect';
    const adjustments = prstGeom.exists ? parsePresetAdjustments(prstGeom) : undefined;
    const customPaths = custGeom.exists
      ? customGeometryToSvgPaths(custGeom, widthPx, heightPx)
      : undefined;

    const wpsStyle = wsp.child('style');
    let styleFill: DrawingFill | null = null;
    let styleStroke: DrawingStroke | null = null;
    if (wpsStyle.exists) {
      const fillRef = wpsStyle.child('fillRef');
      if (fillRef.exists && (fillRef.intAttr('idx') ?? 0) > 0) {
        const color = resolveDrawingColorCss(fillRef, ctx.theme);
        if (color) styleFill = { kind: 'solid', color };
      }
      const lnRef = wpsStyle.child('lnRef');
      if (lnRef.exists && (lnRef.intAttr('idx') ?? 0) > 0) {
        const color = resolveDrawingColorCss(lnRef, ctx.theme);
        if (color) styleStroke = { widthPx: 1, color };
      }
    }

    const fill = parseDrawingFill(spPr, ctx.theme) ?? styleFill;
    const stroke = parseDrawingStroke(spPr.child('ln'), ctx.theme) ?? styleStroke;
    const shadow = parseOuterShadow(spPr.child('effectLst'), ctx.theme);
    const text = wsp.findAll('t').map((t) => t.textContent).join('');
    return {
      kind: 'shape',
      preset,
      widthPx,
      heightPx,
      adjustments,
      customPaths,
      fill,
      stroke,
      shadow,
      text: text || undefined,
      floating: isFloating,
      posXPx,
      posYPx,
    };
  }

  return null;
}

function parseRunInlines(runNode: SafeXmlNode, inheritedRPr: DocxRunStyle, ctx: ParseContext): DocxInline[] {
  const localRPr = parseRunProps(runNode.child('rPr'), ctx.theme, ctx.eastAsiaScript);
  const mergedStyle: DocxRunStyle = { ...inheritedRPr, ...localRPr };
  const inlines: DocxInline[] = [];

  for (const child of expandDocxChildren(runNode)) {
    switch (child.localName) {
      case 't': {
        const text = child.textContent;
        if (text.length > 0) inlines.push({ kind: 'text', text, style: mergedStyle });
        break;
      }
      case 'delText': {
        const text = child.textContent;
        if (text.length > 0) inlines.push({ kind: 'deleted', text, style: mergedStyle });
        break;
      }
      case 'footnoteReference': {
        const id = child.attr('w:id');
        if (id) inlines.push({ kind: 'footnoteRef', id });
        break;
      }
      case 'tab':
        inlines.push({ kind: 'tab' });
        break;
      case 'br':
        inlines.push({
          kind: 'break',
          breakType: child.attr('w:type') === 'page' ? 'page' : 'line',
        });
        break;
      case 'drawing': {
        const drawing = parseDrawingInline(child, ctx);
        if (drawing) inlines.push(drawing);
        break;
      }
      default:
        break;
    }
  }
  return inlines;
}

function hasLeadingLastRenderedPageBreak(pNode: SafeXmlNode): boolean {
  const contentLeaves = new Set([
    't',
    'delText',
    'instrText',
    'drawing',
    'pict',
    'tab',
    'br',
    'sym',
    'footnoteReference',
    'endnoteReference',
  ]);
  let found = false;
  let sawContent = false;
  const walk = (node: SafeXmlNode): void => {
    for (const child of node.children()) {
      if (found || sawContent) return;
      const name = child.localName;
      if (name === 'lastRenderedPageBreak') {
        found = true;
        return;
      }
      if (contentLeaves.has(name)) {
        sawContent = true;
        return;
      }
      walk(child);
    }
  };
  walk(pNode);
  return found;
}

function parseParagraph(pNode: SafeXmlNode, path: string, ctx: ParseContext): DocxParagraph {
  const pPrNode = pNode.child('pPr');
  const styleId = pPrNode.child('pStyle').attr('w:val');
  const inherited = resolveStyleChain(styleId, ctx.styles, ctx.defaultPPr, ctx.defaultRPr);
  const localPPr = parseParagraphProps(pPrNode, ctx.theme);
  const markRPr = parseRunProps(pPrNode.child('rPr'), ctx.theme, ctx.eastAsiaScript);
  const pPr: DocxParagraphStyle = { ...inherited.pPr, ...localPPr };
  if (!pPr.pageBreakBefore && hasLeadingLastRenderedPageBreak(pNode)) {
    pPr.lastRenderedPageBreakBefore = true;
  }
  if (pPr.lineTwip !== undefined) {
    pPr.lineHeight = computeLineHeightValue(pPr.lineTwip, pPr.lineRule);
  }
  // Matches Word/docx-renderer: tracks whether the paragraph itself declares w:line.
  pPr.hasOwnLineRule = localPPr.lineTwip !== undefined;
  const rPr: DocxRunStyle = { ...inherited.rPr, ...markRPr };
  const inlines: DocxInline[] = [];

  let fieldPhase: 'none' | 'instr' | 'result' = 'none';
  let fieldInstr = '';
  for (const child of expandDocxChildren(pNode)) {
    switch (child.localName) {
      case 'r': {
        const fldChar = child.child('fldChar');
        if (fldChar.exists) {
          const type = fldChar.attr('w:fldCharType');
          if (type === 'begin') {
            fieldPhase = 'instr';
            fieldInstr = '';
          } else if (type === 'separate') {
            fieldPhase = 'result';
          } else if (type === 'end') {
            fieldPhase = 'none';
            fieldInstr = '';
          }
          break;
        }
        if (fieldPhase === 'instr') {
          fieldInstr += child.child('instrText').textContent;
          break;
        }
        if (fieldPhase === 'result') {
          const trimmed = fieldInstr.trim().toUpperCase();
          if (trimmed.startsWith('PAGE')) {
            const localRPr = parseRunProps(child.child('rPr'), ctx.theme, ctx.eastAsiaScript);
            inlines.push({
              kind: 'field',
              fieldName: 'PAGE',
              fallbackText: child.child('t').textContent,
              style: { ...rPr, ...localRPr },
            });
            break;
          }
          if (trimmed.startsWith('NUMPAGES')) {
            const localRPr = parseRunProps(child.child('rPr'), ctx.theme, ctx.eastAsiaScript);
            inlines.push({
              kind: 'field',
              fieldName: 'NUMPAGES',
              fallbackText: child.child('t').textContent,
              style: { ...rPr, ...localRPr },
            });
            break;
          }
        }
        inlines.push(...parseRunInlines(child, rPr, ctx));
        break;
      }
      case 'hyperlink': {
        const relId = child.attr('r:id');
        const anchor = child.attr('w:anchor');
        let rawHref: string | undefined;
        if (relId) {
          const rel = ctx.rels.get(relId);
          if (rel && rel.targetMode === 'External') rawHref = rel.target;
        } else if (anchor) {
          rawHref = `#${anchor}`;
        }
        const safeHref = sanitizeLinkHref(rawHref);
        const kids: DocxInline[] = [];
        for (const r of child.children('r')) {
          kids.push(...parseRunInlines(r, rPr, ctx));
        }
        if (safeHref) {
          inlines.push({ kind: 'hyperlink', href: safeHref, children: kids });
        } else {
          inlines.push(...kids);
        }
        break;
      }
      case 'oMath':
      case 'oMathPara':
        inlines.push({ kind: 'math', parsed: parseOmml(child) });
        break;
      case 'ins':
      case 'del':
        for (const r of child.children('r')) {
          inlines.push(...parseRunInlines(r, rPr, ctx));
        }
        break;
      default:
        break;
    }
  }

  const listMarker =
    pPr.numId !== undefined ? (ctx.counters.next(pPr.numId, pPr.ilvl ?? 0) ?? undefined) : undefined;

  return { kind: 'paragraph', path, styleId: inherited.resolvedStyleId, pPr, rPr, listMarker, inlines };
}

function parseTable(tblNode: SafeXmlNode, path: string, ctx: ParseContext): DocxTable {
  const tblPr = tblNode.child('tblPr');
  const tblW = tblPr.child('tblW');
  const widthPx =
    tblW.attr('w:type') === 'dxa' && tblW.numAttr('w:w')
      ? twipToPx(tblW.numAttr('w:w')!)
      : undefined;

  const colWidthsPx = tblNode
    .child('tblGrid')
    .children('gridCol')
    .map((c) => twipToPx(c.numAttr('w:w') ?? 1440));

  const tblStyleId = tblPr.child('tblStyle').attr('w:val');
  const tblStyleDef = tblStyleId ? ctx.styles.get(tblStyleId) : undefined;
  const tblLook = tblPr.child('tblLook');
  const firstRowOn = tblLook.exists ? tblLook.boolAttr('w:firstRow', true) : true;
  const lastRowOn = tblLook.exists ? tblLook.boolAttr('w:lastRow', false) : false;
  const firstColOn = tblLook.exists ? tblLook.boolAttr('w:firstColumn', true) : true;
  const lastColOn = tblLook.exists ? tblLook.boolAttr('w:lastColumn', false) : false;
  const noHBand = tblLook.exists ? tblLook.boolAttr('w:noHBand', false) : false;

  const tblBordersNode = tblPr.child('tblBorders');
  const styleBorders = tblStyleDef?.tblBorders;
  const localBorders = parseTableBorders(tblBordersNode, ctx.theme);
  const defaultBorders: DocxTableBorders | undefined =
    styleBorders || localBorders
      ? {
          top: localBorders?.top ?? styleBorders?.top,
          right: localBorders?.right ?? styleBorders?.right,
          bottom: localBorders?.bottom ?? styleBorders?.bottom,
          left: localBorders?.left ?? styleBorders?.left,
          insideH: localBorders?.insideH ?? styleBorders?.insideH,
          insideV: localBorders?.insideV ?? styleBorders?.insideV,
        }
      : undefined;

  const rows: DocxTableRow[] = [];
  const trNodes = tblNode.children('tr');
  const rowCount = trNodes.length;
  trNodes.forEach((tr, rIdx) => {
    const trPr = tr.child('trPr');
    const isHeader = trPr.child('tblHeader').exists;
    const trHeightNode = trPr.child('trHeight');
    const heightTwip = trHeightNode.exists ? trHeightNode.numAttr('w:val') : undefined;
    const heightPx = heightTwip !== undefined ? twipToPx(heightTwip) : undefined;
    const isFirstRow = firstRowOn && rIdx === 0;
    const isLastRow = lastRowOn && rIdx === rowCount - 1;
    const dataRowIdx = firstRowOn ? rIdx - 1 : rIdx;
    const cells: DocxTableCell[] = [];
    const tcNodes = tr.children('tc');
    const colCount = tcNodes.length;
    tcNodes.forEach((tc, cIdx) => {
      const tcPr = tc.child('tcPr');
      const colSpan = Math.max(1, tcPr.child('gridSpan').intAttr('w:val') ?? 1);
      const vMerge = tcPr.child('vMerge');
      const vMergeContinue = vMerge.exists && vMerge.attr('w:val') !== 'restart';
      const tcW = tcPr.child('tcW');
      const cellWidthPx =
        tcW.attr('w:type') === 'dxa' && tcW.numAttr('w:w')
          ? twipToPx(tcW.numAttr('w:w')!)
          : undefined;

      const isFirstCol = firstColOn && cIdx === 0;
      const isLastCol = lastColOn && cIdx === colCount - 1;
      const parts = tblStyleDef?.tblStyleParts;
      const bandPart =
        !isFirstRow && !isLastRow && !noHBand && dataRowIdx >= 0
          ? dataRowIdx % 2 === 0
            ? parts?.band1Horz
            : parts?.band2Horz
          : undefined;
      const condPart = isFirstRow
        ? parts?.firstRow
        : isLastRow
          ? parts?.lastRow
          : isFirstCol
            ? parts?.firstCol
            : isLastCol
              ? parts?.lastCol
              : bandPart;

      const shd = tcPr.child('shd');
      const shadingColor =
        (shd.exists
          ? normalizeHex(shd.attr('w:fill'), ctx.theme, shd.attr('w:themeFill'))
          : undefined) ??
        (isFirstRow ? parts?.firstRow?.shadingColor : undefined) ??
        (isFirstCol ? parts?.firstCol?.shadingColor : undefined) ??
        bandPart?.shadingColor ??
        tblStyleDef?.tblCellShading;

      const rPrOverride: DocxRunStyle | undefined =
        condPart?.rPr || bandPart?.rPr
          ? { ...(bandPart?.rPr ?? {}), ...(condPart?.rPr ?? {}) }
          : undefined;

      const tcBorders = tcPr.child('tcBorders');
      const localTcBorders = parseTableBorders(tcBorders, ctx.theme);
      const borders: DocxTableBorders | undefined = {
        top:
          localTcBorders?.top ??
          condPart?.borders?.top ??
          (rIdx === 0 ? defaultBorders?.top : defaultBorders?.insideH),
        right:
          localTcBorders?.right ??
          condPart?.borders?.right ??
          (cIdx === colCount - 1 ? defaultBorders?.right : defaultBorders?.insideV),
        bottom:
          localTcBorders?.bottom ??
          condPart?.borders?.bottom ??
          (rIdx === rowCount - 1 ? defaultBorders?.bottom : defaultBorders?.insideH),
        left:
          localTcBorders?.left ??
          condPart?.borders?.left ??
          (cIdx === 0 ? defaultBorders?.left : defaultBorders?.insideV),
      };

      const cellPath = `${path}/row/${rIdx}/cell/${cIdx}`;
      const blocks = parseBlocks(tc, cellPath, ctx);
      cells.push({
        path: cellPath,
        colSpan,
        rowSpan: 1,
        vMergeContinue,
        widthPx: cellWidthPx,
        shadingColor,
        rPrOverride,
        borders,
        blocks,
      });
    });
    rows.push({ isHeader, heightPx, cells });
  });

  // Resolve vertical merges (vMerge restart/continue)
  for (let r = 0; r < rows.length; r++) {
    let col = 0;
    for (const cell of rows[r].cells) {
      if (cell.vMergeContinue) {
        for (let up = r - 1; up >= 0; up--) {
          let uc = 0;
          const match = rows[up].cells.find((candidate) => {
            const hit = uc === col && !candidate.vMergeContinue;
            uc += candidate.colSpan;
            return hit;
          });
          if (match) {
            match.rowSpan += 1;
            break;
          }
        }
      }
      col += cell.colSpan;
    }
  }

  return { kind: 'table', path, widthPx, colWidthsPx, rows };
}

function parseBlocks(container: SafeXmlNode, pathPrefix: string, ctx: ParseContext): DocxBlock[] {
  const blocks: DocxBlock[] = [];
  let idx = 0;
  for (const child of expandDocxChildren(container)) {
    const path = `${pathPrefix}/${idx}`;
    if (child.localName === 'p') {
      blocks.push(parseParagraph(child, path, ctx));
      const inlineSectPr = child.path('pPr', 'sectPr');
      if (inlineSectPr.exists && pathPrefix === 'body') {
        blocks.push({
          kind: 'sectionBreak',
          path: `${path}/sectPr`,
          section: parseSectionProps(inlineSectPr),
        });
      }
      idx += 1;
    } else if (child.localName === 'tbl') {
      blocks.push(parseTable(child, path, ctx));
      idx += 1;
    }
  }
  return blocks;
}

export async function parseDocx(
  input: ArrayBuffer | Uint8Array | Blob,
  options: DocxParseOptions = {},
): Promise<DocxDocument> {
  const pkg = await SafeZipPackage.load(input, {
    limits: options.zipLimits,
    lazyMedia: options.lazyMedia ?? true,
    xml: { trimXmlDeclaration: true },
  });

  const rootRels = await pkg.readRelationships();
  const mainDocRel = findRelationshipByType(rootRels, 'officeDocument');
  const documentPath = mainDocRel
    ? resolveRelationshipTarget('', mainDocRel.target)
    : 'word/document.xml';

  const docXml = await pkg.readXml(documentPath);
  if (!docXml) {
    throw new Error(`Missing main document part: ${documentPath}`);
  }
  const docRels = await pkg.readRelationships(documentPath);

  const themeRel = findRelationshipByType(docRels, 'theme');
  const themePath = themeRel
    ? resolveRelationshipTarget(documentPath, themeRel.target)
    : 'word/theme/theme1.xml';
  const themeXml = await pkg.readXml(themePath);
  const theme = themeXml ? parseDrawingTheme(themeXml) : createDefaultTheme();

  const settingsRel = findRelationshipByType(docRels, 'settings');
  const settingsPath = settingsRel
    ? resolveRelationshipTarget(documentPath, settingsRel.target)
    : 'word/settings.xml';
  const settingsXml = await pkg.readXml(settingsPath);
  const eastAsiaScript = langToEastAsiaScript(
    settingsXml?.child('themeFontLang').attr('w:eastAsia'),
  );

  const stylesRel = findRelationshipByType(docRels, 'styles');
  const stylesPath = stylesRel
    ? resolveRelationshipTarget(documentPath, stylesRel.target)
    : 'word/styles.xml';
  const stylesXml = await pkg.readXml(stylesPath);
  const { styles, defaultPPr, defaultRPr } = parseStyles(stylesXml, theme, eastAsiaScript);

  const numberingRel = findRelationshipByType(docRels, 'numbering');
  const numberingPath = numberingRel
    ? resolveRelationshipTarget(documentPath, numberingRel.target)
    : 'word/numbering.xml';
  const numberingXml = await pkg.readXml(numberingPath);
  const numbering = parseNumberingXml(numberingXml);

  const bgNode = docXml.child('background');
  const backgroundColor = bgNode.exists
    ? normalizeHex(bgNode.attr('w:color'), theme, bgNode.attr('w:themeColor'))
    : undefined;

  const body = docXml.child('body');
  const ctx: ParseContext = {
    basePartPath: documentPath,
    rels: docRels,
    theme,
    eastAsiaScript,
    styles,
    defaultPPr,
    defaultRPr,
    counters: new NumberingCounterState(numbering),
  };

  const blocks = parseBlocks(body, 'body', ctx);
  const section = parseSectionProps(body.child('sectPr'));

  const headers = new Map<string, DocxHeaderFooter>();
  const footers = new Map<string, DocxHeaderFooter>();

  const loadHeaderFooter = async (
    relId: string | undefined,
    target: Map<string, DocxHeaderFooter>,
    prefix: string,
  ): Promise<void> => {
    if (!relId || target.has(relId)) return;
    const rel = docRels.get(relId);
    if (!rel || rel.targetMode === 'External') return;
    const partPath = resolveRelationshipTarget(documentPath, rel.target);
    const partXml = await pkg.readXml(partPath);
    if (!partXml) return;
    const partRels = await pkg.readRelationships(partPath);
    const partBlocks = parseBlocks(partXml, prefix, { ...ctx, basePartPath: partPath, rels: partRels });
    target.set(relId, { relId, path: partPath, blocks: partBlocks });
  };

  const allSections: DocxSectionProps[] = [section];
  for (const blk of blocks) {
    if (blk.kind === 'sectionBreak') allSections.push(blk.section);
  }
  for (const s of allSections) {
    await loadHeaderFooter(s.headerRelId, headers, 'header');
    await loadHeaderFooter(s.footerRelId, footers, 'footer');
  }

  const footnotes = new Map<string, DocxFootnote>();
  const footnotesRel = findRelationshipByType(docRels, 'footnotes');
  const footnotesPath = footnotesRel
    ? resolveRelationshipTarget(documentPath, footnotesRel.target)
    : 'word/footnotes.xml';
  const footnotesXml = await pkg.readXml(footnotesPath);
  if (footnotesXml) {
    const fnRels = await pkg.readRelationships(footnotesPath);
    for (const fnNode of footnotesXml.children('footnote')) {
      const id = fnNode.attr('w:id');
      const fnType = fnNode.attr('w:type');
      if (!id || fnType === 'separator' || fnType === 'continuationSeparator') continue;
      const fnBlocks = parseBlocks(fnNode, `footnote/${id}`, {
        ...ctx,
        basePartPath: footnotesPath,
        rels: fnRels,
      });
      footnotes.set(id, { id, blocks: fnBlocks });
    }
  }

  return {
    pkg,
    documentPath,
    theme,
    numbering,
    styles,
    defaultPPr,
    defaultRPr,
    backgroundColor,
    section,
    blocks,
    headers,
    footers,
    footnotes,
  };
}
