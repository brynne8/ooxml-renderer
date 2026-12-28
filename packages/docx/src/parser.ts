/**
 * WordprocessingML parser built on @ooxml-renderer/core, drawingml, and omml.
 */

import {
  eighthPtToPt,
  emuToPx,
  expandMceChildren,
  findRelationshipByType,
  halfPtToPt,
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
  resolveSchemeColorHex,
  resolveThemeFontToken,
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
  DocxTableCell,
  DocxTableRow,
} from './model';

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
  if (themeColor) {
    const resolved = resolveSchemeColorHex(themeColor, theme);
    if (resolved) return `#${resolved}`;
  }
  if (!raw || raw === 'auto') return undefined;
  const clean = raw.replace(/^#/, '');
  return /^[0-9a-fA-F]{6}$/.test(clean) ? `#${clean}` : undefined;
}

function parseRunProps(node: SafeXmlNode, theme: DrawingTheme): DocxRunStyle {
  const style: DocxRunStyle = {};
  if (!node.exists) return style;

  const fonts = node.child('rFonts');
  if (fonts.exists) {
    const eastAsia =
      fonts.attr('w:eastAsia') ??
      resolveThemeFontToken(fonts.attr('w:eastAsiaTheme'), theme);
    if (eastAsia) style.eastAsiaFont = eastAsia;
    const raw =
      fonts.attr('w:ascii') ??
      fonts.attr('w:hAnsi') ??
      eastAsia ??
      resolveThemeFontToken(fonts.attr('w:asciiTheme'), theme);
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
    const lineRule: 'auto' | 'exact' | 'atLeast' =
      rawRule === 'exact' || rawRule === 'atLeast' ? rawRule : 'auto';
    if (before !== undefined) style.spaceBeforePt = twipToPt(before);
    if (after !== undefined) style.spaceAfterPt = twipToPt(after);
    if (spacing.attr('w:beforeAutospacing') !== undefined) {
      style.beforeAutospacing = spacing.boolAttr('w:beforeAutospacing', false);
    }
    if (spacing.attr('w:afterAutospacing') !== undefined) {
      style.afterAutospacing = spacing.boolAttr('w:afterAutospacing', false);
    }
    if (line !== undefined) {
      style.lineRule = lineRule;
      style.hasOwnLineRule = rawRule !== undefined;
      if (lineRule === 'auto') {
        style.lineHeight = Math.round((line / 240) * 1000) / 1000;
      } else {
        style.lineHeight = `${twipToPt(line)}pt`;
      }
    }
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

function parseStyles(root: SafeXmlNode | null, theme: DrawingTheme): {
  styles: Map<string, DocxStyleDef>;
  defaultPPr: DocxParagraphStyle;
  defaultRPr: DocxRunStyle;
} {
  const styles = new Map<string, DocxStyleDef>();
  if (!root) return { styles, defaultPPr: {}, defaultRPr: {} };

  const defaultPPr = parseParagraphProps(root.path('docDefaults', 'pPrDefault', 'pPr'), theme);
  const defaultRPr = parseRunProps(root.path('docDefaults', 'rPrDefault', 'rPr'), theme);

  for (const el of root.children('style')) {
    const id = el.attr('w:styleId');
    if (!id) continue;
    const rawType = el.attr('w:type');
    const type: DocxStyleDef['type'] =
      rawType === 'character' || rawType === 'table' || rawType === 'numbering'
        ? rawType
        : 'paragraph';
    styles.set(id, {
      id,
      type,
      name: el.child('name').attr('w:val'),
      basedOn: el.child('basedOn').attr('w:val'),
      pPr: parseParagraphProps(el.child('pPr'), theme),
      rPr: parseRunProps(el.child('rPr'), theme),
    });
  }

  return { styles, defaultPPr, defaultRPr };
}

function resolveStyleChain(
  styleId: string | undefined,
  styles: Map<string, DocxStyleDef>,
  basePPr: DocxParagraphStyle,
  baseRPr: DocxRunStyle,
): { pPr: DocxParagraphStyle; rPr: DocxRunStyle } {
  const chain: DocxStyleDef[] = [];
  const seen = new Set<string>();
  let cur = styleId;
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
  return { pPr, rPr };
}

function parseSectionProps(sectPr: SafeXmlNode): DocxSectionProps {
  if (!sectPr.exists) return structuredClone(DEFAULT_SECTION);
  const pgSz = sectPr.child('pgSz');
  const pgMar = sectPr.child('pgMar');
  const headerRef = sectPr.child('headerReference');
  const footerRef = sectPr.child('footerReference');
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
    headerRelId: headerRef.attr('r:id'),
    footerRelId: footerRef.attr('r:id'),
    type: sectionType,
    pageNumberStart,
    docGrid,
  };
}

interface ParseContext {
  basePartPath: string;
  rels: RelationshipMap;
  theme: DrawingTheme;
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

  const graphicData = container.path('graphic', 'graphicData');
  const pic = graphicData.child('pic');
  if (pic.exists) {
    const blip = pic.path('blipFill', 'blip');
    const embedId = blip.attr('r:embed');
    const linkId = blip.attr('r:link');
    const relId = embedId ?? linkId;
    const rel = relId ? ctx.rels.get(relId) : undefined;
    if (!rel) return null;
    const alt = pic.path('nvPicPr', 'cNvPr').attr('descr');
    if (rel.targetMode === 'External') {
      return { kind: 'image', relId, externalUrl: rel.target, widthPx, heightPx, alt, floating: isFloating };
    }
    return {
      kind: 'image',
      relId,
      packagePath: resolveRelationshipTarget(ctx.basePartPath, rel.target),
      widthPx,
      heightPx,
      alt,
      floating: isFloating,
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
    const fill = parseDrawingFill(spPr, ctx.theme);
    const stroke = parseDrawingStroke(spPr.child('ln'), ctx.theme);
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
    };
  }

  return null;
}

function parseRunInlines(runNode: SafeXmlNode, inheritedRPr: DocxRunStyle, ctx: ParseContext): DocxInline[] {
  const localRPr = parseRunProps(runNode.child('rPr'), ctx.theme);
  const mergedStyle: DocxRunStyle = { ...inheritedRPr, ...localRPr };
  const inlines: DocxInline[] = [];

  for (const child of expandMceChildren(runNode)) {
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

function parseParagraph(pNode: SafeXmlNode, path: string, ctx: ParseContext): DocxParagraph {
  const pPrNode = pNode.child('pPr');
  const styleId = pPrNode.child('pStyle').attr('w:val');
  const inherited = resolveStyleChain(styleId, ctx.styles, ctx.defaultPPr, ctx.defaultRPr);
  const localPPr = parseParagraphProps(pPrNode, ctx.theme);
  const pPr: DocxParagraphStyle = { ...inherited.pPr, ...localPPr };
  const rPr: DocxRunStyle = { ...inherited.rPr };
  const inlines: DocxInline[] = [];

  for (const child of expandMceChildren(pNode)) {
    switch (child.localName) {
      case 'r':
        inlines.push(...parseRunInlines(child, rPr, ctx));
        break;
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

  return { kind: 'paragraph', path, styleId, pPr, rPr, listMarker, inlines };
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

  const tblBordersNode = tblPr.child('tblBorders');
  const defaultBorders = tblBordersNode.exists
    ? {
        top: parseBorder(tblBordersNode.child('top'), ctx.theme),
        right: parseBorder(tblBordersNode.child('right'), ctx.theme),
        bottom: parseBorder(tblBordersNode.child('bottom'), ctx.theme),
        left: parseBorder(tblBordersNode.child('left'), ctx.theme),
      }
    : undefined;

  const rows: DocxTableRow[] = [];
  const trNodes = tblNode.children('tr');
  trNodes.forEach((tr, rIdx) => {
    const isHeader = tr.path('trPr', 'tblHeader').exists;
    const cells: DocxTableCell[] = [];
    tr.children('tc').forEach((tc, cIdx) => {
      const tcPr = tc.child('tcPr');
      const colSpan = Math.max(1, tcPr.child('gridSpan').intAttr('w:val') ?? 1);
      const vMerge = tcPr.child('vMerge');
      const vMergeContinue = vMerge.exists && vMerge.attr('w:val') !== 'restart';
      const tcW = tcPr.child('tcW');
      const cellWidthPx =
        tcW.attr('w:type') === 'dxa' && tcW.numAttr('w:w')
          ? twipToPx(tcW.numAttr('w:w')!)
          : undefined;
      const shd = tcPr.child('shd');
      const shadingColor = shd.exists
        ? normalizeHex(shd.attr('w:fill'), ctx.theme, shd.attr('w:themeFill'))
        : undefined;
      const tcBorders = tcPr.child('tcBorders');
      const borders = tcBorders.exists
        ? {
            top: parseBorder(tcBorders.child('top'), ctx.theme) ?? defaultBorders?.top,
            right: parseBorder(tcBorders.child('right'), ctx.theme) ?? defaultBorders?.right,
            bottom: parseBorder(tcBorders.child('bottom'), ctx.theme) ?? defaultBorders?.bottom,
            left: parseBorder(tcBorders.child('left'), ctx.theme) ?? defaultBorders?.left,
          }
        : defaultBorders;

      const cellPath = `${path}/row/${rIdx}/cell/${cIdx}`;
      const blocks = parseBlocks(tc, cellPath, ctx);
      cells.push({
        path: cellPath,
        colSpan,
        rowSpan: 1,
        vMergeContinue,
        widthPx: cellWidthPx,
        shadingColor,
        borders,
        blocks,
      });
    });
    rows.push({ isHeader, cells });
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
  for (const child of expandMceChildren(container)) {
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

  const stylesRel = findRelationshipByType(docRels, 'styles');
  const stylesPath = stylesRel
    ? resolveRelationshipTarget(documentPath, stylesRel.target)
    : 'word/styles.xml';
  const stylesXml = await pkg.readXml(stylesPath);
  const { styles, defaultPPr, defaultRPr } = parseStyles(stylesXml, theme);

  const numberingRel = findRelationshipByType(docRels, 'numbering');
  const numberingPath = numberingRel
    ? resolveRelationshipTarget(documentPath, numberingRel.target)
    : 'word/numbering.xml';
  const numberingXml = await pkg.readXml(numberingPath);
  const numbering = parseNumberingXml(numberingXml);

  const body = docXml.child('body');
  const ctx: ParseContext = {
    basePartPath: documentPath,
    rels: docRels,
    theme,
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
    section,
    blocks,
    headers,
    footers,
    footnotes,
  };
}
