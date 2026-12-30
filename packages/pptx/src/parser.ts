/**
 * PresentationML parser built on @ooxml-renderer/core, drawingml, and omml.
 * Features: lazySlides, lazyMedia, ZipParseLimits, MCE/a14:m OMML fallback,
 * master/layout/slide placeholder inheritance, showMasterSp, and hidden metadata.
 */

import {
  emuToPx,
  expandMceChildren,
  findRelationshipByType,
  formatCounter,
  hundredthPtToPt,
  pctToDecimal,
  resolveRelationshipTarget,
  SafeZipPackage,
  sanitizeLinkHref,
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
  parseTextBodyProps,
  parseTextPercentage,
  parseTransform2D,
  resolveDrawingColor,
  resolveDrawingColorCss,
  resolveThemeFontToken,
  type DrawingFill,
  type DrawingStroke,
  type DrawingTheme,
} from '@ooxml-renderer/drawingml';
import { parseOmml } from '@ooxml-renderer/omml';
import { getPredefinedTableStyle } from './predefined-table-styles';
import type {
  PptxBackground,
  PptxGroupNode,
  PptxLayout,
  PptxMaster,
  PptxMathNode,
  PptxNode,
  PptxParagraphItem,
  PptxPicNode,
  PptxPlaceholderInfo,
  PptxPresentation,
  PptxRunStyle,
  PptxShapeNode,
  PptxSlide,
  PptxTableCell,
  PptxTableNode,
  PptxTableRow,
  PptxTextBody,
  PptxTextParagraph,
} from './model';

export interface PptxParseOptions {
  zipLimits?: ZipParseLimits;
  lazyMedia?: boolean;
  lazySlides?: boolean;
}

const UNLINKED_IDX_SENTINEL = 4294967295;
const A14_NS = 'http://schemas.microsoft.com/office/drawing/2010/main';

function parsePlaceholder(nvPr: SafeXmlNode): PptxPlaceholderInfo | undefined {
  const ph = nvPr.child('ph');
  if (!ph.exists) return undefined;
  const rawIdx = ph.intAttr('idx');
  return {
    type: ph.attr('type'),
    idx: rawIdx !== undefined && rawIdx !== UNLINKED_IDX_SENTINEL ? rawIdx : undefined,
  };
}

function findMatchingPlaceholder(
  info: PptxPlaceholderInfo | undefined,
  candidates: readonly PptxShapeNode[],
): PptxShapeNode | undefined {
  if (!info) return undefined;
  // Match explicit idx first (unless sentinel, already stripped during parsing).
  if (info.idx !== undefined) {
    const byIdx = candidates.find((c) => c.placeholder?.idx === info.idx);
    if (byIdx) return byIdx;
  }
  const effectiveType = info.type ?? 'body';
  return candidates.find((c) => (c.placeholder?.type ?? 'body') === effectiveType);
}

function parseColorMap(clrMapNode: SafeXmlNode): Record<string, string> | undefined {
  if (!clrMapNode.exists || !clrMapNode.el) return undefined;
  const map: Record<string, string> = {};
  for (let i = 0; i < clrMapNode.el.attributes.length; i++) {
    const attr = clrMapNode.el.attributes[i];
    map[attr.localName] = attr.value;
  }
  return map;
}

function parseRunStyle(rPr: SafeXmlNode, theme: DrawingTheme, rels: RelationshipMap): PptxRunStyle {
  const style: PptxRunStyle = {};
  if (!rPr.exists) return style;

  const sz = rPr.numAttr('sz');
  if (sz !== undefined && sz > 0) style.fontSizePt = hundredthPtToPt(sz);
  if (rPr.attr('b') !== undefined) style.bold = rPr.boolAttr('b');
  if (rPr.attr('i') !== undefined) style.italic = rPr.boolAttr('i');
  const u = rPr.attr('u');
  if (u && u !== 'none') style.underline = true;

  const latin = rPr.child('latin').attr('typeface');
  const ea = rPr.child('ea').attr('typeface');
  const resolvedFont =
    resolveThemeFontToken(latin, theme) ?? resolveThemeFontToken(ea, theme);
  if (resolvedFont) style.fontFamily = resolvedFont;

  const solidFill = rPr.child('solidFill');
  if (solidFill.exists) {
    const color = resolveDrawingColorCss(solidFill, theme);
    if (color) style.color = color;
  }

  const hlink = rPr.child('hlinkClick');
  if (hlink.exists) {
    const rid = hlink.attr('r:id');
    const rel = rid ? rels.get(rid) : undefined;
    if (rel && rel.targetMode === 'External') {
      const safe = sanitizeLinkHref(rel.target);
      if (safe) style.href = safe;
    }
  }

  return style;
}

function parseTextBody(
  txBody: SafeXmlNode,
  theme: DrawingTheme,
  rels: RelationshipMap,
  defaultFontColor?: string,
  placeholderStyle?: PptxRunStyle,
  inheritedBodyProps?: {
    wrap: 'square' | 'none';
    anchor: 't' | 'ctr' | 'b';
    insetLeftPx: number;
    insetTopPx: number;
    insetRightPx: number;
    insetBottomPx: number;
    vertical?: string;
  },
): PptxTextBody | undefined {
  if (!txBody.exists) return undefined;
  const bodyPr = txBody.child('bodyPr');
  const localProps = parseTextBodyProps(bodyPr);
  const props = inheritedBodyProps
    ? {
        wrap: bodyPr.attr('wrap') !== undefined ? localProps.wrap : inheritedBodyProps.wrap,
        anchor: bodyPr.attr('anchor') !== undefined ? localProps.anchor : inheritedBodyProps.anchor,
        insetLeftPx: bodyPr.attr('lIns') !== undefined ? localProps.insetLeftPx : inheritedBodyProps.insetLeftPx,
        insetTopPx: bodyPr.attr('tIns') !== undefined ? localProps.insetTopPx : inheritedBodyProps.insetTopPx,
        insetRightPx: bodyPr.attr('rIns') !== undefined ? localProps.insetRightPx : inheritedBodyProps.insetRightPx,
        insetBottomPx: bodyPr.attr('bIns') !== undefined ? localProps.insetBottomPx : inheritedBodyProps.insetBottomPx,
        vertical: bodyPr.attr('vert') ?? inheritedBodyProps.vertical,
      }
    : localProps;
  const lstStyleDefRPr = txBody.path('lstStyle', 'lvl1pPr', 'defRPr');
  const placeholderRunStyle = lstStyleDefRPr.exists
    ? parseRunStyle(lstStyleDefRPr, theme, rels)
    : undefined;
  const mergedPhStyle: PptxRunStyle | undefined =
    placeholderStyle || placeholderRunStyle
      ? { ...(placeholderStyle ?? {}), ...(placeholderRunStyle ?? {}) }
      : undefined;
  const normAutofit = bodyPr.child('normAutofit');
  const fontScale = normAutofit.exists
    ? parseTextPercentage(normAutofit.attr('fontScale'))
    : undefined;
  const paragraphs: PptxTextParagraph[] = [];

  let autoNumSeq = 0;
  for (const p of txBody.children('p')) {
    const pPr = p.child('pPr');
    const algn = pPr.attr('algn');
    const alignment: PptxTextParagraph['alignment'] =
      algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : algn === 'just' ? 'justify' : algn === 'l' ? 'left' : undefined;
    const buNone = pPr.child('buNone').exists;
    const buAuto = !buNone ? pPr.child('buAutoNum') : null;
    let buChar = !buNone ? pPr.child('buChar').attr('char') : undefined;
    const autoNumType = buAuto?.exists ? buAuto.attr('type') : undefined;
    const autoNumStartAt = buAuto?.exists ? (buAuto.intAttr('startAt') ?? 1) : undefined;
    if (autoNumType) {
      if (autoNumSeq === 0) autoNumSeq = autoNumStartAt ?? 1;
      const numText = formatCounter(autoNumSeq, autoNumType);
      buChar = autoNumType.includes('ParenBoth')
        ? `(${numText})`
        : autoNumType.includes('ParenR')
          ? `${numText})`
          : `${numText}.`;
      autoNumSeq += 1;
    } else {
      autoNumSeq = 0;
    }

    const defRPrStyle: PptxRunStyle = {
      ...(mergedPhStyle ?? {}),
      ...parseRunStyle(pPr.child('defRPr'), theme, rels),
    };
    if (!defRPrStyle.color && defaultFontColor) {
      defRPrStyle.color = defaultFontColor;
    }

    const lnSpc = pPr.path('lnSpc', 'spcPct').numAttr('val');
    const lineHeight = lnSpc !== undefined ? Math.round(pctToDecimal(lnSpc) * 1000) / 1000 : undefined;

    const items: PptxParagraphItem[] = [];
    for (const child of expandMceChildren(p, {
      supportedNamespaces: new Set([A14_NS]),
      acceptChoice: (choice) => {
        const mathWrappers = choice.findAll('m', A14_NS);
        if (mathWrappers.length === 0) return false;
        return mathWrappers.every((mw) => {
          const om = mw.child('oMath').exists ? mw.child('oMath') : mw.child('oMathPara');
          return om.exists && parseOmml(om).fullyRecognized;
        });
      },
    })) {
      if (child.localName === 'r') {
        const text = child.child('t').textContent;
        const rStyle = { ...defRPrStyle, ...parseRunStyle(child.child('rPr'), theme, rels) };
        if (text.length > 0) items.push({ kind: 'text', text, style: rStyle });
      } else if (child.localName === 'br') {
        items.push({ kind: 'break' });
      } else if (child.localName === 'm' && child.namespaceURI === A14_NS) {
        const om = child.child('oMath').exists ? child.child('oMath') : child.child('oMathPara');
        if (om.exists) {
          items.push({ kind: 'math', parsed: parseOmml(om) });
        }
      } else if (child.localName === 'oMath' || child.localName === 'oMathPara') {
        items.push({ kind: 'math', parsed: parseOmml(child) });
      }
    }

    paragraphs.push({
      alignment,
      bulletChar: buChar,
      autoNumType,
      autoNumStartAt,
      lineHeight,
      items,
    });
  }

  return { props, fontScale, placeholderRunStyle, paragraphs };
}

function parseBackground(
  cSld: SafeXmlNode,
  theme: DrawingTheme,
  basePartPath: string,
  rels: RelationshipMap,
): PptxBackground | null {
  const bgPr = cSld.path('bg', 'bgPr');
  if (bgPr.exists) {
    return {
      fill: parseDrawingFill(bgPr, theme),
      basePartPath,
      rels,
    };
  }
  const bgRef = cSld.path('bg', 'bgRef');
  if (bgRef.exists) {
    const color = resolveDrawingColorCss(bgRef, theme);
    if (color) {
      return { fill: { kind: 'solid', color }, basePartPath, rels };
    }
  }
  return null;
}

interface NodeParseContext {
  basePartPath: string;
  rels: RelationshipMap;
  theme: DrawingTheme;
  tableStyles?: ReadonlyMap<string, SafeXmlNode>;
  layoutPlaceholders?: readonly PptxShapeNode[];
  masterPlaceholders?: readonly PptxShapeNode[];
  masterTitleStyle?: PptxRunStyle;
  masterBodyStyle?: PptxRunStyle;
  defaultTextStyle?: PptxRunStyle;
  pathPrefix: string;
}

function parseShapeNode(node: SafeXmlNode, index: number, ctx: NodeParseContext): PptxShapeNode | null {
  const nv = node.path('nvSpPr');
  const cNvPr = nv.child('cNvPr');
  const id = cNvPr.attr('id') ?? `sp-${index}`;
  const name = cNvPr.attr('name');
  const hidden = cNvPr.boolAttr('hidden', false) || undefined;
  const placeholder = parsePlaceholder(nv.child('nvPr'));

  const layoutMatch = findMatchingPlaceholder(placeholder, ctx.layoutPlaceholders ?? []);
  const masterMatch = findMatchingPlaceholder(placeholder, ctx.masterPlaceholders ?? []);

  const spPr = node.child('spPr');
  const localTransform = parseTransform2D(spPr.child('xfrm'));
  const transform =
    localTransform ??
    layoutMatch?.transform ??
    masterMatch?.transform ?? {
      x: 0,
      y: 0,
      width: 0,
      height: 0,
      rotationDeg: 0,
      flipH: false,
      flipV: false,
    };

  const prstGeom = spPr.child('prstGeom');
  const custGeom = spPr.child('custGeom');
  const preset = prstGeom.exists
    ? (prstGeom.attr('prst') ?? 'rect')
    : (layoutMatch?.preset ?? masterMatch?.preset ?? 'rect');
  const adjustments = prstGeom.exists ? parsePresetAdjustments(prstGeom) : {};
  const customPaths = custGeom.exists
    ? customGeometryToSvgPaths(custGeom, transform.width, transform.height)
    : undefined;

  const lnNode = spPr.child('ln');
  const hasExplicitNoLine = lnNode.exists && lnNode.child('noFill').exists;
  const hasExplicitNoFill = spPr.child('noFill').exists;
  const isConnector =
    node.localName === 'cxnSp' ||
    (spPr.child('prstGeom').attr('prst') ?? '').includes('Connector');

  const pStyle = node.child('style');
  let styleFill: DrawingFill | null = null;
  let styleStroke: DrawingStroke | null = null;
  let styleFontColor: string | undefined;
  if (pStyle.exists) {
    const fillRef = pStyle.child('fillRef');
    if (!isConnector && fillRef.exists && (fillRef.intAttr('idx') ?? 0) > 0) {
      const c = resolveDrawingColor(fillRef, ctx.theme);
      if (c) {
        const hex = resolveDrawingColorCss(fillRef, ctx.theme);
        if (hex) styleFill = { kind: 'solid', color: hex };
      }
    }
    const lnRef = pStyle.child('lnRef');
    if (lnRef.exists && (lnRef.intAttr('idx') ?? 0) > 0) {
      const hex = resolveDrawingColorCss(lnRef, ctx.theme);
      if (hex) styleStroke = { widthPx: 1, color: hex };
    }
    const fontRef = pStyle.child('fontRef');
    if (fontRef.exists) {
      styleFontColor = resolveDrawingColorCss(fontRef, ctx.theme) ?? undefined;
    }
  }

  const localFill = parseDrawingFill(spPr, ctx.theme);
  const fill = isConnector
    ? { kind: 'none' as const }
    : hasExplicitNoFill
      ? { kind: 'none' as const }
      : (localFill ?? layoutMatch?.fill ?? masterMatch?.fill ?? styleFill ?? null);

  const localStroke = parseDrawingStroke(lnNode, ctx.theme);
  // Explicit <a:ln><a:noFill/></a:ln> cancels inherited/theme lnRef strokes.
  const stroke = hasExplicitNoLine
    ? null
    : (localStroke ?? layoutMatch?.stroke ?? masterMatch?.stroke ?? styleStroke ?? null);

  const phType = placeholder?.type;
  const isTitle = phType === 'title' || phType === 'ctrTitle';
  const baseMasterStyle = isTitle
    ? ctx.masterTitleStyle
    : phType
      ? ctx.masterBodyStyle
      : ctx.defaultTextStyle;
  const inheritedRunStyle: PptxRunStyle | undefined =
    baseMasterStyle || masterMatch?.textBody?.placeholderRunStyle || layoutMatch?.textBody?.placeholderRunStyle
      ? {
          ...(baseMasterStyle ?? {}),
          ...(masterMatch?.textBody?.placeholderRunStyle ?? {}),
          ...(layoutMatch?.textBody?.placeholderRunStyle ?? {}),
        }
      : undefined;
  const inheritedBodyProps = layoutMatch?.textBody?.props ?? masterMatch?.textBody?.props;

  const shadow = parseOuterShadow(spPr.child('effectLst'), ctx.theme);
  const textBody = parseTextBody(
    node.child('txBody'),
    ctx.theme,
    ctx.rels,
    styleFontColor,
    inheritedRunStyle,
    inheritedBodyProps,
  );

  return {
    kind: 'shape',
    id,
    path: `${ctx.pathPrefix}/${index}`,
    name,
    hidden,
    transform,
    placeholder,
    preset,
    adjustments,
    customPaths,
    fill,
    stroke,
    shadow,
    textBody,
  };
}

function parsePicNode(node: SafeXmlNode, index: number, ctx: NodeParseContext): PptxPicNode | null {
  const cNvPr = node.path('nvPicPr', 'cNvPr');
  const id = cNvPr.attr('id') ?? `pic-${index}`;
  const name = cNvPr.attr('name');
  const alt = cNvPr.attr('descr');
  const hidden = cNvPr.boolAttr('hidden', false) || undefined;
  const placeholder = parsePlaceholder(node.path('nvPicPr', 'nvPr'));

  const spPr = node.child('spPr');
  const transform = parseTransform2D(spPr.child('xfrm'));
  if (!transform) return null;

  const blipFill = node.child('blipFill');
  const blip = blipFill.child('blip');
  const relId = blip.attr('r:embed') ?? blip.attr('r:link');
  const rel = relId ? ctx.rels.get(relId) : undefined;
  const sr = blipFill.child('srcRect');
  const srcRect = sr.exists
    ? {
        l: pctToDecimal(sr.numAttr('l') ?? 0),
        t: pctToDecimal(sr.numAttr('t') ?? 0),
        r: pctToDecimal(sr.numAttr('r') ?? 0),
        b: pctToDecimal(sr.numAttr('b') ?? 0),
      }
    : undefined;

  return {
    kind: 'pic',
    id,
    path: `${ctx.pathPrefix}/${index}`,
    name,
    hidden,
    transform,
    placeholder,
    packagePath:
      rel && rel.targetMode === 'Internal'
        ? resolveRelationshipTarget(ctx.basePartPath, rel.target)
        : undefined,
    externalUrl: rel && rel.targetMode === 'External' ? rel.target : undefined,
    preset: spPr.child('prstGeom').attr('prst'),
    srcRect,
    alt,
    stroke: parseDrawingStroke(spPr.child('ln'), ctx.theme),
  };
}

function resolveTableStylePart(
  tblStyle: SafeXmlNode | undefined,
  partName: string,
  theme: DrawingTheme,
): { fillColor?: string; textColor?: string; bold?: boolean } {
  if (!tblStyle || !tblStyle.exists) return {};
  const part = tblStyle.child(partName);
  if (!part.exists) return {};
  const fill = parseDrawingFill(part.path('tcStyle', 'fill'), theme);
  const tcTx = part.child('tcTxStyle');
  const textColor = tcTx.exists ? (resolveDrawingColorCss(tcTx, theme) ?? undefined) : undefined;
  const bAttr = tcTx.attr('b');
  const bold = bAttr === 'on' || bAttr === '1' || bAttr === 'true' ? true : undefined;
  return {
    fillColor: fill?.kind === 'solid' ? fill.color : undefined,
    textColor,
    bold,
  };
}

function parseTableNode(node: SafeXmlNode, index: number, ctx: NodeParseContext): PptxTableNode | null {
  const cNvPr = node.path('nvGraphicFramePr', 'cNvPr');
  const id = cNvPr.attr('id') ?? `tbl-${index}`;
  const hidden = cNvPr.boolAttr('hidden', false) || undefined;
  const transform = parseTransform2D(node.child('xfrm'));
  const tbl = node.path('graphic', 'graphicData', 'tbl');
  if (!transform || !tbl.exists) return null;

  const tblPr = tbl.child('tblPr');
  const styleId = tblPr.child('tableStyleId').textContent.trim();
  const tblStyle = styleId
    ? (ctx.tableStyles?.get(styleId) ?? getPredefinedTableStyle(styleId))
    : undefined;
  const firstRowOn = tblPr.boolAttr('firstRow', false);
  const lastRowOn = tblPr.boolAttr('lastRow', false);
  const firstColOn = tblPr.boolAttr('firstCol', false);
  const lastColOn = tblPr.boolAttr('lastCol', false);
  const bandRowOn = tblPr.boolAttr('bandRow', false);
  const bandColOn = tblPr.boolAttr('bandCol', false);

  const wholeTblStyle = resolveTableStylePart(tblStyle, 'wholeTbl', ctx.theme);
  const firstRowStyle = firstRowOn ? resolveTableStylePart(tblStyle, 'firstRow', ctx.theme) : {};
  const lastRowStyle = lastRowOn ? resolveTableStylePart(tblStyle, 'lastRow', ctx.theme) : {};
  const firstColStyle = firstColOn ? resolveTableStylePart(tblStyle, 'firstCol', ctx.theme) : {};
  const lastColStyle = lastColOn ? resolveTableStylePart(tblStyle, 'lastCol', ctx.theme) : {};
  const band1HStyle = bandRowOn ? resolveTableStylePart(tblStyle, 'band1H', ctx.theme) : {};
  const band2HStyle = bandRowOn ? resolveTableStylePart(tblStyle, 'band2H', ctx.theme) : {};
  const band1VStyle = bandColOn ? resolveTableStylePart(tblStyle, 'band1V', ctx.theme) : {};

  const colWidthsPx = tbl
    .child('tblGrid')
    .children('gridCol')
    .map((c) => emuToPx(c.numAttr('w') ?? 914400));

  const trNodes = tbl.children('tr');
  const rowCount = trNodes.length;
  const rows: PptxTableRow[] = trNodes.map((tr, rIdx) => {
    const heightPx = emuToPx(tr.numAttr('h') ?? 370840);
    const tcNodes = tr.children('tc');
    const colCount = tcNodes.length;
    const isFirstRow = firstRowOn && rIdx === 0;
    const isLastRow = lastRowOn && rIdx === rowCount - 1;
    const dataRowIdx = firstRowOn ? rIdx - 1 : rIdx;

    const cells: PptxTableCell[] = tcNodes.map((tc, cIdx) => {
      const tcPr = tc.child('tcPr');
      const localFill = parseDrawingFill(tcPr, ctx.theme);
      const isFirstCol = firstColOn && cIdx === 0;
      const isLastCol = lastColOn && cIdx === colCount - 1;

      const rowBand =
        !isFirstRow && !isLastRow && bandRowOn && dataRowIdx >= 0
          ? dataRowIdx % 2 === 0
            ? band1HStyle
            : band2HStyle
          : {};
      const colBand = !isFirstCol && !isLastCol && bandColOn && cIdx % 2 === 0 ? band1VStyle : {};
      const resolvedStyle = {
        ...wholeTblStyle,
        ...colBand,
        ...rowBand,
        ...(isFirstCol ? firstColStyle : {}),
        ...(isLastCol ? lastColStyle : {}),
        ...(isLastRow ? lastRowStyle : {}),
        ...(isFirstRow ? firstRowStyle : {}),
      };

      return {
        colSpan: Math.max(1, tc.intAttr('gridSpan') ?? 1),
        rowSpan: Math.max(1, tc.intAttr('rowSpan') ?? 1),
        hMerge: tc.boolAttr('hMerge', false) || undefined,
        vMerge: tc.boolAttr('vMerge', false) || undefined,
        fillColor: localFill?.kind === 'solid' ? localFill.color : resolvedStyle.fillColor,
        textColor: resolvedStyle.textColor,
        bold: resolvedStyle.bold,
        textBody: parseTextBody(tc.child('txBody'), ctx.theme, ctx.rels, resolvedStyle.textColor),
        borders: {
          top: parseDrawingStroke(tcPr.child('lnT'), ctx.theme),
          right: parseDrawingStroke(tcPr.child('lnR'), ctx.theme),
          bottom: parseDrawingStroke(tcPr.child('lnB'), ctx.theme),
          left: parseDrawingStroke(tcPr.child('lnL'), ctx.theme),
        },
      };
    });
    return { heightPx, cells };
  });

  return {
    kind: 'table',
    id,
    path: `${ctx.pathPrefix}/${index}`,
    hidden,
    transform,
    colWidthsPx,
    rows,
  };
}

function parseSpTreeNodes(spTree: SafeXmlNode, ctx: NodeParseContext): PptxNode[] {
  const nodes: PptxNode[] = [];
  let idx = 0;

  const expanded = expandMceChildren(spTree, {
    supportedNamespaces: new Set([A14_NS]),
    acceptChoice: (choice) => {
      const mathWrappers = choice.findAll('m', A14_NS);
      if (mathWrappers.length === 0) return false;
      return mathWrappers.every((mw) => {
        const om = mw.child('oMath').exists ? mw.child('oMath') : mw.child('oMathPara');
        return om.exists && parseOmml(om).fullyRecognized;
      });
    },
  });

  for (const child of expanded) {
    if (child.localName === 'sp' || child.localName === 'cxnSp') {
      const sp = parseShapeNode(child, idx, ctx);
      if (sp) nodes.push(sp);
      idx += 1;
    } else if (child.localName === 'pic') {
      const pic = parsePicNode(child, idx, ctx);
      if (pic) nodes.push(pic);
      idx += 1;
    } else if (child.localName === 'graphicFrame') {
      const tbl = parseTableNode(child, idx, ctx);
      if (tbl) nodes.push(tbl);
      idx += 1;
    } else if (child.localName === 'grpSp') {
      const cNvPr = child.path('nvGrpSpPr', 'cNvPr');
      const id = cNvPr.attr('id') ?? `grp-${idx}`;
      const hidden = cNvPr.boolAttr('hidden', false) || undefined;
      const transform = parseTransform2D(child.path('grpSpPr', 'xfrm'));
      if (transform) {
        const groupPath = `${ctx.pathPrefix}/${idx}`;
        const children = parseSpTreeNodes(child, { ...ctx, pathPrefix: groupPath });
        const grp: PptxGroupNode = {
          kind: 'group',
          id,
          path: groupPath,
          name: cNvPr.attr('name'),
          hidden,
          transform,
          children,
        };
        nodes.push(grp);
      }
      idx += 1;
    } else if (child.localName === 'm' && child.namespaceURI === A14_NS) {
      const om = child.child('oMath').exists ? child.child('oMath') : child.child('oMathPara');
      if (om.exists) {
        const mathNode: PptxMathNode = {
          kind: 'math',
          id: `math-${idx}`,
          path: `${ctx.pathPrefix}/${idx}`,
          transform: { x: 0, y: 0, width: 200, height: 60, rotationDeg: 0, flipH: false, flipV: false },
          parsed: parseOmml(om),
        };
        nodes.push(mathNode);
      }
      idx += 1;
    }
  }
  return nodes;
}

function splitPlaceholders(nodes: readonly PptxNode[]): {
  nonPlaceholders: PptxNode[];
  placeholders: PptxShapeNode[];
} {
  const nonPlaceholders: PptxNode[] = [];
  const placeholders: PptxShapeNode[] = [];
  for (const n of nodes) {
    if (n.placeholder) {
      if (n.kind === 'shape') placeholders.push(n);
    } else {
      nonPlaceholders.push(n);
    }
  }
  return { nonPlaceholders, placeholders };
}

export async function parsePptx(
  input: ArrayBuffer | Uint8Array | Blob,
  options: PptxParseOptions = {},
): Promise<PptxPresentation> {
  const pkg = await SafeZipPackage.load(input, {
    limits: options.zipLimits,
    lazyMedia: options.lazyMedia ?? true,
    xml: { trimXmlDeclaration: true },
  });

  const rootRels = await pkg.readRelationships();
  const presRel = findRelationshipByType(rootRels, 'officeDocument');
  const presPath = presRel ? resolveRelationshipTarget('', presRel.target) : 'ppt/presentation.xml';

  const presXml = await pkg.readXml(presPath);
  if (!presXml) throw new Error(`Missing presentation part: ${presPath}`);
  const presRels = await pkg.readRelationships(presPath);

  const sldSz = presXml.child('sldSz');
  const slideWidthPx = emuToPx(sldSz.numAttr('cx') ?? 12192000); // default 16:9 widescreen
  const slideHeightPx = emuToPx(sldSz.numAttr('cy') ?? 6858000);

  const tableStyles = new Map<string, SafeXmlNode>();
  const tableStylesRel = findRelationshipByType(presRels, 'tableStyles');
  const tableStylesPath = tableStylesRel
    ? resolveRelationshipTarget(presPath, tableStylesRel.target)
    : 'ppt/tableStyles.xml';
  const tableStylesXml = await pkg.readXml(tableStylesPath);
  if (tableStylesXml) {
    for (const styleEl of tableStylesXml.children('tblStyle')) {
      const id = styleEl.attr('styleId');
      if (id) tableStyles.set(id, styleEl);
    }
  }

  const masters = new Map<string, PptxMaster>();
  const layouts = new Map<string, PptxLayout>();

  const loadMaster = async (masterPath: string): Promise<PptxMaster> => {
    const existing = masters.get(masterPath);
    if (existing) return existing;
    const xml = await pkg.readXml(masterPath);
    if (!xml) {
      const empty: PptxMaster = {
        path: masterPath,
        theme: createDefaultTheme(),
        background: null,
        nodes: [],
        placeholders: [],
      };
      masters.set(masterPath, empty);
      return empty;
    }
    const rels = await pkg.readRelationships(masterPath);
    const themeRel = findRelationshipByType(rels, 'theme');
    const themePath = themeRel ? resolveRelationshipTarget(masterPath, themeRel.target) : undefined;
    const themeXml = themePath ? await pkg.readXml(themePath) : null;
    const theme = themeXml ? parseDrawingTheme(themeXml) : createDefaultTheme();
    const colorMap = parseColorMap(xml.child('clrMap'));
    if (colorMap) theme.colorMap = colorMap;

    const cSld = xml.child('cSld');
    const background = parseBackground(cSld, theme, masterPath, rels);
    const txStyles = xml.child('txStyles');
    const titleDefRPr = txStyles.path('titleStyle', 'lvl1pPr', 'defRPr');
    const bodyDefRPr = txStyles.path('bodyStyle', 'lvl1pPr', 'defRPr');
    const titleStyle = titleDefRPr.exists ? parseRunStyle(titleDefRPr, theme, rels) : undefined;
    const bodyStyle = bodyDefRPr.exists ? parseRunStyle(bodyDefRPr, theme, rels) : undefined;

    const allNodes = parseSpTreeNodes(cSld.child('spTree'), {
      basePartPath: masterPath,
      rels,
      theme,
      masterTitleStyle: titleStyle,
      masterBodyStyle: bodyStyle,
      pathPrefix: `master(${masterPath})`,
    });
    const { nonPlaceholders, placeholders } = splitPlaceholders(allNodes);

    const master: PptxMaster = {
      path: masterPath,
      theme,
      background,
      nodes: nonPlaceholders,
      placeholders,
      titleStyle,
      bodyStyle,
    };
    masters.set(masterPath, master);
    return master;
  };

  const loadLayout = async (layoutPath: string): Promise<PptxLayout> => {
    const existing = layouts.get(layoutPath);
    if (existing) return existing;
    const xml = await pkg.readXml(layoutPath);
    if (!xml) {
      const empty: PptxLayout = {
        path: layoutPath,
        showMasterSp: true,
        background: null,
        nodes: [],
        placeholders: [],
      };
      layouts.set(layoutPath, empty);
      return empty;
    }
    const rels = await pkg.readRelationships(layoutPath);
    const masterRel = findRelationshipByType(rels, 'slideMaster');
    const masterPath = masterRel ? resolveRelationshipTarget(layoutPath, masterRel.target) : undefined;
    const master = masterPath ? await loadMaster(masterPath) : undefined;
    const theme = master?.theme ?? createDefaultTheme();
    const showMasterSp = xml.boolAttr('showMasterSp', true);

    const cSld = xml.child('cSld');
    const background = parseBackground(cSld, theme, layoutPath, rels);
    const allNodes = parseSpTreeNodes(cSld.child('spTree'), {
      basePartPath: layoutPath,
      rels,
      theme,
      masterPlaceholders: master?.placeholders,
      pathPrefix: `layout(${layoutPath})`,
    });
    const { nonPlaceholders, placeholders } = splitPlaceholders(allNodes);

    const layout: PptxLayout = {
      path: layoutPath,
      masterPath,
      showMasterSp,
      background,
      nodes: nonPlaceholders,
      placeholders,
    };
    layouts.set(layoutPath, layout);
    return layout;
  };

  const slideRefs = presXml.child('sldIdLst').children('sldId');
  const slides: PptxSlide[] = [];

  for (let i = 0; i < slideRefs.length; i++) {
    const rId = slideRefs[i].attr('r:id');
    const rel = rId ? presRels.get(rId) : undefined;
    if (!rel) continue;
    const slidePath = resolveRelationshipTarget(presPath, rel.target);
    const slideRels = await pkg.readRelationships(slidePath);
    const layoutRel = findRelationshipByType(slideRels, 'slideLayout');
    const layoutPath = layoutRel ? resolveRelationshipTarget(slidePath, layoutRel.target) : undefined;
    const layout = layoutPath ? await loadLayout(layoutPath) : undefined;
    const master = layout?.masterPath ? masters.get(layout.masterPath) : undefined;
    const theme = master?.theme ?? createDefaultTheme();

    let loadedNodes: PptxNode[] | null = null;
    let background: PptxBackground | null = null;
    let showMasterSp = true;

    const materialize = async (): Promise<PptxNode[]> => {
      if (loadedNodes !== null) return loadedNodes;
      const slideXml = await pkg.readXml(slidePath);
      if (!slideXml) {
        loadedNodes = [];
        return loadedNodes;
      }
      showMasterSp = slideXml.boolAttr('showMasterSp', true);
      const cSld = slideXml.child('cSld');
      background = parseBackground(cSld, theme, slidePath, slideRels);
      loadedNodes = parseSpTreeNodes(cSld.child('spTree'), {
        basePartPath: slidePath,
        rels: slideRels,
        theme,
        tableStyles,
        layoutPlaceholders: layout?.placeholders,
        masterPlaceholders: master?.placeholders,
        masterTitleStyle: master?.titleStyle,
        masterBodyStyle: master?.bodyStyle,
        pathPrefix: `slide/${i}`,
      });
      slide.showMasterSp = showMasterSp;
      slide.background = background;
      slide.nodesLazy = false;
      return loadedNodes;
    };

    const slide: PptxSlide = {
      index: i,
      path: slidePath,
      layoutPath,
      masterPath: layout?.masterPath,
      showMasterSp,
      background,
      nodesLazy: true,
      getNodes: materialize,
      getLoadedNodes: () => loadedNodes,
    };

    if (!options.lazySlides) {
      await materialize();
    }
    slides.push(slide);
  }

  return {
    pkg,
    slideWidthPx,
    slideHeightPx,
    tableStyles,
    masters,
    layouts,
    slides,
  };
}
