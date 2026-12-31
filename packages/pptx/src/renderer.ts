/**
 * PresentationML canvas/layer-stack renderer implementing @ooxml-renderer/viewer-kit.
 */

import {
  MediaUrlCache,
  ptToPx,
  resolveRelationshipTarget,
  type ExternalMediaPolicy,
} from '@ooxml-renderer/core';
import {
  cssFontFamilyStack,
  fillToCssBackground,
  formatCssTransform,
  getOoxmlPresetTextRectangle,
  renderDrawingShapeSvg,
} from '@ooxml-renderer/drawingml';
import { renderOmmlToMathElement } from '@ooxml-renderer/omml';
import {
  DomOverlayLayer,
  DomSourceMap,
  loadConfiguredFonts,
  searchTextEntries,
  type FitMode,
  type FontFaceConfig,
  type RenderResultBase,
  type SurfaceHandle,
  type TextIndexEntry,
  type TextSearchOptions,
} from '@ooxml-renderer/viewer-kit';
import type {
  PptxBackground,
  PptxGroupNode,
  PptxMathNode,
  PptxNode,
  PptxPicNode,
  PptxPresentation,
  PptxShapeNode,
  PptxSlide,
  PptxTableNode,
  PptxTextBody,
} from './model';
import { pptxBaselineShiftEm } from './font-metrics';
import { parsePptx, type PptxParseOptions } from './parser';

export interface PptxRenderOptions {
  fitMode?: FitMode;
  zoomPercent?: number;
  externalMedia?: ExternalMediaPolicy;
  fontFaces?: readonly FontFaceConfig[];
  signal?: AbortSignal;
  onNodeError?: (nodeId: string, error: unknown) => void;
}

export interface PptxRenderResult extends RenderResultBase {
  format: 'pptx';
  presentation: PptxPresentation;
}

function collectTextBodyText(tb: PptxTextBody | undefined): string {
  if (!tb) return '';
  return tb.paragraphs
    .map((p) =>
      p.items
        .map((it) => (it.kind === 'text' ? it.text : it.kind === 'break' ? '\n' : ''))
        .join(''),
    )
    .join('\n');
}

export async function buildPptxTextIndex(presentation: PptxPresentation): Promise<TextIndexEntry[]> {
  const entries: TextIndexEntry[] = [];
  const walk = (slideIndex: number, nodes: readonly PptxNode[]): void => {
    for (const node of nodes) {
      if (node.kind === 'shape') {
        const text = collectTextBodyText(node.textBody);
        if (text.trim()) {
          entries.push({
            surfaceIndex: slideIndex,
            path: node.path,
            kind: 'shape',
            text,
            bounds: {
              x: node.transform.x,
              y: node.transform.y,
              width: node.transform.width,
              height: node.transform.height,
            },
          });
        }
      } else if (node.kind === 'table') {
        const cellTexts: string[] = [];
        for (const r of node.rows) {
          for (const c of r.cells) {
            const t = collectTextBodyText(c.textBody);
            if (t.trim()) cellTexts.push(t);
          }
        }
        const joined = cellTexts.join(' ');
        if (joined.trim()) {
          entries.push({
            surfaceIndex: slideIndex,
            path: node.path,
            kind: 'table',
            text: joined,
            bounds: {
              x: node.transform.x,
              y: node.transform.y,
              width: node.transform.width,
              height: node.transform.height,
            },
          });
        }
      } else if (node.kind === 'group') {
        walk(slideIndex, node.children);
      }
    }
  };

  for (const slide of presentation.slides) {
    const nodes = await slide.getNodes();
    walk(slide.index, nodes);
  }
  return entries;
}

function renderTextBody(tb: PptxTextBody, container: HTMLElement, boxHeightPx?: number): void {
  container.style.display = 'flex';
  container.style.flexDirection = 'column';
  container.style.boxSizing = 'border-box';
  // PowerPoint keeps anchor="ctr" text vertically centered even when authored tIns+bIns
  // exceeds the shape's physical height (common in compact diagram pills).
  const vInsetTooTall =
    tb.props.anchor === 'ctr' &&
    boxHeightPx !== undefined &&
    boxHeightPx > 0 &&
    tb.props.insetTopPx + tb.props.insetBottomPx >= boxHeightPx * 0.7;
  const padTop = vInsetTooTall ? 0 : tb.props.insetTopPx;
  const padBottom = vInsetTooTall ? 0 : tb.props.insetBottomPx;
  container.style.padding = `${padTop}px ${tb.props.insetRightPx}px ${padBottom}px ${tb.props.insetLeftPx}px`;
  container.style.justifyContent =
    tb.props.anchor === 'ctr' ? 'center' : tb.props.anchor === 'b' ? 'flex-end' : 'flex-start';
  container.style.whiteSpace = tb.props.wrap === 'none' ? 'nowrap' : 'pre-wrap';
  container.style.overflowWrap = tb.props.wrap === 'none' ? 'normal' : 'break-word';

  for (const p of tb.paragraphs) {
    const pEl = document.createElement('div');
    pEl.style.margin = '0';
    if (p.alignment) pEl.style.textAlign = p.alignment;
    pEl.style.lineHeight = String(p.lineHeight ?? 1.2);
    // PowerPoint's default East Asian text hanging punctuation lets end-of-line punctuation hang.
    pEl.style.setProperty('hanging-punctuation', 'allow-end');
    if (p.spaceBeforePt) pEl.style.marginTop = `${ptToPx(p.spaceBeforePt)}px`;
    if (p.spaceAfterPt) pEl.style.marginBottom = `${ptToPx(p.spaceAfterPt)}px`;
    if (p.items.length === 0) {
      // Empty paragraphs still occupy one line box in PowerPoint (defaulting to 18pt).
      const emptySize = p.fontSizePt ?? 18;
      const scaled = tb.fontScale ? emptySize * tb.fontScale : emptySize;
      pEl.style.fontSize = `${Math.round(scaled * 100) / 100}pt`;
      pEl.appendChild(document.createElement('br'));
    }
    if (p.bulletChar) {
      const bullet = document.createElement('span');
      bullet.textContent = `${p.bulletChar} `;
      bullet.style.marginRight = '2px';
      let bulletPt: number | undefined;
      for (const item of p.items) {
        if (item.kind === 'text' && item.style.fontSizePt) {
          bulletPt = Math.max(bulletPt ?? 0, item.style.fontSizePt);
        }
      }
      const sizePt = bulletPt ?? p.fontSizePt;
      if (sizePt) {
        const scaled = tb.fontScale ? sizePt * tb.fontScale : sizePt;
        bullet.style.fontSize = `${Math.round(scaled * 100) / 100}pt`;
      }
      pEl.appendChild(bullet);
    }
    for (const item of p.items) {
      if (item.kind === 'break') {
        pEl.appendChild(document.createElement('br'));
      } else if (item.kind === 'math') {
        pEl.appendChild(renderOmmlToMathElement(item.parsed.node));
      } else {
        const el = item.style.href ? document.createElement('a') : document.createElement('span');
        if (item.style.href && el instanceof HTMLAnchorElement) {
          el.href = item.style.href;
          el.target = '_blank';
          el.rel = 'noopener noreferrer';
        }
        el.textContent = item.text;
        if (item.style.fontFamily) el.style.fontFamily = cssFontFamilyStack(item.style.fontFamily);
        if (item.style.fontSizePt) {
          const scaled = tb.fontScale ? item.style.fontSizePt * tb.fontScale : item.style.fontSizePt;
          el.style.fontSize = `${Math.round(scaled * 100) / 100}pt`;
        }
        if (item.style.bold) el.style.fontWeight = 'bold';
        if (item.style.italic) el.style.fontStyle = 'italic';
        if (item.style.underline) el.style.textDecoration = 'underline';
        if (item.style.color) el.style.color = item.style.color;
        const shiftEm = pptxBaselineShiftEm(item.style.fontFamily);
        if (shiftEm && item.style.fontSizePt) {
          const scaledPx = ptToPx(tb.fontScale ? item.style.fontSizePt * tb.fontScale : item.style.fontSizePt);
          el.style.position = 'relative';
          el.style.top = `${Math.round(shiftEm * scaledPx * 100) / 100}px`;
        }
        pEl.appendChild(el);
      }
    }
    // A trailing line break still ends with an empty line sized by the paragraph mark.
    if (p.items.length > 0 && p.items[p.items.length - 1].kind === 'break') {
      const tail = document.createElement('span');
      tail.textContent = '\u200b';
      const markSize = p.fontSizePt ?? 18;
      const scaled = tb.fontScale ? markSize * tb.fontScale : markSize;
      tail.style.fontSize = `${Math.round(scaled * 100) / 100}pt`;
      pEl.appendChild(tail);
    }
    container.appendChild(pEl);
  }
}

function positionBox(el: HTMLElement, node: PptxNode): void {
  el.style.position = 'absolute';
  el.style.left = `${node.transform.x}px`;
  el.style.top = `${node.transform.y}px`;
  el.style.width = `${node.transform.width}px`;
  el.style.height = `${node.transform.height}px`;
  el.style.boxSizing = 'border-box';
  const tx = formatCssTransform(node.transform);
  if (tx) {
    el.style.transform = tx;
    el.style.transformOrigin = 'center center';
  }
  el.dataset.rendererPath = node.path;
}

function createShapeElement(node: PptxShapeNode): HTMLElement {
  const wrap = document.createElement('div');
  wrap.className = 'ooxml-pptx-shape';
  positionBox(wrap, node);

  const svg = renderDrawingShapeSvg({
    id: `${node.id}-${node.path}`,
    preset: node.preset,
    widthPx: node.transform.width,
    heightPx: node.transform.height,
    adjustments: node.adjustments,
    customPaths: node.customPaths,
    fill: node.fill,
    stroke: node.stroke,
    shadow: node.shadow,
  });
  wrap.appendChild(svg);

  if (node.textBody) {
    const textLayer = document.createElement('div');
    textLayer.className = 'ooxml-pptx-text';
    textLayer.style.position = 'absolute';
    const textRect = !node.customPaths?.length
      ? getOoxmlPresetTextRectangle(
          node.preset,
          node.transform.width,
          node.transform.height,
          node.adjustments ? new Map(Object.entries(node.adjustments)) : undefined,
        )
      : null;
    if (textRect && textRect.w > 0 && textRect.h > 0) {
      textLayer.style.left = `${textRect.x}px`;
      textLayer.style.top = `${textRect.y}px`;
      textLayer.style.width = `${textRect.w}px`;
      textLayer.style.height = `${textRect.h}px`;
    } else {
      textLayer.style.inset = '0';
    }
    renderTextBody(node.textBody, textLayer, textRect?.h ?? node.transform.height);
    wrap.appendChild(textLayer);
  }

  return wrap;
}

function createPicElement(
  node: PptxPicNode,
  mediaCache: MediaUrlCache,
  asyncTasks: Promise<void>[],
  options: PptxRenderOptions,
): HTMLElement {
  const wrap = document.createElement('div');
  wrap.className = 'ooxml-pptx-pic';
  wrap.style.overflow = 'hidden';
  positionBox(wrap, node);

  if (node.stroke) {
    wrap.style.border = `${node.stroke.widthPx}px solid ${node.stroke.color}`;
  }

  const img = document.createElement('img');
  img.style.width = '100%';
  img.style.height = '100%';
  img.style.objectFit = 'fill';
  if (node.alt) img.alt = node.alt;

  if (node.srcRect) {
    const { l, t, r, b } = node.srcRect;
    const visibleW = Math.max(0.0001, 1 - l - r);
    const visibleH = Math.max(0.0001, 1 - t - b);
    // Crop the source rect and stretch the visible region to fill the frame.
    img.style.position = 'absolute';
    img.style.width = `${100 / visibleW}%`;
    img.style.height = `${100 / visibleH}%`;
    img.style.maxWidth = 'none';
    img.style.maxHeight = 'none';
    img.style.left = `${(-l / visibleW) * 100}%`;
    img.style.top = `${(-t / visibleH) * 100}%`;
  }

  if (node.externalUrl) {
    const safeUrl = mediaCache.resolveExternal(node.externalUrl, {
      externalMedia: options.externalMedia,
    });
    if (!safeUrl) {
      wrap.style.display = 'none';
      return wrap;
    }
    img.src = safeUrl;
  } else if (node.packagePath) {
    asyncTasks.push(
      mediaCache
        .resolvePackageMedia(node.packagePath, {
          signal: options.signal,
          externalMedia: options.externalMedia,
        })
        .then((url) => {
          if (url && !options.signal?.aborted) img.src = url;
        }),
    );
  }

  wrap.appendChild(img);
  return wrap;
}

function createTableElement(node: PptxTableNode): HTMLElement {
  const wrap = document.createElement('div');
  wrap.className = 'ooxml-pptx-table';
  positionBox(wrap, node);

  const tbl = document.createElement('table');
  tbl.style.width = '100%';
  tbl.style.height = '100%';
  tbl.style.borderCollapse = 'collapse';
  tbl.style.tableLayout = 'fixed';

  if (node.colWidthsPx.length > 0) {
    const cg = document.createElement('colgroup');
    for (const cw of node.colWidthsPx) {
      const col = document.createElement('col');
      col.style.width = `${cw}px`;
      cg.appendChild(col);
    }
    tbl.appendChild(cg);
  }

  const tbody = document.createElement('tbody');
  for (const row of node.rows) {
    const tr = document.createElement('tr');
    if (row.heightPx > 0) tr.style.height = `${row.heightPx}px`;
    for (const cell of row.cells) {
      if (cell.hMerge || cell.vMerge) continue;
      const td = document.createElement('td');
      if (cell.colSpan > 1) td.colSpan = cell.colSpan;
      if (cell.rowSpan > 1) td.rowSpan = cell.rowSpan;
      if (cell.fillColor) td.style.backgroundColor = cell.fillColor;
      if (cell.textColor) td.style.color = cell.textColor;
      if (cell.bold) td.style.fontWeight = 'bold';
      td.style.borderTop = cell.borders?.top
        ? `${cell.borders.top.widthPx}px solid ${cell.borders.top.color}`
        : '1px solid rgba(0,0,0,0.15)';
      td.style.borderRight = cell.borders?.right
        ? `${cell.borders.right.widthPx}px solid ${cell.borders.right.color}`
        : '1px solid rgba(0,0,0,0.15)';
      td.style.borderBottom = cell.borders?.bottom
        ? `${cell.borders.bottom.widthPx}px solid ${cell.borders.bottom.color}`
        : '1px solid rgba(0,0,0,0.15)';
      td.style.borderLeft = cell.borders?.left
        ? `${cell.borders.left.widthPx}px solid ${cell.borders.left.color}`
        : '1px solid rgba(0,0,0,0.15)';
      if (cell.textBody) {
        // Never set display:flex directly on <td> — it destroys HTML table column layout.
        const inner = document.createElement('div');
        inner.style.width = '100%';
        inner.style.height = '100%';
        renderTextBody(cell.textBody, inner);
        td.appendChild(inner);
      }
      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  }
  tbl.appendChild(tbody);
  wrap.appendChild(tbl);
  return wrap;
}

function createGroupElement(
  node: PptxGroupNode,
  mediaCache: MediaUrlCache,
  asyncTasks: Promise<void>[],
  options: PptxRenderOptions,
): HTMLElement {
  const wrap = document.createElement('div');
  wrap.className = 'ooxml-pptx-group';
  positionBox(wrap, node);

  const chW = node.transform.childWidth ?? node.transform.width;
  const chH = node.transform.childHeight ?? node.transform.height;
  const chX = node.transform.childX ?? 0;
  const chY = node.transform.childY ?? 0;
  const sx = chW > 0 ? node.transform.width / chW : 1;
  const sy = chH > 0 ? node.transform.height / chH : 1;

  const inner = document.createElement('div');
  inner.style.position = 'absolute';
  inner.style.left = '0';
  inner.style.top = '0';
  inner.style.width = `${chW}px`;
  inner.style.height = `${chH}px`;
  inner.style.transformOrigin = '0 0';
  inner.style.transform = `scale(${sx}, ${sy}) translate(${-chX}px, ${-chY}px)`;

  for (const child of node.children) {
    renderNodeInto(child, inner, mediaCache, asyncTasks, options);
  }
  wrap.appendChild(inner);
  return wrap;
}

function createMathElement(node: PptxMathNode): HTMLElement {
  const wrap = document.createElement('div');
  wrap.className = 'ooxml-pptx-math';
  positionBox(wrap, node);
  wrap.appendChild(renderOmmlToMathElement(node.parsed.node));
  return wrap;
}

function renderNodeInto(
  node: PptxNode,
  parent: HTMLElement,
  mediaCache: MediaUrlCache,
  asyncTasks: Promise<void>[],
  options: PptxRenderOptions,
): void {
  // Hidden shapes and descendants of hidden groups are excluded from rendering
  // while preserved in the model.
  if (node.hidden) return;
  try {
    let el: HTMLElement;
    switch (node.kind) {
      case 'shape':
        el = createShapeElement(node);
        break;
      case 'pic':
        el = createPicElement(node, mediaCache, asyncTasks, options);
        break;
      case 'table':
        el = createTableElement(node);
        break;
      case 'group':
        el = createGroupElement(node, mediaCache, asyncTasks, options);
        break;
      case 'math':
        el = createMathElement(node);
        break;
    }
    parent.appendChild(el);
  } catch (error) {
    options.onNodeError?.(node.id, error);
    const placeholder = document.createElement('div');
    placeholder.className = 'ooxml-pptx-node-error';
    placeholder.style.border = '1px dashed #dc2626';
    placeholder.style.color = '#dc2626';
    placeholder.style.fontSize = '11px';
    positionBox(placeholder, node);
    placeholder.textContent = `Render error: ${node.id}`;
    parent.appendChild(placeholder);
  }
}

function applyBackground(
  slideEl: HTMLElement,
  bg: PptxBackground | null,
  mediaCache: MediaUrlCache,
  asyncTasks: Promise<void>[],
  options: PptxRenderOptions,
): void {
  if (bg?.fill?.kind === 'picture') {
    const rel = bg.rels.get(bg.fill.relId);
    if (rel?.targetMode === 'External') {
      const safe = mediaCache.resolveExternal(rel.target, {
        externalMedia: options.externalMedia,
      });
      if (safe) {
        slideEl.style.background = `url("${safe}") center / cover no-repeat`;
        return;
      }
    } else if (rel) {
      const pkgPath = resolveRelationshipTarget(bg.basePartPath, rel.target);
      asyncTasks.push(
        mediaCache
          .resolvePackageMedia(pkgPath, {
            signal: options.signal,
            externalMedia: options.externalMedia,
          })
          .then((url) => {
            if (url && !options.signal?.aborted) {
              slideEl.style.background = `url("${url}") center / cover no-repeat`;
            }
          }),
      );
      return;
    }
  }
  const css = fillToCssBackground(bg?.fill ?? null);
  slideEl.style.background = css && css !== 'none' ? css : '#ffffff';
}

async function renderSlideElement(
  presentation: PptxPresentation,
  slide: PptxSlide,
  mediaCache: MediaUrlCache,
  asyncTasks: Promise<void>[],
  options: PptxRenderOptions,
): Promise<{ element: HTMLElement; paths: string[] }> {
  const nodes = await slide.getNodes();
  const layout = slide.layoutPath ? presentation.layouts.get(slide.layoutPath) : undefined;
  const master = slide.masterPath ? presentation.masters.get(slide.masterPath) : undefined;

  const slideEl = document.createElement('section');
  slideEl.className = 'ooxml-pptx-slide';
  slideEl.dataset.slideIndex = String(slide.index);
  slideEl.style.position = 'relative';
  slideEl.style.width = `${presentation.slideWidthPx}px`;
  slideEl.style.height = `${presentation.slideHeightPx}px`;
  slideEl.style.overflow = 'hidden';
  slideEl.style.boxShadow = '0 2px 8px rgba(0, 0, 0, 0.16)';

  const effectiveBg = slide.background ?? layout?.background ?? master?.background ?? null;
  applyBackground(slideEl, effectiveBg, mediaCache, asyncTasks, options);

  const paths: string[] = [];
  // Draw order: master -> layout -> slide (gated by showMasterSp flags).
  if (slide.showMasterSp && layout?.showMasterSp !== false && master) {
    for (const node of master.nodes) {
      if (!node.hidden) paths.push(node.path);
      renderNodeInto(node, slideEl, mediaCache, asyncTasks, options);
    }
  }
  if (slide.showMasterSp && layout) {
    for (const node of layout.nodes) {
      if (!node.hidden) paths.push(node.path);
      renderNodeInto(node, slideEl, mediaCache, asyncTasks, options);
    }
  }
  for (const node of nodes) {
    if (!node.hidden) paths.push(node.path);
    renderNodeInto(node, slideEl, mediaCache, asyncTasks, options);
  }

  return { element: slideEl, paths };
}

export async function renderPptxPresentation(
  presentation: PptxPresentation,
  container: HTMLElement,
  options: PptxRenderOptions = {},
): Promise<PptxRenderResult> {
  await loadConfiguredFonts(options.fontFaces);
  container.innerHTML = '';

  const mediaCache = new MediaUrlCache(presentation.pkg);
  const asyncTasks: Promise<void>[] = [];
  const wrapper = document.createElement('div');
  wrapper.className = 'ooxml-pptx-wrapper';
  wrapper.style.display = 'flex';
  wrapper.style.flexDirection = 'column';
  wrapper.style.gap = '16px';
  wrapper.style.alignItems = 'center';

  const zoom = (options.zoomPercent ?? 100) / 100;
  const surfaces: SurfaceHandle[] = [];

  for (const slide of presentation.slides) {
    const { element, paths } = await renderSlideElement(
      presentation,
      slide,
      mediaCache,
      asyncTasks,
      options,
    );
    if (zoom !== 1) {
      element.style.transform = `scale(${zoom})`;
      element.style.transformOrigin = 'top center';
    }
    wrapper.appendChild(element);
    surfaces.push({
      index: slide.index,
      element,
      widthPx: presentation.slideWidthPx,
      heightPx: presentation.slideHeightPx,
      paths,
    });
  }

  container.appendChild(wrapper);
  await Promise.allSettled(asyncTasks);

  const textEntries = await buildPptxTextIndex(presentation);
  const sourceMap = new DomSourceMap(wrapper);
  const overlay = new DomOverlayLayer(wrapper, surfaces);

  return {
    format: 'pptx',
    presentation,
    surfaces,
    sourceMap,
    overlay,
    searchText(query: string | RegExp, searchOptions?: TextSearchOptions) {
      return searchTextEntries(textEntries, query, searchOptions);
    },
    dispose() {
      overlay.dispose();
      mediaCache.dispose();
    },
  };
}

export async function renderPptx(
  input: ArrayBuffer | Uint8Array | Blob,
  container: HTMLElement,
  options: PptxParseOptions & PptxRenderOptions = {},
): Promise<PptxRenderResult> {
  const presentation = await parsePptx(input, options);
  return renderPptxPresentation(presentation, container, options);
}
