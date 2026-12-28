/**
 * WordprocessingML DOM renderer implementing the shared @ooxml-renderer/viewer-kit contract.
 */

import { MediaUrlCache, type ExternalMediaPolicy } from '@ooxml-renderer/core';
import { fillToCssBackground, presetGeometryToSvgPath } from '@ooxml-renderer/drawingml';
import { renderOmmlToMathElement } from '@ooxml-renderer/omml';
import {
  DomOverlayLayer,
  DomSourceMap,
  loadConfiguredFonts,
  searchTextEntries,
  type FontFaceConfig,
  type RenderResultBase,
  type SurfaceHandle,
  type TextIndexEntry,
  type TextSearchOptions,
} from '@ooxml-renderer/viewer-kit';
import type {
  DocxBlock,
  DocxDocument,
  DocxInline,
  DocxParagraph,
  DocxRunStyle,
  DocxTable,
} from './model';
import { parseDocx, type DocxParseOptions } from './parser';

export interface DocxRenderOptions {
  externalMedia?: ExternalMediaPolicy;
  fontFaces?: readonly FontFaceConfig[];
  renderHeaders?: boolean;
  renderFooters?: boolean;
  signal?: AbortSignal;
}

export interface DocxRenderResult extends RenderResultBase {
  format: 'docx';
  document: DocxDocument;
}

function applyRunStyle(el: HTMLElement, style: DocxRunStyle): void {
  if (style.fontFamily) el.style.fontFamily = style.fontFamily;
  if (style.fontSizePt) el.style.fontSize = `${style.fontSizePt}pt`;
  if (style.bold) el.style.fontWeight = 'bold';
  if (style.italic) el.style.fontStyle = 'italic';
  const dec: string[] = [];
  if (style.underline) dec.push('underline');
  if (style.strike) dec.push('line-through');
  if (dec.length) el.style.textDecoration = dec.join(' ');
  if (style.color) el.style.color = style.color;
  if (style.backgroundColor) el.style.backgroundColor = style.backgroundColor;
}

function collectInlineText(inlines: readonly DocxInline[]): string {
  const parts: string[] = [];
  for (const item of inlines) {
    if (item.kind === 'text') parts.push(item.text);
    else if (item.kind === 'hyperlink') parts.push(collectInlineText(item.children));
    else if (item.kind === 'tab') parts.push('\t');
    else if (item.kind === 'shape' && item.text) parts.push(item.text);
  }
  return parts.join('');
}

export function buildDocxTextIndex(doc: DocxDocument): TextIndexEntry[] {
  const entries: TextIndexEntry[] = [];
  const walkBlocks = (blocks: readonly DocxBlock[]): void => {
    for (const block of blocks) {
      if (block.kind === 'paragraph') {
        const text = collectInlineText(block.inlines);
        if (text.trim()) {
          entries.push({ surfaceIndex: 0, path: block.path, kind: 'paragraph', text });
        }
      } else if (block.kind === 'table') {
        for (const row of block.rows) {
          for (const cell of row.cells) {
            if (!cell.vMergeContinue) walkBlocks(cell.blocks);
          }
        }
      }
    }
  };
  walkBlocks(doc.blocks);
  return entries;
}

function renderInlineSync(
  item: DocxInline,
  mediaCache: MediaUrlCache,
  asyncTasks: Promise<void>[],
  options: DocxRenderOptions,
): Node {
  switch (item.kind) {
    case 'text': {
      const tag =
        item.style.vertAlign === 'superscript'
          ? 'sup'
          : item.style.vertAlign === 'subscript'
            ? 'sub'
            : 'span';
      const span = document.createElement(tag);
      span.textContent = item.text;
      applyRunStyle(span, item.style);
      return span;
    }
    case 'tab': {
      const span = document.createElement('span');
      span.textContent = '\t';
      span.style.whiteSpace = 'pre';
      return span;
    }
    case 'break':
      return document.createElement('br');
    case 'hyperlink': {
      const a = document.createElement('a');
      a.href = item.href;
      a.rel = 'noopener noreferrer';
      a.target = '_blank';
      for (const child of item.children) {
        a.appendChild(renderInlineSync(child, mediaCache, asyncTasks, options));
      }
      return a;
    }
    case 'image': {
      const img = document.createElement('img');
      img.style.width = `${item.widthPx}px`;
      img.style.height = `${item.heightPx}px`;
      img.style.objectFit = 'contain';
      img.style.verticalAlign = 'bottom';
      if (item.alt) img.alt = item.alt;
      if (item.externalUrl) {
        const allowed = mediaCache.resolveExternal(item.externalUrl, {
          externalMedia: options.externalMedia,
        });
        if (allowed) img.src = allowed;
      } else if (item.packagePath) {
        asyncTasks.push(
          mediaCache
            .resolvePackageMedia(item.packagePath, {
              signal: options.signal,
              externalMedia: options.externalMedia,
            })
            .then((url) => {
              if (url && !options.signal?.aborted) img.src = url;
            }),
        );
      }
      return img;
    }
    case 'shape': {
      const wrapper = document.createElement('span');
      wrapper.style.display = 'inline-block';
      wrapper.style.position = 'relative';
      wrapper.style.width = `${item.widthPx}px`;
      wrapper.style.height = `${item.heightPx}px`;
      const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
      svg.setAttribute('viewBox', `0 0 ${item.widthPx} ${item.heightPx}`);
      svg.setAttribute('width', String(item.widthPx));
      svg.setAttribute('height', String(item.heightPx));
      const path = document.createElementNS('http://www.w3.org/2000/svg', 'path');
      path.setAttribute('d', presetGeometryToSvgPath(item.preset, item.widthPx, item.heightPx));
      const fillCss = item.fill?.kind === 'solid' ? item.fill.color : item.fill?.kind === 'none' ? 'none' : fillToCssBackground(item.fill) ?? 'none';
      path.setAttribute('fill', fillCss.startsWith('linear-') || fillCss.startsWith('radial-') ? 'none' : fillCss);
      if (item.stroke) {
        path.setAttribute('stroke', item.stroke.color);
        path.setAttribute('stroke-width', String(item.stroke.widthPx));
      }
      svg.appendChild(path);
      wrapper.appendChild(svg);
      if (item.text) {
        const label = document.createElement('span');
        label.textContent = item.text;
        label.style.position = 'absolute';
        label.style.inset = '0';
        label.style.display = 'flex';
        label.style.alignItems = 'center';
        label.style.justifyContent = 'center';
        wrapper.appendChild(label);
      }
      return wrapper;
    }
    case 'math':
      return renderOmmlToMathElement(item.parsed.node);
  }
}

function renderParagraph(
  p: DocxParagraph,
  mediaCache: MediaUrlCache,
  asyncTasks: Promise<void>[],
  options: DocxRenderOptions,
): HTMLElement {
  const el = document.createElement('p');
  el.dataset.rendererPath = p.path;
  el.style.margin = '0';
  if (p.pPr.alignment) el.style.textAlign = p.pPr.alignment;
  if (p.pPr.spaceBeforePt !== undefined) el.style.marginTop = `${p.pPr.spaceBeforePt}pt`;
  if (p.pPr.spaceAfterPt !== undefined) el.style.marginBottom = `${p.pPr.spaceAfterPt}pt`;
  if (p.pPr.lineHeight !== undefined) el.style.lineHeight = String(p.pPr.lineHeight);
  if (p.pPr.indentLeftPx !== undefined) el.style.marginLeft = `${p.pPr.indentLeftPx}px`;
  if (p.pPr.indentRightPx !== undefined) el.style.marginRight = `${p.pPr.indentRightPx}px`;
  if (p.pPr.firstLineIndentPx !== undefined) el.style.textIndent = `${p.pPr.firstLineIndentPx}px`;
  if (p.pPr.shadingColor) el.style.backgroundColor = p.pPr.shadingColor;
  if (p.pPr.borderBottom) el.style.borderBottom = p.pPr.borderBottom;
  applyRunStyle(el, p.rPr);

  for (const inline of p.inlines) {
    el.appendChild(renderInlineSync(inline, mediaCache, asyncTasks, options));
  }
  if (p.inlines.length === 0) {
    el.innerHTML = '&nbsp;';
  }
  return el;
}

function renderTable(
  tbl: DocxTable,
  mediaCache: MediaUrlCache,
  asyncTasks: Promise<void>[],
  options: DocxRenderOptions,
): HTMLElement {
  const el = document.createElement('table');
  el.dataset.rendererPath = tbl.path;
  el.style.borderCollapse = 'collapse';
  el.style.tableLayout = 'fixed';
  if (tbl.widthPx) el.style.width = `${tbl.widthPx}px`;
  else el.style.width = '100%';

  if (tbl.colWidthsPx.length > 0) {
    const colgroup = document.createElement('colgroup');
    for (const w of tbl.colWidthsPx) {
      const col = document.createElement('col');
      col.style.width = `${w}px`;
      colgroup.appendChild(col);
    }
    el.appendChild(colgroup);
  }

  const tbody = document.createElement('tbody');
  for (const row of tbl.rows) {
    const tr = document.createElement('tr');
    for (const cell of row.cells) {
      if (cell.vMergeContinue) continue;
      const td = document.createElement('td');
      td.dataset.rendererPath = cell.path;
      td.style.padding = '4px 6px';
      td.style.verticalAlign = 'top';
      if (cell.colSpan > 1) td.colSpan = cell.colSpan;
      if (cell.rowSpan > 1) td.rowSpan = cell.rowSpan;
      if (cell.widthPx) td.style.width = `${cell.widthPx}px`;
      if (cell.shadingColor) td.style.backgroundColor = cell.shadingColor;
      if (cell.borders?.top) td.style.borderTop = `${cell.borders.top.widthPx}px ${cell.borders.top.style} ${cell.borders.top.color}`;
      if (cell.borders?.right) td.style.borderRight = `${cell.borders.right.widthPx}px ${cell.borders.right.style} ${cell.borders.right.color}`;
      if (cell.borders?.bottom) td.style.borderBottom = `${cell.borders.bottom.widthPx}px ${cell.borders.bottom.style} ${cell.borders.bottom.color}`;
      if (cell.borders?.left) td.style.borderLeft = `${cell.borders.left.widthPx}px ${cell.borders.left.style} ${cell.borders.left.color}`;
      for (const blk of cell.blocks) {
        if (blk.kind === 'paragraph') {
          td.appendChild(renderParagraph(blk, mediaCache, asyncTasks, options));
        } else if (blk.kind === 'table') {
          td.appendChild(renderTable(blk, mediaCache, asyncTasks, options));
        }
      }
      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  }
  el.appendChild(tbody);
  return el;
}

function splitBlocksIntoPages(blocks: readonly DocxBlock[]): DocxBlock[][] {
  const pages: DocxBlock[][] = [[]];
  for (const blk of blocks) {
    if (blk.kind === 'pageBreak') {
      pages.push([]);
      continue;
    }
    if (blk.kind === 'paragraph' && blk.pPr.pageBreakBefore && pages[pages.length - 1].length > 0) {
      pages.push([]);
    }
    pages[pages.length - 1].push(blk);
    if (
      blk.kind === 'paragraph' &&
      blk.inlines.some((item) => item.kind === 'break' && item.breakType === 'page')
    ) {
      pages.push([]);
    }
  }
  return pages.filter((p, idx) => idx === 0 || p.length > 0);
}

export async function renderDocxDocument(
  doc: DocxDocument,
  container: HTMLElement,
  options: DocxRenderOptions = {},
): Promise<DocxRenderResult> {
  await loadConfiguredFonts(options.fontFaces);
  container.innerHTML = '';

  const mediaCache = new MediaUrlCache(doc.pkg);
  const asyncTasks: Promise<void>[] = [];
  const textEntries = buildDocxTextIndex(doc);

  const wrapper = document.createElement('div');
  wrapper.className = 'ooxml-docx-wrapper';
  wrapper.style.display = 'flex';
  wrapper.style.flexDirection = 'column';
  wrapper.style.gap = '16px';
  wrapper.style.alignItems = 'center';

  const blockPages = splitBlocksIntoPages(doc.blocks);
  const surfaces: SurfaceHandle[] = [];

  blockPages.forEach((pageBlocks, index) => {
    const pageEl = document.createElement('section');
    pageEl.className = 'ooxml-docx-page';
    pageEl.dataset.pageIndex = String(index);
    pageEl.style.position = 'relative';
    pageEl.style.boxSizing = 'border-box';
    pageEl.style.width = `${doc.section.pageSize.widthPx}px`;
    pageEl.style.minHeight = `${doc.section.pageSize.heightPx}px`;
    pageEl.style.padding = `${doc.section.margins.topPx}px ${doc.section.margins.rightPx}px ${doc.section.margins.bottomPx}px ${doc.section.margins.leftPx}px`;
    pageEl.style.background = '#ffffff';
    pageEl.style.boxShadow = '0 1px 4px rgba(0, 0, 0, 0.16)';

    if (options.renderHeaders !== false && doc.section.headerRelId) {
      const header = doc.headers.get(doc.section.headerRelId);
      if (header) {
        const hdrEl = document.createElement('header');
        hdrEl.className = 'ooxml-docx-header';
        hdrEl.style.position = 'absolute';
        hdrEl.style.top = `${doc.section.margins.headerPx}px`;
        hdrEl.style.left = `${doc.section.margins.leftPx}px`;
        hdrEl.style.right = `${doc.section.margins.rightPx}px`;
        for (const blk of header.blocks) {
          if (blk.kind === 'paragraph') hdrEl.appendChild(renderParagraph(blk, mediaCache, asyncTasks, options));
        }
        pageEl.appendChild(hdrEl);
      }
    }

    const paths: string[] = [];
    for (const blk of pageBlocks) {
      paths.push(blk.path);
      if (blk.kind === 'paragraph') {
        pageEl.appendChild(renderParagraph(blk, mediaCache, asyncTasks, options));
      } else if (blk.kind === 'table') {
        pageEl.appendChild(renderTable(blk, mediaCache, asyncTasks, options));
      }
    }

    if (options.renderFooters !== false && doc.section.footerRelId) {
      const footer = doc.footers.get(doc.section.footerRelId);
      if (footer) {
        const ftrEl = document.createElement('footer');
        ftrEl.className = 'ooxml-docx-footer';
        ftrEl.style.position = 'absolute';
        ftrEl.style.bottom = `${doc.section.margins.footerPx}px`;
        ftrEl.style.left = `${doc.section.margins.leftPx}px`;
        ftrEl.style.right = `${doc.section.margins.rightPx}px`;
        for (const blk of footer.blocks) {
          if (blk.kind === 'paragraph') ftrEl.appendChild(renderParagraph(blk, mediaCache, asyncTasks, options));
        }
        pageEl.appendChild(ftrEl);
      }
    }

    wrapper.appendChild(pageEl);
    surfaces.push({
      index,
      element: pageEl,
      widthPx: doc.section.pageSize.widthPx,
      heightPx: doc.section.pageSize.heightPx,
      paths,
    });
  });

  container.appendChild(wrapper);
  await Promise.allSettled(asyncTasks);

  const sourceMap = new DomSourceMap(wrapper);
  const overlay = new DomOverlayLayer(wrapper, surfaces);

  return {
    format: 'docx',
    document: doc,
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

export async function renderDocx(
  input: ArrayBuffer | Uint8Array | Blob,
  container: HTMLElement,
  options: DocxParseOptions & DocxRenderOptions = {},
): Promise<DocxRenderResult> {
  const doc = await parseDocx(input, options);
  return renderDocxDocument(doc, container, options);
}
