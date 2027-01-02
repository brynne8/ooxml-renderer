import { describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { parseDocx, renderDocx } from '@ooxml-renderer/docx';
import { parsePptx, renderPptx } from '@ooxml-renderer/pptx';
import { buildSamplePptx } from '../helpers/build-pptx';

const fixturesDir = join(process.cwd(), 'tests/fixtures');

describe('@ooxml-renderer/docx', () => {
  it('parses and renders real Word fixtures via the shared viewer-kit contract', async () => {
    const bytes = readFileSync(join(fixturesDir, 'a.docx'));
    const container = document.createElement('div');
    document.body.appendChild(container);

    const result = await renderDocx(bytes, container);
    expect(result.format).toBe('docx');
    expect(result.surfaces.length).toBeGreaterThanOrEqual(1);
    expect(result.sourceMap.elementsFor(result.surfaces[0].paths[0]).length).toBeGreaterThan(0);

    const anchor = result.sourceMap.elementsFor(result.surfaces[0].paths[0])[0];
    expect(result.sourceMap.pathFor(anchor)).toBe(result.surfaces[0].paths[0]);

    const badge = document.createElement('span');
    badge.textContent = 'Note';
    const handle = result.overlay.attach(anchor, badge);
    expect(handle.element.isConnected).toBe(true);

    result.dispose();
    expect(handle.element.isConnected).toBe(false);
    container.remove();
  });

  it('renders tables and native MathML equations from real DOCX fixtures', async () => {
    const tableBytes = readFileSync(join(fixturesDir, 'table.docx'));
    const tableContainer = document.createElement('div');
    const tableResult = await renderDocx(tableBytes, tableContainer);
    expect(tableContainer.querySelectorAll('table').length).toBeGreaterThan(0);
    tableResult.dispose();

    const eqBytes = readFileSync(join(fixturesDir, 'equation.docx'));
    const eqContainer = document.createElement('div');
    const eqResult = await renderDocx(eqBytes, eqContainer);
    expect(eqContainer.querySelectorAll('math').length).toBeGreaterThan(0);
    eqResult.dispose();
  });

  it('supports model-layer text search on parsed DOCX documents', async () => {
    const bytes = readFileSync(join(fixturesDir, 'text.docx'));
    const doc = await parseDocx(bytes);
    const container = document.createElement('div');
    const result = await renderDocx(bytes, container);
    const anyText = doc.blocks.find((b) => b.kind === 'paragraph' && b.inlines.some((i) => i.kind === 'text' && i.text.trim().length > 3));
    expect(anyText).toBeDefined();
    if (anyText && anyText.kind === 'paragraph') {
      const sample = anyText.inlines.find((i) => i.kind === 'text' && i.text.trim().length > 3);
      if (sample && sample.kind === 'text') {
        const token = sample.text.trim().slice(0, 4);
        expect(result.searchText(token).length).toBeGreaterThan(0);
      }
    }
    result.dispose();
  });

  it('preserves leading and repeated spaces in paragraph text runs', async () => {
    const bytes = readFileSync(join(fixturesDir, 'text.docx'));
    const container = document.createElement('div');
    const result = await renderDocx(bytes, container);
    const spans = Array.from(container.querySelectorAll('.ooxml-docx-page span')) as HTMLElement[];
    const spaced = spans.filter((s) => /^ +| {2,}/.test(s.textContent ?? ''));
    expect(spaced.length).toBeGreaterThan(0);
    for (const span of spaced) expect(span.style.whiteSpace).toBe('pre-wrap');
    expect(spans.some((s) => s.textContent === '     ')).toBe(true);
    expect(spans.some((s) => (s.textContent ?? '').includes('text          text'))).toBe(true);
    result.dispose();
    container.remove();
  });

  it('recognizes leading lastRenderedPageBreak hints in paragraphs', async () => {
    const doc = await parseDocx(readFileSync(join(fixturesDir, 'a.docx')));
    let hints = 0;
    const visit = (blocks: typeof doc.blocks): void => {
      for (const blk of blocks) {
        if (blk.kind === 'paragraph') {
          if (blk.pPr.lastRenderedPageBreakBefore) hints += 1;
        } else if (blk.kind === 'table') {
          for (const row of blk.rows) {
            for (const cell of row.cells) visit(cell.blocks);
          }
        }
      }
    };
    visit(doc.blocks);
    expect(hints).toBe(4);
  });
});

describe('@ooxml-renderer/pptx', () => {
  it('supports lazySlides, master/layout/slide composition, hidden omission, and shared viewer-kit contract', async () => {
    const pptxBytes = await buildSamplePptx({ includeExternalImage: true });
    const pres = await parsePptx(pptxBytes, { lazySlides: true });
    expect(pres.slides.length).toBe(2);
    expect(pres.slides[0].nodesLazy).toBe(true);
    expect(pres.slides[1].nodesLazy).toBe(true);

    const container = document.createElement('div');
    document.body.appendChild(container);
    const result = await renderPptx(pptxBytes, container, { externalMedia: 'block' });

    expect(result.format).toBe('pptx');
    expect(result.surfaces.length).toBe(2);
    expect(container.querySelectorAll('math').length).toBe(1);
    expect(container.textContent).not.toContain('SECRET_HIDDEN_SHAPE');
    // Master & layout layers painted on slide 1
    expect(container.textContent).toContain('OOXML Universal Layout');
    // External image blocked by policy
    const imgs = Array.from(container.querySelectorAll('img'));
    expect(imgs.some((img) => img.src.includes('example.com'))).toBe(false);
    // Search returns slide coordinates
    const hits = result.searchText('Universal OOXML');
    expect(hits.length).toBeGreaterThan(0);
    expect(hits[0].bounds?.width).toBeGreaterThan(0);

    // SourceMap & Overlay work identically to DOCX
    const firstEl = result.sourceMap.elementsFor(hits[0].path)[0];
    expect(firstEl).toBeDefined();
    const note = document.createElement('div');
    note.textContent = 'Slide annotation';
    const overlayHandle = result.overlay.attach(firstEl, note, { placement: 'over' });
    expect(overlayHandle.element.isConnected).toBe(true);

    result.dispose();
    expect(overlayHandle.element.isConnected).toBe(false);
    container.remove();
  });

  it('maps group child coordinates without scaling absolute text sizes', async () => {
    const bytes = readFileSync(join(fixturesDir, 'real-pptx/sunzi-review.pptx'));
    const container = document.createElement('div');
    const result = await renderPptx(bytes, container, { externalMedia: 'block' });
    const slide = container.querySelector('.ooxml-pptx-slide[data-slide-index="6"]') as HTMLElement;
    expect(slide).toBeTruthy();
    const group = slide.querySelector('.ooxml-pptx-group') as HTMLElement;
    expect(group).toBeTruthy();
    const children = Array.from(group.children) as HTMLElement[];
    expect(children.some((el) => el.style.transform.includes('scale('))).toBe(false);
    const firstShape = children.find((el) => el.classList.contains('ooxml-pptx-shape'))!;
    expect(parseFloat(firstShape.style.width)).toBeGreaterThan(300);
    const span = firstShape.querySelector('.ooxml-pptx-text span') as HTMLElement;
    expect(span.style.fontSize).toBe('28pt');
    result.dispose();
    container.remove();
  });

  it('respects showMasterSp=0 and falls back on unrecognized a14:m OMML', async () => {
    const pptxBytes = await buildSamplePptx({ hideMasterShapes: true, includeUnknownMath: true });
    const container = document.createElement('div');
    const result = await renderPptx(pptxBytes, container);
    const slide1 = container.querySelector('[data-slide-index="0"]')!;
    expect(slide1.textContent).not.toContain('OOXML Universal Layout');
    expect(slide1.querySelectorAll('math').length).toBe(0);
    expect(slide1.textContent).toContain('Fallback Formula');
    result.dispose();
  });
});
