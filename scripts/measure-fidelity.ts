import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { join, relative, resolve } from 'node:path';
import pixelmatch from 'pixelmatch';
import { PNG } from 'pngjs';
import { webkit } from 'playwright-core';

function findWebkit(): string | undefined {
  try {
    const expected = webkit.executablePath();
    if (existsSync(expected)) return expected;
    if (process.platform === 'darwin') {
      const caches = join(homedir(), 'Library', 'Caches');
      const suffix = relative(join(caches, 'ms-playwright'), expected);
      if (suffix.startsWith('webkit-')) {
        const alt = join(caches, 'pi-browsers', suffix);
        if (existsSync(alt)) return alt;
      }
    }
  } catch {}
  return undefined;
}

function resizeNearest(src: PNG, targetW: number, targetH: number): PNG {
  const out = new PNG({ width: targetW, height: targetH });
  for (let y = 0; y < targetH; y++) {
    const sy = Math.min(src.height - 1, Math.floor((y * src.height) / targetH));
    for (let x = 0; x < targetW; x++) {
      const sx = Math.min(src.width - 1, Math.floor((x * src.width) / targetW));
      const si = (sy * src.width + sx) * 4;
      const di = (y * targetW + x) * 4;
      out.data[di] = src.data[si];
      out.data[di + 1] = src.data[si + 1];
      out.data[di + 2] = src.data[si + 2];
      out.data[di + 3] = src.data[si + 3];
    }
  }
  return out;
}

function scorePngPair(refPath: string, renderedPath: string, diffOutPath?: string): number {
  const refPng = PNG.sync.read(readFileSync(refPath));
  const rawRendered = PNG.sync.read(readFileSync(renderedPath));
  const rendered =
    rawRendered.width === refPng.width && rawRendered.height === refPng.height
      ? rawRendered
      : resizeNearest(rawRendered, refPng.width, refPng.height);

  const diff = new PNG({ width: refPng.width, height: refPng.height });
  const mismatched = pixelmatch(refPng.data, rendered.data, diff.data, refPng.width, refPng.height, {
    threshold: 0.15,
  });
  if (diffOutPath) {
    writeFileSync(diffOutPath, PNG.sync.write(diff));
  }
  return 1 - mismatched / (refPng.width * refPng.height);
}

const outDir = resolve(process.cwd(), 'docs/fidelity');
mkdirSync(outDir, { recursive: true });

const server = Bun.spawn(['bun', 'tests/browser/static-server.mjs'], {
  stdout: 'ignore',
  stderr: 'ignore',
});

await new Promise((r) => setTimeout(r, 800));

const executablePath = findWebkit();
const browser = await webkit.launch(executablePath ? { executablePath } : {});

try {
  const context = await browser.newContext({ viewport: { width: 1600, height: 1200 } });
  const page = await context.newPage();

  // 1) Score real a.docx (5 pages) against Microsoft Word reference PNGs
  await page.goto('http://127.0.0.1:8791/tests/browser/harness.html');
  await page.waitForFunction(() => Boolean((window as unknown as { ooxmlHarness?: unknown }).ooxmlHarness));
  await page.evaluate(() =>
    (window as unknown as { ooxmlHarness: { renderDocxUrl(u: string): Promise<unknown> } })
      .ooxmlHarness.renderDocxUrl('/tests/fixtures/a.docx'),
  );
  await page.waitForTimeout(250);

  const docxPages = await page.locator('.ooxml-docx-page').all();
  const docxScores: { page: number; score: number }[] = [];
  for (let i = 0; i < 5; i++) {
    const refPath = resolve(process.cwd(), `tests/fixtures/real-docx/a-page-${i + 1}.png`);
    const renPath = join(outDir, `docx-a-page-${i + 1}-rendered.png`);
    const diffPath = join(outDir, `docx-a-page-${i + 1}-diff.png`);
    if (i >= docxPages.length) {
      docxScores.push({ page: i + 1, score: 0 });
      continue;
    }
    await docxPages[i].screenshot({ path: renPath });
    const score = scorePngPair(refPath, renPath, diffPath);
    docxScores.push({ page: i + 1, score });
  }
  const docxAvg = docxScores.reduce((acc, s) => acc + s.score, 0) / docxScores.length;

  // 2) Score real complex.pptx (Slide 1) against native PowerPoint reference PNG
  await page.goto('http://127.0.0.1:8791/tests/browser/harness.html');
  await page.waitForFunction(() => Boolean((window as unknown as { ooxmlHarness?: unknown }).ooxmlHarness));
  const pptxInfo = await page.evaluate(() =>
    (window as unknown as { ooxmlHarness: { renderPptxUrl(u: string): Promise<Record<string, unknown>> } })
      .ooxmlHarness.renderPptxUrl('/tests/fixtures/real-pptx/complex.pptx'),
  );
  await page.waitForTimeout(300);

  const slides = await page.locator('.ooxml-pptx-slide').all();
  const pptxRenPath = join(outDir, 'pptx-complex-slide-1-rendered.png');
  const pptxDiffPath = join(outDir, 'pptx-complex-slide-1-diff.png');
  const pptxRefPath = resolve(process.cwd(), 'tests/fixtures/real-pptx/complex-ref-slide-1.png');
  await slides[0].screenshot({ path: pptxRenPath });
  const pptxScore = scorePngPair(pptxRefPath, pptxRenPath, pptxDiffPath);

  console.log('\n=== Fidelity Report (pixelmatch threshold=0.15, WebKit) ===');
  console.log(`DOCX a.docx pages: ${docxPages.length} / 5`);
  for (const s of docxScores) {
    console.log(`  page ${s.page}: ${(s.score * 100).toFixed(2)}%`);
  }
  console.log(`DOCX a.docx average: ${(docxAvg * 100).toFixed(2)}%`);
  console.log(`PPTX complex.pptx info:`, pptxInfo);
  console.log(`PPTX complex.pptx slide 1: ${(pptxScore * 100).toFixed(2)}%`);

  writeFileSync(
    join(outDir, 'report.json'),
    JSON.stringify(
      {
        engine: 'Playwright WebKit',
        threshold: 0.15,
        docx: {
          fixture: 'a.docx',
          renderedPages: docxPages.length,
          referencePages: 5,
          pages: docxScores.map((s) => ({ page: s.page, scorePct: Number((s.score * 100).toFixed(2)) })),
          averagePct: Number((docxAvg * 100).toFixed(2)),
        },
        pptx: {
          fixture: 'complex.pptx',
          slide: 1,
          scorePct: Number((pptxScore * 100).toFixed(2)),
          info: pptxInfo,
        },
      },
      null,
      2,
    ),
  );

  const failingPages = docxScores.filter((s) => s.score < 0.9);
  if (failingPages.length > 0 || pptxScore < 0.9) {
    throw new Error(
      `Fidelity gate failed (<90%): docx=${JSON.stringify(failingPages)}, pptx=${(pptxScore * 100).toFixed(2)}%`,
    );
  }
} finally {
  await browser.close();
  server.kill();
  process.exit(0);
}
