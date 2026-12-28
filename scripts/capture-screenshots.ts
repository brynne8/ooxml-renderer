import { mkdirSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { webkit } from 'playwright-core';
import { existsSync } from 'node:fs';
import { homedir } from 'node:os';
import { relative } from 'node:path';

function findWebkit() {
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

const outDir = resolve(process.cwd(), 'screenshots');
mkdirSync(outDir, { recursive: true });

const server = Bun.spawn(['bun', 'tests/browser/static-server.mjs'], {
  stdout: 'ignore',
  stderr: 'ignore',
});

await new Promise((r) => setTimeout(r, 800));

const executablePath = findWebkit();
const browser = await webkit.launch(executablePath ? { executablePath } : {});

try {
  const page = await browser.newPage({ viewport: { width: 1400, height: 1200 } });
  const errors: string[] = [];
  page.on('pageerror', (e) => errors.push(e.message));
  page.on('console', (m) => {
    if (m.type() === 'error') errors.push(m.text());
  });

  await page.goto('http://127.0.0.1:8791/tests/browser/harness.html');
  await page.waitForFunction(() => Boolean((window as unknown as { ooxmlHarness?: unknown }).ooxmlHarness));

  // Render a.docx
  const docxSummary = await page.evaluate(() =>
    (window as unknown as { ooxmlHarness: { renderDocxUrl(u: string): Promise<{ surfaceCount: number; imgCount: number; tableCount: number; mathCount: number }> } })
      .ooxmlHarness.renderDocxUrl('/tests/fixtures/a.docx'),
  );
  console.log('a.docx summary:', docxSummary);

  const docxPages = await page.locator('.ooxml-docx-page').all();
  for (let i = 0; i < Math.min(docxPages.length, 6); i++) {
    const file = join(outDir, `a-page-${i + 1}.png`);
    await docxPages[i].screenshot({ path: file });
    console.log('saved', file);
  }

  // Render sample PPTX
  await page.goto('http://127.0.0.1:8791/tests/browser/harness.html');
  await page.waitForFunction(() => Boolean((window as unknown as { ooxmlHarness?: unknown }).ooxmlHarness));
  const pptxSummary = await page.evaluate(() =>
    (window as unknown as { ooxmlHarness: { renderSamplePptx(): Promise<Record<string, unknown>> } })
      .ooxmlHarness.renderSamplePptx(),
  );
  console.log('pptx summary:', pptxSummary);

  const slides = await page.locator('.ooxml-pptx-slide').all();
  for (let i = 0; i < slides.length; i++) {
    const file = join(outDir, `pptx-slide-${i + 1}.png`);
    await slides[i].screenshot({ path: file });
    console.log('saved', file);
  }

  if (errors.length) console.log('ERRORS:', errors);
} finally {
  await browser.close();
  server.kill();
  process.exit(0);
}
