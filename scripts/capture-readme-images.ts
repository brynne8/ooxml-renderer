import { existsSync, mkdirSync } from 'node:fs';
import { homedir } from 'node:os';
import { join, relative, resolve } from 'node:path';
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

const outDir = resolve(process.cwd(), 'docs/images');
mkdirSync(outDir, { recursive: true });

const server = Bun.spawn(['bun', 'tests/browser/static-server.mjs'], {
  stdout: 'ignore',
  stderr: 'ignore',
});

await new Promise((r) => setTimeout(r, 800));

const executablePath = findWebkit();
const browser = await webkit.launch(executablePath ? { executablePath } : {});

try {
  const context = await browser.newContext({
    viewport: { width: 1400, height: 1200 },
    deviceScaleFactor: 2,
  });
  const page = await context.newPage();

  // Capture real a.docx pages 1, 2, 5
  await page.goto('http://127.0.0.1:8791/tests/browser/harness.html');
  await page.waitForFunction(() => Boolean((window as unknown as { ooxmlHarness?: unknown }).ooxmlHarness));
  await page.evaluate(() =>
    (window as unknown as { ooxmlHarness: { renderDocxUrl(u: string): Promise<unknown> } })
      .ooxmlHarness.renderDocxUrl('/tests/fixtures/a.docx'),
  );
  await page.waitForTimeout(200);

  const docxPages = await page.locator('.ooxml-docx-page').all();
  for (const idx of [0, 1, 4]) {
    if (!docxPages[idx]) continue;
    const out = join(outDir, `docx-page-${idx + 1}.png`);
    await docxPages[idx].screenshot({ path: out });
    console.log('saved', out);
  }

  // Capture PPTX slides cleanly (hide harness overlay badge so screenshot reflects slide output)
  await page.goto('http://127.0.0.1:8791/tests/browser/harness.html');
  await page.waitForFunction(() => Boolean((window as unknown as { ooxmlHarness?: unknown }).ooxmlHarness));
  await page.evaluate(async () => {
    await (window as unknown as { ooxmlHarness: { renderSamplePptx(): Promise<unknown> } })
      .ooxmlHarness.renderSamplePptx();
    document.querySelectorAll<HTMLElement>('.ooxml-overlay-layer').forEach((el) => {
      el.style.display = 'none';
      el.innerHTML = '';
    });
  });
  await page.waitForTimeout(200);

  const slides = await page.locator('.ooxml-pptx-slide').all();
  for (let i = 0; i < slides.length; i++) {
    const out = join(outDir, `pptx-slide-${i + 1}.png`);
    await slides[i].screenshot({ path: out });
    console.log('saved', out);
  }
} finally {
  await browser.close();
  server.kill();
  process.exit(0);
}
