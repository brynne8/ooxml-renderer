import { expect, test } from '@playwright/test';

test('renders real a.docx in WebKit via universal viewer-kit contract', async ({ page }) => {
  const errors: string[] = [];
  page.on('pageerror', (err) => errors.push(err.message));

  await page.goto('/tests/browser/harness.html');
  await page.waitForFunction(() => Boolean((window as unknown as { ooxmlHarness?: unknown }).ooxmlHarness));

  const res = await page.evaluate(() =>
    (window as unknown as { ooxmlHarness: { renderDocxUrl(url: string): Promise<Record<string, unknown>> } }).ooxmlHarness.renderDocxUrl('/tests/fixtures/a.docx'),
  );

  expect(errors).toEqual([]);
  expect(res.format).toBe('docx');
  // Real WebKit DOM measurement naturally paginates a.docx into 5 pages matching Microsoft Word.
  expect(Number(res.surfaceCount)).toBe(5);
  expect(Number(res.tableCount)).toBe(1);
  expect(Number(res.mathCount)).toBe(4);
  expect(Number(res.imgCount)).toBe(3);
  expect(Number(res.footnoteCount)).toBe(1);
  expect(res.hasSourceMap).toBe(true);
});

test('renders real equation.docx and table.docx in WebKit', async ({ page }) => {
  const errors: string[] = [];
  page.on('pageerror', (err) => errors.push(err.message));

  await page.goto('/tests/browser/harness.html');
  const eq = await page.evaluate(() =>
    (window as unknown as { ooxmlHarness: { renderDocxUrl(url: string): Promise<Record<string, unknown>> } }).ooxmlHarness.renderDocxUrl('/tests/fixtures/equation.docx'),
  );
  expect(Number(eq.mathCount)).toBeGreaterThan(0);

  const tbl = await page.evaluate(() =>
    (window as unknown as { ooxmlHarness: { renderDocxUrl(url: string): Promise<Record<string, unknown>> } }).ooxmlHarness.renderDocxUrl('/tests/fixtures/table.docx'),
  );
  expect(Number(tbl.tableCount)).toBeGreaterThan(0);
  expect(errors).toEqual([]);
});

test('renders rich PPTX with DrawingML SVG, OMML MathML, SourceMap, and Overlay in WebKit', async ({
  page,
}) => {
  const errors: string[] = [];
  page.on('pageerror', (err) => errors.push(err.message));

  await page.goto('/tests/browser/harness.html');
  const res = await page.evaluate(() =>
    (window as unknown as { ooxmlHarness: { renderSamplePptx(): Promise<Record<string, unknown>> } }).ooxmlHarness.renderSamplePptx(),
  );

  expect(errors).toEqual([]);
  expect(res.format).toBe('pptx');
  expect(res.surfaceCount).toBe(2);
  expect(Number(res.svgPathCount)).toBeGreaterThanOrEqual(6);
  expect(Number(res.markerCount)).toBe(2);
  expect(res.mathCount).toBe(1);
  expect(res.hasRomanAutoNum).toBe(true);
  expect(Number(res.searchHits)).toBeGreaterThan(0);
  expect(res.overlayConnected).toBe(true);
  expect(res.hiddenAbsent).toBe(true);
});

test('renders real numbering.docx, section-break.docx, and footnote.docx in WebKit', async ({
  page,
}) => {
  const errors: string[] = [];
  page.on('pageerror', (err) => errors.push(err.message));

  await page.goto('/tests/browser/harness.html');
  const num = await page.evaluate(() =>
    (window as unknown as { ooxmlHarness: { renderDocxUrl(url: string): Promise<Record<string, unknown>> } }).ooxmlHarness.renderDocxUrl('/tests/fixtures/numbering.docx'),
  );
  expect(Number(num.markerCount)).toBeGreaterThan(0);

  const sec = await page.evaluate(() =>
    (window as unknown as { ooxmlHarness: { renderDocxUrl(url: string): Promise<Record<string, unknown>> } }).ooxmlHarness.renderDocxUrl('/tests/fixtures/section-break.docx'),
  );
  expect(Number(sec.surfaceCount)).toBeGreaterThanOrEqual(2);

  const fn = await page.evaluate(() =>
    (window as unknown as { ooxmlHarness: { renderDocxUrl(url: string): Promise<Record<string, unknown>> } }).ooxmlHarness.renderDocxUrl('/tests/fixtures/footnote.docx'),
  );
  expect(Number(fn.footnoteCount)).toBeGreaterThan(0);
  expect(errors).toEqual([]);
});

test('renders real PowerPoint complex.pptx (OpenTelemetry) in WebKit', async ({ page }) => {
  const errors: string[] = [];
  page.on('pageerror', (err) => errors.push(err.message));

  await page.goto('/tests/browser/harness.html');
  const res = await page.evaluate(() =>
    (window as unknown as { ooxmlHarness: { renderPptxUrl(url: string): Promise<Record<string, unknown>> } }).ooxmlHarness.renderPptxUrl('/tests/fixtures/real-pptx/complex.pptx'),
  );
  expect(res.format).toBe('pptx');
  expect(Number(res.surfaceCount)).toBe(2);
  expect(Number(res.svgPathCount)).toBeGreaterThanOrEqual(80);
  expect(Number(res.imgCount)).toBe(2);

  const text = await page.locator('.ooxml-pptx-slide').first().textContent();
  expect(text).toContain('OpenTelemetry');
  expect(text).toContain('Otel Collector');
  expect(errors).toEqual([]);
});
