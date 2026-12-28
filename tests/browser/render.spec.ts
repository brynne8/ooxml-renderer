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
  expect(Number(res.surfaceCount)).toBeGreaterThanOrEqual(1);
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
  expect(Number(res.svgPathCount)).toBeGreaterThanOrEqual(4);
  expect(res.mathCount).toBe(1);
  expect(Number(res.searchHits)).toBeGreaterThan(0);
  expect(res.overlayConnected).toBe(true);
  expect(res.hiddenAbsent).toBe(true);
});
