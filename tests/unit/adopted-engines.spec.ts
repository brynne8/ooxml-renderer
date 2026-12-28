import { describe, expect, it } from 'bun:test';
import {
  evaluateOoxmlGuideFormula,
  getOoxmlPresetShapePaths,
  getOoxmlPresetTextRectangle,
  ooxmlPresetRuntimeMultiPathShapeNames,
  ooxmlPresetRuntimeShapeNames,
  renderDrawingShapeSvg,
} from '@ooxml-renderer/drawingml';
import {
  computeAutoParagraphMarginsPt,
  computeDocGridLineHeightPx,
  decideBreakAction,
  keepWithNextRunStart,
  needsParityBlankPage,
  requiredFirstPageParity,
} from '@ooxml-renderer/docx';

describe('adopted ECMA-376 compiled geometry runtime', () => {
  it('loads all 28 flowcharts plus donut with multi-path metadata', () => {
    expect(ooxmlPresetRuntimeShapeNames.length).toBe(29);
    expect(ooxmlPresetRuntimeShapeNames).toContain('donut');
    expect(ooxmlPresetRuntimeShapeNames).toContain('flowChartDecision');
    expect(ooxmlPresetRuntimeMultiPathShapeNames.length).toBeGreaterThanOrEqual(8);
  });

  it('evaluates guide formulas and adjustable donut geometry accurately', () => {
    expect(evaluateOoxmlGuideFormula('*/', [10, 3, 2])).toBe(15);
    expect(evaluateOoxmlGuideFormula('pin', [10, 5, 20])).toBe(10);
    expect(evaluateOoxmlGuideFormula('pin', [10, 25, 20])).toBe(20);
    expect(evaluateOoxmlGuideFormula('mod', [3, 4, 0])).toBe(5);

    const dDefault = getOoxmlPresetShapePaths('donut', 200, 200);
    const dThin = getOoxmlPresetShapePaths('donut', 200, 200, new Map([['adj', 10000]]));
    expect(dDefault).not.toBeNull();
    expect(dThin).not.toBeNull();
    expect(dDefault![0].d).not.toBe(dThin![0].d);

    const textRect = getOoxmlPresetTextRectangle('flowChartDecision', 200, 100);
    expect(textRect).not.toBeNull();
    expect(textRect!.w).toBeGreaterThan(0);
    expect(textRect!.h).toBeGreaterThan(0);

    const svg = renderDrawingShapeSvg({
      id: 'fc-multi',
      preset: 'flowChartPredefinedProcess',
      widthPx: 160,
      heightPx: 80,
      fill: { kind: 'solid', color: '#dbeafe' },
      stroke: { widthPx: 1.5, color: '#1d4ed8' },
    });
    expect(svg.querySelectorAll('path').length).toBe(3);
  });
});

describe('adopted docx docGrid & pagination policy kernels', () => {
  it('distinguishes lines vs linesAndChars grids for fractional Latin line spacing', () => {
    const naturalPx = 14 * (4 / 3); // 18.67px
    const latinLines = computeDocGridLineHeightPx({
      docGrid: { type: 'lines', linePitchTwip: 312 }, // 15.6pt = 20.8px
      snapToGrid: true,
      lineRule: 'auto',
      multiple: 1.5,
      hasOwnLineRule: true,
      naturalLineHeightPx: naturalPx,
      text: 'Hello World',
    });
    expect(latinLines).toBeNull();

    const latinLinesAndChars = computeDocGridLineHeightPx({
      docGrid: { type: 'linesAndChars', linePitchTwip: 312 },
      snapToGrid: true,
      lineRule: 'auto',
      multiple: 1.5,
      hasOwnLineRule: true,
      naturalLineHeightPx: naturalPx,
      text: 'Hello World',
    });
    expect(latinLinesAndChars).toBeCloseTo(20.8 * 1.5, 4);

    const cjkLines = computeDocGridLineHeightPx({
      docGrid: { type: 'lines', linePitchTwip: 312 },
      snapToGrid: true,
      lineRule: 'auto',
      multiple: 1.5,
      hasOwnLineRule: true,
      naturalLineHeightPx: 18,
      text: '中文段落',
    });
    expect(cjkLines).toBeCloseTo(20.8 * 1.5, 4);

    expect(
      computeAutoParagraphMarginsPt({ beforeAutospacing: true, afterAutospacing: true, fontSizePt: 12 }),
    ).toEqual({ marginTopPt: 12, marginBottomPt: 12 });
  });

  it('decides break actions, keepWithNext groups, and section parity blanks', () => {
    // First element breaks after itself so pagination always advances.
    expect(
      decideBreakAction({ overflow: 'full', block: {}, isFirstPageElement: true }),
    ).toMatchObject({ action: 'break-after-current', undraw: false });

    // Exception: paragraph split mid-text breaks normally to preserve remainder.
    expect(
      decideBreakAction({
        overflow: 'partial',
        block: { hasCharacterBreak: true },
        isFirstPageElement: true,
      }),
    ).toMatchObject({ action: 'break', markPosition: true });

    // Table with only header (no split prefix) must undraw and move whole.
    expect(
      decideBreakAction({
        overflow: 'partial',
        block: { isTable: true, tableHasBreak: true, tableHasSplitPrefix: false },
        isFirstPageElement: false,
      }),
    ).toMatchObject({ action: 'break', undraw: true });

    // Consecutive keepWithNext headings move together.
    expect(
      keepWithNextRunStart(
        [{}, { keepWithNext: true }, { keepWithNext: true }, {}],
        3,
      ),
    ).toBe(1);

    // Odd/even section start parity.
    expect(requiredFirstPageParity({ sectionType: 'oddPage' })).toBe('odd');
    expect(
      requiredFirstPageParity({ evenAndOddHeaders: true, pageNumberStart: 1 }),
    ).toBe('odd');
    expect(needsParityBlankPage(2, 'odd')).toBe(true);
    expect(needsParityBlankPage(3, 'odd')).toBe(false);
  });
});
