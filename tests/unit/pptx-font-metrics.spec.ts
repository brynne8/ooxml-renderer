import { describe, expect, it } from 'bun:test';
import { DEFAULT_PPTX_LINE_HEIGHT_EM, pptxBaselineShiftEm } from '@ooxml-renderer/pptx';

describe('pptx font metrics', () => {
  it('uses measured PowerPoint line height and LiSu baseline correction', () => {
    expect(DEFAULT_PPTX_LINE_HEIGHT_EM).toBe(1.2);
    expect(pptxBaselineShiftEm('隶书')).toBeCloseTo(0.03, 3);
    expect(pptxBaselineShiftEm('LiSu')).toBeCloseTo(0.03, 3);
    expect(pptxBaselineShiftEm('等线')).toBe(0);
    expect(pptxBaselineShiftEm(undefined)).toBe(0);
  });
});
