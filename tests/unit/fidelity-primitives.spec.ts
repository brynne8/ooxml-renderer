import { describe, expect, it } from 'bun:test';
import { parseXmlRoot } from '@ooxml-renderer/core';
import {
  boxToAffineMatrix,
  composeTransforms,
  cssFontFamilyStack,
  invertTransform,
  resolveDrawingColor,
  scriptFromLanguage,
  shapeArc,
} from '@ooxml-renderer/drawingml';
import {
  computeWordLineHeightPx,
  eastAsiaCellEmPerEm,
  gdiLineHeightPx,
  wordCellEmPerEm,
} from '@ooxml-renderer/docx';

describe('adopted high-precision primitives', () => {
  it('applies tint and shade in linear RGB space (IEC 61966-2-1), matching PowerPoint', () => {
    const tinted = resolveDrawingColor(
      parseXmlRoot(
        `<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <a:srgbClr val="4472C4"><a:tint val="50000"/></a:srgbClr>
        </a:solidFill>`,
      ),
    );
    // In sRGB linear blending r would be 162; in linear RGB (PowerPoint) r is brighter (~190).
    expect(tinted).not.toBeNull();
    expect(tinted!.r).toBeGreaterThan(180);
    expect(tinted!.r).toBeLessThan(200);
    expect(tinted!.g).toBeGreaterThan(195);
    expect(tinted!.b).toBeGreaterThan(220);

    const shaded = resolveDrawingColor(
      parseXmlRoot(
        `<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <a:srgbClr val="4472C4"><a:shade val="50000"/></a:srgbClr>
        </a:solidFill>`,
      ),
    );
    expect(shaded).not.toBeNull();
    expect(shaded!.r).toBeLessThan(60);
    expect(shaded!.b).toBeLessThan(160);
  });

  it('expands metric-compatible Latin and CJK/Hangul font stacks', () => {
    const calibri = cssFontFamilyStack('Calibri');
    expect(calibri).toContain('"Carlito"');
    expect(calibri).toContain('"Aptos"');

    const yahei = cssFontFamilyStack('微软雅黑');
    expect(yahei).toContain('"Microsoft YaHei"');
    expect(yahei).toContain('"PingFang SC"');
    expect(yahei.indexOf('"Malgun Gothic"')).toBeLessThan(yahei.indexOf('"Arial Unicode MS"'));

    expect(scriptFromLanguage('zh-TW')).toBe('Hant');
    expect(scriptFromLanguage('ja-JP')).toBe('Jpan');
    expect(scriptFromLanguage('ko-KR')).toBe('Hang');
  });

  it('composes and inverts 2D affine transforms accurately', () => {
    const m = boxToAffineMatrix({
      x: 40,
      y: 25,
      width: 120,
      height: 60,
      rotationDeg: 30,
      flipH: true,
      flipV: false,
    });
    const inv = invertTransform(m);
    const id = composeTransforms(m, inv);
    expect(id[0]).toBeCloseTo(1, 6);
    expect(id[1]).toBeCloseTo(0, 6);
    expect(id[2]).toBeCloseTo(0, 6);
    expect(id[3]).toBeCloseTo(1, 6);
    expect(id[4]).toBeCloseTo(0, 6);
    expect(id[5]).toBeCloseTo(0, 6);
  });

  it('emits clockwise OOXML SVG arcs with correct large-arc flag', () => {
    const quarter = shapeArc(50, 50, 50, 50, 0, 90, false);
    expect(quarter).toContain('A50,50 0 0,1');

    const threeQuarter = shapeArc(50, 50, 50, 50, 0, 270, true);
    expect(threeQuarter).toContain('A50,50 0 1,1');
    expect(threeQuarter.endsWith(' Z')).toBe(true);
  });

  it('uses empirically calibrated Word cell heights and GDI per-component rounding', () => {
    expect(wordCellEmPerEm('黑体')).toBe(1.293);
    expect(wordCellEmPerEm('"微软雅黑", sans-serif', 'normal')).toBe(1.32);
    expect(wordCellEmPerEm('"微软雅黑", sans-serif', 'bold')).toBe(1.6);
    // Generic fallback 宋体 in a Japanese font stack must not override メイリオ height.
    expect(wordCellEmPerEm('メイリオ, 宋体')).toBeCloseTo(22 / 14, 6);
    // Explicit w:rFonts/eastAsia query still sees 宋体.
    expect(eastAsiaCellEmPerEm('宋体')).toBe(1.295);

    // GDI rounds ascent & descent separately upward before summing:
    // ceil(14.84) + ceil(6.16) = 15 + 7 = 22 (not round(21.0) = 21).
    expect(gdiLineHeightPx({ ascent: 14.84 / 14, descent: 6.16 / 14 }, 14)).toBe(22);

    const yaheiBoldLine = computeWordLineHeightPx({
      fontFamily: '"微软雅黑"',
      fontSizePx: 16 * (4 / 3),
      fontWeight: 'bold',
      text: '标题',
    });
    expect(yaheiBoldLine).toBeCloseTo(1.6 * 16 * (4 / 3), 4);
  });
});
