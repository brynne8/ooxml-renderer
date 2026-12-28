import { describe, expect, it } from 'bun:test';
import JSZip from 'jszip';
import {
  expandMceChildren,
  isAllowedExternalMediaUrl,
  normalizePackagePath,
  parseOoxmlBool,
  parseXmlRoot,
  resolveRelationshipTarget,
  SafeZipPackage,
  sanitizeLinkHref,
  ZipLimitError,
} from '@ooxml-renderer/core';
import {
  customGeometryToSvgPaths,
  parseDrawingFill,
  parseDrawingTheme,
  presetGeometryToSvgPath,
  resolveDrawingColorCss,
  resolveThemeFontToken,
} from '@ooxml-renderer/drawingml';
import { parseOmml, renderOmmlToMathElement } from '@ooxml-renderer/omml';

describe('@ooxml-renderer/core', () => {
  it('parses OOXML booleans across xsd and ST_OnOff formats', () => {
    expect(parseOoxmlBool('1')).toBe(true);
    expect(parseOoxmlBool('true')).toBe(true);
    expect(parseOoxmlBool('t')).toBe(true);
    expect(parseOoxmlBool('on')).toBe(true);
    expect(parseOoxmlBool('0', true)).toBe(false);
    expect(parseOoxmlBool('off', true)).toBe(false);
    expect(parseOoxmlBool(undefined, true)).toBe(true);
  });

  it('normalizes package paths and blocks root escapes', () => {
    expect(normalizePackagePath('/word//document.xml')).toBe('word/document.xml');
    expect(resolveRelationshipTarget('ppt/slides/slide1.xml', '../media/image1.png')).toBe(
      'ppt/media/image1.png',
    );
    expect(() => resolveRelationshipTarget('a.xml', '../evil.xml')).toThrow();
  });

  it('filters unsafe link and external media URLs', () => {
    expect(sanitizeLinkHref('https://example.com')).toBe('https://example.com');
    expect(sanitizeLinkHref('#section-1')).toBe('#section-1');
    expect(sanitizeLinkHref('javascript:alert(1)')).toBeNull();
    expect(isAllowedExternalMediaUrl('https://example.com/a.png', 'allow')).toBe(true);
    expect(isAllowedExternalMediaUrl('https://example.com/a.png', 'block')).toBe(false);
    expect(isAllowedExternalMediaUrl('data:image/png;base64,xx', 'allow')).toBe(false);
  });

  it('supports null-safe XML chaining and MCE branch selection', () => {
    const root = parseXmlRoot(`
      <root xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
            xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">
        <mc:AlternateContent>
          <mc:Choice Requires="a14"><ok/></mc:Choice>
          <mc:Fallback><fallback/></mc:Fallback>
        </mc:AlternateContent>
      </root>`);
    expect(root.path('missing', 'deep').attr('x')).toBeUndefined();
    expect(expandMceChildren(root).map((n) => n.localName)).toEqual(['fallback']);
    expect(
      expandMceChildren(root, {
        supportedNamespaces: new Set(['http://schemas.microsoft.com/office/drawing/2010/main']),
      }).map((n) => n.localName),
    ).toEqual(['ok']);
  });

  it('enforces ZipParseLimits on entry counts and uncompressed bytes', async () => {
    const zip = new JSZip();
    zip.file('a.xml', '<a/>');
    zip.file('b.xml', 'x'.repeat(200));
    const buf = await zip.generateAsync({ type: 'uint8array' });

    await expect(SafeZipPackage.load(buf, { limits: { maxEntries: 1 } })).rejects.toThrow(
      ZipLimitError,
    );
    await expect(
      SafeZipPackage.load(buf, { limits: { maxEntryUncompressedBytes: 50 } }),
    ).rejects.toThrow(ZipLimitError);
  });
});

describe('@ooxml-renderer/drawingml', () => {
  it('parses themes, resolves scheme colors with tint/shade/alpha, and resolves font tokens', () => {
    const theme = parseDrawingTheme(
      parseXmlRoot(`<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T">
        <a:themeElements>
          <a:clrScheme name="C"><a:accent1><a:srgbClr val="0000FF"/></a:accent1></a:clrScheme>
          <a:fontScheme name="F">
            <a:majorFont><a:latin typeface="Inter"/></a:majorFont>
            <a:minorFont><a:latin typeface="Arial"/><a:ea typeface="PingFang SC"/></a:minorFont>
          </a:fontScheme>
        </a:themeElements>
      </a:theme>`),
    );
    expect(resolveThemeFontToken('+mj-lt', theme)).toBe('Inter');
    expect(resolveThemeFontToken('+mn-ea', theme)).toBe('PingFang SC');

    const fillNode = parseXmlRoot(
      `<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <a:schemeClr val="accent1"><a:alpha val="50000"/></a:schemeClr>
      </a:solidFill>`,
    );
    expect(resolveDrawingColorCss(fillNode, theme)).toBe('rgba(0, 0, 255, 0.5)');

    const grad = parseDrawingFill(
      parseXmlRoot(`<a:spPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <a:gradFill>
          <a:gsLst>
            <a:gs pos="0"><a:srgbClr val="000000"/></a:gs>
            <a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs>
          </a:gsLst>
          <a:lin ang="5400000"/>
        </a:gradFill>
      </a:spPr>`),
      theme,
    );
    expect(grad?.kind).toBe('gradient');
    if (grad?.kind === 'gradient') expect(grad.angleDeg).toBe(90);
  });

  it('emits SVG paths for preset and custom geometry', () => {
    expect(presetGeometryToSvgPath('donut', 100, 100)).toContain('A');
    expect(presetGeometryToSvgPath('roundRect', 120, 60)).toContain('H');
    const cust = customGeometryToSvgPaths(
      parseXmlRoot(`<a:custGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <a:pathLst><a:path w="100" h="100">
          <a:moveTo><a:pt x="0" y="0"/></a:moveTo>
          <a:lnTo><a:pt x="100" y="100"/></a:lnTo>
          <a:close/>
        </a:path></a:pathLst>
      </a:custGeom>`),
      200,
      50,
    );
    expect(cust).toEqual(['M0,0 L200,50 Z']);
  });
});

describe('@ooxml-renderer/omml', () => {
  it('parses and renders recognized OMML to native MathML', () => {
    const parsed = parseOmml(
      parseXmlRoot(`<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
        <m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f>
      </m:oMath>`),
    );
    expect(parsed.fullyRecognized).toBe(true);
    const el = renderOmmlToMathElement(parsed.node);
    expect(el.localName).toBe('math');
    expect(el.querySelector('mfrac')).not.toBeNull();
    expect(el.querySelector('mn')?.textContent).toBe('2');
  });

  it('flags unrecognized OMML tags so callers can fall back cleanly', () => {
    const parsed = parseOmml(
      parseXmlRoot(`<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
        <m:unknownConstruct><m:e/></m:unknownConstruct>
      </m:oMath>`),
    );
    expect(parsed.fullyRecognized).toBe(false);
    expect(parsed.unknownTags).toContain('unknownConstruct');
  });
});
