import JSZip from 'jszip';

export interface SamplePptxOptions {
  includeUnknownMath?: boolean;
  hideMasterShapes?: boolean;
  includeExternalImage?: boolean;
}

const PNG_1X1_BASE64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

export async function buildSamplePptx(options: SamplePptxOptions = {}): Promise<Uint8Array> {
  const zip = new JSZip();

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
</Types>`,
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`,
  );

  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldIdLst>
    <p:sldId id="256" r:id="rId2"/>
    <p:sldId id="257" r:id="rId3"/>
  </p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
</p:presentation>`,
  );

  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
</Relationships>`,
  );

  zip.file(
    'ppt/theme/theme1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
  <a:themeElements>
    <a:clrScheme name="Office">
      <a:dk1><a:srgbClr val="111827"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:accent1><a:srgbClr val="2563EB"/></a:accent1>
      <a:accent2><a:srgbClr val="EA580C"/></a:accent2>
    </a:clrScheme>
    <a:fontScheme name="Office">
      <a:majorFont><a:latin typeface="Helvetica Neue"/><a:ea typeface="PingFang SC"/></a:majorFont>
      <a:minorFont><a:latin typeface="Helvetica"/><a:ea typeface="PingFang SC"/></a:minorFont>
    </a:fontScheme>
  </a:themeElements>
</a:theme>`,
  );

  zip.file(
    'ppt/slideMasters/slideMaster1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></p:bgPr></p:bg>
    <p:spTree>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="1" name="MasterBar"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="0" y="6553200"/><a:ext cx="12192000" cy="304800"/></a:xfrm>
          <a:prstGeom prst="rect"/>
          <a:solidFill><a:schemeClr val="accent1"/></a:solidFill>
        </p:spPr>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" accent1="accent1" accent2="accent2"/>
</p:sldMaster>`,
  );

  zip.file(
    'ppt/slideMasters/_rels/slideMaster1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>`,
  );

  zip.file(
    'ppt/slideLayouts/slideLayout1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="LayoutTag"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="457200" y="6096000"/><a:ext cx="2743200" cy="381000"/></a:xfrm>
          <a:prstGeom prst="roundRect"/>
          <a:noFill/>
        </p:spPr>
        <p:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="1000"><a:solidFill><a:schemeClr val="dk1"/></a:solidFill></a:rPr><a:t>OOXML Universal Layout</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sldLayout>`,
  );

  zip.file(
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`,
  );

  const mathBlock = options.includeUnknownMath
    ? `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                           xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"
                           xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
        <mc:Choice Requires="a14">
          <a14:m><m:oMath><m:weirdTag><m:e/></m:weirdTag></m:oMath></a14:m>
        </mc:Choice>
        <mc:Fallback>
          <a:r><a:t>Fallback Formula</a:t></a:r>
        </mc:Fallback>
      </mc:AlternateContent>`
    : `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                           xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"
                           xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
        <mc:Choice Requires="a14">
          <a14:m>
            <m:oMath>
              <m:f>
                <m:num><m:r><m:t>x</m:t></m:r></m:num>
                <m:den><m:r><m:t>2</m:t></m:r></m:den>
              </m:f>
            </m:oMath>
          </a14:m>
        </mc:Choice>
        <mc:Fallback>
          <a:r><a:t>Fallback Formula</a:t></a:r>
        </mc:Fallback>
      </mc:AlternateContent>`;

  const externalPicXml = options.includeExternalImage
    ? `<p:pic>
        <p:nvPicPr><p:cNvPr id="90" name="ExtPic" descr="external"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:link="rIdExt"/></p:blipFill>
        <p:spPr><a:xfrm><a:off x="8000000" y="3000000"/><a:ext cx="1200000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
      </p:pic>`
    : '';

  zip.file('ppt/media/pixel.png', PNG_1X1_BASE64, { base64: true });

  zip.file(
    'ppt/slides/slide1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
       showMasterSp="${options.hideMasterShapes ? '0' : '1'}">
  <p:cSld>
    <p:spTree>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="10" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="609600" y="457200"/><a:ext cx="10972800" cy="1143000"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 15000"/></a:avLst></a:prstGeom>
          <a:gradFill>
            <a:gsLst>
              <a:gs pos="0"><a:schemeClr val="accent1"/></a:gs>
              <a:gs pos="100000"><a:schemeClr val="accent2"/></a:gs>
            </a:gsLst>
            <a:lin ang="0"/>
          </a:gradFill>
          <a:effectLst>
            <a:outerShdw blurRad="76200" dist="38100" dir="5400000">
              <a:srgbClr val="000000"><a:alpha val="25000"/></a:srgbClr>
            </a:outerShdw>
          </a:effectLst>
        </p:spPr>
        <p:txBody>
          <a:bodyPr anchor="ctr" wrap="square"/>
          <a:p>
            <a:pPr algn="ctr"/>
            <a:r>
              <a:rPr sz="3200" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:latin typeface="+mj-lt"/></a:rPr>
              <a:t>Universal OOXML Renderer</a:t>
            </a:r>
          </a:p>
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="11" name="Donut"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="609600" y="2100000"/><a:ext cx="1800000" cy="1800000"/></a:xfrm>
          <a:prstGeom prst="donut"><a:avLst><a:gd name="adj" fmla="val 25000"/></a:avLst></a:prstGeom>
          <a:solidFill><a:schemeClr val="accent1"><a:tint val="60000"/></a:schemeClr></a:solidFill>
          <a:ln w="25400"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:ln>
        </p:spPr>
      </p:sp>
      <p:cxnSp>
        <p:nvSpPr><p:cNvPr id="16" name="ArrowConnector"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="8400000" y="2550000"/><a:ext cx="1800000" cy="0"/></a:xfrm>
          <a:prstGeom prst="straightConnector1"/>
          <a:ln w="25400">
            <a:solidFill><a:schemeClr val="accent2"/></a:solidFill>
            <a:prstDash val="dash"/>
            <a:headEnd type="oval" w="sm" len="sm"/>
            <a:tailEnd type="triangle" w="med" len="med"/>
          </a:ln>
        </p:spPr>
      </p:cxnSp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="17" name="AutoNumBox"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="8400000" y="3700000"/><a:ext cx="3000000" cy="1400000"/></a:xfrm>
          <a:prstGeom prst="flowChartPredefinedProcess"/>
          <a:solidFill><a:srgbClr val="FEF3C7"/></a:solidFill>
          <a:ln w="12700"><a:solidFill><a:srgbClr val="D97706"/></a:solidFill></a:ln>
        </p:spPr>
        <p:txBody>
          <a:bodyPr anchor="ctr"><a:normAutofit fontScale="80000"/></a:bodyPr>
          <a:p><a:pPr><a:buAutoNum type="romanUcPeriod" startAt="1"/></a:pPr><a:r><a:rPr sz="1400"/><a:t>First</a:t></a:r></a:p>
          <a:p><a:pPr><a:buAutoNum type="romanUcPeriod"/></a:pPr><a:r><a:rPr sz="1400"/><a:t>Second</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="12" name="MathCard"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="2900000" y="2100000"/><a:ext cx="3600000" cy="1200000"/></a:xfrm>
          <a:prstGeom prst="rect"/>
          <a:solidFill><a:srgbClr val="F8FAFC"/></a:solidFill>
          <a:ln w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:ln>
        </p:spPr>
        <p:txBody>
          <a:bodyPr anchor="ctr"/>
          <a:p>${mathBlock}</a:p>
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="13" name="HiddenNote" hidden="1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="609600" y="4200000"/><a:ext cx="2000000" cy="500000"/></a:xfrm>
          <a:prstGeom prst="rect"/>
        </p:spPr>
        <p:txBody><a:bodyPr/><a:p><a:r><a:t>SECRET_HIDDEN_SHAPE</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:pic>
        <p:nvPicPr><p:cNvPr id="14" name="EmbeddedPic" descr="pixel"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="rIdImg"/><a:srcRect l="10000" t="10000" r="10000" b="10000"/></p:blipFill>
        <p:spPr><a:xfrm><a:off x="7000000" y="2100000"/><a:ext cx="1200000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
      </p:pic>
      ${externalPicXml}
      <p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="15" name="SummaryTable"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="2900000" y="3700000"/><a:ext cx="5300000" cy="1400000"/></p:xfrm>
        <a:graphic><a:graphicData>
          <a:tbl>
            <a:tblGrid><a:gridCol w="2650000"/><a:gridCol w="2650000"/></a:tblGrid>
            <a:tr h="700000">
              <a:tc><a:tcPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:tcPr><a:txBody><a:bodyPr anchor="ctr"/><a:p><a:r><a:rPr b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>Layer</a:t></a:r></a:p></a:txBody></a:tc>
              <a:tc><a:tcPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:tcPr><a:txBody><a:bodyPr anchor="ctr"/><a:p><a:r><a:rPr b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>Status</a:t></a:r></a:p></a:txBody></a:tc>
            </a:tr>
            <a:tr h="700000">
              <a:tc><a:tcPr><a:solidFill><a:srgbClr val="EFF6FF"/></a:solidFill></a:tcPr><a:txBody><a:bodyPr anchor="ctr"/><a:p><a:r><a:t>DrawingML + OMML</a:t></a:r></a:p></a:txBody></a:tc>
              <a:tc><a:tcPr><a:solidFill><a:srgbClr val="EFF6FF"/></a:solidFill></a:tcPr><a:txBody><a:bodyPr anchor="ctr"/><a:p><a:r><a:t>Shared</a:t></a:r></a:p></a:txBody></a:tc>
            </a:tr>
          </a:tbl>
        </a:graphicData></a:graphic>
      </p:graphicFrame>
    </p:spTree>
  </p:cSld>
</p:sld>`,
  );

  zip.file(
    'ppt/slides/_rels/slide1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdLayout" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/pixel.png"/>
  <Relationship Id="rIdExt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="https://example.com/blocked.png" TargetMode="External"/>
</Relationships>`,
  );

  zip.file(
    'ppt/slides/slide2.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="20" name="SecondTitle"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="609600" y="609600"/><a:ext cx="8000000" cy="1000000"/></a:xfrm>
          <a:prstGeom prst="rect"/>
          <a:solidFill><a:schemeClr val="accent2"/></a:solidFill>
        </p:spPr>
        <p:txBody><a:bodyPr anchor="ctr"/><a:p><a:r><a:rPr sz="2400"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>Lazy Slide Two</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`,
  );

  zip.file(
    'ppt/slides/_rels/slide2.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdLayout" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`,
  );

  return zip.generateAsync({ type: 'uint8array' });
}
