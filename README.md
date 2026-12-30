# ooxml-renderer

**One shared OOXML core. Two high-fidelity browser renderers — DOCX & PPTX.**

[![TypeScript](https://img.shields.io/badge/TypeScript-strict-3178C6?logo=typescript&logoColor=white)](https://www.typescriptlang.org/)
[![Bun](https://img.shields.io/badge/Runtime-Bun-000000?logo=bun&logoColor=white)](https://bun.sh/)
[![WebKit](https://img.shields.io/badge/Tested%20on-Playwright%20WebKit-45ba4b?logo=playwright&logoColor=white)](https://playwright.dev/)
[![License](https://img.shields.io/badge/License-Apache--2.0-blue.svg)](./LICENSE)

`ooxml-renderer` is a browser-native Office Open XML rendering monorepo built from the ground up around **shared OOXML standards** (`ooxml-core`, `drawingml`, `omml`, `viewer-kit`) and **isolated format layout engines** (`docx` paginated flow vs `pptx` fixed canvas layer stack).

---

## Measured Visual Fidelity (Playwright WebKit)

Measured directly against **native Microsoft Word and Microsoft PowerPoint reference exports** using `pixelmatch` (`threshold: 0.15`, formula: `1 - mismatchedPixels / totalPixels`) via `bun scripts/measure-fidelity.ts`:

| Format | Real Fixture | Pages / Slides | Pixel Agreement |
| :--- | :--- | :---: | :---: |
| **DOCX** | `tests/fixtures/a.docx` (real Word doc) | 5 / 5 pages | **92.43%** |
| **PPTX** | `tests/fixtures/real-pptx/complex.pptx` (`OpenTelemetry` diagram from `aiden0z/pptx-renderer`) | Slide 1 (16:9) | **78.02%**\* |

<details>
<summary><b>Per-page DOCX breakdown (<code>a.docx</code> vs Microsoft Word)</b></summary>

| Page | Content | Score |
| :---: | :--- | :---: |
| 1 | Title, dot-leader TOC, headings, `PAGE` field | **99.52%** |
| 2 | Code screenshot, floating image, text box, numbered list | **75.30%** |
| 3 | List continuation, footnote ref & bottom footnote area | **99.72%** |
| 4 | 2-column section layout | **97.60%** |
| 5 | `Grid Table 5 Dark Accent 3`, MathML Fourier series, `noSmoking` shape | **90.00%** |
| **Average** | **5 / 5 pages** | **92.43%** |

</details>

<sub>\* The reference PNG (`complex-ref-slide-1.png`, 2704×1484, ratio 1.822) is slightly wider/cropped relative to the PPTX intrinsic 16:9 slide canvas (1.778), so raw full-frame pixel diff also penalizes the small horizontal offset and crop margin.</sub>

---

## Real-World Visual Comparisons

### PPTX — Real PowerPoint Export (`complex.pptx`, `OpenTelemetry 介绍`)

Native PowerPoint output vs `ooxml-renderer` in Playwright WebKit (94 SVG paths, curved Bezier arrow connectors, placeholder `titleStyle` inheritance, `anchor="ctr"` compact pill clamping, embedded logos, theme color modifiers):

<table>
<tr>
<th>Microsoft PowerPoint (Reference)</th>
<th><code>ooxml-renderer</code> (WebKit)</th>
</tr>
<tr>
<td><img src="./tests/fixtures/real-pptx/complex-ref-slide-1.png" width="480" alt="PowerPoint reference output"></td>
<td><img src="./docs/fidelity/pptx-complex-slide-1-rendered.png" width="480" alt="ooxml-renderer WebKit PPTX output"></td>
</tr>
</table>

<p align="center">
  <img src="./docs/fidelity/pptx-complex-slide-1-diff.png" width="520" alt="PPTX pixel diff against PowerPoint">
</p>
<p align="center"><sub>Raw pixel diff (78.02% agreement; red highlights mainly reflect reference crop/aspect offset and font metrics)</sub></p>

### DOCX — Real Word Document (`a.docx`, 5 / 5 pages, 92.43% average)

#### Page 1 — **99.52%** (Title, Dot-Leader TOC, Headings & `PAGE` Field)

| Microsoft Word (Reference) | `ooxml-renderer` (WebKit) |
| :---: | :---: |
| <img src="./docs/images/word-ref-page-1.png" width="380" alt="Microsoft Word page 1 reference"> | <img src="./docs/fidelity/docx-a-page-1-rendered.png" width="380" alt="ooxml-renderer page 1 output"> |

#### Page 5 — **90.00%** (Styled Grid Table, Native MathML Fourier Series & `noSmoking` Shape)

| Microsoft Word (Reference) | `ooxml-renderer` (WebKit) |
| :---: | :---: |
| <img src="./docs/images/word-ref-page-5.png" width="380" alt="Microsoft Word page 5 reference"> | <img src="./docs/fidelity/docx-a-page-5-rendered.png" width="380" alt="ooxml-renderer page 5 output"> |

### Synthetic Feature Showcase (PPTX)

Clean WebKit capture of `tests/helpers/build-pptx.ts` showing linear-RGB theme gradient, outer shadow, compiled ECMA-376 `donut` and 3-path `flowChartPredefinedProcess` with evaluated text rectangle, dashed connector with arrow markers, native MathML equation, and `Medium-Style-2 Accent 1` predefined table style:

<p align="center">
  <img src="./docs/images/pptx-slide-1.png" width="90%" alt="ooxml-renderer synthetic PPTX feature showcase">
</p>

---

## Architecture

Shared OOXML infrastructure is strictly decoupled from format-specific layout engines:

```text
packages/
├── ooxml-core/   SafeZipPackage (ZipParseLimits, lazyMedia), SafeXmlNode, .rels, MCE,
│                 URL safety, MediaUrlCache, unit conversions, shared counter formatter
├── drawingml/    Theme (clrScheme/fontScheme), linear-RGB tint/shade (IEC 61966-2-1),
│                 CJK/Carlito font resolver, 2D affine math & shapeArc, compiled ECMA-376
│                 preset geometry runtime (28 flowcharts + donut), shared SVG shape renderer
├── omml/         Format-independent OMML AST parser (with fullyRecognized flag) -> MathML
├── viewer-kit/   Unified BaseDocumentViewer, SurfaceHandle, DomSourceMap, DomOverlayLayer,
│                 model-layer text search, FontFace loader, windowed mounting
├── docx/         WordprocessingML parser & DOM-measured auto-pagination renderer
│                 (GDI line-height + WORD_CELL_EM, docGrid, break-decision/keepWithNext,
│                 repeating table headers, numbering, sections/cols, footnotes, SDT/TOC)
└── pptx/         PresentationML parser & canvas layer-stack renderer
                  (lazySlides, master/layout/slide, 74 predefined Office table styles,
                  placeholder matching, groups, buAutoNum, normAutofit, MCE/a14:m fallback)
```

Dependency boundaries are enforced automatically by `tests/unit/architecture-boundaries.spec.ts`:

- `@ooxml-renderer/core` has zero imports from higher-level packages.
- `@ooxml-renderer/drawingml` and `@ooxml-renderer/omml` depend only on `@ooxml-renderer/core`.
- `@ooxml-renderer/viewer-kit` is completely format-agnostic.
- `@ooxml-renderer/docx` and `@ooxml-renderer/pptx` never import each other.

---

## Quick Start

```ts
import { DocxViewer } from '@ooxml-renderer/docx';
import { PptxViewer } from '@ooxml-renderer/pptx';

const docxViewer = await DocxViewer.open(docxArrayBuffer, container);
const docxHits = docxViewer.searchText('Heading');
docxViewer.highlightSearchResult(docxHits[0]);

const pptxViewer = await PptxViewer.open(pptxArrayBuffer, slideContainer, {
  lazySlides: true,
  lazyMedia: true,
  externalMedia: 'block',
});
const pptxHits = pptxViewer.searchText('OpenTelemetry');
pptxViewer.destroy();
```

---

## Development & Verification

```bash
bun install
bun run typecheck                    # strict tsc --noEmit across all 6 packages and tests
bun run test                         # unit tests + architecture boundary checks
bun run build:browser                # bundle browser harness with bun build
bun run test:browser                 # Playwright WebKit E2E tests (real DOCX + real PPTX)
bun scripts/measure-fidelity.ts      # score WebKit renders against Word & PowerPoint references
```

## Current Status & Known Gaps

- **DOCX (`92.43%` on `a.docx`)**: 5/5 page match with dot-leader TOC, headers/footers & `PAGE`/`NUMPAGES` fields, `tblStylePr` tables, multi-column sections, footnotes, OMML MathML, and `noSmoking`. Remaining drag is `wp:anchor` `relativeFrom="paragraph"` positioning on page 2 (`75.30%`).
- **PPTX (`78.02%` raw pixel agreement on real `complex.pptx`)**: Real PowerPoint diagram renders cleanly with curved/straight arrow connectors, `noFill` overriding `lnRef`, master/layout `txStyles` & `lstStyle` inheritance, `anchor="ctr"` inset clamping, 74 predefined table styles, compiled ECMA-376 flowcharts & donut, `buAutoNum`, `normAutofit`, `lazySlides`/`lazyMedia`, `externalMedia` policy, and strict `a14:m` OMML fallback. Not yet ported: ECharts 2D charts, embedded font decompression, EMF/PDF.js fallbacks, and static 3D effects.

## Origin and Attribution

Built as a unified architecture incorporating high-precision components from two Apache-2.0 projects — see [`NOTICE`](./NOTICE) for full attribution:

- [docx-renderer](https://github.com/recon-vcs/docx-renderer) (derived from `docx-preview-sync` / `docx-preview`)
- [pptx-renderer](https://github.com/aiden0z/pptx-renderer)

Real PowerPoint fixture `tests/fixtures/real-pptx/complex.pptx` and reference `complex-ref-slide-1.png` are sourced from `aiden0z/pptx-renderer` (`docs/example/1-chart-and-complex/`, Apache-2.0).

## License

Apache License 2.0.
