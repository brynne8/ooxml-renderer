# ooxml-renderer

**One shared OOXML core. Two high-fidelity browser renderers — DOCX & PPTX.**

[![TypeScript](https://img.shields.io/badge/TypeScript-strict-3178C6?logo=typescript&logoColor=white)](https://www.typescriptlang.org/)
[![Bun](https://img.shields.io/badge/Runtime-Bun-000000?logo=bun&logoColor=white)](https://bun.sh/)
[![WebKit](https://img.shields.io/badge/Tested%20on-Playwright%20WebKit-45ba4b?logo=playwright&logoColor=white)](https://playwright.dev/)
[![License](https://img.shields.io/badge/License-Apache--2.0-blue.svg)](./LICENSE)

`ooxml-renderer` is a browser-native Office Open XML rendering monorepo built from the ground up around **shared OOXML standards** (`ooxml-core`, `drawingml`, `omml`, `viewer-kit`) and **isolated format layout engines** (`docx` paginated flow vs `pptx` fixed canvas layer stack).

All screenshots below are **real Playwright WebKit captures** produced by this repository (`bun scripts/capture-readme-images.ts`).

---

## Rendered Output

### PPTX — Canvas Layer Stack, DrawingML & OMML

Rendered in WebKit from our multi-slide test fixture (`tests/helpers/build-pptx.ts`) — featuring master/layout/slide composition, linear-RGB theme gradients, outer shadow, compiled ECMA-376 `donut` and 3-path `flowChartPredefinedProcess` with evaluated text rectangle, dashed connector with arrow markers, native MathML equation, `Medium-Style-2 Accent 1` predefined table style, `buAutoNum` Roman bullets, hidden-shape suppression, and blocked external media:

<p align="center">
  <img src="./docs/images/pptx-slide-1.png" width="100%" alt="ooxml-renderer PPTX output in Playwright WebKit">
</p>

### DOCX — Real Word Document (`a.docx`, 5 pages) vs Microsoft Word

Real complex fixture `tests/fixtures/a.docx` (title, dot-leader TOC, headings, images, text box, numbered list, footnotes, section breaks, 2-column layout, styled grid table, native MathML Fourier series, compound `noSmoking` shape), auto-paginated in WebKit into **5 pages** matching Microsoft Word:

#### Page 1 — Title, Dot-Leader TOC, Headings & Page Number Field

| Microsoft Word (Reference) | `ooxml-renderer` (WebKit) |
| :---: | :---: |
| <img src="./docs/images/word-ref-page-1.png" width="380" alt="Microsoft Word page 1 reference"> | <img src="./docs/images/docx-page-1.png" width="380" alt="ooxml-renderer page 1 output"> |

#### Page 5 — Styled Grid Table, Native MathML Fourier Series & Compound Shape

| Microsoft Word (Reference) | `ooxml-renderer` (WebKit) |
| :---: | :---: |
| <img src="./docs/images/word-ref-page-5.png" width="380" alt="Microsoft Word page 5 reference"> | <img src="./docs/images/docx-page-5.png" width="380" alt="ooxml-renderer page 5 output"> |

#### Page 2 — Embedded Code Screenshot, Floating Image, Text Box & List Numbering

<p align="center">
  <img src="./docs/images/docx-page-2.png" width="420" alt="ooxml-renderer page 2 output">
</p>

> **Note:** The DOCX comparisons use a real Microsoft Word `.docx` fixture and its native Word export. The PPTX showcase currently uses our synthetic multi-slide fixture; real-world PowerPoint oracle testing is planned next.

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

Both formats share the same `viewer-kit` contract (`surfaces`, `sourceMap`, `overlay`, `searchText`, `dispose`, and `EventTarget` lifecycle events):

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
const pptxHits = pptxViewer.searchText('Universal OOXML');
pptxViewer.destroy();
```

---

## Development & Verification

```bash
bun install
bun run typecheck                    # strict tsc --noEmit across all 6 packages and tests
bun run test                         # unit tests + architecture boundary checks
bun run build:browser                # bundle browser harness with bun build
bun run test:browser                 # Playwright WebKit E2E tests (DOCX + PPTX)
bun scripts/capture-readme-images.ts # regenerate docs/images/* in WebKit (2x)
```

## Current Status & Known Gaps

- **DOCX**: `a.docx` paginates to 5 pages in WebKit with dot-leader TOC, headers/footers & `PAGE`/`NUMPAGES` fields, tables with `tblStylePr`, multi-column sections, footnotes, OMML MathML, and `noSmoking` compound shape. Remaining refinements include exact `wp:anchor` `relativeFrom` origin alignment on page 2 and column balancing on page 4.
- **PPTX**: Master/layout/slide composition, 74 predefined Office table styles, compiled ECMA-376 flowcharts & donut, connector arrow markers, `buAutoNum`, `normAutofit`, `lazySlides`/`lazyMedia`, `externalMedia` policy, and strict `a14:m` OMML fallback all pass WebKit verification. Not yet ported: ECharts 2D charts, embedded font decompression, EMF/PDF.js fallbacks, static 3D effects, and validation against real-world PowerPoint oracle exports.

## Origin and Attribution

Built as a unified architecture incorporating high-precision components from two Apache-2.0 projects — see [`NOTICE`](./NOTICE) for full attribution:

- [docx-renderer](https://github.com/recon-vcs/docx-renderer) (derived from `docx-preview-sync` / `docx-preview`)
- [pptx-renderer](https://github.com/aiden0z/pptx-renderer)

## License

Apache License 2.0.
