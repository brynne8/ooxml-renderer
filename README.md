# ooxml-renderer

A unified, browser-native OOXML renderer monorepo for **DOCX** and **PPTX**, built from the ground up with shared core standards and isolated format layout engines.

Toolchain: **Bun** workspaces + strict **TypeScript** + **Playwright WebKit**.

## Architecture

```text
packages/
├── ooxml-core/   OPC ZIP (ZipParseLimits, lazyMedia), SafeXmlNode, .rels, MCE, URL safety, MediaUrlCache
├── drawingml/    Theme (clrScheme/fontScheme), color modifiers, 2D transform, preset/custom geometry, fill/stroke/shadow, bodyPr
├── omml/         Unified OMML AST parser (with strict fullyRecognized flag) -> native Presentation MathML
├── viewer-kit/   Shared SurfaceHandle, DomSourceMap, DomOverlayLayer, model-layer search, FontFace loader, windowed mounting
├── docx/         WordprocessingML parser + paginated flow renderer (isolated from pptx)
└── pptx/         PresentationML parser (lazySlides, master/layout/slide, MCE/a14:m fallback) + canvas layer renderer (isolated from docx)
```

Dependency rules are enforced by `tests/unit/architecture-boundaries.spec.ts`:

- `@ooxml-renderer/core` has zero dependencies on higher-level packages.
- `@ooxml-renderer/drawingml` and `@ooxml-renderer/omml` depend only on `@ooxml-renderer/core`.
- `@ooxml-renderer/viewer-kit` is format-agnostic.
- `@ooxml-renderer/docx` and `@ooxml-renderer/pptx` never import each other.

## Commands

```bash
bun install
bun run typecheck       # strict tsc --noEmit across all packages and tests
bun run test            # unit tests + architecture boundary checks
bun run build:browser   # bundle browser harness with bun build
bun run test:browser    # Playwright WebKit tests for both DOCX and PPTX
```

## Origin and attribution

Designed as a unified architecture combining ideas from `docx-renderer` (Apache-2.0, derived from `docx-preview-sync` / `docx-preview`) and `aiden0z/pptx-renderer` (Apache-2.0).

## License

Apache License 2.0.
