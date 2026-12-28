import { describe, expect, it } from 'bun:test';
import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join, relative } from 'node:path';

const root = process.cwd();

function collectTsFiles(dir: string): string[] {
  return readdirSync(dir).flatMap((entry) => {
    const full = join(dir, entry);
    const stat = statSync(full);
    if (stat.isDirectory()) return collectTsFiles(full);
    return full.endsWith('.ts') ? [full] : [];
  });
}

function findImports(dir: string, pattern: RegExp): string[] {
  return collectTsFiles(join(root, dir))
    .filter((file) => pattern.test(readFileSync(file, 'utf8')))
    .map((file) => relative(root, file));
}

describe('universal architecture boundaries', () => {
  it('keeps @ooxml-renderer/core free of higher-level package imports', () => {
    expect(
      findImports('packages/ooxml-core/src', /from\s+['"]@ooxml-renderer\/(drawingml|omml|viewer-kit|docx|pptx)/),
    ).toEqual([]);
  });

  it('keeps @ooxml-renderer/drawingml independent from docx, pptx, omml, and viewer-kit', () => {
    expect(
      findImports('packages/drawingml/src', /from\s+['"]@ooxml-renderer\/(omml|viewer-kit|docx|pptx)/),
    ).toEqual([]);
  });

  it('keeps @ooxml-renderer/omml independent from docx, pptx, drawingml, and viewer-kit', () => {
    expect(
      findImports('packages/omml/src', /from\s+['"]@ooxml-renderer\/(drawingml|viewer-kit|docx|pptx)/),
    ).toEqual([]);
  });

  it('keeps @ooxml-renderer/viewer-kit format-agnostic', () => {
    expect(
      findImports('packages/viewer-kit/src', /from\s+['"]@ooxml-renderer\/(core|drawingml|omml|docx|pptx)/),
    ).toEqual([]);
  });

  it('keeps docx and pptx strictly isolated from each other', () => {
    expect(findImports('packages/docx/src', /from\s+['"]@ooxml-renderer\/pptx/)).toEqual([]);
    expect(findImports('packages/pptx/src', /from\s+['"]@ooxml-renderer\/docx/)).toEqual([]);
  });
});
