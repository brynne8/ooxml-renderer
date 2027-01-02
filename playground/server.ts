import { stat } from 'node:fs/promises';
import { extname, join, resolve } from 'node:path';

interface SampleDef {
  id: string;
  label: string;
  description: string;
  format: 'docx' | 'pptx';
  path: string;
  featured?: boolean;
}

const ROOT = resolve(process.cwd());
const PLAYGROUND_DIR = join(ROOT, 'playground');
const PORT = Number(process.env.PORT || 4173);

const SAMPLE_DEFS: readonly SampleDef[] = [
  {
    id: 'a-docx',
    label: 'a.docx',
    description: '5 页综合文档 · 目录、表格、公式',
    format: 'docx',
    path: 'tests/fixtures/a.docx',
    featured: true,
  },
  {
    id: 'complex-pptx',
    label: 'complex.pptx',
    description: 'OpenTelemetry 复杂架构图',
    format: 'pptx',
    path: 'tests/fixtures/real-pptx/complex.pptx',
    featured: true,
  },
  {
    id: 'sunzi-review-pptx',
    label: 'sunzi-review.pptx',
    description: '16 页中文古文演示文稿',
    format: 'pptx',
    path: 'tests/fixtures/real-pptx/sunzi-review.pptx',
    featured: true,
  },
  {
    id: 'equation-docx',
    label: 'equation.docx',
    description: 'OMML 数学公式示例',
    format: 'docx',
    path: 'tests/fixtures/equation.docx',
    featured: true,
  },
  {
    id: 'table-docx',
    label: 'table.docx',
    description: '表格样式与合并单元格',
    format: 'docx',
    path: 'tests/fixtures/table.docx',
  },
  {
    id: 'footnote-docx',
    label: 'footnote.docx',
    description: '脚注与正文引用',
    format: 'docx',
    path: 'tests/fixtures/footnote.docx',
  },
  {
    id: 'header-footer-docx',
    label: 'header-footer.docx',
    description: '页眉页脚与页码域',
    format: 'docx',
    path: 'tests/fixtures/header-footer.docx',
  },
  {
    id: 'section-break-docx',
    label: 'section-break.docx',
    description: '分节符与页面方向',
    format: 'docx',
    path: 'tests/fixtures/section-break.docx',
  },
  {
    id: 'numbering-docx',
    label: 'numbering.docx',
    description: '多级编号列表',
    format: 'docx',
    path: 'tests/fixtures/numbering.docx',
  },
  {
    id: 'page-layout-docx',
    label: 'page-layout.docx',
    description: '纸张尺寸与页边距',
    format: 'docx',
    path: 'tests/fixtures/page-layout.docx',
  },
  {
    id: 'text-docx',
    label: 'text.docx',
    description: '基础排版与段落样式',
    format: 'docx',
    path: 'tests/fixtures/text.docx',
  },
];

const SAMPLE_MAP = new Map<string, SampleDef>(SAMPLE_DEFS.map((s) => [s.id, s]));

const MIME_BY_EXT: Record<string, string> = {
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  '.css': 'text/css; charset=utf-8',
  '.html': 'text/html; charset=utf-8',
  '.svg': 'image/svg+xml',
};

const FAVICON_SVG = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none">
  <rect x="2" y="2" width="20" height="20" rx="5" fill="#1e293b"/>
  <rect x="6.5" y="6" width="8" height="10" rx="1.5" stroke="#f8fafc" stroke-width="1.6"/>
  <rect x="9.5" y="8" width="8" height="10" rx="1.5" fill="#1e293b" stroke="#60a5fa" stroke-width="1.6"/>
</svg>`;

let cachedBundle: { js: string; map: string; builtAt: number } | null = null;
const isWatchMode = process.argv.includes('--dev');

async function buildBundle(): Promise<{ js: string; map: string }> {
  const result = await Bun.build({
    entrypoints: [join(PLAYGROUND_DIR, 'main.ts')],
    target: 'browser',
    format: 'esm',
    sourcemap: 'external',
    minify: !isWatchMode,
  });

  if (!result.success) {
    const details = result.logs.map((log) => log.message).join('\n');
    throw new Error(`Playground bundle failed:\n${details}`);
  }

  const jsOutput = result.outputs.find((out) => out.kind === 'entry-point');
  if (!jsOutput) {
    throw new Error('Playground bundle produced no entry-point output.');
  }

  const mapOutput = result.outputs.find((out) => out.kind === 'sourcemap');
  const js = await jsOutput.text();
  const map = mapOutput ? await mapOutput.text() : '';
  cachedBundle = { js, map, builtAt: Date.now() };
  return { js, map };
}

async function listAvailableSamples() {
  const items = [];
  for (const def of SAMPLE_DEFS) {
    try {
      const fullPath = join(ROOT, def.path);
      const info = await stat(fullPath);
      if (info.isFile()) {
        items.push({
          id: def.id,
          label: def.label,
          description: def.description,
          format: def.format,
          sizeBytes: info.size,
          featured: Boolean(def.featured),
        });
      }
    } catch {
      // Skip fixtures that are not present in this checkout.
    }
  }
  return items;
}

// Pre-build once on startup so errors surface immediately.
await buildBundle();

const server = Bun.serve({
  hostname: '127.0.0.1',
  port: PORT,
  async fetch(req) {
    const url = new URL(req.url);
    const { pathname } = url;

    if (pathname === '/' || pathname === '/index.html') {
      const file = Bun.file(join(PLAYGROUND_DIR, 'index.html'));
      return new Response(file, {
        headers: { 'content-type': MIME_BY_EXT['.html']!, 'cache-control': 'no-cache' },
      });
    }

    if (pathname === '/styles.css') {
      const file = Bun.file(join(PLAYGROUND_DIR, 'styles.css'));
      return new Response(file, {
        headers: { 'content-type': MIME_BY_EXT['.css']!, 'cache-control': 'no-cache' },
      });
    }

    if (pathname === '/favicon.svg') {
      return new Response(FAVICON_SVG, {
        headers: { 'content-type': MIME_BY_EXT['.svg']! },
      });
    }

    if (pathname === '/app.js' || pathname === '/app.js.map') {
      try {
        const bundle = isWatchMode || !cachedBundle ? await buildBundle() : cachedBundle;
        const body = pathname === '/app.js' ? bundle.js : bundle.map;
        const contentType =
          pathname === '/app.js'
            ? 'application/javascript; charset=utf-8'
            : 'application/json; charset=utf-8';
        return new Response(body, {
          headers: { 'content-type': contentType, 'cache-control': 'no-cache' },
        });
      } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        return new Response(message, { status: 500, headers: { 'content-type': 'text/plain; charset=utf-8' } });
      }
    }

    if (pathname === '/api/samples') {
      const samples = await listAvailableSamples();
      return Response.json({ samples });
    }

    if (pathname.startsWith('/api/samples/')) {
      const id = decodeURIComponent(pathname.slice('/api/samples/'.length));
      const def = SAMPLE_MAP.get(id);
      if (!def) {
        return new Response('Sample not found', { status: 404 });
      }
      const fullPath = resolve(join(ROOT, def.path));
      if (!fullPath.startsWith(ROOT)) {
        return new Response('Forbidden', { status: 403 });
      }
      const file = Bun.file(fullPath);
      if (!(await file.exists())) {
        return new Response('Sample file missing', { status: 404 });
      }
      const ext = extname(fullPath).toLowerCase();
      return new Response(file, {
        headers: {
          'content-type': MIME_BY_EXT[ext] ?? 'application/octet-stream',
          'x-sample-name': encodeURIComponent(def.label),
          'cache-control': 'no-cache',
        },
      });
    }

    return new Response('Not Found', { status: 404 });
  },
});

console.log(`ooxml-renderer playground listening on http://127.0.0.1:${server.port}`);
