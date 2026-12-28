import { readFile } from 'node:fs/promises';
import { extname, join, resolve } from 'node:path';

const PORT = 8791;
const ROOT = resolve(process.cwd());

const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.map': 'application/json; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  '.png': 'image/png',
  '.svg': 'image/svg+xml',
};

const server = Bun.serve({
  port: PORT,
  async fetch(req) {
    const url = new URL(req.url);
    const pathname = url.pathname === '/' ? '/tests/browser/harness.html' : url.pathname;
    const filePath = resolve(join(ROOT, pathname));
    if (!filePath.startsWith(ROOT)) {
      return new Response('Forbidden', { status: 403 });
    }
    try {
      const data = await readFile(filePath);
      const mime = MIME[extname(filePath)] ?? 'application/octet-stream';
      return new Response(data, { headers: { 'content-type': mime } });
    } catch {
      return new Response('Not Found', { status: 404 });
    }
  },
});

console.log(`Static harness server listening on http://127.0.0.1:${server.port}`);
