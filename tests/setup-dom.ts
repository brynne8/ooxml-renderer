import { JSDOM } from 'jsdom';

const dom = new JSDOM('<!doctype html><html><body></body></html>', {
  url: 'http://localhost/',
});

const globals = globalThis as Record<string, unknown>;
globals.window = dom.window;
globals.document = dom.window.document;
globals.DOMParser = dom.window.DOMParser;
globals.XMLSerializer = dom.window.XMLSerializer;
globals.Node = dom.window.Node;
globals.Element = dom.window.Element;
globals.HTMLElement = dom.window.HTMLElement;
globals.SVGElement = dom.window.SVGElement;
globals.HTMLAnchorElement = dom.window.HTMLAnchorElement;
globals.Blob = dom.window.Blob;

if (typeof URL.createObjectURL !== 'function') {
  let seq = 0;
  URL.createObjectURL = () => `blob:test/${++seq}`;
}
if (typeof URL.revokeObjectURL !== 'function') {
  URL.revokeObjectURL = () => {};
}
