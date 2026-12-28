/**
 * Null-safe XML wrapper and strict document parser built on browser DOMParser.
 */

import { parseOoxmlBool } from './units';

export interface ParseXmlOptions {
  trimXmlDeclaration?: boolean;
}

const KNOWN_PREFIX_NS: Record<string, string> = {
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
  m: 'http://schemas.openxmlformats.org/officeDocument/2006/math',
  mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  a14: 'http://schemas.microsoft.com/office/drawing/2010/main',
};

function stripBom(input: string): string {
  return input.charCodeAt(0) === 0xfeff ? input.slice(1) : input;
}

export function parseXmlDocument(xmlString: string, options: ParseXmlOptions = {}): Document {
  let source = stripBom(xmlString);
  if (options.trimXmlDeclaration) {
    source = source.replace(/<\?xml[\s\S]*?\?>/i, '');
  }
  const doc = new DOMParser().parseFromString(source, 'application/xml');
  const parserError = doc.getElementsByTagName('parsererror')[0];
  if (parserError) {
    throw new Error(`XML parse error: ${parserError.textContent?.trim() || 'invalid XML'}`);
  }
  return doc;
}

export function parseXmlRoot(xmlString: string, options: ParseXmlOptions = {}): SafeXmlNode {
  return new SafeXmlNode(parseXmlDocument(xmlString, options).documentElement);
}

export class SafeXmlNode {
  readonly el: Element | null;

  constructor(el: Element | null | undefined) {
    this.el = el ?? null;
  }

  static readonly empty = new SafeXmlNode(null);

  get exists(): boolean {
    return this.el !== null;
  }

  get localName(): string {
    return this.el?.localName ?? '';
  }

  get namespaceURI(): string | null {
    return this.el?.namespaceURI ?? null;
  }

  get textContent(): string {
    return this.el?.textContent ?? '';
  }

  attr(name: string): string | undefined {
    if (!this.el) return undefined;
    if (this.el.hasAttribute(name)) return this.el.getAttribute(name) ?? undefined;

    const colonIndex = name.indexOf(':');
    const localName = colonIndex >= 0 ? name.slice(colonIndex + 1) : name;
    const prefix = colonIndex >= 0 ? name.slice(0, colonIndex) : undefined;
    const nsUri =
      prefix !== undefined
        ? (this.el.lookupNamespaceURI(prefix) ?? KNOWN_PREFIX_NS[prefix])
        : undefined;

    for (let i = 0; i < this.el.attributes.length; i++) {
      const a = this.el.attributes[i];
      if (a.localName !== localName) continue;
      if (prefix === undefined) return a.value;
      if (nsUri ? a.namespaceURI === nsUri : a.namespaceURI !== null) {
        return a.value;
      }
    }
    return undefined;
  }

  numAttr(name: string): number | undefined {
    const raw = this.attr(name);
    if (raw === undefined) return undefined;
    const parsed = Number(raw);
    return Number.isFinite(parsed) ? parsed : undefined;
  }

  intAttr(name: string): number | undefined {
    const raw = this.attr(name);
    if (raw === undefined) return undefined;
    const parsed = Number.parseInt(raw, 10);
    return Number.isFinite(parsed) ? parsed : undefined;
  }

  boolAttr(name: string, defaultValue = false): boolean {
    return parseOoxmlBool(this.attr(name), defaultValue);
  }

  child(localName: string, namespaceURI?: string): SafeXmlNode {
    if (!this.el) return SafeXmlNode.empty;
    const children = this.el.children;
    for (let i = 0; i < children.length; i++) {
      const c = children[i];
      if (c.localName === localName && (!namespaceURI || c.namespaceURI === namespaceURI)) {
        return new SafeXmlNode(c);
      }
    }
    return SafeXmlNode.empty;
  }

  children(localName?: string, namespaceURI?: string): SafeXmlNode[] {
    if (!this.el) return [];
    const result: SafeXmlNode[] = [];
    const children = this.el.children;
    for (let i = 0; i < children.length; i++) {
      const c = children[i];
      if (localName !== undefined && c.localName !== localName) continue;
      if (namespaceURI !== undefined && c.namespaceURI !== namespaceURI) continue;
      result.push(new SafeXmlNode(c));
    }
    return result;
  }

  /** Traverse through a sequence of child localNames. */
  path(...names: string[]): SafeXmlNode {
    let cur: SafeXmlNode = this;
    for (const name of names) {
      if (!cur.el) return SafeXmlNode.empty;
      cur = cur.child(name);
    }
    return cur;
  }

  /** Find all descendants matching localName (depth-first, document order). */
  findAll(localName: string, namespaceURI?: string): SafeXmlNode[] {
    if (!this.el) return [];
    const out: SafeXmlNode[] = [];
    const walk = (el: Element): void => {
      for (let i = 0; i < el.children.length; i++) {
        const c = el.children[i];
        if (c.localName === localName && (!namespaceURI || c.namespaceURI === namespaceURI)) {
          out.push(new SafeXmlNode(c));
        }
        walk(c);
      }
    };
    walk(this.el);
    return out;
  }

  /** Serialize the underlying element back to XML string if present. */
  toXmlString(): string {
    if (!this.el) return '';
    return new XMLSerializer().serializeToString(this.el);
  }
}
