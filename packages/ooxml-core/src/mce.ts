/**
 * Markup Compatibility and Extensibility (mc:AlternateContent) selector.
 *
 * Picks the first mc:Choice branch whose Requires prefixes all resolve to
 * supported namespaces (and pass an optional branch predicate); otherwise
 * falls back to mc:Fallback.
 */

import { SafeXmlNode } from './xml';

export const MCE_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

export interface SelectMceOptions {
  supportedNamespaces?: ReadonlySet<string>;
  acceptChoice?: (choice: SafeXmlNode) => boolean;
}

function choiceIsSupported(choice: SafeXmlNode, options: SelectMceOptions): boolean {
  const el = choice.el;
  if (!el) return false;
  const requires = choice.attr('Requires');
  if (requires) {
    const supported = options.supportedNamespaces;
    if (!supported) return false;
    const prefixes = requires.trim().split(/\s+/).filter(Boolean);
    for (const prefix of prefixes) {
      const ns = el.lookupNamespaceURI(prefix);
      if (!ns || !supported.has(ns)) {
        return false;
      }
    }
  }
  if (options.acceptChoice && !options.acceptChoice(choice)) {
    return false;
  }
  return true;
}

/** Return the selected branch's child elements for an mc:AlternateContent node. */
export function selectAlternateContentChildren(
  altContent: SafeXmlNode,
  options: SelectMceOptions = {},
): SafeXmlNode[] {
  for (const choice of altContent.children('Choice')) {
    if (choiceIsSupported(choice, options)) {
      return choice.children();
    }
  }
  const fallback = altContent.child('Fallback');
  return fallback.exists ? fallback.children() : [];
}

/**
 * Expand direct children of `parent`, replacing any mc:AlternateContent node
 * with the children of its selected Choice/Fallback branch while preserving order.
 */
export function expandMceChildren(
  parent: SafeXmlNode,
  options: SelectMceOptions = {},
): SafeXmlNode[] {
  const out: SafeXmlNode[] = [];
  for (const child of parent.children()) {
    if (child.localName === 'AlternateContent') {
      out.push(...selectAlternateContentChildren(child, options));
    } else {
      out.push(child);
    }
  }
  return out;
}
