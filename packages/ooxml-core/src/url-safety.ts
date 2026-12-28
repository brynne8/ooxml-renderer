/**
 * URL safety utilities for external hyperlinks and media in untrusted OOXML packages.
 */

const ALLOWED_LINK_PROTOCOLS = new Set(['http:', 'https:', 'mailto:']);
const ALLOWED_MEDIA_PROTOCOLS = new Set(['http:', 'https:']);

export type ExternalMediaPolicy = 'allow' | 'block';

function getUrlProtocol(url: string): string | undefined {
  try {
    return new URL(url).protocol.toLowerCase();
  } catch {
    return undefined;
  }
}

export function isAllowedExternalUrl(url: string): boolean {
  const protocol = getUrlProtocol(url);
  return protocol !== undefined && ALLOWED_LINK_PROTOCOLS.has(protocol);
}

export function isAllowedExternalMediaUrl(
  url: string,
  policy: ExternalMediaPolicy = 'allow',
): boolean {
  if (policy === 'block') return false;
  const protocol = getUrlProtocol(url);
  return protocol !== undefined && ALLOWED_MEDIA_PROTOCOLS.has(protocol);
}

export function sanitizeLinkHref(href: string | undefined): string | null {
  if (!href) return null;
  const trimmed = href.trim();
  if (!trimmed) return null;
  // Allow same-document anchor links
  if (trimmed.startsWith('#')) return trimmed;
  return isAllowedExternalUrl(trimmed) ? trimmed : null;
}
