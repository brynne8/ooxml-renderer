/**
 * Shared DrawingML picture helpers used by both WordprocessingML and PresentationML.
 */

import {
  pctToDecimal,
  type ExternalMediaPolicy,
  type MediaUrlCache,
  type SafeXmlNode,
} from '@ooxml-renderer/core';

export interface DrawingSrcRect {
  l: number;
  t: number;
  r: number;
  b: number;
}

export interface ParsedBlipFill {
  relId?: string;
  srcRect?: DrawingSrcRect;
}

export function parseSrcRect(node: SafeXmlNode): DrawingSrcRect | undefined {
  if (!node.exists) return undefined;
  return {
    l: pctToDecimal(node.numAttr('l') ?? 0),
    t: pctToDecimal(node.numAttr('t') ?? 0),
    r: pctToDecimal(node.numAttr('r') ?? 0),
    b: pctToDecimal(node.numAttr('b') ?? 0),
  };
}

export function parseBlipFill(blipFill: SafeXmlNode): ParsedBlipFill {
  const blip = blipFill.child('blip');
  const relId = blip.attr('r:embed') ?? blip.attr('r:link');
  return { relId, srcRect: parseSrcRect(blipFill.child('srcRect')) };
}

export function applySrcRectCrop(img: HTMLElement, srcRect: DrawingSrcRect): void {
  const visibleW = Math.max(0.0001, 1 - srcRect.l - srcRect.r);
  const visibleH = Math.max(0.0001, 1 - srcRect.t - srcRect.b);
  img.style.position = 'absolute';
  img.style.width = `${100 / visibleW}%`;
  img.style.height = `${100 / visibleH}%`;
  img.style.maxWidth = 'none';
  img.style.maxHeight = 'none';
  img.style.left = `${(-srcRect.l / visibleW) * 100}%`;
  img.style.top = `${(-srcRect.t / visibleH) * 100}%`;
}

export interface ImageSource {
  externalUrl?: string;
  packagePath?: string;
}

export interface ImageSourceOptions {
  signal?: AbortSignal;
  externalMedia?: ExternalMediaPolicy;
  decodeImage?: boolean;
}

export type ImageSourceStatus = 'attached' | 'blocked' | 'none';

export function attachImageSource(
  img: HTMLImageElement,
  source: ImageSource,
  mediaCache: MediaUrlCache,
  options: ImageSourceOptions,
  asyncTasks: Promise<void>[],
): ImageSourceStatus {
  if (source.externalUrl) {
    const allowed = mediaCache.resolveExternal(source.externalUrl, {
      externalMedia: options.externalMedia,
    });
    if (!allowed) return 'blocked';
    img.src = allowed;
    return 'attached';
  }
  if (source.packagePath) {
    asyncTasks.push(
      mediaCache
        .resolvePackageMedia(source.packagePath, {
          signal: options.signal,
          externalMedia: options.externalMedia,
        })
        .then(async (url) => {
          if (url && !options.signal?.aborted) {
            img.src = url;
            if (options.decodeImage !== false && typeof img.decode === 'function') {
              try {
                await img.decode();
              } catch {}
            }
          }
        }),
    );
    return 'attached';
  }
  return 'none';
}
