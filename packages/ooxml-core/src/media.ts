/**
 * Media URL lifecycle manager with lazy decoding, AbortSignal safety,
 * external-media policy enforcement, and deterministic blob URL revocation.
 */

import { isAllowedExternalMediaUrl, type ExternalMediaPolicy } from './url-safety';
import type { SafeZipPackage } from './zip';

export interface MediaResolveOptions {
  signal?: AbortSignal;
  externalMedia?: ExternalMediaPolicy;
}

export class MediaUrlCache {
  private readonly urls = new Map<string, string>();
  private readonly pending = new Map<string, Promise<string | null>>();
  private readonly objectUrls = new Set<string>();
  private disposed = false;

  constructor(private readonly pkg: SafeZipPackage) {}

  get size(): number {
    return this.objectUrls.size;
  }

  resolveExternal(url: string, options: MediaResolveOptions = {}): string | null {
    return isAllowedExternalMediaUrl(url, options.externalMedia ?? 'allow') ? url : null;
  }

  async resolvePackageMedia(
    packagePath: string,
    options: MediaResolveOptions = {},
  ): Promise<string | null> {
    if (this.disposed || options.signal?.aborted) return null;

    const cached = this.urls.get(packagePath);
    if (cached !== undefined) return cached;

    const inflight = this.pending.get(packagePath);
    if (inflight) return inflight;

    const task = (async (): Promise<string | null> => {
      const source = this.pkg.getBinarySource(packagePath);
      if (!source) return null;

      const bytes = await source.readBytes();
      if (this.disposed || options.signal?.aborted) return null;

      const copy = new Uint8Array(bytes.byteLength);
      copy.set(bytes);
      const blob = new Blob([copy], { type: source.mimeType });
      const url = URL.createObjectURL(blob);

      if (this.disposed || options.signal?.aborted) {
        URL.revokeObjectURL(url);
        return null;
      }

      this.urls.set(packagePath, url);
      this.objectUrls.add(url);
      return url;
    })().finally(() => {
      this.pending.delete(packagePath);
    });

    this.pending.set(packagePath, task);
    return task;
  }

  dispose(): void {
    if (this.disposed) return;
    this.disposed = true;
    for (const url of this.objectUrls) {
      URL.revokeObjectURL(url);
    }
    this.objectUrls.clear();
    this.urls.clear();
    this.pending.clear();
  }
}
