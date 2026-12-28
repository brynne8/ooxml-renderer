/**
 * Bounded, security-aware OPC ZIP reader supporting both eager and lazy media access.
 */

import JSZip from 'jszip';
import {
  normalizePackagePath,
  parseRelationships,
  relsPathForPart,
  type RelationshipMap,
} from './relationships';
import { parseXmlRoot, type ParseXmlOptions, type SafeXmlNode } from './xml';

export interface ZipParseLimits {
  /** Maximum number of ZIP entries allowed in the package. */
  maxEntries?: number;
  /** Maximum uncompressed byte size of any single entry. */
  maxEntryUncompressedBytes?: number;
  /** Maximum total uncompressed byte size across all entries. */
  maxTotalUncompressedBytes?: number;
  /** Maximum total uncompressed byte size of media entries. */
  maxMediaBytes?: number;
  /** Maximum concurrent entry reads (reserved for batch loaders). */
  maxConcurrency?: number;
}

export const RECOMMENDED_ZIP_LIMITS: Readonly<Required<ZipParseLimits>> = {
  maxEntries: 4000,
  maxEntryUncompressedBytes: 32 * 1024 * 1024,
  maxTotalUncompressedBytes: 256 * 1024 * 1024,
  maxMediaBytes: 192 * 1024 * 1024,
  maxConcurrency: 8,
};

export interface SafeZipLoadOptions {
  limits?: ZipParseLimits;
  lazyMedia?: boolean;
  xml?: ParseXmlOptions;
}

export class ZipLimitError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'ZipLimitError';
  }
}

export function isMediaPackagePath(path: string): boolean {
  return /(^|\/)media\//i.test(path);
}

const MIME_BY_EXT: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  webp: 'image/webp',
  bmp: 'image/bmp',
  svg: 'image/svg+xml',
  tif: 'image/tiff',
  tiff: 'image/tiff',
  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
  mp3: 'audio/mpeg',
  wav: 'audio/wav',
  mp4: 'video/mp4',
  webm: 'video/webm',
  woff: 'font/woff',
  woff2: 'font/woff2',
  ttf: 'font/ttf',
  otf: 'font/otf',
};

export function guessMimeType(path: string): string {
  const dot = path.lastIndexOf('.');
  if (dot < 0) return 'application/octet-stream';
  const ext = path.slice(dot + 1).toLowerCase();
  return MIME_BY_EXT[ext] ?? 'application/octet-stream';
}

export interface BinaryEntrySource {
  readBytes(): Promise<Uint8Array>;
  mimeType: string;
}

/** Internal JSZip metadata shape for best-effort pre-decompression size checks. */
interface ZipObjectWithData {
  _data?: {
    uncompressedSize?: number;
  };
}

export class SafeZipPackage {
  private readonly zip: JSZip;
  private readonly limits: ZipParseLimits;
  private readonly xmlOptions: ParseXmlOptions;
  private readonly relsCache = new Map<string, RelationshipMap>();
  private readonly textCache = new Map<string, string>();
  private readonly mediaBytesCache = new Map<string, Uint8Array>();
  private totalReadBytes = 0;
  private totalMediaBytes = 0;

  private constructor(zip: JSZip, options: SafeZipLoadOptions) {
    this.zip = zip;
    this.limits = options.limits ?? {};
    this.xmlOptions = options.xml ?? {};
  }

  static async load(
    input: ArrayBuffer | Uint8Array | Blob,
    options: SafeZipLoadOptions = {},
  ): Promise<SafeZipPackage> {
    const zip = await JSZip.loadAsync(input);
    const pkg = new SafeZipPackage(zip, options);
    pkg.validateManifest();

    if (options.lazyMedia === false) {
      await pkg.preloadMedia();
    }
    return pkg;
  }

  private validateManifest(): void {
    const entries = Object.values(this.zip.files).filter((entry) => !entry.dir);
    if (this.limits.maxEntries !== undefined && entries.length > this.limits.maxEntries) {
      throw new ZipLimitError(
        `Archive exceeds maxEntries (${entries.length} > ${this.limits.maxEntries})`,
      );
    }

    let declaredTotal = 0;
    let declaredMedia = 0;
    for (const entry of entries) {
      const normalized = normalizePackagePath(entry.name);
      const declaredSize = (entry as unknown as ZipObjectWithData)._data?.uncompressedSize;
      if (typeof declaredSize === 'number' && Number.isFinite(declaredSize) && declaredSize >= 0) {
        if (
          this.limits.maxEntryUncompressedBytes !== undefined &&
          declaredSize > this.limits.maxEntryUncompressedBytes
        ) {
          throw new ZipLimitError(
            `Entry ${normalized} exceeds maxEntryUncompressedBytes (${declaredSize} > ${this.limits.maxEntryUncompressedBytes})`,
          );
        }
        declaredTotal += declaredSize;
        if (isMediaPackagePath(normalized)) {
          declaredMedia += declaredSize;
        }
      }
    }

    if (
      this.limits.maxTotalUncompressedBytes !== undefined &&
      declaredTotal > this.limits.maxTotalUncompressedBytes
    ) {
      throw new ZipLimitError(
        `Archive exceeds maxTotalUncompressedBytes (${declaredTotal} > ${this.limits.maxTotalUncompressedBytes})`,
      );
    }
    if (this.limits.maxMediaBytes !== undefined && declaredMedia > this.limits.maxMediaBytes) {
      throw new ZipLimitError(
        `Archive media exceeds maxMediaBytes (${declaredMedia} > ${this.limits.maxMediaBytes})`,
      );
    }
  }

  private accountReadBytes(path: string, byteLength: number): void {
    if (
      this.limits.maxEntryUncompressedBytes !== undefined &&
      byteLength > this.limits.maxEntryUncompressedBytes
    ) {
      throw new ZipLimitError(
        `Entry ${path} exceeds maxEntryUncompressedBytes (${byteLength} > ${this.limits.maxEntryUncompressedBytes})`,
      );
    }
    const nextTotal = this.totalReadBytes + byteLength;
    if (
      this.limits.maxTotalUncompressedBytes !== undefined &&
      nextTotal > this.limits.maxTotalUncompressedBytes
    ) {
      throw new ZipLimitError(
        `Decoded archive exceeds maxTotalUncompressedBytes (${nextTotal} > ${this.limits.maxTotalUncompressedBytes})`,
      );
    }
    if (isMediaPackagePath(path)) {
      const nextMedia = this.totalMediaBytes + byteLength;
      if (this.limits.maxMediaBytes !== undefined && nextMedia > this.limits.maxMediaBytes) {
        throw new ZipLimitError(
          `Decoded media exceeds maxMediaBytes (${nextMedia} > ${this.limits.maxMediaBytes})`,
        );
      }
      this.totalMediaBytes = nextMedia;
    }
    this.totalReadBytes = nextTotal;
  }

  listPaths(): string[] {
    return Object.values(this.zip.files)
      .filter((entry) => !entry.dir)
      .map((entry) => normalizePackagePath(entry.name));
  }

  has(path: string): boolean {
    const clean = normalizePackagePath(path);
    const entry = this.zip.file(clean);
    return entry !== null && !entry.dir;
  }

  async readText(path: string): Promise<string | null> {
    const clean = normalizePackagePath(path);
    const cached = this.textCache.get(clean);
    if (cached !== undefined) return cached;

    const entry = this.zip.file(clean);
    if (!entry || entry.dir) return null;

    const bytes = await entry.async('uint8array');
    this.accountReadBytes(clean, bytes.byteLength);
    const text = new TextDecoder('utf-8').decode(bytes);
    this.textCache.set(clean, text);
    return text;
  }

  async readBytes(path: string): Promise<Uint8Array | null> {
    const clean = normalizePackagePath(path);
    const cached = this.mediaBytesCache.get(clean);
    if (cached !== undefined) return cached;

    const entry = this.zip.file(clean);
    if (!entry || entry.dir) return null;

    const bytes = await entry.async('uint8array');
    this.accountReadBytes(clean, bytes.byteLength);
    if (isMediaPackagePath(clean)) {
      this.mediaBytesCache.set(clean, bytes);
    }
    return bytes;
  }

  getBinarySource(path: string): BinaryEntrySource | null {
    const clean = normalizePackagePath(path);
    if (!this.has(clean)) return null;
    return {
      mimeType: guessMimeType(clean),
      readBytes: async () => {
        const bytes = await this.readBytes(clean);
        if (!bytes) throw new Error(`Missing package entry: ${clean}`);
        return bytes;
      },
    };
  }

  async readXml(path: string): Promise<SafeXmlNode | null> {
    const text = await this.readText(path);
    if (text === null) return null;
    return parseXmlRoot(text, this.xmlOptions);
  }

  async readRelationships(partPath?: string): Promise<RelationshipMap> {
    const relsPath = relsPathForPart(partPath);
    const cached = this.relsCache.get(relsPath);
    if (cached) return cached;

    const xml = await this.readXml(relsPath);
    const map = xml ? parseRelationships(xml) : new Map();
    this.relsCache.set(relsPath, map);
    return map;
  }

  private async preloadMedia(): Promise<void> {
    const mediaPaths = this.listPaths().filter(isMediaPackagePath);
    for (const path of mediaPaths) {
      await this.readBytes(path);
    }
  }
}
