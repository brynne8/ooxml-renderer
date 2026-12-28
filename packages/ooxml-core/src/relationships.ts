/**
 * OPC relationship parsing & target path resolution.
 */

import { SafeXmlNode } from './xml';

export interface Relationship {
  id: string;
  type: string;
  target: string;
  targetMode: 'Internal' | 'External';
}

export type RelationshipMap = Map<string, Relationship>;

export function splitPartPath(path: string): [dir: string, filename: string] {
  const clean = normalizePackagePath(path);
  const slash = clean.lastIndexOf('/');
  if (slash < 0) return ['', clean];
  return [clean.slice(0, slash + 1), clean.slice(slash + 1)];
}

/** Normalize an OPC package path: strip leading slashes, resolve `.` and `..`, reject escapes. */
export function normalizePackagePath(path: string): string {
  const raw = path.replace(/\\/g, '/').replace(/^\/+/, '');
  const parts: string[] = [];
  for (const segment of raw.split('/')) {
    if (!segment || segment === '.') continue;
    if (segment === '..') {
      if (parts.length === 0) {
        throw new Error(`Invalid package path escaping root: ${path}`);
      }
      parts.pop();
    } else {
      parts.push(segment);
    }
  }
  return parts.join('/');
}

/** Compute the OPC `.rels` file path for a given part path (or package root when omitted). */
export function relsPathForPart(partPath?: string): string {
  if (!partPath) return '_rels/.rels';
  const [dir, file] = splitPartPath(partPath);
  return `${dir}_rels/${file}.rels`;
}

export function resolveRelationshipTarget(basePartPath: string, target: string): string {
  if (target.startsWith('/')) {
    return normalizePackagePath(target);
  }
  const [dir] = splitPartPath(basePartPath);
  return normalizePackagePath(`${dir}${target}`);
}

export function parseRelationships(root: SafeXmlNode): RelationshipMap {
  const map: RelationshipMap = new Map();
  for (const rel of root.children('Relationship')) {
    const id = rel.attr('Id');
    const type = rel.attr('Type') ?? '';
    const target = rel.attr('Target') ?? '';
    if (!id) continue;
    const rawMode = rel.attr('TargetMode');
    const targetMode: 'Internal' | 'External' =
      rawMode?.toLowerCase() === 'external' ? 'External' : 'Internal';
    map.set(id, { id, type, target, targetMode });
  }
  return map;
}

export function findRelationshipByType(
  rels: RelationshipMap | undefined,
  typeSuffix: string,
): Relationship | undefined {
  if (!rels) return undefined;
  for (const rel of rels.values()) {
    if (rel.type === typeSuffix || rel.type.endsWith(`/${typeSuffix}`)) {
      return rel;
    }
  }
  return undefined;
}
