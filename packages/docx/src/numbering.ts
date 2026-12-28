/**
 * WordprocessingML numbering (word/numbering.xml) parser & multi-level counter engine.
 * Reuses shared formatCounter() from @ooxml-renderer/core.
 */

import { formatCounter, type SafeXmlNode } from '@ooxml-renderer/core';

export interface NumberingLevel {
  ilvl: number;
  start: number;
  numFmt: string;
  lvlText: string;
  suff: 'tab' | 'space' | 'nothing';
  indentLeftPx?: number;
  hangingPx?: number;
  fontFamily?: string;
}

export interface NumberingDef {
  numId: string;
  abstractNumId: string;
  levels: Map<number, NumberingLevel>;
}

export interface DocxNumbering {
  defs: Map<string, NumberingDef>;
}

function parseLevel(lvl: SafeXmlNode): NumberingLevel {
  const ilvl = lvl.intAttr('w:ilvl') ?? 0;
  const start = lvl.child('start').intAttr('w:val') ?? 1;
  const numFmt = lvl.child('numFmt').attr('w:val') ?? 'decimal';
  const lvlText = lvl.child('lvlText').attr('w:val') ?? '';
  const suffRaw = lvl.child('suff').attr('w:val');
  const suff: NumberingLevel['suff'] =
    suffRaw === 'space' || suffRaw === 'nothing' ? suffRaw : 'tab';
  const ind = lvl.path('pPr', 'ind');
  const leftTwip = ind.numAttr('w:left') ?? ind.numAttr('w:start');
  const hangingTwip = ind.numAttr('w:hanging');
  const fontFamily = lvl.path('rPr', 'rFonts').attr('w:ascii') ?? lvl.path('rPr', 'rFonts').attr('w:hAnsi');

  return {
    ilvl,
    start,
    numFmt,
    lvlText,
    suff,
    indentLeftPx: leftTwip !== undefined ? (leftTwip / 1440) * 96 : undefined,
    hangingPx: hangingTwip !== undefined ? (hangingTwip / 1440) * 96 : undefined,
    fontFamily,
  };
}

export function parseNumberingXml(root: SafeXmlNode | null): DocxNumbering {
  const defs = new Map<string, NumberingDef>();
  if (!root || !root.exists) return { defs };

  const abstracts = new Map<string, Map<number, NumberingLevel>>();
  for (const abs of root.children('abstractNum')) {
    const id = abs.attr('w:abstractNumId');
    if (!id) continue;
    const levels = new Map<number, NumberingLevel>();
    for (const lvl of abs.children('lvl')) {
      const parsed = parseLevel(lvl);
      levels.set(parsed.ilvl, parsed);
    }
    abstracts.set(id, levels);
  }

  for (const num of root.children('num')) {
    const numId = num.attr('w:numId');
    const abstractNumId = num.child('abstractNumId').attr('w:val');
    if (!numId || !abstractNumId) continue;

    const baseLevels = abstracts.get(abstractNumId);
    const levels = new Map<number, NumberingLevel>();
    if (baseLevels) {
      for (const [k, v] of baseLevels) {
        levels.set(k, { ...v });
      }
    }

    for (const ov of num.children('lvlOverride')) {
      const ilvl = ov.intAttr('w:ilvl') ?? 0;
      const lvlNode = ov.child('lvl');
      if (lvlNode.exists) {
        levels.set(ilvl, parseLevel(lvlNode));
      } else {
        const startOv = ov.child('startOverride').intAttr('w:val');
        const existing = levels.get(ilvl);
        if (existing && startOv !== undefined) {
          existing.start = startOv;
        }
      }
    }

    defs.set(numId, { numId, abstractNumId, levels });
  }

  return { defs };
}

export interface ResolvedListMarker {
  text: string;
  suffix: 'tab' | 'space' | 'nothing';
  isBullet: boolean;
  indentLeftPx?: number;
  hangingPx?: number;
  fontFamily?: string;
}

export class NumberingCounterState {
  private readonly counters = new Map<string, number[]>();

  constructor(private readonly numbering: DocxNumbering) {}

  next(numId: string, ilvl: number): ResolvedListMarker | null {
    const def = this.numbering.defs.get(numId);
    if (!def) return null;
    const level = def.levels.get(ilvl);
    if (!level) return null;

    let arr = this.counters.get(numId);
    if (!arr) {
      arr = [];
      this.counters.set(numId, arr);
    }

    // Initialize missing ancestor levels to their configured starts.
    for (let i = 0; i < ilvl; i++) {
      if (arr[i] === undefined) {
        arr[i] = def.levels.get(i)?.start ?? 1;
      }
    }

    // Increment current level (or initialize to start) and reset deeper levels.
    if (arr[ilvl] === undefined) {
      arr[ilvl] = level.start;
    } else {
      arr[ilvl] += 1;
    }
    arr.length = ilvl + 1;

    if (level.numFmt === 'bullet') {
      return {
        text: level.lvlText || '•',
        suffix: level.suff,
        isBullet: true,
        indentLeftPx: level.indentLeftPx,
        hangingPx: level.hangingPx,
        fontFamily: level.fontFamily,
      };
    }

    const formatted = level.lvlText.replace(/%(\d+)/g, (_, rawIdx: string) => {
      const idx = Number.parseInt(rawIdx, 10) - 1;
      const lvl = def.levels.get(idx);
      const count = arr![idx] ?? lvl?.start ?? 1;
      return formatCounter(count, lvl?.numFmt ?? 'decimal');
    });

    return {
      text: formatted,
      suffix: level.suff,
      isBullet: false,
      indentLeftPx: level.indentLeftPx,
      hangingPx: level.hangingPx,
      fontFamily: level.fontFamily,
    };
  }
}
