/**
 * Format-independent OMML (Office Math Markup Language) AST model & parser.
 * Combines the broad construct coverage of docx-renderer with pptx-renderer's
 * strict recognition flag so callers can safely fall back on unknown subtrees.
 */

import type { SafeXmlNode } from '@ooxml-renderer/core';

export type OmmlNode =
  | { kind: 'mathPara'; justification?: string; children: OmmlNode[] }
  | { kind: 'math'; children: OmmlNode[] }
  | { kind: 'run'; text: string; italic?: boolean; bold?: boolean; color?: string }
  | { kind: 'fraction'; num: OmmlNode[]; den: OmmlNode[]; barHidden?: boolean; type?: string }
  | { kind: 'radical'; base: OmmlNode[]; degree?: OmmlNode[]; hideDegree?: boolean }
  | { kind: 'superscript'; base: OmmlNode[]; sup: OmmlNode[] }
  | { kind: 'subscript'; base: OmmlNode[]; sub: OmmlNode[] }
  | { kind: 'subSup'; base: OmmlNode[]; sub: OmmlNode[]; sup: OmmlNode[] }
  | { kind: 'preSubSup'; base: OmmlNode[]; sub: OmmlNode[]; sup: OmmlNode[] }
  | { kind: 'delimiter'; beginChar: string; endChar: string; sepChar?: string; children: OmmlNode[][] }
  | { kind: 'nary'; char: string; sub?: OmmlNode[]; sup?: OmmlNode[]; base: OmmlNode[]; limitLocation?: string }
  | { kind: 'func'; name: OmmlNode[]; base: OmmlNode[] }
  | { kind: 'limLow'; base: OmmlNode[]; lim: OmmlNode[] }
  | { kind: 'limUpp'; base: OmmlNode[]; lim: OmmlNode[] }
  | { kind: 'accent'; char: string; base: OmmlNode[] }
  | { kind: 'bar'; position: 'top' | 'bot'; base: OmmlNode[] }
  | { kind: 'groupChr'; char: string; position: 'top' | 'bot'; base: OmmlNode[] }
  | { kind: 'matrix'; rows: OmmlNode[][][] }
  | { kind: 'eqArr'; rows: OmmlNode[][] }
  | { kind: 'box'; children: OmmlNode[] }
  | { kind: 'group'; children: OmmlNode[] };

export interface OmmlParseResult {
  node: OmmlNode;
  /** True only when every descendant element inside the OMML subtree was recognized. */
  fullyRecognized: boolean;
  /** Local names of any unrecognized OMML elements encountered. */
  unknownTags: string[];
}

interface ParseState {
  unknownTags: string[];
}

function parseChildren(parent: SafeXmlNode, state: ParseState): OmmlNode[] {
  const out: OmmlNode[] = [];
  for (const child of parent.children()) {
    const local = child.localName;
    if (local.endsWith('Pr')) continue;
    const parsed = parseNode(child, state);
    if (parsed) out.push(parsed);
  }
  return out;
}

function parseArg(node: SafeXmlNode, state: ParseState): OmmlNode[] {
  return node.exists ? parseChildren(node, state) : [];
}

function parseRun(node: SafeXmlNode): OmmlNode {
  const text = node.children('t').map((t) => t.textContent).join('');
  const rPr = node.child('rPr');
  const sty = rPr.child('sty').attr('val');
  const wRPr = node.child('rPr'); // Word/PPTX run props may sit alongside m:rPr
  const bold = sty === 'b' || sty === 'bi' || wRPr.child('b').exists;
  const italic = sty === 'i' || sty === 'bi' || (sty === undefined && /^[a-zA-Z]+$/.test(text));
  return {
    kind: 'run',
    text,
    italic: italic || undefined,
    bold: bold || undefined,
  };
}

function parseNode(node: SafeXmlNode, state: ParseState): OmmlNode | null {
  switch (node.localName) {
    case 'oMathPara': {
      const jc = node.path('oMathParaPr', 'jc').attr('val');
      return { kind: 'mathPara', justification: jc, children: parseChildren(node, state) };
    }
    case 'oMath':
      return { kind: 'math', children: parseChildren(node, state) };
    case 'r':
      return parseRun(node);
    case 'f': {
      const type = node.path('fPr', 'type').attr('val');
      return {
        kind: 'fraction',
        num: parseArg(node.child('num'), state),
        den: parseArg(node.child('den'), state),
        barHidden: type === 'noBar' || undefined,
        type,
      };
    }
    case 'rad': {
      const hideDegree = node.path('radPr', 'degHide').boolAttr('val', false);
      const degNode = node.child('deg');
      return {
        kind: 'radical',
        base: parseArg(node.child('e'), state),
        degree: hideDegree || !degNode.exists ? undefined : parseArg(degNode, state),
        hideDegree: hideDegree || undefined,
      };
    }
    case 'sSup':
      return {
        kind: 'superscript',
        base: parseArg(node.child('e'), state),
        sup: parseArg(node.child('sup'), state),
      };
    case 'sSub':
      return {
        kind: 'subscript',
        base: parseArg(node.child('e'), state),
        sub: parseArg(node.child('sub'), state),
      };
    case 'sSubSup':
      return {
        kind: 'subSup',
        base: parseArg(node.child('e'), state),
        sub: parseArg(node.child('sub'), state),
        sup: parseArg(node.child('sup'), state),
      };
    case 'sPre':
      return {
        kind: 'preSubSup',
        base: parseArg(node.child('e'), state),
        sub: parseArg(node.child('sub'), state),
        sup: parseArg(node.child('sup'), state),
      };
    case 'd': {
      const pr = node.child('dPr');
      const beg = pr.child('begChr').attr('val') ?? '(';
      const end = pr.child('endChr').attr('val') ?? ')';
      const sep = pr.child('sepChr').attr('val');
      const args = node.children('e').map((e) => parseArg(e, state));
      return { kind: 'delimiter', beginChar: beg, endChar: end, sepChar: sep, children: args };
    }
    case 'nary': {
      const pr = node.child('naryPr');
      const char = pr.child('chr').attr('val') ?? '∫';
      const limLoc = pr.child('limLoc').attr('val');
      const subNode = node.child('sub');
      const supNode = node.child('sup');
      return {
        kind: 'nary',
        char,
        sub: pr.child('subHide').boolAttr('val', false) || !subNode.exists ? undefined : parseArg(subNode, state),
        sup: pr.child('supHide').boolAttr('val', false) || !supNode.exists ? undefined : parseArg(supNode, state),
        base: parseArg(node.child('e'), state),
        limitLocation: limLoc,
      };
    }
    case 'func':
      return {
        kind: 'func',
        name: parseArg(node.child('fName'), state),
        base: parseArg(node.child('e'), state),
      };
    case 'limLow':
      return {
        kind: 'limLow',
        base: parseArg(node.child('e'), state),
        lim: parseArg(node.child('lim'), state),
      };
    case 'limUpp':
      return {
        kind: 'limUpp',
        base: parseArg(node.child('e'), state),
        lim: parseArg(node.child('lim'), state),
      };
    case 'acc': {
      const char = node.path('accPr', 'chr').attr('val') ?? '\u0302';
      return { kind: 'accent', char, base: parseArg(node.child('e'), state) };
    }
    case 'bar': {
      const pos = node.path('barPr', 'pos').attr('val') === 'top' ? 'top' : 'bot';
      return { kind: 'bar', position: pos, base: parseArg(node.child('e'), state) };
    }
    case 'groupChr': {
      const pr = node.child('groupChrPr');
      const char = pr.child('chr').attr('val') ?? '\u23df';
      const pos = pr.child('pos').attr('val') === 'top' ? 'top' : 'bot';
      return { kind: 'groupChr', char, position: pos, base: parseArg(node.child('e'), state) };
    }
    case 'm': {
      const rows = node.children('mr').map((mr) => mr.children('e').map((e) => parseArg(e, state)));
      return { kind: 'matrix', rows };
    }
    case 'eqArr': {
      const rows = node.children('e').map((e) => parseArg(e, state));
      return { kind: 'eqArr', rows };
    }
    case 'box':
      return { kind: 'box', children: parseArg(node.child('e'), state) };
    case 'e':
    case 'num':
    case 'den':
    case 'deg':
    case 'sub':
    case 'sup':
    case 'fName':
    case 'lim':
      return { kind: 'group', children: parseChildren(node, state) };
    default:
      state.unknownTags.push(node.localName);
      return null;
  }
}

export function parseOmml(node: SafeXmlNode): OmmlParseResult {
  const state: ParseState = { unknownTags: [] };
  const parsed = parseNode(node, state) ?? { kind: 'math', children: [] };
  return {
    node: parsed,
    fullyRecognized: state.unknownTags.length === 0,
    unknownTags: state.unknownTags,
  };
}
