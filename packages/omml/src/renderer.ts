/**
 * Native Presentation MathML DOM renderer for OmmlNode ASTs.
 */

import type { OmmlNode } from './parser';

const MATH_NS = 'http://www.w3.org/1998/Math/MathML';
const OPERATORS = new Set(['=', '+', '-', '−', '*', '/', '×', '÷', '±', '<', '>', '≤', '≥', ',', ';', ':', '∑', '∫', '∏']);

function mathEl(tag: string, text?: string): Element {
  const el = document.createElementNS(MATH_NS, tag);
  if (text !== undefined) el.textContent = text;
  return el;
}

function wrapRow(nodes: OmmlNode[]): Element {
  if (nodes.length === 1) {
    return renderOmmlNode(nodes[0]);
  }
  const mrow = mathEl('mrow');
  for (const n of nodes) {
    mrow.appendChild(renderOmmlNode(n));
  }
  return mrow;
}

export function renderOmmlNode(node: OmmlNode): Element {
  switch (node.kind) {
    case 'mathPara': {
      const m = mathEl('math');
      m.setAttribute('display', 'block');
      for (const child of node.children) {
        m.appendChild(renderOmmlNode(child));
      }
      return m;
    }
    case 'math': {
      const m = mathEl('math');
      for (const child of node.children) {
        m.appendChild(renderOmmlNode(child));
      }
      return m;
    }
    case 'run': {
      const trimmed = node.text.trim();
      if (/^\d+(\.\d+)?$/.test(trimmed)) {
        return mathEl('mn', trimmed);
      }
      if (trimmed.length === 1 && OPERATORS.has(trimmed)) {
        return mathEl('mo', trimmed);
      }
      const mi = mathEl(node.italic === false ? 'mtext' : 'mi', node.text);
      if (node.bold && node.italic) mi.setAttribute('mathvariant', 'bold-italic');
      else if (node.bold) mi.setAttribute('mathvariant', 'bold');
      else if (node.italic === false && mi.localName === 'mi') mi.setAttribute('mathvariant', 'normal');
      if (node.color) mi.setAttribute('mathcolor', node.color);
      return mi;
    }
    case 'fraction': {
      const mfrac = mathEl('mfrac');
      if (node.barHidden) mfrac.setAttribute('linethickness', '0');
      mfrac.appendChild(wrapRow(node.num));
      mfrac.appendChild(wrapRow(node.den));
      return mfrac;
    }
    case 'radical': {
      if (node.hideDegree || !node.degree || node.degree.length === 0) {
        const msqrt = mathEl('msqrt');
        for (const c of node.base) msqrt.appendChild(renderOmmlNode(c));
        return msqrt;
      }
      const mroot = mathEl('mroot');
      mroot.appendChild(wrapRow(node.base));
      mroot.appendChild(wrapRow(node.degree));
      return mroot;
    }
    case 'superscript': {
      const msup = mathEl('msup');
      msup.appendChild(wrapRow(node.base));
      msup.appendChild(wrapRow(node.sup));
      return msup;
    }
    case 'subscript': {
      const msub = mathEl('msub');
      msub.appendChild(wrapRow(node.base));
      msub.appendChild(wrapRow(node.sub));
      return msub;
    }
    case 'subSup': {
      const msubsup = mathEl('msubsup');
      msubsup.appendChild(wrapRow(node.base));
      msubsup.appendChild(wrapRow(node.sub));
      msubsup.appendChild(wrapRow(node.sup));
      return msubsup;
    }
    case 'preSubSup': {
      const mm = mathEl('mmultiscripts');
      mm.appendChild(wrapRow(node.base));
      mm.appendChild(mathEl('mprescripts'));
      mm.appendChild(node.sub.length ? wrapRow(node.sub) : mathEl('none'));
      mm.appendChild(node.sup.length ? wrapRow(node.sup) : mathEl('none'));
      return mm;
    }
    case 'delimiter': {
      const mrow = mathEl('mrow');
      if (node.beginChar) mrow.appendChild(mathEl('mo', node.beginChar));
      node.children.forEach((arg, idx) => {
        if (idx > 0 && node.sepChar) {
          mrow.appendChild(mathEl('mo', node.sepChar));
        }
        for (const c of arg) mrow.appendChild(renderOmmlNode(c));
      });
      if (node.endChar) mrow.appendChild(mathEl('mo', node.endChar));
      return mrow;
    }
    case 'nary': {
      const mrow = mathEl('mrow');
      const op = mathEl('mo', node.char);
      const useOverUnder = node.limitLocation !== 'subSup';
      if (node.sub && node.sup) {
        const holder = mathEl(useOverUnder ? 'munderover' : 'msubsup');
        holder.appendChild(op);
        holder.appendChild(wrapRow(node.sub));
        holder.appendChild(wrapRow(node.sup));
        mrow.appendChild(holder);
      } else if (node.sub) {
        const holder = mathEl(useOverUnder ? 'munder' : 'msub');
        holder.appendChild(op);
        holder.appendChild(wrapRow(node.sub));
        mrow.appendChild(holder);
      } else if (node.sup) {
        const holder = mathEl(useOverUnder ? 'mover' : 'msup');
        holder.appendChild(op);
        holder.appendChild(wrapRow(node.sup));
        mrow.appendChild(holder);
      } else {
        mrow.appendChild(op);
      }
      for (const c of node.base) mrow.appendChild(renderOmmlNode(c));
      return mrow;
    }
    case 'func': {
      const mrow = mathEl('mrow');
      for (const c of node.name) mrow.appendChild(renderOmmlNode(c));
      mrow.appendChild(mathEl('mo', '\u2061'));
      mrow.appendChild(wrapRow(node.base));
      return mrow;
    }
    case 'limLow': {
      const munder = mathEl('munder');
      munder.appendChild(wrapRow(node.base));
      munder.appendChild(wrapRow(node.lim));
      return munder;
    }
    case 'limUpp': {
      const mover = mathEl('mover');
      mover.appendChild(wrapRow(node.base));
      mover.appendChild(wrapRow(node.lim));
      return mover;
    }
    case 'accent': {
      const mover = mathEl('mover');
      mover.setAttribute('accent', 'true');
      mover.appendChild(wrapRow(node.base));
      mover.appendChild(mathEl('mo', node.char));
      return mover;
    }
    case 'bar': {
      const el = mathEl(node.position === 'top' ? 'mover' : 'munder');
      el.appendChild(wrapRow(node.base));
      el.appendChild(mathEl('mo', node.position === 'top' ? '\u00af' : '_'));
      return el;
    }
    case 'groupChr': {
      const el = mathEl(node.position === 'top' ? 'mover' : 'munder');
      el.appendChild(wrapRow(node.base));
      el.appendChild(mathEl('mo', node.char));
      return el;
    }
    case 'matrix': {
      const mtable = mathEl('mtable');
      for (const row of node.rows) {
        const mtr = mathEl('mtr');
        for (const cell of row) {
          const mtd = mathEl('mtd');
          for (const c of cell) mtd.appendChild(renderOmmlNode(c));
          mtr.appendChild(mtd);
        }
        mtable.appendChild(mtr);
      }
      return mtable;
    }
    case 'eqArr': {
      const mtable = mathEl('mtable');
      for (const row of node.rows) {
        const mtr = mathEl('mtr');
        const mtd = mathEl('mtd');
        for (const c of row) mtd.appendChild(renderOmmlNode(c));
        mtr.appendChild(mtd);
        mtable.appendChild(mtr);
      }
      return mtable;
    }
    case 'box':
    case 'group':
      return wrapRow(node.children);
  }
}

export function renderOmmlToMathElement(node: OmmlNode): HTMLElement {
  const rendered = renderOmmlNode(node);
  if (rendered.localName === 'math') {
    if (node.kind === 'mathPara') {
      const wrapper = document.createElement('div');
      wrapper.className = 'ooxml-math-para';
      wrapper.style.textAlign =
        node.justification === 'left'
          ? 'left'
          : node.justification === 'right'
            ? 'right'
            : 'center';
      wrapper.style.margin = '0.5em 0';
      wrapper.appendChild(rendered);
      return wrapper;
    }
    return rendered as unknown as HTMLElement;
  }
  const m = mathEl('math');
  m.appendChild(rendered);
  return m as unknown as HTMLElement;
}
