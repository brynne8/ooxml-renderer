/**
 * Format-pure pagination decision kernel ported from docx-renderer:
 *   - src/rendering/pagination/model/break-decision.ts
 *   - src/rendering/pagination/model/keep-with-next.ts
 *   - src/rendering/pagination/model/parity-blank.ts
 */

export type OverflowKind = 'none' | 'self' | 'full' | 'partial';
export type RenderAction = 'continue' | 'break' | 'break-after-current';
export type PageParity = 'odd' | 'even';
export type SectionBreakKind = 'continuous' | 'nextPage' | 'evenPage' | 'oddPage' | 'nextColumn';

export interface BreakDecision {
  action: RenderAction;
  markPosition: boolean;
  markStartBreak: boolean;
  undraw: boolean;
}

export interface PaginationBlockDescriptor {
  isTable?: boolean;
  isCell?: boolean;
  tableHasSplitPrefix?: boolean;
  tableHasBreak?: boolean;
  hasCharacterBreak?: boolean;
  keepWithNext?: boolean;
  pageBreakBefore?: boolean;
}

const BREAKING_OVERFLOWS = new Set<OverflowKind>(['self', 'full', 'partial']);

/** Decide how the pagination loop should respond to one measured block. */
export function decideBreakAction(args: {
  overflow: OverflowKind;
  block: PaginationBlockDescriptor;
  isFirstPageElement: boolean;
}): BreakDecision {
  const { overflow, block, isFirstPageElement } = args;
  const breaking = BREAKING_OVERFLOWS.has(overflow);
  const tableHasBreak = Boolean(block.isTable && block.tableHasBreak);

  const decision: BreakDecision = {
    action: 'continue',
    markPosition: false,
    markStartBreak: false,
    undraw: false,
  };

  if (
    isFirstPageElement &&
    breaking &&
    !tableHasBreak &&
    !(overflow === 'partial' && block.hasCharacterBreak)
  ) {
    decision.action = 'break-after-current';
  } else if (breaking) {
    decision.markPosition = true;
    decision.markStartBreak = overflow === 'self';
    decision.undraw = overflow === 'self' || (overflow === 'full' && !block.isCell);
    decision.action = 'break';
  }

  if (tableHasBreak && !block.tableHasSplitPrefix) {
    decision.undraw = true;
  }
  if (block.isCell) {
    decision.action = 'continue';
  }
  return decision;
}

/**
 * Walk backward over consecutive keepWithNext paragraphs so headings travel with
 * the block that follows them. Never returns below 0 so pagination always advances.
 */
export function keepWithNextRunStart(
  blocks: readonly PaginationBlockDescriptor[],
  index: number,
): number {
  let start = index;
  while (start > 0 && blocks[start - 1]?.keepWithNext) {
    start -= 1;
  }
  return start;
}

/** Determine the required physical sheet parity for a section's opening page. */
export function requiredFirstPageParity(params: {
  sectionType?: SectionBreakKind;
  evenAndOddHeaders?: boolean;
  pageNumberStart?: number;
}): PageParity | null {
  if (params.sectionType === 'evenPage') return 'even';
  if (params.sectionType === 'oddPage') return 'odd';
  if (params.evenAndOddHeaders && params.pageNumberStart !== undefined) {
    return params.pageNumberStart % 2 === 0 ? 'even' : 'odd';
  }
  return null;
}

/** True when a 1-based physical page number needs a blank parity filler inserted before it. */
export function needsParityBlankPage(
  physicalPageNumber: number,
  requiredParity: PageParity | null,
): boolean {
  if (!requiredParity) return false;
  const actual: PageParity = physicalPageNumber % 2 === 0 ? 'even' : 'odd';
  return actual !== requiredParity;
}

/**
 * Only a leading header block with data rows after it is repeated across page splits.
 * Ported directly from docx-renderer (src/rendering/pagination/model/repeating-table-headers.ts).
 */
export function repeatingTableHeaderCount(rows: readonly { isHeader?: boolean }[]): number {
  let count = 0;
  while (count < rows.length && rows[count]?.isHeader) count += 1;
  return count === rows.length ? 0 : count;
}
