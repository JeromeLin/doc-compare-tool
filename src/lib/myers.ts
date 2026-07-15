import type { DiffRow, DocumentBlock, Edit, InlinePart, RichRun, TableRow } from '../types';

type Equals<T> = (left: T, right: T) => boolean;

/** Myers O((N + M)D) shortest-edit-script algorithm. */
export function myersDiff<T>(
  before: T[],
  after: T[],
  equals: Equals<T> = Object.is,
): Edit<T>[] {
  const n = before.length;
  const m = after.length;
  const max = n + m;
  const trace: Map<number, number>[] = [];
  const frontier = new Map<number, number>([[1, 0]]);

  for (let distance = 0; distance <= max; distance += 1) {
    trace.push(new Map(frontier));

    for (let diagonal = -distance; diagonal <= distance; diagonal += 2) {
      const down = frontier.get(diagonal + 1) ?? Number.NEGATIVE_INFINITY;
      const right = frontier.get(diagonal - 1) ?? Number.NEGATIVE_INFINITY;
      let x = diagonal === -distance || (diagonal !== distance && right < down)
        ? Math.max(0, down)
        : Math.max(0, right + 1);
      let y = x - diagonal;

      while (x < n && y < m && equals(before[x], after[y])) {
        x += 1;
        y += 1;
      }

      frontier.set(diagonal, x);
      if (x >= n && y >= m) {
        return backtrack(trace, before, after);
      }
    }
  }

  return [];
}

function backtrack<T>(trace: Map<number, number>[], before: T[], after: T[]): Edit<T>[] {
  let x = before.length;
  let y = after.length;
  const edits: Edit<T>[] = [];

  for (let distance = trace.length - 1; distance >= 0; distance -= 1) {
    const frontier = trace[distance];
    const diagonal = x - y;
    const left = frontier.get(diagonal - 1) ?? Number.NEGATIVE_INFINITY;
    const down = frontier.get(diagonal + 1) ?? Number.NEGATIVE_INFINITY;
    const previousDiagonal = diagonal === -distance || (diagonal !== distance && left < down)
      ? diagonal + 1
      : diagonal - 1;
    const previousX = Math.max(0, frontier.get(previousDiagonal) ?? 0);
    const previousY = previousX - previousDiagonal;

    while (x > previousX && y > previousY) {
      edits.push({ type: 'equal', value: before[x - 1], oldIndex: x - 1, newIndex: y - 1 });
      x -= 1;
      y -= 1;
    }

    if (distance === 0) break;

    if (x === previousX) {
      edits.push({ type: 'insert', value: after[y - 1], newIndex: y - 1 });
      y -= 1;
    } else {
      edits.push({ type: 'delete', value: before[x - 1], oldIndex: x - 1 });
      x -= 1;
    }
  }

  return edits.reverse();
}

function tokenize(text: string): string[] {
  return text.match(/\s+|\p{Script=Han}|[\p{L}\p{N}_]+|[^\s\p{L}\p{N}_]/gu) ?? [];
}

function tokenizeRuns(runs: RichRun[]): RichRun[] {
  return runs.flatMap((run) => tokenize(run.text).map((text) => ({ text, style: run.style })));
}

function cleanComparisonText(text: string): string {
  return text
    .replace(/[\uF0D8•●▪◼]/gu, '')
    .replace(/\d+\s*\/\s*\d+\s*$/u, '')
    .trim();
}

/** Canonical text used for content comparison. Layout whitespace is ignored. */
export function normalizeComparisonText(text: string): string {
  return cleanComparisonText(text).normalize('NFKC').replace(/[\s\u200B-\u200D\uFEFF\u00AD]+/gu, '');
}

export function comparisonTextEqual(left: string, right: string): boolean {
  return normalizeComparisonText(left) === normalizeComparisonText(right);
}

export function tableRowContentKey(row: TableRow): string {
  return [...row.cells]
    .sort((left, right) => left.columnIndex - right.columnIndex)
    .map((cell) => `${cell.columnIndex}:${cell.colSpan ?? 1}:${cell.rowSpan ?? 1}:${normalizeComparisonText(cell.text)}`)
    .join('|');
}

export function blockContentKey(block: DocumentBlock): string {
  if (block.kind === 'table' && block.table) {
    return `table:${block.table.rows.map(tableRowContentKey).join('\n')}`;
  }
  return `text:${normalizeComparisonText(block.text)}`;
}

function isLayoutTable(block: DocumentBlock): boolean {
  if (block.kind !== 'table' || !block.table) return false;
  const hasContentBlocks = block.table.rows.some((row) => row.cells.some((cell) => cell.blocks.length > 0));
  return hasContentBlocks && (block.table.rows.length === 1 || /[\uF0D8•●▪◼]/u.test(block.text));
}

function flattenContentBlocks(blocks: DocumentBlock[]): DocumentBlock[] {
  const result: DocumentBlock[] = [];
  for (const block of blocks) {
    if (isLayoutTable(block)) {
      const cellBlocks = block.table!.rows.flatMap((row) => [...row.cells]
        .sort((left, right) => left.columnIndex - right.columnIndex))
        .flatMap((cell) => cell.blocks);
      result.push(...flattenContentBlocks(cellBlocks));
    }
    else result.push(block);
  }
  return result;
}

function isStandaloneHeading(block: DocumentBlock): boolean {
  const text = normalizeComparisonText(block.text);
  return text.length <= 32 && (block.kind === 'heading'
    || /^第[一二三四五六七八九十百零〇\d]+[章节条]/u.test(text)
    || /^[一二三四五六七八九十百零〇]+、/u.test(text));
}

function startsListSection(block: DocumentBlock): boolean {
  const text = normalizeComparisonText(block.text);
  return /^[（(][一二三四五六七八九十百零〇\d]+[）)]/u.test(text)
    || /^\d+[.、](?!\d)/u.test(text);
}

function endsLogicalParagraph(block: DocumentBlock): boolean {
  const text = cleanComparisonText(block.text);
  if (/[。！？!?；;：:][”’」』】）)]*$/u.test(text)) return true;
  const withoutClosers = text.replace(/[”’」』】）)]+$/u, '');
  return /[^\d.]\.$/u.test(withoutClosers);
}

function appendTextBlock(target: DocumentBlock, block: DocumentBlock): void {
  const previous = target.text.at(-1) ?? '';
  const next = block.text[0] ?? '';
  const separator = /[A-Za-z\d]$/u.test(previous) && /^[A-Za-z\d]/u.test(next) ? ' ' : '';
  if (separator) target.runs.push({ text: separator, style: target.runs.at(-1)?.style });
  target.text += separator + block.text;
  target.runs.push(...(block.runs.length ? block.runs : [{ text: block.text }]));
}

function isComparisonNoise(block: DocumentBlock): boolean {
  const text = normalizeComparisonText(block.text);
  return !text || (/文件密级/u.test(text) && /未经允许禁止外传/u.test(text));
}

function splitComparisonBlock(block: DocumentBlock): DocumentBlock[] {
  const cleaned = cleanComparisonText(block.text);
  if (!cleaned) return [];
  const boundaries = new Set<number>([0, cleaned.length]);
  for (const match of cleaned.matchAll(/\r?\n+/gu)) {
    boundaries.add(match.index);
    boundaries.add(match.index + match[0].length);
  }
  for (const match of cleaned.matchAll(/[（(][一二三四五六七八九十百零〇\d]+[）)]/gu)) {
    if (match.index > 0) boundaries.add(match.index);
  }
  const positions = [...boundaries].sort((left, right) => left - right);
  const pieces: DocumentBlock[] = [];
  for (let index = 0; index < positions.length - 1; index += 1) {
    const text = cleaned.slice(positions[index], positions[index + 1]).replace(/^\s+|\s+$/gu, '');
    if (!text) continue;
    const unchanged = text === block.text;
    pieces.push({
      ...block,
      text,
      runs: unchanged ? [...block.runs] : [{ text, style: block.runs[0]?.style }],
    });
  }
  return pieces;
}

/**
 * Builds content-first comparison units. PDF visual lines are joined, while
 * 1x1 Word layout tables are unwrapped. Real tables remain atomic units.
 */
export function createContentBlocks(blocks: DocumentBlock[]): DocumentBlock[] {
  const result: DocumentBlock[] = [];
  let pending: DocumentBlock | undefined;
  const flush = () => {
    if (pending?.text.trim()) result.push(pending);
    pending = undefined;
  };

  const sources = flattenContentBlocks(blocks).flatMap((block) => (
    block.kind === 'table' && block.table ? [block] : splitComparisonBlock(block)
  ));
  for (const source of sources) {
    if (isComparisonNoise(source)) continue;
    if (source.kind === 'table' && source.table) {
      flush();
      result.push(source);
      continue;
    }
    if (!source.text.trim()) continue;
    if (isStandaloneHeading(source)) {
      flush();
      result.push({ ...source, runs: [...source.runs] });
      continue;
    }
    if (startsListSection(source)) flush();
    if (!pending) pending = { ...source, kind: 'paragraph', runs: [...source.runs] };
    else appendTextBlock(pending, source);
    if (endsLogicalParagraph(source) || source.kind === 'list-item') flush();
  }
  flush();
  return result;
}

export function createInlineDiff(left: DocumentBlock, right: DocumentBlock): [InlinePart[], InlinePart[]] {
  const edits = myersDiff(tokenizeRuns(left.runs), tokenizeRuns(right.runs), (a, b) => (
    /^\s+$/u.test(a.text) && /^\s+$/u.test(b.text)
      ? true : normalizeComparisonText(a.text) === normalizeComparisonText(b.text)
  ));
  const leftParts: InlinePart[] = [];
  const rightParts: InlinePart[] = [];

  for (const edit of edits) {
    if (edit.type !== 'insert') leftParts.push({ ...edit.value, changed: edit.type === 'delete' });
    if (edit.type !== 'delete') rightParts.push({ ...edit.value, changed: edit.type === 'insert' });
  }

  return [mergeParts(leftParts), mergeParts(rightParts)];
}

function mergeParts(parts: InlinePart[]): InlinePart[] {
  return parts.reduce<InlinePart[]>((result, part) => {
    const previous = result.at(-1);
    if (previous?.changed === part.changed && JSON.stringify(previous.style) === JSON.stringify(part.style)) previous.text += part.text;
    else result.push({ ...part });
    return result;
  }, []);
}

export function createAlignedRows(before: DocumentBlock[], after: DocumentBlock[]): DiffRow[] {
  const semanticBefore = createContentBlocks(before);
  const semanticAfter = createContentBlocks(after);
  const edits = myersDiff(semanticBefore, semanticAfter, (a, b) => blockContentKey(a) === blockContentKey(b));
  const rows: DiffRow[] = [];
  let cursor = 0;

  while (cursor < edits.length) {
    const edit = edits[cursor];
    if (edit.type === 'equal') {
      rows.push({
        id: `equal-${edit.oldIndex}-${edit.newIndex}`,
        type: 'equal',
        left: edit.value,
        right: semanticAfter[edit.newIndex ?? 0],
        leftNo: (edit.oldIndex ?? 0) + 1,
        rightNo: (edit.newIndex ?? 0) + 1,
      });
      cursor += 1;
      continue;
    }

    const deletes: Edit<DocumentBlock>[] = [];
    const inserts: Edit<DocumentBlock>[] = [];
    while (cursor < edits.length && edits[cursor].type !== 'equal') {
      const changedEdit = edits[cursor];
      if (changedEdit.type === 'delete') deletes.push(changedEdit);
      else inserts.push(changedEdit);
      cursor += 1;
    }

    const length = Math.max(deletes.length, inserts.length);
    for (let index = 0; index < length; index += 1) {
      const deleted = deletes[index];
      const inserted = inserts[index];
      if (deleted && inserted) {
        const [leftParts, rightParts] = createInlineDiff(deleted.value, inserted.value);
        rows.push({
          id: `modify-${deleted.oldIndex}-${inserted.newIndex}`,
          type: 'modify',
          left: deleted.value,
          right: inserted.value,
          leftNo: (deleted.oldIndex ?? 0) + 1,
          rightNo: (inserted.newIndex ?? 0) + 1,
          leftParts,
          rightParts,
        });
      } else if (deleted) {
        rows.push({
          id: `delete-${deleted.oldIndex}`,
          type: 'delete',
          left: deleted.value,
          leftNo: (deleted.oldIndex ?? 0) + 1,
        });
      } else if (inserted) {
        rows.push({
          id: `insert-${inserted.newIndex}`,
          type: 'insert',
          right: inserted.value,
          rightNo: (inserted.newIndex ?? 0) + 1,
        });
      }
    }
  }

  return rows;
}
