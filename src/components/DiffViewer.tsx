import { useMemo, useRef, useState, type CSSProperties } from 'react';
import { Check, ChevronUp, Columns2, Eye, EyeOff } from 'lucide-react';
import { comparisonTextEqual, createAlignedRows, createInlineDiff, myersDiff, tableRowContentKey } from '../lib/myers';
import type { DiffRow, DocumentBlock, DocumentTable, InlinePart, ParsedDocument, RichRun, TableBorder, TableCell, TableRow, TextStyle } from '../types';

interface Props { left: ParsedDocument; right: ParsedDocument; onReset: () => void }

function FileHeading({ document, side }: { document: ParsedDocument; side: 'left' | 'right' }) {
  return <div className="flex h-10 min-w-0 items-center gap-1.5 px-3 text-xs text-slate-500 first:border-r first:border-slate-200">
    <span className="shrink-0 font-medium">{side === 'left' ? '原始文档:' : '修改后文档:'}</span>
    <strong className="min-w-0 truncate font-semibold text-slate-700" title={document.name}>{document.name}</strong>
  </div>;
}

function textStyle(style?: TextStyle): CSSProperties {
  if (!style) return {};
  return {
    fontWeight: style.bold === true ? 700 : style.bold === false ? 400 : undefined,
    fontStyle: style.italic === true ? 'italic' : style.italic === false ? 'normal' : undefined,
    textDecoration: [style.underline ? 'underline' : '', style.strike ? 'line-through' : ''].filter(Boolean).join(' ') || undefined,
    color: style.color,
    fontSize: style.fontSize ? `${Math.max(8, Math.min(36, style.fontSize))}px` : undefined,
    fontFamily: style.fontFamily,
    verticalAlign: style.verticalAlign,
  };
}

function RichText({ runs }: { runs: RichRun[] }) {
  return <>{runs.map((run, index) => <span style={textStyle(run.style)} key={`${index}-${run.text}`}>{run.text}</span>)}</>;
}

function InlineText({ parts, side }: { parts: InlinePart[]; side: 'left' | 'right' }) {
  return <>{parts.map((part, index) => <span className={part.changed ? (side === 'left' ? 'rounded-sm bg-red-200/80 px-0.5 text-red-800 line-through decoration-1' : 'rounded-sm bg-emerald-200/90 px-0.5 text-emerald-800') : undefined} style={textStyle(part.style)} key={`${index}-${part.text}`}>{part.text}</span>)}</>;
}

function blockStyle(block: DocumentBlock): CSSProperties {
  return {
    textAlign: block.align,
    paddingLeft: block.indent ? `${Math.min(72, block.indent)}px` : undefined,
    fontSize: block.fontSize ? `${Math.max(10, Math.min(32, block.fontSize))}px` : undefined,
  };
}

function ParagraphContent({ block, parts, side, compact = false }: { block: DocumentBlock; parts?: InlinePart[]; side: 'left' | 'right'; compact?: boolean }) {
  const marker = block.kind === 'list-item' ? (block.ordered ? `${block.listIndex ?? 1}.` : '•') : null;
  return <div className={`flex items-start ${compact ? 'min-h-6 px-1 py-1' : 'min-h-10 px-3 py-2.5 sm:px-4'}`} style={blockStyle(block)}>
    {marker && <span className="mr-2 shrink-0 select-none text-slate-500" style={{ marginLeft: `${Math.max(0, (block.level ?? 1) - 1) * 14}px` }}>{marker}</span>}
    <span className="min-w-0 flex-1 whitespace-pre-wrap break-words leading-[1.75]">{parts ? <InlineText parts={parts} side={side} /> : <RichText runs={block.runs} />}</span>
  </div>;
}

function borderValue(border: TableBorder | undefined, fallback = '1px solid #cbd5e1'): string {
  return border ? `${border.width}px ${border.style} ${border.color}` : fallback;
}

function tableRowMap(table: DocumentTable, peer: DocumentTable | undefined, side: 'left' | 'right'): Map<number, number> {
  const result = new Map<number, number>();
  if (!peer) return result;
  const before = side === 'left' ? table.rows : peer.rows;
  const after = side === 'left' ? peer.rows : table.rows;
  const edits = myersDiff(before, after, (left, right) => tableRowContentKey(left) === tableRowContentKey(right));
  let cursor = 0;
  while (cursor < edits.length) {
    const edit = edits[cursor];
    if (edit.type === 'equal') {
      result.set(side === 'left' ? edit.oldIndex! : edit.newIndex!, side === 'left' ? edit.newIndex! : edit.oldIndex!);
      cursor += 1;
      continue;
    }
    const deletes = [] as typeof edits;
    const inserts = [] as typeof edits;
    while (cursor < edits.length && edits[cursor].type !== 'equal') {
      if (edits[cursor].type === 'delete') deletes.push(edits[cursor]); else inserts.push(edits[cursor]);
      cursor += 1;
    }
    for (let index = 0; index < Math.min(deletes.length, inserts.length); index += 1) {
      result.set(side === 'left' ? deletes[index].oldIndex! : inserts[index].newIndex!, side === 'left' ? inserts[index].newIndex! : deletes[index].oldIndex!);
    }
  }
  return result;
}

function findPeerCell(table: DocumentTable | undefined, rowIndex: number | undefined, cell: TableCell): TableCell | undefined {
  return rowIndex === undefined ? undefined : table?.rows[rowIndex]?.cells.find((candidate) => candidate.columnIndex === cell.columnIndex);
}

function CellContent({ cell, peer, side }: { cell: TableCell; peer?: TableCell; side: 'left' | 'right' }) {
  return <>{cell.blocks.map((block, index) => {
    const peerBlock = peer?.blocks[index];
    if (block.kind === 'table' && block.table) return <TableContent block={block} peer={peerBlock} side={side} key={index} />;
    const parts = peerBlock && !comparisonTextEqual(peerBlock.text, block.text)
      ? createInlineDiff(side === 'left' ? block : peerBlock, side === 'left' ? peerBlock : block)[side === 'left' ? 0 : 1]
      : undefined;
    return <ParagraphContent block={block} parts={parts} side={side} compact key={index} />;
  })}</>;
}

function TableContent({ block, peer, side }: { block: DocumentBlock; peer?: DocumentBlock; side: 'left' | 'right' }) {
  const table = block.table!;
  const peerTable = peer?.table;
  const widths = table.columnWidths;
  const peerRows = tableRowMap(table, peerTable, side);
  const totalWidth = widths?.reduce((sum, width) => sum + width, 0) ?? 0;
  const marginStyle: CSSProperties = table.align === 'center' ? { marginInline: 'auto' }
    : table.align === 'right' ? { marginLeft: 'auto' } : {};

  return <div className="w-full overflow-x-auto p-2 sm:p-3">
    <table className="border-collapse bg-white text-[10px] sm:text-[11px]" style={{ width: '100%', maxWidth: table.width ? `${Math.max(240, table.width)}px` : undefined, tableLayout: 'fixed', ...marginStyle }}>
      {widths?.length ? <colgroup>{widths.map((width, index) => <col style={{ width: totalWidth ? `${width / totalWidth * 100}%` : undefined }} key={index} />)}</colgroup> : null}
      <tbody>
        {table.rows.map((row, rowIndex) => <tr style={{ height: row.height ? `${row.height}px` : undefined }} key={rowIndex}>
          {row.cells.map((cell, cellIndex) => {
            const peerCell = findPeerCell(peerTable, peerRows.get(rowIndex), cell);
            const insertedOrDeleted = !peerCell;
            const modified = peerCell && !comparisonTextEqual(peerCell.text, cell.text);
            const background = insertedOrDeleted
              ? side === 'left' ? '#fff0ef' : '#eaf7f0'
              : modified ? side === 'left' ? '#fff8ef' : '#f1f8f5' : cell.background;
            const outer = table.borders;
            const lastRow = rowIndex === table.rows.length - 1;
            const lastColumn = cell.columnIndex + (cell.colSpan ?? 1) >= (widths?.length ?? row.cells.length);
            const style: CSSProperties = {
              width: cell.width ? `${cell.width}px` : undefined,
              minWidth: 48,
              verticalAlign: cell.verticalAlign,
              backgroundColor: background,
              borderTop: borderValue(cell.borders?.top ?? (rowIndex === 0 ? outer?.top : outer?.insideH)),
              borderRight: borderValue(cell.borders?.right ?? (lastColumn ? outer?.right : outer?.insideV)),
              borderBottom: borderValue(cell.borders?.bottom ?? (lastRow ? outer?.bottom : outer?.insideH)),
              borderLeft: borderValue(cell.borders?.left ?? (cell.columnIndex === 0 ? outer?.left : outer?.insideV)),
            };
            return <td className={`relative p-1.5 ${modified ? 'shadow-[inset_0_0_0_1px_rgba(217,144,46,.35)]' : ''}`} colSpan={cell.colSpan} rowSpan={cell.rowSpan} style={style} key={`${cell.columnIndex}-${cellIndex}`}>
              {insertedOrDeleted && <span className={`absolute right-1 top-0.5 text-[8px] font-bold ${side === 'left' ? 'text-red-500' : 'text-emerald-600'}`}>{side === 'left' ? '−' : '+'}</span>}
              <CellContent cell={cell} peer={peerCell} side={side} />
            </td>;
          })}
        </tr>)}
      </tbody>
    </table>
  </div>;
}

function BlockContent({ block, peer, parts, side }: { block: DocumentBlock; peer?: DocumentBlock; parts?: InlinePart[]; side: 'left' | 'right' }) {
  if (block.kind === 'table' && block.table) return <TableContent block={block} peer={peer} side={side} />;
  return <ParagraphContent block={block} parts={parts} side={side} />;
}

function cellTone(type: DiffRow['type']): string {
  if (type === 'insert') return 'bg-emerald-50';
  if (type === 'delete') return 'bg-red-50';
  if (type === 'modify') return 'bg-amber-50';
  return 'bg-white';
}

function DiffCell({ row, side, active }: { row: DiffRow; side: 'left' | 'right'; active: boolean }) {
  const left = side === 'left';
  const block = left ? row.left : row.right;
  const peer = left ? row.right : row.left;
  const parts = left ? row.leftParts : row.rightParts;
  return <div className={`relative min-w-0 ${left ? 'border-r border-slate-200' : ''} ${cellTone(row.type)} ${active ? 'z-[1] ring-2 ring-inset ring-blue-400' : ''}`}>
    {block ? <BlockContent block={block} peer={peer} parts={parts} side={side} /> : <div className="invisible px-3 py-2 text-sm">{peer?.text || '占位'}</div>}
  </div>;
}

export function DiffViewer({ left, right, onReset }: Props) {
  const [showUnchanged, setShowUnchanged] = useState(true);
  const [activeChange, setActiveChange] = useState(0);
  const viewerRef = useRef<HTMLDivElement>(null);
  const rows = useMemo(() => createAlignedRows(left.blocks, right.blocks), [left, right]);
  const changes = useMemo(() => rows.flatMap((row, index) => row.type === 'equal' ? [] : [index]), [rows]);
  const stats = useMemo(() => ({
    added: rows.filter((row) => row.type === 'insert').length,
    deleted: rows.filter((row) => row.type === 'delete').length,
    modified: rows.filter((row) => row.type === 'modify').length,
    unchanged: rows.filter((row) => row.type === 'equal').length,
  }), [rows]);
  const visibleRows = showUnchanged ? rows : rows.filter((row) => row.type !== 'equal');
  const identical = changes.length === 0;
  const currentChange = Math.min(activeChange, Math.max(0, changes.length - 1));

  const goToChange = (direction: 1 | -1) => {
    if (!changes.length) return;
    const next = Math.max(0, Math.min(changes.length - 1, currentChange + direction));
    if (next === currentChange) return;
    setActiveChange(next);
    viewerRef.current?.querySelector(`[data-row-id="${rows[changes[next]].id}"]`)?.scrollIntoView({ behavior: 'smooth', block: 'center' });
  };

  return <section id="results" className="my-12 scroll-mt-24 sm:my-16">
    <div className="mb-5 flex flex-col items-start justify-between gap-4 sm:flex-row sm:items-end">
      <div><div className="inline-flex items-center gap-1.5 text-xs font-semibold tracking-[.08em] text-[#0a8f82]"><Columns2 size={15} />比对结果 · 富文本视图</div><h2 className="mt-2 text-2xl font-bold tracking-tight">{identical ? '两份文档内容一致' : `发现 ${changes.length} 处差异`}</h2></div>
      <div className="flex w-full items-center justify-end gap-4 sm:w-auto">
        <button className="rounded-lg border border-slate-200 bg-white px-4 py-2 text-xs font-semibold transition hover:border-slate-300" type="button" onClick={onReset}>重新比对</button>
      </div>
    </div>

    <div className="flex h-[min(78vh,820px)] min-h-[540px] flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-[0_12px_35px_rgba(30,39,39,.055)]">
      <div className="flex min-h-[54px] shrink-0 flex-wrap items-center justify-between gap-3 border-b border-slate-200 bg-white px-4 py-2.5">
        <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-xs">
          {[['修改', stats.modified, 'bg-amber-500'], ['新增', stats.added, 'bg-emerald-500'], ['删除', stats.deleted, 'bg-red-500'], ['未变化', stats.unchanged, 'bg-slate-400']].map(([label, value, color]) => <span className="inline-flex items-center gap-1.5 text-slate-600" key={label}><i className={`size-2.5 rounded-full ${color}`} /><span>{label}:</span><strong className="font-semibold text-slate-800">{value}</strong></span>)}
        </div>
        <div className="ml-auto flex items-center gap-2">
          <button className="hidden items-center gap-1.5 text-[11px] text-slate-600 transition hover:text-[#0a8f82] sm:inline-flex" type="button" onClick={() => setShowUnchanged((value) => !value)}>{showUnchanged ? <EyeOff size={14} /> : <Eye size={14} />}{showUnchanged ? '隐藏相同内容' : '显示相同内容'}</button>
          <span className="hidden h-5 w-px bg-slate-200 sm:block" />
          <button className="rounded border border-slate-300 px-3 py-1 text-xs text-slate-600 transition hover:bg-slate-50 disabled:cursor-not-allowed disabled:opacity-40" type="button" disabled={identical || currentChange <= 0} onClick={() => goToChange(-1)}>◀ 上一处</button>
          <span className="min-w-[72px] text-center text-xs tabular-nums text-slate-500">第 {changes.length ? currentChange + 1 : 0}/{changes.length} 处</span>
          <button className="rounded border border-slate-300 px-3 py-1 text-xs text-slate-600 transition hover:bg-slate-50 disabled:cursor-not-allowed disabled:opacity-40" type="button" disabled={identical || currentChange >= changes.length - 1} onClick={() => goToChange(1)}>下一处 ▶</button>
        </div>
      </div>
      <div className="grid shrink-0 grid-cols-2 border-b border-slate-200 bg-slate-100"><FileHeading document={left} side="left" /><FileHeading document={right} side="right" /></div>
      <div className="diff-scrollbar min-h-0 flex-1 overflow-auto scroll-smooth" ref={viewerRef}>
        {identical && <div className="flex items-center justify-center gap-2 border-b border-emerald-100 bg-emerald-50 px-3 py-2.5 text-[11px] text-emerald-800"><Check size={17} />所有可提取的文本内容完全一致</div>}
        {visibleRows.map((row) => {
          const active = changes.length > 0 && rows[changes[currentChange]]?.id === row.id;
          return <div className="grid grid-cols-2 border-b border-slate-100 last:border-b-0" data-row-id={row.id} key={row.id}><DiffCell row={row} side="left" active={active} /><DiffCell row={row} side="right" active={active} /></div>;
        })}
        {!showUnchanged && !visibleRows.length && <div className="px-5 py-16 text-center text-xs text-slate-400">没有差异内容</div>}
      </div>
      <div className="flex h-11 min-w-[720px] items-center justify-between border-t border-slate-200 bg-slate-50/80 px-[18px] text-[9px] text-slate-400"><span>基于 Myers 最短编辑路径算法 · 内容优先，忽略版式差异</span><button className="flex items-center gap-1 text-slate-600 hover:text-[#0a8f82]" type="button" onClick={() => viewerRef.current?.scrollTo({ top: 0, behavior: 'smooth' })}>返回顶部 <ChevronUp size={14} /></button></div>
    </div>
  </section>;
}
