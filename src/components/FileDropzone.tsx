import { useRef, useState, type ChangeEvent, type DragEvent } from 'react';
import { FileText, LoaderCircle, RefreshCw, UploadCloud, X } from 'lucide-react';
import type { ParsedDocument } from '../types';

interface Props {
  label: string; hint: string; document: ParsedDocument | null; loading: boolean; error?: string;
  onFile: (file: File) => void; onClear: () => void;
}

function formatSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
}

export function FileDropzone({ label, hint, document, loading, error, onFile, onClear }: Props) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);
  const tableCount = document?.blocks.filter((block) => block.kind === 'table').length ?? 0;
  const choose = (event: ChangeEvent<HTMLInputElement>) => { const file = event.target.files?.[0]; if (file) onFile(file); event.target.value = ''; };
  const drop = (event: DragEvent<HTMLDivElement>) => { event.preventDefault(); setDragging(false); if (event.dataTransfer.files[0]) onFile(event.dataTransfer.files[0]); };

  return <section className="min-w-0">
    <div className="mb-3 flex items-baseline justify-between px-0.5"><span className="text-sm font-bold">{label}</span><span className="text-[11px] text-slate-400">{hint}</span></div>
    <input ref={inputRef} type="file" accept=".docx,.pdf,application/pdf,application/vnd.openxmlformats-officedocument.wordprocessingml.document" onChange={choose} hidden />
    {document ? (
      <div className="flex h-[140px] items-center gap-3 rounded-xl border border-emerald-100 bg-emerald-50/40 p-4 sm:h-[148px] sm:p-5">
        <div className={`relative grid h-[54px] w-12 shrink-0 place-items-center rounded-md ${document.kind === 'pdf' ? 'bg-red-100 text-red-700' : 'bg-teal-100 text-teal-800'}`}><FileText size={22} /><small className="absolute bottom-0.5 right-1 text-[8px] font-bold">{document.kind === 'pdf' ? 'PDF' : 'W'}</small></div>
        <div className="min-w-0 flex-1"><strong className="block truncate text-[13px]" title={document.name}>{document.name}</strong><span className="mt-1.5 block text-[10px] text-slate-500">{formatSize(document.size)} · {document.blocks.length} 个内容块{tableCount ? ` · ${tableCount} 个表格` : ''}{document.pageCount ? ` · ${document.pageCount} 页` : ''}</span></div>
        <button className="grid size-8 place-items-center rounded-lg text-slate-400 transition hover:bg-white hover:text-slate-700" type="button" title="重新选择" onClick={() => inputRef.current?.click()}><RefreshCw size={17} /></button>
        <button className="grid size-8 place-items-center rounded-lg text-slate-400 transition hover:bg-white hover:text-slate-700" type="button" title="移除文件" onClick={onClear}><X size={18} /></button>
      </div>
    ) : (
      <div className={`flex h-[140px] cursor-pointer items-center justify-center gap-4 rounded-xl border border-dashed p-5 transition sm:h-[148px] ${error ? 'border-red-300 bg-red-50/50' : dragging ? 'border-[#0a8f82] bg-teal-50 -translate-y-px' : 'border-slate-300 bg-slate-50/60 hover:-translate-y-px hover:border-[#0a8f82] hover:bg-teal-50/40'}`} role="button" tabIndex={0} onClick={() => !loading && inputRef.current?.click()} onKeyDown={(event) => { if (event.key === 'Enter' || event.key === ' ') inputRef.current?.click(); }} onDragEnter={(event) => { event.preventDefault(); setDragging(true); }} onDragOver={(event) => event.preventDefault()} onDragLeave={() => setDragging(false)} onDrop={drop}>
        <div className="grid size-12 shrink-0 place-items-center rounded-xl border border-slate-200 bg-white text-[#0a8f82] shadow-sm">{loading ? <LoaderCircle className="animate-spin" size={25} /> : <UploadCloud size={25} />}</div>
        <div><strong className="block text-[13px] font-semibold">{loading ? '正在解析文档样式…' : '拖放文件到这里，或点击选择'}</strong><p className={`mt-1.5 text-[11px] ${error ? 'text-red-600' : 'text-slate-400'}`}>{error || '支持 DOCX、PDF，单个文件不超过 30 MB'}</p></div>
      </div>
    )}
  </section>;
}
