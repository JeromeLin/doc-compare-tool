import { useMemo, useState } from 'react';
import { ArrowLeftRight, LockKeyhole, ScanSearch, ShieldCheck, Sparkles } from 'lucide-react';
import { DiffViewer } from './components/DiffViewer';
import { FileDropzone } from './components/FileDropzone';
import { parseDocument } from './lib/parser';
import type { DocumentBlock, ParsedDocument, RichRun } from './types';

type Side = 'left' | 'right';

function block(text: string, options: Partial<DocumentBlock> = {}, runs?: RichRun[]): DocumentBlock {
  return { text, runs: runs ?? [{ text }], kind: 'paragraph', ...options };
}

function tableBlock(rows: string[][]): DocumentBlock {
  const tableRows = rows.map((row, rowIndex) => ({
    isHeader: rowIndex === 0,
    cells: row.map((text, columnIndex) => {
      const runs: RichRun[] = [{ text, style: rowIndex === 0 ? { bold: true, color: '#134e4a' } : undefined }];
      return {
        text,
        columnIndex,
        background: rowIndex === 0 ? '#ccfbf1' : columnIndex === 2 ? '#f8fafc' : undefined,
        verticalAlign: 'middle' as const,
        blocks: [block(text, {}, runs)],
      };
    }),
  }));
  const text = rows.map((row) => row.join('\t')).join('\n');
  return {
    text, runs: [{ text }], kind: 'table',
    table: { rows: tableRows, columnWidths: [180, 120, 120], width: 420, align: 'center' },
  };
}

const sampleLeft: ParsedDocument = {
  name: '产品需求说明书_v1.docx', kind: 'docx', size: 184320,
  blocks: [
    block('产品需求说明书', { kind: 'heading', level: 1, align: 'center', fontSize: 24 }, [{ text: '产品需求说明书', style: { bold: true, fontSize: 24 } }]),
    block('一、项目背景', { kind: 'heading', level: 2, fontSize: 18 }, [{ text: '一、项目背景', style: { bold: true } }]),
    block('本项目旨在为企业用户提供高效、安全的文档协作服务。'),
    block('二、核心功能', { kind: 'heading', level: 2, fontSize: 18 }, [{ text: '二、核心功能', style: { bold: true } }]),
    block('支持 Word 和 PDF 文档在线预览。', { kind: 'list-item', ordered: true, listIndex: 1, level: 1 }),
    block('单个文件大小限制为 20 MB。', { kind: 'list-item', ordered: true, listIndex: 2, level: 1 }),
    block('系统应在 5 秒内完成文档解析。', { kind: 'list-item', ordered: true, listIndex: 3, level: 1 }),
    tableBlock([['功能模块', '负责人', '优先级'], ['文档预览', '张明', 'P0'], ['版本比对', '李华', 'P1']]),
    block('三、交付计划', { kind: 'heading', level: 2, fontSize: 18 }, [{ text: '三、交付计划', style: { bold: true } }]),
    block('第一阶段计划于 2026 年 8 月 10 日上线。'),
    block('项目预算为人民币 100 万元。', {}, [{ text: '项目预算为人民币 ' }, { text: '100 万元', style: { bold: true, color: '#b45309' } }, { text: '。' }]),
    block('所有文档数据将加密存储在云端服务器。', {}, [{ text: '所有文档数据将' }, { text: '加密存储', style: { bold: true } }, { text: '在云端服务器。' }]),
  ],
};

const sampleRight: ParsedDocument = {
  name: '产品需求说明书_v2.pdf', kind: 'pdf', size: 236544, pageCount: 3,
  blocks: [
    block('产品需求说明书', { kind: 'heading', level: 1, align: 'center', fontSize: 24 }, [{ text: '产品需求说明书', style: { bold: true, fontSize: 24 } }]),
    block('一、项目背景', { kind: 'heading', level: 2, fontSize: 18 }, [{ text: '一、项目背景', style: { bold: true } }]),
    block('本项目旨在为企业用户提供高效、安全、智能的文档协作服务。'),
    block('二、核心功能', { kind: 'heading', level: 2, fontSize: 18 }, [{ text: '二、核心功能', style: { bold: true } }]),
    block('支持 Word、PDF 和 TXT 文档在线预览。', { kind: 'list-item', ordered: true, listIndex: 1, level: 1 }),
    block('单个文件大小限制为 30 MB。', { kind: 'list-item', ordered: true, listIndex: 2, level: 1 }),
    block('系统应在 3 秒内完成文档解析。', { kind: 'list-item', ordered: true, listIndex: 3, level: 1 }),
    block('支持文档历史版本一键回溯。', { kind: 'list-item', ordered: true, listIndex: 4, level: 1 }),
    tableBlock([['功能模块', '负责人', '优先级'], ['文档预览', '张明', 'P0'], ['版本比对', '王芳', 'P0'], ['历史回溯', '李华', 'P1']]),
    block('三、交付计划', { kind: 'heading', level: 2, fontSize: 18 }, [{ text: '三、交付计划', style: { bold: true } }]),
    block('第一阶段计划于 2026 年 8 月 20 日上线。'),
    block('项目预算为人民币 120 万元。', {}, [{ text: '项目预算为人民币 ' }, { text: '120 万元', style: { bold: true, color: '#047857' } }, { text: '。' }]),
  ],
};

export default function App() {
  const [left, setLeft] = useState<ParsedDocument | null>(null);
  const [right, setRight] = useState<ParsedDocument | null>(null);
  const [loading, setLoading] = useState<Side | null>(null);
  const [errors, setErrors] = useState<Partial<Record<Side, string>>>({});
  const [showResults, setShowResults] = useState(false);
  const canCompare = Boolean(left && right && !loading);
  const totalBlocks = useMemo(() => (left?.blocks.length ?? 0) + (right?.blocks.length ?? 0), [left, right]);

  const loadFile = async (side: Side, file: File) => {
    setLoading(side); setErrors((value) => ({ ...value, [side]: undefined })); setShowResults(false);
    try {
      const parsed = await parseDocument(file);
      if (side === 'left') setLeft(parsed); else setRight(parsed);
    } catch (error) {
      setErrors((value) => ({ ...value, [side]: error instanceof Error ? error.message : '文档解析失败，请重试' }));
    } finally { setLoading(null); }
  };
  const clearFile = (side: Side) => {
    if (side === 'left') setLeft(null); else setRight(null);
    setShowResults(false); setErrors((value) => ({ ...value, [side]: undefined }));
  };
  const revealResults = () => requestAnimationFrame(() => document.querySelector('#results')?.scrollIntoView({ behavior: 'smooth' }));
  const useSample = () => { setLeft(sampleLeft); setRight(sampleRight); setErrors({}); setShowResults(true); revealResults(); };
  const compare = () => { if (canCompare) { setShowResults(true); revealResults(); } };
  const swap = () => { setLeft(right); setRight(left); setShowResults(false); };

  return (
    <div className="min-h-screen bg-[#f7f8f8] text-[#20252b] [background-image:radial-gradient(circle_at_50%_-20%,rgba(10,143,130,.09),transparent_35%)]">
      <header className="sticky top-0 z-30 flex h-[70px] items-center justify-between border-b border-slate-200/80 bg-white/90 px-5 backdrop-blur-xl lg:px-[max(28px,calc((100vw-1240px)/2))]">
        <a className="flex items-center gap-2.5 text-xl font-bold tracking-[.04em] text-[#20252b] no-underline" href="#top">
          <span className="grid size-9 place-items-center rounded-[10px_4px_10px_4px] bg-[#0a8f82] text-white shadow-[0_7px_18px_rgba(10,143,130,.2)]"><ScanSearch size={22} /></span>
          <span>文鉴</span><small className="border-l border-slate-200 pl-2.5 text-[9px] font-semibold tracking-[.18em] text-slate-400">DOC DIFF</small>
        </a>
        <span className="hidden items-center gap-1.5 rounded-full border border-emerald-100 bg-emerald-50 px-3 py-1.5 text-xs text-emerald-800 sm:inline-flex"><LockKeyhole size={14} />文件仅在本地处理</span>
      </header>

      <main id="top" className="mx-auto w-[min(1240px,calc(100%-28px))] sm:w-[min(1240px,calc(100%-48px))]">
        <section className="px-2 pb-9 pt-14 text-center sm:pb-11 sm:pt-[72px]">
          <div className="inline-flex items-center gap-1.5 rounded-full bg-[#e8f5f2] px-3 py-1.5 text-xs font-semibold tracking-[.08em] text-[#0a8f82]"><Sparkles size={14} />精准识别每一处改动</div>
          <h1 className="my-5 text-[clamp(36px,4.5vw,56px)] font-bold leading-[1.15] tracking-[-.045em]">让文档差异，<span className="text-[#0a8f82]">一目了然</span></h1>
          <p className="text-[13px] leading-8 text-slate-500 sm:text-[15px]">上传两个版本的 Word 或 PDF 文档，快速定位新增、删除与修改内容。<br className="hidden sm:block" />保留标题、列表、字重与字号，让比对结果更接近原始文档。</p>
        </section>

        <section className="overflow-hidden rounded-2xl border border-slate-200 bg-white/95 shadow-[0_20px_50px_rgba(25,38,36,.07)]">
          <div className="grid items-center gap-4 p-5 md:grid-cols-[1fr_42px_1fr] md:gap-[18px] md:p-7">
            <FileDropzone label="原始文档" hint="旧版本 / 基准版本" document={left} loading={loading === 'left'} error={errors.left} onFile={(file) => loadFile('left', file)} onClear={() => clearFile('left')} />
            <button className="mx-auto grid size-[38px] rotate-90 place-items-center rounded-full border border-slate-200 bg-white text-slate-400 transition hover:border-teal-300 hover:text-[#0a8f82] disabled:opacity-40 md:mt-7 md:rotate-0 md:hover:rotate-180" type="button" title="交换文档" disabled={!left && !right} onClick={swap}><ArrowLeftRight size={18} /></button>
            <FileDropzone label="修订文档" hint="新版本 / 待比对版本" document={right} loading={loading === 'right'} error={errors.right} onFile={(file) => loadFile('right', file)} onClear={() => clearFile('right')} />
          </div>
          <div className="flex min-h-[72px] flex-col gap-3 border-t border-slate-100 bg-slate-50/60 px-5 py-3.5 sm:flex-row sm:items-center sm:justify-between md:px-7">
            <div className="hidden items-center gap-2 text-[11px] text-slate-500 sm:flex"><ShieldCheck size={17} className="text-[#0a8f82]" />文档不会离开您的浏览器</div>
            <div className="flex items-center justify-between gap-4 sm:justify-end">
              <button className="text-xs text-slate-600 transition hover:text-[#0a8f82]" type="button" onClick={useSample}>查看富文本示例</button>
              <button className="inline-flex min-w-[142px] items-center justify-center gap-2 rounded-lg bg-[#0a8f82] px-5 py-3 text-[13px] font-semibold text-white shadow-[0_7px_17px_rgba(10,143,130,.18)] transition hover:-translate-y-px hover:bg-[#08776d] disabled:cursor-not-allowed disabled:bg-slate-300 disabled:shadow-none" type="button" disabled={!canCompare} onClick={compare}><ScanSearch size={18} />开始比对</button>
            </div>
          </div>
        </section>

        {showResults && left && right ? <DiffViewer left={left} right={right} onReset={() => setShowResults(false)} /> : (
          <section className="mb-[70px] mt-8 grid md:grid-cols-3">
            {[
              ['01', '格式兼容', '支持 DOCX 与文本型 PDF 跨格式比对'],
              ['02', '样式还原', '保留标题、列表、字号、字重和文字装饰'],
              ['03', '本地安全', '浏览器内完成解析，文件不上传'],
            ].map(([number, title, text], index) => <div className="relative border-b border-slate-200 py-5 pl-16 pr-7 md:border-b-0 md:border-r md:last:border-r-0" key={number}><span className="absolute left-7 top-[22px] text-[10px] tracking-widest text-slate-400">{number}</span><strong className="block text-xs">{title}</strong><p className="mt-1.5 text-[10px] text-slate-400">{text}</p></div>)}
          </section>
        )}
        {showResults && totalBlocks > 3000 && <p className="mb-12 text-center text-[11px] text-slate-500">文档内容较多，首次渲染可能需要一些时间。</p>}
      </main>
      <footer className="border-t border-slate-200 px-5 py-6 text-center text-[10px] tracking-[.05em] text-slate-400">文鉴 · 专注于清晰、可靠的文档比对</footer>
    </div>
  );
}
