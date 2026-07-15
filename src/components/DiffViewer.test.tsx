// @vitest-environment happy-dom

import { createRoot } from 'react-dom/client';
import { flushSync } from 'react-dom';
import { afterEach, describe, expect, it } from 'vitest';
import { DiffViewer } from './DiffViewer';
import type { DocumentBlock, ParsedDocument } from '../types';

function tableBlock(value: string): DocumentBlock {
  const paragraph = (text: string): DocumentBlock => ({ text, runs: [{ text }], kind: 'paragraph' });
  const rows = [
    {
      isHeader: true,
      cells: [
        { text: '项目', blocks: [paragraph('项目')], columnIndex: 0, colSpan: 2, background: '#D9EAF7' },
        { text: '总价', blocks: [paragraph('总价')], columnIndex: 2, rowSpan: 2 },
      ],
    },
    {
      cells: [
        { text: '设计', blocks: [paragraph('设计')], columnIndex: 0 },
        { text: value, blocks: [paragraph(value)], columnIndex: 1 },
      ],
    },
  ];
  const text = rows.map((row) => row.cells.map((cell) => cell.text).join('\t')).join('\n');
  return { text, runs: [{ text }], kind: 'table', table: { rows, columnWidths: [120, 120, 120] } };
}

const containers: HTMLDivElement[] = [];
afterEach(() => containers.splice(0).forEach((container) => container.remove()));

describe('DiffViewer tables', () => {
  it('renders real aligned tables with merged cells on both sides', () => {
    const left: ParsedDocument = { name: 'before.docx', kind: 'docx', size: 1, blocks: [tableBlock('开发')] };
    const right: ParsedDocument = { name: 'after.docx', kind: 'docx', size: 1, blocks: [tableBlock('研发')] };
    const container = document.createElement('div');
    containers.push(container);
    document.body.append(container);
    const root = createRoot(container);
    flushSync(() => root.render(<DiffViewer left={left} right={right} onReset={() => undefined} />));

    expect(container.querySelectorAll('table')).toHaveLength(2);
    expect(container.querySelectorAll('td[colspan="2"]')).toHaveLength(2);
    expect(container.querySelectorAll('td[rowspan="2"]')).toHaveLength(2);
    expect(container.textContent).toContain('开发');
    expect(container.textContent).toContain('研发');
    expect(container.textContent).toContain('原始文档:before.docx');
    expect(container.textContent).toContain('修改后文档:after.docx');
    expect(container.textContent).toContain('修改:1');
    expect(container.textContent).toContain('未变化:0');
    expect(container.textContent).toContain('第 1/1 处');
    expect(container.querySelectorAll('.ring-blue-400')).toHaveLength(2);
    const navigation = Array.from(container.querySelectorAll('button')).filter((button) => button.textContent?.includes('处'));
    expect(navigation.every((button) => button.disabled)).toBe(true);

    flushSync(() => root.unmount());
  });

  it('does not force headings to bold when Word explicitly uses normal weight', () => {
    const heading: DocumentBlock = {
      text: '常规字重标题',
      kind: 'heading',
      level: 1,
      runs: [{ text: '常规字重标题', style: { bold: false, fontSize: 20 } }],
    };
    const document: ParsedDocument = { name: 'weight.docx', kind: 'docx', size: 1, blocks: [heading] };
    const container = documentGlobalContainer();
    const root = createRoot(container);
    flushSync(() => root.render(<DiffViewer left={document} right={document} onReset={() => undefined} />));
    const text = Array.from(container.querySelectorAll('span')).find((element) => element.textContent === '常规字重标题' && (element as HTMLElement).style.fontWeight);
    expect((text as HTMLElement).style.fontWeight).toBe('400');
    flushSync(() => root.unmount());
  });
});

function documentGlobalContainer(): HTMLDivElement {
  const container = globalThis.document.createElement('div');
  containers.push(container);
  globalThis.document.body.append(container);
  return container;
}
