import { describe, expect, it } from 'vitest';
import { createAlignedRows, createContentBlocks, myersDiff } from './myers';
import type { DocumentBlock } from '../types';

const blocks = (...texts: string[]): DocumentBlock[] => texts.map((text) => ({
  text,
  runs: [{ text }],
  kind: 'paragraph',
}));

describe('myersDiff', () => {
  it('creates the shortest edit script', () => {
    const edits = myersDiff(['A', 'B', 'C', 'A', 'B', 'B', 'A'], ['C', 'B', 'A', 'B', 'A', 'C']);
    expect(edits.filter((item) => item.type !== 'equal')).toHaveLength(5);
  });

  it('handles empty documents', () => {
    expect(myersDiff([], ['新增'])).toEqual([{ type: 'insert', value: '新增', newIndex: 0 }]);
  });

  it('aligns replacement rows and creates inline parts', () => {
    const rows = createAlignedRows(blocks('项目预算为 100 万元'), blocks('项目预算为 120 万元'));
    expect(rows[0].type).toBe('modify');
    expect(rows[0].leftParts?.some((part) => part.changed && part.text === '100')).toBe(true);
    expect(rows[0].rightParts?.some((part) => part.changed && part.text === '120')).toBe(true);
  });

  it('highlights only the changed Chinese characters', () => {
    const rows = createAlignedRows(blocks('提供安全的文档服务'), blocks('提供安全智能的文档服务'));
    const changed = rows[0].rightParts?.filter((part) => part.changed).map((part) => part.text).join('');
    expect(changed).toBe('智能');
  });

  it('preserves rich-text styles inside changed blocks', () => {
    const left = blocks('项目金额 100 元');
    const right = blocks('项目金额 120 元');
    right[0].runs = [{ text: '项目金额 ' }, { text: '120', style: { bold: true, color: '#b91c1c' } }, { text: ' 元' }];
    const row = createAlignedRows(left, right)[0];
    expect(row.rightParts?.find((part) => part.text === '120')?.style?.bold).toBe(true);
  });

  it('ignores formatting whitespace and PDF visual line boundaries', () => {
    const left = blocks('众安 保险服务目录与 SLA 管理规范');
    const right = blocks('众安保险服务目录与', 'SLA\n管理规范');
    const rows = createAlignedRows(left, right);

    expect(rows).toHaveLength(1);
    expect(rows[0].type).toBe('equal');
  });

  it('joins wrapped visual lines but preserves real paragraph endings', () => {
    const wordParagraphs = blocks('第一段正文内容。', '第二段正文内容！');
    const pdfVisualLines = blocks('第一段正文', '内容。', '第二段', '正文内容！');

    expect(createContentBlocks(pdfVisualLines).map((block) => block.text)).toEqual([
      '第一段正文内容。', '第二段正文内容！',
    ]);
    const rows = createAlignedRows(wordParagraphs, pdfVisualLines);
    expect(rows).toHaveLength(2);
    expect(rows.every((row) => row.type === 'equal')).toBe(true);
  });

  it('keeps short Chinese headings and English paragraph endings separate', () => {
    const content = blocks('一、项目背景', 'The first visual', 'line ends here.', '二、项目目标');
    content[0].kind = 'heading';
    content[3].kind = 'heading';

    expect(createContentBlocks(content).map((block) => block.text)).toEqual([
      '一、项目背景', 'The first visual line ends here.', '二、项目目标',
    ]);
  });

  it('does not treat font, weight, heading type, bullets or page numbers as content changes', () => {
    const left = blocks('服务目录');
    left[0].kind = 'heading';
    left[0].runs = [{ text: '服务目录', style: { bold: true, fontSize: 22, color: '#111827' } }];
    const right = blocks(' 服务目录 2 / 7');
    right[0].runs = [{ text: ' 服务目录 2 / 7', style: { bold: false, fontSize: 11 } }];

    expect(createAlignedRows(left, right)[0].type).toBe('equal');
  });

  it('unwraps a single-cell Word layout table before comparing text', () => {
    const content = blocks('第一条 概述', '文档正文内容。');
    const wrapper: DocumentBlock = {
      text: content.map((block) => block.text).join('\n'),
      runs: [],
      kind: 'table',
      table: {
        rows: [{ cells: [{ text: content.map((block) => block.text).join(''), blocks: content, columnIndex: 0 }] }],
        columnWidths: [480],
      },
    };

    expect(createContentBlocks([wrapper]).map((block) => block.text)).toEqual(content.map((block) => block.text));
    expect(createAlignedRows([wrapper], content).every((row) => row.type === 'equal')).toBe(true);
  });

  it('compares table structure and canonical cell text without styles or whitespace', () => {
    const table = (first: string, second: string): DocumentBlock => ({
      text: `${first}\t${second}`,
      runs: [],
      kind: 'table',
      table: {
        columnWidths: [120, 120],
        rows: [{ cells: [
          { text: first, blocks: blocks(first), columnIndex: 0 },
          { text: second, blocks: blocks(second), columnIndex: 1 },
        ] }],
      },
    });
    const equalRows = createAlignedRows([table('服务 名称', 'SLA')], [table('服务名称', 'SLA')]);
    const changedRows = createAlignedRows([table('服务名称', 'SLA')], [table('服务名称', '负责人')]);

    expect(equalRows[0].type).toBe('equal');
    expect(changedRows[0].type).toBe('modify');
  });
});
