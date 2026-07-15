// @vitest-environment happy-dom

import JSZip from 'jszip';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import { createAlignedRows } from './myers';
import { extractPdfGridRegions, groupPdfItems, inferPdfBlocks, parseDocxXml, positionPdfTextItems, type PdfLine, type PdfPositionedRun, type PdfRun } from './parser';

const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>项目报价表</w:t></w:r></w:p>
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="7200" w:type="dxa"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="8" w:color="2563EB"/>
          <w:left w:val="single" w:sz="8" w:color="2563EB"/>
          <w:bottom w:val="single" w:sz="8" w:color="2563EB"/>
          <w:right w:val="single" w:sz="8" w:color="2563EB"/>
          <w:insideH w:val="single" w:sz="4" w:color="94A3B8"/>
          <w:insideV w:val="single" w:sz="4" w:color="94A3B8"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>
      <w:tr>
        <w:trPr><w:tblHeader/><w:trHeight w:val="480"/></w:trPr>
        <w:tc>
          <w:tcPr><w:gridSpan w:val="2"/><w:shd w:fill="D9EAF7"/></w:tcPr>
          <w:p><w:r><w:rPr><w:b/><w:color w:val="1E3A8A"/></w:rPr><w:t>项目名称</w:t></w:r></w:p>
        </w:tc>
        <w:tc>
          <w:tcPr><w:vMerge w:val="restart"/><w:vAlign w:val="center"/></w:tcPr>
          <w:p><w:r><w:t>总价</w:t></w:r></w:p>
        </w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>设计</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>开发</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>`;

describe('DOCX table parser', () => {
  it('parses visible table-of-contents text inside Word content controls', async () => {
    const zip = new JSZip();
    zip.file('word/document.xml', `
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
        <w:sdt><w:sdtPr><w:docPartGallery w:val="Table of Contents"/></w:sdtPr><w:sdtContent>
          <w:p><w:r><w:t>目录</w:t></w:r></w:p>
          <w:p>
            <w:r><w:fldChar w:fldCharType="begin"/><w:instrText>TOC \\o "1-3" \\h</w:instrText><w:fldChar w:fldCharType="separate"/></w:r>
            <w:hyperlink><w:r><w:t>第一章 总则</w:t><w:tab/><w:t>1</w:t></w:r></w:hyperlink>
            <w:r><w:fldChar w:fldCharType="end"/></w:r>
          </w:p>
        </w:sdtContent></w:sdt>
      </w:body></w:document>`);
    const data = await zip.generateAsync({ type: 'arraybuffer' });
    const blocks = await parseDocxXml(data);

    expect(blocks.map((block) => block.text)).toEqual(['目录', '第一章 总则\t1']);
    expect(blocks.some((block) => block.text.includes('TOC'))).toBe(false);
  });

  it('merges visually continuous rows in the real SLA Word fixture', async () => {
    const bytes = readFileSync(resolve(process.cwd(), 'docs/【转换预览】[ZA2020-027]众安保险服务目录与SLA管理规范.docx'));
    const data = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
    const blocks = await parseDocxXml(data);
    const firstTable = blocks.find((block) => block.kind === 'table' && block.text.includes('众安在线财产保险股份有限公司文件'))!;
    const tocIndex = blocks.findIndex((block) => block.text === '目录');
    const tocEntries = blocks.slice(tocIndex + 1, tocIndex + 9);

    expect(tocIndex).toBeGreaterThanOrEqual(0);
    expect(tocEntries).toHaveLength(8);
    expect(tocEntries[0].text).toMatch(/^第一章 总则\s+2$/u);
    expect(tocEntries[7].text).toMatch(/^第八章 附 则\s+7$/u);
    expect(tocEntries.every((block) => block.kind === 'paragraph')).toBe(true);
    expect(firstTable.table?.rows).toHaveLength(4);
    expect(firstTable.table?.columnWidths).toHaveLength(3);
    expect(firstTable.table?.rows[0].cells).toMatchObject([{ columnIndex: 0, colSpan: 3 }]);
    expect(firstTable.table?.rows[1].cells.map((cell) => cell.text)).toEqual([
      '签发人：[姜兴]', '制定部门：[技术平台部]', '制度编号：[ZA2020-027]',
    ]);
    expect(firstTable.table?.rows[1].cells.every((cell) => cell.blocks.length === 2)).toBe(true);
    expect(firstTable.table?.rows[2].cells[0].text).toBe('发布日：[2020.05.28]');
    expect(firstTable.table?.rows[2].cells[2].text).toBe('银保监会报备日：[不适用]');
    expect(firstTable.table?.rows[2].cells.every((cell) => cell.blocks.length === 2)).toBe(true);
    expect(firstTable.table?.rows[3].cells).toMatchObject([{ columnIndex: 0, colSpan: 3 }]);
  });

  it('preserves table structure, spans, widths, borders and cell styling', async () => {
    const zip = new JSZip();
    zip.file('word/document.xml', documentXml);
    const data = await zip.generateAsync({ type: 'arraybuffer' });
    const blocks = await parseDocxXml(data);
    expect(blocks.map((block) => block.kind)).toEqual(['paragraph', 'table']);
    const tableBlock = blocks[1];
    const table = tableBlock.table!;

    expect(tableBlock.kind).toBe('table');
    expect(table.columnWidths).toEqual([160, 160, 160]);
    expect(table.width).toBe(480);
    expect(table.borders?.top).toMatchObject({ color: '#2563EB', style: 'solid' });
    expect(table.rows).toHaveLength(2);
    expect(table.rows[0].isHeader).toBe(true);
    expect(table.rows[0].height).toBe(32);
    expect(table.rows[0].cells[0]).toMatchObject({ colSpan: 2, background: '#D9EAF7' });
    expect(table.rows[0].cells[0].blocks[0].runs[0].style).toMatchObject({ bold: true, color: '#1E3A8A' });
    expect(table.rows[0].cells[1]).toMatchObject({ rowSpan: 2, verticalAlign: 'middle' });
    expect(table.rows[1].cells.map((cell) => cell.text)).toEqual(['设计', '开发']);
  });

  it('honors document defaults and explicit non-bold text inside heading styles', async () => {
    const zip = new JSZip();
    zip.file('word/document.xml', `
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
        <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>常规字重标题</w:t></w:r></w:p>
        <w:p><w:r><w:t>默认正文</w:t></w:r></w:p>
      </w:body></w:document>`);
    zip.file('word/styles.xml', `
      <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:docDefaults><w:rPrDefault><w:rPr><w:b w:val="0"/></w:rPr></w:rPrDefault></w:docDefaults>
        <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:b/></w:rPr></w:style>
      </w:styles>`);
    const data = await zip.generateAsync({ type: 'arraybuffer' });
    const blocks = await parseDocxXml(data);

    expect(blocks[0].kind).toBe('heading');
    expect(blocks[0].runs[0].style?.bold).toBe(false);
    expect(blocks[1].runs[0].style?.bold).toBe(false);
  });
});

function pdfRun(text: string, x: number, width: number, bold = false, fontSize = 11): PdfRun {
  return { text, x, width, style: { fontSize, fontFamily: 'Arial', bold } };
}

describe('PDF table inference', () => {
  it('reconstructs consecutive aligned text columns as a table', () => {
    const lines: PdfLine[] = [
      { y: 760, runs: [pdfRun('项目报价明细', 50, 90, true, 18)] },
      { y: 720, runs: [pdfRun('项目', 50, 40, true), pdfRun('负责人', 250, 55, true), pdfRun('金额', 430, 40, true)] },
      { y: 696, runs: [pdfRun('设计', 50, 40), pdfRun('张明', 250, 40), pdfRun('10,000', 430, 55)] },
      { y: 672, runs: [pdfRun('开发', 50, 40), pdfRun('李华', 250, 40), pdfRun('30,000', 430, 55)] },
    ];
    const blocks = inferPdfBlocks(lines, 600, 1);

    expect(blocks.map((block) => block.kind)).toEqual(['heading', 'table']);
    expect(blocks[1].table?.rows).toHaveLength(3);
    expect(blocks[1].table?.rows[0].cells.map((cell) => cell.text)).toEqual(['项目', '负责人', '金额']);
    expect(blocks[1].table?.columnWidths).toHaveLength(3);
    expect(blocks[1].table?.rows[0].isHeader).toBe(true);
  });

  it('detects tables in the real SLA PDF fixture', async () => {
    const path = resolve(process.cwd(), 'docs/[ZA2020-027]众安保险服务目录与SLA管理规范.pdf');
    const bytes = readFileSync(path);
    const { getDocument, OPS } = await import('pdfjs-dist/legacy/build/pdf.mjs');
    const pdf = await getDocument({ data: new Uint8Array(bytes) }).promise;
    const blocks = [] as ReturnType<typeof inferPdfBlocks>;
    for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber += 1) {
      const page = await pdf.getPage(pageNumber);
      const content = await page.getTextContent();
      const items = positionPdfTextItems(content.items, content.styles as Record<string, { fontFamily?: string }>);
      const viewport = page.getViewport({ scale: 1 });
      const regions = extractPdfGridRegions(await page.getOperatorList(), viewport.width, viewport.height, {
        transform: OPS.transform, save: OPS.save, restore: OPS.restore,
        constructPath: OPS.constructPath, rectangle: OPS.rectangle,
        moveTo: OPS.moveTo, lineTo: OPS.lineTo, stroke: OPS.stroke,
      });
      blocks.push(...inferPdfBlocks(groupPdfItems(items), viewport.width, pageNumber, regions));
    }
    const tables = blocks.filter((block) => block.kind === 'table');
    expect(tables.length).toBeGreaterThanOrEqual(2);
    expect(tables.some((table) => table.text.includes('关键业务/服务') && table.text.includes('一般业务/服务'))).toBe(true);
    expect(tables.some((table) => table.text.includes('关键业务') && table.text.includes('边缘业务'))).toBe(true);
    expect(tables.some((table) => table.text.includes('免责条款描述'))).toBe(true);
    const slaTable = tables.find((table) => table.text.includes('关键业务/服务'))!;
    expect(slaTable.table?.rows).toHaveLength(3);
    expect(slaTable.table?.rows.flatMap((row) => row.cells).some((cell) => (cell.rowSpan ?? 1) > 1)).toBe(true);
    expect(slaTable.table?.rows.flatMap((row) => row.cells).some((cell) => (cell.colSpan ?? 1) > 1)).toBe(true);
    const wrappedCell = slaTable.table?.rows.flatMap((row) => row.cells).find((cell) => cell.text.includes('由于故障导致'))!;
    expect(wrappedCell.blocks).toHaveLength(1);
    expect(wrappedCell.text).not.toContain('\n');
    const firstTable = tables.find((table) => table.pageNumber === 1 && table.text.includes('众安在线财产保险股份有限公司文件'))!;
    expect(firstTable.table?.rows).toHaveLength(4);
    expect(firstTable.table?.columnWidths).toHaveLength(3);
    expect(firstTable.table?.rows[0].cells).toMatchObject([{ columnIndex: 0, colSpan: 3 }]);
    expect(firstTable.table?.rows[1].cells.map((cell) => cell.text)).toEqual([
      '签发人：[姜兴]', '制定部门：[技术平台部]', '制度编号：[ZA2020-027]',
    ]);
    expect(firstTable.table?.rows[2].cells.map((cell) => cell.text)).toEqual([
      '发布日：[2020.05.28]', '最后修订日：[2020.05.11]', '银保监会报备日：[不适用]',
    ]);
    expect(firstTable.table?.rows[3].cells).toMatchObject([{ columnIndex: 0, colSpan: 3 }]);

    const wordBytes = readFileSync(resolve(process.cwd(), 'docs/【转换预览】[ZA2020-027]众安保险服务目录与SLA管理规范.docx'));
    const wordBlocks = await parseDocxXml(wordBytes.buffer.slice(wordBytes.byteOffset, wordBytes.byteOffset + wordBytes.byteLength) as ArrayBuffer);
    const comparisonRows = createAlignedRows(wordBlocks, blocks);
    const equalRows = comparisonRows.filter((row) => row.type === 'equal').length;
    expect(equalRows).toBeGreaterThan(comparisonRows.length - equalRows);
  }, 20_000);

  it('groups column-major items by visual Y coordinate instead of EOL order', () => {
    const item = (text: string, x: number, y: number): PdfPositionedRun => ({
      text, x, y, width: 45, style: { fontSize: 11, fontFamily: 'Arial' },
    });
    const columnMajorItems = [
      item('项目', 50, 720), item('设计', 50, 696), item('开发', 50, 672),
      item('负责人', 250, 720), item('张明', 250, 696), item('李华', 250, 672),
      item('金额', 430, 720), item('10,000', 430, 696), item('30,000', 430, 672),
    ];
    const lines = groupPdfItems(columnMajorItems);
    const blocks = inferPdfBlocks(lines, 600, 1);

    expect(lines).toHaveLength(3);
    expect(lines.every((line) => line.runs.length === 3)).toBe(true);
    expect(blocks).toHaveLength(1);
    expect(blocks[0].kind).toBe('table');
    expect(blocks[0].table?.rows).toHaveLength(3);
  });

  it('appends a visual continuation line to its cell instead of creating a table row', () => {
    const lines: PdfLine[] = [
      { y: 720, runs: [pdfRun('项目', 50, 40, true), pdfRun('描述', 250, 40, true)] },
      { y: 696, runs: [pdfRun('服务A', 50, 45), pdfRun('这是一段较长的', 250, 90)] },
      { y: 680, runs: [pdfRun('单元格换行内容', 250, 90)] },
      { y: 656, runs: [pdfRun('服务B', 50, 45), pdfRun('第二项内容', 250, 70)] },
    ];
    const table = inferPdfBlocks(lines, 600, 1)[0].table!;

    expect(table.rows).toHaveLength(3);
    expect(table.rows[1].cells[1].text).toBe('这是一段较长的单元格换行内容');
    expect(table.rows[1].cells[1].blocks).toHaveLength(1);
  });
});
