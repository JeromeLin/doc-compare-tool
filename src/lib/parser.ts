import pdfWorker from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import type { DocumentBlock, DocumentKind, DocumentTable, ParsedDocument, RichRun, TableBorder, TableCell, TableRow, TextStyle } from '../types';

const MAX_SIZE = 30 * 1024 * 1024;

function kindFromFile(file: File): DocumentKind {
  const extension = file.name.split('.').pop()?.toLowerCase();
  if (extension === 'pdf') return 'pdf';
  if (extension === 'docx') return 'docx';
  throw new Error('暂不支持该格式，请选择 .docx 或 .pdf 文件');
}

function plainBlocks(text: string): DocumentBlock[] {
  return text
    .replace(/\r\n?/g, '\n')
    .split('\n')
    .map((line) => line.replace(/[\t\u00a0]+/g, ' ').replace(/ {2,}/g, ' ').trim())
    .filter(Boolean)
    .map((text) => ({ text, runs: [{ text }], kind: 'paragraph' }));
}

function sameStyle(a?: TextStyle, b?: TextStyle): boolean {
  return JSON.stringify(a ?? {}) === JSON.stringify(b ?? {});
}

function mergeRuns(runs: RichRun[]): RichRun[] {
  const result: RichRun[] = [];
  for (const run of runs) {
    if (!run.text) continue;
    const previous = result.at(-1);
    if (previous && sameStyle(previous.style, run.style)) previous.text += run.text;
    else result.push({ text: run.text, style: run.style });
  }

  if (result[0]) result[0].text = result[0].text.replace(/^\s+/, '');
  if (result.at(-1)) result[result.length - 1].text = result.at(-1)!.text.replace(/\s+$/, '');
  return result.filter((run) => run.text);
}

function validColor(value: string): string | undefined {
  return /^(#[\da-f]{3,8}|rgba?\([\d\s,.%]+\)|[a-z]+)$/i.test(value.trim()) ? value.trim() : undefined;
}

function inlineRuns(node: Node, inherited: TextStyle = {}): RichRun[] {
  if (node.nodeType === Node.TEXT_NODE) {
    const text = node.textContent?.replace(/[\n\r\t]+/g, ' ').replace(/ {2,}/g, ' ') ?? '';
    return text ? [{ text, style: Object.keys(inherited).length ? inherited : undefined }] : [];
  }
  if (!(node instanceof HTMLElement)) return [];
  if (['OL', 'UL', 'TABLE'].includes(node.tagName)) return [];

  const style: TextStyle = { ...inherited };
  const tag = node.tagName;
  if (tag === 'STRONG' || tag === 'B') style.bold = true;
  if (tag === 'EM' || tag === 'I') style.italic = true;
  if (tag === 'U' || tag === 'A') style.underline = true;
  if (tag === 'S' || tag === 'DEL' || tag === 'STRIKE') style.strike = true;
  if (tag === 'SUP') style.verticalAlign = 'super';
  if (tag === 'SUB') style.verticalAlign = 'sub';

  const css = node.style;
  if (css.fontWeight && (Number.parseInt(css.fontWeight, 10) >= 600 || css.fontWeight === 'bold')) style.bold = true;
  if (css.fontStyle === 'italic') style.italic = true;
  if (css.textDecoration.includes('underline')) style.underline = true;
  if (css.textDecoration.includes('line-through')) style.strike = true;
  if (css.color) style.color = validColor(css.color);
  if (css.fontFamily) style.fontFamily = css.fontFamily.replace(/["']/g, '');
  if (css.fontSize) {
    const size = Number.parseFloat(css.fontSize);
    if (Number.isFinite(size)) style.fontSize = css.fontSize.endsWith('pt') ? size * 1.333 : size;
  }

  return Array.from(node.childNodes).flatMap((child) => inlineRuns(child, style));
}

function elementBlock(
  element: HTMLElement,
  kind: DocumentBlock['kind'],
  extra: Partial<DocumentBlock> = {},
): DocumentBlock | null {
  const runs = mergeRuns(inlineRuns(element));
  const text = runs.map((run) => run.text).join('').trim();
  if (!text) return null;
  const rawAlign = element.style.textAlign;
  const align = ['left', 'center', 'right', 'justify'].includes(rawAlign)
    ? rawAlign as DocumentBlock['align']
    : undefined;
  return { text, runs, kind, align, ...extra };
}

function blocksFromHtml(html: string): DocumentBlock[] {
  const document = new DOMParser().parseFromString(html, 'text/html');
  const blocks: DocumentBlock[] = [];

  const visit = (element: HTMLElement, list?: { ordered: boolean; level: number; index: number }) => {
    const tag = element.tagName;
    if (/^H[1-6]$/.test(tag)) {
      const level = Number(tag.slice(1));
      const block = elementBlock(element, 'heading', { level, fontSize: Math.max(16, 30 - level * 3) });
      if (block) blocks.push(block);
      return;
    }
    if (tag === 'P') {
      const block = elementBlock(element, 'paragraph');
      if (block) blocks.push(block);
      return;
    }
    if (tag === 'OL' || tag === 'UL') {
      let index = 0;
      for (const child of Array.from(element.children)) {
        if (child.tagName !== 'LI') continue;
        index += 1;
        visit(child as HTMLElement, { ordered: tag === 'OL', level: (list?.level ?? 0) + 1, index });
      }
      return;
    }
    if (tag === 'LI') {
      const block = elementBlock(element, 'list-item', {
        ordered: list?.ordered,
        level: list?.level,
        listIndex: list?.index,
      });
      if (block) blocks.push(block);
      for (const child of Array.from(element.children)) {
        if (child.tagName === 'OL' || child.tagName === 'UL') visit(child as HTMLElement, list);
      }
      return;
    }
    if (tag === 'TABLE') {
      const rows: TableRow[] = Array.from(element.querySelectorAll(':scope > thead > tr, :scope > tbody > tr, :scope > tr')).map((row) => {
        let columnIndex = 0;
        const cells: TableCell[] = Array.from(row.children)
          .filter((cell) => cell.tagName === 'TD' || cell.tagName === 'TH')
          .map((cell) => {
            const htmlCell = cell as HTMLTableCellElement;
            const cellBlocks = Array.from(cell.children)
              .filter((child) => /^(P|H[1-6])$/.test(child.tagName))
              .map((child) => elementBlock(child as HTMLElement, /^H/.test(child.tagName) ? 'heading' : 'paragraph'))
              .filter((block): block is DocumentBlock => Boolean(block));
            if (!cellBlocks.length) {
              const runs = mergeRuns(inlineRuns(cell, cell.tagName === 'TH' ? { bold: true } : {}));
              const text = runs.map((run) => run.text).join('').trim();
              cellBlocks.push({ text, runs, kind: 'paragraph' });
            }
            if (cell.tagName === 'TH') {
              cellBlocks.forEach((block) => { block.runs = block.runs.map((run) => ({ ...run, style: { ...run.style, bold: true } })); });
            }
            const result: TableCell = {
              text: cellBlocks.map((block) => block.text).join('\n'),
              blocks: cellBlocks,
              columnIndex,
              colSpan: htmlCell.colSpan > 1 ? htmlCell.colSpan : undefined,
              rowSpan: htmlCell.rowSpan > 1 ? htmlCell.rowSpan : undefined,
              background: validColor(htmlCell.style.backgroundColor),
              verticalAlign: ['top', 'middle', 'bottom'].includes(htmlCell.style.verticalAlign)
                ? htmlCell.style.verticalAlign as TableCell['verticalAlign'] : undefined,
            };
            columnIndex += htmlCell.colSpan || 1;
            return result;
          });
        return { cells, isHeader: cells.length > 0 && Array.from(row.children).every((cell) => cell.tagName === 'TH') };
      });
      const text = rows.map((row) => row.cells.map((cell) => cell.text).join('\t')).join('\n');
      if (text || rows.length) blocks.push({ text, runs: [{ text }], kind: 'table', table: { rows } });
      return;
    }
    for (const child of Array.from(element.children)) visit(child as HTMLElement, list);
  };

  for (const child of Array.from(document.body.children)) visit(child as HTMLElement);
  return blocks;
}

function xmlChild(element: Element | null | undefined, localName: string): Element | undefined {
  return element ? Array.from(element.children).find((child) => child.localName === localName) : undefined;
}

function xmlElements(root: Document | Element, localName: string): Element[] {
  const namespaced = Array.from(root.getElementsByTagNameNS('*', localName));
  return namespaced.length ? namespaced : Array.from(root.getElementsByTagName(`w:${localName}`));
}

function xmlValue(element: Element | null | undefined, name = 'val'): string | undefined {
  return element?.getAttribute(`w:${name}`) ?? element?.getAttribute(name) ?? undefined;
}

function xmlBoolean(element: Element | undefined): boolean | undefined {
  if (!element) return undefined;
  const value = xmlValue(element);
  return value === undefined ? true : !['false', '0', 'off', 'none'].includes(value);
}

function wordRunStyle(properties: Element | undefined): TextStyle {
  if (!properties) return {};
  const result: TextStyle = {};
  const bold = xmlBoolean(xmlChild(properties, 'b')) ?? xmlBoolean(xmlChild(properties, 'bCs'));
  const italic = xmlBoolean(xmlChild(properties, 'i')) ?? xmlBoolean(xmlChild(properties, 'iCs'));
  const strike = xmlBoolean(xmlChild(properties, 'strike'));
  const underline = xmlChild(properties, 'u');
  if (bold !== undefined) result.bold = bold;
  if (italic !== undefined) result.italic = italic;
  if (strike !== undefined) result.strike = strike;
  if (underline) result.underline = xmlValue(underline) !== 'none';

  const color = xmlValue(xmlChild(properties, 'color'));
  if (color && color !== 'auto' && /^[\da-f]{6}$/i.test(color)) result.color = `#${color}`;
  const size = Number(xmlValue(xmlChild(properties, 'sz')) ?? xmlValue(xmlChild(properties, 'szCs')));
  if (size > 0) result.fontSize = Math.round(size * 2 / 3 * 10) / 10;
  const fonts = xmlChild(properties, 'rFonts');
  const fontFamily = fonts && (xmlValue(fonts, 'eastAsia') || xmlValue(fonts, 'hAnsi') || xmlValue(fonts, 'ascii'));
  if (fontFamily) result.fontFamily = fontFamily;
  const vertical = xmlValue(xmlChild(properties, 'vertAlign'));
  if (vertical === 'superscript') result.verticalAlign = 'super';
  if (vertical === 'subscript') result.verticalAlign = 'sub';
  return result;
}

function wordAlignment(properties: Element | undefined): DocumentBlock['align'] {
  const value = xmlValue(xmlChild(properties, 'jc'));
  if (value === 'center') return 'center';
  if (value === 'right' || value === 'end') return 'right';
  if (value === 'both' || value === 'distribute') return 'justify';
  return value ? 'left' : undefined;
}

function wordIndent(properties: Element | undefined): number | undefined {
  const left = Number(xmlValue(xmlChild(properties, 'ind'), 'left') ?? xmlValue(xmlChild(properties, 'ind'), 'start'));
  return left > 0 ? Math.min(96, Math.round(left / 15)) : undefined;
}

interface WordStyleDefinition {
  name?: string;
  basedOn?: string;
  run: TextStyle;
  align?: DocumentBlock['align'];
  indent?: number;
  headingLevel?: number;
}

function wordStyles(xml?: string): Map<string, WordStyleDefinition> {
  const result = new Map<string, WordStyleDefinition>();
  if (!xml) return result;
  const document = new DOMParser().parseFromString(xml, 'application/xml');
  const defaults = xmlElements(document, 'docDefaults')[0];
  const defaultRunProperties = xmlChild(xmlChild(defaults, 'rPrDefault'), 'rPr');
  result.set('__default__', { run: wordRunStyle(defaultRunProperties) });
  for (const element of xmlElements(document, 'style')) {
    if ((element.getAttribute('w:type') ?? element.getAttribute('type')) !== 'paragraph') continue;
    const id = element.getAttribute('w:styleId') ?? element.getAttribute('styleId');
    if (!id) continue;
    const paragraphProperties = xmlChild(element, 'pPr');
    const name = xmlValue(xmlChild(element, 'name'));
    const outlineLevel = Number(xmlValue(xmlChild(paragraphProperties, 'outlineLvl')));
    const match = `${id} ${name ?? ''}`.match(/(?:heading|标题)\s*([1-6])/i);
    const isTitle = /(?:^|\s)(title|标题)(?:$|\s)/i.test(`${id} ${name ?? ''}`);
    result.set(id, {
      name,
      basedOn: xmlValue(xmlChild(element, 'basedOn')),
      run: wordRunStyle(xmlChild(element, 'rPr')),
      align: wordAlignment(paragraphProperties),
      indent: wordIndent(paragraphProperties),
      headingLevel: match ? Number(match[1]) : isTitle ? 1 : Number.isFinite(outlineLevel) ? outlineLevel + 1 : undefined,
    });
  }
  return result;
}

function resolveWordStyle(id: string | undefined, styles: Map<string, WordStyleDefinition>, visited = new Set<string>()): WordStyleDefinition {
  const defaults = styles.get('__default__') ?? { run: {} };
  if (!id || visited.has(id)) return defaults;
  visited.add(id);
  const current = styles.get(id);
  if (!current) return defaults;
  const parent = resolveWordStyle(current.basedOn, styles, visited);
  return {
    name: current.name ?? parent.name,
    run: { ...parent.run, ...current.run },
    align: current.align ?? parent.align,
    indent: current.indent ?? parent.indent,
    headingLevel: current.headingLevel ?? parent.headingLevel,
  };
}

function numberingFormats(xml?: string): Map<string, boolean> {
  const result = new Map<string, boolean>();
  if (!xml) return result;
  const document = new DOMParser().parseFromString(xml, 'application/xml');
  const abstractFormats = new Map<string, Map<string, boolean>>();
  for (const abstract of xmlElements(document, 'abstractNum')) {
    const id = abstract.getAttribute('w:abstractNumId') ?? abstract.getAttribute('abstractNumId');
    if (!id) continue;
    const levels = new Map<string, boolean>();
    for (const level of Array.from(abstract.children).filter((child) => child.localName === 'lvl')) {
      const index = level.getAttribute('w:ilvl') ?? level.getAttribute('ilvl') ?? '0';
      levels.set(index, xmlValue(xmlChild(level, 'numFmt')) !== 'bullet');
    }
    abstractFormats.set(id, levels);
  }
  for (const num of xmlElements(document, 'num')) {
    const id = num.getAttribute('w:numId') ?? num.getAttribute('numId');
    const abstractId = xmlValue(xmlChild(num, 'abstractNumId'));
    if (!id || !abstractId) continue;
    for (const [level, ordered] of abstractFormats.get(abstractId) ?? []) result.set(`${id}:${level}`, ordered);
  }
  return result;
}

function wordColor(value: string | undefined, fallback?: string): string | undefined {
  if (!value || value === 'auto') return fallback;
  return /^[\da-f]{6}$/i.test(value) ? `#${value}` : fallback;
}

function wordBorder(element: Element | undefined): TableBorder | undefined {
  if (!element) return undefined;
  const value = xmlValue(element) ?? 'single';
  if (['nil', 'none'].includes(value)) return { color: 'transparent', width: 0, style: 'none' };
  const style: TableBorder['style'] = value === 'double' ? 'double'
    : /dash/i.test(value) ? 'dashed'
      : /dot/i.test(value) ? 'dotted' : 'solid';
  const size = Number(xmlValue(element, 'sz'));
  return {
    color: wordColor(xmlValue(element, 'color'), '#cbd5e1') ?? '#cbd5e1',
    width: Math.max(1, Number.isFinite(size) ? Math.round(size / 6) : 1),
    style,
  };
}

function wordBorders(properties: Element | undefined, childName: string): DocumentTable['borders'] | TableCell['borders'] | undefined {
  const borders = xmlChild(properties, childName);
  if (!borders) return undefined;
  const result: Record<string, TableBorder> = {};
  for (const name of ['top', 'right', 'bottom', 'left', 'insideH', 'insideV']) {
    const border = wordBorder(xmlChild(borders, name));
    if (border) result[name] = border;
  }
  return Object.keys(result).length ? result : undefined;
}

function sameWordRowColumns(upper: TableRow, lower: TableRow): boolean {
  return upper.cells.length === lower.cells.length
    && upper.cells.every((cell, index) => cell.columnIndex === lower.cells[index].columnIndex
      && (cell.colSpan ?? 1) === (lower.cells[index].colSpan ?? 1)
      && !cell.rowSpan && !lower.cells[index].rowSpan);
}

function hasExplicitlySuppressedWordBoundary(upper: TableRow, lower: TableRow): boolean {
  return sameWordRowColumns(upper, lower) && upper.cells.every((cell, index) => (
    cell.borders?.bottom?.style === 'none' && lower.cells[index].borders?.top?.style === 'none'
  ));
}

function mergeUnborderedWordRows(rows: TableRow[]): void {
  let rowIndex = 0;
  while (rowIndex < rows.length - 1) {
    const upper = rows[rowIndex];
    const lower = rows[rowIndex + 1];
    if (!hasExplicitlySuppressedWordBoundary(upper, lower)) {
      rowIndex += 1;
      continue;
    }
    upper.cells.forEach((cell, cellIndex) => {
      const continuation = lower.cells[cellIndex];
      cell.blocks.push(...continuation.blocks);
      cell.text = cell.blocks.map((block) => block.text).join('');
      cell.borders = {
        ...cell.borders,
        right: continuation.borders?.right ?? cell.borders?.right,
        bottom: continuation.borders?.bottom,
        left: continuation.borders?.left ?? cell.borders?.left,
      };
    });
    upper.height = upper.height || lower.height ? (upper.height ?? 0) + (lower.height ?? 0) : undefined;
    upper.isHeader = upper.isHeader || lower.isHeader;
    rows.splice(rowIndex + 1, 1);
  }
}

function wordWidth(element: Element | undefined): number | undefined {
  if (!element || xmlValue(element, 'type') === 'auto') return undefined;
  const value = Number(xmlValue(element, 'w'));
  return value > 0 ? Math.round(value / 15) : undefined;
}

interface WordTableStyle {
  borders?: DocumentTable['borders'];
  background?: string;
  align?: DocumentTable['align'];
  headerBackground?: string;
  headerRun?: TextStyle;
  bandBackground?: string;
}

function wordTableStyles(xml?: string): Map<string, WordTableStyle> {
  const result = new Map<string, WordTableStyle>();
  if (!xml) return result;
  const document = new DOMParser().parseFromString(xml, 'application/xml');
  for (const style of xmlElements(document, 'style')) {
    if ((style.getAttribute('w:type') ?? style.getAttribute('type')) !== 'table') continue;
    const id = style.getAttribute('w:styleId') ?? style.getAttribute('styleId');
    if (!id) continue;
    const tableProperties = xmlChild(style, 'tblPr');
    const cellProperties = xmlChild(style, 'tcPr');
    const alignment = xmlValue(xmlChild(tableProperties, 'jc'));
    const conditional = Array.from(style.children).filter((child) => child.localName === 'tblStylePr');
    const firstRow = conditional.find((child) => xmlValue(child, 'type') === 'firstRow');
    const bandedRow = conditional.find((child) => xmlValue(child, 'type') === 'band1Horz');
    result.set(id, {
      borders: wordBorders(tableProperties, 'tblBorders') as DocumentTable['borders'],
      background: wordColor(xmlValue(xmlChild(cellProperties, 'shd'), 'fill')),
      align: ['left', 'center', 'right'].includes(alignment ?? '') ? alignment as DocumentTable['align'] : undefined,
      headerBackground: wordColor(xmlValue(xmlChild(xmlChild(firstRow, 'tcPr'), 'shd'), 'fill')),
      headerRun: wordRunStyle(xmlChild(firstRow, 'rPr')),
      bandBackground: wordColor(xmlValue(xmlChild(xmlChild(bandedRow, 'tcPr'), 'shd'), 'fill')),
    });
  }
  return result;
}

export async function parseDocxXml(data: ArrayBuffer): Promise<DocumentBlock[]> {
  const { default: JSZip } = await import('jszip');
  const zip = await JSZip.loadAsync(data);
  const documentXml = await zip.file('word/document.xml')?.async('string');
  if (!documentXml) return [];
  const [stylesXml, numberingXml] = await Promise.all([
    zip.file('word/styles.xml')?.async('string'),
    zip.file('word/numbering.xml')?.async('string'),
  ]);
  const styles = wordStyles(stylesXml);
  const tableStyles = wordTableStyles(stylesXml);
  const formats = numberingFormats(numberingXml);
  const document = new DOMParser().parseFromString(documentXml, 'application/xml');
  const body = xmlElements(document, 'body')[0];
  if (!body) return [];
  const listCounters = new Map<string, number>();
  let pageNumber = 1;

  const parseParagraph = (paragraph: Element): DocumentBlock | null => {
    const properties = xmlChild(paragraph, 'pPr');
    const styleId = xmlValue(xmlChild(properties, 'pStyle'));
    const inherited = resolveWordStyle(styleId, styles);
    const numbering = xmlChild(properties, 'numPr');
    const numId = xmlValue(xmlChild(numbering, 'numId'));
    const level = Number(xmlValue(xmlChild(numbering, 'ilvl')) ?? 0);
    const runs: RichRun[] = [];

    const visit = (element: Element) => {
      if (element.localName === 'r') {
        const style = { ...inherited.run, ...wordRunStyle(xmlChild(element, 'rPr')) };
        let text = '';
        for (const child of Array.from(element.children)) {
          // instrText contains field instructions such as `TOC \\o "1-3"`;
          // only w:t is visible document content.
          if (child.localName === 't') text += child.textContent ?? '';
          if (child.localName === 'tab') text += '\t';
          if (child.localName === 'br') {
            if (xmlValue(child, 'type') === 'page') pageNumber += 1;
            else text += '\n';
          }
        }
        if (text) runs.push({ text, style: Object.keys(style).length ? style : undefined });
        return;
      }
      for (const child of Array.from(element.children)) visit(child);
    };
    for (const child of Array.from(paragraph.children)) if (child.localName !== 'pPr') visit(child);
    const merged = mergeRuns(runs);
    const text = merged.map((run) => run.text).join('').trim();
    if (!text) return null;
    const directAlignment = wordAlignment(properties);
    const directIndent = wordIndent(properties);
    const outline = Number(xmlValue(xmlChild(properties, 'outlineLvl')));
    const headingLevel = Number.isFinite(outline) ? outline + 1 : inherited.headingLevel;
    const listKey = numId ? `${numId}:${level}` : undefined;
    const listIndex = listKey ? (listCounters.get(listKey) ?? 0) + 1 : undefined;
    if (listKey && listIndex) listCounters.set(listKey, listIndex);
    const fontSize = Math.max(...merged.map((run) => run.style?.fontSize ?? 0), 0) || inherited.run.fontSize;
    return {
      text,
      runs: merged,
      kind: numId ? 'list-item' : headingLevel ? 'heading' : 'paragraph',
      level: numId ? level + 1 : headingLevel,
      ordered: numId ? (formats.get(`${numId}:${level}`) ?? true) : undefined,
      listIndex,
      align: directAlignment ?? inherited.align,
      indent: directIndent ?? inherited.indent,
      fontSize,
      pageNumber,
    };
  };

  function parseTable(tableElement: Element): DocumentBlock {
    const properties = xmlChild(tableElement, 'tblPr');
    const styleId = xmlValue(xmlChild(properties, 'tblStyle'));
    const inherited = styleId ? tableStyles.get(styleId) : undefined;
    const grid = xmlChild(tableElement, 'tblGrid');
    const columnWidths = grid
      ? Array.from(grid.children).filter((child) => child.localName === 'gridCol').map((column) => {
        const width = Number(xmlValue(column, 'w'));
        return width > 0 ? Math.round(width / 15) : 0;
      })
      : undefined;
    const alignmentValue = xmlValue(xmlChild(properties, 'jc'));
    const align = ['left', 'center', 'right'].includes(alignmentValue ?? '')
      ? alignmentValue as DocumentTable['align'] : inherited?.align;
    const rows: TableRow[] = [];
    const activeMerges = new Map<number, TableCell>();

    for (const [rowIndex, rowElement] of Array.from(tableElement.children).filter((child) => child.localName === 'tr').entries()) {
      const rowProperties = xmlChild(rowElement, 'trPr');
      const heightValue = Number(xmlValue(xmlChild(rowProperties, 'trHeight')));
      const row: TableRow = {
        cells: [],
        height: heightValue > 0 ? Math.round(heightValue / 15) : undefined,
        isHeader: xmlBoolean(xmlChild(rowProperties, 'tblHeader')) || (rowIndex === 0 && Boolean(inherited?.headerRun || inherited?.headerBackground)),
      };
      let columnIndex = 0;

      for (const cellElement of Array.from(rowElement.children).filter((child) => child.localName === 'tc')) {
        const cellProperties = xmlChild(cellElement, 'tcPr');
        const colSpan = Math.max(1, Number(xmlValue(xmlChild(cellProperties, 'gridSpan'))) || 1);
        const verticalMerge = xmlChild(cellProperties, 'vMerge');
        const mergeValue = xmlValue(verticalMerge);

        if (verticalMerge && mergeValue !== 'restart') {
          const origin = activeMerges.get(columnIndex);
          if (origin) {
            origin.rowSpan = (origin.rowSpan ?? 1) + 1;
            columnIndex += colSpan;
            continue;
          }
        }

        for (let offset = 0; offset < colSpan; offset += 1) activeMerges.delete(columnIndex + offset);
        const cellBlocks: DocumentBlock[] = [];
        for (const child of Array.from(cellElement.children)) {
          if (child.localName === 'p') {
            const paragraph = parseParagraph(child);
            if (paragraph) cellBlocks.push(paragraph);
          }
          if (child.localName === 'tbl') cellBlocks.push(parseTable(child));
        }
        if (!cellBlocks.length) cellBlocks.push({ text: '', runs: [], kind: 'paragraph' });
        if (rowIndex === 0 && inherited?.headerRun) {
          for (const block of cellBlocks) {
            block.runs = block.runs.map((run) => ({ ...run, style: { ...run.style, ...inherited.headerRun } }));
          }
        }

        const verticalValue = xmlValue(xmlChild(cellProperties, 'vAlign'));
        const verticalAlign: TableCell['verticalAlign'] = verticalValue === 'center' ? 'middle'
          : verticalValue === 'bottom' ? 'bottom' : 'top';
        const cell: TableCell = {
          // Paragraph boundaries belong to rendering, not to the canonical cell
          // text used by table-row comparison.
          text: cellBlocks.map((block) => block.text).join(''),
          blocks: cellBlocks,
          columnIndex,
          colSpan: colSpan > 1 ? colSpan : undefined,
          width: wordWidth(xmlChild(cellProperties, 'tcW')),
          background: wordColor(xmlValue(xmlChild(cellProperties, 'shd'), 'fill'))
            ?? (rowIndex === 0 ? inherited?.headerBackground : rowIndex % 2 === 1 ? inherited?.bandBackground : undefined)
            ?? inherited?.background,
          verticalAlign,
          borders: wordBorders(cellProperties, 'tcBorders') as TableCell['borders'],
        };
        row.cells.push(cell);
        if (verticalMerge && mergeValue === 'restart') {
          for (let offset = 0; offset < colSpan; offset += 1) activeMerges.set(columnIndex + offset, cell);
        }
        columnIndex += colSpan;
      }
      rows.push(row);
    }

    mergeUnborderedWordRows(rows);

    const text = rows.map((row) => row.cells.map((cell) => cell.text).join('\t')).join('\n');
    const directBorders = wordBorders(properties, 'tblBorders') as DocumentTable['borders'];
    return {
      text,
      runs: [{ text }],
      kind: 'table',
      pageNumber,
      table: {
        rows,
        columnWidths,
        width: wordWidth(xmlChild(properties, 'tblW')),
        align,
        borders: directBorders ?? inherited?.borders,
      },
    };
  }

  const blocks: DocumentBlock[] = [];
  const appendFlowContent = (container: Element) => {
    for (const element of Array.from(container.children)) {
      if (element.localName === 'p') {
        const block = parseParagraph(element);
        if (block) blocks.push(block);
      } else if (element.localName === 'tbl') blocks.push(parseTable(element));
      else if (['sdt', 'sdtContent', 'customXml', 'ins', 'moveTo'].includes(element.localName)) {
        appendFlowContent(element);
      }
    }
  };
  appendFlowContent(body);
  return blocks;
}

export interface PdfRun extends RichRun {
  x: number;
  width: number;
}

export interface PdfLine {
  runs: PdfRun[];
  y: number;
}

export interface PdfPositionedRun extends PdfRun {
  y: number;
}

interface PdfRectangle {
  x: number;
  minY: number;
  maxX: number;
  maxY: number;
}

export interface PdfGridRegion extends PdfRectangle {
  cells: PdfRectangle[];
  xBoundaries: number[];
  yBoundaries: number[];
}

interface PdfOperatorCodes {
  transform: number;
  save: number;
  restore: number;
  constructPath: number;
  rectangle: number;
  moveTo: number;
  lineTo: number;
  stroke: number;
}

interface PdfHorizontalBorder {
  x: number;
  maxX: number;
  y: number;
}

interface PdfTextItemLike {
  str: string;
  transform: number[];
  width: number;
  height: number;
  fontName: string;
}

interface PdfCellCandidate {
  x: number;
  endX: number;
  runs: RichRun[];
  text: string;
  fontSize: number;
}

function appendPdfRun(runs: PdfRun[], run: PdfRun): void {
  const previous = runs.at(-1);
  if (previous && previous.text && run.text) {
    const needsSpace = /[A-Za-z\d]$/u.test(previous.text) && /^[A-Za-z\d]/u.test(run.text);
    const gap = run.x - (previous.x + previous.width);
    const nearby = gap < Math.max(12, (previous.style?.fontSize ?? 10) * 1.5);
    if (needsSpace && nearby && !previous.text.endsWith(' ') && !run.text.startsWith(' ')) previous.text += ' ';
  }
  runs.push(run);
}

/** PDF text streams are often column-major or mark every cell as EOL; rebuild visual rows from coordinates. */
export function groupPdfItems(items: PdfPositionedRun[]): PdfLine[] {
  const sorted = [...items].sort((left, right) => right.y - left.y || left.x - right.x);
  const groups: Array<{ y: number; items: PdfPositionedRun[]; fontSize: number }> = [];

  for (const item of sorted) {
    const fontSize = item.style?.fontSize ?? 10;
    let best: typeof groups[number] | undefined;
    let bestDistance = Number.POSITIVE_INFINITY;
    for (let index = Math.max(0, groups.length - 4); index < groups.length; index += 1) {
      const group = groups[index];
      const distance = Math.abs(group.y - item.y);
      const tolerance = Math.max(3, Math.min(group.fontSize, fontSize) * 0.42);
      if (distance <= tolerance && distance < bestDistance) {
        best = group;
        bestDistance = distance;
      }
    }
    if (best) {
      best.items.push(item);
      best.y = (best.y * (best.items.length - 1) + item.y) / best.items.length;
      best.fontSize = Math.max(best.fontSize, fontSize);
    } else {
      groups.push({ y: item.y, items: [item], fontSize });
    }
  }

  return groups
    .sort((left, right) => right.y - left.y)
    .map((group) => {
      const runs: PdfRun[] = [];
      for (const item of [...group.items].sort((left, right) => left.x - right.x)) appendPdfRun(runs, { text: item.text, style: item.style, x: item.x, width: item.width });
      return { y: group.y, runs };
    })
    .filter((line) => line.runs.some((run) => run.text.trim()));
}

export function positionPdfTextItems(
  items: Array<unknown>,
  fontStyles: Record<string, { fontFamily?: string }>,
): PdfPositionedRun[] {
  const positioned: PdfPositionedRun[] = [];
  for (const rawItem of items) {
    if (!rawItem || typeof rawItem !== 'object' || !('str' in rawItem)) continue;
    const item = rawItem as PdfTextItemLike;
    const text = item.str.replace(/\s+/g, ' ');
    if (!text.trim()) continue;
    const fontFamily = fontStyles[item.fontName]?.fontFamily ?? item.fontName;
    const fontSize = Math.max(8, Math.min(48, item.height || Math.hypot(item.transform[0], item.transform[1])));
    positioned.push({
      text,
      x: item.transform[4],
      y: item.transform[5],
      width: item.width,
      style: {
        fontFamily,
        fontSize,
        bold: /bold|black|heavy|semibold/i.test(`${fontFamily} ${item.fontName}`),
        italic: /italic|oblique/i.test(`${fontFamily} ${item.fontName}`),
      },
    });
  }
  return positioned;
}

type Matrix = [number, number, number, number, number, number];

function multiplyMatrix(left: Matrix, right: Matrix): Matrix {
  return [
    left[0] * right[0] + left[2] * right[1],
    left[1] * right[0] + left[3] * right[1],
    left[0] * right[2] + left[2] * right[3],
    left[1] * right[2] + left[3] * right[3],
    left[0] * right[4] + left[2] * right[5] + left[4],
    left[1] * right[4] + left[3] * right[5] + left[5],
  ];
}

function transformPoint(matrix: Matrix, x: number, y: number): [number, number] {
  return [matrix[0] * x + matrix[2] * y + matrix[4], matrix[1] * x + matrix[3] * y + matrix[5]];
}

function clusteredBoundaries(values: number[], tolerance = 1.5): number[] {
  const result: number[] = [];
  for (const value of [...values].sort((a, b) => a - b)) {
    const previous = result.at(-1);
    if (previous === undefined || Math.abs(previous - value) > tolerance) result.push(value);
    else result[result.length - 1] = (previous + value) / 2;
  }
  return result;
}

function rectanglesTouch(left: PdfRectangle, right: PdfRectangle, tolerance = 2): boolean {
  const horizontalOverlap = Math.min(left.maxX, right.maxX) - Math.max(left.x, right.x);
  const verticalOverlap = Math.min(left.maxY, right.maxY) - Math.max(left.minY, right.minY);
  const horizontalGap = Math.max(left.x, right.x) - Math.min(left.maxX, right.maxX);
  const verticalGap = Math.max(left.minY, right.minY) - Math.min(left.maxY, right.maxY);
  return (horizontalOverlap > tolerance && verticalGap <= tolerance)
    || (verticalOverlap > tolerance && horizontalGap <= tolerance);
}

/** Extract visible cell rectangles from PDF drawing instructions. */
export function extractPdfGridRegions(
  operatorList: { fnArray: ArrayLike<number>; argsArray: ArrayLike<unknown> },
  pageWidth: number,
  pageHeight: number,
  codes: PdfOperatorCodes,
): PdfGridRegion[] {
  let matrix: Matrix = [1, 0, 0, 1, 0, 0];
  const stack: Matrix[] = [];
  const rectangles: PdfRectangle[] = [];
  const horizontalBorders: PdfHorizontalBorder[] = [];

  for (let index = 0; index < operatorList.fnArray.length; index += 1) {
    const operation = operatorList.fnArray[index];
    const args = operatorList.argsArray[index] as ArrayLike<unknown> | null;
    if (operation === codes.save) stack.push([...matrix] as Matrix);
    else if (operation === codes.restore) matrix = stack.pop() ?? matrix;
    else if (operation === codes.transform && args) {
      matrix = multiplyMatrix(matrix, Array.from(args).map(Number) as Matrix);
    } else if (operation === codes.constructPath && args) {
      const pathOperations = Array.from(args[0] as ArrayLike<number>);
      const coordinates = Array.from(args[1] as ArrayLike<number>);
      if (pathOperations.length === 2
        && pathOperations[0] === codes.moveTo
        && pathOperations[1] === codes.lineTo
        && coordinates.length >= 4
        && operatorList.fnArray[index + 1] === codes.stroke) {
        const start = transformPoint(matrix, coordinates[0], coordinates[1]);
        const end = transformPoint(matrix, coordinates[2], coordinates[3]);
        if (Math.abs(start[1] - end[1]) <= 2 && Math.abs(start[0] - end[0]) >= 18) {
          horizontalBorders.push({
            x: Math.min(start[0], end[0]),
            maxX: Math.max(start[0], end[0]),
            y: (start[1] + end[1]) / 2,
          });
        }
      }
      if (pathOperations.length !== 1 || pathOperations[0] !== codes.rectangle || coordinates.length < 4) continue;
      const [x, y, width, height] = coordinates;
      const points = [
        transformPoint(matrix, x, y),
        transformPoint(matrix, x + width, y),
        transformPoint(matrix, x, y + height),
        transformPoint(matrix, x + width, y + height),
      ];
      const xs = points.map((point) => point[0]);
      const ys = points.map((point) => point[1]);
      const rectangle = { x: Math.min(...xs), maxX: Math.max(...xs), minY: Math.min(...ys), maxY: Math.max(...ys) };
      const actualWidth = rectangle.maxX - rectangle.x;
      const actualHeight = rectangle.maxY - rectangle.minY;
      if (actualWidth < 18 || actualHeight < 12 || actualWidth > pageWidth * 0.95 || actualHeight > pageHeight * 0.45) continue;
      if (rectangle.maxX < 0 || rectangle.x > pageWidth || rectangle.maxY < 0 || rectangle.minY > pageHeight) continue;
      const duplicate = rectangles.some((other) => Math.abs(other.x - rectangle.x) < 1.5
        && Math.abs(other.maxX - rectangle.maxX) < 1.5
        && Math.abs(other.minY - rectangle.minY) < 1.5
        && Math.abs(other.maxY - rectangle.maxY) < 1.5);
      if (!duplicate) rectangles.push(rectangle);
    }
  }

  const hasHorizontalBorder = (y: number, x: number, maxX: number): boolean => {
    const intervals = horizontalBorders
      .filter((border) => Math.abs(border.y - y) <= 2.5 && border.maxX >= x - 2 && border.x <= maxX + 2)
      .map((border) => [Math.max(x, border.x), Math.min(maxX, border.maxX)] as const)
      .filter(([start, end]) => end > start)
      .sort((left, right) => left[0] - right[0]);
    let covered = 0;
    let intervalStart: number | undefined;
    let intervalEnd: number | undefined;
    for (const [start, end] of intervals) {
      if (intervalStart === undefined || intervalEnd === undefined) {
        intervalStart = start;
        intervalEnd = end;
      } else if (start <= intervalEnd + 2) intervalEnd = Math.max(intervalEnd, end);
      else {
        covered += intervalEnd - intervalStart;
        intervalStart = start;
        intervalEnd = end;
      }
    }
    if (intervalStart !== undefined && intervalEnd !== undefined) covered += intervalEnd - intervalStart;
    return covered >= (maxX - x) * 0.8;
  };

  // Word-to-PDF converters often emit one clipping rectangle per paragraph,
  // even when several paragraphs belong to the same table cell. Join vertically
  // adjacent clips unless a painted horizontal border actually separates them.
  let mergedVertically = true;
  while (mergedVertically) {
    mergedVertically = false;
    mergeSearch: for (let leftIndex = 0; leftIndex < rectangles.length; leftIndex += 1) {
      for (let rightIndex = leftIndex + 1; rightIndex < rectangles.length; rightIndex += 1) {
        const left = rectangles[leftIndex];
        const right = rectangles[rightIndex];
        const sameColumns = Math.abs(left.x - right.x) <= 2 && Math.abs(left.maxX - right.maxX) <= 2;
        if (!sameColumns) continue;
        const sharedY = Math.abs(left.minY - right.maxY) <= 2 ? (left.minY + right.maxY) / 2
          : Math.abs(right.minY - left.maxY) <= 2 ? (right.minY + left.maxY) / 2
            : undefined;
        if (sharedY === undefined || hasHorizontalBorder(sharedY, Math.max(left.x, right.x), Math.min(left.maxX, right.maxX))) continue;
        rectangles[leftIndex] = {
          x: Math.min(left.x, right.x),
          maxX: Math.max(left.maxX, right.maxX),
          minY: Math.min(left.minY, right.minY),
          maxY: Math.max(left.maxY, right.maxY),
        };
        rectangles.splice(rightIndex, 1);
        mergedVertically = true;
        break mergeSearch;
      }
    }
  }

  const remaining = new Set(rectangles.map((_, index) => index));
  const regions: PdfGridRegion[] = [];
  while (remaining.size) {
    const first = remaining.values().next().value as number;
    remaining.delete(first);
    const queue = [first];
    const component: PdfRectangle[] = [];
    while (queue.length) {
      const current = queue.pop()!;
      component.push(rectangles[current]);
      for (const candidate of [...remaining]) {
        if (rectanglesTouch(rectangles[current], rectangles[candidate])) {
          remaining.delete(candidate);
          queue.push(candidate);
        }
      }
    }
    if (component.length < 4) continue;
    const xBoundaries = clusteredBoundaries(component.flatMap((cell) => [cell.x, cell.maxX]));
    const yBoundaries = clusteredBoundaries(component.flatMap((cell) => [cell.minY, cell.maxY])).sort((a, b) => b - a);
    if (xBoundaries.length < 3 || yBoundaries.length < 3) continue;
    regions.push({
      cells: component,
      xBoundaries,
      yBoundaries,
      x: Math.min(...component.map((cell) => cell.x)),
      maxX: Math.max(...component.map((cell) => cell.maxX)),
      minY: Math.min(...component.map((cell) => cell.minY)),
      maxY: Math.max(...component.map((cell) => cell.maxY)),
    });
  }
  return regions.sort((left, right) => right.maxY - left.maxY);
}

function pdfLineCells(line: PdfLine): PdfCellCandidate[] {
  const sorted = [...line.runs].sort((left, right) => left.x - right.x);
  const groups: PdfRun[][] = [];
  for (const run of sorted) {
    const group = groups.at(-1);
    const previous = group?.at(-1);
    const gap = previous ? run.x - (previous.x + previous.width) : 0;
    const threshold = Math.max(8, Math.max(previous?.style?.fontSize ?? 10, run.style?.fontSize ?? 10) * 0.9);
    if (!group || gap > threshold) groups.push([run]); else group.push(run);
  }
  return groups.map((group) => {
    const runs = mergeRuns(group.map(({ text, style }) => ({ text, style })));
    return {
      x: Math.min(...group.map((run) => run.x)),
      endX: Math.max(...group.map((run) => run.x + run.width)),
      runs,
      text: runs.map((run) => run.text).join('').trim(),
      fontSize: Math.max(...group.map((run) => run.style?.fontSize ?? 10)),
    };
  }).filter((cell) => cell.text);
}

function pdfParagraph(line: PdfLine, pageWidth: number, pageNumber: number): DocumentBlock {
  const runs = mergeRuns(line.runs.map(({ text, style }) => ({ text, style })));
  const text = runs.map((run) => run.text).join('').trim();
  const startX = Math.min(...line.runs.map((run) => run.x));
  const endX = Math.max(...line.runs.map((run) => run.x + run.width));
  const fontSize = Math.max(...line.runs.map((run) => run.style?.fontSize ?? 12));
  const centerOffset = Math.abs((startX + endX) / 2 - pageWidth / 2);
  const align: DocumentBlock['align'] = centerOffset < pageWidth * 0.045
    ? 'center' : endX > pageWidth * 0.93 && startX > pageWidth * 0.4 ? 'right' : 'left';
  const looksLikeHeading = fontSize >= 16 || (fontSize >= 14 && line.runs.every((run) => run.style?.bold));
  return {
    text,
    runs,
    kind: looksLikeHeading ? 'heading' : 'paragraph',
    level: looksLikeHeading ? (fontSize >= 20 ? 1 : 2) : undefined,
    align,
    indent: align === 'left' ? Math.min(72, Math.max(0, startX - 36)) : undefined,
    pageNumber,
    fontSize,
  };
}

function compatiblePdfColumns(anchor: PdfCellCandidate[], candidate: PdfCellCandidate[], pageWidth: number): boolean {
  if (anchor.length < 2 || candidate.length < 2) return false;
  const tolerance = Math.max(18, pageWidth * 0.035);
  const matches = candidate.filter((cell) => anchor.some((other) => {
    const startAligned = Math.abs(cell.x - other.x) <= tolerance;
    const endAligned = Math.abs(cell.endX - other.endX) <= tolerance;
    const centerAligned = Math.abs((cell.x + cell.endX) / 2 - (other.x + other.endX) / 2) <= tolerance;
    return startAligned || endAligned || centerAligned;
  })).length;
  return matches >= Math.min(2, anchor.length, candidate.length);
}

function commonColumnCount(rows: PdfCellCandidate[][]): number {
  const counts = new Map<number, number>();
  const multiColumnRows = rows.filter((row) => row.length >= 2);
  (multiColumnRows.length ? multiColumnRows : rows).forEach((row) => counts.set(row.length, (counts.get(row.length) ?? 0) + 1));
  return [...counts.entries()].sort((left, right) => right[1] - left[1] || right[0] - left[0])[0]?.[0] ?? 1;
}

function median(values: number[]): number {
  const sorted = [...values].sort((a, b) => a - b);
  return sorted[Math.floor(sorted.length / 2)] ?? 0;
}

function joinPdfVisualLines(lineRuns: RichRun[][]): RichRun[] {
  const result: RichRun[] = [];
  lineRuns.forEach((runs, lineIndex) => {
    if (lineIndex && result.length && runs.length) {
      const previous = result.at(-1)!.text;
      const next = runs[0].text;
      const separator = /[A-Za-z\d]$/u.test(previous) && /^[A-Za-z\d]/u.test(next) ? ' ' : '';
      if (separator) result.push({ text: separator, style: result.at(-1)?.style });
    }
    result.push(...runs);
  });
  return mergeRuns(result);
}

function pdfTableBlock(lines: PdfLine[], cellRows: PdfCellCandidate[][], pageWidth: number, pageNumber: number): DocumentBlock {
  const columnCount = commonColumnCount(cellRows);
  const completeRows = cellRows.filter((row) => row.length === columnCount);
  const columnStarts = Array.from({ length: columnCount }, (_, index) => median(completeRows.map((row) => row[index].x)));
  const tableStart = Math.min(...columnStarts);
  const tableEnd = Math.max(...cellRows.flat().map((cell) => cell.endX));
  const columnWidths = columnStarts.map((start, index) => Math.max(48, (columnStarts[index + 1] ?? tableEnd) - start));
  const logicalRows: Array<{ line: PdfLine; cells: PdfCellCandidate[]; continuations: PdfCellCandidate[] }> = [];
  cellRows.forEach((cells, index) => {
    if (cells.length >= 2 || !logicalRows.length) logicalRows.push({ line: lines[index], cells, continuations: [] });
    else logicalRows.at(-1)!.continuations.push(...cells);
  });
  const rows: TableRow[] = logicalRows.map(({ line, cells, continuations }, rowIndex) => {
    const usedColumns = new Set<number>();
    const tableCells = cells.map((cell, cellIndex): TableCell => {
      let columnIndex = cellIndex < columnCount ? cellIndex : columnCount - 1;
      if (cells.length !== columnCount) {
        const available = columnStarts.map((start, index) => ({ start, index })).filter(({ index }) => !usedColumns.has(index));
        columnIndex = available.length
          ? available.reduce((best, current) => Math.abs(current.start - cell.x) < Math.abs(best.start - cell.x) ? current : best).index
          : Math.min(cellIndex, columnCount - 1);
      }
      columnIndex = Math.max(0, columnIndex);
      usedColumns.add(columnIndex);
      const paragraph: DocumentBlock = {
        text: cell.text,
        runs: cell.runs,
        kind: 'paragraph',
        fontSize: cell.fontSize,
        pageNumber,
      };
      return { text: cell.text, blocks: [paragraph], columnIndex, verticalAlign: 'middle' };
    }).sort((left, right) => left.columnIndex - right.columnIndex);
    for (const continuation of continuations) {
      const continuationColumn = columnStarts.reduce((best, start, index) => Math.abs(start - continuation.x) < Math.abs(columnStarts[best] - continuation.x) ? index : best, 0);
      const target = tableCells.find((cell) => cell.columnIndex === continuationColumn)
        ?? tableCells.reduce((best, cell) => Math.abs(cell.columnIndex - continuationColumn) < Math.abs(best.columnIndex - continuationColumn) ? cell : best);
      if (!target) continue;
      const paragraph = target.blocks[0];
      paragraph.runs = joinPdfVisualLines([paragraph.runs, continuation.runs]);
      paragraph.text = paragraph.runs.map((run) => run.text).join('');
      target.text = paragraph.text;
    }
    const nextLine = logicalRows[rowIndex + 1]?.line;
    const height = nextLine ? Math.max(22, Math.round(Math.abs(line.y - nextLine.y))) : undefined;
    const firstBold = rowIndex === 0 && cells.length > 0 && cells.every((cell) => cell.runs.every((run) => run.style?.bold));
    return { cells: tableCells, height, isHeader: firstBold };
  });
  const text = rows.map((row) => row.cells.map((cell) => cell.text).join('\t')).join('\n');
  const centered = Math.abs((tableStart + tableEnd) / 2 - pageWidth / 2) < pageWidth * 0.08;
  return {
    text,
    runs: [{ text }],
    kind: 'table',
    pageNumber,
    table: {
      rows,
      columnWidths,
      width: Math.min(pageWidth, tableEnd - tableStart),
      align: centered ? 'center' : tableStart > pageWidth * 0.35 ? 'right' : 'left',
    },
  };
}

function nearestBoundary(boundaries: number[], value: number): number {
  return boundaries.reduce((best, boundary, index) => Math.abs(boundary - value) < Math.abs(boundaries[best] - value) ? index : best, 0);
}

function pdfGridTableBlock(region: PdfGridRegion, lines: PdfLine[], pageWidth: number, pageNumber: number): DocumentBlock {
  const structuralCells = region.cells.filter((cell) => {
    const contained = region.cells.filter((other) => other !== cell
      && other.x >= cell.x - 1 && other.maxX <= cell.maxX + 1
      && other.minY >= cell.minY - 1 && other.maxY <= cell.maxY + 1);
    return contained.length < 2;
  });
  const rowCount = region.yBoundaries.length - 1;
  const rows: TableRow[] = Array.from({ length: rowCount }, (_, rowIndex) => ({
    cells: [],
    height: Math.max(18, Math.round(region.yBoundaries[rowIndex] - region.yBoundaries[rowIndex + 1])),
  }));

  for (const rectangle of structuralCells) {
    const columnIndex = nearestBoundary(region.xBoundaries, rectangle.x);
    const columnEnd = nearestBoundary(region.xBoundaries, rectangle.maxX);
    const rowIndex = nearestBoundary(region.yBoundaries, rectangle.maxY);
    const rowEnd = nearestBoundary(region.yBoundaries, rectangle.minY);
    if (rowIndex >= rowCount || columnEnd <= columnIndex || rowEnd <= rowIndex) continue;
    const visualLines: RichRun[][] = [];
    for (const line of lines.filter((candidate) => candidate.y >= rectangle.minY - 2 && candidate.y <= rectangle.maxY + 2)) {
      const cellRuns = line.runs.filter((run) => {
        const center = run.x + run.width / 2;
        return center >= rectangle.x - 2 && center <= rectangle.maxX + 2;
      });
      if (!cellRuns.length) continue;
      const runs = mergeRuns(cellRuns.map(({ text, style }) => ({ text, style })));
      if (runs.some((run) => run.text.trim())) visualLines.push(runs);
    }
    const joinedRuns = joinPdfVisualLines(visualLines);
    const joinedText = joinedRuns.map((run) => run.text).join('').trim();
    const cellBlocks: DocumentBlock[] = [{
      text: joinedText,
      runs: joinedRuns,
      kind: 'paragraph',
      fontSize: joinedRuns.length ? Math.max(...joinedRuns.map((run) => run.style?.fontSize ?? 10)) : undefined,
      pageNumber,
    }];
    rows[rowIndex].cells.push({
      text: joinedText,
      blocks: cellBlocks,
      columnIndex,
      colSpan: columnEnd - columnIndex > 1 ? columnEnd - columnIndex : undefined,
      rowSpan: rowEnd - rowIndex > 1 ? rowEnd - rowIndex : undefined,
      width: Math.round(rectangle.maxX - rectangle.x),
      verticalAlign: 'middle',
    });
  }
  rows.forEach((row) => {
    row.cells.sort((left, right) => left.columnIndex - right.columnIndex);
    row.isHeader = row.cells.length > 0 && row.cells.every((cell) => cell.blocks.every((block) => block.runs.every((run) => run.style?.bold)));
  });
  const text = rows.map((row) => row.cells.map((cell) => cell.text).join('\t')).join('\n');
  const tableWidth = region.maxX - region.x;
  return {
    text,
    runs: [{ text }],
    kind: 'table',
    pageNumber,
    table: {
      rows,
      columnWidths: region.xBoundaries.slice(0, -1).map((boundary, index) => Math.round(region.xBoundaries[index + 1] - boundary)),
      width: Math.round(tableWidth),
      align: Math.abs((region.x + region.maxX) / 2 - pageWidth / 2) < pageWidth * 0.08 ? 'center' : region.x > pageWidth * 0.35 ? 'right' : 'left',
    },
  };
}

/** Reconstructs table regions from aligned PDF text coordinates. */
export function inferPdfBlocks(
  lines: PdfLine[],
  pageWidth: number,
  pageNumber: number,
  gridRegions: PdfGridRegion[] = [],
): DocumentBlock[] {
  if (gridRegions.length) {
    const result: DocumentBlock[] = [];
    const orderedLines = [...lines].sort((left, right) => right.y - left.y);
    let cursor = 0;
    for (const region of [...gridRegions].sort((left, right) => right.maxY - left.maxY)) {
      const before: PdfLine[] = [];
      while (cursor < orderedLines.length && orderedLines[cursor].y > region.maxY + 2) before.push(orderedLines[cursor++]);
      result.push(...inferPdfBlocks(before, pageWidth, pageNumber));
      const tableLines: PdfLine[] = [];
      while (cursor < orderedLines.length && orderedLines[cursor].y >= region.minY - 2) tableLines.push(orderedLines[cursor++]);
      result.push(pdfGridTableBlock(region, tableLines, pageWidth, pageNumber));
    }
    result.push(...inferPdfBlocks(orderedLines.slice(cursor), pageWidth, pageNumber));
    return result;
  }
  const blocks: DocumentBlock[] = [];
  const cells = lines.map(pdfLineCells);
  let cursor = 0;
  while (cursor < lines.length) {
    if (cells[cursor].length < 2) {
      blocks.push(pdfParagraph(lines[cursor], pageWidth, pageNumber));
      cursor += 1;
      continue;
    }
    let end = cursor + 1;
    let anchor = cells[cursor];
    let alignedMultiColumnRows = 1;
    let continuationRows = 0;
    while (end < lines.length) {
      const verticalGap = Math.abs(lines[end - 1].y - lines[end].y);
      const maxFontSize = Math.max(...cells[end].map((cell) => cell.fontSize), 10);
      if (verticalGap > Math.max(32, maxFontSize * 3)) break;
      if (cells[end].length >= 2 && compatiblePdfColumns(anchor, cells[end], pageWidth)) {
        alignedMultiColumnRows += 1;
        continuationRows = 0;
        if (cells[end].length >= anchor.length) anchor = cells[end];
        end += 1;
        continue;
      }
      // Wrapped text and vertically merged cells often appear as one-column visual rows.
      if (cells[end].length === 1 && continuationRows < 3) {
        continuationRows += 1;
        end += 1;
        continue;
      }
      break;
    }
    if (alignedMultiColumnRows >= 2) {
      blocks.push(pdfTableBlock(lines.slice(cursor, end), cells.slice(cursor, end), pageWidth, pageNumber));
      cursor = end;
    } else {
      blocks.push(pdfParagraph(lines[cursor], pageWidth, pageNumber));
      cursor += 1;
    }
  }
  return blocks;
}

async function parsePdf(data: ArrayBuffer): Promise<{ blocks: DocumentBlock[]; pageCount: number }> {
  const { getDocument, GlobalWorkerOptions, OPS } = await import('pdfjs-dist');
  GlobalWorkerOptions.workerSrc = pdfWorker;
  const pdf = await getDocument({ data }).promise;
  const blocks: DocumentBlock[] = [];

  for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber += 1) {
    const page = await pdf.getPage(pageNumber);
    const viewport = page.getViewport({ scale: 1 });
    const content = await page.getTextContent();
    const fontStyles = content.styles as Record<string, { fontFamily?: string }>;
    const positionedItems = positionPdfTextItems(content.items, fontStyles);
    const pageLines = groupPdfItems(positionedItems);
    const operatorList = await page.getOperatorList();
    const gridRegions = extractPdfGridRegions(operatorList, viewport.width, viewport.height, {
      transform: OPS.transform,
      save: OPS.save,
      restore: OPS.restore,
      constructPath: OPS.constructPath,
      rectangle: OPS.rectangle,
      moveTo: OPS.moveTo,
      lineTo: OPS.lineTo,
      stroke: OPS.stroke,
    });
    blocks.push(...inferPdfBlocks(pageLines, viewport.width, pageNumber, gridRegions));
  }

  return { blocks, pageCount: pdf.numPages };
}

export async function parseDocument(file: File): Promise<ParsedDocument> {
  if (file.size > MAX_SIZE) throw new Error('文件不能超过 30 MB');
  const kind = kindFromFile(file);
  const data = await file.arrayBuffer();

  if (kind === 'docx') {
    const mammoth = await import('mammoth/mammoth.browser');
    let blocks: DocumentBlock[] = [];
    try {
      blocks = await parseDocxXml(data);
    } catch {
      // Some producers emit non-standard packages; Mammoth remains a tolerant fallback.
    }
    const result = blocks.length ? null : await mammoth.convertToHtml({ arrayBuffer: data });
    if (result) blocks = blocksFromHtml(result.value);
    if (!blocks.length) {
      const raw = await mammoth.extractRawText({ arrayBuffer: data });
      blocks = plainBlocks(raw.value);
    }
    if (!blocks.length) throw new Error('未能从 Word 文档中提取到文字');
    return { name: file.name, kind, size: file.size, blocks };
  }

  const parsed = await parsePdf(data);
  if (!parsed.blocks.length) throw new Error('未提取到文字；扫描版 PDF 暂不支持，请先进行 OCR');
  return { name: file.name, kind, size: file.size, ...parsed };
}
