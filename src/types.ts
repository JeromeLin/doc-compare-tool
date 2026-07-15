export type DocumentKind = 'pdf' | 'docx' | 'text';

export interface TextStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  fontSize?: number;
  fontFamily?: string;
  verticalAlign?: 'super' | 'sub';
}

export interface RichRun {
  text: string;
  style?: TextStyle;
}

export interface TableBorder {
  color: string;
  width: number;
  style: 'solid' | 'dashed' | 'dotted' | 'double' | 'none';
}

export interface TableCell {
  text: string;
  blocks: DocumentBlock[];
  columnIndex: number;
  colSpan?: number;
  rowSpan?: number;
  width?: number;
  background?: string;
  verticalAlign?: 'top' | 'middle' | 'bottom';
  borders?: Partial<Record<'top' | 'right' | 'bottom' | 'left', TableBorder>>;
}

export interface TableRow {
  cells: TableCell[];
  height?: number;
  isHeader?: boolean;
}

export interface DocumentTable {
  rows: TableRow[];
  columnWidths?: number[];
  width?: number;
  align?: 'left' | 'center' | 'right';
  borders?: Partial<Record<'top' | 'right' | 'bottom' | 'left' | 'insideH' | 'insideV', TableBorder>>;
}

export interface DocumentBlock {
  text: string;
  runs: RichRun[];
  kind: 'paragraph' | 'heading' | 'list-item' | 'table';
  level?: number;
  ordered?: boolean;
  listIndex?: number;
  align?: 'left' | 'center' | 'right' | 'justify';
  indent?: number;
  pageNumber?: number;
  fontSize?: number;
  table?: DocumentTable;
}

export interface ParsedDocument {
  name: string;
  kind: DocumentKind;
  size: number;
  blocks: DocumentBlock[];
  pageCount?: number;
}

export type EditType = 'equal' | 'insert' | 'delete';

export interface Edit<T> {
  type: EditType;
  value: T;
  oldIndex?: number;
  newIndex?: number;
}

export type RowType = 'equal' | 'insert' | 'delete' | 'modify';

export interface InlinePart {
  text: string;
  changed: boolean;
  style?: TextStyle;
}

export interface DiffRow {
  id: string;
  type: RowType;
  left?: DocumentBlock;
  right?: DocumentBlock;
  leftNo?: number;
  rightNo?: number;
  leftParts?: InlinePart[];
  rightParts?: InlinePart[];
}
