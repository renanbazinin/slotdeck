import type { TableValue } from '../deck/spec.ts';
import { NS, childElement, childElements, descendants, escapeXmlAttr, removeNode } from '../pptx/xml.ts';
import type { Element } from '../pptx/xml.ts';
import type { Direction, TableSlotDef } from '../template/manifest.ts';
import { setBodyText } from './text.ts';
import type { TextOptions } from './text.ts';

/**
 * Rebuilds a table from the sample table's own rows and cells, so borders, fills and banding
 * stay as designed while the number of rows and columns follows the content.
 *
 * - The first sample row is the header; the body rows that follow are reused in turn.
 * - Columns share the table's width equally.
 * - The table runs in the deck's reading direction, with text aligned to its start.
 * - A sample with merged cells gives its styles like any other, and the table that is built has
 *   none merged: each cell that a merged area covered is built as the cell that covers it (see
 *   {@link sampleCell}), and a row that is one merged area is no sample of a heading or of a body
 *   row (see {@link sampleRowsOf}). From 0.10.2; before, such a sample was refused.
 *
 * `aligns` sets the cells of single columns otherwise: `'r'` for a column of numbers, which are
 * read by their last digits. A column it does not name starts where reading starts.
 *
 * `writing` names the deck's language and the template's direction: in a deck that reads left to
 * right from a template that reads right to left, a cell of a figure without letters ("+12%")
 * reads left to right, as the text of a slide does (see `applyDirection` in text.ts).
 */
export function setTable(frame: Element, table: TableValue, slot: TableSlotDef, direction: Direction, aligns?: ReadonlyArray<'l' | 'r' | undefined>, writing: { language?: string; templateDirection?: Direction } = {}): void {
  const tbl = descendants(frame, NS.a, 'tbl')[0];
  if (frame.localName !== 'graphicFrame' || !tbl) throw new Error('table slots must point at a table');
  const grid = childElement(tbl, NS.a, 'tblGrid');
  const sampleRows = childElements(tbl, NS.a, 'tr');
  const sampleColumns = grid ? childElements(grid, NS.a, 'gridCol') : [];
  if (!grid || sampleRows.length === 0 || sampleColumns.length === 0) throw new Error('the sample table has no rows or columns to copy');
  // The sample as a grid. PowerPoint keeps the grid whole: a cell's place in its row is its column, merged or not.
  const sample = sampleRows.map((row) => childElements(row, NS.a, 'tc'));
  // With two or more body rows the first two carry the banding; a single one is simply repeated.
  const picked = sampleRowsOf(sample);
  const bodySamples = picked.body.length > 0 ? picked.body : [picked.header];

  const doc = tbl.ownerDocument;
  if (!doc) throw new Error('table is detached from its document');
  const prefix = tbl.prefix ? `${tbl.prefix}:` : '';
  const columns = table.header.length;
  const align = direction === 'rtl' ? 'r' : 'l';

  // Columns: equal shares of the original width.
  const width = sampleColumns.reduce((sum, column) => sum + Number(column.getAttribute('w') ?? 0), 0);
  const share = Math.floor(width / columns);
  for (const column of sampleColumns) removeNode(column);
  for (let index = 0; index < columns; index++) {
    const column = doc.createElementNS(NS.a, `${prefix}gridCol`);
    column.setAttribute('w', String(index === columns - 1 ? width - share * (columns - 1) : share));
    grid.appendChild(column);
  }

  const buildRow = (at: number, cells: string[], style: TableSlotDef['headerText']): Element => {
    const row = (sampleRows[at] as Element).cloneNode(true) as Element;
    // Row ids must be unique, and a copied row would repeat its sample's.
    for (const extension of childElements(row, NS.a, 'extLst')) removeNode(extension);
    const sampleCells = sample[at] as Element[];
    if (sampleCells.length === 0) throw new Error('a sample table row has no cells');
    for (const cell of childElements(row, NS.a, 'tc')) removeNode(cell);
    cells.forEach((text, index) => {
      const cell = sampleCell(sample, at, Math.min(index, sampleCells.length - 1));
      const body = childElement(cell, NS.a, 'txBody');
      const cellAlign = aligns?.[index] ?? align;
      const options: TextOptions = { flipAlign: false, align: cellAlign, direction, ...(writing.language ? { language: writing.language } : {}), ...(writing.templateDirection ? { templateDirection: writing.templateDirection } : {}) };
      if (body) setBodyText(body, [text], style ? { ...options, style } : options);
      row.insertBefore(cell, childElement(row, NS.a, 'extLst') ?? null);
    });
    return row;
  };

  const rows = [
    buildRow(picked.header, table.header, slot.headerText),
    ...table.rows.map((cells, index) => buildRow(bodySamples[index % bodySamples.length] as number, cells, slot.bodyText)),
  ];
  for (const row of sampleRows) removeNode(row);
  for (const row of rows) tbl.appendChild(row);

  let props = childElement(tbl, NS.a, 'tblPr');
  if (!props) {
    props = doc.createElementNS(NS.a, `${prefix}tblPr`);
    tbl.insertBefore(props, tbl.firstChild);
  }
  props.setAttribute('rtl', direction === 'rtl' ? '1' : '0');

  // PowerPoint recomputes the frame height from the rows; other viewers use the stored value.
  const extent = descendants(frame, NS.a, 'ext').find((el) => el.parentNode && (el.parentNode as Element).localName === 'xfrm');
  const height = rows.reduce((sum, row) => sum + Number(row.getAttribute('h') ?? 0), 0);
  if (extent && height > 0) extent.setAttribute('cy', String(height));
}

/** What makes a cell part of a merged one: how far it spans, or that a neighbour's span covers it. */
const MERGE_MARKS = ['gridSpan', 'rowSpan', 'hMerge', 'vMerge'];

/** Whether a cell is covered by the span of a neighbour: PowerPoint keeps it in the grid, with an empty text. */
const marked = (cell: Element | undefined, name: 'hMerge' | 'vMerge'): boolean => cell !== undefined && ['1', 'true'].includes(cell.getAttribute(name) ?? '');
const mergedAway = (cell: Element): boolean => marked(cell, 'hMerge') || marked(cell, 'vMerge');

/**
 * Where the cell that covers a place of the sample stands, as its row and its column: the place
 * itself for a cell of its own. A merged area is written at its first cell (`gridSpan`,
 * `rowSpan`); the cells after it in its rows are marked `hMerge`, and those under it `vMerge`. So
 * the cell that covers a place is found along its row to where the area starts, then up.
 */
function coveringAt(sample: ReadonlyArray<readonly Element[]>, row: number, column: number): [row: number, column: number] {
  let c = column;
  while (c > 0 && marked(sample[row]?.[c], 'hMerge')) c--;
  let r = row;
  while (r > 0 && marked(sample[r]?.[c], 'vMerge')) r--;
  return sample[r]?.[c] ? [r, c] : [row, column];
}

/** The fills a cell can state: one of them at most. */
const CELL_FILLS = new Set(['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill']);
/** What a cell's properties hold, in the order a file must have them. */
const CELL_PARTS = ['lnL', 'lnR', 'lnT', 'lnB', 'lnTlToBr', 'lnBlToTr', 'cell3D', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'headers', 'extLst'];

/**
 * The look of a cell that a merged area covered, once it is a cell of its own: what the covering
 * cell states (its borders, its fill, the room inside it, where its text is anchored), under
 * whatever the covered cell states itself. PowerPoint draws a merged area by its first cell, and
 * often writes the cells it covers with no properties at all: built from those alone, a heading
 * across three columns has its rule under the first.
 */
function coveredLook(covering: Element, own: Element | undefined): Element {
  const look = covering.cloneNode(true) as Element;
  if (!own) return look;
  for (let i = 0; i < own.attributes.length; i++) {
    const attribute = own.attributes.item(i);
    if (attribute && !attribute.name.startsWith('xmlns')) look.setAttribute(attribute.name, attribute.value);
  }
  const stated = childElements(own);
  const isFill = (part: Element) => CELL_FILLS.has(part.localName ?? '');
  for (const part of stated) {
    for (const there of childElements(look)) {
      if (there.localName === part.localName || (isFill(part) && isFill(there))) removeNode(there);
    }
  }
  // A part the list does not name goes last, where a file keeps what it adds.
  const order = (part: Element) => {
    const place = CELL_PARTS.indexOf(part.localName ?? '');
    return place < 0 ? CELL_PARTS.length : place;
  };
  const parts = [...childElements(look), ...stated.map((part) => part.cloneNode(true) as Element)].sort((a, b) => order(a) - order(b));
  for (const part of parts) look.appendChild(part);
  return look;
}

/**
 * A copy of the sample cell at a place, as a cell of its own: what merges it with its neighbours
 * is left out, so the table that is built has one cell for each column of each row.
 *
 * A cell that a merged area covers is built as the cell that covers it ({@link coveringAt}): its
 * text style, and its look where the covered cell states none of its own ({@link coveredLook}).
 * So a label merged down two rows is the label in both, a block across a body row is a body row,
 * and a heading across three columns has its rule under all three.
 */
function sampleCell(sample: ReadonlyArray<readonly Element[]>, row: number, column: number): Element {
  const cells = sample[row] as readonly Element[];
  const here = cells[column] as Element;
  const cell = here.cloneNode(true) as Element;
  const [r, c] = coveringAt(sample, row, column);
  const covering = sample[r]?.[c] as Element;
  // A cell marked as covered with nothing that covers it is no merged area a file should have: it takes its text from its row, as before.
  const own = (candidate: Element | undefined): candidate is Element => candidate !== undefined && !mergedAway(candidate);
  const lender = covering !== here ? covering : mergedAway(here) ? (cells.slice(0, column).reverse().find(own) ?? cells.slice(column + 1).find(own)) : undefined;
  const text = lender && childElement(lender, NS.a, 'txBody');
  const empty = childElement(cell, NS.a, 'txBody');
  if (text && empty) cell.replaceChild(text.cloneNode(true), empty);
  else if (text) cell.insertBefore(text.cloneNode(true), cell.firstChild);
  const look = covering !== here ? childElement(covering, NS.a, 'tcPr') : undefined;
  if (look) {
    const stated = childElement(cell, NS.a, 'tcPr');
    const made = coveredLook(look, stated);
    if (stated) cell.replaceChild(made, stated);
    else cell.insertBefore(made, childElement(cell, NS.a, 'extLst') ?? null);
  }
  for (const name of MERGE_MARKS) cell.removeAttribute(name);
  return cell;
}

/**
 * The rows of a sample that a table is built from, by their place in it: the one the heading row
 * copies, and the one or two the body rows copy in turn.
 *
 * In a sample with no merged cell the first row is the heading and the two after it the body, as
 * always. A merged sample is read by what its merges say:
 *
 * - A row that is one merged area across the table, among the rows of the body (the heading of a
 *   group of rows), is no sample of a body row. It is passed over, unless the sample has no other
 *   row to give.
 * - Such a row at the top is the heading itself, merged across, unless the row under it is a row
 *   of headings: one whose text is set otherwise than the text of the row after it, as headings
 *   are set otherwise than a body and one body row is not set otherwise than the next (their
 *   shading aside). Then the row at the top is a title over the table, and is passed over.
 * - A heading can be two rows deep or more. The row under the heading row belongs to it where a
 *   cell of the heading reaches down into it (`rowSpan`), or where the heading row has a cell over
 *   several columns and the row under it looks like it and not like the row after. The table that
 *   is built has one heading row: it copies the last of them, whose cells are one to a column.
 */
function sampleRowsOf(sample: ReadonlyArray<readonly Element[]>): { header: number; body: number[] } {
  const rows = sample.map((_, index) => index);
  if (!sample.some((cells) => cells.some((cell) => MERGE_MARKS.some((name) => cell.hasAttribute(name))))) return { header: 0, body: rows.slice(1, 3) };
  const covering = (row: number) => (sample[row] as readonly Element[]).map((_, column) => coveringAt(sample, row, column));
  const whole = (row: number) => (sample[row] as readonly Element[]).length > 1 && new Set(covering(row).map(([r, c]) => `${r}|${c}`)).size === 1;
  const lookOf = (row: number, shading = true) => covering(row).map(([r, c]) => cellLook(sample[r]?.[c], shading)).join('|');
  /** The rows under a row that are no single merged area, in order. */
  const under = (row: number) => rows.filter((other) => other > row && !whole(other));

  let header = 0;
  if (whole(0)) {
    const [next, after] = under(0);
    if (next !== undefined && after !== undefined && lookOf(next, false) !== lookOf(after, false)) header = next;
  }
  for (;;) {
    const [next, after] = under(header);
    if (next === undefined) break;
    const reaches = covering(next).some(([r]) => r <= header);
    const spans = !whole(header) && (sample[header] as readonly Element[]).some((cell) => Number(cell.getAttribute('gridSpan') ?? 1) > 1);
    const alike = spans && lookOf(next) === lookOf(header) && (after === undefined || lookOf(next) !== lookOf(after));
    if (!reaches && !alike) break;
    header = next;
  }
  const below = under(header).slice(0, 2);
  return { header, body: below.length > 0 ? below : rows.filter((row) => row > header).slice(0, 2) };
}

/**
 * What a cell looks like, as far as a heading differs from a body row: the weight, the size and
 * the colour of its text, and its fill, which is left out where the shading of every second row
 * is not to count.
 */
function cellLook(cell: Element | undefined, shading: boolean): string {
  const props = cell && childElement(cell, NS.a, 'tcPr');
  const fill = shading && props ? childElements(props).find((part) => CELL_FILLS.has(part.localName ?? '')) : undefined;
  const run = cell && (descendants(cell, NS.a, 'rPr')[0] ?? descendants(cell, NS.a, 'endParaRPr')[0]);
  const colour = (element: Element | undefined) => (element ? (descendants(element, NS.a, 'srgbClr')[0]?.getAttribute('val') ?? descendants(element, NS.a, 'schemeClr')[0]?.getAttribute('val') ?? element.localName) : '');
  return [colour(fill), run?.getAttribute('b') ?? '', run?.getAttribute('sz') ?? '', colour(run && childElement(run, NS.a, 'solidFill'))].join(',');
}

/** The area a table's frame takes on its slide, in EMU; `undefined` for a frame that states none. */
export function tableArea(frame: Element): Area | undefined {
  const xfrm = childElement(frame, NS.p, 'xfrm');
  const off = xfrm && childElement(xfrm, NS.a, 'off');
  const ext = xfrm && childElement(xfrm, NS.a, 'ext');
  const area = { x: Number(off?.getAttribute('x')), y: Number(off?.getAttribute('y')), cx: Number(ext?.getAttribute('cx')), cy: Number(ext?.getAttribute('cy')) };
  return Object.values(area).every(Number.isFinite) && area.cx > 0 && area.cy > 0 ? area : undefined;
}

/** A cell that is a number: a sign, a currency, then a digit. */
const NUMBER_CELL = /^[+\-−]?[€$₪£]?\s?\d/;

/**
 * How the columns of a table are aligned where its columns of numbers end on one edge: `'r'` for a
 * column whose every body cell is a number, in a deck that reads left to right. A deck that reads
 * right to left sets every column from the right already, so nothing changes there.
 */
export function numberAligns(table: TableValue, direction: Direction): Array<'l' | 'r' | undefined> | undefined {
  if (direction === 'rtl' || table.rows.length === 0) return undefined;
  const numeric = table.header.map((_, column) => table.rows.every((row) => NUMBER_CELL.test((row[column] ?? '').trim())));
  return numeric.some(Boolean) ? numeric.map((yes) => (yes ? 'r' : undefined)) : undefined;
}

/** An area of the slide in EMU. */
export interface Area {
  x: number;
  y: number;
  cx: number;
  cy: number;
}

/**
 * Puts a table that {@link setTable} has just rebuilt into an area of the slide: the columns
 * share its width and the rows its height. The space kept free inside a cell shrinks with the
 * cell, so that a small table is not all margin. PowerPoint still makes a row taller when its
 * text needs it, so the text size has to suit the row: {@link tableTextSize} says which does.
 *
 * `shares` gives the rows unequal heights, for a table whose cells take more lines in one row
 * than in another: one number for each row, the heading row first, and the rows share the
 * height in these proportions. Left out, they share it equally. `widths` does the same for the
 * columns: one number for each, and the columns share the width in these proportions, so that
 * a column of long names is wider than a column of short numbers.
 *
 * Every cell has its text in the middle of its height: rows that share a height are higher
 * than their text, and text at the top of a high row hangs. `keepMargins` leaves the space kept
 * free inside each cell as the template's table has it: for a table of a layout that fills its
 * frame (`TableSlotDef.fill`), whose cells are as the designer drew them.
 */
export function fitTable(frame: Element, area: Area, shares?: readonly number[], widths?: readonly number[], options: { keepMargins?: boolean } = {}): void {
  const tbl = descendants(frame, NS.a, 'tbl')[0];
  const grid = tbl && childElement(tbl, NS.a, 'tblGrid');
  const xfrm = childElement(frame, NS.p, 'xfrm');
  const off = xfrm && childElement(xfrm, NS.a, 'off');
  const ext = xfrm && childElement(xfrm, NS.a, 'ext');
  if (!tbl || !grid || !off || !ext) throw new Error('a table can only be placed when it has a frame and a grid');
  const columns = childElements(grid, NS.a, 'gridCol');
  const rows = childElements(tbl, NS.a, 'tr');
  if (columns.length === 0 || rows.length === 0) return;
  const width = Math.max(1, Math.round(area.cx));
  const height = Math.max(1, Math.round(area.cy));
  const columnWidth = Math.floor(width / columns.length);
  const whole = shares && shares.length === rows.length && shares.every((share) => share > 0) ? shares.reduce((sum, share) => sum + share, 0) : 0;
  const heights = rows.map((_, index) => Math.floor(whole > 0 ? (height * ((shares as readonly number[])[index] as number)) / whole : height / rows.length));
  // What is kept free above and below the text is one measure for the whole table: the lowest row's.
  const rowHeight = heights.reduce((least, value) => Math.min(least, value), Infinity);
  const across = widths && widths.length === columns.length && widths.every((share) => share > 0) ? widths.reduce((sum, share) => sum + share, 0) : 0;
  const columnWidths = columns.map((_, index) => (across > 0 ? Math.floor((width * ((widths as readonly number[])[index] as number)) / across) : columnWidth));
  columnWidths[columnWidths.length - 1] = width - columnWidths.slice(0, -1).reduce((sum, value) => sum + value, 0);
  columns.forEach((column, index) => column.setAttribute('w', String(columnWidths[index])));
  rows.forEach((row, index) => row.setAttribute('h', String(heights[index])));
  off.setAttribute('x', String(Math.round(area.x)));
  off.setAttribute('y', String(Math.round(area.y)));
  ext.setAttribute('cx', String(width));
  ext.setAttribute('cy', String(heights.reduce((sum, value) => sum + value, 0)));

  // A cell keeps 0.1 inch free at its sides and 0.05 above and below unless it says otherwise.
  const side = Math.min(91440, Math.round(columnWidth * 0.06));
  const above = Math.min(45720, Math.round(rowHeight * 0.1));
  const tight = side < 91440 || above < 45720;
  const doc = tbl.ownerDocument;
  for (const cell of descendants(tbl, NS.a, 'tc')) {
    let props = childElement(cell, NS.a, 'tcPr');
    if (!props && doc) {
      props = doc.createElementNS(NS.a, `${cell.prefix ? `${cell.prefix}:` : ''}tcPr`);
      cell.appendChild(props);
    }
    if (!props) continue;
    props.setAttribute('anchor', 'ctr');
    if (!tight || options.keepMargins) continue;
    props.setAttribute('marL', String(side));
    props.setAttribute('marR', String(side));
    props.setAttribute('marT', String(above));
    props.setAttribute('marB', String(above));
  }
}

/**
 * The text size in points at which one line of text fits a row of a table that shares `height`
 * (EMU) among `rows` rows, and no larger than `most`. Half points, never under 4.
 */
export function tableTextSize(height: number, rows: number, most: number): number {
  const rowHeight = height / Math.max(1, rows);
  const margins = 2 * Math.min(45720, Math.round(rowHeight * 0.1));
  const fits = Math.floor(((rowHeight - margins) / 12700 / 1.25) * 2) / 2;
  return Math.max(4, Math.min(most, fits));
}

/** What a table that the software draws itself looks like: colours as six hex digits. */
export interface TableLook {
  /** Fill of the heading row. */
  header: string;
  /** Fill of every second row. */
  band: string;
  /** The lines between rows. */
  line: string;
}

/**
 * A plain table for a template that has none to copy: a filled heading row, then rows with a
 * line under each and every second one lightly filled. It is a sample for {@link setTable},
 * which gives it the rows, columns and text of a deck; the text takes its look from the slot.
 */
export function tableFrameXml(shapeId: string, area: Area, look: TableLook): string {
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const hex = (value: string) => escapeXmlAttr(value.replace(/^#/, '').toUpperCase());
  const none = (side: string) => `<a:${side} w="0"><a:noFill/></a:${side}>`;
  const under = `<a:lnB w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="${hex(look.line)}"/></a:solidFill><a:prstDash val="solid"/></a:lnB>`;
  const cell = (fill: string) =>
    `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></a:txBody>` +
    `<a:tcPr anchor="ctr">${none('lnL')}${none('lnR')}${none('lnT')}${under}${fill ? `<a:solidFill><a:srgbClr val="${hex(fill)}"/></a:solidFill>` : '<a:noFill/>'}</a:tcPr></a:tc>`;
  const half = Math.floor(Math.round(area.cx) / 2);
  const rowHeight = Math.floor(Math.round(area.cy) / 3);
  const row = (fill: string) => `<a:tr h="${rowHeight}">${cell(fill)}${cell(fill)}</a:tr>`;
  return (
    `<p:graphicFrame xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="${A}">` +
    `<p:nvGraphicFramePr><p:cNvPr id="${escapeXmlAttr(shapeId)}" name="Table"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
    `<p:xfrm><a:off x="${Math.round(area.x)}" y="${Math.round(area.y)}"/><a:ext cx="${Math.round(area.cx)}" cy="${rowHeight * 3}"/></p:xfrm>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>` +
    `<a:tblGrid><a:gridCol w="${half}"/><a:gridCol w="${Math.round(area.cx) - half}"/></a:tblGrid>` +
    `${row(look.header)}${row('')}${row(look.band)}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  );
}
