import assert from 'node:assert/strict';
import { test } from 'node:test';
import { placeholderPhoto } from '../examples/placeholder.ts';
import { DeckValidationError, PptxPackage, changeManifest, loadTemplate, planDeck, planEdit, renderDeck, validateDeck } from '../src/index.ts';
import type { DeckSpec, JsonRequest, LlmProvider, SlideSpec, TemplateManifest } from '../src/index.ts';
import { slotSources } from '../src/template/manifest.ts';
import { NS, childElement, childElements, descendants, parseXml, path, rootElement } from '../src/pptx/xml.ts';
import { fitTable, setTable, tableFrameXml } from '../src/render/table.ts';
import type { Element } from '../src/pptx/xml.ts';
import { buildFixturePptx, fixtureManifest, fixtureWithSlide, tableManifest } from './fixture.ts';

const pptx = buildFixturePptx();
const template = loadTemplate(pptx, tableManifest);

const tableSlide = (header: string[], rows: string[][]): SlideSpec => ({ pattern: 'table', slots: { title: 'Breeds', table: { header, rows } } });

function renderTable(slide: SlideSpec, deck: Partial<DeckSpec> = {}): { root: Element; tbl: Element } {
  const result = renderDeck(template, { version: 1, ...deck, slides: [slide] });
  const root = rootElement(parseXml(PptxPackage.load(result.pptx).readText('ppt/slides/slide1.xml')));
  return { root, tbl: descendants(root, NS.a, 'tbl')[0] as Element };
}

const cellText = (cell: Element) =>
  descendants(cell, NS.a, 't')
    .map((node) => node.textContent ?? '')
    .join('');
const rowsOf = (tbl: Element) => childElements(tbl, NS.a, 'tr');
const cellsOf = (row: Element) => childElements(row, NS.a, 'tc');
const fillOf = (cell: Element) => path(cell, [NS.a, 'tcPr'], [NS.a, 'solidFill'], [NS.a, 'srgbClr'])?.getAttribute('val') ?? null;

function scripted(...answers: unknown[]): { llm: LlmProvider; requests: JsonRequest[] } {
  const requests: JsonRequest[] = [];
  return {
    requests,
    llm: {
      async generateJson(request) {
        requests.push(request);
        return answers.shift();
      },
    },
  };
}

test('a table takes the size of its content and keeps the sample rows as its styles', () => {
  const { root, tbl } = renderTable(
    tableSlide(
      ['Breed', 'Size'],
      [
        ['Labrador', 'Large'],
        ['Bulldog', 'Small'],
        ['Collie', 'Medium'],
      ],
    ),
  );

  // Two columns share the sample table's width.
  const columns = childElements(childElement(tbl, NS.a, 'tblGrid') as Element, NS.a, 'gridCol');
  assert.deepEqual(
    columns.map((column) => column.getAttribute('w')),
    ['3000000', '3000000'],
  );

  const rows = rowsOf(tbl);
  assert.deepEqual(
    rows.map((row) => cellsOf(row).map(cellText)),
    [
      ['Breed', 'Size'],
      ['Labrador', 'Large'],
      ['Bulldog', 'Small'],
      ['Collie', 'Medium'],
    ],
  );
  // Header fill, then the two body samples in turn.
  assert.deepEqual(
    rows.map((row) => fillOf(cellsOf(row)[0] as Element)),
    ['00683A', null, 'DCDDDE', null],
  );

  assert.ok(!PptxPackageText(root).includes('SAMPLE'), 'no sample text is left');
  assert.equal(descendants(tbl, 'http://schemas.microsoft.com/office/drawing/2014/main', 'rowId').length, 0, 'copied rows carry no duplicate ids');
  const frame = tbl.parentNode?.parentNode?.parentNode as Element;
  assert.equal(path(frame, [NS.p, 'xfrm'], [NS.a, 'ext'])?.getAttribute('cy'), '1200000', 'frame height follows the rows');
});

function PptxPackageText(root: Element): string {
  return descendants(root, NS.a, 't')
    .map((node) => node.textContent ?? '')
    .join(' ');
}

test('a table can have more columns than its sample', () => {
  const { tbl } = renderTable(tableSlide(['A', 'B', 'C', 'D'], [['1', '2', '3', '4']]));
  assert.equal(childElements(childElement(tbl, NS.a, 'tblGrid') as Element, NS.a, 'gridCol').length, 4);
  assert.deepEqual(
    rowsOf(tbl).map((row) => cellsOf(row).length),
    [4, 4],
  );
  assert.equal(fillOf(cellsOf(rowsOf(tbl)[0] as Element)[3] as Element), '00683A', 'the extra header cell copies the last sample cell');
});

test('a table runs in the reading direction of the deck', () => {
  const slide = tableSlide(['A', 'B'], [['1', '2']]);
  const look = (deck: Partial<DeckSpec>) => {
    const { tbl } = renderTable(slide, deck);
    const firstParagraph = descendants(tbl, NS.a, 'pPr')[0] as Element;
    return [childElement(tbl, NS.a, 'tblPr')?.getAttribute('rtl'), firstParagraph.getAttribute('algn')];
  };
  assert.deepEqual(look({}), ['1', 'r'], 'the fixture template reads right to left');
  assert.deepEqual(look({ direction: 'ltr' }), ['0', 'l']);
});

test('table text takes the formatting the manifest gives it', () => {
  const { tbl } = renderTable(tableSlide(['Breed', 'Size'], [['Labrador', 'Large']]));
  const runProps = (row: number) => descendants(cellsOf(rowsOf(tbl)[row] as Element)[0] as Element, NS.a, 'rPr')[0] as Element;

  const header = runProps(0);
  assert.equal(header.getAttribute('sz'), '1000');
  assert.equal(header.getAttribute('b'), '1');
  // The schema fixes the order of run properties: fill first, typefaces after.
  assert.deepEqual(
    childElements(header).map((child) => child.localName),
    ['solidFill', 'latin', 'ea', 'cs', 'sym'],
  );
  assert.equal(path(header, [NS.a, 'solidFill'], [NS.a, 'srgbClr'])?.getAttribute('val'), 'FFFFFF');
  assert.equal(childElement(header, NS.a, 'latin')?.getAttribute('typeface'), 'Assistant');

  const body = runProps(1);
  assert.equal(body.getAttribute('sz'), '900');
  assert.equal(body.getAttribute('b'), null);
});

test('the rows of a placed table share its height equally, or as they are told to', () => {
  const area = { x: 100000, y: 200000, cx: 6000000, cy: 1200000 };
  const placed = (shares?: number[]) => {
    const frame = rootElement(parseXml(tableFrameXml('9', area, { header: '0E7C7B', band: 'F2F2F2', line: 'D9D9D9' })));
    setTable(frame, { header: ['Station', 'Docks'], rows: [['Tram Square', '24'], ['River Gate', '18']] }, { name: 'table', kind: 'table', shapeId: '9' }, 'ltr');
    fitTable(frame, area, shares);
    const tbl = descendants(frame, NS.a, 'tbl')[0] as Element;
    const extent = path(frame, [NS.p, 'xfrm'], [NS.a, 'ext']);
    return { rows: rowsOf(tbl).map((row) => Number(row.getAttribute('h'))), height: Number(extent?.getAttribute('cy')), above: path(cellsOf(rowsOf(tbl)[0] as Element)[0] as Element, [NS.a, 'tcPr'])?.getAttribute('marT') };
  };
  assert.deepEqual(placed(), { rows: [400000, 400000, 400000], height: 1200000, above: '40000' });
  // A row whose cells take two lines is higher than one whose cells take one: 20, 40 and 40 parts of the height.
  assert.deepEqual(placed([20, 40, 40]), { rows: [240000, 480000, 480000], height: 1200000, above: '24000' });
  // Shares that do not match the rows are not followed.
  assert.deepEqual(placed([1, 2]).rows, [400000, 400000, 400000]);
});

test('table values are validated', () => {
  const check = (slots: SlideSpec['slots']) => validateDeck(tableManifest, { version: 1, slides: [{ pattern: 'table', slots }] });
  const table = (header: string[], rows: string[][]) => ({ title: 'T', table: { header, rows } });

  assert.deepEqual(check(table(['A', 'B'], [['1', '2']])), []);
  assert.match(check(table(['A', 'B'], [['1']]))[0]?.message ?? '', /row 1 has 1 cells; the table has 2 columns/);
  assert.match(check(table([], []))[0]?.message ?? '', /no columns/);
  assert.match(check({ title: 'T', table: 'not a table' })[0]?.message ?? '', /expected a table/);
  assert.match(check({ title: { header: ['A'], rows: [] }, table: { header: ['A', 'B'], rows: [] } })[0]?.message ?? '', /expected text/);

  const big = check(table(['A', 'B', 'C', 'D'], [['1', '2', '3', 'a cell that is too long'], ['1', '2', '3', '4'], ['1', '2', '3', '4'], ['1', '2', '3', '4']]));
  assert.deepEqual(
    big.map((issue) => [issue.severity, issue.message.replace(/\d+/g, 'N')]),
    [
      ['warning', 'the table has N columns; the slot fits N'],
      ['warning', 'the table has N rows; the slot fits N'],
      ['warning', 'a cell is N characters; cells fit about N'],
    ],
  );

  assert.throws(() => renderDeck(template, { version: 1, slides: [{ pattern: 'table', slots: table(['A', 'B'], [['1']]) }] }), DeckValidationError);
});

test('the planner asks for a table as header and rows, and squares up uneven rows', async () => {
  const { llm, requests } = scripted(
    { title: 'T', slides: [{ pattern: 'table', purpose: 'Compare breeds' }] },
    { s1: { title: 'Breeds', table: { header: ['Breed', 'Size'], rows: [['Labrador', 'Large'], ['Bulldog'], ['Collie', 'Medium', 'extra']] } } },
  );
  const { deck } = await planDeck(template, { prompt: 'Compare dog breeds', language: 'en', imageDensity: 'none' }, { llm });

  const schema = (requests[1]?.schema as { properties: { s1: { properties: { table: Record<string, unknown> } } } }).properties.s1.properties.table as {
    properties: { header: { maxItems: number }; rows: { maxItems: number; items: { type: string; maxItems: number } } };
    required: string[];
  };
  assert.deepEqual(schema.required, ['header', 'rows']);
  assert.equal(schema.properties.header.maxItems, 3);
  assert.equal(schema.properties.rows.maxItems, 3);
  assert.equal(schema.properties.rows.items.type, 'array');
  assert.match(requests[0]?.prompt ?? '', /table \(table: at most 3 columns, at most 3 rows, at most 10 characters in a cell\)/);

  assert.deepEqual(deck.slides[0]?.slots.table, {
    header: ['Breed', 'Size'],
    rows: [
      ['Labrador', 'Large'],
      ['Bulldog', ''],
      ['Collie', 'Medium'],
    ],
  });
});

test('an edit shows the model the table as it is', async () => {
  const deck: DeckSpec = { version: 1, language: 'en', direction: 'ltr', slides: [tableSlide(['Breed', 'Size'], [['Labrador', 'Large']])] };
  const { llm, requests } = scripted(
    { summary: 'Added a row.', language: 'en', title: '', slides: [{ from: 1, pattern: 'table', change: 'Add a row for the collie', images: false }] },
    { s1: { title: 'Breeds', table: { header: ['Breed', 'Size'], rows: [['Labrador', 'Large'], ['Collie', 'Medium']] } } },
  );
  const result = await planEdit(template, deck, 'Add a row for the collie', { llm });

  assert.match(requests[0]?.prompt ?? '', /table: table \{"header":\["Breed","Size"\],"rows":\[\["Labrador","Large"\]\]\}/);
  assert.match(requests[1]?.prompt ?? '', /Current content: \{"title":"Breeds","table":\{"header":\["Breed","Size"\]/);
  assert.deepEqual((result.deck.slides[0]?.slots.table as { rows: string[][] }).rows.length, 2);
});

test('a picture slot can be given a larger area than its sample frame', () => {
  const withArea: TemplateManifest = {
    ...fixtureManifest,
    patterns: fixtureManifest.patterns.map((pattern) => ({
      ...pattern,
      slots: pattern.slots.map((slot) =>
        slot.name === 'photo' && slot.kind === 'image' ? { ...slot, imageKind: 'graphic' as const, box: { x: 0.1, y: 0.1, w: 0.5, h: 0.5 } } : slot,
      ),
    })),
  };
  const square = placeholderPhoto(50, 50, [0, 0, 0], [9, 9, 9]);
  const slide: SlideSpec = { pattern: 'content', slots: { title: 'T', body: 'B', note: 'N', photo: { asset: 'chart' } } };
  const result = renderDeck(loadTemplate(pptx, withArea), { version: 1, slides: [slide] }, { assets: { chart: square } });
  const root = rootElement(parseXml(PptxPackage.load(result.pptx).readText('ppt/slides/slide1.xml')));
  const pic = descendants(root, NS.p, 'pic').find((el) => path(el, [NS.p, 'nvPicPr'], [NS.p, 'cNvPr'])?.getAttribute('id') === '4') as Element;
  const xfrm = path(pic, [NS.p, 'spPr'], [NS.a, 'xfrm']) as Element;

  // The area is 4572000 x 2571750 at (914400, 514350); a square picture is centred in it.
  assert.equal(childElement(xfrm, NS.a, 'ext')?.getAttribute('cx'), '2571750');
  assert.equal(childElement(xfrm, NS.a, 'ext')?.getAttribute('cy'), '2571750');
  assert.equal(childElement(xfrm, NS.a, 'off')?.getAttribute('x'), '1914525');
  assert.equal(childElement(xfrm, NS.a, 'off')?.getAttribute('y'), '514350');

  const grouped: TemplateManifest = {
    ...fixtureManifest,
    patterns: fixtureManifest.patterns.map((pattern) => ({
      ...pattern,
      slots: pattern.slots.map((slot) => (slot.name === 'icon' && slot.kind === 'image' ? { ...slot, box: { x: 0, y: 0, w: 0.2, h: 0.2 } } : slot)),
    })),
  };
  const withIcon: SlideSpec = { pattern: 'content', slots: { ...slide.slots, icon: { asset: 'chart' } } };
  assert.throws(() => renderDeck(loadTemplate(pptx, grouped), { version: 1, slides: [withIcon] }, { assets: { chart: square } }), /not inside a group/);
});

test('each row of a grid is mirrored on its own', () => {
  const sources = slotSources(
    {
      id: 'grid',
      sourceSlide: 1,
      description: '',
      slots: ['a1', 'a2', 'a3', 'b1', 'b2', 'b3'].map((name, index) => ({ name, kind: 'text' as const, shapeId: String(index) })),
      sequences: [
        [['a1'], ['a2'], ['a3']],
        [['b1'], ['b2'], ['b3']],
      ],
    },
    true,
  );
  assert.deepEqual(Object.fromEntries(sources), { a1: 'a3', a2: 'a2', a3: 'a1', b1: 'b3', b2: 'b2', b3: 'b1' });
});

test('the columns of a placed table share its width as they are told to, single columns can end on one edge, and cells have their text in the middle', () => {
  const area = { x: 100000, y: 200000, cx: 6000000, cy: 1200000 };
  const placed = (widths?: number[], aligns?: Array<'l' | 'r' | undefined>) => {
    const frame = rootElement(parseXml(tableFrameXml('9', area, { header: '0E7C7B', band: 'F2F2F2', line: 'D9D9D9' })));
    setTable(frame, { header: ['Station', 'Docks', 'Rides'], rows: [['Tram Square', '24', '410'], ['River Gate', '18', '365']] }, { name: 'table', kind: 'table', shapeId: '9' }, 'ltr', aligns);
    fitTable(frame, area, undefined, widths);
    const tbl = descendants(frame, NS.a, 'tbl')[0] as Element;
    return {
      columns: childElements(childElement(tbl, NS.a, 'tblGrid') as Element, NS.a, 'gridCol').map((column) => Number(column.getAttribute('w'))),
      aligns: cellsOf(rowsOf(tbl)[1] as Element).map((cell) => descendants(cell, NS.a, 'pPr')[0]?.getAttribute('algn')),
      heading: cellsOf(rowsOf(tbl)[0] as Element).map((cell) => descendants(cell, NS.a, 'pPr')[0]?.getAttribute('algn')),
      anchors: [...new Set(descendants(tbl, NS.a, 'tcPr').map((props) => props.getAttribute('anchor')))],
    };
  };
  // Left to themselves the columns share the width equally, and every cell starts where reading starts.
  assert.deepEqual(placed(), { columns: [2000000, 2000000, 2000000], aligns: ['l', 'l', 'l'], heading: ['l', 'l', 'l'], anchors: ['ctr'] });
  // A column of names twice as wide as two columns of numbers, which end on one edge, their headings with them.
  const told = placed([200, 100, 100], [undefined, 'r', 'r']);
  assert.deepEqual(told, { columns: [3000000, 1500000, 1500000], aligns: ['l', 'r', 'r'], heading: ['l', 'r', 'r'], anchors: ['ctr'] });
  // The columns always take the whole width, and widths that do not match the columns are not followed.
  assert.equal(placed([1, 1, 1.0001]).columns.reduce((sum, width) => sum + width, 0), 6000000);
  assert.deepEqual(placed([2, 1]).columns, [2000000, 2000000, 2000000]);
});

test('a cell of a figure without letters reads left to right in a deck that reads left to right from a template that reads right to left', () => {
  const directions = (sample: string, deck: Partial<DeckSpec>) => {
    // The sample table's cells read right to left (rtl="1"), or state no direction and take the template's.
    const hebrew = loadTemplate(fixtureWithSlide(3, (xml) => xml.replaceAll(' rtl="0"', sample)), tableManifest);
    const file = renderDeck(hebrew, { version: 1, ...deck, slides: [tableSlide(['Station', 'Change'], [['Tram Square', '+12%'], ['River Gate', '4.6 / 5']])] }).pptx;
    const tbl = descendants(rootElement(parseXml(PptxPackage.load(file).readText('ppt/slides/slide1.xml'))), NS.a, 'tbl')[0] as Element;
    return rowsOf(tbl).flatMap((row) => cellsOf(row).map((cell) => `${cellText(cell)}:${path(cell, [NS.a, 'txBody'], [NS.a, 'p'], [NS.a, 'pPr'])?.getAttribute('rtl') ?? '-'}`));
  };
  // "+12%" in a paragraph that reads right to left shows as "12%+".
  for (const sample of [' rtl="1"', '']) {
    assert.deepEqual(directions(sample, { direction: 'ltr' }), ['Station:0', 'Change:0', 'Tram Square:0', '+12%:0', 'River Gate:0', '4.6 / 5:0'], sample);
  }
  // In a deck that reads as the template does, a figure keeps the direction the template gives it.
  assert.deepEqual(directions(' rtl="1"', {}), ['Station:0', 'Change:0', 'Tram Square:0', '+12%:1', 'River Gate:0', '4.6 / 5:1']);
  assert.deepEqual(directions('', {}), ['Station:0', 'Change:0', 'Tram Square:0', '+12%:-', 'River Gate:0', '4.6 / 5:-']);
});

test('a table that fills its frame keeps the sample\'s height with fewer rows, and its columns of numbers end on the right in a deck read from the left', () => {
  const filling: TemplateManifest = { ...tableManifest, patterns: tableManifest.patterns.map((pattern) => ({ ...pattern, slots: pattern.slots.map((slot) => (slot.kind === 'table' ? { ...slot, fill: true } : slot)) })) };
  const draw = (manifest: TemplateManifest, rows: string[][], deck: Partial<DeckSpec> = {}) => {
    const file = renderDeck(loadTemplate(pptx, manifest), { version: 1, ...deck, slides: [tableSlide(['Station', 'Docks'], rows)] }).pptx;
    const root = rootElement(parseXml(PptxPackage.load(file).readText('ppt/slides/slide1.xml')));
    const frame = descendants(root, NS.p, 'graphicFrame')[0] as Element;
    const tbl = descendants(frame, NS.a, 'tbl')[0] as Element;
    return {
      height: Number(path(frame, [NS.p, 'xfrm'], [NS.a, 'ext'])?.getAttribute('cy')),
      rows: rowsOf(tbl).map((row) => Number(row.getAttribute('h'))),
      aligns: rowsOf(tbl).map((row) => cellsOf(row).map((cell) => path(cell, [NS.a, 'txBody'], [NS.a, 'p'], [NS.a, 'pPr'])?.getAttribute('algn')).join('')),
      anchors: descendants(tbl, NS.a, 'tcPr').map((props) => props.getAttribute('anchor') ?? '-').join(''),
      margins: descendants(tbl, NS.a, 'tcPr').filter((props) => ['marL', 'marR', 'marT', 'marB'].some((name) => props.hasAttribute(name))).length,
    };
  };
  const one = [['Tram Square', '24']];
  // The sample table is three rows of 300,000 EMU: a heading and one row end two thirds of the way down.
  assert.deepEqual(draw(tableManifest, one).rows, [300000, 300000]);
  const filled = draw(filling, one);
  assert.deepEqual([filled.height, filled.rows, filled.anchors], [900000, [450000, 450000], 'ctrctrctrctr']);
  // The space inside its cells is the template's: the rows of 450,000 EMU would otherwise have theirs made tighter.
  assert.equal(filled.margins, 0);
  // The fixture reads right to left: every column starts at the right already. Read from the left, the docks end on the right.
  assert.deepEqual(filled.aligns, ['rr', 'rr']);
  assert.deepEqual(draw(filling, one, { direction: 'ltr' }).aligns, ['lr', 'lr']);
  assert.deepEqual(draw(tableManifest, one, { direction: 'ltr' }).aligns, ['ll', 'll'], 'as before without it');
  // A table of as many rows as the sample, or more, is set as before; only its numbers move.
  const three = [['Tram Square', '24'], ['River Gate', '18']];
  assert.deepEqual(draw(filling, three).rows, draw(tableManifest, three).rows);
  // A studio sets it, and false takes it away.
  const template = loadTemplate(pptx, tableManifest);
  const set = changeManifest(template, [{ op: 'setSlot', pattern: 'table', slot: 'table', fill: true }]);
  assert.deepEqual(set.rejected, []);
  assert.match(set.applied[0]?.message ?? '', /filling its frame/);
  const unset = changeManifest(loadTemplate(pptx, set.manifest), [{ op: 'setSlot', pattern: 'table', slot: 'table', fill: false }]);
  assert.equal('fill' in (unset.manifest.patterns.find((pattern) => pattern.id === 'table')?.slots.find((slot) => slot.name === 'table') ?? {}), false);
  assert.match(changeManifest(template, [{ op: 'setSlot', pattern: 'table', slot: 'title', fill: true }]).rejected[0]?.reason ?? '', /fill does not apply to it/);
});

// 0.10.2: a sample table with merged cells. The rows below are merged as PowerPoint writes them:
// the grid stays whole, a cell that spans says how far (gridSpan, rowSpan), and a cell it covers
// stays in its row (hMerge, vMerge) with its own fill and an empty text that states no style.
const sampleRun = (size: number, bold: boolean, text = 'SAMPLE') => `<a:r><a:rPr lang="en-US" sz="${size}"${bold ? ' b="1"' : ''}/><a:t>${text}</a:t></a:r>`;
const sampleCellXml = (marks: string, runs: string, fill: string) =>
  `<a:tc${marks}><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${runs}<a:endParaRPr/></a:p></a:txBody><a:tcPr>${fill ? `<a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>` : ''}</a:tcPr></a:tc>`;
const sampleRowXml = (cells: string[]) => `<a:tr h="300000">${cells.join('')}</a:tr>`;
/** The fixture with the rows of its sample table replaced. */
const withSampleRows = (rows: string[][]): Uint8Array => fixtureWithSlide(3, (xml) => `${xml.slice(0, xml.indexOf('<a:tr '))}${rows.map(sampleRowXml).join('')}${xml.slice(xml.lastIndexOf('</a:tr>') + '</a:tr>'.length)}`);
/** The table pattern with no text styles of its own: what a cell's text looks like is the sample's to say. */
const plainTableManifest: TemplateManifest = {
  ...tableManifest,
  patterns: tableManifest.patterns.map((pattern) => (pattern.id === 'table' ? { ...pattern, slots: pattern.slots.map((slot) => (slot.kind === 'table' ? { name: slot.name, kind: slot.kind, shapeId: slot.shapeId } : slot)) } : pattern)),
};
const builtFrom = (sample: Uint8Array, header: string[], rows: string[][]) => {
  const result = renderDeck(loadTemplate(sample, plainTableManifest), { version: 1, slides: [tableSlide(header, rows)] });
  const tbl = descendants(rootElement(parseXml(PptxPackage.load(result.pptx).readText('ppt/slides/slide1.xml'))), NS.a, 'tbl')[0] as Element;
  const sizeOf = (cell: Element) => descendants(cell, NS.a, 'rPr')[0]?.getAttribute('sz') ?? null;
  const boldOf = (cell: Element) => descendants(cell, NS.a, 'rPr')[0]?.getAttribute('b') ?? null;
  return {
    tbl,
    texts: rowsOf(tbl).map((row) => cellsOf(row).map(cellText)),
    fills: rowsOf(tbl).map((row) => cellsOf(row).map(fillOf)),
    sizes: rowsOf(tbl).map((row) => cellsOf(row).map(sizeOf)),
    bolds: rowsOf(tbl).map((row) => cellsOf(row).map(boldOf)),
    marks: descendants(tbl, NS.a, 'tc').flatMap((cell) => ['gridSpan', 'rowSpan', 'hMerge', 'vMerge'].filter((name) => cell.hasAttribute(name))),
  };
};

test('a sample table with merged cells gives its styles, and the table built from it has none merged', () => {
  const merged = withSampleRows([
    // A heading over two columns, and a third.
    [sampleCellXml(' gridSpan="2"', sampleRun(1600, true) + sampleRun(1600, true), '00683A'), sampleCellXml(' hMerge="1"', '', '00683A'), sampleCellXml('', sampleRun(1600, true), '00683A')],
    // A label over two rows; the row under it is shaded, the covered cell too.
    [sampleCellXml(' rowSpan="2"', sampleRun(1500, false), ''), sampleCellXml('', sampleRun(1400, false), ''), sampleCellXml('', sampleRun(1400, false), '')],
    [sampleCellXml(' vMerge="1"', '', 'DCDDDE'), sampleCellXml('', sampleRun(1400, false), 'DCDDDE'), sampleCellXml('', sampleRun(1400, false), 'DCDDDE')],
  ]);
  const built = builtFrom(merged, ['Breed', 'Size', 'Coat'], [['Labrador', 'Large', 'Short'], ['Bulldog', 'Small', 'Short'], ['Collie', 'Medium', 'Long']]);
  assert.deepEqual(built.texts, [['Breed', 'Size', 'Coat'], ['Labrador', 'Large', 'Short'], ['Bulldog', 'Small', 'Short'], ['Collie', 'Medium', 'Long']], 'one cell for each column of each row, with its own text');
  assert.deepEqual(built.marks, [], 'no cell of the table is merged');
  // Every cell keeps the fill PowerPoint kept for it: the heading across, the shading of every second row down.
  assert.deepEqual(built.fills, [['00683A', '00683A', '00683A'], [null, null, null], ['DCDDDE', 'DCDDDE', 'DCDDDE'], [null, null, null]]);
  // A covered cell states no text style: it takes that of the cell that covers it. The heading's second cell
  // takes the heading's, and the label merged down two rows is the label in both.
  assert.deepEqual(built.sizes, [['1600', '1600', '1600'], ['1500', '1400', '1400'], ['1500', '1400', '1400'], ['1500', '1400', '1400']]);
  assert.deepEqual(built.bolds[0], ['1', '1', '1']);
  // A table with more columns than the sample copies the last cell of each row, covered or not.
  const last = withSampleRows([
    [sampleCellXml('', sampleRun(1600, true), '00683A'), sampleCellXml(' gridSpan="2"', sampleRun(1600, true), '00683A'), sampleCellXml(' hMerge="1"', '', '00683A')],
    [sampleCellXml('', sampleRun(1400, false), ''), sampleCellXml('', sampleRun(1400, false), ''), sampleCellXml('', sampleRun(1400, false), '')],
  ]);
  const wider = builtFrom(last, ['A', 'B', 'C', 'D'], [['1', '2', '3', '4']]);
  assert.deepEqual([wider.texts[0], wider.sizes[0], wider.fills[0], wider.marks], [['A', 'B', 'C', 'D'], ['1600', '1600', '1600', '1600'], ['00683A', '00683A', '00683A', '00683A'], []]);
});

test('a sample row that is all covered from above takes its text from the row above', () => {
  const covered = withSampleRows([
    [sampleCellXml('', sampleRun(1600, true), '00683A'), sampleCellXml('', sampleRun(1600, true), '00683A'), sampleCellXml('', sampleRun(1600, true), '00683A')],
    [sampleCellXml(' rowSpan="2"', sampleRun(1500, false), ''), sampleCellXml(' rowSpan="2"', sampleRun(1400, false), ''), sampleCellXml(' rowSpan="2"', sampleRun(1300, false), '')],
    [sampleCellXml(' vMerge="1"', '', 'DCDDDE'), sampleCellXml(' vMerge="1"', '', 'DCDDDE'), sampleCellXml(' vMerge="1"', '', 'DCDDDE')],
  ]);
  const built = builtFrom(covered, ['A', 'B', 'C'], [['1', '2', '3'], ['4', '5', '6']]);
  assert.deepEqual(built.marks, []);
  assert.deepEqual(built.texts[2], ['4', '5', '6']);
  // Each covered cell takes the text of the cell that covers it, in its own column, and keeps its own shading.
  assert.deepEqual([built.sizes[2], built.fills[2]], [['1500', '1400', '1300'], ['DCDDDE', 'DCDDDE', 'DCDDDE']]);

});

// 0.11.0: what 0.10.2 built from a merged sample, set right. A covered cell is built as the cell
// that covers it, and a row that is one merged area is no sample of a heading or of a body row.
const HEAD = '00683A';
const head = (marks = '', text = 'SAMPLE') => sampleCellXml(marks, sampleRun(1600, true, text), HEAD);
const plain = (marks = '', size = 1400, fill = '') => sampleCellXml(marks, sampleRun(size, false), fill);
/** A covered cell as PowerPoint writes one: an empty text and no properties at all. */
const bare = (marks: string) => `<a:tc${marks}><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></a:txBody><a:tcPr/></a:tc>`;
const looksOf = (built: ReturnType<typeof builtFrom>) => built.sizes.map((row, index) => `${row.join(' ')}${built.bolds[index]?.[0] === '1' ? ' bold' : ''} ${built.fills[index]?.map((fill) => fill ?? '-').join(' ')}`);

test('a cell that a merged area covered is built as the cell that covers it', () => {
  // PowerPoint draws a merged area by its first cell, which alone states the rule under it, its room and where its text sits.
  const ruled = `<a:tc gridSpan="3"><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${sampleRun(1600, true)}</a:p></a:txBody><a:tcPr marL="45720" marR="45720" anchor="b"><a:lnB w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:lnB><a:solidFill><a:srgbClr val="${HEAD}"/></a:solidFill></a:tcPr></a:tc>`;
  const written = withSampleRows([
    [head(), ruled, bare(' hMerge="1"'), bare(' hMerge="1"')],
    [plain(), plain(), plain(), plain()],
  ]);
  const built = builtFrom(written, ['A', 'B', 'C', 'D'], [['1', '2', '3', '4']]);
  const heading = cellsOf(rowsOf(built.tbl)[0] as Element).slice(1).map((cell) => {
    const props = childElement(cell, NS.a, 'tcPr') as Element;
    return [props.getAttribute('anchor'), props.getAttribute('marL'), childElements(props).map((part) => part.localName).join(' ')];
  });
  assert.deepEqual(heading, [['b', '45720', 'lnB solidFill'], ['b', '45720', 'lnB solidFill'], ['b', '45720', 'lnB solidFill']], 'the rule runs under every column, and each cell has the room and the fill of the heading');
  assert.deepEqual([built.sizes[0], built.bolds[0], built.fills[0], built.marks], [['1600', '1600', '1600', '1600'], ['1', '1', '1', '1'], [HEAD, HEAD, HEAD, HEAD], []]);

  // What a covered cell states itself stays: its own fill, over the rule and the room of the cell that covers it.
  const shaded = withSampleRows([
    [head(), ruled, `<a:tc hMerge="1"><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></a:txBody><a:tcPr marL="9"><a:solidFill><a:srgbClr val="DCDDDE"/></a:solidFill></a:tcPr></a:tc>`, bare(' hMerge="1"')],
    [plain(), plain(), plain(), plain()],
  ]);
  const third = cellsOf(rowsOf(builtFrom(shaded, ['A', 'B', 'C', 'D'], [['1', '2', '3', '4']]).tbl)[0] as Element)[2] as Element;
  const stated = childElement(third, NS.a, 'tcPr') as Element;
  assert.deepEqual([stated.getAttribute('marL'), stated.getAttribute('anchor'), childElements(stated).map((part) => part.localName), fillOf(third)], ['9', 'b', ['lnB', 'solidFill'], 'DCDDDE']);

  // A label merged down two rows, set bold: it is bold in every row, where every second row took its neighbour's plain text.
  const label = withSampleRows([
    [head(), head(), head()],
    [sampleCellXml(' rowSpan="2"', sampleRun(1500, true), ''), plain(), plain()],
    [bare(' vMerge="1"'), plain('', 1400, 'DCDDDE'), plain('', 1400, 'DCDDDE')],
  ]);
  const labelled = builtFrom(label, ['A', 'B', 'C'], [['1', '2', '3'], ['4', '5', '6'], ['7', '8', '9']]);
  assert.deepEqual(labelled.bolds.slice(1).map((row) => row[0]), ['1', '1', '1']);
  assert.deepEqual(labelled.sizes.slice(1), [['1500', '1400', '1400'], ['1500', '1400', '1400'], ['1500', '1400', '1400']]);

  // A block of two columns and two rows: each of its four cells is the block's first.
  const block = withSampleRows([
    [head(), head(), head()],
    [plain('', 1300), sampleCellXml(' gridSpan="2" rowSpan="2"', sampleRun(2000, false), 'FFF2CC'), bare(' rowSpan="2" hMerge="1"')],
    [plain('', 1300), bare(' gridSpan="2" vMerge="1"'), bare(' hMerge="1" vMerge="1"')],
  ]);
  const blocked = builtFrom(block, ['A', 'B', 'C'], [['1', '2', '3'], ['4', '5', '6']]);
  assert.deepEqual([blocked.sizes.slice(1), blocked.fills.slice(1), blocked.marks], [[['1300', '2000', '2000'], ['1300', '2000', '2000']], [[null, 'FFF2CC', 'FFF2CC'], [null, 'FFF2CC', 'FFF2CC']], []]);

  // A block across a whole body row and the row under it: both are body rows, where the second took the white bold text of the heading.
  const across = withSampleRows([
    [head(), head(), head()],
    [sampleCellXml(' gridSpan="3" rowSpan="2"', sampleRun(1500, false), 'E8F1F0'), bare(' rowSpan="2" hMerge="1"'), bare(' rowSpan="2" hMerge="1"')],
    [bare(' gridSpan="3" vMerge="1"'), bare(' hMerge="1" vMerge="1"'), bare(' hMerge="1" vMerge="1"')],
  ]);
  assert.deepEqual(looksOf(builtFrom(across, ['A', 'B', 'C'], [['1', '2', '3'], ['4', '5', '6']])), [`1600 1600 1600 bold ${HEAD} ${HEAD} ${HEAD}`, '1500 1500 1500 E8F1F0 E8F1F0 E8F1F0', '1500 1500 1500 E8F1F0 E8F1F0 E8F1F0']);
});

test('a row that is one merged area is no sample of a heading or of a body row, and a heading may be two rows deep', () => {
  const texts = { header: ['A', 'B', 'C'], rows: [['1', '2', '3'], ['4', '5', '6'], ['7', '8', '9']] };
  const white = '1400 1400 1400 - - -';
  const grey = '1400 1400 1400 DCDDDE DCDDDE DCDDDE';
  const heading = `1600 1600 1600 bold ${HEAD} ${HEAD} ${HEAD}`;
  const body = [plain(), plain(), plain()];
  const banded = [plain('', 1400, 'DCDDDE'), plain('', 1400, 'DCDDDE'), plain('', 1400, 'DCDDDE')];
  const title = [sampleCellXml(' gridSpan="3"', sampleRun(2400, true), 'F4A259'), bare(' hMerge="1"'), bare(' hMerge="1"')];
  const built = (rows: string[][]) => looksOf(builtFrom(withSampleRows(rows), texts.header, texts.rows));

  // A title over the table: the row of column headings under it is the heading, where it was every second body row.
  assert.deepEqual(built([title, [head(), head(), head()], body, banded]), [heading, white, grey, white]);
  // One merged cell at the top with the body right under it is the heading itself, merged across: each
  // column's heading has its look. The rows under it are set alike, their shading aside, so neither is a heading.
  const across = [head(' gridSpan="3"'), bare(' hMerge="1"'), bare(' hMerge="1"')];
  assert.deepEqual(built([across, body, banded]), [heading, white, grey, white]);
  assert.deepEqual(built([across, body]), [heading, white, white, white]);
  // The heading of a group of rows, right under the column headings: the rows of the body are the body.
  assert.deepEqual(built([[head(), head(), head()], title, body, banded]), [heading, white, grey, white]);
  // A sample that has nothing else under its heading gives that row, each cell as the cell that covers it.
  assert.deepEqual(built([[head(), head(), head()], title]), [heading, '2400 2400 2400 bold F4A259 F4A259 F4A259', '2400 2400 2400 bold F4A259 F4A259 F4A259', '2400 2400 2400 bold F4A259 F4A259 F4A259']);

  // A heading two rows deep, with a cell that reaches down from the first into the second: the second is the
  // row of headings, one to a column, and the cell that reaches down is in it.
  const reaching = built([
    [sampleCellXml(' rowSpan="2"', sampleRun(1800, true), HEAD), sampleCellXml(' gridSpan="2"', sampleRun(1600, true), HEAD), bare(' hMerge="1"')],
    [bare(' vMerge="1"'), sampleCellXml('', sampleRun(1200, true), HEAD), sampleCellXml('', sampleRun(1200, true), HEAD)],
    body,
    banded,
  ]);
  assert.deepEqual(reaching, [`1800 1200 1200 bold ${HEAD} ${HEAD} ${HEAD}`, white, grey, white]);
  // The same with no cell that reaches down: the second row looks like the first and not like the body.
  const alike = built([
    [head(), sampleCellXml(' gridSpan="2"', sampleRun(1600, true), HEAD), bare(' hMerge="1"')],
    [head(), head(), head()],
    body,
    banded,
  ]);
  assert.deepEqual(alike, [heading, white, grey, white]);
  // A heading across two columns right over the body is one row of headings: the body starts under it.
  const over = built([[head(), sampleCellXml(' gridSpan="2"', sampleRun(1600, true), HEAD), bare(' hMerge="1"')], body, banded]);
  assert.deepEqual(over, [heading, white, grey, white]);

  // A sample with no merged cell is read as it always was: the first row, then the next two in turn.
  assert.deepEqual(built([[head(), head(), head()], body, banded, [plain('', 900), plain('', 900), plain('', 900)]]), [heading, white, grey, white]);
});

test('what a table cannot be built from is said with its slide and its slot', () => {
  // A table slot that points at a text box: a render that goes ahead names the place.
  const wrong: TemplateManifest = {
    ...tableManifest,
    patterns: tableManifest.patterns.map((pattern) => (pattern.id === 'table' ? { ...pattern, slots: pattern.slots.filter((slot) => slot.kind === 'table').map((slot) => ({ ...slot, shapeId: '2' })) } : pattern)),
  };
  const slide: SlideSpec = { pattern: 'table', slots: { table: { header: ['A'], rows: [['1']] } } };
  assert.throws(() => renderDeck(loadTemplate(pptx, wrong), { version: 1, slides: [slide, slide] }), /^Error: slide 1 \/ table: table slots must point at a table$/);
});
