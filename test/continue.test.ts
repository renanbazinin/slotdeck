import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { MOST_TABLE_ROWS, continueTables, loadTemplate, memoryStore, planDeck, planEdit, presentationTools, renderDeck, validateDeck } from '../src/index.ts';
import type { DeckSpec, JsonRequest, LlmProvider, PatternDef, SlideSpec, TableValue, TemplateManifest } from '../src/index.ts';
import { withLongTables } from '../src/deck/continue.ts';
import { buildFixturePptx, tableManifest } from './fixture.ts';

const root = join(import.meta.dirname, '..');
const manifest = JSON.parse(readFileSync(join(root, 'templates', 'demo.manifest.json'), 'utf8')) as TemplateManifest;
const demo = loadTemplate(new Uint8Array(readFileSync(join(root, 'templates', 'demo.pptx'))), manifest);
const fixture = loadTemplate(buildFixturePptx(), tableManifest);

const rows = (count: number, columns = 4): string[][] => Array.from({ length: count }, (_, at) => Array.from({ length: columns }, (_, column) => (column === 0 ? `Station ${at + 1}` : String((at + 1) * (column + 2)))));
const header = ['Station', 'Docks', 'Bikes', 'Trips'];
const tableOf = (slide: SlideSpec | undefined): TableValue => (slide?.slots.table ?? slide?.slots.b1Table) as TableValue;
const deckOf = (slides: SlideSpec[], more: Partial<DeckSpec> = {}): DeckSpec => ({ version: 1, language: 'en', direction: 'ltr', fields: { organizationDepartment: 'Riverbend' }, ...more, slides });

function scripted(...answers: unknown[]): { llm: LlmProvider; requests: JsonRequest[] } {
  const requests: JsonRequest[] = [];
  return {
    requests,
    llm: {
      async generateJson(request) {
        requests.push(request);
        if (answers.length === 0) throw new Error('the scripted model has no answer left');
        return answers.shift();
      },
    },
  };
}

test("a layout's table longer than its slot goes on over the slides after it, its header on each", () => {
  const long: SlideSpec = { pattern: 'table', slots: { title: 'Docks by station', table: { header, rows: rows(10) }, footnote: 'Source: city data' }, passages: [3] };
  const given = deckOf([{ pattern: 'section', slots: { title: 'Stations', subtitle: 'Docks and trips' } }, long]);
  const before = structuredClone(given);
  const made = continueTables(demo, given);

  // The demo's table holds 4 rows: 10 are 4, 3 and 3, on the slide and the two after it.
  assert.deepEqual(
    made.slides.map((slide) => [slide.pattern, slide.slots.title, tableOf(slide)?.rows.length]),
    [
      ['section', 'Stations', undefined],
      ['table', 'Docks by station', 4],
      ['table', 'Docks by station (cont.)', 3],
      ['table', 'Docks by station (cont.)', 3],
    ],
  );
  assert.deepEqual(
    made.slides.slice(1).map((slide) => tableOf(slide).header),
    [header, header, header],
  );
  assert.deepEqual(
    made.slides.slice(1).flatMap((slide) => tableOf(slide).rows),
    rows(10),
    'every row, once and in order',
  );
  // Every other slot is the slide's own on each; the passages of a document are the first slide's alone.
  assert.deepEqual(
    made.slides.slice(1).map((slide) => [slide.slots.footnote, slide.passages]),
    [
      ['Source: city data', [3]],
      ['Source: city data', undefined],
      ['Source: city data', undefined],
    ],
  );
  assert.deepEqual(given, before, 'the deck given is not changed');
  // Each slide of it is within its slot, and the deck renders.
  assert.deepEqual(validateDeck(demo, made), []);
  assert.ok(renderDeck(demo, made).pptx.length > 0);

  // A deck in Hebrew read from the right says so in Hebrew; a table within its rows, and a deck without a long table, stay as they are.
  assert.deepEqual(
    continueTables(demo, { ...given, language: 'he', direction: 'rtl' }).slides.map((slide) => slide.slots.title),
    ['Stations', 'Docks by station', 'Docks by station (המשך)', 'Docks by station (המשך)'],
  );
  const short = deckOf([{ pattern: 'table', slots: { title: 'Docks', table: { header, rows: rows(4) } } }]);
  assert.equal(continueTables(demo, short), short);
  // A title that says it goes on already is not told so twice.
  assert.equal(continueTables(demo, deckOf([{ ...long, slots: { ...long.slots, title: 'Docks (cont.)' } }])).slides[1]?.slots.title, 'Docks (cont.)');
});

test('a free slide whose one part is its table goes on over slides of the rows it reads well with; one with other parts stays', () => {
  const lone: SlideSpec = { pattern: 'free', blocks: ['table'], slots: { title: 'All stations', b1Table: { header, rows: rows(30) } } };
  const beside: SlideSpec = { pattern: 'free', blocks: ['table', 'note'], slots: { title: 'With a note', b1Table: { header: header.slice(0, 2), rows: rows(30, 2) }, b2Text: 'A note' } };
  const made = continueTables(demo, deckOf([lone, beside]));
  // Alone on a demo slide a table reads well with 14 rows: 30 are three slides of 10.
  assert.deepEqual(
    made.slides.map((slide) => [slide.slots.title, tableOf(slide).rows.length]),
    [
      ['All stations', 10],
      ['All stations (cont.)', 10],
      ['All stations (cont.)', 10],
      ['With a note', 30],
    ],
  );
  assert.deepEqual(
    validateDeck(demo, made).filter((issue) => issue.slide !== undefined && issue.slide <= 3),
    [],
  );
  // Without the template a free slide cannot be laid out, and stays as it is.
  assert.equal(continueTables(manifest, deckOf([lone])).slides.length, 1);
});

test('with continueTables the planner asks for every row and code sets the long table over more slides', async () => {
  const written = {
    s1: { title: 'Breeds', table: { header: ['Breed', 'Size'], rows: rows(8, 2) } },
    s2: { title: 'Sizes', table: { header: ['Size', 'Weight'], rows: [['Large', 'a weight far too long']] } },
  };
  const { llm, requests } = scripted({ title: 'Dogs', slides: [{ pattern: 'table', purpose: 'Compare breeds' }, { pattern: 'table', purpose: 'Sizes' }] }, written, written, written);
  const { deck, warnings } = await planDeck(fixture, { prompt: 'Compare dog breeds', language: 'en', imageDensity: 'none' }, { llm, continueTables: true });

  // The outline and the writer are told the most rows a table is written with; a long table goes back to no one.
  assert.match(requests[0]?.prompt ?? '', new RegExp(`at most ${MOST_TABLE_ROWS} rows`));
  const schema = (requests[1]?.schema as { properties: { s1: { properties: { table: { properties: { rows: { maxItems: number } } } } } } }).properties.s1.properties.table;
  assert.equal(schema.properties.rows.maxItems, MOST_TABLE_ROWS);
  assert.equal(requests.length, 4, 'outline, slides, and two repairs for the long cell alone');
  assert.ok(!requests.slice(2).some((request) => /s1\.table/.test(request.prompt)), 'the long table is not sent back');

  // The fixture's table holds 3 rows: 8 are 3, 3 and 2.
  assert.deepEqual(
    deck.slides.map((slide) => [slide.slots.title, tableOf(slide).rows.length]),
    [
      ['Breeds', 3],
      ['Breeds (cont.)', 3],
      ['Breeds (cont.)', 2],
      ['Sizes', 1],
    ],
  );
  // What is said of the second slide is said of the slide it now is.
  assert.deepEqual(
    warnings.map((issue) => [issue.slide, issue.slot, issue.code]),
    [
      [4, 'table', 'table-cell-long'],
      [1, 'table', 'table-continued'],
    ],
  );
  assert.equal(warnings[1]?.message, "the table's 8 rows go on over 3 slides, this one and the next 2, with its header on each");
});

test('with continueTables what the check finds on a later slide of a table is said of that slide', async () => {
  const breeds = rows(8, 2);
  breeds[6] = ['A breed name far too long for its cell', '7'];
  breeds[7] = ['Station 8', 'TBD'];
  const { llm } = scripted({ title: 'Dogs', slides: [{ pattern: 'table', purpose: 'Compare breeds' }] }, { s1: { title: 'Breeds', table: { header: ['Breed', 'Size'], rows: breeds } } });
  const { deck, warnings } = await planDeck(fixture, { prompt: 'Compare dog breeds', language: 'en', imageDensity: 'none' }, { llm, continueTables: true, maxRepairs: 0 });
  // Rows 7 and 8 are on the third slide of 3, 3 and 2.
  assert.deepEqual(
    warnings.map((issue) => [issue.slide, issue.slot, issue.code]),
    [
      [3, 'table', 'table-cell-long'],
      [3, 'table', 'text-stand-in'],
      [1, 'table', 'table-continued'],
    ],
  );
  assert.deepEqual(
    validateDeck(fixture, deck).map((issue) => [issue.slide, issue.slot, issue.code]),
    [[3, 'table', 'table-cell-long']],
  );
});

test('only a layout of one table is written with more rows: a slide of two tables keeps its own', () => {
  const one = fixture.manifest.patterns.find((pattern) => pattern.id === 'table');
  assert.ok(one);
  const table = one.slots.find((slot) => slot.kind === 'table');
  assert.ok(table);
  const two: PatternDef = { ...one, id: 'two-tables', slots: [...one.slots, { ...table, name: 'second' }] };
  // A table in a row of items is drawn again for a second item.
  const row: PatternDef = { ...one, id: 'table-row', slots: one.slots.map((slot) => (slot === table ? { ...table, name: 't1' } : slot)), repeat: { item: 'table', slots: ['t{n}'], shapes: [[table.shapeId]], min: 1, max: 2 } };
  const longer = withLongTables({ ...fixture, manifest: { ...fixture.manifest, patterns: [one, two, row] } });
  assert.deepEqual(
    longer.manifest.patterns.map((pattern) => pattern.slots.flatMap((slot) => (slot.kind === 'table' ? [slot.maxRows] : []))),
    [[MOST_TABLE_ROWS], [3, 3], [3]],
  );
});

test('with continueTables a slide from a document whose table goes on already is written from the rows it has', async () => {
  const names = ['Harbor', 'Old Town', 'Mill Road', 'Station Square', 'Riverside', 'Market', 'Park Gate', 'University', 'Hospital', 'Airport Road'];
  const table = { header: ['Station', 'Docks', 'Bikes'], rows: names.map((name, at) => [name, String(12 + at), String(5 + at)]) };
  const document = ['Docks by station', '', ['Station\tDocks\tBikes', ...table.rows.map((row) => row.join('\t'))].join('\n'), '', 'The summary of it all is short.'].join('\n');
  const stored = continueTables(
    demo,
    deckOf(
      [
        { pattern: 'table', slots: { title: 'Docks by station', table }, passages: [1] },
        { pattern: 'text-only', slots: { title: 'Summary', body: 'The summary of it all is short.' }, passages: [2] },
      ],
      { document, documentLanguage: 'en' },
    ),
  );
  assert.equal(stored.slides.length, 4);
  const german = (slide: SlideSpec | undefined) => ({ header: ['Station', 'Docks', 'Räder'], rows: tableOf(slide).rows });
  const answer = {
    s1: { title: 'Docks je Station', table: german(stored.slides[0]) },
    s2: { title: 'Docks je Station (Forts.)', table: german(stored.slides[1]) },
    s3: { title: 'Docks je Station (Forts.)', table: german(stored.slides[2]) },
    s4: { title: 'Zusammenfassung', body: 'Die Zusammenfassung ist kurz.' },
  };
  const plan = { summary: 'Translated.', language: 'de', title: '', slides: stored.slides.map((slide, at) => ({ from: at + 1, pattern: slide.pattern, change: 'Translate into German', images: false })) };
  const { llm, requests } = scripted(plan, answer, answer);
  const result = await planEdit(demo, stored, 'Translate the deck into German', { llm, continueTables: true, layout: 'adaptive' });
  // Its text from the document has all ten rows, and the six after its four are on the slides after it: it is written from its own.
  assert.ok(!(requests[1]?.prompt ?? '').includes('Text of s1 from the document'));
  assert.ok((requests[1]?.prompt ?? '').includes('Text of s4 from the document'));
  assert.deepEqual(
    result.deck.slides.flatMap((slide) => (slide.pattern === 'table' ? tableOf(slide).rows.map((row) => row[0]) : [])),
    names,
  );
});

test('without continueTables nothing goes on, and a table over the most rows is written shorter', async () => {
  const answers = () => [{ title: 'Dogs', slides: [{ pattern: 'table', purpose: 'Compare breeds' }] }, { s1: { title: 'Breeds', table: { header: ['Breed', 'Size'], rows: rows(45, 2) } } }];
  const off = await planDeck(fixture, { prompt: 'Compare dog breeds', language: 'en', imageDensity: 'none' }, { llm: scripted(...answers()).llm, maxRepairs: 0 });
  assert.equal(off.deck.slides.length, 1);
  assert.deepEqual(
    off.warnings.map((issue) => issue.message),
    ['the table has 45 rows; the slot fits 3'],
  );

  const on = await planDeck(fixture, { prompt: 'Compare dog breeds', language: 'en', imageDensity: 'none' }, { llm: scripted(...answers()).llm, maxRepairs: 0, continueTables: true });
  assert.equal(on.deck.slides.length, 15);
  assert.deepEqual(
    on.warnings.map((issue) => [issue.slide, issue.message]),
    [
      [1, `the table has 45 rows; the slot fits ${MOST_TABLE_ROWS}`],
      [1, "the table's 45 rows go on over 15 slides, this one and the next 14, with its header on each"],
    ],
  );
});

test('with continueTables a change that makes a table long sets it over more slides, all of them rewritten', async () => {
  const deck = deckOf([
    { pattern: 'table', slots: { title: 'Breeds', table: { header: ['Breed', 'Size'], rows: rows(2, 2) } } },
    { pattern: 'table', slots: { title: 'Sizes', table: { header: ['Size', 'Weight'], rows: rows(1, 2) } } },
  ]);
  const { llm, requests } = scripted(
    { summary: 'Added rows.', language: 'en', title: '', slides: [{ from: 1, pattern: 'table', change: 'Add six breeds', images: false }, { from: 2, pattern: 'table', change: '', images: false }] },
    { s1: { title: 'Breeds', table: { header: ['Breed', 'Size'], rows: rows(8, 2) } } },
  );
  const result = await planEdit(fixture, deck, 'Add six breeds', { llm, continueTables: true });
  const schema = (requests[1]?.schema as { properties: { s1: { properties: { table: { properties: { rows: { maxItems: number } } } } } } }).properties.s1.properties.table;
  assert.equal(schema.properties.rows.maxItems, MOST_TABLE_ROWS);
  assert.deepEqual(
    result.deck.slides.map((slide) => [slide.slots.title, tableOf(slide).rows.length]),
    [
      ['Breeds', 3],
      ['Breeds (cont.)', 3],
      ['Breeds (cont.)', 2],
      ['Sizes', 1],
    ],
  );
  assert.deepEqual(result.rewritten, [1, 2, 3]);
  assert.deepEqual(
    result.warnings.map((issue) => [issue.slide, issue.code]),
    [[1, 'table-continued']],
  );
});

test('with continueTables the chat tools say that a long table adds slides', () => {
  const noModel: LlmProvider = { generateJson: () => Promise.reject(new Error('no model')) };
  const plain = presentationTools({ template: demo, llm: noModel, store: memoryStore() });
  const tables = presentationTools({ template: demo, llm: noModel, store: memoryStore(), continueTables: true });
  const count = (tools: typeof plain) => (tools.definitions[0]?.parameters as { properties: { slide_count: { description: string } } }).properties.slide_count.description;
  assert.ok(!count(plain).includes('table'));
  assert.ok(count(tables).endsWith(" Only a table longer than its slide holds adds slides: it goes on over the slides after its own, and the presentation's warnings say so."));
  assert.ok(!plain.instructions.includes('A long table'));
  assert.ok(tables.instructions.includes('- A long table goes on over the slides after its own by itself, its header on each, even where the user named a number of slides: pass every row the user gave on, and leave none out yourself.'));
});
