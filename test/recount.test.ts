// 0.11.0: recountBudgets counts again what still shows the reading before 0.11.0, and nothing else.
// That reading gave a placeholder which takes the size of its text from its slide layout 14 pt,
// and one which takes its place from there no room at all.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import * as fontkit from 'fontkit';
import { changeManifest, checkManifest, fontkitMetrics, inspectTemplate, loadTemplate, measuredBudgets } from '../src/index.ts';
import type { ManifestChange, TemplateManifest } from '../src/index.ts';
import { changeWith } from '../src/template/change.ts';
import { placeholdersPptx, withPart, withRunProperties, withSlides } from './by-hand.ts';
import { buildFixturePptx, fixtureManifest } from './fixture.ts';
import { openFonts } from './fonts.ts';

const pptx = placeholdersPptx();
const empty: TemplateManifest = { version: 1, name: 'by hand', language: 'en', direction: 'ltr', patterns: [] };
/** A manifest as a studio on 0.10.2 made it: the file read as its slides alone state it. */
const before = (file: Uint8Array, changes: ManifestChange[]): TemplateManifest => {
  const template = loadTemplate(file, empty);
  const made = changeWith(template, changes, inspectTemplate(template.pkg, { inherited: false }));
  assert.deepEqual(made.rejected, []);
  return made.manifest;
};
/** The same manifest as a studio makes it today. */
const today = (file: Uint8Array, changes: ManifestChange[]): TemplateManifest => {
  const made = changeManifest(loadTemplate(file, empty), changes);
  assert.deepEqual(made.rejected, []);
  return made.manifest;
};
const recount = (file: Uint8Array, manifest: TemplateManifest, change: Partial<Extract<ManifestChange, { op: 'recountBudgets' }>> = {}) => changeManifest(loadTemplate(file, manifest), [{ op: 'recountBudgets', ...change }]);
const slot = (manifest: TemplateManifest, pattern: string, name: string) => manifest.patterns.find((entry) => entry.id === pattern)?.slots.find((entry) => entry.name === name) as unknown as Record<string, unknown> | undefined;
const budget = (manifest: TemplateManifest, pattern: string, name: string) => [slot(manifest, pattern, name)?.maxChars, slot(manifest, pattern, name)?.size];

const content: ManifestChange[] = [
  { op: 'addPattern', slide: 2, id: 'content' },
  { op: 'addSlot', pattern: 'content', shape: '2', role: 'title' },
  { op: 'addSlot', pattern: 'content', shape: '3', role: 'list' },
];
/** The fixture with other words in the title of slide 2, or under the title of slide 1. */
const titled = (text: string) => withSlides(pptx, [2], (xml) => xml.replace('<a:t>Where we are</a:t>', `<a:t>${text}</a:t>`));
const under = (text: string) => withSlides(pptx, [1], (xml) => xml.replace('<a:t>The plan for 2027</a:t>', `<a:t>${text}</a:t>`));
const cover = (role: 'number' | 'text'): ManifestChange[] => [
  { op: 'addPattern', slide: 1, id: 'cover' },
  { op: 'addSlot', pattern: 'cover', shape: '3', role, name: 'figure' },
];

test('a manifest as 0.10.2 made it is counted again, and one made today has nothing to count', () => {
  const stored = before(pptx, content);
  assert.deepEqual([budget(stored, 'content', 'title'), budget(stored, 'content', 'list')], [[12, 14], [100, 14]], 'the length of each sample, at 14 pt');
  const again = recount(pptx, stored);
  assert.deepEqual(again.manifest, today(pptx, content));

  // Made today: every slot has what its shape gives.
  const made = today(pptx, content);
  assert.equal(recount(pptx, made).rejected[0]?.reason, 'no text slot of the template has a budget to count again: 2 are counted already');
  // And what was set on it since stays: an area with its paragraphs counted, a budget set by hand or from a measurement.
  const set = changeManifest(loadTemplate(pptx, made), [
    { op: 'setSlot', pattern: 'content', slot: 'list', box: { x: 0.05, y: 0.25, w: 0.9, h: 0.6 } },
    { op: 'setSlot', pattern: 'content', slot: 'title', maxChars: 30 },
  ]);
  assert.deepEqual(set.rejected, []);
  assert.equal(recount(pptx, set.manifest).rejected[0]?.reason, 'no text slot of the template has a budget to count again: 2 are counted already');
  assert.equal(recount(pptx, set.manifest, { pattern: 'content', slot: 'title' }).rejected[0]?.reason, '"title" has no budget to count again: its budget and its size are what its shape gives already, or were set since');
});

test('a title is no figure whatever its sample shows, and a figure keeps the budget of its sample', () => {
  // A short title with a digit in it was kept at the length of its sample for good.
  for (const sample of ['Q3 2025', '2025 plan', 'FY24 recap']) {
    const file = titled(sample);
    const stored = before(file, content);
    assert.deepEqual(budget(stored, 'content', 'title'), [sample.length, 14]);
    assert.deepEqual(slot(recount(file, stored).manifest, 'content', 'title'), slot(today(file, content), 'content', 'title'), sample);
  }

  // A number made today holds what its sample shows, with no digit in it or with its unit in words: nothing to count.
  for (const sample of ['87%', 'XX%', '$12.5 million', '1,250,000 users']) {
    const file = under(sample);
    const made = today(file, cover('number'));
    assert.deepEqual(budget(made, 'cover', 'figure'), [sample.length, 32]);
    assert.equal(recount(file, made).rejected[0]?.reason, 'no text slot of the template has a budget to count again: 1 is counted already', sample);
  }
  // One stored before keeps its budget and is read at its size, and the sentence says why the budget stayed.
  const figure = recount(under('87%'), before(under('87%'), cover('number')));
  assert.deepEqual(budget(figure.manifest, 'cover', 'figure'), [3, 32]);
  assert.equal(figure.applied[0]?.message, 'Counted again from the shapes. "cover": "figure" 3 characters as before, read at 32 pt where it was 14 (kept as the budget of a figure: set maxChars if it is running text).');
  // A short text with a digit that is no title reads as a figure too: the manifest keeps no role, and the sentence says how to set it.
  const phase = recount(under('Phase 2'), before(under('Phase 2'), cover('text')));
  assert.deepEqual(budget(phase.manifest, 'cover', 'figure'), [7, 32]);
  assert.match(phase.applied[0]?.message ?? '', /kept as the budget of a figure/);
  // A longer text is running text, digit or none.
  const words = recount(pptx, before(pptx, cover('text')));
  assert.deepEqual(budget(words.manifest, 'cover', 'figure'), budget(today(pptx, cover('text')), 'cover', 'figure'));
  assert.equal(words.applied[0]?.message, 'Counted again from the shapes. "cover": "figure" 17 to 74 characters, read at 32 pt where it was 14.');
});

test('a placeholder moved by hand had the budget of its box at 14 pt: it is counted down to what the box holds', () => {
  // The body of slide 2 with a place of its own; the size of its text is still its layout's.
  const moved = withSlides(pptx, [2], (xml) => xml.replace(/(<p:ph idx="1"\/><\/p:nvPr><\/p:nvSpPr>)<p:spPr\/>/, '$1<p:spPr><a:xfrm><a:off x="457200" y="1714500"/><a:ext cx="8229600" cy="4114800"/></a:xfrm></p:spPr>'));
  const stored = before(moved, content);
  const was = slot(stored, 'content', 'list')?.maxChars as number;
  assert.ok(was > 1000, 'the box, counted at 14 pt');
  const again = recount(moved, stored);
  const now = slot(again.manifest, 'content', 'list')?.maxChars as number;
  assert.deepEqual(slot(again.manifest, 'content', 'list'), slot(today(moved, content), 'content', 'list'));
  assert.ok(now < was / 4, 'about a fifth of it at 32 pt');
  assert.match(again.applied[0]?.message ?? '', new RegExp(`"list" ${was} to ${now} characters, read at 32 pt where it was 14`));
});

test('the items of a row are counted together, and each gets the least any of them holds', () => {
  // Slide 3 as two columns: two content placeholders that state their place, at the 28 pt of their layout.
  const column = (id: number, idx: number, x: number, lines: string[]) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Column ${id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph sz="half" idx="${idx}"/></p:nvPr></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${x}" y="1700000"/><a:ext cx="4038600" cy="4400000"/></a:xfrm></p:spPr>` +
    `<p:txBody><a:bodyPr/><a:lstStyle/>${lines.map((text) => `<a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p>`).join('')}</p:txBody></p:sp>`;
  const columns = withPart(
    withSlides(pptx, [3], (xml) => xml.replace(/<p:sp><p:nvSpPr><p:cNvPr id="3"[\s\S]*?<\/p:sp>/, column(3, 1, 457200, ['Longer hours', 'More docks']) + column(4, 2, 4648200, ['A family pass', 'Cheaper weekends']))),
    'ppt/slides/_rels/slide3.xml.rels',
    (xml) => xml.replace(/slideLayout\d+\.xml/, 'slideLayout4.xml'),
  );
  const two: ManifestChange[] = [
    { op: 'addPattern', slide: 3, id: 'two' },
    { op: 'addSlot', pattern: 'two', shape: '2', role: 'title' },
    { op: 'addSlot', pattern: 'two', shape: '3', role: 'list', name: 'col1Text' },
    { op: 'addSlot', pattern: 'two', shape: '4', role: 'list', name: 'col2Text' },
    { op: 'setRepeat', pattern: 'two', item: 'col' },
  ];
  const stored = before(columns, two);
  assert.deepEqual([budget(stored, 'two', 'col1Text'), budget(stored, 'two', 'col2Text')], [[720, 14], [720, 14]]);
  const fresh = today(columns, two.slice(0, 3));

  const again = recount(columns, stored);
  assert.match(again.applied[0]?.message ?? '', /"col1Text" 720 to 176 characters, read at 28 pt where it was 14 \(in each of the 2 cols\)\.$/);
  assert.deepEqual([budget(again.manifest, 'two', 'col1Text'), budget(again.manifest, 'two', 'col2Text')], [[176, 28], [176, 28]]);
  assert.deepEqual(budget(again.manifest, 'two', 'col1Text'), budget(fresh, 'two', 'col1Text'), 'what a slot made from the shape today has');
  // Naming the slot of one item counts that slot of every item, as any change to a row does.
  const one = recount(columns, stored, { pattern: 'two', slot: 'col2Text' });
  assert.deepEqual([budget(one.manifest, 'two', 'col1Text'), budget(one.manifest, 'two', 'col2Text'), budget(one.manifest, 'two', 'title')], [[176, 28], [176, 28], [19, 14]]);
  assert.match(recount(columns, again.manifest).rejected[0]?.reason ?? '', /^no text slot of the template has a budget to count again: 3 are counted already$/);
});

test('a slot that is left as it is is told why, by its own reason', () => {
  const closing: ManifestChange[] = [
    { op: 'addPattern', slide: 5, id: 'closing' },
    { op: 'addSlot', pattern: 'closing', shape: '2', role: 'title' },
    { op: 'addSlot', pattern: 'closing', shape: '3', role: 'subtitle' },
    { op: 'setSlot', pattern: 'closing', slot: 'title', empty: 'keep' },
    { op: 'setSlot', pattern: 'closing', slot: 'subtitle', deckField: 'contact' },
  ];
  const stored = before(pptx, closing);
  const why = (change: Partial<Extract<ManifestChange, { op: 'recountBudgets' }>>, manifest = stored, file = pptx) => recount(file, manifest, change).rejected[0]?.reason;
  assert.equal(why({ pattern: 'closing', slot: 'title' }), '"title" has no budget to count again: nothing is written in its shape, which the pattern keeps as the template shows it or takes off the slide');
  assert.equal(why({ pattern: 'closing', slot: 'subtitle' }), '"subtitle" has no budget to count again: it is a deck field, whose text is one value for the whole deck');
  assert.equal(why({ pattern: 'closing' }), 'no text slot of "closing" has a budget to count again: 1 is a deck field; 1 keeps or drops its shape');
  assert.equal(why({}), 'no text slot of the template has a budget to count again: 1 is a deck field; 1 keeps or drops its shape');
  const dropped = changeManifest(loadTemplate(pptx, stored), [{ op: 'setSlot', pattern: 'closing', slot: 'title', empty: 'drop' }]).manifest;
  assert.match(why({ pattern: 'closing', slot: 'title' }, dropped) ?? '', /nothing is written in its shape/);

  // A slot that points at a shape its slide does not have, and one with no budget.
  const astray: TemplateManifest = {
    ...empty,
    patterns: [
      {
        id: 'content',
        sourceSlide: 2,
        description: 'x',
        slots: [
          { name: 'title', kind: 'text', shapeId: '99', size: 14, maxChars: 12 },
          { name: 'list', kind: 'text', shapeId: '3', size: 14 },
        ],
      },
    ],
  };
  assert.equal(why({ pattern: 'content', slot: 'title' }, astray), '"title" has no budget to count again: it points at no text of its slide');
  assert.equal(why({ pattern: 'content', slot: 'list' }, astray), '"list" has no budget to count again: it states no budget');
  assert.equal(why({}, astray), 'no text slot of the template has a budget to count again: 1 states no budget; 1 points at no text of its slide');

  // A template whose shapes state their own place and size, and a slot that is no text.
  const drawn = buildFixturePptx();
  assert.equal(why({}, fixtureManifest, drawn), 'no text slot of the template has a budget to count again: 1 has a shape that states its own place and size; 1 is a deck field; 2 state no budget');
  const picture = fixtureManifest.patterns.flatMap((pattern) => pattern.slots.filter((entry) => entry.kind === 'image').map((entry) => ({ pattern: pattern.id, slot: entry.name })))[0];
  assert.ok(picture);
  assert.equal(why(picture, fixtureManifest, drawn), `"${picture.slot}" has no budget to count again: only a text slot has a budget of characters`);
});

test('the sentence names the size a budget was counted at, where a slot sets one', () => {
  const sized: TemplateManifest = { ...empty, patterns: [{ id: 'content', sourceSlide: 2, description: 'x', slots: [{ name: 'title', kind: 'text', shapeId: '2', size: 14, maxChars: 12, fontSize: 28 }] }] };
  const again = recount(withRunProperties(pptx), sized);
  assert.deepEqual(slot(again.manifest, 'content', 'title'), { name: 'title', kind: 'text', shapeId: '2', size: 44, maxChars: 110, fontSize: 28 });
  assert.equal(again.applied[0]?.message, 'Counted again from the shapes. "content": "title" 12 to 110 characters at the 28 pt the slot sets (its shape is read at 44 pt where it was 14).');
});

test('a template loaded with its fonts is measured: a budget set from a measurement is what it was', () => {
  const files = openFonts();
  const fonts = fontkitMetrics(fontkit, { ...files, '+mn-lt': files.Calibri as Uint8Array[], '+mj-lt': files.Calibri as Uint8Array[] });
  const fits = new Map(measuredBudgets(loadTemplate(pptx, today(pptx, content), { fonts })).map((entry) => [entry.slot, entry.suggested]));
  assert.ok(fits.has('title') && fits.has('list'), 'both slots are set in a typeface that was supplied');
  const warned = (manifest: TemplateManifest) => checkManifest(loadTemplate(pptx, manifest, { fonts })).filter((issue) => issue.message.startsWith('has a budget of '));

  // Counted with the fonts, a stored manifest gets what fits, and the check of its budgets has nothing to say.
  const stored = before(pptx, content);
  const again = changeManifest(loadTemplate(pptx, stored, { fonts }), [{ op: 'recountBudgets' }]);
  assert.match(again.applied[0]?.message ?? '', /^Counted again from the shapes, and measured with the template's fonts\. /);
  assert.deepEqual([slot(again.manifest, 'content', 'title')?.maxChars, slot(again.manifest, 'content', 'list')?.maxChars], [fits.get('title'), fits.get('list')]);
  assert.deepEqual(warned(again.manifest), []);
  // Without them it gets the estimate from the size of the box, which the measurer finds too much here.
  assert.notDeepEqual(slot(recount(pptx, stored).manifest, 'content', 'title')?.maxChars, fits.get('title'));

  // A studio that had measured on 0.10.2 stored these budgets beside the 14 pt: they are what they were, and the size is read.
  const measured = changeWith(
    loadTemplate(pptx, stored),
    [...fits].map(([name, maxChars]): ManifestChange => ({ op: 'setSlot', pattern: 'content', slot: name, maxChars })),
    inspectTemplate(loadTemplate(pptx, stored).pkg, { inherited: false }),
  ).manifest;
  const kept = changeManifest(loadTemplate(pptx, measured, { fonts }), [{ op: 'recountBudgets' }]);
  assert.equal(
    kept.applied[0]?.message,
    `Counted again from the shapes, and measured with the template's fonts. "content": "title" ${fits.get('title')} characters as before, read at 44 pt where it was 14; "list" ${fits.get('list')} characters as before, read at 32 pt where it was 14.`,
  );
});
