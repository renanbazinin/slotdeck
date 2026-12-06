// 0.11.0: a placeholder with text is read where it stands and at the size it is set, also where its
// slide leaves both to its layout. Before, the studio's reading of such a shape was nothing at the
// corner of the slide, at 14 pt: its budget was the length of its sample.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { PptxPackage, changeManifest, inspectTemplate, loadTemplate, studioView, validateDeck } from '../src/index.ts';
import type { ManifestChange, TemplateManifest } from '../src/index.ts';
import { freeKitOrReason } from '../src/free/kit.ts';
import { changeWith } from '../src/template/change.ts';
import { lineRoomOf } from '../src/text/wide.ts';
import { placeholdersPptx, withPicture } from './by-hand.ts';
import { buildFixturePptx, fixtureManifest } from './fixture.ts';

const pptx = placeholdersPptx();
const empty: TemplateManifest = { version: 1, name: 'by hand', language: 'en', direction: 'ltr', patterns: [] };
const drafted = () =>
  changeManifest(loadTemplate(pptx, empty), [
    { op: 'addPattern', slide: 2, id: 'content' },
    { op: 'addSlot', pattern: 'content', shape: '2', role: 'title' },
    { op: 'addSlot', pattern: 'content', shape: '3', role: 'list' },
  ]);
/** The same pattern as a manifest made before 0.11.0 holds it: each budget the length of its sample, each size 14. */
const stored = (): TemplateManifest => ({
  ...empty,
  patterns: [
    {
      id: 'content',
      sourceSlide: 2,
      description: 'A title over a list.',
      slots: [
        { name: 'title', kind: 'text', shapeId: '2', size: 14, maxChars: 12 },
        { name: 'list', kind: 'text', shapeId: '3', size: 14, maxChars: 100, maxParagraphs: 3 },
      ],
    },
  ],
});
const slotsOf = (manifest: TemplateManifest, pattern = 'content'): Record<string, Record<string, unknown> | undefined> => Object.fromEntries((manifest.patterns.find((entry) => entry.id === pattern)?.slots ?? []).map((slot) => [slot.name, slot as unknown as Record<string, unknown>]));
const recount = (manifest: TemplateManifest, change: Partial<Extract<ManifestChange, { op: 'recountBudgets' }>> = {}) => changeManifest(loadTemplate(pptx, manifest), [{ op: 'recountBudgets', ...change }]);

test('a placeholder is read where its layout puts it and at the size it is set, and says that it takes them from there', () => {
  const info = inspectTemplate(PptxPackage.load(pptx));
  const [title, body] = info.slides[1]?.shapes ?? [];
  assert.deepEqual([title?.box, title?.fontSizes, title?.inherits], [{ x: 0.05, y: 0.04, w: 0.9, h: 0.1667 }, [44], { box: true, fontSize: true }]);
  assert.deepEqual([body?.box, body?.fontSizes, body?.inherits], [{ x: 0.05, y: 0.2333, w: 0.9, h: 0.66 }, [32], { box: true, fontSize: true }]);
  // A title slide's title is another placeholder of another layout, with its own place.
  assert.deepEqual(info.slides[0]?.shapes[0]?.box, { x: 0.075, y: 0.3106, w: 0.85, h: 0.2144 });

  // Read by what its own slide states alone, it is what it was before: nothing at the corner, and no size.
  const asStated = inspectTemplate(PptxPackage.load(pptx), { inherited: false });
  assert.deepEqual(asStated.slides[1]?.shapes.map((shape) => [shape.box, shape.fontSizes, 'inherits' in shape]), [
    [{ x: 0, y: 0, w: 0, h: 0 }, [], false],
    [{ x: 0, y: 0, w: 0, h: 0 }, [], false],
  ]);

  // A shape that states its own place and size takes nothing, and is read as it always was: the demo template has no other.
  const demo = new Uint8Array(readFileSync(new URL('../templates/demo.pptx', import.meta.url)));
  assert.deepEqual(inspectTemplate(PptxPackage.load(demo)), inspectTemplate(PptxPackage.load(demo), { inherited: false }));
  // A page number is a placeholder with text too: the fixture's states no size, and takes one. Its layout is a stub and gives it no place.
  const taking = inspectTemplate(PptxPackage.load(buildFixturePptx())).slides.flatMap((slide) => slide.shapes).filter((shape) => shape.inherits !== undefined);
  assert.deepEqual(taking.map((shape) => [shape.placeholder, shape.inherits, shape.box.w]), [['sldNum', { fontSize: true }, 0]]);
});

test('a studio sees such a placeholder where it stands, and a slot made from it has the budget of its box', () => {
  const made = drafted();
  assert.deepEqual(made.rejected, []);
  const slots = slotsOf(made.manifest);
  // 44 pt in nine tenths of a slide 10 inches wide: 29 characters a line, two lines, four fifths of them.
  assert.deepEqual(slots.title, { name: 'title', kind: 'text', shapeId: '2', size: 44, maxChars: 46 });
  assert.deepEqual(slots.list, { name: 'list', kind: 'text', shapeId: '3', size: 32, maxChars: 288, maxParagraphs: 3 });

  const view = studioView(loadTemplate(pptx, made.manifest));
  assert.deepEqual(view.slides[1]?.shapes.map((shape) => [shape.id, shape.box, shape.fontSize]), [
    ['2', { x: 0.05, y: 0.04, w: 0.9, h: 0.1667 }, 44],
    ['3', { x: 0.05, y: 0.2333, w: 0.9, h: 0.66 }, 32],
  ]);

  // A title of ordinary length is no longer told it is three times too long.
  const deck = { version: 1 as const, slides: [{ pattern: 'content', slots: { title: 'A title of ordinary length for a slide', list: ['First point', 'Second point'] } }] };
  assert.deepEqual(validateDeck(made.manifest, deck), []);
  assert.match(validateDeck(stored(), deck)[0]?.message ?? '', /text is 38 characters; the slot fits about 12/);
});

test('recountBudgets counts a stored manifest again, when asked and only then', () => {
  // Any other change leaves the budgets of a stored manifest as they are.
  const touched = changeManifest(loadTemplate(pptx, stored()), [{ op: 'setSlot', pattern: 'content', slot: 'title', description: 'What the slide says.' }]);
  assert.deepEqual([slotsOf(touched.manifest).title?.maxChars, slotsOf(touched.manifest).title?.size], [12, 14]);

  const again = recount(stored());
  assert.deepEqual(again.rejected, []);
  assert.equal(again.applied[0]?.message, 'Counted again from the shapes. "content": "title" 12 to 46 characters, read at 44 pt where it was 14; "list" 100 to 288 characters, read at 32 pt where it was 14.');
  // What a slot made from the shape today has; the number of paragraphs is the manifest's own.
  assert.deepEqual(slotsOf(again.manifest), slotsOf(drafted().manifest));
  assert.deepEqual(again.issues, []);

  // Counted once, there is nothing to count: the same is said of a template whose shapes state their own place and size.
  assert.match(recount(again.manifest).rejected[0]?.reason ?? '', /^no text slot of the template has a budget to count again/);
  assert.match(changeManifest(loadTemplate(buildFixturePptx(), fixtureManifest), [{ op: 'recountBudgets' }]).rejected[0]?.reason ?? '', /^no text slot of the template has a budget to count again/);

  // One pattern, or one slot of it.
  const one = recount(stored(), { pattern: 'content', slot: 'list' });
  assert.deepEqual([slotsOf(one.manifest).title?.maxChars, slotsOf(one.manifest).list?.maxChars], [12, 288]);
  assert.match(recount(stored(), { slot: 'list' }).rejected[0]?.reason ?? '', /name the pattern too/);
  assert.match(recount(stored(), { pattern: 'nowhere' }).rejected[0]?.reason ?? '', /there is no pattern "nowhere"/);
  assert.match(recount(stored(), { pattern: 'content', slot: 'nothing' }).rejected[0]?.reason ?? '', /"content" has no slot "nothing"/);
  assert.match(recount(again.manifest, { pattern: 'content', slot: 'title' }).rejected[0]?.reason ?? '', /^"title" has no budget to count again/);
  assert.match(recount(again.manifest, { pattern: 'content' }).rejected[0]?.reason ?? '', /^no text slot of "content" has a budget to count again/);
});

test('recountBudgets counts in the area and at the size a slot states, and leaves what is no budget of running text', () => {
  const withSlots = (slots: TemplateManifest['patterns'][number]['slots'], slide = 2): TemplateManifest => ({ ...empty, patterns: [{ id: 'content', sourceSlide: slide, description: 'x', slots }] });
  // Half the width at half the size: 29 characters a line still, three lines of them now.
  const moved = recount(withSlots([{ name: 'title', kind: 'text', shapeId: '2', size: 14, maxChars: 12, fontSize: 22, box: { x: 0.05, y: 0.04, w: 0.45, h: 0.1667 } }]));
  assert.deepEqual(slotsOf(moved.manifest).title, { name: 'title', kind: 'text', shapeId: '2', size: 44, maxChars: 69, fontSize: 22, box: { x: 0.05, y: 0.04, w: 0.45, h: 0.1667 } });

  // A deck field, a shape kept as designed and a shape always removed have no budget of their own to count.
  const others = withSlots([
    { name: 'title', kind: 'text', shapeId: '2', size: 14, maxChars: 12, deckField: 'heading' },
    { name: 'list', kind: 'text', shapeId: '3', size: 14, maxChars: 100, empty: 'keep' },
  ]);
  assert.match(recount(others).rejected[0]?.reason ?? '', /^no text slot of the template has a budget to count again/);

  // A big number holds what its sample shows: its budget stays, and it is read at its size ("The plan for 2027", on the title slide).
  const figure = recount(withSlots([{ name: 'year', kind: 'text', shapeId: '3', size: 14, maxChars: 8 }], 1));
  assert.deepEqual(slotsOf(figure.manifest).year, { name: 'year', kind: 'text', shapeId: '3', size: 32, maxChars: 8 });
  assert.match(figure.applied[0]?.message ?? '', /"year" 8 characters as before, read at 32 pt where it was 14/);
});

test('a deck is checked, a variant is derived and a free slide is laid out as before', () => {
  const template = loadTemplate(pptx, stored());
  const pattern = stored().patterns[0] as TemplateManifest['patterns'][number];
  // The check of a deck reads the template as its slides state it: the line a word must fit is not known for such a slot, as before.
  const room = lineRoomOf(template.pkg)(pattern, pattern.slots[0] as Extract<(typeof pattern.slots)[number], { kind: 'text' }>);
  assert.ok(room === undefined || room.width <= 0, 'no line of a stored deck is measured that was not measured before');

  // A variant is worked out on the template as its slides state it, whoever calls for it and however the caller read the file.
  const pictured = withPicture(pptx, [2], { x: 0.55, y: 0.3, w: 0.4, h: 0.5 }, 40);
  const manifest: TemplateManifest = { ...stored(), patterns: [{ ...pattern, slots: [...pattern.slots, { name: 'photo', kind: 'image', imageKind: 'photo', shapeId: '40' }] }] };
  const withPhoto = loadTemplate(pictured, manifest);
  const derive: ManifestChange[] = [{ op: 'derivePattern', pattern: 'content', variant: 'mirror' }, { op: 'derivePattern', pattern: 'content', variant: 'text-only' }];
  const read = changeWith(withPhoto, derive, inspectTemplate(withPhoto.pkg));
  const asStated = changeWith(withPhoto, derive, inspectTemplate(withPhoto.pkg, { inherited: false }));
  assert.deepEqual(read.manifest, asStated.manifest);
  assert.deepEqual([read.applied.map((entry) => entry.message), read.rejected.map((entry) => entry.reason)], [asStated.applied.map((entry) => entry.message), asStated.rejected.map((entry) => entry.reason)]);

  // The slides the software lays out read the size a manifest states for its title. A stored manifest
  // states 14 pt, and they are set by that until it is counted again: nothing changes them unasked.
  const titleSize = (manifest: TemplateManifest) => {
    const kit = freeKitOrReason({ pkg: template.pkg, manifest });
    return typeof kit === 'string' ? kit : kit.title?.size;
  };
  assert.deepEqual([titleSize(stored()), titleSize(recount(stored()).manifest)], [14, 44]);
});
