// 0.11.0: a placeholder with text is read where it stands and at the size it is set, also where its
// slide leaves both to its layout. Before, the studio's reading of such a shape was nothing at the
// corner of the slide, at 14 pt: its budget was the length of its sample.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { PptxPackage, changeManifest, designKit, inspectTemplate, loadTemplate, renderDeck, studioView, styleManifest, validateDeck } from '../src/index.ts';
import type { ManifestChange, TemplateManifest } from '../src/index.ts';
import { freeKitOrReason } from '../src/free/kit.ts';
import { changeWith } from '../src/template/change.ts';
import { frameParts } from '../src/template/compose.ts';
import { scalesWithText, textBudget } from '../src/template/manifest.ts';
import type { TextSlotDef } from '../src/template/manifest.ts';
import { lineRoomOf } from '../src/text/wide.ts';
import { placeholdersPptx, withPart, withPicture, withPicturePlaceholder, withRunProperties, withSlides } from './by-hand.ts';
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

test('what a placeholder is read as where its slide says a part of it, or its paragraphs are set at more than one size', () => {
  const shapes = (file: Uint8Array, slide: number) => inspectTemplate(PptxPackage.load(file)).slides[slide - 1]?.shapes ?? [];
  // A list that opens at its second level: set at 32 pt and at 24 pt, largest first, as the sizes a slide states
  // are listed. Before 0.11.1 the size was that of its first paragraph alone, and its budget was counted at 24 pt.
  const deep = withSlides(pptx, [2], (xml) => xml.replace('<a:p><a:r><a:t>Monthly', '<a:p><a:pPr lvl="2"/><a:r><a:t>Monthly'));
  assert.deepEqual([shapes(deep, 2)[1]?.fontSizes, shapes(deep, 2)[1]?.inherits], [[32, 24], { box: true, fontSize: true }]);
  const list = changeManifest(loadTemplate(deep, empty), [{ op: 'addPattern', slide: 2, id: 'content' }, { op: 'addSlot', pattern: 'content', shape: '3', role: 'list' }]);
  assert.deepEqual([list.rejected, Object.values(slotsOf(list.manifest)).map((slot) => slot?.size)], [[], [32]], 'a slot made from it is counted at the larger');

  // A title whose slide states where it starts and no size: PowerPoint takes a place whole, draws it there with
  // no width, and reads nothing of the layout's place. Before 0.11.1 it was read in the layout's box.
  const stated = '<p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr>';
  const off = withSlides(pptx, [3], (xml) => xml.replace(`${stated.slice(0, -1)}/>`, `${stated}<a:xfrm><a:off x="2743200" y="2743200"/></a:xfrm></p:spPr>`));
  assert.notDeepEqual(off, pptx);
  assert.deepEqual([shapes(off, 3)[0]?.box, shapes(off, 3)[0]?.fontSizes, shapes(off, 3)[0]?.inherits], [{ x: 0.3, y: 0.4, w: 0, h: 0 }, [44], { fontSize: true }]);
  assert.deepEqual(inspectTemplate(PptxPackage.load(off), { inherited: false }).slides[2]?.shapes[0]?.box, { x: 0.3, y: 0.4, w: 0, h: 0 });

  // A picture placeholder that states no place stands where its layout puts it, as a text does: the picture of
  // a photo album. Before 0.11.1 a studio drew it at the corner of the slide with no size.
  const place = { x: 0.5, y: 0.25, w: 0.4, h: 0.6 };
  const album = withPicturePlaceholder(pptx, 2, 'ppt/slideLayouts/slideLayout2.xml', place);
  const picture = shapes(album, 2).find((shape) => shape.kind === 'picture');
  assert.deepEqual([picture?.placeholder, picture?.box, picture?.inherits], ['pic', place, { box: true }]);
  const view = studioView(loadTemplate(album, empty)).slides[1]?.shapes.find((shape) => shape.kind === 'picture');
  assert.deepEqual(view?.box, place);
  // Read by what its slide states alone, it is what it was.
  assert.deepEqual(inspectTemplate(PptxPackage.load(album), { inherited: false }).slides[1]?.shapes.find((shape) => shape.kind === 'picture')?.box, { x: 0, y: 0, w: 0, h: 0 });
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
  // Half the width at half the size: 29 characters a line still, three lines of them now. On a file whose
  // runs state properties, as PowerPoint writes them: the renderer writes the slot's size there.
  const halved = withSlots([{ name: 'title', kind: 'text', shapeId: '2', size: 14, maxChars: 12, fontSize: 22, box: { x: 0.05, y: 0.04, w: 0.45, h: 0.1667 } }]);
  const moved = changeManifest(loadTemplate(withRunProperties(pptx), halved), [{ op: 'recountBudgets' }]);
  assert.deepEqual(slotsOf(moved.manifest).title, { name: 'title', kind: 'text', shapeId: '2', size: 44, maxChars: 69, fontSize: 22, box: { x: 0.05, y: 0.04, w: 0.45, h: 0.1667 } });
  // The fixture's runs state none: its title is shown at the 44 pt of its layout whatever the slot says, and is counted at that.
  assert.deepEqual(slotsOf(recount(halved).manifest).title, { name: 'title', kind: 'text', shapeId: '2', size: 44, maxChars: 22, fontSize: 22, box: { x: 0.05, y: 0.04, w: 0.45, h: 0.1667 } });

  // A deck field, a shape kept as designed and a shape always removed have no budget of their own to count.
  const others = withSlots([
    { name: 'title', kind: 'text', shapeId: '2', size: 14, maxChars: 12, deckField: 'heading' },
    { name: 'list', kind: 'text', shapeId: '3', size: 14, maxChars: 100, empty: 'keep' },
  ]);
  assert.match(recount(others).rejected[0]?.reason ?? '', /^no text slot of the template has a budget to count again/);

  // A big number holds what its sample shows: its budget stays, and it is read at its size ("2027" under the title of the title slide).
  const year = withSlides(pptx, [1], (xml) => xml.replace('<a:t>The plan for 2027</a:t>', '<a:t>2027</a:t>'));
  const figure = changeManifest(loadTemplate(year, withSlots([{ name: 'year', kind: 'text', shapeId: '3', size: 14, maxChars: 4 }], 1)), [{ op: 'recountBudgets' }]);
  assert.deepEqual(slotsOf(figure.manifest).year, { name: 'year', kind: 'text', shapeId: '3', size: 32, maxChars: 4 });
  assert.match(figure.applied[0]?.message ?? '', /"year" 4 characters as before, read at 32 pt where it was 14 \(kept as the budget of a figure/);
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

test('designKit is the same with the reading a caller passes as without one, however the file was read', () => {
  // A studio reads a template once and hands that reading on. From 0.11.0 that reading holds what the
  // placeholders take from their layout, and the composer works on the file as its slides state it.
  const template = loadTemplate(pptx, styleManifest(pptx, { name: 'by hand' }).manifest);
  const alone = designKit(template);
  assert.deepEqual([alone?.base, alone?.baseSlide, alone?.keepable], ['cover', 1, []], 'as 0.10.2 picked it');
  const read = inspectTemplate(template.pkg);
  assert.ok(read.slides.some((slide) => slide.shapes.some((shape) => shape.inherits !== undefined)), 'the reading holds what is inherited');
  assert.deepEqual(designKit(template, read), alone, 'with the default reading');
  assert.deepEqual(designKit(template, inspectTemplate(template.pkg, { inherited: false })), alone, 'with the file read as its slides state it');
  assert.deepEqual(designKit(template, structuredClone(read)), alone, 'with a copy of the reading, as one kept in a store');
  assert.deepEqual(designKit(template, read, 'slide2'), designKit(template, undefined, 'slide2'), 'on a layout asked for by name');
  // The slides the software lays out stand on the same parts.
  const parts = (inspected?: ReturnType<typeof inspectTemplate>) => {
    const made = frameParts(template, undefined, inspected);
    return made && { kit: made.kit, base: made.base.id, slide: made.slide.number, stays: [...made.stays].sort() };
  };
  assert.deepEqual(parts(read), parts());
});

test('a font size that the renderer cannot write is not taken, and no budget is counted at it', () => {
  const titleOf = (file: Uint8Array, manifest: TemplateManifest, text: string) => {
    const xml = PptxPackage.load(renderDeck(loadTemplate(file, manifest), { version: 1, slides: [{ pattern: 'content', slots: { title: text, list: ['One', 'Two'] } }] }).pptx).readText('ppt/slides/slide1.xml');
    return /<p:ph type="title"\/>[\s\S]*?<\/p:sp>/.exec(xml)?.[0] ?? '';
  };
  const size: ManifestChange = { op: 'setSlot', pattern: 'content', slot: 'title', fontSize: 24 };

  // The runs of the fixture state no properties. A size is written in a run's properties, so PowerPoint shows
  // this title at the 44 pt of its layout whatever a slot says: at 24 pt it was told it holds 155 characters.
  const made = drafted();
  const refused = changeManifest(loadTemplate(pptx, made.manifest), [size]);
  assert.equal(refused.applied.length, 0);
  assert.equal(
    refused.rejected[0]?.reason,
    'a font size cannot be set on "title": the text of shape #2 states no properties of its own for a size to be written in, so it keeps the 44 pt its slide layout sets. Set the size in the template\'s file',
  );
  assert.deepEqual(slotsOf(refused.manifest).title, { name: 'title', kind: 'text', shapeId: '2', size: 44, maxChars: 46 });
  assert.doesNotMatch(titleOf(pptx, refused.manifest, 'Where we are'), /sz=/);
  // Taking a size away is always possible, as is any other change of the slot.
  const kept: TemplateManifest = {
    ...empty,
    patterns: [
      {
        id: 'content',
        sourceSlide: 2,
        description: 'x',
        slots: [
          { name: 'title', kind: 'text', shapeId: '2', size: 14, maxChars: 4, fontSize: 24 },
          { name: 'list', kind: 'text', shapeId: '3', size: 14, maxChars: 100 },
        ],
      },
    ],
  };
  const others: ManifestChange[] = [
    { op: 'setSlot', pattern: 'content', slot: 'title', maxParagraphs: 2 },
    { op: 'setSlot', pattern: 'content', slot: 'title', fontSize: null },
  ];
  assert.deepEqual(changeManifest(loadTemplate(pptx, kept), others).rejected, []);
  // A manifest stored with such a size is counted at the size its text is shown at.
  assert.deepEqual([slotsOf(recount(kept).manifest).title?.maxChars, slotsOf(recount(kept).manifest).title?.size], [46, 44]);

  // The same file as PowerPoint writes it, with properties on its runs: the size is taken, counted and written.
  const written = withRunProperties(pptx);
  const taken = changeManifest(loadTemplate(written, made.manifest), [size]);
  assert.deepEqual(taken.rejected, []);
  assert.deepEqual(slotsOf(taken.manifest).title, { name: 'title', kind: 'text', shapeId: '2', size: 44, maxChars: 155, fontSize: 24 });
  assert.match(titleOf(written, taken.manifest, 'Where we are'), /<a:rPr lang="en-US" sz="2400"\/>/);
});

test('small text at a size its layout sets is not counted as enlarged with the text of a deck, which the renderer leaves as it is', () => {
  // The fixture with its bodies at 11 pt, set in the slide master: no run of a slide states that size.
  const small = withPart(pptx, 'ppt/slideMasters/slideMaster1.xml', (xml) => xml.replace(/(<p:bodyStyle><a:lvl1pPr[^>]*>[\s\S]*?<a:defRPr sz=")\d+"/, '$11100"'));
  const draft = (file: Uint8Array) =>
    changeManifest(loadTemplate(file, empty), [
      { op: 'addPattern', slide: 2, id: 'content' },
      { op: 'addSlot', pattern: 'content', shape: '2', role: 'title' },
      { op: 'addSlot', pattern: 'content', shape: '3', role: 'list' },
    ]).manifest;
  const manifest = draft(small);
  const list = slotsOf(manifest).list as unknown as TextSlotDef;
  assert.deepEqual([list.size, list.scales, scalesWithText(list)], [11, false, false]);
  assert.equal(slotsOf(manifest).title?.scales, undefined, 'a title is no body text: nothing is said of it');
  assert.deepEqual(textBudget(list, 1.5), textBudget(list, 1));

  // Three paragraphs, as the slot holds: a deck with larger text is told nothing, and its slide is the same slide.
  const deck = (textScale: number) => ({ version: 1 as const, textScale, slides: [{ pattern: 'content', slots: { title: 'Where we are', list: ['Passes grew by a third', 'Eleven stations opened', 'Unlocking takes two seconds'] } }] });
  assert.deepEqual(validateDeck(manifest, deck(1.5)), []);
  const slide = (textScale: number) => PptxPackage.load(renderDeck(loadTemplate(small, manifest), deck(textScale)).pptx).readText('ppt/slides/slide1.xml');
  assert.equal(slide(1.5), slide(1));

  // A manifest stored before is told so when its budgets are counted again.
  const again = changeManifest(loadTemplate(small, stored()), [{ op: 'recountBudgets' }]);
  assert.deepEqual([slotsOf(again.manifest).list?.size, slotsOf(again.manifest).list?.scales, slotsOf(again.manifest).title?.scales], [11, false, undefined]);
  assert.match(again.applied[0]?.message ?? '', /"list" 100 to \d+ characters, read at 11 pt where it was 14, and not cut for a deck with larger text, which does not enlarge a size that the slide layout sets/);
  // One that says for itself whether the text size of a deck applies keeps what it says.
  const said = stored();
  (said.patterns[0]?.slots[1] as TextSlotDef).scales = true;
  assert.equal(slotsOf(changeManifest(loadTemplate(small, said), [{ op: 'recountBudgets' }]).manifest).list?.scales, true);

  // A slot that states a size is enlarged with the text of a deck, as it always was: the renderer writes that size, times the deck's.
  const written = withRunProperties(small);
  const sized = changeManifest(loadTemplate(written, draft(written)), [{ op: 'setSlot', pattern: 'content', slot: 'list', fontSize: 11 }]);
  assert.deepEqual(sized.rejected, []);
  assert.deepEqual([slotsOf(sized.manifest).list?.scales, scalesWithText(slotsOf(sized.manifest).list as unknown as TextSlotDef)], [undefined, true]);
  assert.match(sized.applied[0]?.message ?? '', /the text size of a deck applies to it now that it states a size/);
  assert.match(PptxPackage.load(renderDeck(loadTemplate(written, sized.manifest), deck(1.5)).pptx).readText('ppt/slides/slide1.xml'), /<a:rPr lang="en-US" sz="1650"\/>/);
  const unsized = changeManifest(loadTemplate(written, sized.manifest), [{ op: 'setSlot', pattern: 'content', slot: 'list', fontSize: null }]);
  assert.equal(slotsOf(unsized.manifest).list?.scales, false);
});
