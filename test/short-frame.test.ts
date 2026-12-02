// 0.11.0: a deck of three to five slides has a frame. Before, a deck under six slides had none but
// its page numbers and footers: a logo drawn on each slide by hand was content, and missing from
// the slides the software lays out.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { unzipSync, zipSync } from 'fflate';
import { placeholderPhoto } from '../examples/placeholder.ts';
import { PptxPackage, designKit, draftManifest, inspectTemplate, loadTemplate, renderDeck, styleManifest } from '../src/index.ts';
import type { ShapeInfo, TemplateInfo } from '../src/index.ts';
import { freeKitOrReason } from '../src/free/kit.ts';
import { frameFacts } from '../src/template/measure.ts';
import { placeholdersPptx, withMoreSlides, withPicture, withSlides, withTextBox } from './by-hand.ts';

const shape = (id: string, kind: ShapeInfo['kind'], box: ShapeInfo['box'], more: Partial<ShapeInfo> = {}): ShapeInfo => ({ id, name: '', kind, box, ...more });
const deckOf = (slides: ShapeInfo[][]): TemplateInfo => ({ slideWidth: 12192000, slideHeight: 6858000, defaultFontSize: 18, slides: slides.map((shapes, index) => ({ number: index + 1, part: `ppt/slides/slide${index + 1}.xml`, layout: '', shapes })) });
const text = (id: string, box: ShapeInfo['box'], sample: string, size: number, more: Partial<ShapeInfo> = {}) => shape(id, 'text', box, { paragraphs: [sample], fontSizes: [size], ...more });
const title = (sample: string) => text('2', { x: 0.05, y: 0.04, w: 0.7, h: 0.16 }, sample, 40);
const body = (sample: string) => text('3', { x: 0.05, y: 0.25, w: 0.9, h: 0.6 }, sample, 20);
const logo = shape('9', 'picture', { x: 0.86, y: 0.03, w: 0.1, h: 0.08 }, { image: { part: 'ppt/media/logo.png', cropped: false, geometry: 'rect' } });
const panel = shape('8', 'picture', { x: 0.4, y: 0.4, w: 0.2, h: 0.2 }, { image: { part: 'ppt/media/panel.png', cropped: false, geometry: 'rect' } });
const foot = text('7', { x: 0.05, y: 0.92, w: 0.4, h: 0.05 }, 'Riverbend · internal', 10);
const cover = (sample = 'Cover') => [text('2', { x: 0.1, y: 0.35, w: 0.8, h: 0.2 }, sample, 54)];
const content = (n: number, ...more: ShapeInfo[]) => [title(`Title ${n}`), body(`Body ${n}`), ...more];

test('in a deck of three to five slides, what repeats in the margins is the frame, on every slide but two and on two at least', () => {
  // Four slides: the logo on the two slides of content is the deck's.
  const four = frameFacts(deckOf([cover(), content(1, logo), content(2, logo), cover('End')]));
  assert.deepEqual([four.short, four.often, four.isFrame(logo)], [true, 2, true]);
  // Five slides: on three. Two is one too few.
  assert.deepEqual([3, 2].map((count) => frameFacts(deckOf([cover(), ...[1, 2, 3].map((n) => content(n, ...(n <= count ? [logo] : []))), cover('End')])).isFrame(logo)), [true, false]);
  assert.equal(frameFacts(deckOf([cover(), content(1, logo), content(2, logo), content(3, logo), cover('End')])).often, 3);
  // Three slides: on two, whichever they are.
  assert.deepEqual([frameFacts(deckOf([[...cover(), logo], content(1, logo), cover('End')])).isFrame(logo), frameFacts(deckOf([cover(), content(1, logo), cover('End')])).isFrame(logo)], [true, false]);
  // One or two slides say nothing of what repeats.
  const two = frameFacts(deckOf([content(1, logo), content(2, logo)]));
  assert.deepEqual([two.short, two.often, two.isFrame(logo)], [false, Infinity, false]);

  // What repeats in the middle of a short deck is content, as before. In a deck of six slides it is the frame, as before.
  assert.equal(frameFacts(deckOf([cover(), content(1, panel), content(2, panel), cover('End')])).isFrame(panel), false);
  const six = frameFacts(deckOf([cover(), content(1, panel), content(2, panel), content(3, panel), content(4), cover('End')]));
  assert.deepEqual([six.short, six.often, six.isFrame(panel)], [false, 3, true]);
  // A placeholder that is empty shows nothing, and has no place: it is no part of a short deck's frame.
  const blank = shape('5', 'shape', { x: 0, y: 0, w: 0, h: 0 }, { placeholder: 'body' });
  assert.equal(frameFacts(deckOf([cover(), content(1, blank), content(2, blank), cover('End')])).isFrame(blank), false);
  // A page number is the frame of any deck.
  const number = shape('6', 'text', { x: 0.9, y: 0.92, w: 0.05, h: 0.05 }, { placeholder: 'sldNum', paragraphs: ['1'] });
  assert.equal(frameFacts(deckOf([content(1, number)])).isFrame(number), true);
});

test('in a short deck a text that repeats in the margins is the deck\'s own, and a title or a body never is', () => {
  // A line at the foot of the slides of content: one value for the whole deck.
  const footed = frameFacts(deckOf([cover(), content(1, foot), content(2, foot), cover('End')]));
  assert.deepEqual([footed.repeatedTexts, footed.fieldTexts], [['Riverbend · internal'], ['Riverbend · internal']]);
  // A label over the title, smaller than the title, is one too.
  const label = text('4', { x: 0.05, y: 0.01, w: 0.3, h: 0.03 }, 'Operations', 11);
  assert.deepEqual(frameFacts(deckOf([cover(), content(1, label), content(2, label), cover('End')])).fieldTexts, ['Operations']);

  // The same sample in every title ("Click to add title") is no field: a title is the largest text of its slide.
  const sameTitle = [title('Click to add title'), body('Body')];
  const titled = frameFacts(deckOf([cover(), sameTitle, [title('Click to add title'), body('Other')], cover('End')]));
  assert.deepEqual([titled.repeatedTexts, titled.fieldTexts], [[], []]);
  // The same sample in every body is content: only what repeats in the margins repeats, in a short deck.
  const sameBody = frameFacts(deckOf([cover(), [title('One'), body('Click to add text')], [title('Two'), body('Click to add text')], cover('End')]));
  assert.deepEqual([sameBody.repeatedTexts, sameBody.fieldTexts], [[], []]);
  // In a deck of six slides a sample that repeats is said to repeat wherever it stands, as before, and is no field in the middle.
  const long = frameFacts(deckOf([cover(), ...[1, 2, 3, 4].map((n) => [title(`T${n}`), body('Click to add text')]), cover('End')]));
  assert.deepEqual([long.repeatedTexts, long.fieldTexts], [['Click to add text'], []]);
  // A text alone on its slides is their largest: it is content, wherever it stands.
  const alone = text('7', { x: 0.05, y: 0.9, w: 0.9, h: 0.08 }, 'Thank you', 12);
  assert.deepEqual(frameFacts(deckOf([cover(), [alone], [alone], cover('End')])).fieldTexts, []);
  // Every text of the deck is still listed, for what is read of its language.
  assert.deepEqual(footed.texts, ['Cover', 'Title 1', 'Body 1', 'Riverbend · internal', 'Title 2', 'Body 2', 'End']);
});

const pptx = placeholdersPptx();
const corner = { x: 0.86, y: 0.03, w: 0.1, h: 0.08 };
/** A slide the software lays out, on a deck in the style of a file. */
const laidOut = (file: Uint8Array) => {
  const style = styleManifest(file, { name: 'by hand' });
  const deck = { version: 1 as const, slides: [{ pattern: 'free', blocks: ['text' as const], slots: { title: 'What changes next year', b1Text: 'Two new stations open in the spring, and the pass costs what it did.' } }] };
  const result = renderDeck(loadTemplate(file, style.manifest), deck, { layout: 'adaptive' });
  const pkg = PptxPackage.load(result.pptx);
  const xml = pkg.readText('ppt/slides/slide1.xml');
  const kit = freeKitOrReason({ pkg: PptxPackage.load(file), manifest: style.manifest });
  if (typeof kit === 'string') throw new Error(kit);
  return { style, kit, pictures: (xml.match(/<p:pic>/g) ?? []).length, media: pkg.paths().filter((path) => path.startsWith('ppt/media/')).length, xml };
};

test('a logo drawn by hand on a short deck is its frame: the slides the software lays out keep it, and keep their room', () => {
  // The fixture has five slides: a title slide, three of content, a title slide. A logo on the three of content is its frame.
  const withLogo = withPicture(pptx, [2, 3, 4], corner);
  const picture = inspectTemplate(PptxPackage.load(withLogo)).slides[1]?.shapes.find((entry) => entry.kind === 'picture') as ShapeInfo;
  assert.equal(frameFacts(inspectTemplate(PptxPackage.load(withLogo))).isFrame(picture), true);
  const kept = laidOut(withLogo);
  assert.equal(kept.style.reason, undefined);
  assert.deepEqual([kept.pictures, kept.media], [1, 1], 'the slide carries the logo, and the file its picture');
  assert.match(kept.xml, /<a:off x="7863840" y="205740"\/><a:ext cx="914400" cy="548640"\/>/, 'where it was drawn');
  assert.ok(kept.style.notes.some((note) => /^the template has 5 slides: .* on 3 of them or more/.test(note)));
  // The room of such a slide is where the deck's own content stands, from margin to margin. Before, the
  // logo was the one shape of its slide with a place, and the room was the strip it stands in: a tenth of the slide.
  assert.deepEqual([kept.kit.area.x, kept.kit.area.w], [0.05, 0.9]);
  // It starts under the logo, and the title stays where its layout puts it.
  assert.ok(kept.kit.area.y >= 0.11 && kept.kit.title?.box.y === 0.04);

  // With a line of text at the foot of the same slides: that line is the deck's, and says nothing of where
  // content stands (it is half as wide as the slide) nor of how the deck sets its running text (it is 12 pt).
  const footed = laidOut(withTextBox(withLogo, [2, 3, 4], { x: 0.05, y: 0.92, w: 0.5, h: 0.05 }, 'Riverbend Bike Share, for internal use', 12));
  assert.deepEqual([footed.kit.area.x, footed.kit.area.w, footed.pictures], [0.05, 0.9, 1]);
  assert.deepEqual([footed.kit.styles.body.shapeId, footed.kit.styles.body.size], ['3', 20], 'running text is the body of the content slides');
  assert.ok(footed.kit.area.y + footed.kit.area.h <= 0.91, 'the room ends over the line at the foot');

  // On two of the five slides a picture is too little to go by: it is no frame, and such slides stand on the slide without it.
  const twice = withPicture(pptx, [2, 3], corner);
  assert.equal(frameFacts(inspectTemplate(PptxPackage.load(twice))).isFrame(picture), false);
  assert.deepEqual([laidOut(twice).pictures, laidOut(twice).style.manifest.free], [0, { base: 'slide4' }]);
  // The file without a logo is laid out as it always was.
  assert.deepEqual([laidOut(pptx).pictures, laidOut(pptx).kit.area], [0, { x: 0.05, y: 0.04, w: 0.9, h: 0.91 }]);
});

test('the same place is the same to a hair, and the same picture is the same whichever part of the file holds it', () => {
  const at = (x: number) => ({ ...corner, x });
  const framed = (file: Uint8Array) => {
    const info = inspectTemplate(PptxPackage.load(file));
    const facts = frameFacts(info);
    return info.slides.map((slide) => slide.shapes.filter((entry) => entry.kind === 'picture').map((entry) => (facts.isFrame(entry) ? 'frame' : 'content')).join(' ') || '-');
  };
  // A logo put on three slides by hand, on one of them a tenth of a point to the left: 85.5% and 85.49% of the
  // slide's width. Before 0.11.1 places were compared in whole percents, the two fell either side of one, and
  // the deck had no frame: every slide the software lays out stood in the strip of the logo, at 8 pt.
  const hair = withPicture(withPicture(pptx, [2, 3], at(0.855)), [4], at(0.8549));
  assert.deepEqual(framed(hair), ['-', 'frame', 'frame', 'frame', '-']);
  assert.deepEqual([laidOut(hair).kit.area.x, laidOut(hair).kit.area.w, laidOut(hair).pictures], [0.05, 0.9, 1]);
  // Two hundredths of the slide apart is another place: two slides of five are too few, as before.
  assert.deepEqual(framed(withPicture(withPicture(pptx, [2, 3], at(0.855)), [4], at(0.835))), ['-', 'content', 'content', 'content', '-']);

  // The same logo pasted onto each slide as a part of its own, as some programs save it.
  const pasted = [2, 3, 4].reduce((file, slide) => withPicture(file, [slide], corner, 90 + slide), pptx);
  assert.equal(PptxPackage.load(pasted).paths().filter((path) => path.startsWith('ppt/media/byhand')).length, 3);
  assert.deepEqual(framed(pasted), ['-', 'frame', 'frame', 'frame', '-']);
  assert.deepEqual([laidOut(pasted).kit.area.x, laidOut(pasted).kit.area.w, laidOut(pasted).pictures], [0.05, 0.9, 1]);
  // Three pictures that are not one picture, in the same place: each is its slide's own.
  const files = unzipSync(pasted);
  files['ppt/media/byhand93.png'] = new Uint8Array(placeholderPhoto(80, 48, [200, 30, 30], [30, 30, 200]));
  files['ppt/media/byhand94.png'] = new Uint8Array(placeholderPhoto(80, 48, [30, 200, 30], [200, 200, 30]));
  assert.deepEqual(framed(zipSync(files)), ['-', 'content', 'content', 'content', '-']);
});

test('a deck of six slides or more keeps its room too: a line at its foot says nothing of where content stands', () => {
  // The same deck made seven slides long: the logo and a line at the foot on its five slides of content.
  const long = withMoreSlides(pptx, 2);
  const inContent = [2, 3, 4, 6, 7];
  assert.equal(inspectTemplate(PptxPackage.load(long)).slides.length, 7);
  const line = { x: 0.05, y: 0.92, w: 0.4, h: 0.05 };
  const framed = withTextBox(withPicture(long, inContent, corner), inContent, line, 'Riverbend · internal', 10);
  // Before 0.11.1 the line was read as content on a deck this long: it is the one text of its slide that
  // states a place, so the room of every slide the software lays out was the strip it stands in, four
  // tenths of the slide, where the same deck with five slides had the whole width.
  const kept = laidOut(framed);
  assert.deepEqual([kept.kit.area.x, kept.kit.area.w, kept.pictures], [0.05, 0.9, 1]);
  assert.ok(kept.kit.area.y >= 0.11 && kept.kit.area.y + kept.kit.area.h <= 0.91, 'under the logo and over the line');
  const designed = designKit(loadTemplate(framed, kept.style.manifest));
  assert.deepEqual([designed?.area.x, designed?.area.w], [0.05, 0.9], 'and so is the grid a layout is composed on');
  // Right to left the logo stands at the left and the line at the right, and the room was the strip at the right.
  const mirrored = withTextBox(withPicture(long, inContent, { ...corner, x: 0.04 }), inContent, { ...line, x: 0.55 }, 'Riverbend · internal', 10);
  assert.deepEqual([laidOut(mirrored).kit.area.x, laidOut(mirrored).kit.area.w], [0.05, 0.9]);
  // The line alone, with no logo: the same room.
  const alone = laidOut(withTextBox(long, inContent, line, 'Riverbend · internal', 10));
  assert.deepEqual([alone.kit.area.x, alone.kit.area.w], [0.05, 0.9]);
  // A text of a slide's own that stands low is content as it was: only what the deck repeats in its margins is left out.
  const once = laidOut(withTextBox(long, [2], line, 'A note on this slide alone', 10));
  assert.deepEqual([once.kit.area.x, once.kit.area.w], [0.05, 0.9]);
});

test('a line at the foot of a short deck is a field of the deck, and titles that share a sample stay titles', () => {
  const footed = styleManifest(withTextBox(pptx, [2, 3, 4], { x: 0.05, y: 0.92, w: 0.5, h: 0.05 }, 'Riverbend Bike Share, for internal use', 12), { name: 'by hand' });
  assert.deepEqual(Object.values(footed.fields), ['Riverbend Bike Share, for internal use']);
  assert.equal(footed.reason, undefined);

  // Every title of the content slides with the same words, as a template shows them: no field, and a deck in the file's style all the same.
  const sameTitles = styleManifest(withSlides(pptx, [2, 3, 4], (xml) => xml.replace(/<a:t>[^<]*<\/a:t>/, '<a:t>Click to add title</a:t>')), { name: 'by hand' });
  assert.deepEqual([sameTitles.fields, sameTitles.reason, sameTitles.patterns], [{}, undefined, ['cover', 'free', 'closing']]);
  assert.ok(sameTitles.manifest.patterns.filter((pattern) => pattern.slots.some((slot) => slot.name === 'title')).length >= 3);
});

test('in a short deck a field is asked of the shape, not of the words: a title that reads what the small print reads stays a title', () => {
  // The company's name as the title of the cover, and at the foot of the slides of content.
  const named = text('7', { x: 0.05, y: 0.92, w: 0.4, h: 0.05 }, 'Riverbend', 10);
  const [coverTitle] = cover('Riverbend') as [ShapeInfo];
  const facts = frameFacts(deckOf([[coverTitle], content(1, named), content(2, named), content(3, named), cover('End')]));
  assert.deepEqual([facts.repeatedTexts, facts.fieldTexts], [['Riverbend'], ['Riverbend']]);
  assert.deepEqual([facts.isField(1, coverTitle), facts.repeats(1, coverTitle), facts.isField(2, named), facts.repeats(4, named)], [false, false, true, true]);
  // The same on a cover whose title stands in the header band, where the line at the foot does not.
  const high = text('2', { x: 0.05, y: 0.03, w: 0.8, h: 0.16 }, 'Riverbend', 54);
  const top = frameFacts(deckOf([[high, body('The plan')], content(1, named), content(2, named), content(3, named), cover('End')]));
  assert.deepEqual([top.fieldTexts, top.isField(1, high), top.isField(3, named)], [['Riverbend'], false, true]);

  // Titles that share a sample, on slides that set a figure larger than their title: titles all the same.
  const figure = text('5', { x: 0.3, y: 0.4, w: 0.4, h: 0.2 }, '87%', 60);
  const keyed = (n: number) => [title('Key figures'), body(`Body ${n}`), figure];
  const figures = frameFacts(deckOf([cover(), keyed(1), keyed(2), keyed(3), cover('End')]));
  assert.deepEqual([figures.repeatedTexts, figures.fieldTexts, figures.isField(2, title('Key figures'))], [[], [], false]);
  // A title placeholder is a title whatever stands larger on its slide, a line someone said as well as a figure.
  const held = text('2', { x: 0.05, y: 0.04, w: 0.7, h: 0.16 }, 'Key figures', 40, { placeholder: 'title' });
  const quote = text('5', { x: 0.1, y: 0.25, w: 0.8, h: 0.2 }, 'Nobody rides in the rain', 60);
  assert.deepEqual(frameFacts(deckOf([cover(), [held, quote], [held, quote], [held, quote], cover('End')])).fieldTexts, []);
  // And on a slide where one title stands under no figure, that title is no field for what the other slides show.
  const mixed = frameFacts(deckOf([cover(), keyed(1), keyed(2), [title('Key figures'), body('Body 3')]]));
  assert.deepEqual([mixed.fieldTexts, mixed.isField(4, title('Key figures'))], [[], false]);

  // A copy of the small print on a slide that shows nothing else is one of them: it stands where the others stand.
  const last = frameFacts(deckOf([cover(), content(1, foot), content(2, foot), content(3, foot), [foot]]));
  assert.deepEqual([last.fieldTexts, last.isField(5, foot)], [['Riverbend · internal'], true]);
  // The same words alone elsewhere on a slide are that slide's own.
  const elsewhere = text('7', { x: 0.05, y: 0.88, w: 0.9, h: 0.1 }, 'Riverbend · internal', 12);
  assert.equal(frameFacts(deckOf([cover(), content(1, foot), content(2, foot), content(3, foot), [elsewhere]])).isField(5, elsewhere), false);

  // In a deck of six slides the words are asked, as before: every shape that shows them is the deck's.
  const [longCover] = cover('Riverbend · internal') as [ShapeInfo];
  const six = frameFacts(deckOf([[longCover], ...[1, 2, 3, 4].map((n) => content(n, foot)), cover('End')]));
  assert.deepEqual([six.fieldTexts, six.isField(1, longCover), six.isField(2, foot), six.isField(2, title('Title 1'))], [['Riverbend · internal'], true, true, false]);
});

test('a running line that repeats the words of the cover leaves the cover its title, in a style manifest and in a draft', async () => {
  // The fixture's cover reads "Riverbend Bike Share"; the same words run over the three slides of content.
  const running = withTextBox(pptx, [2, 3, 4], { x: 0.05, y: 0.005, w: 0.5, h: 0.045 }, 'Riverbend Bike Share', 12);
  const fielded = (manifest: { patterns: Array<{ sourceSlide: number; slots: Array<{ kind: string; deckField?: string }> }> }) =>
    manifest.patterns.filter((pattern) => pattern.slots.some((slot) => slot.kind === 'text' && slot.deckField !== undefined)).map((pattern) => pattern.sourceSlide);

  const style = styleManifest(running, { name: 'by hand' });
  assert.deepEqual([style.patterns, style.cover, style.fields, style.reason], [['cover', 'free', 'closing'], 'cover', { field1: 'Riverbend Bike Share' }, undefined]);
  assert.deepEqual(style.manifest.patterns.find((pattern) => pattern.id === 'cover')?.slots.map((slot) => [slot.name, slot.shapeId]), [['title', '2'], ['subtitle', '3']]);
  assert.deepEqual(fielded(style.manifest), [2, 3, 4], 'the line is the deck\'s on the slides that run it');

  // A draft: the model is offered the line as a field, and the cover's title with the texts of its slide.
  const prompts = new Map<number, string>();
  const drafted = await draftManifest(running, {
    llm: {
      async generateJson(request) {
        if (request.prompt.startsWith('Sample texts')) return { language: 'en', fields: [{ text: 'Riverbend Bike Share', name: 'company', each: 'deck' }] };
        const number = Number(/^Slide (\d+)/.exec(request.prompt)?.[1]);
        prompts.set(number, request.prompt);
        const shapes = [...request.prompt.matchAll(/^#(\S+) text/gm)].map((match, index) => ({ shape: match[1], role: index === 0 ? 'title' : 'text', name: index === 0 ? 'title' : `text${index}`, optional: false }));
        return { usable: true, reason: '', id: `layout-${number}`, description: 'A layout.', figures: false, shapes };
      },
    },
  });
  assert.deepEqual(fielded(drafted.manifest), [2, 3, 4]);
  assert.match(prompts.get(1) ?? '', /#2 text .*"Riverbend Bike Share"/, 'the title of the cover is listed for the model to name');
  assert.deepEqual(drafted.manifest.patterns.find((pattern) => pattern.sourceSlide === 1)?.slots.map((slot) => [slot.name, slot.shapeId]), [['title', '2'], ['text1', '3']]);

  // Titles that share a sample over a figure set larger than they are: a deck in the file's style all the same.
  const sameTitles = withSlides(pptx, [2, 3, 4], (xml) => xml.replace(/<a:t>[^<]*<\/a:t>/, '<a:t>Key figures</a:t>'));
  const figures = styleManifest(withTextBox(sameTitles, [2, 3, 4], { x: 0.3, y: 0.4, w: 0.4, h: 0.2 }, '87%', 60), { name: 'by hand' });
  assert.deepEqual([figures.fields, figures.reason, figures.patterns], [{}, undefined, ['cover', 'free', 'closing']]);
});

test('the composer and the slides the software lays out read the frame of a short deck at the sizes its placeholders are set', () => {
  // A label at 24 pt over the titles of the slides of content. It is small print beside a title of
  // 44 pt, which a title placeholder is where its size is read from its layout. Read as its slide
  // alone states it, that title has no size and counts as 18 pt: the label would be content, and
  // the room of every slide the software lays out the strip the label stands in.
  const labelled = withTextBox(pptx, [2, 3, 4], { x: 0.6, y: 0.005, w: 0.35, h: 0.045 }, 'Operations', 24);
  const stated = frameFacts(inspectTemplate(PptxPackage.load(labelled), { inherited: false }));
  assert.deepEqual([frameFacts(inspectTemplate(PptxPackage.load(labelled))).fieldTexts, stated.fieldTexts], [['Operations'], []], 'the two readings differ');

  const style = styleManifest(labelled, { name: 'by hand' });
  assert.deepEqual([style.fields, style.reason], [{ field1: 'Operations' }, undefined]);
  const kit = freeKitOrReason({ pkg: PptxPackage.load(labelled), manifest: style.manifest });
  if (typeof kit === 'string') throw new Error(kit);
  assert.deepEqual([kit.area.x, kit.area.w], [0.05, 0.9], 'the room of a free slide is the deck\'s own');
  const designed = designKit(loadTemplate(labelled, style.manifest));
  assert.deepEqual([designed?.area.x, designed?.area.w], [0.05, 0.9], 'and so is the grid a layout is composed on');
});
