// 0.11.0: a deck of three to five slides has a frame. Before, a deck under six slides had none but
// its page numbers and footers: a logo drawn on each slide by hand was content, and missing from
// the slides the software lays out.
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { PptxPackage, inspectTemplate, loadTemplate, renderDeck, styleManifest } from '../src/index.ts';
import type { ShapeInfo, TemplateInfo } from '../src/index.ts';
import { freeKitOrReason } from '../src/free/kit.ts';
import { frameFacts } from '../src/template/measure.ts';
import { placeholdersPptx, withPicture, withSlides, withTextBox } from './by-hand.ts';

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

test('a line at the foot of a short deck is a field of the deck, and titles that share a sample stay titles', () => {
  const footed = styleManifest(withTextBox(pptx, [2, 3, 4], { x: 0.05, y: 0.92, w: 0.5, h: 0.05 }, 'Riverbend Bike Share, for internal use', 12), { name: 'by hand' });
  assert.deepEqual(Object.values(footed.fields), ['Riverbend Bike Share, for internal use']);
  assert.equal(footed.reason, undefined);

  // Every title of the content slides with the same words, as a template shows them: no field, and a deck in the file's style all the same.
  const sameTitles = styleManifest(withSlides(pptx, [2, 3, 4], (xml) => xml.replace(/<a:t>[^<]*<\/a:t>/, '<a:t>Click to add title</a:t>')), { name: 'by hand' });
  assert.deepEqual([sameTitles.fields, sameTitles.reason, sameTitles.patterns], [{}, undefined, ['cover', 'free', 'closing']]);
  assert.ok(sameTitles.manifest.patterns.filter((pattern) => pattern.slots.some((slot) => slot.name === 'title')).length >= 3);
});
