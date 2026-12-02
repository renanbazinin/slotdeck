import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { placeholderPhoto } from '../examples/placeholder.ts';
import { DeckValidationError, PptxPackage, checkManifest, loadTemplate, renderDeck, validateDeck } from '../src/index.ts';
import type { DeckSpec, RenderOptions, SlideSpec, TemplateManifest } from '../src/index.ts';
import { ContentTypes, readRels, relsOwner, resolveTarget } from '../src/pptx/package.ts';
import { readPresentation } from '../src/pptx/presentation.ts';
import { NS, childElement, childElements, descendants, parseXml, path, rootElement } from '../src/pptx/xml.ts';
import type { Element } from '../src/pptx/xml.ts';
import { placeShape } from '../src/render/repeat.ts';
import { writable } from '../src/util/chars.ts';
import { placeholdersPptx, withPart, withPicturePlaceholder } from './by-hand.ts';
import { buildFixturePptx, fixtureManifest, fixtureWithSlide } from './fixture.ts';

const fixture = buildFixturePptx();
const square = placeholderPhoto(100, 100, [10, 20, 30], [200, 210, 220]);
const wide = placeholderPhoto(400, 100, [10, 20, 30], [200, 210, 220]);
const assets = { square, wide };

const contentSlide = (slots: SlideSpec['slots'] = {}): SlideSpec => ({
  pattern: 'content',
  slots: { title: 'שלום', body: ['כותרת', 'גוף'], photo: { asset: 'square' }, note: 'הערה', ...slots },
});

function render(deck: Partial<DeckSpec> & { slides: SlideSpec[] }, options: RenderOptions = {}, manifest: TemplateManifest = fixtureManifest) {
  const result = renderDeck(loadTemplate(fixture, manifest), { version: 1, ...deck }, { assets, ...options });
  const pkg = PptxPackage.load(result.pptx);
  const slide = (number: number) => rootElement(parseXml(pkg.readText(`ppt/slides/slide${number}.xml`)));
  return { ...result, pkg, slide };
}

function shape(root: Element, id: string): Element | undefined {
  const props = descendants(root, NS.p, 'cNvPr').find((el) => el.getAttribute('id') === id);
  return props?.parentNode?.parentNode as Element | undefined;
}

function paragraphs(root: Element, id: string): Element[] {
  const body = childElement(shape(root, id) as Element, NS.p, 'txBody') as Element;
  return childElements(body, NS.a, 'p');
}

const textOf = (el: Element) =>
  descendants(el, NS.a, 't')
    .map((t) => t.textContent ?? '')
    .join('');

/** Every relationship resolves, every part has a content type, and nothing is orphaned. */
function assertIntact(pkg: PptxPackage): void {
  const files = pkg.paths();
  const types = rootElement(parseXml(pkg.readText('[Content_Types].xml')));
  const defaults = new Set(childElements(types, NS.contentTypes, 'Default').map((el) => el.getAttribute('Extension')));
  const overrides = new Set(childElements(types, NS.contentTypes, 'Override').map((el) => el.getAttribute('PartName')));
  for (const override of overrides) assert.ok(pkg.has((override as string).slice(1)), `override for missing part ${override}`);

  const reachable = new Set<string>();
  for (const file of files) {
    const owner = relsOwner(file);
    if (owner === undefined) continue;
    assert.ok(owner === '' || pkg.has(owner), `relationships without an owner: ${file}`);
    for (const rel of readRels(pkg, owner)) {
      const target = resolveTarget(owner, rel.target);
      assert.ok(pkg.has(target), `${file}: ${rel.id} points at missing part ${target}`);
      reachable.add(target);
    }
  }
  for (const file of files) {
    if (file === '[Content_Types].xml' || relsOwner(file) !== undefined) continue;
    assert.ok(reachable.has(file), `orphaned part ${file}`);
    const extension = file.slice(file.lastIndexOf('.') + 1);
    assert.ok(overrides.has(`/${file}`) || defaults.has(extension), `no content type for ${file}`);
  }
}

test('renders deck slides in order and reuses a pattern', () => {
  const { pkg, slide } = render({
    fields: { closing: 'תודה' },
    slides: [contentSlide({ title: 'ראשון' }), contentSlide({ title: 'שני' }), { pattern: 'closing', slots: {} }],
  });

  const pres = readPresentation(pkg);
  assert.deepEqual(
    pres.slides.map((s) => s.part),
    ['ppt/slides/slide1.xml', 'ppt/slides/slide2.xml', 'ppt/slides/slide3.xml'],
  );
  assert.equal(new Set(pres.slides.map((s) => s.id)).size, 3);
  assert.equal(textOf(shape(slide(1), '2') as Element), 'ראשון');
  assert.equal(textOf(shape(slide(2), '2') as Element), 'שני');
  assert.equal(textOf(shape(slide(3), '2') as Element), 'תודה', 'deck field fills the slot');
  assertIntact(pkg);
});

test('leaves no template sample text or stale parts behind', () => {
  const { pkg } = render({ slides: [contentSlide()] });
  for (const file of pkg.paths().filter((name) => name.endsWith('.xml'))) {
    assert.ok(!pkg.readText(file).includes('SAMPLE'), `sample text left in ${file}`);
  }
  assert.ok(!pkg.has('ppt/slides/slide2.xml'), 'unused template slide removed');
  assert.ok(!pkg.has('ppt/notesSlides/notesSlide1.xml'), 'template notes removed');
  assert.ok(!pkg.has('ppt/changesInfos/changesInfo1.xml'), 'revision history removed');
  assert.ok(!pkg.readText('ppt/presentation.xml').includes('sectionLst'), 'section list removed');
  assert.ok(pkg.has('ppt/media/image1.png'), 'media still used by the kept icon stays');
  assertIntact(pkg);
});

test('drops template media once nothing uses it', () => {
  const { pkg } = render({ slides: [contentSlide({ icon: { asset: 'square' } })] });
  assert.ok(!pkg.has('ppt/media/image1.png'));
  assertIntact(pkg);
});

test('stores an asset once however often it is used', () => {
  const { pkg } = render({ slides: [contentSlide(), contentSlide({ icon: { asset: 'square' } })] });
  const media = pkg.paths().filter((name) => name.startsWith('ppt/media/slotdeck-'));
  assert.equal(media.length, 1);
  assertIntact(pkg);
});

test('new paragraphs take the formatting of the template paragraph in the same position', () => {
  const { slide } = render({ slides: [contentSlide({ body: ['א', 'ב', 'ג'] })] });
  const sizes = paragraphs(slide(1), '3').map((p) => {
    const runs = childElements(p, NS.a, 'r');
    assert.equal(runs.length, 1, 'one run per paragraph');
    assert.equal(childElements(p, NS.a, 'br').length, 0, 'template line breaks are gone');
    return childElement(runs[0] as Element, NS.a, 'rPr')?.getAttribute('sz');
  });
  assert.deepEqual(sizes, ['2000', '1200', '1200']);
});

test('styleRun picks which run of a mixed paragraph supplies the formatting', () => {
  const { slide } = render({ slides: [contentSlide()] });
  const run = childElement(paragraphs(slide(1), '2')[0] as Element, NS.a, 'r') as Element;
  assert.equal(childElement(run, NS.a, 'rPr')?.getAttribute('b'), null, 'the plain run, not the bold label');
});

test('paragraph direction follows the text; numbers keep the template direction', () => {
  const { slide } = render({ slides: [contentSlide({ body: ['עברית', 'English', '78%'] })] });
  const direction = paragraphs(slide(1), '3').map((p) => childElement(p, NS.a, 'pPr')?.getAttribute('rtl'));
  assert.deepEqual(direction, ['1', '0', '1']);
});

test('alignment flips for a deck in the other direction unless the manifest says keep', () => {
  const english = { direction: 'ltr' as const, slides: [contentSlide({ title: 'Hello', body: 'World' })] };
  const align = (root: Element, id: string) => childElement(paragraphs(root, id)[0] as Element, NS.a, 'pPr')?.getAttribute('algn');

  assert.equal(align(render(english).slide(1), '2'), 'l');
  assert.equal(align(render({ slides: [contentSlide()] }).slide(1), '2'), 'r', 'same direction: untouched');

  const keep: TemplateManifest = { ...fixtureManifest, alignOnDirectionChange: 'keep' };
  assert.equal(align(render(english, {}, keep).slide(1), '2'), 'r');

  const keepButFlipBody: TemplateManifest = {
    ...keep,
    patterns: keep.patterns.map((pattern) => ({
      ...pattern,
      slots: pattern.slots.map((slot) => (slot.name === 'body' && slot.kind === 'text' ? { ...slot, alignOnDirectionChange: 'flip' as const } : slot)),
    })),
  };
  const mixed = render(english, {}, keepButFlipBody).slide(1);
  assert.equal(align(mixed, '2'), 'r');
  assert.equal(align(mixed, '3'), 'l', 'slot override wins');
});

test('cover fit crops the image to the frame and keeps the frame', () => {
  const crop = (asset: string) => {
    const pic = shape(render({ slides: [contentSlide({ photo: { asset } })] }).slide(1), '4') as Element;
    const rect = path(pic, [NS.p, 'blipFill'], [NS.a, 'srcRect']);
    const ext = path(pic, [NS.p, 'spPr'], [NS.a, 'xfrm'], [NS.a, 'ext']);
    assert.equal(ext?.getAttribute('cx'), '4000000');
    assert.equal(ext?.getAttribute('cy'), '2000000');
    assert.equal(path(pic, [NS.p, 'spPr'], [NS.a, 'prstGeom'])?.getAttribute('prst'), 'roundRect', 'frame geometry kept');
    return ['l', 't', 'r', 'b'].map((side) => rect?.getAttribute(side) ?? null);
  };
  // The frame is 2:1. A square image loses a quarter top and bottom; a 4:1 image a quarter left and right.
  assert.deepEqual(crop('square'), [null, '25000', null, '25000']);
  assert.deepEqual(crop('wide'), ['25000', null, '25000', null]);
});

test('contain fit shrinks the frame around its centre, allowing for group scaling', () => {
  const pic = shape(render({ slides: [contentSlide({ icon: { asset: 'square' } })] }).slide(1), '8') as Element;
  const xfrm = path(pic, [NS.p, 'spPr'], [NS.a, 'xfrm']) as Element;
  // The group doubles widths, so a square image needs a frame half as wide as it is tall.
  assert.equal(childElement(xfrm, NS.a, 'ext')?.getAttribute('cx'), '250000');
  assert.equal(childElement(xfrm, NS.a, 'ext')?.getAttribute('cy'), '500000');
  assert.equal(childElement(xfrm, NS.a, 'off')?.getAttribute('x'), '325000');
  assert.equal(path(pic, [NS.p, 'blipFill'], [NS.a, 'srcRect']), undefined);
});

test('replaced pictures point at the new image and carry its alt text', () => {
  const { pkg, slide } = render({ slides: [contentSlide({ photo: { asset: 'wide', alt: 'A wide photo' } })] });
  const pic = shape(slide(1), '4') as Element;
  const relId = path(pic, [NS.p, 'blipFill'], [NS.a, 'blip'])?.getAttributeNS(NS.r, 'embed');
  const rel = readRels(pkg, 'ppt/slides/slide1.xml').find((r) => r.id === relId);
  assert.ok(rel, 'relationship exists');
  assert.deepEqual(pkg.read(resolveTarget('ppt/slides/slide1.xml', (rel as { target: string }).target)), wide);
  const props = path(pic, [NS.p, 'nvPicPr'], [NS.p, 'cNvPr']);
  assert.equal(props?.getAttribute('descr'), 'A wide photo');
  assert.equal(props?.getAttribute('title'), null);
});

test('slide-number fields show the new position', () => {
  const { slide } = render({ slides: [contentSlide(), contentSlide()] });
  assert.equal(textOf(shape(slide(2), '5') as Element), '2');
});

test('strict layout requires every slot; adaptive removes empty optional ones', () => {
  const withoutNote = contentSlide();
  delete withoutNote.slots.note;

  assert.throws(() => render({ slides: [withoutNote] }), DeckValidationError);

  const { slide } = render({ slides: [withoutNote] }, { layout: 'adaptive' });
  assert.equal(shape(slide(1), '6'), undefined, 'optional shape removed');
  assert.ok(shape(slide(1), '8'), "a 'keep' slot stays without a value");

  const dropIcon = render({ slides: [contentSlide({ icon: null })] }, { layout: 'adaptive' });
  assert.equal(shape(dropIcon.slide(1), '8'), undefined, 'explicit null removes a kept decoration');
});

test('validation reports problems without rendering', () => {
  const check = (slides: SlideSpec[], options = {}) =>
    validateDeck(fixtureManifest, { version: 1, slides }, { assets: Object.keys(assets), ...options });

  assert.deepEqual(check([contentSlide()]), []);
  assert.match(check([{ pattern: 'nope', slots: {} }])[0]?.message ?? '', /unknown pattern/);
  assert.match(check([contentSlide({ title: null })])[0]?.message ?? '', /required/);
  assert.match(check([contentSlide({ photo: { asset: 'missing' } })])[0]?.message ?? '', /was not provided/);
  assert.match(check([contentSlide({ photo: 'text' })])[0]?.message ?? '', /image reference/);
  assert.match(check([{ pattern: 'closing', slots: {} }])[0]?.message ?? '', /required/, 'deck field not set');

  const warnings = check([contentSlide({ title: 'x'.repeat(21), body: ['a', 'b', 'c', 'd'], extra: 'y' })]);
  assert.deepEqual(
    warnings.map((issue) => issue.severity),
    ['warning', 'warning', 'warning'],
  );
  assert.deepEqual(warnings.map((issue) => issue.slot).sort(), ['body', 'extra', 'title']);

  const result = render({ slides: [contentSlide({ title: 'x'.repeat(21) })] });
  // A word of 21 letters is also wider than a line of the title's box at 26 pt (0.7.0).
  assert.deepEqual(result.warnings.map((issue) => issue.code), ['slot-over-chars', 'word-wider-than-line'], 'warnings are returned, not thrown');
});

test('a value that is no text is reported as one, and nothing throws', () => {
  const check = (slots: Record<string, unknown>) =>
    validateDeck(fixtureManifest, { version: 1, slides: [contentSlide(slots as SlideSpec['slots'])] }, { assets: Object.keys(assets) }).map((issue) => `${issue.slot}: ${issue.message}`);
  assert.deepEqual(check({ title: 2025 }), ['title: expected text']);
  assert.deepEqual(check({ title: true }), ['title: expected text']);
  assert.deepEqual(check({ body: ['One', 24] }), ['body: expected text']);
  assert.deepEqual(check({ body: ['One', null] }), ['body: expected text']);
  assert.deepEqual(check({ body: [{ text: 'One' }] }), ['body: expected text']);
  assert.deepEqual(check({ note: { asset: 'square' } }), ['note: expected text']);
  // Rendering answers with the same issue, as an error of the deck.
  assert.throws(() => render({ slides: [contentSlide({ title: 2025 } as unknown as SlideSpec['slots'])] }), (error: unknown) => error instanceof DeckValidationError && /title: expected text/.test(error.message));
});

test('characters that no file can hold never reach a part, and a vertical tab breaks the line', () => {
  // A vertical tab is the line break of text copied out of a text box; the others come with pasted text too.
  const { pkg, slide } = render({ slides: [contentSlide({ title: 'אחד\u000Bשניים\u0001', body: ['ראשון\u000C', 'שני\uFFFE\uD83D'], photo: { asset: 'wide', alt: 'A wide\u000Bphoto\u0008' } })] });
  const xml = pkg.readText('ppt/slides/slide1.xml');
  assert.doesNotMatch(xml, /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])/);
  assert.deepEqual(paragraphs(slide(1), '2').map(textOf), ['אחד', 'שניים']);
  assert.deepEqual(paragraphs(slide(1), '3').map(textOf), ['ראשון', 'שני']);
  assert.equal(path(shape(slide(1), '4') as Element, [NS.p, 'nvPicPr'], [NS.p, 'cNvPr'])?.getAttribute('descr'), 'A wide photo');
  // The count that is checked is the count that is drawn.
  const issues = validateDeck(fixtureManifest, { version: 1, slides: [contentSlide({ title: `${'x'.repeat(20)}\u0001\u0002` })] }, { assets: Object.keys(assets) });
  assert.deepEqual(issues, []);
  // The two characters at the end of the plane go, and a pair of surrogates stays whole.
  assert.equal(writable('a\uFFFEb\uFFFFc\u{1F6B2}d'), 'abc\u{1F6B2}d');
  // The code names these characters by their numbers. Written as themselves they are invisible, and
  // a tool that drops such characters from a file would take them out of the check without a trace.
  assert.doesNotMatch(readFileSync(new URL('../src/util/chars.ts', import.meta.url), 'utf8'), /[^\t\n\r\x20-\x7E]/);
  // The tests that give such characters to the code name them by their numbers too: one written as
  // itself here would be dropped by the same tools, and the assertion over it would test nothing.
  for (const file of ['render.test.ts', 'free.test.ts']) {
    assert.doesNotMatch(readFileSync(new URL(`./${file}`, import.meta.url), 'utf8'), /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/, file);
  }
});

test('content types list exactly the parts that exist', () => {
  const { pkg } = render({ slides: [contentSlide()] });
  const text = pkg.readText('[Content_Types].xml');
  assert.ok(text.includes('/ppt/slides/slide1.xml'));
  assert.ok(!text.includes('/ppt/slides/slide2.xml'));
  assert.ok(!text.includes('notesSlide'));
  ContentTypes.read(pkg); // still parses
});

// 0.10.2: a box for a shape that states no place of its own. Before, the render refused it as if
// the shape were inside a group.
const withBox = (slotName: string, box: { x: number; y: number; w: number; h: number }): TemplateManifest => ({
  ...fixtureManifest,
  patterns: fixtureManifest.patterns.map((pattern) => (pattern.id === 'content' ? { ...pattern, slots: pattern.slots.map((slot) => (slot.name === slotName && (slot.kind === 'text' || slot.kind === 'image') ? { ...slot, box } : slot)) } : pattern)),
});

test('a box set on a placeholder that takes its place from its layout gives it a place of its own', () => {
  // The title as a placeholder that states nothing of its own: where it stands is its slide layout's to say.
  const bare = fixtureWithSlide(1, (xml) => xml.replace(/(<p:cNvPr id="2" name="Title"\/>)<p:cNvSpPr txBox="1"\/><p:nvPr\/><\/p:nvSpPr><p:spPr>.*?<\/p:spPr>/, '$1<p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/>'));
  const box = { x: 0.1, y: 0.2, w: 0.5, h: 0.25 };
  const result = renderDeck(loadTemplate(bare, withBox('title', box)), { version: 1, slides: [contentSlide()] }, { assets });
  const pkg = PptxPackage.load(result.pptx);
  const title = shape(rootElement(parseXml(pkg.readText('ppt/slides/slide1.xml'))), '2') as Element;
  const props = childElement(title, NS.p, 'spPr') as Element;
  const xfrm = childElement(props, NS.a, 'xfrm') as Element;
  const { slideWidth, slideHeight } = readPresentation(pkg);
  assert.deepEqual(childElements(xfrm).map((child) => child.localName), ['off', 'ext'], 'where it starts, then how large it is');
  assert.deepEqual(
    [path(props, [NS.a, 'xfrm'], [NS.a, 'off'])?.getAttribute('x'), path(props, [NS.a, 'xfrm'], [NS.a, 'off'])?.getAttribute('y'), path(props, [NS.a, 'xfrm'], [NS.a, 'ext'])?.getAttribute('cx'), path(props, [NS.a, 'xfrm'], [NS.a, 'ext'])?.getAttribute('cy')],
    [box.x * slideWidth, box.y * slideHeight, box.w * slideWidth, box.h * slideHeight].map((value) => String(Math.round(value))),
  );
  // It is the placeholder it was, with the deck's text: only its place is its own now.
  assert.equal(descendants(title, NS.p, 'ph')[0]?.getAttribute('type'), 'title');
  assert.equal(textOf(title), 'שלום');
  assert.doesNotMatch(pkg.readText('ppt/slides/slide1.xml'), /<a:xfrm[^>]*xmlns/, 'written in the namespace the slide already names');
  // Without a box the same placeholder is left as it is: it states no place.
  const plain = renderDeck(loadTemplate(bare, fixtureManifest), { version: 1, slides: [contentSlide()] }, { assets });
  assert.match(PptxPackage.load(plain.pptx).readText('ppt/slides/slide1.xml'), /<p:ph type="title"\/><\/p:nvPr><\/p:nvSpPr><p:spPr\/>/);
});

test('a place is made where a shape states its properties, and a box is refused with the reason where none can be', () => {
  const tree = (inner: string) => rootElement(parseXml(`<p:spTree xmlns:a="${NS.a}" xmlns:p="${NS.p}">${inner}</p:spTree>`));
  const box = { x: 0.25, y: 0.5, w: 0.5, h: 0.25 };
  const placed = (inner: string) => {
    const el = childElements(tree(inner))[0] as Element;
    placeShape(el, box, 1000, 400);
    const props = childElement(el, NS.p, 'spPr') as Element;
    const xfrm = childElement(props, NS.a, 'xfrm') as Element;
    const at = (name: string, attribute: string) => childElement(xfrm, NS.a, name)?.getAttribute(attribute);
    return { props: childElements(props).map((child) => child.localName), xfrm: childElements(xfrm).map((child) => child.localName), rot: xfrm.getAttribute('rot'), area: [at('off', 'x'), at('off', 'y'), at('ext', 'cx'), at('ext', 'cy')] };
  };
  const area = ['250', '200', '500', '100'];
  // The place comes before the outline of the shape, as a file must have it.
  assert.deepEqual(placed('<p:sp><p:nvSpPr/><p:spPr><a:prstGeom prst="rect"/><a:noFill/></p:spPr></p:sp>'), { props: ['xfrm', 'prstGeom', 'noFill'], xfrm: ['off', 'ext'], rot: null, area });
  // A shape that states only how it is turned keeps that, and one that states only its size has its start set before it.
  assert.deepEqual(placed('<p:sp><p:nvSpPr/><p:spPr><a:xfrm rot="5400000"/></p:spPr></p:sp>'), { props: ['xfrm'], xfrm: ['off', 'ext'], rot: '5400000', area });
  assert.deepEqual(placed('<p:sp><p:nvSpPr/><p:spPr><a:xfrm><a:ext cx="7" cy="7"/></a:xfrm></p:spPr></p:sp>'), { props: ['xfrm'], xfrm: ['off', 'ext'], rot: null, area });
  // A shape with a place of its own has it set, as before.
  assert.deepEqual(placed('<p:sp><p:nvSpPr/><p:spPr><a:xfrm><a:off x="1" y="2"/><a:ext cx="3" cy="4"/></a:xfrm></p:spPr></p:sp>'), { props: ['xfrm'], xfrm: ['off', 'ext'], rot: null, area });
  // A group without a place places its children itself: there is nowhere to state one.
  assert.throws(() => placeShape(childElements(tree('<p:grpSp><p:nvGrpSpPr/><p:grpSpPr/></p:grpSp>'))[0] as Element, box, 1000, 400), /can state a place of its own/);
  // A shape inside a group is still refused, and by its true reason.
  const inside = childElements(childElements(tree('<p:grpSp><p:nvGrpSpPr/><p:grpSpPr/><p:sp><p:nvSpPr/><p:spPr/></p:sp></p:grpSp>'))[0] as Element, NS.p, 'sp')[0] as Element;
  assert.throws(() => placeShape(inside, box, 1000, 400), /not inside a group/);
  // In a deck the refusal names its slide and its slot: the icon stays as drawn (`empty: 'keep'`), in a group, and is given a box.
  assert.throws(() => render({ slides: [contentSlide()] }, {}, withBox('icon', box)), /^Error: slide 1 \/ icon: a box can only be set for a shape that is not inside a group$/);
  // The same icon filled with a picture: before 0.11.1 that refusal named neither its slide nor its slot.
  assert.throws(() => render({ slides: [contentSlide({ icon: { asset: 'square' } })] }, {}, withBox('icon', box)), /^Error: slide 1 \/ icon: a picture area can only be set for a picture that is not inside a group$/);
});

test('a picture placeholder that takes its place from its layout is filled where the layout puts it', () => {
  // A photo album made in PowerPoint: the picture of slide 2 is a placeholder whose slide states no place.
  // Before 0.11.1 a slot on it passed every check, and the render stopped at "picture shape is missing its image or its frame".
  const place = { x: 0.5, y: 0.25, w: 0.4, h: 0.6 };
  const album = withPicturePlaceholder(placeholdersPptx(), 2, 'ppt/slideLayouts/slideLayout2.xml', place, 'rot="300000"');
  const photo = { name: 'photo', kind: 'image' as const, imageKind: 'photo' as const, shapeId: '95' };
  const manifest = (slot: object): TemplateManifest => ({ version: 1, name: 'album', language: 'en', direction: 'ltr', patterns: [{ id: 'page', sourceSlide: 2, description: 'A photo.', slots: [{ name: 'title', kind: 'text', shapeId: '2' }, slot as typeof photo] }] });
  const deck: DeckSpec = { version: 1, slides: [{ pattern: 'page', slots: { title: 'The harbour', photo: { asset: 'wide' } } }] };
  const filled = (slot: object) => {
    const template = loadTemplate(album, manifest(slot));
    assert.deepEqual(checkManifest(template).filter((issue) => issue.severity === 'error'), []);
    const pkg = PptxPackage.load(renderDeck(template, deck, { assets }).pptx);
    const picture = shape(rootElement(parseXml(pkg.readText('ppt/slides/slide1.xml'))), '95') as Element;
    const xfrm = path(picture, [NS.p, 'spPr'], [NS.a, 'xfrm']) as Element;
    const { slideWidth, slideHeight } = readPresentation(pkg);
    const at = (name: string, attribute: string) => Number(childElement(xfrm, NS.a, name)?.getAttribute(attribute)) / (attribute === 'x' || attribute === 'cx' ? slideWidth : slideHeight);
    const crop = path(picture, [NS.p, 'blipFill'], [NS.a, 'srcRect']);
    return { place: [at('off', 'x'), at('off', 'y'), at('ext', 'cx'), at('ext', 'cy')].map((value) => Math.round(value * 1000) / 1000), rot: xfrm.getAttribute('rot'), cropped: Number(crop?.getAttribute('l') ?? 0) > 0, held: descendants(picture, NS.p, 'ph')[0]?.getAttribute('type'), pkg };
  };
  // It states the place it took, turned as its layout turns it, and the photo is cut to that frame: a wide photo loses its sides.
  const own = filled(photo);
  assert.deepEqual([own.place, own.rot, own.cropped, own.held], [[place.x, place.y, place.w, place.h], '300000', true, 'pic']);
  assertIntact(own.pkg);
  // With a box, it stands in the box.
  const box = { x: 0.1, y: 0.3, w: 0.3, h: 0.3 };
  assert.deepEqual([filled({ ...photo, box }).place, filled({ ...photo, box }).rot], [[box.x, box.y, box.w, box.h], '300000']);
  // A picture with no layout to take a place from is refused as before, and the refusal names its slide and its slot.
  const orphan = withPart(album, 'ppt/slideLayouts/slideLayout2.xml', (xml) => xml.replace(/<p:sp><p:nvSpPr><p:cNvPr id="95".*?<\/p:sp>/, ''));
  assert.throws(() => renderDeck(loadTemplate(orphan, manifest(photo)), deck, { assets }), /^Error: slide 1 \/ photo: picture shape is missing its image or its frame$/);
});

test('a placeholder that its layout turns stays turned when a box gives it a place of its own', () => {
  // PowerPoint takes a place whole: a slide that states one states how it is turned too, or the shape lies flat.
  // The body of slide 2 of the deck made by hand, set on its side and mirrored by its slide layout (a caption down the edge of a photo album).
  const place = '<a:off x="457200" y="1600200"/><a:ext cx="8229600" cy="4525963"/>';
  const body = /(<p:ph idx="1"\/><\/p:nvPr><\/p:nvSpPr>)<p:spPr\/>/;
  const plain = placeholdersPptx();
  const turned = withPart(plain, 'ppt/slideLayouts/slideLayout2.xml', (xml) => xml.replace(body, `$1<p:spPr><a:xfrm rot="16200000" flipH="1">${place}</a:xfrm></p:spPr>`));
  assert.notDeepEqual(turned, plain);
  const manifest = (box?: { x: number; y: number; w: number; h: number }): TemplateManifest => ({
    version: 1,
    name: 'by hand',
    language: 'en',
    direction: 'ltr',
    patterns: [{ id: 'content', sourceSlide: 2, description: 'A title over a list.', slots: [{ name: 'title', kind: 'text', shapeId: '2' }, { name: 'list', kind: 'text', shapeId: '3', ...(box ? { box } : {}) }] }],
  });
  const propsOf = (file: Uint8Array, box?: { x: number; y: number; w: number; h: number }) => {
    const result = renderDeck(loadTemplate(file, manifest(box)), { version: 1, slides: [{ pattern: 'content', slots: { title: 'Where we are', list: 'Passes grew by a third' } }] });
    return /<p:ph idx="1"\/><\/p:nvPr><\/p:nvSpPr>(<p:spPr\/>|<p:spPr>.*?<\/p:spPr>)/.exec(PptxPackage.load(result.pptx).readText('ppt/slides/slide1.xml'))?.[1];
  };
  // The box its layout gives it, stated on the slide: the same shape in the same place, turned as it was.
  const same = { x: 457200 / 9144000, y: 1600200 / 6858000, w: 8229600 / 9144000, h: 4525963 / 6858000 };
  assert.equal(propsOf(turned, same), `<p:spPr><a:xfrm rot="16200000" flipH="1">${place}</a:xfrm></p:spPr>`);
  assert.equal(propsOf(turned), '<p:spPr/>', 'with no box it states no place, as before');
  // A turn that the slide master sets is the layout's to pass on.
  const fromMaster = withPart(plain, 'ppt/slideMasters/slideMaster1.xml', (xml) => xml.replace(`<a:xfrm>${place}</a:xfrm>`, `<a:xfrm rot="5400000">${place}</a:xfrm>`));
  assert.notDeepEqual(fromMaster, plain);
  assert.equal(propsOf(fromMaster, same), `<p:spPr><a:xfrm rot="5400000">${place}</a:xfrm></p:spPr>`);
  // A place that is not turned states none, as before.
  assert.equal(propsOf(plain, same), `<p:spPr><a:xfrm>${place}</a:xfrm></p:spPr>`);

  // A shape that states its own place is turned as it says, and is not asked how its layout turns it.
  const tree = rootElement(parseXml(`<p:spTree xmlns:a="${NS.a}" xmlns:p="${NS.p}"><p:sp><p:nvSpPr/><p:spPr><a:xfrm rot="60000"><a:off x="1" y="2"/><a:ext cx="3" cy="4"/></a:xfrm></p:spPr></p:sp></p:spTree>`));
  const own = childElements(tree)[0] as Element;
  placeShape(own, { x: 0.25, y: 0.5, w: 0.5, h: 0.25 }, 1000, 400, () => assert.fail('a shape with a place of its own takes nothing from its layout'));
  assert.equal(path(own, [NS.p, 'spPr'], [NS.a, 'xfrm'])?.getAttribute('rot'), '60000');
});
