// Pictures of slides through a preview provider: the hook itself with a made-up provider, where
// the chat tools keep the pictures, the thumbnails of a template's patterns, and the adapter for
// the Pagus library on real decks.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import * as pagusCore from '@pagus-kit/core';
import * as pagusRenderer from '@pagus-kit/renderer';
import { placeholderPhoto } from '../examples/placeholder.ts';
import { PptxPackage, TOOL_NAMES, loadTemplate, memoryStore, pagusPreviews, patternPreviews, presentationTools, previewDeck, previewExtension, sampleDeck, storeKeys } from '../src/index.ts';
import type { DeckSpec, PreviewProvider, PreviewRequest, TemplateManifest } from '../src/index.ts';
import { readPresentation } from '../src/pptx/presentation.ts';
import { buildFixturePptx, fixtureManifest } from './fixture.ts';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const demoManifest = JSON.parse(readFileSync(join(root, 'templates', 'demo.manifest.json'), 'utf8')) as TemplateManifest;
const demo = loadTemplate(readFileSync(join(root, 'templates', 'demo.pptx')), demoManifest);
const text = (data: Uint8Array) => new TextDecoder().decode(data);

/** A provider that draws nothing: one small SVG for each slide, naming the slide. It records what it was asked. */
function counting(): PreviewProvider & { requests: PreviewRequest[] } {
  const requests: PreviewRequest[] = [];
  return {
    requests,
    async renderSlides(request) {
      requests.push(request);
      const count = readPresentation(PptxPackage.load(request.pptx)).slides.length;
      return Array.from({ length: count }, (_, index) => index + 1)
        .filter((slide) => !request.slides || request.slides.includes(slide))
        .map((slide) => ({ slide, mimeType: 'image/svg+xml', data: new TextEncoder().encode(`<svg data-slide="${slide}"/>`), width: 960, height: 540 }));
    },
  };
}

test('a preview is named in the store by its type', () => {
  assert.equal(previewExtension({ mimeType: 'image/svg+xml' }), 'svg');
  assert.equal(previewExtension({ mimeType: 'image/png' }), 'png');
  assert.equal(previewExtension({ mimeType: 'image/jpeg' }), 'jpg');
  assert.equal(previewExtension({ mimeType: 'IMAGE/WEBP; q=1' }), 'webp');
  assert.equal(previewExtension({ mimeType: 'application/pdf' }), 'bin');
  assert.equal(storeKeys.preview('deck_7', 3, 'svg'), 'preview/deck_7/slide-03.svg');
});

// --- the chat tools ---------------------------------------------------------------------------

const outline = { title: 'Dogs', slides: [{ pattern: 'content', purpose: 'Why dogs' }, { pattern: 'closing', purpose: 'Thanks' }] };
const content = { s1: { title: 'Dogs are great', body: ['Loyal'], note: 'A note', photo: { prompt: 'A dog', alt: 'Dog' } }, s2: {} };

function tools(preview: PreviewProvider | undefined, ...answers: unknown[]) {
  const store = memoryStore();
  let next = 0;
  const options: Parameters<typeof presentationTools>[0] = {
    template: loadTemplate(buildFixturePptx(), fixtureManifest),
    llm: { generateJson: async () => answers.shift() },
    store,
    fields: { closing: 'Thank you' },
    images: { generateImage: async () => placeholderPhoto(20, 10, [0, 0, 0], [255, 255, 255]) },
    newId: (kind) => `${kind}_${++next}`,
  };
  if (preview) options.preview = preview;
  return { store, tools: presentationTools(options) };
}

test('the tools draw every presentation they create or change, and keep the pictures in the store', async () => {
  const preview = counting();
  const edit = {
    summary: 'Shortened slide 1.',
    language: 'en',
    title: 'Dogs',
    fields: { closing: 'Thank you' },
    slides: [
      { from: 1, pattern: 'content', change: 'Shorter title', images: false },
      { from: 2, pattern: 'closing', change: '', images: false },
    ],
  };
  const { store, tools: set } = tools(preview, outline, content, edit, { s1: { title: 'Dogs', body: ['Loyal'], note: 'A note' } });

  await set.call(TOOL_NAMES.plan, { topic: 'A deck about dogs', language: 'en', slide_count: 2 });
  assert.equal(preview.requests.length, 0, 'a plan has nothing to draw');

  const created = await set.call(TOOL_NAMES.create, { plan_id: 'plan_1' });
  assert.equal(created.output.presentation_id, 'deck_2');
  // The chat model gets the keys; the app gets the pictures themselves.
  assert.deepEqual(created.output.previews, ['preview/deck_2/slide-01.svg', 'preview/deck_2/slide-02.svg']);
  assert.deepEqual(created.previews?.map((picture) => [picture.slide, picture.mimeType, text(picture.data)]), [
    [1, 'image/svg+xml', '<svg data-slide="1"/>'],
    [2, 'image/svg+xml', '<svg data-slide="2"/>'],
  ]);
  assert.equal(text((await store.get('preview/deck_2/slide-02.svg')) as Uint8Array), '<svg data-slide="2"/>');
  // The provider was handed the file that was stored.
  assert.deepEqual(preview.requests[0]?.pptx, await store.get(storeKeys.pptx('deck_2')));

  const edited = await set.call(TOOL_NAMES.edit, { presentation_id: 'deck_2', instruction: 'Shorten the first title' });
  assert.equal(edited.output.presentation_id, 'deck_3');
  assert.deepEqual(edited.output.previews, ['preview/deck_3/slide-01.svg', 'preview/deck_3/slide-02.svg']);
  assert.ok(store.keys().includes('preview/deck_2/slide-01.svg'), 'the earlier version keeps its pictures');
});

test('a presentation stands when its pictures cannot be made, and nothing is drawn without a provider', async () => {
  const failing: PreviewProvider = {
    async renderSlides() {
      throw new Error('the renderer is not reachable');
    },
  };
  const broken = tools(failing, outline, content);
  await broken.tools.call(TOOL_NAMES.plan, { topic: 'A deck about dogs', language: 'en', slide_count: 2 });
  const created = await broken.tools.call(TOOL_NAMES.create, { plan_id: 'plan_1' });
  assert.equal(created.output.presentation_id, 'deck_2');
  assert.equal(created.output.preview_error, 'the renderer is not reachable');
  assert.equal(created.output.previews, undefined);
  assert.equal(created.previews, undefined);
  assert.ok(created.pptx && (await broken.store.get(storeKeys.pptx('deck_2'))));

  const plain = tools(undefined, outline, content);
  await plain.tools.call(TOOL_NAMES.plan, { topic: 'A deck about dogs', language: 'en', slide_count: 2 });
  const without = await plain.tools.call(TOOL_NAMES.create, { plan_id: 'plan_1' });
  assert.deepEqual([without.output.previews, without.output.preview_error, without.previews], [undefined, undefined, undefined]);
  assert.deepEqual(plain.store.keys().filter((key) => key.startsWith('preview/')), []);
});

// --- patterns and decks -----------------------------------------------------------------------

test('every pattern gets a thumbnail: its slide of the sample deck', async () => {
  const preview = counting();
  const pictures = await patternPreviews(demo, preview);
  assert.deepEqual(Object.keys(pictures), demoManifest.patterns.map((pattern) => pattern.id));
  // The sample deck has one slide for each pattern, in the manifest's order. A pattern derived
  // from another pattern's template slide therefore has a picture of its own.
  demoManifest.patterns.forEach((pattern, index) => assert.equal(text(pictures[pattern.id]?.data as Uint8Array), `<svg data-slide="${index + 1}"/>`));
  const derived = demoManifest.patterns.filter((pattern) => demoManifest.patterns.some((other) => other !== pattern && other.sourceSlide === pattern.sourceSlide));
  assert.ok(derived.length >= 2);
  assert.equal(readPresentation(PptxPackage.load(preview.requests[0]?.pptx as Uint8Array)).slides.length, demoManifest.patterns.length);
});

test('previewDeck renders a deck and draws it in one call', async () => {
  const { deck, assets } = sampleDeck(demo);
  const { pptx, previews } = await previewDeck(demo, deck, counting(), { assets, layout: 'adaptive' });
  assert.equal(readPresentation(PptxPackage.load(pptx)).slides.length, deck.slides.length);
  assert.deepEqual(previews.map((picture) => picture.slide), deck.slides.map((_, index) => index + 1));
});

// --- the Pagus adapter ------------------------------------------------------------------------

const pagus = pagusPreviews(pagusCore, pagusRenderer);

test('Pagus draws each slide as an SVG whose text is real text', async () => {
  const { deck, assets } = sampleDeck(demo);
  const { previews } = await previewDeck(demo, deck, pagus, { assets, layout: 'adaptive' });
  assert.equal(previews.length, demoManifest.patterns.length);
  for (const picture of previews) {
    assert.equal(picture.mimeType, 'image/svg+xml');
    assert.match(text(picture.data), /^<svg[^>]* viewBox="0 0 1279\.9\d* 720"/);
    assert.deepEqual([Math.round(picture.width ?? 0), picture.height], [1280, 720]);
  }
  // The title of the cover is in the picture as text, in the template's typeface and weight.
  const title = deck.slides[0]?.slots.title as string;
  assert.match(text(previews[0]?.data as Uint8Array), new RegExp(`font-family:'Cambria'[^"]*font-weight:bold[^"]*">${title}<`));
  // English paragraphs are left to run left to right.
  assert.doesNotMatch(text(previews[0]?.data as Uint8Array), /dir="rtl"/);

  // Only the slides asked for are drawn.
  const { pptx } = await previewDeck(demo, deck, counting(), { assets, layout: 'adaptive' });
  const some = await pagus.renderSlides({ pptx, slides: [2, 5] });
  assert.deepEqual(some.map((picture) => picture.slide), [2, 5]);
  assert.equal(text(some[0]?.data as Uint8Array), text(previews[1]?.data as Uint8Array));
});

test('Hebrew paragraphs are marked right to left, so a browser puts their punctuation and mixed text in order', async () => {
  const deck: DeckSpec = {
    version: 1,
    language: 'he',
    direction: 'rtl',
    fields: { organizationDepartment: 'אופני הנהר' },
    slides: [
      {
        pattern: 'text-only',
        slots: {
          title: 'כותרת בעברית',
          subtitle: 'An English line',
          body: ['שאלות: hello@example.org.', '2025 היה שנה טובה.', 'AI בשירות הלקוחות.'],
        },
      },
    ],
  };
  const { previews } = await previewDeck(demo, deck, pagus, { layout: 'adaptive' });
  const svg = text(previews[0]?.data as Uint8Array);
  const direction = (words: string) => new RegExp(`<p dir="rtl" [^>]*>(?:<[^>]+>)*${words}`).test(svg);
  assert.ok(direction('כותרת'), 'the Hebrew title');
  assert.ok(direction('שאלות: hello@example\\.org\\.'), 'Hebrew followed by an address');
  // A paragraph that starts with a number takes its direction from its first letter.
  assert.ok(direction('2025 '), 'a paragraph that starts with digits');
  // In a deck that reads right to left, a Hebrew line that starts with a Latin word reads right to left, as in the pptx.
  assert.ok(direction('AI בשירות'), 'a Hebrew line that starts with a Latin word');
  assert.match(svg, /<p (?!dir=)[^>]*>(?:<[^>]+>)*An English line/);
});

test('the adapter passes its options on and stops when the caller gives up', async () => {
  const seen: unknown[] = [];
  const renderer = { renderSlide: (slide: unknown, size: unknown, options: unknown) => (seen.push(options), pagusRenderer.renderSlide(slide as never, size as never, options as never)) };
  const scaled = pagusPreviews(pagusCore, renderer, { scale: 0.5, fontSubstitutes: { Calibri: 'Carlito' } });
  const { deck, assets } = sampleDeck(demo);
  const { previews } = await previewDeck(demo, { ...deck, slides: deck.slides.slice(0, 1) }, scaled, { assets, layout: 'adaptive' });
  assert.deepEqual(seen, [{ scale: 0.5, fontSubstitutes: { Calibri: 'Carlito' } }]);
  assert.deepEqual([Math.round(previews[0]?.width ?? 0), previews[0]?.height], [640, 360]);
  // The substitute is named after the template's typeface, for a viewer that does not have that one.
  assert.match(text(previews[0]?.data as Uint8Array), /font-family:'Calibri', 'Carlito'/);

  const stopped = new AbortController();
  stopped.abort();
  await assert.rejects(pagus.renderSlides({ pptx: readFileSync(join(root, 'templates', 'demo.pptx')), signal: stopped.signal }), /abort/i);
});

// --- where Pagus draws otherwise than PowerPoint, and the adapter puts it right ----------------

/** The file with some of its parts changed. */
function edited(pptx: Uint8Array, changes: Record<string, (xml: string) => string>): Uint8Array {
  const pkg = PptxPackage.load(pptx);
  for (const [part, change] of Object.entries(changes)) {
    const before = pkg.readText(part);
    const after = change(before);
    assert.notEqual(after, before, `the change to ${part} found what it changes`);
    pkg.write(part, after);
  }
  return pkg.save();
}
const demoPptx = new Uint8Array(readFileSync(join(root, 'templates', 'demo.pptx')));
const drawn = async (pptx: Uint8Array, direction?: 'ltr' | 'rtl') => (await pagus.renderSlides(direction ? { pptx, direction } : { pptx })).map((picture) => text(picture.data));
/** A red box with the given id, as a master, a layout or a slide holds it. */
const box = (id: number) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Box ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></p:spPr></p:sp></p:spTree>`;

test('line spacing in percent is of a single line, 1.2 times the font size, as PowerPoint sets it', async () => {
  const pptx = edited(demoPptx, { 'ppt/slides/slide2.xml': (xml) => xml.replace('<a:pPr algn="l"/>', '<a:pPr algn="l"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc></a:pPr>') });
  const svg = (await drawn(pptx))[1] as string;
  // Pagus writes 90% as 0.9 of the font size.
  const paragraph = /<p [^>]*style="([^"]*)"[^>]*>(?:<[^>]+>)*Organization name/.exec(svg)?.[1] ?? '';
  assert.match(paragraph, /line-height:1\.08(;|$)/);
  assert.doesNotMatch(svg, /line-height:0\.9[;"]/);
  // The paragraph has its text's size (12 pt) and typeface: at the browser's default 16 px its own
  // line would set the least spacing, and 12 pt text would stand 16 x 1.08 apart.
  assert.match(paragraph, /font-size:16px;font-family:'Calibri'/);
  // A paragraph that sets no spacing keeps the box's single spacing.
  assert.match(svg, /<div xmlns="http:\/\/www\.w3\.org\/1999\/xhtml"[^>]*line-height:1\.2[;"]/);
});

test('a box marked to fit its text is drawn at its stored size, with the text at its anchor', async () => {
  // The cover's title is anchored to the bottom of a box that fits its text (spAutoFit). PowerPoint
  // shows it low on the slide; Pagus would set it from the box's top.
  const svg = (await drawn(demoPptx))[0] as string;
  assert.match(svg, /justify-content:flex-end[^"]*"><p [^>]*>(?:<[^>]+>)*Presentation title on two lines/);

  // A title placeholder that fits its text does not take the master's shrink to fit (normAutofit) instead.
  const title = `<p:sp><p:nvSpPr><p:cNvPr id="90" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3657600" cy="457200"/></a:xfrm></p:spPr><p:txBody><a:bodyPr anchor="b"><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>A title that fits its box</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>`;
  assert.match(text(PptxPackage.load(demoPptx).read('ppt/slideMasters/slideMaster1.xml')), /<a:normAutofit\/>/);
  const fitted = (await drawn(edited(demoPptx, { 'ppt/slides/slide2.xml': (xml) => xml.replace('</p:spTree>', title) })))[1] as string;
  const group = /<g data-pagus-id="90"[\s\S]*?<\/g>/.exec(fitted)?.[0] ?? '';
  assert.match(group, /justify-content:flex-end/);
  assert.doesNotMatch(group, /data-pagus-shrink-fit/);
});

test('shapes that a slide or its layout hides are not drawn, and every shape keeps the id the file gives it', async () => {
  const pptx = edited(demoPptx, {
    'ppt/slideMasters/slideMaster1.xml': (xml) => xml.replace('</p:spTree>', box(77)),
    'ppt/slideLayouts/slideLayout7.xml': (xml) => xml.replace('</p:spTree>', box(66)),
    'ppt/slideLayouts/slideLayout1.xml': (xml) => xml.replace('</p:spTree>', box(88)).replace('<p:sldLayout ', '<p:sldLayout showMasterSp="0" '),
    // Slide 1 hides what it inherits ("Hide background graphics"); slide 3 uses a layout that hides the master's shapes.
    'ppt/slides/slide1.xml': (xml) => xml.replace(/<p:sld /, '<p:sld showMasterSp="0" '),
    'ppt/slides/_rels/slide3.xml.rels': (xml) => xml.replace('slideLayout7.xml', 'slideLayout1.xml'),
  });
  const [first, second, third] = await drawn(pptx);
  const ids = (svg: string | undefined) => [77, 66, 88].filter((id) => new RegExp(`data-pagus-id="${id}"`).test(svg ?? ''));
  assert.deepEqual(ids(first), [], 'the slide hides the master and layout shapes');
  assert.deepEqual(ids(second), [77, 66], 'a slide that hides nothing shows both');
  assert.deepEqual(ids(third), [88], 'the layout hides the master shape and shows its own');
  assert.doesNotMatch([first, second, third].join(''), /data-pagus-id="\d{10}"/);

  // Ids as large as the adapter's own marks are left as they are, and nothing is hidden by mistake.
  const large = edited(pptx, { 'ppt/slides/slide1.xml': (xml) => xml.replace('</p:spTree>', box(2_000_000_042)), 'ppt/slides/slide2.xml': (xml) => xml.replace('</p:spTree>', box(3_000_000_007)) });
  const [one, two] = await drawn(large);
  assert.match(one as string, /data-pagus-id="2000000042"/, 'the slide hides inherited shapes, not its own');
  assert.match(two as string, /data-pagus-id="3000000007"/);
});

test('a bullet takes the size of its text and fills the hanging indent, so the text starts at the margin', async () => {
  // The demo template's list, and the same list with its first point aligned right.
  const right = edited(demoPptx, { 'ppt/slides/slide4.xml': (xml) => xml.replace('<a:pPr algn="l" marL="274320" indent="-274320">', '<a:pPr algn="r" marL="274320" indent="-274320">') });
  for (const pptx of [demoPptx, right]) {
    const svg = (await drawn(pptx))[3] as string;
    const bullets = [...svg.matchAll(/<p [^>]*text-indent:(-[\d.]+)px[^>]*><span style="([^"]*)">•<\/span>(.)/g)];
    assert.equal(bullets.length, 4);
    for (const [, indent, style, after] of bullets) {
      assert.match(style as string, /font-size:[\d.]+px/, 'Pagus gave the bullet no size');
      // The bullet's box fills the indent; its own text starts at its start, even in a line aligned right.
      assert.ok((style as string).includes(`display:inline-block;min-width:${Number(indent) * -1}px;text-indent:0;text-align:start`));
      assert.equal(after, '<', 'no space between the bullet and its text: the indent sets the gap');
    }
  }
});

test('a right-to-left paragraph has its margin and its hanging bullet on the right', async () => {
  const hebrew = edited(demoPptx, { 'ppt/slides/slide4.xml': (xml) => xml.replace(/<a:t>[^<]*point[^<]*<\/a:t>/g, '<a:t>נקודה ברשימה</a:t>') });
  const svg = (await drawn(hebrew, 'rtl'))[3] as string;
  const points = [...svg.matchAll(/<p dir="rtl" [^>]*style="([^"]*)"[^>]*><span style="([^"]*)">•<\/span>/g)];
  assert.equal(points.length, 4);
  for (const [, paragraph, bullet] of points) {
    assert.match(paragraph as string, /text-indent:-28\.8px;margin-right:28\.8px/);
    assert.doesNotMatch(paragraph as string, /margin-left:/);
    assert.match(bullet as string, /display:inline-block;min-width:28\.8px/);
  }
});

/** The rows of the tables of an SVG: each cell's attributes, and its words. */
const tableRows = (svg: string) =>
  [...svg.matchAll(/<tr [^>]*>([\s\S]*?)<\/tr>/g)].map(([, row]) =>
    [...(row as string).matchAll(/<td ([^>]*)>([\s\S]*?)<\/td>/g)].map(([, attributes, cell]) => ({ attributes: attributes as string, words: (cell as string).replace(/<[^>]+>/g, '').replace(/\u2060/g, '').trim() })),
  );

test('a right-to-left table is drawn with its first column on the right, and its cells at their anchor and margins', async () => {
  const hebrew = JSON.parse(readFileSync(join(root, 'examples', 'decks', 'patterns.he.deck.json'), 'utf8')) as DeckSpec;
  const table = hebrew.slides.find((slide) => slide.pattern === 'table') as DeckSpec['slides'][number];
  const { pptx, previews } = await previewDeck(demo, { ...hebrew, slides: [table] }, pagus, { layout: 'adaptive' });
  const svg = text(previews[0]?.data as Uint8Array);
  assert.match(text(PptxPackage.load(pptx).read('ppt/slides/slide1.xml')), /<a:tblPr [^>]*rtl="1"/);

  const rows = tableRows(svg);
  const header = (table.slots.table as { header: string[] }).header;
  assert.deepEqual(rows[0]?.map((cell) => cell.words), [...header].reverse(), 'drawn left to right, the last column comes first');
  // The cells are centred as the template says (anchor="ctr" on the cell), with its margins; a row can grow and a long word breaks.
  assert.ok(rows.flat().every((cell) => /vertical-align:middle/.test(cell.attributes)));
  assert.match(svg, /<td [^>]*><div style="[^"]*justify-content:center[^"]*height:auto[^"]*padding:4\.8px 14\.4px 4\.8px 14\.4px[^"]*overflow-wrap:anywhere"/);
  assert.match(svg, /<foreignObject [^>]*overflow="visible"><table /);

  // Columns of different widths, and a first cell with its margins and a line on one side: all mirrored.
  const widths = [1_000_000, 2_000_000, 3_000_000, 5_274_552];
  const shaped = edited(pptx, {
    'ppt/slides/slide1.xml': (xml) => {
      let column = 0;
      return xml
        .replace(/<a:gridCol w="\d+"\/>/g, () => `<a:gridCol w="${widths[column++]}"/>`)
        .replace(/<a:tcPr ([^>]*?)marL="\d+" marR="\d+"([^>]*)>/, '<a:tcPr $1marL="0" marR="457200"$2><a:lnL w="25400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:lnL>');
    },
  });
  const drawnShaped = (await drawn(shaped, 'rtl'))[0] as string;
  const columns = [.../<colgroup>([\s\S]*?)<\/colgroup>/.exec(drawnShaped)?.[1]?.matchAll(/width:([\d.]+)px/g) ?? []].map(([, width]) => Math.round(Number(width)));
  assert.deepEqual(columns, widths.map((width) => Math.round((width / 914400) * 96)).reverse());
  const firstCell = tableRows(drawnShaped)[0]?.at(-1)?.attributes ?? '';
  assert.match(firstCell, /border-right:[\d.]+px solid #FF0000/, 'the line on the first cell\'s left is on its right');
  assert.match(drawnShaped, /<div style="[^"]*padding:4\.8px 0px 4\.8px 48px/, 'and so are its margins');

  // A row whose first cell spans two columns comes out mirrored, the spanning cell at the right.
  const merged = edited(pptx, {
    'ppt/slides/slide1.xml': (xml) => {
      let count = 0;
      return xml.replace(/<a:tc>/g, (tag) => (++count === 5 ? '<a:tc gridSpan="2">' : count === 6 ? '<a:tc hMerge="1">' : tag));
    },
  });
  const second = tableRows((await drawn(merged, 'rtl'))[0] as string)[1] ?? [];
  const first = (table.slots.table as { rows: string[][] }).rows[0] as string[];
  assert.deepEqual(second.map((cell) => [/colspan="(\d)"/.exec(cell.attributes)?.[1] ?? '1', cell.words]), [['1', first[3]], ['1', first[2]], ['2', first[0]]]);
});

test('a right-to-left table keeps its style: the first column and the column bands where they belong', async () => {
  const id = '{11111111-2222-3333-4444-555555555555}';
  const fill = (part: string, colour: string) => `<a:${part}><a:tcStyle><a:fill><a:solidFill><a:srgbClr val="${colour}"/></a:solidFill></a:fill></a:tcStyle></a:${part}>`;
  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="${id}"><a:tblStyle styleId="${id}" styleName="Test">${fill('wholeTbl', 'EEEEEE')}${fill('band1V', '00AA00')}${fill('firstCol', 'FF0000')}${fill('lastCol', '0000FF')}</a:tblStyle></a:tblStyleLst>`;
  // The demo table without its cells' own fills, so that the style shows.
  const styled = (flags: string, rtl: boolean) =>
    edited(demoPptx, {
      'ppt/tableStyles.xml': () => styles,
      'ppt/slides/slide8.xml': (xml) =>
        xml
          .replace(/<a:tblPr [^>]*><a:tableStyleId>[^<]*<\/a:tableStyleId>/, `<a:tblPr ${flags}${rtl ? ' rtl="1"' : ''}><a:tableStyleId>${id}</a:tableStyleId>`)
          .replace(/(<a:tcPr[^>]*>)<a:solidFill><a:srgbClr val="[0-9A-F]{6}"\/><\/a:solidFill>/g, '$1'),
    });
  const colours = async (pptx: Uint8Array, direction: 'ltr' | 'rtl') => [...(/<tr [^>]*>([\s\S]*?)<\/tr>/.exec((await drawn(pptx, direction))[7] as string)?.[1] ?? '').matchAll(/<td style="[^"]*background:(#[0-9A-F]{6})/g)].map(([, colour]) => colour);

  for (const flags of ['firstCol="1"', 'bandCol="1"', 'firstCol="1" bandCol="1"']) {
    const ltr = await colours(styled(flags, false), 'ltr');
    assert.deepEqual(await colours(styled(flags, true), 'rtl'), [...ltr].reverse(), `${flags}: the row of the table that reads right to left is the row left to right, mirrored`);
  }
});

test('a heading set run in keeps the space after it in a preview, which Pagus would trim', async () => {
  const pagus = pagusPreviews(pagusCore, pagusRenderer);
  const decks = JSON.parse(readFileSync(join(root, 'test', 'fixtures', 'documents-0.6.5.json'), 'utf8')) as Record<string, DeckSpec>;
  const deck = structuredClone(decks['document en dense x2'] as DeckSpec);
  deck.slides = [{ ...(deck.slides[0] as DeckSpec['slides'][number]), headings: ['Riders'] }];
  const { previews } = await previewDeck(demo, deck, pagus, { layout: 'adaptive' });
  const words = text(previews[0]?.data as Uint8Array).replace(/<[^>]+>/g, '');
  assert.match(words, /Riders[\u2060\s]+Students and commuters/);
  assert.doesNotMatch(words, /RidersStudents/);
});
