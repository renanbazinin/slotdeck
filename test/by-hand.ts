// What a person adds to a deck by hand, drawn onto the slides of a real file: a logo in a corner,
// a line of text at the foot. For the cases a deck of placeholders alone does not show.
import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { placeholderPhoto } from '../examples/placeholder.ts';
import { PptxPackage } from '../src/index.ts';
import { readPresentation } from '../src/pptx/presentation.ts';

/** A deck made by hand of five slides whose every text is a placeholder: a title slide, three slides of a title over a list, a title slide. */
export const placeholdersPptx = (): Uint8Array => new Uint8Array(readFileSync(new URL('./fixtures/placeholders.pptx', import.meta.url)));

/** A place on the slide, as fractions of it. */
export interface Place {
  x: number;
  y: number;
  w: number;
  h: number;
}

const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

/** The same deck with one of its parts changed: a slide master, a layout. */
export function withPart(pptx: Uint8Array, name: string, change: (xml: string) => string): Uint8Array {
  const files = unzipSync(pptx);
  files[name] = strToU8(change(strFromU8(files[name] as Uint8Array)));
  return zipSync(files);
}

/** The same deck with properties on every run of its slides, as PowerPoint writes a run: `<a:rPr lang="en-US"/>`, which states no size. */
export function withRunProperties(pptx: Uint8Array): Uint8Array {
  const slides = Object.keys(unzipSync(pptx)).flatMap((name) => /^ppt\/slides\/slide(\d+)\.xml$/.exec(name)?.[1] ?? []);
  return withSlides(pptx, slides.map(Number), (xml) => xml.replaceAll('<a:r><a:t>', '<a:r><a:rPr lang="en-US"/><a:t>'));
}

/** The same deck with the XML of some of its slides changed. */
export function withSlides(pptx: Uint8Array, slides: readonly number[], change: (xml: string, slide: number) => string): Uint8Array {
  const files = unzipSync(pptx);
  for (const number of slides) {
    const name = `ppt/slides/slide${number}.xml`;
    files[name] = strToU8(change(strFromU8(files[name] as Uint8Array), number));
  }
  return zipSync(files);
}

/**
 * The deck made longer: copies of its second slide (a title over a list) put before its last
 * slide, each with a title of its own. The files of the new slides are numbered on from the last
 * (`slide6.xml`, `slide7.xml`), which is how the other helpers here name a slide.
 */
export function withMoreSlides(pptx: Uint8Array, more: number): Uint8Array {
  const files = unzipSync(pptx);
  const text = (name: string) => strFromU8(files[name] as Uint8Array);
  const count = Object.keys(files).filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name)).length;
  let presentation = text('ppt/presentation.xml');
  let rels = text('ppt/_rels/presentation.xml.rels');
  let types = text('[Content_Types].xml');
  const last = [...presentation.matchAll(/<p:sldId [^>]*\/>/g)].at(-1)?.[0] as string;
  const ids = [...presentation.matchAll(/<p:sldId id="(\d+)"/g)].map((match) => Number(match[1]));
  for (let index = 1; index <= more; index++) {
    const number = count + index;
    files[`ppt/slides/slide${number}.xml`] = strToU8(text('ppt/slides/slide2.xml').replace(/<a:t>[^<]*<\/a:t>/, `<a:t>One more slide ${index}</a:t>`));
    files[`ppt/slides/_rels/slide${number}.xml.rels`] = strToU8(text('ppt/slides/_rels/slide2.xml.rels'));
    rels = rels.replace('</Relationships>', `<Relationship Id="rIdMore${index}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${number}.xml"/></Relationships>`);
    types = types.replace('</Types>', `<Override PartName="/ppt/slides/slide${number}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`);
    presentation = presentation.replace(last, `<p:sldId id="${Math.max(...ids) + index}" r:id="rIdMore${index}"/>${last}`);
  }
  files['ppt/presentation.xml'] = strToU8(presentation);
  files['ppt/_rels/presentation.xml.rels'] = strToU8(rels);
  files['[Content_Types].xml'] = strToU8(types);
  return zipSync(files);
}

/**
 * The deck with one picture drawn on each of the given slides, in the same place, as a logo that
 * is on no layout: the picture is a part of the file, and each slide points at it.
 */
export function withPicture(pptx: Uint8Array, slides: readonly number[], place: Place, id = 90): Uint8Array {
  const { slideWidth, slideHeight } = readPresentation(PptxPackage.load(pptx));
  const files = unzipSync(pptx);
  const media = `ppt/media/byhand${id}.png`;
  files[media] = new Uint8Array(placeholderPhoto(80, 48, [14, 124, 123], [244, 162, 89]));
  const types = strFromU8(files['[Content_Types].xml'] as Uint8Array);
  if (!/Extension="png"/.test(types)) files['[Content_Types].xml'] = strToU8(types.replace('<Default ', '<Default Extension="png" ContentType="image/png"/><Default '));
  for (const number of slides) {
    const rels = `ppt/slides/_rels/slide${number}.xml.rels`;
    files[rels] = strToU8(strFromU8(files[rels] as Uint8Array).replace('</Relationships>', `<Relationship Id="rIdHand${id}" Type="${IMAGE_REL}" Target="../media/byhand${id}.png"/></Relationships>`));
    const name = `ppt/slides/slide${number}.xml`;
    const picture =
      `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Logo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
      `<p:blipFill><a:blip r:embed="rIdHand${id}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
      `<p:spPr><a:xfrm><a:off x="${Math.round(place.x * slideWidth)}" y="${Math.round(place.y * slideHeight)}"/><a:ext cx="${Math.round(place.w * slideWidth)}" cy="${Math.round(place.h * slideHeight)}"/></a:xfrm>` +
      `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
    files[name] = strToU8(strFromU8(files[name] as Uint8Array).replace('</p:spTree>', `${picture}</p:spTree>`));
  }
  return zipSync(files);
}

/**
 * The deck with a picture placeholder on one slide layout, and on a slide of that layout a
 * picture in it that states no place of its own: where it stands is the layout's to say, as the
 * pictures of a photo album made in PowerPoint are. `turn` is how the layout turns it (`rot="5400000"`).
 */
export function withPicturePlaceholder(pptx: Uint8Array, slide: number, layout: string, place: Place, turn = '', id = 95): Uint8Array {
  const { slideWidth, slideHeight } = readPresentation(PptxPackage.load(pptx));
  const files = unzipSync(pptx);
  const text = (name: string) => strFromU8(files[name] as Uint8Array);
  files['ppt/media/byhand-held.png'] = new Uint8Array(placeholderPhoto(120, 80, [14, 124, 123], [244, 162, 89]));
  const types = text('[Content_Types].xml');
  if (!/Extension="png"/.test(types)) files['[Content_Types].xml'] = strToU8(types.replace('<Default ', '<Default Extension="png" ContentType="image/png"/><Default '));
  const frame = `<a:xfrm${turn ? ` ${turn}` : ''}><a:off x="${Math.round(place.x * slideWidth)}" y="${Math.round(place.y * slideHeight)}"/><a:ext cx="${Math.round(place.w * slideWidth)}" cy="${Math.round(place.h * slideHeight)}"/></a:xfrm>`;
  const held =
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Picture Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="pic" idx="13"/></p:nvPr></p:nvSpPr>` +
    `<p:spPr>${frame}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>`;
  files[layout] = strToU8(text(layout).replace('</p:spTree>', `${held}</p:spTree>`));
  const rels = `ppt/slides/_rels/slide${slide}.xml.rels`;
  files[rels] = strToU8(text(rels).replace('</Relationships>', `<Relationship Id="rIdHeld" Type="${IMAGE_REL}" Target="../media/byhand-held.png"/></Relationships>`));
  const picture =
    `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Picture Placeholder"/><p:cNvPicPr><a:picLocks noGrp="1" noChangeAspect="1"/></p:cNvPicPr><p:nvPr><p:ph type="pic" idx="13"/></p:nvPr></p:nvPicPr>` +
    `<p:blipFill><a:blip r:embed="rIdHeld"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr/></p:pic>`;
  files[`ppt/slides/slide${slide}.xml`] = strToU8(text(`ppt/slides/slide${slide}.xml`).replace('</p:spTree>', `${picture}</p:spTree>`));
  return zipSync(files);
}

/** The deck with one text box drawn on each of the given slides, in the same place: a line at the foot, a label over the title. */
export function withTextBox(pptx: Uint8Array, slides: readonly number[], place: Place, text: string, size: number, id = 91): Uint8Array {
  const { slideWidth, slideHeight } = readPresentation(PptxPackage.load(pptx));
  const box =
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="By hand"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${Math.round(place.x * slideWidth)}" y="${Math.round(place.y * slideHeight)}"/><a:ext cx="${Math.round(place.w * slideWidth)}" cy="${Math.round(place.h * slideHeight)}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
    `<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="${Math.round(size * 100)}"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;
  return withSlides(pptx, slides, (xml) => xml.replace('</p:spTree>', `${box}</p:spTree>`));
}
