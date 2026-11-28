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
