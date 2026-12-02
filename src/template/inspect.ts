import { isRelType, readRels, resolveTarget } from '../pptx/package.ts';
import type { PptxPackage } from '../pptx/package.ts';
import { readPresentation } from '../pptx/presentation.ts';
import { NS, childElement, childElements, descendants, parseXml, path, rootElement } from '../pptx/xml.ts';
import type { Element } from '../pptx/xml.ts';
import { TextStyles } from '../text/styles.ts';
import { readImageInfo } from '../util/image.ts';

export type ShapeKind = 'text' | 'picture' | 'shape' | 'line' | 'group' | 'table' | 'other';

/** Position and size as fractions of the slide (0..1), after group transforms. */
export interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface ShapeInfo {
  /** `p:cNvPr/@id`, unique within the slide. This is what a manifest slot points at. */
  id: string;
  name: string;
  kind: ShapeKind;
  box: Box;
  /** Id of the enclosing group, when nested. */
  groupId?: string;
  /** Placeholder type when the shape is a layout placeholder (e.g. `sldNum`). */
  placeholder?: string;
  /** Paragraph texts, for shapes that carry text. */
  paragraphs?: string[];
  /** Distinct font sizes in points, largest first. */
  fontSizes?: number[];
  image?: {
    part: string;
    width?: number;
    height?: number;
    cropped: boolean;
    geometry: string;
  };
  /** Size of a table, with the header row counted. */
  table?: { columns: number; rows: number };
  /**
   * What a placeholder with text takes from its slide layout, or its master, because its own slide
   * states none: its place (`box` is then where the layout puts it) and the size of its text
   * (`fontSizes` is then the sizes its paragraphs are set at, to half a point, largest first: one
   * size for most texts, two for a list with a second level). Most titles and bodies of a deck made
   * by hand are such placeholders. Left out for a shape that states both itself. From 0.11.0;
   * before, such a shape was read with no size at the corner of the slide, and its text with no
   * size. From 0.11.1 a picture placeholder that states no place has its layout's as well.
   *
   * The sizes are the ones the text is set at, as the sizes a slide states are: where PowerPoint
   * shrank an overfull text to fit (`normAutofit`), it shows smaller. And a box is the frame a shape
   * has before it is turned, for a shape its layout turns as for one its slide turns.
   */
  inherits?: { box?: true; fontSize?: true };
}

/** How a template is read. */
export interface InspectOptions {
  /**
   * `false` reads every shape by what its own slide states alone, as before 0.11.0: a placeholder
   * that takes its place from its layout has a box with no size at the corner, and no font size.
   * The kit of the slides the software lays out reads a template so, and finds such places itself.
   */
  inherited?: boolean;
}

export interface SlideInfo {
  /** 1-based position in the presentation. */
  number: number;
  part: string;
  layout: string;
  shapes: ShapeInfo[];
}

export interface TemplateInfo {
  /** Slide size in EMU. */
  slideWidth: number;
  slideHeight: number;
  /** Size in points of text that sets no size of its own. */
  defaultFontSize: number;
  slides: SlideInfo[];
}

interface Transform {
  sx: number;
  sy: number;
  tx: number;
  ty: number;
}

const IDENTITY: Transform = { sx: 1, sy: 1, tx: 0, ty: 0 };

/** What a shape that inherits was read as from its own slide alone: its box and its font sizes. */
const stated = new WeakMap<ShapeInfo, Pick<ShapeInfo, 'box' | 'fontSizes'>>();

/** The first part of the file that holds a picture's bytes, by shape: a logo pasted onto each slide may be a part of its own on each. */
const pictures = new WeakMap<ShapeInfo, string>();

/**
 * What tells whether two shapes show the same picture: the part that holds it, or, for a file
 * that keeps the same bytes in several parts, the first of them. A working part of the package:
 * it is not exported.
 */
export function pictureOf(shape: ShapeInfo): string {
  return pictures.get(shape) ?? shape.image?.part ?? '';
}

/** Tells the bytes of one picture from another's without reading all of them: their number, and their start and end. */
function fingerprint(bytes: Uint8Array): string {
  const hash = (from: number, to: number) => {
    let value = 0x811c9dc5;
    for (let index = Math.max(0, from); index < Math.min(bytes.length, to); index++) value = Math.imul(value ^ (bytes[index] as number), 0x01000193) >>> 0;
    return value.toString(16);
  };
  return `${bytes.length}|${hash(0, 4096)}|${hash(bytes.length - 4096, bytes.length)}`;
}

/**
 * A template as its slides alone state it (see {@link InspectOptions.inherited}), from one read
 * with what its placeholders inherit. For the software's own steps that were made for slides read
 * so: they find the place of such a placeholder themselves, or leave it where it is. A working
 * part of the package: it is not exported.
 */
export function asStated(info: TemplateInfo): TemplateInfo {
  if (!info.slides.some((slide) => slide.shapes.some((shape) => shape.inherits !== undefined))) return info;
  return {
    ...info,
    slides: info.slides.map((slide) => ({
      ...slide,
      shapes: slide.shapes.map((shape) => {
        if (shape.inherits === undefined) return shape;
        const { inherits, ...rest } = shape;
        const was = stated.get(shape);
        const fontSizes = was ? was.fontSizes : inherits.fontSize ? [] : shape.fontSizes;
        return { ...rest, box: was?.box ?? (inherits.box ? { x: 0, y: 0, w: 0, h: 0 } : shape.box), ...(fontSizes === undefined ? {} : { fontSizes }) };
      }),
    })),
  };
}

/**
 * Lists every shape on every slide: the raw material for writing a template manifest. A
 * placeholder with text is read where it stands and at the size it is set, also where its slide
 * leaves both to its layout (see {@link ShapeInfo.inherits}).
 */
export function inspectTemplate(pkg: PptxPackage, options: InspectOptions = {}): TemplateInfo {
  const pres = readPresentation(pkg);
  // What a layout and a master give a placeholder is read only for a template that has such a placeholder.
  let styles: TextStyles | undefined;
  const round = (value: number) => Math.round(value * 10000) / 10000;
  /** Shapes whose own slide states where they start: a place of their own, also where it states no size (from 0.11.1). */
  const started = new WeakSet<ShapeInfo>();
  const inherit = (slide: number, shape: ShapeInfo): void => {
    // A text placeholder, and from 0.11.1 a picture placeholder: the picture of a photo album stands where its layout puts it.
    const pictured = shape.kind === 'picture';
    if (options.inherited === false || (shape.kind !== 'text' && !pictured) || shape.placeholder === undefined) return;
    // PowerPoint takes a place whole: a slide that states where the shape starts and no size draws it
    // there with no width, and reads nothing of the layout's place.
    const placed = shape.box.w > 0 || shape.box.h > 0 || started.has(shape);
    const sized = pictured || (shape.fontSizes?.length ?? 0) > 0;
    if (placed && sized) return;
    styles ??= new TextStyles(pkg);
    const was: Pick<ShapeInfo, 'box' | 'fontSizes'> = { box: shape.box, fontSizes: shape.fontSizes };
    const inherits: NonNullable<ShapeInfo['inherits']> = {};
    if (!placed) {
      const from = styles.inheritedBox(slide, shape.id);
      if (from && from.cx > 0 && from.cy > 0) {
        shape.box = { x: round(from.x / pres.slideWidth), y: round(from.y / pres.slideHeight), w: round(from.cx / pres.slideWidth), h: round(from.cy / pres.slideHeight) };
        inherits.box = true;
      }
    }
    if (!sized) {
      // Every size its paragraphs are set at, largest first, as the sizes a slide states are listed: a
      // list that opens at its second level is set at the size of its first level all the same.
      const sizes = new Set((styles.frame(slide, shape.id)?.paragraphs ?? []).map((paragraph) => Math.round(paragraph.run.size * 2) / 2).filter((size) => size > 0));
      if (sizes.size > 0) {
        shape.fontSizes = [...sizes].sort((a, b) => b - a);
        inherits.fontSize = true;
      }
    }
    if (inherits.box || inherits.fontSize) {
      shape.inherits = inherits;
      stated.set(shape, was);
    }
  };
  const firstWith = new Map<string, string>();
  const slides = pres.slides.map((ref, index): SlideInfo => {
    const rels = readRels(pkg, ref.part);
    const targets = new Map(rels.map((rel) => [rel.id, resolveTarget(ref.part, rel.target)]));
    const layoutRel = rels.find((rel) => isRelType(rel, 'slideLayout'));
    const root = rootElement(parseXml(pkg.readText(ref.part)));
    const tree = path(root, [NS.p, 'cSld'], [NS.p, 'spTree']);

    const shapes: ShapeInfo[] = [];
    if (tree) walk(tree, IDENTITY, undefined);

    function walk(container: Element, transform: Transform, groupId: string | undefined): void {
      for (const el of childElements(container, NS.p)) {
        const local = el.localName;
        if (local !== 'sp' && local !== 'pic' && local !== 'grpSp' && local !== 'cxnSp' && local !== 'graphicFrame') {
          continue;
        }
        const props = descendants(el, NS.p, 'cNvPr')[0];
        const id = props?.getAttribute('id') ?? '';
        const xfrm =
          local === 'grpSp'
            ? path(el, [NS.p, 'grpSpPr'], [NS.a, 'xfrm'])
            : local === 'graphicFrame'
              ? childElement(el, NS.p, 'xfrm')
              : path(el, [NS.p, 'spPr'], [NS.a, 'xfrm']);
        const info: ShapeInfo = {
          id,
          name: props?.getAttribute('name') ?? '',
          kind: 'other',
          box: toBox(xfrm, transform, pres.slideWidth, pres.slideHeight),
        };
        if (groupId !== undefined) info.groupId = groupId;
        if (xfrm && childElement(xfrm, NS.a, 'off')) started.add(info);

        const placeholder = descendants(el, NS.p, 'ph')[0];
        if (placeholder && local !== 'grpSp') info.placeholder = placeholder.getAttribute('type') ?? 'body';

        if (local === 'grpSp') {
          info.kind = 'group';
          shapes.push(info);
          walk(el, compose(transform, xfrm), id);
          continue;
        }

        if (local === 'pic') {
          info.kind = 'picture';
          const blipFill = childElement(el, NS.p, 'blipFill');
          const blip = blipFill && childElement(blipFill, NS.a, 'blip');
          const part = targets.get(blip?.getAttributeNS(NS.r, 'embed') ?? '');
          const spPr = childElement(el, NS.p, 'spPr');
          const preset = spPr && childElement(spPr, NS.a, 'prstGeom');
          if (part) {
            info.image = {
              part,
              cropped: !!(blipFill && hasCrop(childElement(blipFill, NS.a, 'srcRect'))),
              geometry: preset?.getAttribute('prst') ?? 'custom',
            };
            if (pkg.has(part)) {
              const print = fingerprint(pkg.read(part));
              if (!firstWith.has(print)) firstWith.set(print, part);
              pictures.set(info, firstWith.get(print) as string);
              try {
                const size = readImageInfo(pkg.read(part));
                info.image.width = size.width;
                info.image.height = size.height;
              } catch {
                // Unknown image format: leave the size out.
              }
            }
          }
        } else if (local === 'cxnSp') {
          info.kind = 'line';
        } else if (local === 'graphicFrame') {
          const table = descendants(el, NS.a, 'tbl')[0];
          info.kind = table ? 'table' : 'other';
          if (table) {
            info.table = { columns: descendants(table, NS.a, 'gridCol').length, rows: descendants(table, NS.a, 'tr').length };
            const sizes = new Set(descendants(table, NS.a, 'rPr').map((run) => Number(run.getAttribute('sz') ?? 0) / 100).filter((size) => size > 0));
            if (sizes.size > 0) info.fontSizes = [...sizes].sort((a, b) => b - a);
          }
        } else {
          info.kind = 'shape';
        }

        if (local === 'sp') {
          const body = childElement(el, NS.p, 'txBody');
          const paragraphs = body
            ? childElements(body, NS.a, 'p').map((p) =>
                descendants(p, NS.a, 't')
                  .map((t) => t.textContent ?? '')
                  .join(''),
              )
            : [];
          if (paragraphs.some((text) => text.trim() !== '')) {
            info.kind = 'text';
            info.paragraphs = paragraphs;
            const sizes = new Set<number>();
            for (const run of descendants(el, NS.a, 'rPr')) {
              const size = run.getAttribute('sz');
              if (size) sizes.add(Number(size) / 100);
            }
            info.fontSizes = [...sizes].sort((a, b) => b - a);
          }
        }
        shapes.push(info);
      }
    }

    for (const shape of shapes) inherit(index + 1, shape);
    return {
      number: index + 1,
      part: ref.part,
      layout: layoutRel ? resolveTarget(ref.part, layoutRel.target) : '',
      shapes,
    };
  });

  // 18 pt is what PowerPoint uses when a presentation states no default.
  return { slideWidth: pres.slideWidth, slideHeight: pres.slideHeight, defaultFontSize: pres.defaultFontSize ?? 18, slides };
}

function hasCrop(srcRect: Element | undefined): boolean {
  if (!srcRect) return false;
  return ['l', 't', 'r', 'b'].some((side) => Number(srcRect.getAttribute(side) ?? 0) !== 0);
}

function point(el: Element | undefined, xName: string, yName: string): { x: number; y: number } {
  return { x: Number(el?.getAttribute(xName) ?? 0), y: Number(el?.getAttribute(yName) ?? 0) };
}

/** Maps a group's child coordinate space into its parent's space. */
function compose(parent: Transform, groupXfrm: Element | undefined): Transform {
  if (!groupXfrm) return parent;
  const off = point(childElement(groupXfrm, NS.a, 'off'), 'x', 'y');
  const ext = point(childElement(groupXfrm, NS.a, 'ext'), 'cx', 'cy');
  const chOff = point(childElement(groupXfrm, NS.a, 'chOff'), 'x', 'y');
  const chExt = point(childElement(groupXfrm, NS.a, 'chExt'), 'cx', 'cy');
  const sx = chExt.x ? ext.x / chExt.x : 1;
  const sy = chExt.y ? ext.y / chExt.y : 1;
  return {
    sx: parent.sx * sx,
    sy: parent.sy * sy,
    tx: parent.tx + parent.sx * (off.x - chOff.x * sx),
    ty: parent.ty + parent.sy * (off.y - chOff.y * sy),
  };
}

function toBox(xfrm: Element | undefined, transform: Transform, slideWidth: number, slideHeight: number): Box {
  const off = point(xfrm && childElement(xfrm, NS.a, 'off'), 'x', 'y');
  const ext = point(xfrm && childElement(xfrm, NS.a, 'ext'), 'cx', 'cy');
  const round = (value: number) => Math.round(value * 10000) / 10000;
  return {
    x: round((transform.tx + transform.sx * off.x) / slideWidth),
    y: round((transform.ty + transform.sy * off.y) / slideHeight),
    w: round((transform.sx * ext.x) / slideWidth),
    h: round((transform.sy * ext.y) / slideHeight),
  };
}
