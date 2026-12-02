// What code can work out about a template's shapes without a model: which belong to the frame,
// how much text a box holds, what a shape could be used for. Shared by the drafter, the manual
// changes and the studio view, so a slot made by hand gets the same limits as a drafted one.
import { pictureOf } from './inspect.ts';
import type { Box, ShapeInfo, SlideInfo, TemplateInfo } from './inspect.ts';
import type { SlotDef } from './manifest.ts';

/** What a shape is for. `fixed` means it is part of the design and not a slot. */
export const ROLES = ['title', 'subtitle', 'text', 'list', 'number', 'caption', 'photo', 'icon', 'graphic', 'chart', 'table', 'decoration', 'fixed'] as const;
export type Role = (typeof ROLES)[number];
const TEXT_ROLES = new Set<Role>(['title', 'subtitle', 'text', 'list', 'number', 'caption']);

export const pct = (value: number) => Math.round(value * 100);
export const normalize = (text: string) => text.replace(/\s+/g, ' ').trim();
export const shapeText = (shape: ShapeInfo) => normalize((shape.paragraphs ?? []).join(' '));
/** A short figure: digits with their signs and units, and no words. */
export const FIGURE = /^[\s\d.,:%+\-−–/$€₪£xXKMBkmb°]+$/;

/** A name the manifest can use as a slot name: letters and digits, starting with a lowercase letter. */
export function slotName(raw: string, fallback: string): string {
  const words = raw.replace(/[^A-Za-z0-9]+/g, ' ').trim().split(' ').filter(Boolean);
  const name = words.map((word, index) => (index === 0 ? word.charAt(0).toLowerCase() : word.charAt(0).toUpperCase()) + word.slice(1)).join('');
  return /^[a-z]/.test(name) ? name : fallback;
}

/** How much text a box holds, estimated from its size and font, and never less than its sample holds. */
export function textLimits(shape: ShapeInfo, info: TemplateInfo, role: Role): { size: number; maxChars: number; maxParagraphs?: number } {
  const size = shape.fontSizes?.[0] ?? 14;
  const paragraphs = (shape.paragraphs ?? []).filter((paragraph) => paragraph.trim() !== '');
  const sample = paragraphs.reduce((sum, paragraph) => sum + paragraph.length, 0);
  const perLine = Math.max(1, Math.floor((shape.box.w * info.slideWidth) / 12700 / (size * 0.5)));
  // A text box often shrinks to its sample, so the lines the sample takes count as well as the box height.
  const sampleLines = paragraphs.reduce((sum, paragraph) => sum + Math.max(1, Math.ceil(paragraph.length / perLine)), 0);
  const boxLines = Math.max(1, Math.round((shape.box.h * info.slideHeight) / 12700 / (size * 1.25)));
  const estimate = Math.floor(perLine * Math.max(sampleLines, boxLines) * 0.8);
  const limits: { size: number; maxChars: number; maxParagraphs?: number } = {
    size,
    // A big figure fits what the sample shows and little more; other text can use the room there is.
    maxChars: Math.max(1, role === 'number' ? Math.max(sample, 2) : Math.max(sample, estimate)),
  };
  if (role === 'list') limits.maxParagraphs = Math.max(2, paragraphs.length);
  return limits;
}

/**
 * How many characters an area of the slide holds at a font size, when the text is in several
 * paragraphs with a gap between them. Each paragraph after the first ends half a line short on average.
 */
export function boxCapacity(box: Box, info: TemplateInfo, size: number, paragraphs = 1, gap = 0): number {
  const extra = Math.max(0, paragraphs - 1);
  const perLine = Math.max(1, Math.floor((box.w * info.slideWidth) / 12700 / (size * 0.5)));
  const height = (box.h * info.slideHeight) / 12700 - extra * gap;
  const lines = Math.max(1, Math.round(height / (size * 1.25)) - extra * 0.5);
  return Math.max(1, Math.floor(perLine * lines * 0.8));
}

/**
 * What a table holds: its columns and rows as drawn, and the characters that fit in a cell
 * before the rows grow so tall that the table leaves the slide. The room is measured from the
 * table's top down to the slide's bottom margin, or to the next shape under the table.
 * `fontSize` and `columns` give the limits for a table set differently from the sample.
 */
export function tableLimits(
  shape: ShapeInfo,
  info: TemplateInfo,
  options: { slide?: SlideInfo; fontSize?: number; columns?: number; rows?: number } = {},
): { maxColumns: number; maxRows: number; maxCellChars: number } {
  const columns = options.columns ?? shape.table?.columns ?? 4;
  const bodyRows = options.rows ?? Math.max(1, (shape.table?.rows ?? 4) - 1);
  const size = options.fontSize ?? shape.fontSizes?.[0] ?? info.defaultFontSize;
  const margins = 14.4; // a cell's two opposite margins, in points
  const points = (fraction: number, of: number) => (fraction * of) / 12700;

  let bottom = 0.93;
  for (const other of options.slide?.shapes ?? []) {
    if (other.id === shape.id || other.kind === 'group' || isFramePlaceholder(other)) continue;
    const beside = other.box.x < shape.box.x + shape.box.w && other.box.x + other.box.w > shape.box.x;
    if (beside && other.box.y > shape.box.y + 0.05) bottom = Math.min(bottom, other.box.y - 0.02);
  }
  const width = points(shape.box.w, info.slideWidth) / columns - margins;
  const height = points(Math.max(bottom - shape.box.y, 0), info.slideHeight) / (bodyRows + 1) - margins;
  const perLine = Math.max(1, Math.floor(width / (size * 0.5)));
  const lines = Math.max(1, Math.floor(height / (size * 1.2) + 0.05));
  return { maxColumns: columns, maxRows: bodyRows, maxCellChars: Math.max(4, Math.floor(perLine * lines * 0.9)) };
}

/** The roles a shape can take, by what kind of shape it is. `fixed` is always possible and not listed. */
export function rolesFor(shape: ShapeInfo): Role[] {
  if (shape.kind === 'text') return ['title', 'subtitle', 'text', 'list', 'number', 'caption', 'decoration'];
  if (shape.kind === 'picture') return ['photo', 'icon', 'graphic', 'chart', 'decoration'];
  if (shape.kind === 'table') return ['table'];
  // A drawn ornament, a line or a group can only be taken away.
  return ['decoration'];
}

/**
 * Whether a shape's text is body text (12 pt and under) at a size no run of it states: the size
 * comes from its slide layout. A deck's text size is a factor on the sizes runs state, so it does
 * not reach such a text, and a slot made from it says so (`scales: false`).
 */
export function inheritsSmallSize(shape: ShapeInfo): boolean {
  const size = shape.fontSizes?.[0];
  return shape.inherits?.fontSize === true && size !== undefined && size <= 12;
}

/**
 * The slot a shape becomes in a given role, with limits measured from the shape. `undefined`
 * when the shape cannot take the role (a picture cannot be a title).
 */
export function slotFromShape(shape: ShapeInfo, info: TemplateInfo, role: Role, name: string, optional = false, slide?: SlideInfo): SlotDef | undefined {
  if (!rolesFor(shape).includes(role)) return undefined;
  let slot: SlotDef;
  if (shape.kind !== 'text' && shape.kind !== 'picture' && shape.kind !== 'table') {
    // Nothing fills such a shape; the slot exists so that the shape is removed.
    return { name, kind: 'text', shapeId: shape.id, empty: 'drop' };
  }
  if (shape.kind === 'text') {
    slot = { name, kind: 'text', shapeId: shape.id, ...textLimits(shape, info, role) };
    // Small text that takes its size from its slide layout states none for a deck's text size to
    // enlarge: the renderer leaves it as it is, so its budget is not cut for larger text either.
    if (role !== 'decoration' && inheritsSmallSize(shape)) slot.scales = false;
  } else if (shape.kind === 'table') {
    return { name, kind: 'table', shapeId: shape.id, ...tableLimits(shape, info, slide ? { slide } : {}) };
  } else if (role === 'chart') {
    // A chart replaces the sample picture and may not sit in a group, which a native chart cannot.
    if (shape.groupId !== undefined) return undefined;
    return { name, kind: 'chart', shapeId: shape.id, maxCategories: 8, maxSeries: 3 };
  } else {
    slot = { name, kind: 'image', imageKind: role === 'photo' || role === 'icon' ? role : 'graphic', shapeId: shape.id };
  }
  if (role === 'decoration') slot.empty = 'drop';
  else if (optional) slot.empty = 'remove';
  return slot;
}

/** The longest side a pictogram has, in inches. A photograph in a layout is drawn larger than this. */
const PICTOGRAM_SIDE = 1.1;

/**
 * Whether a picture is a pictogram by what can be measured: no side longer than 1.1 inch, not a
 * JPEG (the format of photographs), and not cropped into a frame as a portrait is. A layout that
 * asks for a photograph in a place this small gets an icon instead.
 */
export function isPictogram(shape: ShapeInfo, info: TemplateInfo): boolean {
  if (shape.kind !== 'picture' || !shape.image) return false;
  const inches = (fraction: number, of: number) => (fraction * of) / 914400;
  if (inches(shape.box.w, info.slideWidth) > PICTOGRAM_SIDE || inches(shape.box.h, info.slideHeight) > PICTOGRAM_SIDE) return false;
  if (/\.jpe?g$/i.test(shape.image.part) || shape.image.cropped) return false;
  return shape.image.geometry === 'rect' || shape.image.geometry === 'custom';
}

/** Whether a shape of a role's kind carries text. */
export function isTextRole(role: Role): boolean {
  return TEXT_ROLES.has(role);
}

/**
 * A page number, date, footer or header placeholder: part of every slide, never content. A title
 * or body placeholder is content like any other text box.
 */
export function isFramePlaceholder(shape: ShapeInfo): boolean {
  return shape.placeholder === 'sldNum' || shape.placeholder === 'dt' || shape.placeholder === 'ftr' || shape.placeholder === 'hdr';
}

/**
 * Whether a box lies in the slide's frame: the band of the header or the footer, or a side margin.
 * A deck's own texts, such as the name of a department or a footer, sit there; a text below the
 * title is content, even when the template shows the same sample on every slide.
 */
export function inFrameBand(box: { x: number; y: number; w: number; h: number }): boolean {
  const middleY = box.y + box.h / 2;
  const middleX = box.x + box.w / 2;
  return middleY < 0.15 || middleY > 0.85 || middleX < 0.06 || middleX > 0.94;
}

export interface FrameFacts {
  /** On how many slides something must sit in the same place to count as part of the frame. `Infinity` for a deck of one or two slides, which has none. */
  often: number;
  /**
   * The deck has three to five slides: too few to take whatever repeats for its frame, so only
   * what repeats in the margins is (see {@link frameFacts}). From 0.11.0; before, such a deck had
   * no frame but its page numbers and footers.
   */
  short: boolean;
  /** A logo, rule, page number or other element that repeats across slides. */
  isFrame(shape: ShapeInfo): boolean;
  /** Texts that appear on many slides, wherever they sit: a deck's own text, or a sample the template repeats. In a short deck, only those that repeat in the margins. */
  repeatedTexts: string[];
  /**
   * The repeated texts that sit in the frame (see {@link inFrameBand}) on most of the slides that
   * show them: one value for the whole deck. A sample repeated under every title, such as
   * "Subtitle", is not one of them: each slide has its own.
   */
  fieldTexts: string[];
  /** Every distinct sample text, in slide order. */
  texts: string[];
  /**
   * Whether a text shape of a slide shows one of the deck's own texts: the question to ask of a
   * shape, where {@link fieldTexts} only lists the words. In a deck of six slides or more every
   * shape that shows such words does, as before. In a short deck only its small print does (see
   * {@link frameFacts}): the same words in a title, as on a cover that names the company its foot
   * line names, are that slide's own. `slide` is the slide's number.
   */
  isField(slide: number, shape: ShapeInfo): boolean;
  /** The same question for {@link repeatedTexts}: whether a text shape of a slide shows a text that repeats. */
  repeats(slide: number, shape: ShapeInfo): boolean;
}

const isTitlePlaceholder = (shape: ShapeInfo) => shape.placeholder === 'title' || shape.placeholder === 'ctrTitle';
/** How far apart two shapes of a short deck may stand and be in the same place: half a hundredth of the slide, each way. */
const HAIR = 0.005;

/**
 * The title among the texts of a slide, as `styleManifest` reads one: a title placeholder, or
 * else the largest text in the upper half of the slide that is no figure; of several alike, the
 * one that stands highest.
 */
function titleAmong(shown: ShapeInfo[], sizeOf: (shape: ShapeInfo) => number): ShapeInfo | undefined {
  const upper = shown.filter((shape) => {
    const text = shapeText(shape);
    return shape.groupId === undefined && shape.box.y + shape.box.h / 2 < 0.5 && text !== '' && text.length <= 120 && !FIGURE.test(text);
  });
  return shown.find(isTitlePlaceholder) ?? upper.sort((a, b) => sizeOf(b) - sizeOf(a) || a.box.y - b.box.y)[0];
}

/**
 * Whatever sits in the same place on many slides is part of the frame, not content: in a deck of
 * six slides or more, on three of them and on three in ten.
 *
 * A deck of three to five slides gives less evidence, and is held to more (from 0.11.0): a shape
 * or a picture is part of the frame where it sits in the same place **in the margins** (the band
 * of the header or the footer, or a side margin) on every slide but two, and on two at least: the
 * logo in the corner of every content slide, whatever the cover shows. The same place is the same
 * to a hair there (from 0.11.1): within half a hundredth of the slide each way, and of a picture,
 * the same bytes whichever part of the file holds them. One slide of five decides, so a logo that
 * a person put a pixel off on one slide, or pasted onto each slide anew, is one logo.
 *
 * A text is one of such a deck's own where it is the small print of that many slides: it stands in
 * the margins, wherever in them, set smaller than its slide's title (than its slide's largest
 * text, on a slide with no title), and is no title itself. A footer or a label over a title, never
 * a title, though every title show the same sample and though a slide set a figure larger than its
 * title. This is asked of each shape ({@link FrameFacts.isField}), not of the words: a cover whose
 * title reads what the foot line of the other slides reads keeps its title. A copy of the small
 * print that stands where the others stand is one of them, also on a slide that shows nothing
 * else. What repeats in the middle of such a deck is content, as before. A deck of one or two
 * slides has no frame but its page numbers and footers.
 */
export function frameFacts(info: TemplateInfo): FrameFacts {
  const total = info.slides.length;
  const short = total >= 3 && total < 6;
  const often = total >= 6 ? Math.max(3, Math.ceil(total * 0.3)) : short ? Math.max(2, total - 2) : Infinity;
  const placeOf = (shape: ShapeInfo) => `${shape.kind}|${pct(shape.box.x)}|${pct(shape.box.y)}|${pct(shape.box.w)}|${pct(shape.box.h)}|${shape.image?.part ?? ''}`;
  const sizeOf = (shape: ShapeInfo) => shape.fontSizes?.[0] ?? info.defaultFontSize;
  /** In a short deck: a shape that has a place, in the margins. A placeholder that is empty has none, and is nothing a slide shows. */
  const inMargin = (shape: ShapeInfo) => (shape.box.w > 0 || shape.box.h > 0) && inFrameBand(shape.box);
  const at = (slide: number, shape: ShapeInfo) => `${slide}|${shape.id}`;
  const spotOf = (shape: ShapeInfo) => `${pct(shape.box.x)}|${pct(shape.box.y)}|${pct(shape.box.w)}|${pct(shape.box.h)}`;
  const places = new Map<string, number>();
  /** In a short deck: what stands in the margins and is no text, with its slide. */
  const margins: Array<{ slide: number; shape: ShapeInfo }> = [];
  const texts = new Map<string, number>();
  const framed = new Map<string, number>();
  /** In a short deck: the shapes that are small print on their slide, and where each text is small print. */
  const print = new Set<string>();
  const spots = new Map<string, Set<string>>();
  for (const slide of info.slides) {
    for (const key of new Set(slide.shapes.filter((shape) => shape.kind !== 'text' && (!short || inMargin(shape))).map(placeOf))) places.set(key, (places.get(key) ?? 0) + 1);
    if (short) for (const shape of slide.shapes) if (shape.kind !== 'text' && inMargin(shape)) margins.push({ slide: slide.number, shape });
    const shown = slide.shapes.filter((shape) => shape.kind === 'text' && !isFramePlaceholder(shape));
    for (const text of new Set(shown.map(shapeText))) {
      if (text) texts.set(text, (texts.get(text) ?? 0) + 1);
    }
    // In a short deck, small print: in the margins, smaller than the slide's title, or than its largest text where it has no title.
    const title = short ? titleAmong(shown, sizeOf) : undefined;
    const above = title ? sizeOf(title) : shown.reduce((most, shape) => Math.max(most, sizeOf(shape)), 0);
    const small = (shape: ShapeInfo) => inMargin(shape) && shape !== title && !isTitlePlaceholder(shape) && sizeOf(shape) < above;
    for (const shape of short ? shown.filter(small) : []) {
      const text = shapeText(shape);
      if (!text) continue;
      print.add(at(slide.number, shape));
      if (!spots.has(text)) spots.set(text, new Set());
      (spots.get(text) as Set<string>).add(spotOf(shape));
    }
    for (const text of new Set(shown.filter((shape) => (short ? small(shape) : inFrameBand(shape.box))).map(shapeText))) {
      if (text) framed.set(text, (framed.get(text) ?? 0) + 1);
    }
  }
  const repeatedTexts = [...(short ? framed : texts)].filter(([, count]) => count >= often).map(([text]) => text);
  // What a short deck counts is small print already: each such text is one value for the deck.
  const fieldTexts = short ? repeatedTexts : repeatedTexts.filter((text) => (framed.get(text) ?? 0) * 2 > (texts.get(text) ?? 0));
  // In a short deck, the shapes that show a repeated text as small print, or that stand where a copy of it does.
  const own = new Set<string>();
  if (short) {
    for (const slide of info.slides) {
      for (const shape of slide.shapes) {
        if (shape.kind !== 'text' || isFramePlaceholder(shape) || isTitlePlaceholder(shape) || !inMargin(shape)) continue;
        const text = shapeText(shape);
        if (repeatedTexts.includes(text) && (print.has(at(slide.number, shape)) || spots.get(text)?.has(spotOf(shape)))) own.add(at(slide.number, shape));
      }
    }
  }
  const shows = (list: string[], slide: number, shape: ShapeInfo) => shape.kind === 'text' && (short ? own.has(at(slide, shape)) : list.includes(shapeText(shape)));
  // In a short deck "the same place" is the same to a hair (from 0.11.1): a logo put on each slide
  // by hand may stand a pixel off on one of them, and a file may keep its picture as a part of its
  // own on every slide. With five slides that one slide decides whether the deck has a frame. What
  // stood in the same whole percents, as before, is in the same place as well.
  const near = (a: ShapeInfo, b: ShapeInfo) =>
    a.kind === b.kind && pictureOf(a) === pictureOf(b) && (spotOf(a) === spotOf(b) || (['x', 'y', 'w', 'h'] as const).every((side) => Math.abs(a.box[side] - b.box[side]) <= HAIR));
  const slidesWith = (shape: ShapeInfo) => new Set(margins.filter((entry) => near(entry.shape, shape)).map((entry) => entry.slide)).size;
  const repeated = (shape: ShapeInfo) => (short ? slidesWith(shape) : (places.get(placeOf(shape)) ?? 0)) >= often;
  return {
    often,
    short,
    isFrame: (shape) => isFramePlaceholder(shape) || (shape.kind !== 'text' && repeated(shape)),
    repeatedTexts,
    fieldTexts,
    texts: [...texts.keys()],
    isField: (slide, shape) => shows(fieldTexts, slide, shape),
    repeats: (slide, shape) => shows(repeatedTexts, slide, shape),
  };
}

/** One line of measured facts about a shape, as the model reads it. */
export function describeShape(shape: ShapeInfo, info: TemplateInfo): string {
  const where = `at x${pct(shape.box.x)} y${pct(shape.box.y)}, ${pct(shape.box.w)} wide ${pct(shape.box.h)} high${shape.groupId ? `, in group #${shape.groupId}` : ''}`;
  if (shape.kind === 'text') {
    const text = shapeText(shape);
    const count = shape.paragraphs?.length ?? 1;
    return `#${shape.id} text ${where} | ${shape.fontSizes?.[0] ?? 14} pt | ${count} paragraph${count === 1 ? '' : 's'}, ${text.length} characters: ${JSON.stringify(text.slice(0, 60))}`;
  }
  if (shape.kind === 'table') return `#${shape.id} table ${where} | ${shape.table?.columns ?? '?'} columns, ${shape.table?.rows ?? '?'} rows`;
  if (shape.kind !== 'picture') return `#${shape.id} ${shape.kind} ${where}`;
  const image = shape.image;
  const uses = info.slides.filter((other) => other.shapes.some((candidate) => candidate.image?.part === image?.part)).length;
  return `#${shape.id} picture ${where} | ${image?.width ?? '?'}x${image?.height ?? '?'} px ${image?.part.split('.').pop() ?? ''}${image?.cropped ? ', cropped to its frame' : ''}${image?.geometry && image.geometry !== 'rect' && image.geometry !== 'custom' ? `, ${image.geometry} frame` : ''}${uses > 1 ? `, same picture on ${uses} slides` : ''}`;
}

/** The smallest box around several shapes, as slide fractions. */
export function unionBox(boxes: Box[]): Box {
  const x = Math.min(...boxes.map((box) => box.x));
  const y = Math.min(...boxes.map((box) => box.y));
  return { x, y, w: Math.max(...boxes.map((box) => box.x + box.w)) - x, h: Math.max(...boxes.map((box) => box.y + box.h)) - y };
}

/** What {@link rowRoom} finds about a row on its slide. All lengths are fractions of the slide width. */
export interface RowRoom {
  /** The row as drawn. */
  area: Box;
  /** The width of the widest item. */
  itemWidth: number;
  /** From the first item to the second: the step the renderer sets further items out by. */
  pitch: number;
  /** The space the template draws between neighbouring items, on average. Never below zero. */
  gap: number;
  /** How far the row may spread. */
  left: number;
  right: number;
  /**
   * A shape that stays where it is lies among the items: an arrow between two of them, a line
   * through them, a highlight behind some of them. More items would be drawn across it, so the
   * row holds what it draws.
   */
  pinned: boolean;
}

/**
 * How far a row of items may spread on its slide: from the row as drawn outwards, until the
 * slide's margin, another shape that sits beside the row, or the edge of a shape the row is drawn
 * on. `removed` names shapes the pattern takes off every slide (slots with `empty: 'drop'`), which
 * limit nothing.
 */
export function rowRoom(slide: SlideInfo, itemShapes: string[][], removed: ReadonlySet<string> = new Set()): RowRoom {
  const byId = new Map(slide.shapes.map((shape) => [shape.id, shape]));
  const inRow = new Set<string>();
  const mark = (id: string) => {
    inRow.add(id);
    for (const shape of slide.shapes) if (shape.groupId === id) mark(shape.id);
  };
  for (const id of itemShapes.flat()) {
    mark(id);
    // A group that holds the whole row is not beside it.
    for (let parent = byId.get(id)?.groupId; parent; parent = byId.get(parent)?.groupId) inRow.add(parent);
  }
  const boxes = itemShapes.map((ids) => unionBox(ids.flatMap((id) => (byId.get(id) ? [(byId.get(id) as ShapeInfo).box] : []))));
  const area = unionBox(boxes);
  const itemWidth = Math.max(...boxes.map((box) => box.w));

  // The margin the slide's own content keeps from its sides.
  const content = slide.shapes.filter((shape) => !isFramePlaceholder(shape) && shape.kind !== 'group' && shape.box.w < 0.9 && shape.box.x >= 0 && shape.box.x + shape.box.w <= 1);
  const margin = Math.max(0.03, Math.min(0.08, ...content.map((shape) => Math.min(shape.box.x, 1 - shape.box.x - shape.box.w)).filter((edge) => edge > 0.005)));
  const gap = 0.02;
  const edge = 0.005;
  let left = Math.min(area.x, margin);
  let right = Math.max(area.x + area.w, 1 - margin);
  let pinned = false;
  const areaEnd = area.x + area.w;
  // A group the pattern takes off every slide goes with everything in it.
  const gone = (id: string | undefined): boolean => {
    for (let at = id; at; at = byId.get(at)?.groupId) if (removed.has(at)) return true;
    return false;
  };
  for (const shape of slide.shapes) {
    // A shape the pattern takes off every slide is not there to be drawn across or to stop the row.
    if (inRow.has(shape.id) || gone(shape.id) || isFramePlaceholder(shape) || shape.kind === 'group') continue;
    const end = shape.box.x + shape.box.w;
    // The height the shape shares with the row. A line has no height: it counts when it lies
    // inside the row's height, not when it runs along the row's top or bottom edge.
    const shared = Math.min(shape.box.y + shape.box.h, area.y + area.h) - Math.max(shape.box.y, area.y);
    if (shape.box.h > 0 ? shared <= 0 : !(shape.box.y > area.y + edge && shape.box.y < area.y + area.h - edge)) continue;
    if (end <= area.x + edge) {
      if (shape.box.w < 0.9) left = Math.max(left, Math.min(area.x, end + gap));
      continue;
    }
    if (shape.box.x >= areaEnd - edge) {
      if (shape.box.w < 0.9) right = Math.min(right, Math.max(areaEnd, shape.box.x - gap));
      continue;
    }
    // From here the shape shares width with the row. A background from edge to edge of the slide
    // limits nothing, and neither does a shape that only brushes the row's height, such as a
    // heading whose box dips into it.
    if (shape.box.x <= edge && end >= 1 - edge) continue;
    if (shape.box.h > 0 && shared < Math.min(shape.box.h, area.h) * 0.5) continue;
    const coversStart = shape.box.x <= area.x + edge;
    const coversEnd = end >= areaEnd - edge;
    const overlap = Math.min(end, areaEnd) - Math.max(shape.box.x, area.x);
    if (coversStart && coversEnd) {
      // The row is drawn on it, as on a tinted panel: the row stays a little inside its edges.
      left = Math.max(left, Math.min(area.x, shape.box.x + gap));
      right = Math.min(right, Math.max(areaEnd, end - gap));
    } else if (coversEnd && overlap < itemWidth * 0.5) {
      // A neighbour whose box reaches a little into the row's last item: as good as beside it.
      right = Math.min(right, areaEnd);
    } else if (coversStart && overlap < itemWidth * 0.5) {
      left = Math.max(left, area.x);
    } else {
      // It lies among the items and stays where it is.
      pinned = true;
      left = area.x;
      right = areaEnd;
    }
  }
  if (pinned) {
    left = area.x;
    right = areaEnd;
  }
  const ordered = boxes.slice().sort((one, other) => one.x - other.x);
  const gaps = ordered.slice(1).map((box, index) => box.x - ((ordered[index] as Box).x + (ordered[index] as Box).w));
  const between = gaps.length > 0 ? Math.max(0, gaps.reduce((sum, value) => sum + value, 0) / gaps.length) : 0;
  const pitch = boxes.length > 1 ? Math.abs((boxes[1] as Box).x - (boxes[0] as Box).x) : itemWidth;
  return { area, itemWidth, pitch, gap: between, left, right, pinned };
}
