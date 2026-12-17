// Slide pictures from the Pagus library (`@pagus-kit/core` and `@pagus-kit/renderer`). slotdeck
// does not depend on it: the developer installs it and passes the two modules in.
//
// Pagus 0.1.1 draws some things otherwise than PowerPoint. Where the difference can be undone
// from outside, the adapter does it, in two places: in its own copy of the file before Pagus
// reads it (`prepare`), and in the SVG Pagus writes (`polish`). Each change is explained where it
// is made; docs/preview.md lists what is still drawn otherwise.
import { zipSync } from 'fflate';
import type { Zippable } from 'fflate';
import { PptxPackage, isRelType, readRels, resolveTarget } from '../pptx/package.ts';
import { readPresentation } from '../pptx/presentation.ts';
import { NS, childElement, childElements, descendants, isElement, parseXml, path, rootElement, serializeXml } from '../pptx/xml.ts';
import type { Element } from '../pptx/xml.ts';
import { paragraphDirection } from '../render/text.ts';
import type { Direction } from '../template/manifest.ts';
import type { PreviewProvider, SlidePreview } from './provider.ts';

/** The part of `@pagus-kit/core` this adapter uses: `import * as core from '@pagus-kit/core'`. */
export interface PagusCore {
  parse(data: ArrayBuffer): Promise<{ slides: readonly unknown[]; slideSize: unknown }>;
}

/** The part of `@pagus-kit/renderer` this adapter uses: `import * as renderer from '@pagus-kit/renderer'`. */
export interface PagusRenderer {
  renderSlide(slide: never, slideSize: never, options?: never): { svg: string; width: number; height: number };
}

export interface PagusOptions {
  /** Scale of the drawing: 1 gives 96 pixels to the inch, so a 13.33 inch slide is 1280 wide. Defaults to 1. */
  scale?: number;
  /** A typeface to fall back on for each of the template's, for a viewer that lacks it: `{ Calibri: 'Carlito' }`. */
  fontSubstitutes?: Record<string, string>;
  /** `@font-face` or `@import` rules to embed, so the picture loads its own fonts. */
  fontCss?: string;
}

const encoder = new TextEncoder();

// --- the copy of the file that Pagus reads -----------------------------------------------------

/**
 * Shapes of a slide master and of a slide layout get ids from these ranges in the copy, so that
 * they can be told apart from the slide's own shapes once Pagus has put them all in one list.
 * An id is an unsigned 32-bit number in the file format. The ranges hold when every id of the file
 * is below `ID_LIMIT`, as in any file seen; a file with a larger one is drawn without the marking,
 * and so with the hidden shapes shown.
 */
const ID_LIMIT = 1_000_000_000;
const LAYOUT_IDS = 2_000_000_000;
const MASTER_IDS = 3_000_000_000;

/** Which inherited shapes a slide does not show: its master's, and its layout's. */
interface Hidden {
  master: boolean;
  layout: boolean;
}

interface Prepared {
  file: Uint8Array;
  /** By slide, in presentation order; empty when the inherited shapes were not marked. */
  hidden: Hidden[];
}

/** Whether a slide or a layout hides the shapes it inherits, read from its root element. */
function hides(xml: string): boolean {
  const root = /<(?:\w+:)?sld(?:Layout)?\b[^>]*>/.exec(xml)?.[0] ?? '';
  return /\sshowMasterSp="(0|false)"/.test(root);
}

/** The kinds of shape a slide, layout or master draws. */
const SHAPES = new Set(['sp', 'pic', 'grpSp', 'graphicFrame', 'cxnSp']);

/**
 * The file as Pagus is to read it. A file that needs none of the changes comes back as it is.
 *
 * - **Spaces at the ends of runs.** Pagus trims the text of each run, and a space a run starts or
 *   ends with is then lost: a heading set run in (`SlideSpec.headings`) is followed by an em space
 *   that opens the run after it, and without it the preview shows the heading glued to its text.
 *   A word joiner (U+2060), which draws nothing and no trimming takes, stands beside such a space.
 * - **Boxes that fit their text.** Pagus draws a box marked to grow with its text (`spAutoFit`)
 *   from its top, whatever its anchor says. PowerPoint draws such a box at the size the file
 *   stores until the text is edited, with the text at its anchor, so a title anchored to the
 *   bottom sits low. Marked not to fit (`noAutofit`), Pagus does the same. (Without any mark it
 *   would take the one the layout or master gives, often shrink to fit.)
 * - **Right-to-left tables.** Pagus lays a table out left to right even when the file says it reads
 *   right to left (`a:tblPr rtl="1"`), where PowerPoint puts its first column on the right. The
 *   copy holds the table mirrored: columns, cells, left and right borders and margins, the first
 *   and last column flags, and a mirrored copy of its table style (see `tables`).
 * - **Hidden background graphics.** A layout or a slide can hide the shapes it inherits
 *   (`showMasterSp="0"`): a cover that leaves out the logo and the rule the master puts on every
 *   other slide. Pagus draws them all the same. The inherited shapes get ids it can be told by.
 */
function prepare(pptx: Uint8Array): Prepared {
  const pkg = PptxPackage.load(pptx);
  const slides = readPresentation(pkg).slides.map((slide) => slide.part);
  let changed = false;
  const write = (part: string, before: string, after: string) => {
    if (after === before) return;
    pkg.write(part, after);
    changed = true;
  };

  const layoutOf = (slide: string) => {
    const rel = readRels(pkg, slide).find((candidate) => isRelType(candidate, 'slideLayout'));
    return rel ? resolveTarget(slide, rel.target) : undefined;
  };
  const masterOf = (layout: string) => {
    const rel = readRels(pkg, layout).find((candidate) => isRelType(candidate, 'slideMaster'));
    return rel ? resolveTarget(layout, rel.target) : undefined;
  };
  const layouts = new Set<string>();
  const masters = new Set<string>();
  const hidden = slides.map((slide): Hidden => {
    const layout = layoutOf(slide);
    const master = layout && pkg.has(layout) ? masterOf(layout) : undefined;
    if (layout && pkg.has(layout)) layouts.add(layout);
    if (master && pkg.has(master)) masters.add(master);
    const bySlide = pkg.has(slide) && hides(pkg.readText(slide));
    const byLayout = !!layout && pkg.has(layout) && hides(pkg.readText(layout));
    return { master: bySlide || byLayout, layout: bySlide };
  });

  const styles = new TableStyles(pkg, readPresentation(pkg).part);
  for (const slide of slides) {
    if (!pkg.has(slide)) continue;
    const xml = pkg.readText(slide);
    let next = keepSpaces(xml);
    if (/<a:tc\b/.test(next)) next = tables(next, styles);
    write(slide, xml, atStoredSize(next));
  }
  styles.save();
  changed ||= styles.changed;

  const parts = [...slides, ...layouts, ...masters].filter((part) => pkg.has(part));
  const marked = hidden.some((slide) => slide.master || slide.layout) && parts.every((part) => largestId(pkg.readText(part)) < ID_LIMIT);
  for (const [group, base] of [[layouts, LAYOUT_IDS], [masters, MASTER_IDS]] as const) {
    for (const part of group) {
      const xml = pkg.readText(part);
      write(part, xml, atStoredSize(marked ? markInherited(xml, base) : xml));
    }
  }
  return { file: changed ? stored(pkg) : pptx, hidden: marked ? hidden : [] };
}

function largestId(xml: string): number {
  let largest = 0;
  for (const [, id] of xml.matchAll(/<(?:\w+:)?cNvPr\b[^>]*\sid="(\d+)"/g)) largest = Math.max(largest, Number(id));
  return largest;
}

/** A zip of the package without compression: Pagus reads it at once, and storing is fast. */
function stored(pkg: PptxPackage): Uint8Array {
  const entries: Zippable = {};
  for (const part of pkg.paths()) entries[part] = [pkg.read(part), { level: 0 }];
  return zipSync(entries);
}

function keepSpaces(xml: string): string {
  return xml.replace(/<a:t>(\s+)/g, '<a:t>\u2060$1').replace(/(\s+)<\/a:t>/g, '$1\u2060</a:t>');
}

function atStoredSize(xml: string): string {
  return xml.replace(/<a:spAutoFit\s*\/>|<a:spAutoFit\s*>\s*<\/a:spAutoFit>/g, '<a:noAutofit/>');
}

/** The ids of the shapes a master or a layout draws itself (placeholders are not drawn) moved into `base`'s range. */
function markInherited(xml: string, base: number): string {
  const doc = parseXml(xml);
  const tree = path(rootElement(doc), [NS.p, 'cSld'], [NS.p, 'spTree']);
  if (!tree) return xml;
  let changed = false;
  for (const shape of childElements(tree, NS.p)) {
    if (!SHAPES.has(shape.localName ?? '')) continue;
    const properties = childElements(shape).find((child) => /^nv\w*Pr$/.test(child.localName ?? ''));
    const id = properties ? childElement(properties, NS.p, 'cNvPr') : undefined;
    const placeholder = properties ? path(properties, [NS.p, 'nvPr'], [NS.p, 'ph']) : undefined;
    const value = Number(id?.getAttribute('id'));
    if (!id || placeholder || !Number.isInteger(value) || value < 0 || value >= ID_LIMIT) continue;
    id.setAttribute('id', String(base + value));
    changed = true;
  }
  return changed ? serializeXml(doc) : xml;
}

/**
 * The tables of a slide as Pagus is to draw them. A table that reads right to left is laid out as
 * it is seen, its first column on the right. And each cell's anchor and margins, which the file
 * gives on the cell (`a:tcPr`) and Pagus reads only from the cell's text box (`a:bodyPr`), are
 * put on the text box as well: without them Pagus sets the text at the top of the cell with
 * default margins, where PowerPoint centres it when the cell says so.
 *
 * Pagus picks a table style's parts by a cell's place in its row: the first column's look for
 * the cell at the left, the banded columns counted from there. A mirrored table therefore has
 * its first and last column flags swapped, and gets a mirrored copy of its style: first and last
 * column, the corner cells and the left and right lines swapped, and the two column bands
 * swapped when there is an even number of banded columns (counted from the other side, an even
 * count changes which band a column falls in).
 */
function tables(xml: string, styles: TableStyles): string {
  const doc = parseXml(xml);
  let changed = false;
  for (const table of descendants(doc, NS.a, 'tbl')) {
    const properties = childElement(table, NS.a, 'tblPr');
    if (properties && /^(1|true)$/.test(properties.getAttribute('rtl') ?? '')) {
      const flag = (name: string) => /^(1|true)$/.test(properties.getAttribute(name) ?? '');
      const columns = childElements(childElement(table, NS.a, 'tblGrid') ?? table, NS.a, 'gridCol').length;
      const banded = columns - (flag('firstCol') ? 1 : 0) - (flag('lastCol') ? 1 : 0);
      const style = childElement(properties, NS.a, 'tableStyleId');
      const mirrored = style ? styles.mirrored(style.textContent?.trim() ?? '', flag('bandCol') && banded % 2 === 0) : undefined;
      if (style && mirrored) style.textContent = mirrored;
      mirrorTable(table, properties);
      changed = true;
    }
    for (const row of childElements(table, NS.a, 'tr')) for (const cell of childElements(row, NS.a, 'tc')) changed = cellBox(cell) || changed;
  }
  return changed ? serializeXml(doc) : xml;
}

function mirrorTable(table: Element, properties: Element): void {
  properties.removeAttribute('rtl');
  swapAttributes(properties, 'firstCol', 'lastCol');
  const grid = childElement(table, NS.a, 'tblGrid');
  const columns = grid ? childElements(grid, NS.a, 'gridCol') : [];
  if (grid) reorder(grid, columns, [...columns].reverse());
  for (const row of childElements(table, NS.a, 'tr')) {
    const cells = childElements(row, NS.a, 'tc');
    // A cell that spans columns comes first and the cells it covers follow it: they move as one.
    const groups: Element[][] = [];
    for (const cell of cells) {
      const covered = /^(1|true)$/.test(cell.getAttribute('hMerge') ?? '');
      const last = groups[groups.length - 1];
      if (covered && last) last.push(cell);
      else groups.push([cell]);
    }
    reorder(row, cells, groups.reverse().flat());
    for (const cell of cells) mirrorCell(cell);
  }
}

/** The text box of a cell given the cell's anchor and margins. Whether it changed. */
function cellBox(cell: Element): boolean {
  const properties = childElement(cell, NS.a, 'tcPr');
  const box = path(cell, [NS.a, 'txBody'], [NS.a, 'bodyPr']);
  if (!properties || !box) return false;
  let changed = false;
  for (const [from, to] of [['anchor', 'anchor'], ['marL', 'lIns'], ['marR', 'rIns'], ['marT', 'tIns'], ['marB', 'bIns']] as const) {
    const value = properties.getAttribute(from);
    if (value === null || box.getAttribute(to) === value) continue;
    box.setAttribute(to, value);
    changed = true;
  }
  return changed;
}

/** The table styles of a file, with mirrored copies added as tables ask for them. */
class TableStyles {
  private readonly pkg: PptxPackage;
  private readonly part: string | undefined;
  private doc: ReturnType<typeof parseXml> | undefined;
  private readonly copies = new Map<string, string | undefined>();
  changed = false;

  constructor(pkg: PptxPackage, presentation: string) {
    this.pkg = pkg;
    const rel = readRels(pkg, presentation).find((candidate) => isRelType(candidate, 'tableStyles'));
    const part = rel ? resolveTarget(presentation, rel.target) : 'ppt/tableStyles.xml';
    this.part = pkg.has(part) ? part : undefined;
  }

  /** The id of a mirrored copy of the style with this id, or nothing when the file does not define it. */
  mirrored(id: string, swapBands: boolean): string | undefined {
    const key = `${id}|${swapBands}`;
    if (this.copies.has(key)) return this.copies.get(key);
    let copyId: string | undefined;
    if (this.part) {
      this.doc ??= parseXml(this.pkg.readText(this.part));
      const list = rootElement(this.doc);
      const style = childElements(list, NS.a, 'tblStyle').find((candidate) => candidate.getAttribute('styleId') === id);
      if (style) {
        const copy = style.cloneNode(true) as Element;
        copyId = `${id}-rtl${swapBands ? '-bands' : ''}`;
        copy.setAttribute('styleId', copyId);
        swapChildren(copy, 'firstCol', 'lastCol');
        swapChildren(copy, 'nwCell', 'neCell');
        swapChildren(copy, 'swCell', 'seCell');
        if (swapBands) swapChildren(copy, 'band1V', 'band2V');
        for (const borders of descendants(copy, NS.a, 'tcBdr')) swapChildren(borders, 'left', 'right');
        list.appendChild(copy);
        this.changed = true;
      }
    }
    this.copies.set(key, copyId);
    return copyId;
  }

  save(): void {
    if (this.changed && this.part && this.doc) this.pkg.write(this.part, serializeXml(this.doc));
  }
}

/** The child elements named `one` and `other` (DrawingML) renamed to each other, where they stand. */
function swapChildren(parent: Element, one: string, other: string): void {
  const first = childElement(parent, NS.a, one);
  const second = childElement(parent, NS.a, other);
  if (first) rename(first, other);
  if (second) rename(second, one);
}

/** The element under another name (in its own namespace), in its place, with its attributes and content. */
function rename(element: Element, name: string): Element {
  const doc = element.ownerDocument;
  const parent = element.parentNode;
  if (!doc || !parent) return element;
  const renamed = doc.createElementNS(element.namespaceURI, element.prefix ? `${element.prefix}:${name}` : name);
  for (let index = 0; index < element.attributes.length; index++) {
    const attribute = element.attributes.item(index);
    if (attribute) renamed.setAttribute(attribute.name, attribute.value);
  }
  while (element.firstChild) renamed.appendChild(element.firstChild);
  parent.replaceChild(renamed, element);
  return renamed;
}

/** Puts `children` of `parent`, given in document order, back in the `order` given, where they stood. */
function reorder(parent: Element, children: Element[], order: Element[]): void {
  const anchor = children[children.length - 1]?.nextSibling ?? null;
  for (const node of children) parent.removeChild(node);
  for (const node of order) parent.insertBefore(node, anchor);
}

function swapAttributes(element: Element, one: string, other: string): void {
  const first = element.getAttribute(one);
  const second = element.getAttribute(other);
  element.removeAttribute(one);
  element.removeAttribute(other);
  if (second !== null) element.setAttribute(one, second);
  if (first !== null) element.setAttribute(other, first);
}

/** A cell's left and right: its border lines (`a:lnL`, `a:lnR`) and its margins. */
function mirrorCell(cell: Element): void {
  const properties = childElement(cell, NS.a, 'tcPr');
  if (!properties) return;
  swapAttributes(properties, 'marL', 'marR');
  const left = childElement(properties, NS.a, 'lnL');
  const right = childElement(properties, NS.a, 'lnR');
  const newLeft = right && rename(right, 'lnL');
  const newRight = left && rename(left, 'lnR');
  // The two come first among a cell's properties, left before right.
  for (const line of [newRight, newLeft]) {
    if (!line) continue;
    properties.removeChild(line);
    properties.insertBefore(line, properties.firstChild);
  }
}

// --- the SVG Pagus writes ----------------------------------------------------------------------

/** PowerPoint sets lines 1.2 times the font size apart at single spacing, as slotdeck measures them (src/text/measure.ts). */
const SINGLE = 1.2;

const round = (value: number) => String(Math.round(value * 10_000) / 10_000);

/** A paragraph's bullet as Pagus writes it: the first span, followed by a space and the text's first span. */
const BULLET = /^<span( style="([^"]*)")?>([^<]*)<\/span> (?=<span style="([^"]*)")/;

/**
 * The SVG as it should be seen.
 *
 * - **Direction.** Pagus writes a paragraph's text as HTML and leaves its direction to the
 *   browser, which takes a paragraph to run left to right unless told otherwise. A Hebrew or
 *   Arabic sentence then gets its full stop on the wrong side, and a line that mixes Hebrew with
 *   an address or a number is put in the wrong order. A paragraph is therefore marked as running
 *   right to left by the rule slotdeck's renderer writes it by (see `paragraphDirection`): one
 *   that starts with a right-to-left letter, and in a deck that reads right to left, one with any
 *   right-to-left letter. Its indent moves to its right side with it: PowerPoint measures the
 *   margin of a right-to-left paragraph from the right, and a bullet hanging from the left margin
 *   stands outside the box.
 * - **Line spacing.** Pagus turns a spacing in percent into a multiple of the font size: 88% is
 *   0.88 of the size. PowerPoint takes the percentage of a single line, 1.2 times the size. The
 *   paragraph also takes the size and typeface of its largest text: Pagus sets them only on the
 *   text, and the paragraph's own line, at the browser's default size, set the least spacing of
 *   small text.
 * - **Bullets.** A bullet without a size of its own takes the size of the text after it, as in
 *   PowerPoint (Pagus leaves it at the browser's default), and fills the hanging indent, so the
 *   text starts at the paragraph's margin, whichever way the paragraph is aligned.
 * - **Table cells.** Pagus fixes each row at its stored height and cuts off what does not fit. In
 *   PowerPoint a row grows to hold its text, long words break, and a cell's text sits at the
 *   cell's anchor (top, middle or bottom).
 * - **Ids** of inherited shapes are set back to the file's, when they were marked (`marked`).
 */
function polish(svg: string, direction: Direction | undefined, marked: boolean): string {
  return svg
    .replace(/<p ([^>]*)>([\s\S]*?)<\/p>/g, (whole, attributes: string, inner: string) => {
      let style = /style="([^"]*)"/.exec(attributes)?.[1] ?? '';
      const rtl = !/(^|\s)dir=/.test(attributes) && paragraphDirection(inner.replace(/<[^>]+>/g, ''), direction) === 'rtl';
      style = style.replace(/line-height:([\d.]+)(?=;|$)/, (_, value: string) => `line-height:${round(Number(value) * SINGLE)}`);
      if (rtl) style = style.replace(/margin-left:/g, 'margin-right:');
      const indent = Number(/text-indent:(-?[\d.]+)px/.exec(style)?.[1] ?? 0);
      const bullet = BULLET.exec(inner);
      let largest = 0;
      let face: string | undefined;
      for (const [, run] of inner.slice(bullet?.[0].length ?? 0).matchAll(/<span style="([^"]*)"/g)) {
        const size = Number(/font-size:([\d.]+)px/.exec(run ?? '')?.[1] ?? 0);
        if (size <= largest) continue;
        largest = size;
        face = /font-family:([^;]+)/.exec(run ?? '')?.[1];
      }
      if (largest && !/font-size:/.test(style)) style += `;font-size:${round(largest)}px${face ? `;font-family:${face}` : ''}`;
      const body = inner.replace(BULLET, (_whole, _attribute, own: string | undefined, mark: string, next: string) => {
        let look = own ?? '';
        const size = /font-size:[\d.]+px/.exec(next)?.[0];
        if (!/font-size:/.test(look) && size) look = look ? `${look};${size}` : size;
        if (indent >= 0) return `<span style="${look}">${mark}</span> `;
        return `<span style="${look ? `${look};` : ''}display:inline-block;min-width:${round(-indent)}px;text-indent:0;text-align:start">${mark}</span>`;
      });
      const rest = attributes.replace(/style="[^"]*"/, `style="${style}"`);
      return `<p ${rtl ? 'dir="rtl" ' : ''}${rest}>${body}</p>`;
    })
    .replace(/<foreignObject ([^>]*)><table /g, (whole, attributes: string) => (/overflow=/.test(attributes) ? whole : `<foreignObject ${attributes} overflow="visible"><table `))
    .replace(/<td style="([^"]*)"([^>]*)><div style="([^"]*)">/g, (whole, cell: string, rest: string, box: string) => {
      const anchor = /justify-content:([\w-]+)/.exec(box)?.[1];
      const align = anchor === 'center' ? 'middle' : anchor === 'flex-end' ? 'bottom' : 'top';
      const cellStyle = cell.replace(/vertical-align:\w+/, `vertical-align:${align}`);
      const boxStyle = `${box.replace(/height:100%/, 'height:auto').replace(/overflow:hidden/, 'overflow:visible')};overflow-wrap:anywhere`;
      return `<td style="${cellStyle}"${rest}><div style="${boxStyle}">`;
    })
    .replace(/data-pagus-id="(\d+)"/g, (whole, id: string) => {
      const value = Number(id);
      if (!marked) return whole;
      return value >= MASTER_IDS ? `data-pagus-id="${value - MASTER_IDS}"` : value >= LAYOUT_IDS ? `data-pagus-id="${value - LAYOUT_IDS}"` : whole;
    });
}

/** The slide without the inherited shapes it hides. */
function withoutHidden(slide: unknown, hidden: Hidden | undefined): unknown {
  const elements = (slide as { elements?: unknown }).elements;
  if (!hidden || !(hidden.master || hidden.layout) || !Array.isArray(elements)) return slide;
  const shown = elements.filter((element: { id?: unknown }) => {
    const id = Number(element?.id);
    if (id >= MASTER_IDS) return !hidden.master;
    if (id >= LAYOUT_IDS) return !hidden.layout;
    return true;
  });
  return { ...(slide as object), elements: shown };
}

/**
 * A {@link PreviewProvider} that draws slides with Pagus: one SVG for each slide, with the text
 * as real text, so a browser draws it with its own fonts and line breaking. The pictures are for
 * showing in a web page. They are close to PowerPoint and not identical: see docs/preview.md.
 */
export function pagusPreviews(core: PagusCore, renderer: PagusRenderer, options: PagusOptions = {}): PreviewProvider {
  const render = renderer.renderSlide as (slide: unknown, slideSize: unknown, options?: unknown) => { svg: string; width: number; height: number };
  return {
    async renderSlides({ pptx, slides, direction, signal }) {
      signal?.throwIfAborted();
      const { file, hidden } = prepare(pptx);
      const marked = hidden.length > 0;
      // The parser takes an ArrayBuffer of exactly the file, which a view into a larger buffer is not.
      const buffer = file.buffer.slice(file.byteOffset, file.byteOffset + file.byteLength) as ArrayBuffer;
      const presentation = await core.parse(buffer);
      signal?.throwIfAborted();
      const wanted = slides ? new Set(slides) : undefined;
      const pictures: SlidePreview[] = [];
      presentation.slides.forEach((slide, index) => {
        if (wanted && !wanted.has(index + 1)) return;
        const drawn = render(withoutHidden(slide, hidden[index]), presentation.slideSize, options);
        pictures.push({ slide: index + 1, mimeType: 'image/svg+xml', data: encoder.encode(polish(drawn.svg, direction, marked)), width: drawn.width, height: drawn.height });
      });
      return pictures;
    },
  };
}
