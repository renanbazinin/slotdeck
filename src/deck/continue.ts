// A table longer than its slide holds, set over that slide and the slides after it, by code: its
// rows are shared out by what a slide of it holds, its header row stands on every one, and the
// title of each later slide says that the table goes on. Only a slide whose one table runs over is
// touched; every other slide, and every deck without such a table, stays as it is. From 0.14.0.
import { freeSlots } from '../free/blocks.ts';
import { freeFor } from '../free/resolve.ts';
import { said } from '../messages/en.ts';
import { continuedWord } from '../render/alt.ts';
import type { Template } from '../render/render.ts';
import { withLayouts } from '../template/compose.ts';
import { effectiveSlots, itemRange, slotSources } from '../template/manifest.ts';
import type { PatternDef, TemplateManifest } from '../template/manifest.ts';
import { isFreeSlide, isTableValue } from './spec.ts';
import type { DeckSpec, SlideSpec, SlotValue, TableValue } from './spec.ts';
import type { Issue } from './validate.ts';

/**
 * The most rows the planner asks of a writer for one table that may go on over slides: a slide of
 * a layout's table holds the rows its manifest says, and the rows past them go on. A template
 * whose table holds more keeps its own number.
 */
export const MOST_TABLE_ROWS = 40;

/** A deck with its long tables set over more slides, and where each slide of it came from. */
export interface ContinuedDeck {
  deck: DeckSpec;
  /** For each slide of `deck`, the number from 1 of the slide of the given deck it was made from. */
  from: number[];
  /** For each slide of the given deck, the number from 1 its first slide has in `deck`. */
  first: number[];
  /** A note for each table that goes on, on its first slide, in the numbers of `deck`. */
  told: Issue[];
  /** The tables that go on, by the number of their slide in the given deck: their slot and rows. */
  tables: Map<number, { slot: string; rows: number }>;
}

/** The table of a slide that runs past what its slide holds: its slot, its value and the rows a slide of it holds. */
interface Overrun {
  slot: string;
  table: TableValue;
  per: number;
}

/** The one table of a layout's slide that runs past the rows its slot holds. */
function layoutOverrun(pattern: PatternDef, slide: SlideSpec, mirrored: boolean): Overrun | undefined {
  const range = itemRange(pattern);
  if (range && slide.items !== undefined && !(Number.isInteger(slide.items) && slide.items >= range.min && slide.items <= range.max)) return undefined;
  const tables = effectiveSlots(pattern, slide.items).filter((slot) => slot.kind === 'table');
  const [slot] = tables;
  // A slide of two tables would have to choose which goes on: it stays as it is.
  if (tables.length !== 1 || !slot || slot.kind !== 'table') return undefined;
  const per = slot.maxRows;
  const name = slotSources(pattern, mirrored, slide.items).get(slot.name) ?? slot.name;
  const table = slide.slots?.[name];
  if (per === undefined || !(per >= 1) || !isTableValue(table) || table.rows.length <= per) return undefined;
  return { slot: name, table, per: Math.floor(per) };
}

/**
 * The table of a free slide that holds nothing else, past the rows such a slide reads well with:
 * the number the planner tells a writer of a table there before it has content. A table beside
 * other parts stays as it is: the slide sets its text smaller, as before.
 */
function freeOverrun(template: Template, deck: DeckSpec, slide: SlideSpec): Overrun | undefined {
  const blocks = slide.blocks ?? [];
  if (blocks.length !== 1 || blocks[0] !== 'table') return undefined;
  const parts = freeSlots(['table']);
  const name = parts.find((part) => part.part.holds === 'table')?.name;
  const table = name ? slide.slots?.[name] : undefined;
  if (!name || !isTableValue(table)) return undefined;
  // Its caption, where it has one, takes its room on every slide of the table.
  const withParts = parts.filter((part) => part.name !== name && filled(slide.slots?.[part.name])).map((part) => part.name);
  const planned = freeFor(template, deck, { blocks: ['table'], slots: {}, ...(slide.arrange ? { arrange: slide.arrange } : {}), ...(slide.base !== undefined ? { base: slide.base } : {}) }, { icons: false, ...(withParts.length > 0 ? { withParts } : {}) });
  if (typeof planned === 'string') return undefined;
  const per = planned.plan.pattern.slots.find((slot) => slot.kind === 'table')?.maxRows;
  if (per === undefined || !(per >= 1) || table.rows.length <= per) return undefined;
  return { slot: name, table, per: Math.floor(per) };
}

const filled = (value: SlotValue | undefined): boolean => value !== undefined && value !== null && !(typeof value === 'string' && value.trim() === '');

/** A title with the word that says its table goes on after it, unless it says so already. */
function goingOn(title: SlotValue | undefined, word: string): SlotValue | undefined {
  const add = (text: string) => (text.trimEnd().endsWith(word) ? text : `${text.trimEnd()} ${word}`);
  if (typeof title === 'string') return title.trim() === '' ? title : add(title);
  if (Array.isArray(title) && title.length > 0 && title.every((line) => typeof line === 'string')) return [...title.slice(0, -1), add(title.at(-1) as string)];
  return title;
}

/** So many rows shared out over as few slides as hold them, as evenly as they go: 10 rows of 4 a slide are 4, 3 and 3. */
export function shareRows(rows: number, per: number): number[] {
  const slides = Math.ceil(rows / per);
  return Array.from({ length: slides }, (_, at) => Math.floor(rows / slides) + (at < rows % slides ? 1 : 0));
}

/**
 * The deck with each long table set over its slide and the slides after it, and where each slide
 * came from. `template` gives the layouts (with the deck's own built onto it) and, where it is a
 * template and not only a manifest, lays out free slides: without it a free slide's table stays as
 * it is. The deck given is not changed; where no table goes on, `deck` is that deck.
 */
export function continuedDeck(target: Template | TemplateManifest, deck: DeckSpec): ContinuedDeck {
  const slides = Array.isArray(deck?.slides) ? deck.slides : [];
  const same: ContinuedDeck = { deck, from: slides.map((_, at) => at + 1), first: slides.map((_, at) => at + 1), told: [], tables: new Map() };
  const template = 'pkg' in target ? target : undefined;
  let manifest: TemplateManifest;
  try {
    manifest = template ? withLayouts(template, deck.layouts).manifest : (target as TemplateManifest);
  } catch {
    // A deck whose own layouts cannot be built is not made here: its check says why.
    return same;
  }
  const patterns = new Map(manifest.patterns.map((pattern) => [pattern.id, pattern]));
  const mirrored = (deck.direction ?? manifest.direction) !== manifest.direction;
  const word = continuedWord(deck.language ?? manifest.language, deck.direction ?? manifest.direction);
  const out: SlideSpec[] = [];
  const result: ContinuedDeck = { deck, from: [], first: [], told: [], tables: new Map() };
  slides.forEach((slide, index) => {
    const number = index + 1;
    result.first.push(out.length + 1);
    const pattern = typeof slide === 'object' && slide !== null && !isFreeSlide(slide) ? patterns.get(slide.pattern) : undefined;
    const over = typeof slide !== 'object' || slide === null ? undefined : isFreeSlide(slide) ? (template ? freeOverrun(template, deck, slide) : undefined) : pattern ? layoutOverrun(pattern, slide, mirrored) : undefined;
    if (!over) {
      out.push(slide);
      result.from.push(number);
      return;
    }
    const { header, rows } = over.table;
    const shares = shareRows(rows.length, over.per);
    let start = 0;
    shares.forEach((count, part) => {
      const table: TableValue = { header, rows: rows.slice(start, start + count) };
      start += count;
      if (part === 0) {
        out.push({ ...slide, slots: { ...slide.slots, [over.slot]: table } });
      } else {
        // A later slide is the slide again with its next rows, and its title says the table goes
        // on. The passages of a document it carries are the first slide's alone.
        const { passages: _passages, ...rest } = structuredClone(slide);
        const title = goingOn(rest.slots.title, word);
        out.push({ ...rest, slots: { ...rest.slots, ...(title !== undefined ? { title } : {}), [over.slot]: table } });
      }
      result.from.push(number);
    });
    result.tables.set(number, { slot: over.slot, rows: rows.length });
    result.told.push({ severity: 'warning', slide: result.first[index] as number, slot: over.slot, ...said('table-continued', { rows: rows.length, slides: shares.length }) });
  });
  if (result.tables.size === 0) return same;
  result.deck = { ...deck, slides: out };
  return result;
}

/**
 * Sets each table that runs past what its slide holds over that slide and the slides after it,
 * and returns the new deck: the rows shared out as evenly as they go over as few slides as hold
 * them, the table's header row on every one, and the title of each slide after the first ending in
 * "(cont.)", or "(המשך)" in a deck in Hebrew read from the right. Every other slot is the slide's
 * own, on each of them. A slide of a layout holds the rows its table slot says (`maxRows`); a free
 * slide whose one part is the table holds the rows it reads well with. A slide with two tables, a
 * free slide with other parts, and a table within its rows stay as they are. The deck given is not
 * changed; one without a long table comes back as it is. Give it the template, or the manifest
 * alone where the deck has no free slide to lay out. From 0.14.0.
 */
export function continueTables(target: Template | TemplateManifest, deck: DeckSpec): DeckSpec {
  return continuedDeck(target, deck).deck;
}

/**
 * An issue told of other slides: its slide, and a slide its sentence names, given by `to`. A note
 * of a slide that is removed (`recolor-slide-removed`) is of the deck before a change, and stays.
 */
export function renumbered(issue: Issue, to: (slide: number) => number): Issue {
  const next: Issue = { ...issue };
  if (issue.slide !== undefined) next.slide = to(issue.slide);
  const named = issue.values?.slide;
  if (issue.code && issue.code !== 'recolor-slide-removed' && typeof named === 'number') {
    const values = { ...issue.values, slide: to(named) };
    next.values = values;
    next.message = said(issue.code, values as never).message;
  }
  return next;
}

/** For an issue told of the slide it came from ({@link toldBack}), the issues of the deck as made that it stands for. */
const madeAs = new WeakMap<Issue, Issue[]>();

/**
 * What is said of a deck as it is made, said of the slides it came from (`back`) for its writer:
 * once, where several slides of one table said the same.
 */
export function toldBack(issues: Issue[], back: (slide: number) => number): Issue[] {
  const kept = new Map<string, Issue>();
  for (const issue of issues) {
    const mapped = renumbered(issue, back);
    const key = JSON.stringify([mapped.severity, mapped.slide, mapped.slot, mapped.message]);
    const there = kept.get(key);
    if (there) madeAs.get(there)?.push(issue);
    else {
      kept.set(key, mapped);
      madeAs.set(mapped, [issue]);
    }
  }
  return [...kept.values()];
}

/**
 * The issues of a deck, said of the deck as it is made: one {@link toldBack} told is said of the
 * slides it was found on, any other of the first slide its slide became (`first`).
 */
export function toldOn(issues: Issue[], first: (slide: number) => number): Issue[] {
  return issues.flatMap((issue) => madeAs.get(issue) ?? [renumbered(issue, first)]);
}

/**
 * Whether a slide of a deck (its number from 1) may be followed by a slide its table went on to, as
 * {@link continuedDeck} makes one: the same layout, a table of as many columns, and no passages of
 * a document of its own. It is known so also after its title or its header was changed.
 */
export function goesOnAlready(deck: DeckSpec, number: number): boolean {
  const slide = deck.slides[number - 1];
  const next = deck.slides[number];
  if (typeof slide !== 'object' || slide === null || typeof next !== 'object' || next === null || slide.pattern !== next.pattern || (next.passages?.length ?? 0) > 0) return false;
  const columns = (one: SlideSpec) => Object.values(one.slots ?? {}).find(isTableValue)?.header.length ?? 0;
  return columns(slide) > 0 && columns(slide) === columns(next);
}

/**
 * A template whose layouts' tables take at least {@link MOST_TABLE_ROWS} rows: what a planner tells
 * its writer where tables go on. Only a layout of one table: a slide of two stays as it is.
 */
const longer = new WeakMap<Template, Template>();
export function withLongTables(template: Template): Template {
  const known = longer.get(template);
  if (known && known.manifest.patterns === template.manifest.patterns) return known;
  const raise = (pattern: PatternDef): PatternDef => {
    // Counted at its most items: a row of items whose table is drawn again holds two.
    const tables = effectiveSlots(pattern, itemRange(pattern)?.max).filter((slot) => slot.kind === 'table');
    const [table] = tables;
    if (tables.length !== 1 || !table || table.kind !== 'table' || !((table.maxRows ?? 0) >= 1) || (table.maxRows ?? 0) >= MOST_TABLE_ROWS) return pattern;
    return { ...pattern, slots: pattern.slots.map((slot) => (slot === table ? { ...table, maxRows: MOST_TABLE_ROWS } : slot)) };
  };
  const made: Template = { ...template, manifest: { ...template.manifest, patterns: template.manifest.patterns.map(raise) } };
  longer.set(template, made);
  return made;
}
