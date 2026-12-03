// 0.13.0: milestones asked to stand one under the other (`arrange.columns` 1) are a timeline that
// runs down the slide, a dot for each on one line at the start edge, its date beside the dot.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { strFromU8, unzipSync } from 'fflate';
import { freeSlide } from '../src/free/blocks.ts';
import { freeFor } from '../src/free/resolve.ts';
import { loadTemplate, renderDeck, validateDeck } from '../src/index.ts';
import type { DeckSpec, FreeBlockKind, SlideSpec, TemplateManifest } from '../src/index.ts';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const manifest = JSON.parse(readFileSync(join(root, 'templates', 'demo.manifest.json'), 'utf8')) as TemplateManifest;
const template = loadTemplate(new Uint8Array(readFileSync(join(root, 'templates', 'demo.pptx'))), manifest);

const deckOf = (slides: SlideSpec[], more: Partial<DeckSpec> = {}): DeckSpec => ({ version: 1, fields: { organizationDepartment: 'Riverbend' }, ...more, slides });
interface Box {
  x: number;
  y: number;
  cx: number;
  cy: number;
}
/** The shapes of the first slide by name, in the order they are drawn, each with its place in EMU. */
const shapesOf = (deck: DeckSpec): Map<string, Box> => {
  const xml = strFromU8(unzipSync(renderDeck(template, deck, { layout: 'adaptive' }).pptx)['ppt/slides/slide1.xml'] as Uint8Array);
  return new Map(
    [...xml.matchAll(/<p:(sp|pic)\b.*?<\/p:\1>/gs)].map((match) => {
      const shape = match[0];
      const name = /<p:cNvPr id="\d+" name="([^"]*)"/.exec(shape)?.[1] ?? '';
      return [name, { x: Number(/<a:off x="(-?\d+)"/.exec(shape)?.[1]), y: Number(/<a:off x="-?\d+" y="(-?\d+)"/.exec(shape)?.[1]), cx: Number(/<a:ext cx="(\d+)"/.exec(shape)?.[1]), cy: Number(/<a:ext cx="\d+" cy="(\d+)"/.exec(shape)?.[1]) }];
    }),
  );
};
const milestones = [
  { milestone: { when: 'Q1 2026', heading: 'North Bridge opens', text: 'Forty docks beside the tram stop, open day and night.' } },
  { milestone: { when: 'Q3 2026', heading: 'E-bikes arrive', text: 'A first fleet of 120, charged at the depot overnight.' } },
  { milestone: { when: 'Q1 2027', heading: 'One pass', text: 'Bikes and trams on one ticket, bought in one app.' } },
  { milestone: { when: 'Q4 2027', heading: 'South loop' } },
];
const card = { card: { heading: 'Paid for', text: 'The city pays half, fares the rest.' } };
const down = (blocks: unknown[]) => freeSlide({ title: 'The road to 2027', blocks: blocks as never, columns: 1 });
/** Half a point, in EMU. */
const HALF = 6350;

test('milestones asked in one column stand on one line down the start edge, each date level with its dot and the texts past it', () => {
  for (const direction of ['ltr', 'rtl'] as const) {
    const deck = deckOf([down(milestones)], { direction });
    assert.deepEqual(validateDeck(template, deck, { layout: 'adaptive' }), [], `${direction}: every text fits`);
    const shapes = shapesOf(deck);
    const names = [...shapes.keys()];
    const line = shapes.get('Timeline 1');
    assert.ok(line && !shapes.has('Timeline 2'), `${direction}: one line`);
    assert.ok(names.indexOf('Timeline 1') < names.indexOf('Block 1 dot'), 'drawn behind the dots');
    assert.ok(line.cy > 20 * line.cx, 'it runs down the slide');
    const dots = [1, 2, 3, 4].map((n) => shapes.get(`Block ${n} dot`) as Box);
    const middle = (box: Box) => ({ x: box.x + box.cx / 2, y: box.y + box.cy / 2 });
    // From the middle of the first dot to the middle of the last, through every one.
    assert.ok(Math.abs(line.y - middle(dots[0] as Box).y) < HALF && Math.abs(line.y + line.cy - middle(dots[3] as Box).y) < HALF);
    for (const [at, dot] of dots.entries()) {
      const n = at + 1;
      assert.ok(Math.abs(middle(dot).x - middle(line).x) < HALF, `${direction}: dot ${n} on the line`);
      const when = shapes.get(`Block ${n} when`) as Box;
      const heading = shapes.get(`Block ${n} heading`) as Box;
      assert.ok(Math.abs(middle(dot).y - middle(when).y) < HALF, `${direction}: date ${n} level with its dot`);
      assert.ok(heading.y > when.y, 'the heading under the date');
      const parts: Box[] = [when, heading, ...(n < 4 ? [shapes.get(`Block ${n} text`) as Box] : [])];
      for (const part of parts) {
        // Past the dot, at the reading side: right of it left to right, left of it right to left; all from one edge.
        if (direction === 'ltr') assert.ok(part.x >= dot.x + dot.cx && part.x === when.x, `${direction}: block ${n} past its dot`);
        else assert.ok(part.x + part.cx <= dot.x && part.x + part.cx === when.x + when.cx, `${direction}: block ${n} past its dot`);
      }
    }
  }
});

test('a writer planning a timeline down the slide is told a sentence for each text', () => {
  const planned = freeFor(template, {}, { blocks: Array<FreeBlockKind>(4).fill('milestone'), arrange: { columns: 1 }, slots: {} }, { icons: false });
  assert.ok(typeof planned !== 'string');
  if (typeof planned === 'string') return;
  const slots = new Map(planned.plan.pattern.slots.map((slot) => [slot.name, slot]));
  const holds = (name: string): number => {
    const slot = slots.get(name);
    return slot?.kind === 'text' ? (slot.maxChars ?? 0) : 0;
  };
  for (const n of [1, 2, 3, 4]) {
    assert.ok(holds(`b${n}Text`) >= 60, `b${n}Text holds ${holds(`b${n}Text`)}`);
    assert.match(slots.get(`b${n}Text`)?.description ?? '', /Write \d+ to \d+ characters/);
    for (const part of ['When', 'Heading']) assert.ok(holds(`b${n}${part}`) >= 40, `b${n}${part}`);
  }
});

test('a timeline down the slide draws no line across a block between its milestones', () => {
  const [m1, m2, m3, m4] = milestones;
  const shapes = shapesOf(deckOf([down([m1, m2, card, m3, m4])]));
  const panel = shapes.get('Block 3 panel') as Box;
  const lines = [...shapes].filter(([name]) => name.startsWith('Timeline ')).map(([, box]) => box);
  assert.equal(lines.length, 2, 'one for each run');
  for (const line of lines) assert.ok(line.y + line.cy < panel.y || line.y > panel.y + panel.cy, 'it stops short of the card');
  // A milestone alone between other blocks has its dot and no line.
  const single = shapesOf(deckOf([down([m1, card, m2])]));
  assert.ok(single.has('Block 1 dot') && single.has('Block 3 dot'));
  assert.ok(![...single.keys()].some((name) => name.startsWith('Timeline ')));
});

test('eight milestones asked in one column are set out two side by side, as before', () => {
  const eight = [...milestones, ...milestones];
  const asked = freeFor(template, {}, down(eight));
  const two = freeFor(template, {}, freeSlide({ title: 'The road to 2027', blocks: eight as never, columns: 2 }));
  assert.ok(typeof asked !== 'string' && typeof two !== 'string');
  if (typeof asked === 'string' || typeof two === 'string') return;
  assert.deepEqual(asked.plan.layout.relaxed, { asked: 1, columns: 2 });
  // The lines of the timeline lie across the slide, as on a slide that asked for two.
  assert.deepEqual(asked.plan.shapes, two.plan.shapes);
});
