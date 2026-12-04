// Charts of columns and lines, from 0.13.0: a series `as: 'line'` of a column chart is drawn as a
// line over the columns of the others, on their value axis or on one of its own at the far side.
// Without the field a chart is the chart it was.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { strFromU8, unzipSync } from 'fflate';
import { formatIssue, loadTemplate, planDeck, renderDeck, validateDeck } from '../src/index.ts';
import type { ChartValue, DeckSpec, JsonRequest, LlmProvider, SlideSpec, TemplateManifest } from '../src/index.ts';
import { columnsOf, comboOf, stackOf, stackRefusal } from '../src/deck/spec.ts';
import { parseXml, rootElement } from '../src/pptx/xml.ts';
import { chartAlt } from '../src/render/alt.ts';
import { buildChartXml } from '../src/render/chart.ts';
import { buildFixturePptx, fixtureManifest } from './fixture.ts';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const pptx = buildFixturePptx();

/** The fixture's first slide with its photo (shape 4) used as a chart slot. */
const manifest: TemplateManifest = {
  ...fixtureManifest,
  patterns: [
    ...fixtureManifest.patterns,
    {
      id: 'chart',
      sourceSlide: 1,
      description: 'A chart.',
      figures: true,
      slots: [
        { name: 'title', kind: 'text', shapeId: '2' },
        { name: 'chart', kind: 'chart', shapeId: '4', maxCategories: 4, maxSeries: 4, colors: ['00A252', '6924E8', 'F4A259'], text: { size: 9, font: 'Assistant', color: '0C0C0C' } },
      ],
    },
  ],
};
const slot = manifest.patterns.at(-1)?.slots[1] as Parameters<typeof buildChartXml>[1];
const build = (chart: ChartValue, writing: Parameters<typeof buildChartXml>[4] = {}, direction: 'ltr' | 'rtl' = 'ltr'): string => {
  const xml = buildChartXml(chart, slot, 'rId1', direction, writing);
  rootElement(parseXml(xml)); // well-formed
  return xml;
};
const slide = (chart: unknown): SlideSpec => ({ pattern: 'chart', slots: { title: 'T', chart: chart as ChartValue } });
const deckOf = (...slides: SlideSpec[]): DeckSpec => ({ version: 1, slides });
/** Every element of a name, in order. */
const all = (xml: string, name: string): string[] => xml.match(new RegExp(`<c:${name}>(?:(?!</c:${name}>).)*</c:${name}>`, 'g')) ?? [];

const revenue = { name: 'Revenue', values: [420, 510, 580, 690] };
const margin = { name: 'Margin', values: [12.5, 14, 11, 16], as: 'line' as const, format: 'percent' as const };
const years = ['2022', '2023', '2024', '2025'];
/** Columns with a line in percent over them: the line has an axis of its own. */
const marginOver: ChartValue = { type: 'column', categories: years, series: [revenue, margin] };
/** A target in the columns' unit, near their size: the line shares their axis. */
const target: ChartValue = { type: 'column', categories: ['Q1', 'Q2', 'Q3', 'Q4'], series: [{ name: 'Rides', values: [120, 150, 180, 240] }, { name: 'Target', values: [140, 160, 200, 220], as: 'line' }] };

/** A chart without lines. */
const riders: ChartValue = { type: 'column', categories: ['2023', '2024'], series: [{ name: 'Members', values: [1, 2] }, { name: 'Day passes', values: [3, 4] }] };

test('which charts are drawn as columns and lines, and when the lines have an axis of their own', () => {
  assert.deepEqual(comboOf(marginOver), { lines: [1], ownAxis: true, format: 'percent' });
  assert.deepEqual(comboOf(target), { lines: [1], ownAxis: false, format: 'number' });
  // Only a column chart that keeps a series of columns: in any other chart "as" is ignored.
  assert.equal(comboOf({ ...target, type: 'bar' }), undefined);
  assert.equal(comboOf({ ...target, type: 'line' }), undefined);
  assert.equal(comboOf({ ...target, series: target.series.map((series) => ({ ...series, as: 'line' as const })) }), undefined);
  assert.equal(comboOf({ ...target, series: target.series.map(({ name, values }) => ({ name, values })) }), undefined);
  // Lines and columns 4 times apart or more are not read on one scale; a stack is measured by its top.
  const apart = (line: number[]): ChartValue => ({ ...target, series: [target.series[0] as ChartValue['series'][number], { name: 'Rate', values: line, as: 'line' }] });
  assert.equal(comboOf(apart([60, 50, 45, 61]))?.ownAxis, false, '240 is under 4 times 61');
  assert.equal(comboOf(apart([60, 50, 45, 60]))?.ownAxis, true, '240 is 4 times 60');
  const stacked: ChartValue = { ...target, series: [{ name: 'Members', values: [120, 150, 180, 240] }, { name: 'Day passes', values: [80, 90, 60, 110] }, { name: 'Target', values: [80, 85, 85, 87.5], as: 'line' }], stack: 'sum' };
  assert.equal(comboOf(stacked)?.ownAxis, true, 'the top of the stacks is 350, four times 87.5');
  assert.equal(comboOf({ ...stacked, stack: undefined })?.ownAxis, false, 'side by side the largest column is 240');
  // A line in the chart's own format shares its axis; columns stacked to 100% never do.
  assert.equal(comboOf({ ...target, format: 'percent', series: [target.series[0] as ChartValue['series'][number], { ...(target.series[1] as ChartValue['series'][number]), format: 'percent' }] })?.ownAxis, false);
  assert.equal(comboOf({ ...stacked, stack: 'percent' })?.ownAxis, true);
  // All lines share the second axis, in the first line's format.
  assert.deepEqual(comboOf({ ...marginOver, series: [revenue, { name: 'Cost', values: [300, 380, 420, 500], as: 'line' }, margin] }), { lines: [1, 2], ownAxis: true, format: 'number' });

  // A stack is asked of the columns alone: one series of columns under a line has nothing to stack on.
  assert.deepEqual(columnsOf(stacked).series.map((series) => series.name), ['Members', 'Day passes']);
  assert.equal(columnsOf(riders), riders, 'any other chart is itself');
  assert.equal(stackRefusal(columnsOf({ ...target, stack: 'sum' })), 'one-series');
  assert.equal(stackOf(columnsOf(stacked)), 'sum');
});

test('a combo is one plot of columns then lines, the series keeping their places, with one value axis or two', () => {
  const shared = build(target);
  // Columns, then the line, then the axes: PowerPoint's order. No numbers stand at the columns nor on the line.
  assert.match(shared, /<c:plotArea><c:layout\/><c:barChart>.*<\/c:barChart><c:lineChart>.*<\/c:lineChart><c:catAx>.*<\/c:catAx><c:valAx>.*<\/c:valAx><c:spPr>/);
  assert.equal(all(shared, 'catAx').length + all(shared, 'valAx').length, 2);
  const [bars, lines] = [all(shared, 'barChart')[0] ?? '', all(shared, 'lineChart')[0] ?? ''];
  assert.ok(bars.includes('<c:idx val="0"/><c:order val="0"/>') && !bars.includes('<c:idx val="1"/>') && bars.includes('Sheet1!$B$2:$B$5'));
  assert.ok(lines.includes('<c:idx val="1"/><c:order val="1"/>') && lines.includes('Sheet1!$C$2:$C$5') && lines.includes('<c:marker><c:symbol val="circle"/>'));
  assert.ok(bars.includes('<c:axId val="50010001"/><c:axId val="50010002"/>') && lines.includes('<c:axId val="50010001"/><c:axId val="50010002"/>'));
  for (const part of [bars, lines]) assert.ok(part.includes('<c:dLbls><c:delete val="1"/></c:dLbls>') && !part.includes('<c:showVal val="1"/>'), part);
  // One series of columns: as wide as a chart of one series.
  assert.ok(bars.includes('<c:gapWidth val="60"/>'));

  const two = build(marginOver);
  assert.match(two, /<c:barChart>.*<\/c:barChart><c:lineChart>.*<\/c:lineChart><c:catAx>.*<\/c:catAx><c:valAx>.*<\/c:valAx><c:valAx>.*<\/c:valAx><c:catAx>.*<\/c:catAx><c:spPr>/);
  assert.ok((all(two, 'lineChart')[0] ?? '').includes('<c:axId val="50010003"/><c:axId val="50010004"/>'));
  const [first, second] = all(two, 'valAx');
  // The lines' axis: at the far side, crossing their category axis at its end, in their format, starting at nothing, with no gridlines.
  assert.ok(first?.includes('<c:majorGridlines>') && first.includes('<c:axPos val="l"/>') && first.includes('formatCode="General"'));
  assert.equal(second, '<c:valAx><c:axId val="50010004"/><c:scaling><c:orientation val="minMax"/><c:min val="0"/></c:scaling><c:delete val="0"/><c:axPos val="r"/><c:numFmt formatCode="0&quot;%&quot;" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:crossAx val="50010003"/><c:crosses val="max"/><c:crossBetween val="between"/></c:valAx>');
  const hidden = all(two, 'catAx')[1] ?? '';
  assert.ok(hidden.startsWith('<c:catAx><c:axId val="50010003"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="1"/>') && hidden.includes('<c:crossAx val="50010004"/>'));
  // The line's data is written in its own format; the columns' in theirs.
  assert.ok((all(two, 'lineChart')[0] ?? '').includes('<c:formatCode>0"%"</c:formatCode>') && (all(two, 'barChart')[0] ?? '').includes('<c:formatCode>General</c:formatCode>'));

  // A stack stands under a line: the columns stack, the line stays a line.
  const stacked = build({ ...target, series: [{ name: 'Members', values: [120, 150, 180, 240] }, { name: 'Day passes', values: [80, 90, 60, 110] }, { name: 'Target', values: [180, 220, 260, 300], as: 'line' }], stack: 'sum' });
  assert.ok(stacked.includes('<c:grouping val="stacked"/>') && stacked.includes('<c:overlap val="100"/>') && (all(stacked, 'lineChart')[0] ?? '').includes('<c:idx val="2"/>'));
  assert.ok(!stacked.includes('<c:dLblPos val="ctr"/>'), 'no numbers on the parts either');
  // Without "as" the chart is the chart it was.
  assert.equal(build({ ...target, series: target.series.map(({ name, values }) => ({ name, values })) }), build({ type: 'column', categories: target.categories, series: [{ name: 'Rides', values: [120, 150, 180, 240] }, { name: 'Target', values: [140, 160, 200, 220] }] }));
  assert.ok(!build({ ...target, type: 'bar' }).includes('<c:lineChart>'));
});

test('a combo that reads right to left runs both category axes from the right, with the lines\' axis on the left', () => {
  const xml = build(marginOver, { mirrored: true, language: 'he' }, 'rtl');
  const [first, second] = all(xml, 'catAx');
  for (const axis of [first, second]) assert.ok(axis?.includes('<c:orientation val="maxMin"/>'), String(axis));
  const [columns, lines] = all(xml, 'valAx');
  assert.ok(columns?.includes('<c:axPos val="r"/>') && lines?.includes('<c:axPos val="l"/>') && lines.includes('<c:crosses val="max"/>'));
});

test('a series "as" a line is kept where the deck states it, and one that is not drawn is told by a warning with a code', () => {
  const template = loadTemplate(pptx, manifest);
  const check = (chart: unknown) => validateDeck(template, deckOf(slide(chart)));
  const told = (chart: unknown) => check(chart).map((issue) => [issue.code, issue.message]);
  assert.deepEqual(check(marginOver), []);
  assert.deepEqual(check(target), []);
  // "column" is what a series is anyway.
  assert.deepEqual(check({ ...target, series: [{ ...target.series[0], as: 'column' }, target.series[1]] }), []);
  const ignored = '"as" "line" is ignored; a series is drawn as a line only with "as": "line", in a column chart that keeps at least one series of columns';
  assert.deepEqual(told({ ...target, type: 'bar' }), [['chart-line-ignored', ignored]]);
  assert.deepEqual(told({ ...target, series: target.series.map((series) => ({ ...series, as: 'line' })) }), [['chart-line-ignored', ignored]]);
  assert.deepEqual(told({ ...target, series: [target.series[0], { ...target.series[1], as: 'area' }] }), [['chart-line-ignored', ignored.replace('"as" "line"', '"as" "area"')]]);
  assert.deepEqual(told({ ...marginOver, series: [revenue, { ...margin, format: 'money' }] }), [['chart-format-unknown', 'chart format "money" is not known and is ignored; use "number" or "percent"']]);
  assert.equal(formatIssue(check({ ...target, type: 'bar' })[0] as ReturnType<typeof check>[number], 'he'), 'הערך ⁨"line"⁩ של ⁨"as"⁩ לא נלקח בחשבון: סדרה מוצגת כקו רק עם ⁨"as": "line"⁩, ורק בתרשים עמודות שנשארת בו לפחות סדרה אחת של עמודות');
  // A stack of one series of columns under a line is told as any stack of one series.
  assert.deepEqual(told({ ...target, stack: 'sum' }).map(([code]) => code), ['chart-stack-one-series']);

  // The deck renders as it states: "as" and the line's format reach the chart, and a deck without them builds the same chart as before.
  const chartOf = (chart: unknown) => strFromU8(unzipSync(renderDeck(template, deckOf(slide(chart))).pptx)['ppt/charts/chart1.xml'] as Uint8Array);
  assert.ok(chartOf(marginOver).includes('<c:axId val="50010004"/>'));
  const plain = { type: 'column', categories: years, series: [revenue, { name: 'Margin', values: margin.values }] };
  assert.equal(chartOf({ ...plain, series: [revenue, { ...plain.series[1], as: null, format: null }] }), chartOf(plain));
});

test('a combo says it is a column and line chart, with the line in its own format, in the language of the deck', () => {
  assert.equal(chartAlt(marginOver), 'Column and line chart. Revenue: 2022 420, 2023 510, 2024 580, 2025 690. Margin: 2022 12.5%, 2023 14%, 2024 11%, 2025 16%');
  assert.equal(chartAlt({ ...target, categories: ['A', 'B', 'C', 'D'] }, 'he', 'rtl'), 'תרשים עמודות וקו. Rides: A 120, B 150, C 180, D 240. Target: A 140, B 160, C 200, D 220');
  // "as" in a chart that is not a combo says nothing.
  assert.ok(chartAlt({ ...target, type: 'bar' }).startsWith('Bar chart. '));
});

// ---- On a slide the software lays out itself ---------------------------------------------------

const demo = loadTemplate(readFileSync(join(root, 'templates', 'demo.pptx')), JSON.parse(readFileSync(join(root, 'templates', 'demo.manifest.json'), 'utf8')) as TemplateManifest);
const freeCharts = (slots: Record<string, ChartValue>, extra: Partial<DeckSpec> = {}): string[] => {
  const deck: DeckSpec = { version: 1, fields: { organizationDepartment: 'Riverbend' }, slides: [{ pattern: 'free', blocks: Object.keys(slots).map(() => 'chart'), slots: { title: 'Rides', ...slots } }], ...extra };
  const { pptx: file, warnings } = renderDeck(demo, deck, { layout: 'adaptive' });
  assert.deepEqual(warnings, []);
  const parts = unzipSync(file);
  return Object.keys(slots).map((_, at) => strFromU8(parts[`ppt/charts/chart${at + 1}.xml`] as Uint8Array));
};
/** The plot of a chart whose place is known, as shares of its frame. */
const plotOf = (xml: string) => {
  const of = (name: string) => Number(new RegExp(`<c:plotArea><c:layout><c:manualLayout>(?:(?!</c:manualLayout>).)*<c:${name} val="([\\d.]+)"/>`).exec(xml)?.[1]);
  return { x: of('x'), w: of('w') };
};

test('on a free slide a combo shows no numbers, keeps room for the lines\' axis in either direction, and has its labels on the gridlines', () => {
  const sameUnit: ChartValue = { ...marginOver, series: [revenue, { name: 'Cost', values: [300, 380, 420, 500], as: 'line' }] };
  const [own] = freeCharts({ b1Chart: marginOver });
  const [shared] = freeCharts({ b1Chart: sameUnit });
  for (const xml of [own, shared]) assert.ok(!xml?.includes('<c:showVal val="1"/>') && xml?.includes('<c:lineChart>'));
  // The lines' axis takes room at the right of the plot, or at its left right to left.
  const [ownPlot, sharedPlot] = [plotOf(own ?? ''), plotOf(shared ?? '')];
  assert.ok(1 - ownPlot.x - ownPlot.w > 1 - sharedPlot.x - sharedPlot.w + 0.02, JSON.stringify([ownPlot, sharedPlot]));
  // Right to left the plot is mirrored: the room the lines' axis took at the right is at the left.
  const [ownRtl] = freeCharts({ b1Chart: marginOver }, { direction: 'rtl', chartDirection: 'rtl', language: 'he' });
  assert.ok(Math.abs(plotOf(ownRtl ?? '').x - (1 - ownPlot.x - ownPlot.w)) < 2e-3, JSON.stringify([ownPlot, plotOf(ownRtl ?? '')]));
  // The lines' axis has as many steps as the columns', each a round amount: its labels stand on their gridlines.
  const scale = (axis: string) => ['min', 'max', 'majorUnit'].map((name) => Number(new RegExp(`<c:${name} val="([\\d.-]+)"/>`).exec(axis)?.[1] ?? 0));
  const [columns, lines] = all(own ?? '', 'valAx').map(scale) as [number[], number[]];
  assert.equal((columns[1] as number) / (columns[2] as number), (lines[1] as number) / (lines[2] as number), JSON.stringify([columns, lines]));
  assert.ok((lines[1] as number) >= 16 && (lines[2] as number) % 1 === 0, JSON.stringify(lines));
  // Shared, the one axis reaches the larger of columns and lines.
  const stack = { ...target, series: [{ name: 'Members', values: [120, 150, 180, 240] }, { name: 'Day passes', values: [80, 90, 60, 110] }, { name: 'Target', values: [180, 220, 260, 400], as: 'line' as const }], stack: 'sum' as const };
  const [stacked] = freeCharts({ b1Chart: stack });
  assert.ok(scale(all(stacked ?? '', 'valAx')[0] ?? '')[1] as number >= 400 && stacked?.includes('<c:grouping val="stacked"/>'));
});

test('a combo that reads right to left with a value axis at each side has its legend under the plot, as left to right', () => {
  // On a chart slot PowerPoint lays the chart out: a legend at the left stood a few points from the labels of the lines' axis.
  assert.ok(build(marginOver, { mirrored: true, language: 'he' }, 'rtl').includes('<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>'));
  // Lines on the columns' axis leave the left free: their legend stands there upright, as before.
  assert.ok(build(target, { mirrored: true, language: 'he' }, 'rtl').includes('<c:legendPos val="l"/>'));
  // On a free slide it stands on the line kept for it under the plot, as left to right, where it stood at the frame's edge.
  const legendOf = (xml: string) => /<c:legend><c:legendPos val="(\w)"\/><c:layout><c:manualLayout><c:xMode val="edge"\/><c:yMode val="edge"\/><c:x val="[\d.]+"\/><c:y val="([\d.]+)"\/>/.exec(xml)?.slice(1);
  const [ltr] = freeCharts({ b1Chart: marginOver });
  const [rtl] = freeCharts({ b1Chart: marginOver }, { direction: 'rtl', chartDirection: 'rtl', language: 'he' });
  assert.deepEqual(legendOf(rtl ?? ''), legendOf(ltr ?? ''));
  assert.equal(legendOf(rtl ?? '')?.[0], 'b');
});

test('right to left, a combo with an axis of its own beside a chart with a legend at its side: the plots end a size and a half apart (Known in 0.14.1)', () => {
  const bottom = (xml: string) => ['y', 'h'].reduce((sum, name) => sum + Number(new RegExp(`<c:plotArea><c:layout><c:manualLayout>(?:(?!</c:manualLayout>).)*<c:${name} val="([\\d.]+)"/>`).exec(xml)?.[1]), 0);
  const legendPos = (xml: string) => /<c:legendPos val="(\w)"\/>/.exec(xml)?.[1];
  const rtl = { direction: 'rtl', chartDirection: 'rtl', language: 'he' } as const;
  // Left to right both legends stand under the plots, which end level.
  const [comboLtr, ridersLtr] = freeCharts({ b1Chart: marginOver, b2Chart: riders });
  assert.ok(legendPos(comboLtr ?? '') === 'b' && legendPos(ridersLtr ?? '') === 'b' && Math.abs(bottom(comboLtr ?? '') - bottom(ridersLtr ?? '')) < 1e-3);
  // Right to left the combo's legend is under its plot and the other's at its side: that plot keeps no line under it for one.
  const [combo, plain] = freeCharts({ b1Chart: marginOver, b2Chart: riders }, rtl);
  assert.ok(legendPos(combo ?? '') === 'b' && legendPos(plain ?? '') === 'l');
  // The two frames are one height: 1.7 and 1.9 sizes under the one plot, 2.1 under the other (plotMargins).
  const deck: DeckSpec = { version: 1, fields: { organizationDepartment: 'Riverbend' }, ...rtl, slides: [{ pattern: 'free', blocks: ['chart', 'chart'], slots: { title: 'Rides', b1Chart: marginOver, b2Chart: riders } }] };
  const slideXml = strFromU8(unzipSync(renderDeck(demo, deck, { layout: 'adaptive' }).pptx)['ppt/slides/slide1.xml'] as Uint8Array);
  const heights = [...slideXml.matchAll(/<p:graphicFrame\b(?:(?!<\/p:graphicFrame>).)*?<a:ext cx="\d+" cy="(\d+)"/g)].map((found) => Number(found[1]) / 12700);
  const size = Number(/<\/c:chart><c:spPr>.*?<a:defRPr sz="(\d+)"/.exec(combo ?? '')?.[1]) / 100;
  assert.ok(heights.length === 2 && heights[0] === heights[1] && size > 0, JSON.stringify({ heights, size }));
  const step = (bottom(plain ?? '') - bottom(combo ?? '')) * (heights[0] as number);
  assert.ok(Math.abs(step - 1.5 * size) < 0.1, `the plots end ${step} pt apart, at ${size} pt`);
});

test('on a free slide lines on the other side of nothing than the columns stand inside an axis of their own', () => {
  const scale = (axis: string) => ['min', 'max'].map((name) => Number(new RegExp(`<c:${name} val="([\\d.-]+)"/>`).exec(axis)?.[1] ?? 0)) as [number, number];
  const loss = { name: 'Net loss', values: [-120, -80, -50, -20] };
  for (const values of [[5, 8, 12, 15], [-5, -8, -12, -15], [-5, 2, 12, 15]]) {
    const [xml] = freeCharts({ b1Chart: { type: 'column', categories: years, series: [loss, { ...margin, values }] } });
    const [min, max] = scale(all(xml ?? '', 'valAx')[1] ?? '');
    assert.ok(min <= Math.min(...values) && max >= Math.max(...values), JSON.stringify([values, min, max]));
  }
});

test('a spark of columns and lines on two scales keeps both value axes, unlabelled', () => {
  const spark = (chart: ChartValue) => buildChartXml(chart, { ...slot, detail: 'spark' }, 'rId1', 'ltr', {});
  // PowerPoint draws the series of a deleted second value axis on the scale of the first.
  for (const axis of all(spark(marginOver), 'valAx')) assert.ok(axis.includes('<c:delete val="0"/>') && axis.includes('<c:tickLblPos val="none"/>'), axis);
  // A spark of one scale is as before: its value axis is left out.
  assert.equal(all(spark(target), 'valAx').length, 1);
  assert.ok(all(spark(target), 'valAx')[0]?.includes('<c:delete val="1"/>'));
});

test('a line in another format than the first line\'s is left out, and the check says so', () => {
  const template = loadTemplate(pptx, manifest);
  const stores = { name: 'Stores', values: [12, 14, 15, 18], as: 'line' as const };
  const chart = { ...marginOver, series: [revenue, margin, stores] };
  const issues = validateDeck(template, deckOf(slide(chart)));
  assert.deepEqual(issues.map((issue) => [issue.code, issue.message]), [['chart-line-format', 'the line "Stores" is left out: the lines of a chart stand on one axis, in the format of the first line ("percent"), and it is in another']]);
  assert.ok(formatIssue(issues[0] as (typeof issues)[number], 'he').startsWith('הקו'));
  const xml = strFromU8(unzipSync(renderDeck(template, deckOf(slide(chart))).pptx)['ppt/charts/chart1.xml'] as Uint8Array);
  assert.ok(xml.includes('Margin') && !xml.includes('Stores'));
  // Lines of one format are all kept.
  assert.deepEqual(validateDeck(template, deckOf(slide({ ...chart, series: [revenue, margin, { ...stores, format: 'percent' }] }))), []);
  // On a free slide the chart is planned as it is drawn: the line kept stands inside the axis, not one made for the line left out.
  const small = { type: 'column', categories: years, series: [{ name: 'Revenue', values: [10, 12, 14, 16] }, { name: 'Target', values: [20, 22, 25, 30], as: 'line' }, { name: 'Share', values: [5, 6, 7, 8], as: 'line', format: 'percent' }] } as ChartValue;
  const freeDeck: DeckSpec = { version: 1, fields: { organizationDepartment: 'Riverbend' }, slides: [{ pattern: 'free', blocks: ['chart'], slots: { title: 'Rides', b1Chart: small } }] };
  const free = strFromU8(unzipSync(renderDeck(demo, freeDeck, { layout: 'adaptive' }).pptx)['ppt/charts/chart1.xml'] as Uint8Array);
  const maxes = all(free, 'valAx').map((axis) => Number(/<c:max val="([\d.-]+)"\/>/.exec(axis)?.[1]));
  assert.ok(!free.includes('Share') && maxes.length > 0 && maxes.every((max) => max >= 30), JSON.stringify(maxes));
});

test('on a free slide a combo shares no axis with a like chart beside it, nor a legend for the slide', () => {
  const plain: ChartValue = { type: 'column', categories: years, series: [{ name: 'Revenue', values: [42, 51, 58, 69] }, { name: 'Margin', values: [30, 28, 31, 35] }] };
  const max = (xml: string | undefined) => Number(/<c:max val="([\d.]+)"\/>/.exec(all(xml ?? '', 'valAx')[0] ?? '')?.[1]);
  // Two like charts share their axis; with a combo beside it, the plain chart keeps its own.
  const [, alike] = freeCharts({ b1Chart: { ...plain, series: plain.series.map((series) => ({ ...series, values: series.values.map((value) => (value ?? 0) * 3) })) }, b2Chart: plain });
  const [, apart] = freeCharts({ b1Chart: { ...target, categories: years, series: [{ name: 'Revenue', values: [120, 150, 180, 210] }, { name: 'Margin', values: [100, 110, 120, 130], as: 'line' }] }, b2Chart: plain });
  assert.ok(max(alike) > 150 && max(apart) < 100, `${max(alike)} and ${max(apart)}`);
  // A slide of charts with the same series shows one legend over them; with a combo, each chart keeps its own.
  const legends = (charts: string[]) => charts.map((xml) => xml.includes('<c:legend>'));
  assert.deepEqual(legends(freeCharts({ b1Chart: plain, b2Chart: plain })), [false, false]);
  assert.deepEqual(legends(freeCharts({ b1Chart: plain, b2Chart: { ...plain, series: [plain.series[0] as ChartValue['series'][number], { ...(plain.series[1] as ChartValue['series'][number]), as: 'line' }] } })), [true, true]);
});

// ---- The planner ---------------------------------------------------------------------------------

function scripted(...answers: unknown[]): { llm: LlmProvider; requests: JsonRequest[] } {
  const requests: JsonRequest[] = [];
  return {
    requests,
    llm: {
      async generateJson(request) {
        requests.push(request);
        return answers.shift();
      },
    },
  };
}

test('the writer may draw a series as a line, and the deck keeps it only where it makes a combo', async () => {
  const template = loadTemplate(pptx, manifest);
  const brief = { prompt: 'Revenue 420, 510, 580, 690 and margin 12.5%, 14%, 11%, 16% in 2022 to 2025; rides 120, 150, 180, 240 against a target of 140, 160, 200, 220.', language: 'en', imageDensity: 'none' as const };
  const outline = { title: 'T', slides: [{ pattern: 'chart', purpose: 'Revenue and margin' }] };
  const written = async (chart: unknown) => {
    const { llm, requests } = scripted(outline, { s1: { title: 'Revenue', chart } });
    const { deck, warnings } = await planDeck(template, brief, { llm });
    return { chart: deck.slides[0]?.slots.chart as ChartValue, warnings, requests };
  };
  const answer = { type: 'column', categories: years, format: 'number', stack: 'none' };
  const asked = await written({ ...answer, series: [{ ...revenue, as: 'column', format: 'number' }, margin] });
  // Its schema offers "as" and "format" with every series, and asks for neither.
  type Item = { properties: Record<string, { enum?: string[]; description?: string }>; required: string[] };
  const schema = (asked.requests[1]?.schema as { properties: { s1: { properties: { chart: { properties: { series: { items: Item } } } } } } }).properties.s1.properties.chart.properties.series.items;
  assert.deepEqual([schema.properties.as?.enum, schema.properties.format?.enum, schema.required], [['column', 'line'], ['number', 'percent'], ['name', 'values']]);
  assert.match(schema.properties.as?.description ?? '', /^line: in a column chart, .*margin % over revenue/);
  // "column" and a format that is the chart's are left out; a line's format of its own is kept.
  assert.deepEqual([asked.chart, asked.warnings], [marginOver, []]);
  assert.deepEqual((await written({ ...answer, categories: ['Q1', 'Q2', 'Q3', 'Q4'], series: [target.series[0], { ...target.series[1], format: 'number' }] })).chart, target);
  // A line that makes no combo is left out, with no warning sent back for it.
  const bar = await written({ ...answer, type: 'bar', series: [revenue, margin] });
  assert.deepEqual([bar.chart, bar.warnings, bar.requests.length], [{ type: 'bar', categories: years, series: [revenue, { name: 'Margin', values: margin.values }] }, [], 2]);
  const lines = await written({ ...answer, series: [{ ...revenue, as: 'line' }, margin] });
  assert.deepEqual(lines.chart.series.map((series) => Object.keys(series)), [['name', 'values'], ['name', 'values']]);
  // A slot that shows one series is offered neither.
  const one = { ...manifest, patterns: manifest.patterns.map((pattern) => (pattern.id === 'chart' ? { ...pattern, slots: pattern.slots.map((each) => (each.kind === 'chart' ? { ...each, maxSeries: 1 } : each)) } : pattern)) };
  const single = scripted(outline, { s1: { title: 'Revenue', chart: { ...answer, series: [revenue] } } });
  await planDeck(loadTemplate(pptx, one), brief, { llm: single.llm });
  assert.deepEqual(Object.keys((single.requests[1]?.schema as { properties: { s1: { properties: { chart: { properties: { series: { items: Item } } } } } } }).properties.s1.properties.chart.properties.series.items.properties), ['name', 'values']);
});

test('the combo fixture decks fit the demo template without a warning, in both directions', () => {
  const decks = JSON.parse(readFileSync(join(root, 'test', 'fixtures', 'combo-0.13.0.json'), 'utf8')) as Record<string, DeckSpec>;
  assert.deepEqual(Object.keys(decks), ['combo ltr', 'combo rtl']);
  for (const [name, deck] of Object.entries(decks)) {
    assert.deepEqual(validateDeck(demo, deck, { layout: 'adaptive' }), [], name);
    const files = unzipSync(renderDeck(demo, deck, { layout: 'adaptive' }).pptx);
    const charts = Object.keys(files).filter((part) => /^ppt\/charts\/chart\d+\.xml$/.test(part)).map((part) => strFromU8(files[part] as Uint8Array));
    assert.equal(charts.length, 5, name);
    assert.ok(charts.every((xml) => xml.includes('<c:lineChart>') && !xml.includes('<c:showVal val="1"/>')), name);
    // Two on the lines' own axis on a layout of the template and on a free slide, one stacked under its line.
    assert.equal(charts.filter((xml) => xml.includes('<c:crosses val="max"/>')).length, 3, name);
    assert.ok(charts.some((xml) => xml.includes('<c:grouping val="stacked"/>')), name);
  }
});
