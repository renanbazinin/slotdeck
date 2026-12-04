// Stacked charts, from 0.12.0: `ChartValue.stack` sets the series of a column or bar chart on each
// other (`sum`), or stacks them to 100% (`percent`). Without the field a chart is the chart it was.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { strFromU8, unzipSync } from 'fflate';
import { formatIssue, loadTemplate, planDeck, renderDeck, validateDeck } from '../src/index.ts';
import type { ChartValue, DeckSpec, JsonRequest, LlmProvider, SlideSpec, TemplateManifest } from '../src/index.ts';
import { keptGaps } from '../src/deck/numbers.ts';
import { stackEnds, stackOf, stackRefusal } from '../src/deck/spec.ts';
import { shownValue } from '../src/plan/reshape.ts';
import { parseXml, rootElement } from '../src/pptx/xml.ts';
import { chartAlt } from '../src/render/alt.ts';
import { buildChartXml, numberOn } from '../src/render/chart.ts';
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

const riders: ChartValue = {
  type: 'column',
  categories: ['2023', '2024', '2025'],
  series: [
    { name: 'Members', values: [120, 150, 180] },
    { name: 'Day passes', values: [80, 90, 60] },
    { name: 'Tourists', values: [30, 45, 4] },
  ],
};
const slide = (chart: unknown): SlideSpec => ({ pattern: 'chart', slots: { title: 'T', chart: chart as ChartValue } });
const deckOf = (...slides: SlideSpec[]): DeckSpec => ({ version: 1, slides });
const axisOf = (xml: string, name: 'catAx' | 'valAx') => new RegExp(`<c:${name}>(?:(?!</c:${name}>).)*</c:${name}>`).exec(xml)?.[0] ?? '';
const seriesOf = (xml: string): string[] => xml.match(/<c:ser>(?:(?!<\/c:ser>).)*<\/c:ser>/g) ?? [];

test('which charts stack: columns and bars of two series or more, and to 100% only with no value under nothing', () => {
  assert.equal(stackOf(riders), undefined);
  assert.equal(stackOf({ ...riders, stack: 'sum' }), 'sum');
  assert.equal(stackOf({ ...riders, type: 'bar', stack: 'percent' }), 'percent');
  assert.deepEqual(
    [stackRefusal({ ...riders, type: 'line', stack: 'sum' }), stackRefusal({ ...riders, type: 'pie', stack: 'percent' }), stackRefusal({ ...riders, series: riders.series.slice(0, 1), stack: 'sum' })],
    ['line', 'pie', 'one-series'],
  );
  const mixed: ChartValue = { ...riders, series: [riders.series[0] as ChartValue['series'][number], { name: 'Refunds', values: [-40, null, -60] }] };
  assert.equal(stackRefusal({ ...mixed, stack: 'percent' }), 'below-zero');
  // Amounts stack over nothing and under it, as PowerPoint draws them; a value that is not known adds nothing.
  assert.equal(stackOf({ ...mixed, stack: 'sum' }), 'sum');
  assert.deepEqual(stackEnds(mixed), [{ up: 120, down: -40 }, { up: 150, down: 0 }, { up: 180, down: -60 }]);
  // A value that names no stack asks for none.
  assert.equal(stackOf({ ...riders, stack: 'stacked' as 'sum' }), undefined);

  // Values that are percentages are stacked to 100% only where they make a whole in every category:
  // stacked otherwise, a part that says 50% would fill five sixths of its bar.
  const shares = (first: Array<number | null>, second: Array<number | null>): ChartValue => ({ type: 'column', categories: ['2023', '2024', '2025'], series: [{ name: 'Web', values: first }, { name: 'App', values: second }], format: 'percent', stack: 'percent' });
  assert.equal(stackRefusal(shares([30, 40, 50], [50, 20, 10])), 'not-whole');
  assert.equal(stackOf(shares([30, 40, 50], [50, 20, 10])), undefined);
  assert.equal(stackOf(shares([30, 40, 50], [70, 60, 50])), 'percent');
  // Each value may have been rounded by half a point: 33, 33 and 33 make a whole, 49 and 50 do, 48 and 50 do not.
  assert.equal(stackOf({ ...shares([33, 33, 34], [33, 34, 33]), series: [...shares([33, 33, 34], [33, 34, 33]).series, { name: 'Branch', values: [33, 33, 33] }] }), 'percent');
  assert.equal(stackOf(shares([49, 50, 50], [50, 50, 50])), 'percent');
  assert.equal(stackRefusal(shares([48, 50, 50], [50, 50, 50])), 'not-whole');
  // A category with no value known says nothing, nor does one of nothing in every value; one that knows a part of its whole is no whole.
  assert.equal(stackOf(shares([60, null, 50], [40, null, 50])), 'percent');
  assert.equal(stackOf(shares([60, 0, 50], [40, 0, 50])), 'percent');
  assert.equal(stackRefusal(shares([60, 40, 50], [40, null, 50])), 'not-whole');
  // The same values as amounts are stacked as they are, to 100% too: nothing says they are shares.
  assert.equal(stackOf({ ...shares([30, 40, 50], [50, 20, 10]), format: 'number' }), 'percent');
  assert.equal(stackOf({ ...shares([30, 40, 50], [50, 20, 10]), stack: 'sum' }), 'sum');
});

test('a stacked chart is drawn by PowerPoint\'s own grouping, and a stack to 100% has an axis of shares', () => {
  for (const type of ['column', 'bar'] as const) {
    const plain = build({ ...riders, type });
    const sum = build({ ...riders, type, stack: 'sum' });
    const percent = build({ ...riders, type, stack: 'percent' });
    assert.ok(plain.includes('<c:grouping val="clustered"/>') && !plain.includes('<c:overlap'), type);
    assert.ok(sum.includes('<c:grouping val="stacked"/>') && sum.includes('<c:gapWidth val="60"/><c:overlap val="100"/>'), type);
    assert.ok(percent.includes('<c:grouping val="percentStacked"/>') && percent.includes('<c:overlap val="100"/>'), type);
    // Bars of amounts start at nothing and end where PowerPoint ends them, as before.
    assert.ok(axisOf(sum, 'valAx').includes('<c:min val="0"/>') && !axisOf(sum, 'valAx').includes('<c:max '), type);
    // Shares run from nothing to the whole, labelled in quarters as percentages.
    const shares = axisOf(percent, 'valAx');
    assert.ok(shares.includes('<c:max val="1"/><c:min val="0"/>') && shares.includes('<c:numFmt formatCode="0%" sourceLinked="0"/>') && shares.includes('<c:majorUnit val="0.25"/>'), type);
    // The data is the data the deck gave, at 100% too: Edit Data shows the same numbers.
    assert.ok(percent.includes('<c:pt idx="0"><c:v>120</c:v></c:pt>') && percent.includes('<c:pt idx="2"><c:v>4</c:v></c:pt>'), type);
  }
  // A chart that cannot be drawn with the stack it asks for is the chart it is without it.
  assert.equal(build({ ...riders, type: 'line', stack: 'sum' }), build({ ...riders, type: 'line' }));
  const one: ChartValue = { ...riders, series: riders.series.slice(0, 1) };
  assert.equal(build({ ...one, stack: 'percent' }), build(one));
  const pie: ChartValue = { ...one, type: 'pie' };
  assert.equal(build({ ...pie, stack: 'sum' }), build(pie));
  const mixed: ChartValue = { ...riders, series: [riders.series[0] as ChartValue['series'][number], { name: 'Refunds', values: [-40, -20, -60] }] };
  assert.equal(build({ ...mixed, stack: 'percent' }), build(mixed));
  // Amounts with a value under nothing stack both ways, and their names stand at the foot of the plot.
  const both = build({ ...mixed, stack: 'sum' });
  assert.ok(both.includes('<c:grouping val="stacked"/>') && !axisOf(both, 'valAx').includes('<c:min val="0"/>') && axisOf(both, 'catAx').includes('<c:tickLblPos val="low"/>'));
});

test('the numbers of a stack stand on its parts, in a colour that reads there, and a part too short for its number has none', () => {
  // On the chart's own colours: its near-black text reads on the green and the orange, and not on the purple.
  assert.deepEqual([numberOn('00A252', '0C0C0C'), numberOn('6924E8', '0C0C0C'), numberOn('F4A259', '0C0C0C')], [undefined, 'FFFFFF', undefined]);
  // A grey that reads on a white page reads on neither a dark part nor a mid one.
  assert.deepEqual([numberOn('0E7C7B', '5C6B73'), numberOn('F4A259', '5C6B73')], ['FFFFFF', '000000']);
  // A chart that states no text colour takes its theme's, which is light on a dark template: the number is stated on every part.
  assert.deepEqual([numberOn('1B2A41', undefined), numberOn('FBE9C7', undefined), numberOn('F4A259', undefined)], ['FFFFFF', '000000', '000000']);

  const framed = build({ ...riders, stack: 'sum' }, { frame: { width: 400, height: 250 } });
  const [members, passes, tourists] = seriesOf(framed) as [string, string, string];
  for (const series of [members, passes, tourists]) assert.ok(series.includes('<c:dLblPos val="ctr"/>') && series.includes('<c:showVal val="1"/>') && !series.includes('outEnd'));
  assert.ok(!members.includes('<c:txPr>') && passes.includes('<c:txPr>') && passes.includes('<a:srgbClr val="FFFFFF"/></a:solidFill></a:defRPr>'));
  // 4 of an axis of some 300, in a plot of some 170 pt: two points of column for a number 9 pt high.
  assert.ok(tourists.includes('<c:dLbl><c:idx val="2"/><c:delete val="1"/></c:dLbl>') && !tourists.includes('<c:idx val="0"/><c:delete'));
  assert.ok(!members.includes('<c:dLbl>'));
  // The chart states no numbers for all its series: each states its own.
  assert.ok(/<\/c:ser><c:dLbls><c:delete val="1"\/><\/c:dLbls><c:gapWidth/.test(framed));
  // Where the frame is not known every part has its number.
  assert.ok(!build({ ...riders, stack: 'sum' }).includes('<c:dLbl>'));
  // At 100% a part is as long as its share of its own bar: 4 of 244.
  assert.ok(seriesOf(build({ ...riders, stack: 'percent' }, { frame: { width: 400, height: 250 } }))[2]?.includes('<c:dLbl><c:idx val="2"/><c:delete val="1"/></c:dLbl>'));
  // A value that is not known has no part and no number; a part of nothing has no number.
  const gaps = build({ ...riders, series: [riders.series[0] as ChartValue['series'][number], { name: 'Day passes', values: [80, null, 0] }], stack: 'sum' }, { frame: { width: 400, height: 250 } });
  const second = seriesOf(gaps)[1] ?? '';
  assert.ok(second.includes('<c:ptCount val="3"/><c:pt idx="0"><c:v>80</c:v></c:pt><c:pt idx="2"><c:v>0</c:v></c:pt>') && second.includes('<c:dLbl><c:idx val="2"/><c:delete val="1"/></c:dLbl>') && !second.includes('<c:idx val="1"/><c:delete'));
  // A small chart shows no numbers, stacked or not.
  assert.ok(!buildChartXml({ ...riders, stack: 'sum' }, { ...slot, detail: 'compact' }, 'rId1').includes('<c:showVal val="1"/>'));
});

test('on a chart slot, shares a stack shows keep their decimals, and a chart side by side is written as before', () => {
  const shares: ChartValue = { type: 'column', categories: ['2023', '2024', '2025'], format: 'percent', series: [{ name: 'Web', values: [55.5, 52.5, 48.5] }, { name: 'App', values: [44.5, 47.5, 51.5] }] };
  const labels = (xml: string) => /<c:ser>(?:(?!<\/c:ser>).)*?<c:dLbls>(?:(?!<\/c:dLbls>).)*?<c:numFmt formatCode="([^"]*)"/.exec(xml)?.[1];
  // Written with no decimals, 55.5% and 44.5% read 56% and 45%: one whole of 101%.
  assert.equal(labels(build({ ...shares, stack: 'percent' })), '0.0&quot;%&quot;');
  assert.ok(build({ ...shares, stack: 'sum' }).includes('<c:formatCode>0.0"%"</c:formatCode>'));
  // Whole shares, and a chart side by side, are written as they always were.
  assert.equal(labels(build({ ...shares, series: [{ name: 'Web', values: [55, 52, 48] }, { name: 'App', values: [45, 48, 52] }], stack: 'percent' })), '0&quot;%&quot;');
  assert.ok(build(shares).includes('<c:formatCode>0"%"</c:formatCode>') && !build(shares).includes('0.0'));
});

test('deck-format.md says the decimals of the parts of a stack as the chart writes them: one number of decimals for the chart', () => {
  const shares: ChartValue = { type: 'column', categories: ['2024', '2025'], format: 'percent', stack: 'percent', series: [{ name: 'Web', values: [52, 55.5] }, { name: 'App', values: [48, 44.5] }] };
  const labels = (xml: string) => [...xml.matchAll(/<c:ser>(?:(?!<\/c:ser>).)*?<c:dLbls>(?:(?!<\/c:dLbls>).)*?<c:numFmt formatCode="([^"]*)"/g)].map((found) => found[1]);
  // Beside 55.5%, a share of 52 is written 52.0%: every part of the chart has one decimal.
  assert.deepEqual(labels(build(shares)), ['0.0&quot;%&quot;', '0.0&quot;%&quot;']);
  assert.ok(readFileSync(join(root, 'docs', 'deck-format.md'), 'utf8').replace(/\s+/g, ' ').includes('beside 55.5%, a share of 52 reads 52.0%'), 'deck-format.md says how a share of 52 reads beside 55.5%');
});

test('on a chart slot, names that do not lie flat under the columns, and a legend over several lines, leave a stack without numbers where they would not fit', () => {
  const frame = { width: 504, height: 329 };
  const numbered = (xml: string) => xml.includes('<c:showVal val="1"/>');
  const chartOf = (categories: string[], names: string[], values: number[][]): ChartValue => ({ type: 'column', categories, series: names.map((name, at) => ({ name, values: values[at] as number[] })), stack: 'sum' });
  const values = [[520, 480, 550, 500, 460, 530, 490, 510], [410, 440, 380, 420, 450, 390, 430, 400], [40, 60, 80, 100, 70, 50, 90, 60]];
  // Short names under eight columns: the numbers stand on the parts.
  const quarters = ['Q1', 'Q2', 'Q3', 'Q4', 'Q5', 'Q6', 'Q7', 'Q8'];
  assert.ok(numbered(build(chartOf(quarters, ['Loans', 'Deposits', 'Fees'], values), { frame })));
  // Names of 35 characters do not lie flat side by side: PowerPoint sets them on a slant, and its plot is
  // up to half as high as counted. The chart has no numbers then, in either direction.
  const long = quarters.map((name) => `${name} housing loans and mortgages, north`);
  assert.ok(!numbered(build(chartOf(long, ['Loans', 'Deposits', 'Fees'], values), { frame })));
  assert.ok(!numbered(build(chartOf(long, ['Loans', 'Deposits', 'Fees'], values), { frame, mirrored: true }, 'rtl')));
  // Horizontal bars set their names beside them, where they take what they need: they keep their numbers.
  assert.ok(numbered(build({ ...chartOf(long.slice(0, 4), ['Loans', 'Deposits', 'Fees'], values.map((list) => list.slice(0, 4))), type: 'bar' }, { frame })));
  // A legend under the plot that runs past its frame takes a line more: a part that holds its number with
  // a legend of one line has none with a legend of three.
  const few = ['2023', '2024', '2025'];
  const five = [[520, 480, 550], [410, 440, 380], [300, 280, 260], [200, 220, 240], [89, 89, 89]];
  const short = build(chartOf(few, ['A', 'B', 'C', 'D', 'E'], five), { frame });
  const longNames = build(chartOf(few, ['Loans to private customers', 'Deposits of business clients', 'Fees and management charges', 'Credit cards and payments', 'Other income of the year'], five), { frame });
  const lastSeries = (xml: string) => seriesOf(xml)[4] ?? '';
  assert.ok(numbered(short) && !lastSeries(short).includes('<c:delete val="1"/>'), 'with a legend of one line the smallest parts keep their numbers');
  assert.ok(lastSeries(longNames).includes('<c:dLbl><c:idx val="0"/><c:delete val="1"/></c:dLbl>'), 'with a legend of three lines they are too short for them');
});

test('on a chart slot a stacked chart has numbers only where its bars are thick enough for the widest of them', () => {
  const quarters = ['Q1', 'Q2', 'Q3', 'Q4', 'Q5', 'Q6', 'Q7', 'Q8'];
  const wide = (count: number, scale: number): ChartValue => ({
    type: 'column',
    categories: quarters.slice(0, count),
    series: [
      { name: 'Loans', values: quarters.slice(0, count).map((_, at) => (1250 + at * 90) * scale) },
      { name: 'Deposits', values: quarters.slice(0, count).map((_, at) => (980 - at * 30) * scale) },
      { name: 'Fees', values: quarters.slice(0, count).map((_, at) => (450 + at * 20) * scale) },
    ],
    stack: 'sum',
  });
  // The frame of a chart slot half a slide wide. Numbers of seven digits are wider than each of eight
  // columns: written all the same, they lose their ends, white on the page past the column's edge.
  const frame = { width: 504, height: 329 };
  const numbered = (xml: string) => xml.includes('<c:showVal val="1"/>');
  assert.ok(!numbered(build(wide(8, 1000), { frame })), 'eight columns, numbers of seven digits');
  assert.ok(numbered(build(wide(8, 1), { frame })), 'eight columns, numbers of four digits');
  assert.ok(numbered(build(wide(4, 1000), { frame })), 'four columns, numbers of seven digits');
  // No column of the chart has a number then: numbers on some columns only read as if the others had none.
  assert.ok(seriesOf(build(wide(8, 1000), { frame })).every((series) => !series.includes('<c:dLbls>')));
  // A legend at the side takes its width from the columns: a chart that reads right to left holds less.
  assert.ok(numbered(build(wide(8, 100), { frame })) && !numbered(build(wide(8, 100), { frame, mirrored: true }, 'rtl')), 'eight columns, numbers of six digits');
  // Horizontal bars hold their numbers while each is as thick as its text is high.
  const many = (count: number): ChartValue => ({ type: 'bar', categories: Array.from({ length: count }, (_, at) => `Branch ${at + 1}`), series: [{ name: 'In', values: Array.from({ length: count }, () => 60) }, { name: 'Out', values: Array.from({ length: count }, () => 40) }], stack: 'sum' });
  assert.ok(numbered(build(many(8), { frame })) && !numbered(build(many(30), { frame })));
  // Where the frame is not known the chart is written with its numbers, as a chart side by side is.
  assert.ok(numbered(build(wide(8, 1000))));
});

test('a stacked chart whose place is known has no numbers where its plot is left to PowerPoint', () => {
  // A frame too small for what stands around the plot: its plot is not counted, nor how wide its bars are.
  const xml = buildChartXml({ ...riders, stack: 'sum' }, { ...slot, drawn: { width: 70, height: 40, numbers: true } }, 'rId1');
  assert.ok(xml.includes('<c:grouping val="stacked"/>') && !xml.includes('<c:showVal val="1"/>'));
  assert.ok(buildChartXml({ ...riders, stack: 'sum' }, { ...slot, drawn: { width: 400, height: 250, numbers: true } }, 'rId1').includes('<c:showVal val="1"/>'));
});

test('a stacked chart that reads right to left starts at the right, with its legend upright at the left', () => {
  const orientation = (part: string) => /<c:orientation val="(\w+)"\/>/.exec(part)?.[1];
  const position = (part: string) => /<c:axPos val="(\w)"\/>/.exec(part)?.[1];
  const hebrew: ChartValue = { ...riders, series: riders.series.map((series, at) => ({ ...series, name: ['מנויים', 'כרטיס יומי', 'תיירים'][at] as string })), stack: 'sum' };
  const columns = build(hebrew, { mirrored: true }, 'rtl');
  assert.deepEqual([orientation(axisOf(columns, 'catAx')), position(axisOf(columns, 'valAx'))], ['maxMin', 'r']);
  assert.ok(columns.includes('<c:grouping val="stacked"/>') && columns.includes('<c:legendPos val="l"/>'));
  // The number on a part is marked with the chart's language and reads left to right: set right to left, PowerPoint writes -60 as "60-".
  assert.ok(seriesOf(columns)[1]?.includes('<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr lang="he-IL">'));
  const bars = build({ ...hebrew, type: 'bar', stack: 'percent' }, { mirrored: true }, 'rtl');
  assert.deepEqual([orientation(axisOf(bars, 'catAx')), position(axisOf(bars, 'catAx')), orientation(axisOf(bars, 'valAx'))], ['maxMin', 'r', 'maxMin']);
  assert.ok(bars.includes('<c:grouping val="percentStacked"/>') && axisOf(bars, 'valAx').includes('formatCode="0%"'));
  // Left to itself it reads left to right, with its legend under it.
  assert.ok(build(hebrew, {}, 'rtl').includes('<c:legendPos val="b"/>'));
});

test('a stack a chart cannot be drawn with is told by a warning with a code, in Hebrew too, and stops no deck', () => {
  const template = loadTemplate(pptx, manifest);
  const check = (chart: unknown) => validateDeck(template, deckOf(slide(chart)));
  const told = (chart: unknown) => check(chart).map((issue) => [issue.severity, issue.slot, issue.code, issue.message]);
  assert.deepEqual(check({ ...riders, stack: 'sum' }), []);
  assert.deepEqual(check({ ...riders, type: 'bar', stack: 'percent' }), []);
  assert.deepEqual(check({ ...riders, stack: null }), []);
  assert.deepEqual(told({ ...riders, type: 'line', stack: 'sum' }), [['warning', 'chart', 'chart-stack-kind', 'only a column or a bar chart is stacked; "stack" is ignored']]);
  const one = { ...riders, series: riders.series.slice(0, 1) };
  assert.deepEqual(told({ ...one, type: 'pie', stack: 'percent' }), [['warning', 'chart', 'chart-stack-kind', 'only a column or a bar chart is stacked; "stack" is ignored']]);
  assert.deepEqual(told({ ...one, stack: 'sum' }), [['warning', 'chart', 'chart-stack-one-series', 'the chart has one series, so there is nothing to stack; "stack" is ignored']]);
  const mixed = { ...riders, series: [riders.series[0], { name: 'Refunds', values: [-40, -20, -60] }] };
  assert.deepEqual(told({ ...mixed, stack: 'percent' }), [['warning', 'chart', 'chart-stack-below-zero', 'a chart with a value below zero is not stacked to 100%; "stack" is ignored']]);
  assert.deepEqual(told({ ...mixed, stack: 'sum' }), []);
  const unequal = { type: 'column', categories: ['2023', '2024', '2025'], format: 'percent', series: [{ name: 'Web', values: [30, 40, 50] }, { name: 'App', values: [50, 20, 10] }], stack: 'percent' };
  assert.deepEqual(told(unequal), [['warning', 'chart', 'chart-stack-not-whole', 'the percentages of the chart do not add up to 100 in every category, so it is not stacked to 100%; "stack" is ignored']]);
  assert.deepEqual(told({ ...unequal, series: [unequal.series[0], { name: 'App', values: [70, 60, 50] }] }), []);
  assert.deepEqual(told({ ...riders, stack: 'stacked' }), [['warning', 'chart', 'chart-stack-unknown', 'chart stack "stacked" is not known and is ignored; use "sum" or "percent"']]);
  assert.deepEqual(check({ ...riders, stack: true })[0]?.values, { stack: 'true' });

  const hebrew = (chart: unknown) => formatIssue(check(chart)[0] as ReturnType<typeof check>[number], 'he');
  assert.equal(hebrew({ ...riders, type: 'line', stack: 'sum' }), 'רק תרשים עמודות או תרשים פסים יכול להיות מוערם, ולכן "stack" לא נלקח בחשבון');
  assert.equal(hebrew({ ...one, stack: 'sum' }), 'בתרשים יש סדרה אחת, ולכן אין מה לערום; "stack" לא נלקח בחשבון');
  assert.equal(hebrew({ ...mixed, stack: 'percent' }), 'תרשים שיש בו ערך שלילי אינו יכול להיות מוערם ל-100%, ולכן "stack" לא נלקח בחשבון');
  assert.equal(hebrew(unequal), 'האחוזים בתרשים אינם מסתכמים ל-100 בכל קטגוריה, ולכן הוא אינו יכול להיות מוערם ל-100%; "stack" לא נלקח בחשבון');
  assert.equal(hebrew({ ...riders, stack: 'stacked' }), 'הערך ⁨"stacked"⁩ של "stack" בתרשים אינו מוכר ולא נלקח בחשבון; אפשר להשתמש ב-"sum" או ב-"percent"');

  // The deck renders, and the chart is drawn side by side.
  const chartOf = (chart: unknown) => strFromU8(unzipSync(renderDeck(template, deckOf(slide(chart))).pptx)['ppt/charts/chart1.xml'] as Uint8Array);
  assert.ok(chartOf({ ...riders, type: 'line', stack: 'sum' }).includes('<c:lineChart><c:grouping val="standard"/>'));
  assert.ok(chartOf({ ...mixed, stack: 'percent' }).includes('<c:grouping val="clustered"/>'));
  assert.ok(chartOf(unequal).includes('<c:grouping val="clustered"/>') && chartOf(unequal).includes('<c:dLblPos val="outEnd"/>'));
  assert.ok(chartOf({ ...riders, stack: 'stacked' }).includes('<c:grouping val="clustered"/>'));
  // Rendered, a stacked chart knows its frame: the part too short for its number has none.
  const drawn = chartOf({ ...riders, stack: 'sum' });
  assert.ok(drawn.includes('<c:grouping val="stacked"/>') && drawn.includes('<c:dLbl><c:idx val="2"/><c:delete val="1"/></c:dLbl>'));
});

test('a stacked chart says so to a screen reader, in the language of the deck', () => {
  const pair: ChartValue = { type: 'column', categories: ['A', 'B'], series: [{ name: 'In', values: [1, 2] }, { name: 'Out', values: [3, null] }] };
  assert.equal(chartAlt({ ...pair, stack: 'sum' }), 'Stacked column chart. In: A 1, B 2. Out: A 3, B no value');
  assert.equal(chartAlt({ ...pair, type: 'bar', stack: 'percent' }), '100% stacked bar chart. In: A 1, B 2. Out: A 3, B no value');
  assert.equal(chartAlt({ ...pair, stack: 'percent' }, 'he', 'rtl'), 'תרשים עמודות מוערמות ל-100%. In: A 1, B 2. Out: A 3, B אין נתון');
  assert.equal(chartAlt({ ...pair, type: 'bar', stack: 'sum' }, 'he-IL', 'rtl'), 'תרשים פסים מוערמים. In: A 1, B 2. Out: A 3, B אין נתון');
  // A chart that is drawn side by side is named as it is drawn.
  assert.equal(chartAlt({ ...pair, type: 'line', stack: 'sum' }), 'Line chart. In: A 1, B 2. Out: A 3, B no value');
});

// ---- On a slide the software lays out itself, where the place of a chart is known ------------

const demo = loadTemplate(readFileSync(join(root, 'templates', 'demo.pptx')), JSON.parse(readFileSync(join(root, 'templates', 'demo.manifest.json'), 'utf8')) as TemplateManifest);
const freeChart = (chart: ChartValue, extra: Partial<DeckSpec> = {}): string => {
  const deck: DeckSpec = { version: 1, fields: { organizationDepartment: 'Riverbend' }, slides: [{ pattern: 'free', blocks: ['chart'], slots: { title: 'Rides', b1Chart: chart } }], ...extra };
  const { pptx: file, warnings } = renderDeck(demo, deck, { layout: 'adaptive' });
  assert.deepEqual(warnings, []);
  return strFromU8(unzipSync(file)['ppt/charts/chart1.xml'] as Uint8Array);
};
const endOf = (xml: string) => Number(/<c:max val="([\d.]+)"\/>/.exec(axisOf(xml, 'valAx'))?.[1]);

test('on a free slide the axis of a stacked chart reaches its largest total, and its numbers stand on its parts', () => {
  const plain = freeChart(riders);
  const sum = freeChart({ ...riders, stack: 'sum' });
  // The largest value is 180, the largest total 150 + 90 + 45.
  assert.ok(endOf(plain) < 285 && endOf(sum) >= 285, `${endOf(plain)} and ${endOf(sum)}`);
  assert.ok(plain.includes('<c:dLblPos val="outEnd"/>') && !sum.includes('outEnd') && sum.includes('<c:dLblPos val="ctr"/>'));
  // No room is kept over the columns for numbers that stand on them: the plot starts higher.
  const top = (xml: string) => Number(/<c:plotArea><c:layout><c:manualLayout>(?:(?!<\/c:manualLayout>).)*<c:y val="([\d.]+)"\/>/.exec(xml)?.[1]);
  assert.ok(top(sum) < top(plain), `${top(sum)} and ${top(plain)}`);

  const percent = freeChart({ ...riders, type: 'bar', stack: 'percent' });
  const shares = axisOf(percent, 'valAx');
  assert.ok(shares.includes('<c:max val="1"/><c:min val="0"/>') && shares.includes('formatCode="0%"') && /<c:majorUnit val="0\.(?:25|5)"\/>/.test(shares), shares);
  // The numbers on the parts are the values the deck gave.
  assert.ok(seriesOf(percent)[0]?.includes('<c:numFmt formatCode="#,##0" sourceLinked="0"/>'));

  // The parts of a stack are written as side by side, by their own values: 365,000 is 365K, never 0.37M,
  // though the totals are over a million.
  const income: ChartValue = { type: 'column', categories: ['North', 'South', 'East'], series: [{ name: 'Loans', values: [455000, 365000, 372000] }, { name: 'Deposits', values: [612000, 703000, 688000] }] };
  const thousands = freeChart({ ...income, stack: 'sum' });
  assert.ok(seriesOf(thousands)[0]?.includes('<c:numFmt formatCode="#,##0,&quot;K&quot;" sourceLinked="0"/>') && !thousands.includes(',,&quot;M&quot;') && endOf(thousands) >= 1067000);
  assert.ok(seriesOf(freeChart(income))[0] === undefined || !freeChart(income).includes(',,&quot;M&quot;'), 'side by side, the same');

  // Right to left: the same chart from the right, its legend upright at the left.
  const mirrored = freeChart({ ...riders, stack: 'sum' }, { direction: 'rtl', chartDirection: 'rtl', language: 'he' });
  assert.ok(mirrored.includes('<c:grouping val="stacked"/>') && mirrored.includes('<c:legendPos val="l"/>') && /<c:catAx>(?:(?!<\/c:catAx>).)*<c:orientation val="maxMin"\/>/.test(mirrored));
});

test('on a free slide a stacked chart has numbers only where its columns, as thick as they are drawn, hold the widest of them', () => {
  // Few columns are drawn narrower than their place: a column takes at most 11% of the plot's width.
  const long = (categories: string[]): ChartValue => ({
    type: 'column',
    categories,
    series: [
      { name: 'Loans', values: categories.map((_, at) => 123456.78 + at * 11111.11) },
      { name: 'Deposits', values: categories.map((_, at) => 98765.43 - at * 2222.22) },
    ],
    stack: 'sum',
  });
  const chartsOf = (...charts: ChartValue[]): string[] => {
    const deck: DeckSpec = { version: 1, fields: { organizationDepartment: 'Riverbend' }, slides: [{ pattern: 'free', blocks: charts.map(() => 'chart' as const), slots: { title: 'Income', ...Object.fromEntries(charts.map((chart, at) => [`b${at + 1}Chart`, chart])) } }] };
    const files = unzipSync(renderDeck(demo, deck, { layout: 'adaptive' }).pptx);
    return charts.map((_, at) => strFromU8(files[`ppt/charts/chart${at + 1}.xml`] as Uint8Array));
  };
  const numbered = (xml: string) => xml.includes('<c:showVal val="1"/>');
  // Alone on its slide a chart of two columns holds "123,456.78" on each of them.
  const [alone] = chartsOf(long(['2024', '2025'])) as [string];
  assert.ok(numbered(alone) && alone.includes('<c:gapWidth val="300"/>'));
  // Two such charts side by side are half as wide, and their columns with them: the numbers would
  // lose their ends past the columns' edges, so neither chart has any, and both keep their axis.
  for (const xml of chartsOf(long(['2024', '2025']), long(['2023', '2024', '2025']))) {
    assert.ok(!numbered(xml) && axisOf(xml, 'valAx').includes('<c:delete val="0"/>'));
  }
  // Short numbers stay on the same columns.
  const short: ChartValue = { ...long(['2024', '2025']), series: [{ name: 'Loans', values: [42, 58] }, { name: 'Deposits', values: [21, 44] }] };
  for (const xml of chartsOf(short, short)) assert.ok(numbered(xml));
});

test('on a free slide that reads right to left, a stack has numbers only where its columns, beside a legend at the side, hold them', () => {
  const years = ['2020', '2021', '2022', '2023', '2024', '2025'];
  const names = ['מנויים ומנויים שנתיים', 'כרטיסים בודדים'];
  const chart: ChartValue = { type: 'column', categories: years, series: names.map((name, index) => ({ name, values: years.map((_, at) => 60900 + index * 6090 + at * 5481) })), stack: 'sum' };
  const chartIn = (rtl: boolean): string => {
    const deck: DeckSpec = {
      version: 1,
      fields: { organizationDepartment: 'Riverbend' },
      ...(rtl ? { direction: 'rtl' as const, chartDirection: 'rtl' as const, language: 'he' } : {}),
      slides: [{ pattern: 'free', blocks: ['chart', 'list'], slots: { title: 'Rides', b1Chart: chart, b2Items: ['Growth every year', 'Subscriptions lead'] } }],
    };
    return strFromU8(unzipSync(renderDeck(demo, deck, { layout: 'adaptive' }).pptx)['ppt/charts/chart1.xml'] as Uint8Array);
  };
  // Left to right the legend is under the plot, and "60,900" fits its column.
  assert.ok(chartIn(false).includes('<c:showVal val="1"/>'));
  // Right to left the legend stands at the side and takes its width from the columns: "60,900" would lose its ends.
  const mirrored = chartIn(true);
  assert.ok(mirrored.includes('<c:legendPos val="l"/>') && !mirrored.includes('<c:showVal val="1"/>'));
});

test('two charts stacked to 100% on one slide write their numbers each by its own values', () => {
  const regions = ['North', 'Centre', 'South'];
  const large: ChartValue = { type: 'column', categories: regions, series: [{ name: 'Web', values: [1250000, 2300000, 1800000] }, { name: 'App', values: [3100000, 2800000, 2400000] }], stack: 'percent' };
  const small: ChartValue = { type: 'column', categories: regions, series: [{ name: 'Web', values: [30, 45, 60] }, { name: 'App', values: [70, 55, 40] }], stack: 'percent' };
  const deck: DeckSpec = { version: 1, fields: { organizationDepartment: 'Riverbend' }, slides: [{ pattern: 'free', blocks: ['chart', 'chart'], slots: { title: 'Shares', b1Chart: large, b2Chart: small } }] };
  const files = unzipSync(renderDeck(demo, deck, { layout: 'adaptive' }).pptx);
  const [first, second] = [1, 2].map((at) => strFromU8(files[`ppt/charts/chart${at}.xml`] as Uint8Array)) as [string, string];
  // Beside a chart in millions, 30 is 30, not 0.000M.
  assert.ok(seriesOf(first)[0]?.includes(',,&quot;M&quot;'));
  assert.ok(seriesOf(second)[0]?.includes('<c:numFmt formatCode="#,##0" sourceLinked="0"/>') && !second.includes(',,&quot;M&quot;'));
});

test('small stacked charts keep their value axis, which says their totals, and show no numbers', () => {
  const four = Array.from({ length: 4 }, (_, at): ChartValue => ({ ...riders, series: riders.series.slice(0, 2), type: at % 2 ? 'bar' : 'column', stack: at < 2 ? 'sum' : 'percent' }));
  const deck: DeckSpec = { version: 1, fields: { organizationDepartment: 'Riverbend' }, slides: [{ pattern: 'free', blocks: ['chart', 'chart', 'chart', 'chart'], slots: { title: 'Rides', ...Object.fromEntries(four.map((chart, at) => [`b${at + 1}Chart`, chart])) } }] };
  const { pptx: file, warnings } = renderDeck(demo, deck, { layout: 'adaptive' });
  assert.deepEqual(warnings, []);
  for (const number of [1, 2, 3, 4]) {
    const xml = strFromU8(unzipSync(file)[`ppt/charts/chart${number}.xml`] as Uint8Array);
    assert.ok(/Stacked"\/>|stacked"\/>/.test(xml) && !xml.includes('<c:showVal val="1"/>'), `chart ${number}`);
    assert.ok(axisOf(xml, 'valAx').includes('<c:delete val="0"/>') && axisOf(xml, 'valAx').includes('<c:majorUnit '), `chart ${number} has its axis`);
  }
});

test('four small charts in a row that read right to left are the row left to right mirrored, and a legend of their own stands clear of the labels beside it', () => {
  const years = ['2023', '2024', '2025'];
  const charts = (names: string[][]): ChartValue[] => names.map((pair, at) => ({ type: 'column', categories: years, series: pair.map((name, k) => ({ name, values: [40 + 5 * at + k, 55 + k, 70 - k] })), stack: 'sum' }));
  /** Each chart of the slide, with the width of its frame in points and the size of its text. */
  const drawn = (list: ChartValue[], rtl: boolean) => {
    const deck: DeckSpec = {
      version: 1,
      fields: { organizationDepartment: 'Riverbend' },
      ...(rtl ? { direction: 'rtl' as const, chartDirection: 'rtl' as const, language: 'he' } : {}),
      slides: [{ pattern: 'free', blocks: ['chart', 'chart', 'chart', 'chart'], arrange: { columns: 4 }, slots: { title: 'Accounts', ...Object.fromEntries(list.map((chart, at) => [`b${at + 1}Chart`, chart])) } }],
    };
    const { pptx: file, warnings } = renderDeck(demo, deck, { layout: 'adaptive' });
    assert.deepEqual(warnings, []);
    const parts = unzipSync(file);
    const slideXml = strFromU8(parts['ppt/slides/slide1.xml'] as Uint8Array);
    const rels = strFromU8(parts['ppt/slides/_rels/slide1.xml.rels'] as Uint8Array);
    const widths = new Map([...slideXml.matchAll(/<p:graphicFrame\b(?:(?!<\/p:graphicFrame>).)*?<a:ext cx="(\d+)"(?:(?!<\/p:graphicFrame>).)*?r:id="(\w+)"/g)].map((found) => [new RegExp(`Id="${found[2]}"[^>]*Target="../charts/(chart\\d+).xml"`).exec(rels)?.[1], Number(found[1]) / 12700]));
    return list.map((_, at) => {
      const xml = strFromU8(parts[`ppt/charts/chart${at + 1}.xml`] as Uint8Array);
      const of = (name: string) => Number(new RegExp(`<c:plotArea><c:layout><c:manualLayout>(?:(?!</c:manualLayout>).)*<c:${name} val="([\\d.]+)"/>`).exec(xml)?.[1]);
      const legend = /<c:legend><c:legendPos val="l"\/><c:layout><c:manualLayout><c:xMode val="edge"\/><c:yMode val="edge"\/><c:x val="([\d.]+)"\//.exec(xml)?.[1];
      return { plot: { x: of('x'), w: of('w') }, legend: legend === undefined ? undefined : Number(legend), width: widths.get(`chart${at + 1}`) ?? 0, size: Number(/<\/c:chart><c:spPr>.*?<a:defRPr sz="(\d+)"/.exec(xml)?.[1]) / 100 };
    });
  };
  // With one legend for the slide each chart has none: right to left its value labels face the plot of the chart beside it, as left to right.
  const alike = charts(Array.from({ length: 4 }, () => ['App', 'Branch']));
  const [ltr, rtl] = [drawn(alike, false), drawn(alike, true)];
  for (const [at, chart] of rtl.entries()) {
    const plain = ltr[at] as (typeof ltr)[number];
    assert.ok(chart.legend === undefined && Math.abs(chart.plot.x - (1 - plain.plot.x - plain.plot.w)) < 2e-3 && Math.abs(chart.plot.w - plain.plot.w) < 2e-3, JSON.stringify([plain, chart]));
  }
  // Each with a legend of its own, the legend stands at the frame's left edge, where the chart to its left
  // has its value labels: a size of its text and a fifth from it. Each plot is still counted.
  for (const chart of drawn(charts([['App', 'Branch'], ['Web', 'Desk'], ['Loans', 'Deposits'], ['Fees', 'Interest']]), true)) {
    assert.ok(chart.width > 150 && chart.size > 0 && chart.plot.w >= 0.3, JSON.stringify(chart));
    assert.ok(chart.legend !== undefined && chart.legend * chart.width >= 1.2 * chart.size - 0.05, JSON.stringify(chart));
  }
});

// ---- A model is asked whether a chart is stacked, and what it says is kept where it can be drawn --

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

test('the writer is asked for a stack, with "none" for a chart side by side, and the deck keeps what can be drawn', async () => {
  const template = loadTemplate(pptx, manifest);
  const brief = { prompt: 'Members 120, 150, 180; day passes 80, 90, 60; tourists 30, 45, 4, in 2023 to 2025.', language: 'en', imageDensity: 'none' as const };
  const outline = { title: 'T', slides: [{ pattern: 'chart', purpose: 'Rides by kind of rider' }] };
  const written = async (chart: unknown) => {
    const { llm, requests } = scripted(outline, { s1: { title: 'Rides', chart } });
    const { deck, warnings } = await planDeck(template, brief, { llm });
    return { chart: deck.slides[0]?.slots.chart as ChartValue, warnings, requests };
  };
  const { format: _format, ...asked } = { ...riders, format: 'number' };
  const sum = await written({ ...asked, format: 'number', stack: 'sum' });
  const schema = (sum.requests[1]?.schema as { properties: { s1: { properties: { chart: { properties: Record<string, { enum?: string[]; description?: string }>; required: string[] } } } } }).properties.s1.properties.chart;
  assert.deepEqual(schema.properties.stack?.enum, ['none', 'sum', 'percent']);
  assert.match(schema.properties.stack?.description ?? '', /^For a column or bar chart of two series or more\. none: .* sum: .* percent: stacked to 100%/);
  assert.ok(schema.required.includes('stack'));
  assert.deepEqual(sum.chart, { ...riders, stack: 'sum' });
  assert.deepEqual(sum.warnings, []);
  // Percentages are stacked to 100% where they make a whole, and left side by side where they do not.
  const split = { type: 'column', categories: ['2023', '2024'], series: [{ name: 'Web', values: [60, 45] }, { name: 'App', values: [40, 55] }] };
  assert.deepEqual((await written({ ...split, format: 'percent', stack: 'percent' })).chart, { ...split, format: 'percent', stack: 'percent' });
  // A stack its values refuse is kept in the deck: the writer is asked again, with the reason, and where
  // the answer stays as it was the deck is told, and the chart is drawn side by side.
  const apartChart = { ...split, series: [split.series[0], { name: 'App', values: [20, 30] }], format: 'percent', stack: 'percent' };
  const twice = scripted(outline, { s1: { title: 'Rides', chart: apartChart } }, { s1: { title: 'Rides', chart: apartChart } }, { s1: { title: 'Rides', chart: apartChart } });
  const apart = await planDeck(template, { ...brief, prompt: 'Web 60% and 45%, app 20% and 30%, in 2023 and 2024.' }, { llm: twice.llm });
  assert.deepEqual((apart.deck.slides[0]?.slots.chart as ChartValue).stack, 'percent');
  assert.match(twice.requests[2]?.prompt ?? '', /the percentages of the chart do not add up to 100 in every category/);
  assert.deepEqual(apart.warnings.filter((issue) => issue.code?.startsWith('chart-stack')).map((issue) => issue.code), ['chart-stack-not-whole']);
  // A writer that corrects the shares has the stack it asked for.
  const mended = scripted(outline, { s1: { title: 'Rides', chart: apartChart } }, { s1: { title: 'Rides', chart: { ...apartChart, series: [split.series[0], { name: 'App', values: [40, 55] }] } } });
  const fixed = await planDeck(template, { ...brief, prompt: 'Web 60% and 45%, app 40% and 55%, in 2023 and 2024.' }, { llm: mended.llm });
  assert.deepEqual([(fixed.deck.slides[0]?.slots.chart as ChartValue).stack, fixed.warnings.filter((issue) => issue.code?.startsWith('chart-stack'))], ['percent', []]);
  // "none", and anything that names no stack, is a chart without the field.
  assert.deepEqual((await written({ ...asked, format: 'number', stack: 'none' })).chart, riders);
  assert.deepEqual((await written({ ...asked, format: 'number' })).chart, riders);
  // Asked of a line it is left out, and no warning is sent back for it.
  const line = await written({ ...asked, type: 'line', format: 'number', stack: 'sum' });
  assert.deepEqual([line.chart, line.warnings, line.requests.length], [{ ...riders, type: 'line' }, [], 2]);
});

test('the stacked fixture decks fit the demo template without a warning, in both directions', () => {
  const decks = JSON.parse(readFileSync(join(root, 'test', 'fixtures', 'stacked-0.12.0.json'), 'utf8')) as Record<string, DeckSpec>;
  assert.deepEqual(Object.keys(decks), ['stacked ltr', 'stacked rtl']);
  for (const [name, deck] of Object.entries(decks)) {
    assert.deepEqual(validateDeck(demo, deck, { layout: 'adaptive' }), [], name);
    const files = unzipSync(renderDeck(demo, deck, { layout: 'adaptive' }).pptx);
    const charts = Object.keys(files).filter((part) => /^ppt\/charts\/chart\d+\.xml$/.test(part)).map((part) => strFromU8(files[part] as Uint8Array));
    assert.equal(charts.length, 6, name);
    // Both kinds, as columns and as bars, on a layout of the template and on slides the software lays out.
    for (const kind of ['<c:barDir val="col"/><c:grouping val="stacked"/>', '<c:barDir val="bar"/><c:grouping val="stacked"/>', '<c:barDir val="col"/><c:grouping val="percentStacked"/>', '<c:barDir val="bar"/><c:grouping val="percentStacked"/>']) {
      assert.ok(charts.some((xml) => xml.includes(kind)), `${name}: ${kind}`);
    }
    const mirrored = charts.filter((xml) => /<c:catAx>(?:(?!<\/c:catAx>).)*<c:axPos val="r"\/>|<c:valAx>(?:(?!<\/c:valAx>).)*<c:axPos val="r"\/>/.test(xml)).length;
    assert.equal(mirrored, name === 'stacked rtl' ? 6 : 0, name);
  }
});

test('a change shows a chart with its stack, and keeps a stack to 100% that the values put back draw', () => {
  // A chart is shown to a writer with its stack, "none" for one side by side: without it a model decides anew.
  assert.deepEqual(shownValue({ ...riders, stack: 'sum' }), { ...riders, stack: 'sum' });
  assert.deepEqual(shownValue(riders), { ...riders, stack: 'none' });
  // A writer given numbers only answers 0 where a value was not known. The category of nothing says
  // nothing about a whole, and the gaps put back after the change leave the stack as it was.
  const before: SlideSpec = slide({ type: 'column', categories: ['2023', '2024', '2025'], format: 'percent', series: [{ name: 'Web', values: [60, null, 55] }, { name: 'App', values: [40, null, 45] }], stack: 'percent' });
  const written: SlideSpec = slide({ type: 'column', categories: ['2023', '2024', '2025'], format: 'percent', series: [{ name: 'Web', values: [60, 0, 55] }, { name: 'App', values: [40, 0, 45] }], stack: 'percent' });
  assert.equal(stackRefusal(written.slots.chart as ChartValue), undefined);
  const after = keptGaps(before, written, new Set([60, 40, 55, 45]));
  assert.deepEqual((after.slots.chart as ChartValue).series.map((series) => series.values), [[60, null, 55], [40, null, 45]]);
  assert.equal(stackOf(after.slots.chart as ChartValue), 'percent');
});
