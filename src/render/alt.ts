// The alternative text of what the renderer draws itself: what a screen reader says of a chart
// or a table, in the deck's language.
import { columnsOf, comboOf, stackOf } from '../deck/spec.ts';
import type { ChartType, ChartValue, TableValue } from '../deck/spec.ts';
import type { Direction } from '../template/manifest.ts';

/** The words of an alternative text, in English and in Hebrew. */
const WORDS = {
  en: {
    chart: { column: 'Column chart', bar: 'Bar chart', line: 'Line chart', pie: 'Pie chart' } satisfies Record<ChartType, string>,
    stacked: { sum: { column: 'Stacked column chart', bar: 'Stacked bar chart' }, percent: { column: '100% stacked column chart', bar: '100% stacked bar chart' } },
    combo: 'Column and line chart',
    of: (kind: string, name: string) => `${kind} of ${name}`,
    missing: 'no value',
    table: 'Table',
    rows: (count: number) => (count === 1 ? '1 row' : `${count} rows`),
    continued: '(cont.)',
  },
  he: {
    chart: { column: 'תרשים עמודות', bar: 'תרשים פסים', line: 'תרשים קו', pie: 'תרשים עוגה' } satisfies Record<ChartType, string>,
    stacked: { sum: { column: 'תרשים עמודות מוערמות', bar: 'תרשים פסים מוערמים' }, percent: { column: 'תרשים עמודות מוערמות ל-100%', bar: 'תרשים פסים מוערמים ל-100%' } },
    combo: 'תרשים עמודות וקו',
    of: (kind: string, name: string) => `${kind} של ${name}`,
    missing: 'אין נתון',
    table: 'טבלה',
    rows: (count: number) => (count === 1 ? 'שורה אחת' : `${count} שורות`),
    continued: '(המשך)',
  },
};

/** The words for a deck: Hebrew for a deck in Hebrew that reads right to left, and English for any other. */
const wordsFor = (language: string | undefined, direction: Direction | undefined) => (direction === 'rtl' && /^(he|iw)([-_]|$)/i.test((language ?? '').trim()) ? WORDS.he : WORDS.en);

/** What the title of a slide that carries on a table from the slide before says after it: "(cont.)", or "(המשך)" in a Hebrew deck. From 0.14.0. */
export const continuedWord = (language: string | undefined, direction: Direction | undefined): string => wordsFor(language, direction).continued;

/**
 * What a chart shows, for a screen reader: its kind, and every series with its value at each
 * category, as "Column chart of Adoptions: Q1 62, Q2 74, Q3 95". A chart of several series names
 * each before its values. A value that is not known is said so. A chart that is drawn stacked
 * says so in its kind ("Stacked column chart", "100% stacked bar chart"), from 0.12.0, and so
 * does a chart of columns and lines ("Column and line chart"), from 0.13.0: a line shown in a
 * format of its own says its values so.
 */
export function chartAlt(chart: ChartValue, language?: string, direction?: Direction): string {
  const words = wordsFor(language, direction);
  const combo = comboOf(chart);
  const stack = stackOf(columnsOf(chart));
  const kind = combo ? words.combo : ((stack && (chart.type === 'column' || chart.type === 'bar') ? words.stacked[stack][chart.type] : words.chart[chart.type]) ?? words.chart.column);
  const valuesOf = (values: ReadonlyArray<number | null>, at = -1) => {
    const unit = (combo?.lines.includes(at) ? (chart.series[at]?.format ?? chart.format) : chart.format) === 'percent' ? '%' : '';
    return chart.categories.map((category, index) => {
      const value = values[index];
      return `${category} ${value === null || value === undefined ? words.missing : `${value}${unit}`}`;
    });
  };
  const [only] = chart.series;
  if (chart.series.length === 1 && only) return `${only.name ? words.of(kind, only.name) : kind}: ${valuesOf(only.values).join(', ')}`;
  return [kind, ...chart.series.map((series, at) => `${series.name ? `${series.name}: ` : ''}${valuesOf(series.values, at).join(', ')}`)].join('. ');
}

/** What a table holds, for a screen reader: its headings and how many rows it has, as "Table: Name, Region, Sales; 5 rows". */
export function tableAlt(table: TableValue, language?: string, direction?: Direction): string {
  const words = wordsFor(language, direction);
  const header = table.header.filter((cell) => cell.trim() !== '').join(', ');
  return `${words.table}${header ? `: ${header}` : ''}; ${words.rows(table.rows.length)}`;
}
