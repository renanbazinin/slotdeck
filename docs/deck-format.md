# Deck format

A deck is a JSON object of type `DeckSpec`. It describes one presentation and contains no binary data.

```ts
import type { DeckSpec, SlideSpec, SlotValue, ImageRef, TableValue, ChartValue } from 'slotdeck';
```

## Complete example

```json
{
  "version": 1,
  "title": "A year of Riverbend Bike Share",
  "language": "en",
  "direction": "ltr",
  "fields": { "organizationDepartment": "Riverbend Bike Share  |  Season review" },
  "slides": [
    {
      "pattern": "cover",
      "slots": { "title": "A year of Riverbend Bike Share", "subtitle": "What the 2025 season taught us" }
    },
    {
      "pattern": "text-and-photo",
      "slots": {
        "title": "Bikes became part of the daily commute",
        "body": ["Most rides used to be weekend outings.", "This year the busiest hour is eight on a weekday morning."],
        "photo": { "asset": "photo-commute", "alt": "A commuter on a river path" }
      }
    },
    {
      "pattern": "icon-cards",
      "items": 3,
      "slots": {
        "title": "Three changes for next season",
        "card1Icon": { "asset": "clock" },
        "card1Heading": "Longer hours",
        "card1Text": "Bikes unlock from five in the morning.",
        "card2Icon": { "asset": "shield" },
        "card2Heading": "Safer docks",
        "card2Text": "Every station gets lighting and a camera.",
        "card3Icon": { "asset": "people" },
        "card3Heading": "Group passes",
        "card3Text": "One pass for up to five riders."
      }
    },
    {
      "pattern": "table",
      "slots": {
        "title": "The busiest stations",
        "table": {
          "header": ["Station", "Docks", "Rides a day"],
          "rows": [["Tram Square", "24", "410"], ["River Gate", "18", "365"]]
        }
      }
    },
    {
      "pattern": "chart-native",
      "slots": {
        "title": "Rides grew through the summer",
        "chart": {
          "type": "column",
          "categories": ["Apr-May", "Jun-Jul", "Aug-Sep"],
          "series": [
            { "name": "2024", "values": [5, 9, 11] },
            { "name": "2025", "values": [7, 15, 19] }
          ]
        },
        "chartDescription": "Rides in thousands for each part of the season."
      }
    },
    { "pattern": "closing", "slots": { "title": "Thank you" } }
  ]
}
```

The pattern ids and slot names in this example come from the demo template's manifest. Yours come from your own
manifest.

## `DeckSpec`

| Field | Type | Required | Meaning |
| --- | --- | --- | --- |
| `version` | `1` | yes | Always the number 1. |
| `slides` | `SlideSpec[]` | yes | The slides in order. Must not be empty. |
| `title` | string | no | A name for the deck. Not placed on any slide by itself. |
| `brief` | string | no | The request the deck was written from. `editDeck` uses it as background. |
| `language` | string | no | BCP 47 tag of the deck's text, such as `en` or `he`. |
| `direction` | `"ltr"` or `"rtl"` | no | Reading direction. Defaults to the template's. See [languages.md](languages.md). |
| `chartDirection` | `"ltr"` or `"rtl"` | no | The direction the deck's charts read. `rtl` puts the first category of columns and lines on the right, with their value axis, and grows horizontal bars from the right. Left out, the manifest's `chartDirection` for a deck that reads right to left, and left to right otherwise. A pie is drawn as it is. See "Charts that read right to left" in [languages.md](languages.md). From 0.7.0. |
| `fields` | object of strings | no | Values shared by every slide, by field name. See "Deck fields" below. |
| `textScale` | number | no | Size of body text as a factor on the template's: `1` as designed, `1.25` large, `1.5` extra large. See [layout-freedom.md](layout-freedom.md). From 0.6.0 a value that is no number, or one outside 0.1 to 300, is an error. `null` is read as not set, and a number written as text, such as `"1.25"`, as that number. A size that this factor times the manifest's `textScale` takes past 4000 pt or under 1 pt, which PowerPoint does not open, is written as 4000 pt or 1 pt. |
| `layouts` | `PatternDesign[]` | no | Layouts made for this deck (see "New layouts for a deck" in [generating.md](generating.md)). Slides use them by their `id`, like the template's patterns. |
| `colors` | `DeckColors` | no | Colours in place of the template's, for every slide: `{ "accent": "1565C0" }`. See [colors.md](colors.md). |
| `patterns` | string[] | no | The only patterns the deck was asked to use, by id. A wish the planner keeps to when the deck is changed later; rendering and validation do not look at it. See "Asking for a kind of slide" in [generating.md](generating.md). |
| `document` | string | no | The document the deck was made from (`Brief.document`), word for word. A later change draws on it; rendering and validation do not look at it. See "Making a deck from a document" in [generating.md](generating.md). |
| `documentLanguage` | string | no | BCP 47 tag of the language the document is written in, as the planner read it. A change sets the document's text into a slide by code only where this is the deck's language. |

A deck without `colors`, `patterns` and free slides renders to the same bytes as before 0.6.0, unless that file did not open in PowerPoint.

## `SlideSpec`

| Field | Type | Required | Meaning |
| --- | --- | --- | --- |
| `pattern` | string | yes | The `id` of a pattern in the manifest, or `"free"` for a free slide. |
| `slots` | object | yes | Slot name to value. |
| `items` | integer | no | Only for a pattern with a row or grid of items: how many items this slide has. Defaults to the number drawn on the template slide. Must be within the pattern's range. |
| `colors` | `DeckColors` | no | Colours for this slide alone, in place of the deck's. See [colors.md](colors.md). |
| `blocks` | array of kinds | no | Makes the slide a free slide: one the software lays out itself from these blocks, such as `["chart", "chart", "note"]`. With it go `arrange` and `base`. See "Free slides" below. |
| `arrange` | `{ columns?, lead?, dense?, tone?, grow? }` | no | A free slide only: wishes about how its blocks are set out. `dense: true`, set by the planner, marks a long text a person asked to have whole: where it is too long for the template's size it is set smaller, down to the least size that reads. See "A long text a person asked for" in [free-slides.md](free-slides.md). |
| `base` | string | no | A free slide only: the id of the pattern whose frame it stands on. Left out, the template's usual one. |
| `passages` | integer[] | no | A deck made from a document: the passages of it this slide carries, by number from 1, as `documentPassages` numbers them. Rendering does not read it. |
| `headings` | string[] | no | A deck made from a document: the headings of the document that stand in the slide's text as paragraphs of their own, word for word, in the order of the text. Each is set in bold at the head of the paragraph under it (run in), an em space opening the paragraph's text, or on a line of its own over a list item, a table row or another heading, over a paragraph it would turn the other way, or where it is too long to run in. Set by the planner; a paragraph no entry names is plain text, and a value that is not a list of strings names none (from 0.6.6). |

## Slot values

The value depends on the slot's kind in the manifest.

### Text slot

A string, or an array of strings with one entry per paragraph.

```json
"title": "Deliveries are faster"
"body": ["First paragraph.", "Second paragraph."]
"body": "First paragraph.\nSecond paragraph."
```

- A newline inside a string starts a new paragraph, so the last two lines above mean the same.
- Empty paragraphs are dropped.
- Each paragraph takes its formatting (font, size, colour, bullet) from the template paragraph in the same
  position. When there are more paragraphs than the template slot has, the last template paragraph's formatting
  is reused. This is how a bulleted list works: the template shape has bulleted paragraphs, and the deck gives
  one string per bullet.
- Do not put bullet characters, numbering or Markdown in the text. The text is used literally, with one
  exception from 0.8.0: a strong phrase (see below).
- Limits: `maxChars` counts all characters of all paragraphs together; `maxParagraphs` counts paragraphs. Both
  are soft (a warning, not an error).

#### Strong phrases

From 0.8.0 a phrase between two pairs of asterisks is set in bold:

```json
"body": ["**Faster unlock:** the app opens a dock in 2 seconds.", "Monthly passes grew **34%** over the year."]
```

- The phrase is a run of its own in the paragraph, bold, and otherwise set as the paragraph is. Its language and
  direction are the paragraph's, in a right-to-left paragraph too.
- The marks are no part of the text. `maxChars`, every budget a writer is told and every check count what the
  slide shows: the first paragraph above is 49 characters.
- No space stands inside the marks: `**34%**`, not `** 34% **`. Asterisks that are no such pair stay as they are
  written: `Price**`, `2 ** 3 = 8`, `a * b`.
- On a free slide a strong phrase with a number in it also takes the template's accent, the colour of its big
  numbers, in running text, lists and the text of cards, where that colour reads on the slide and on its cards.
  On a slide of a layout it is bold and no more: what a text stands on there is the template's to know.
- In a cell of a table, a label of a chart and the alternative text of a picture nothing is bold: the marks are
  taken off and the words stay.
- A style that is bold already (most titles and headings) shows no difference.
- A writer is told of the mark unless an app sets `emphasis: false` (see [generating.md](generating.md)).

### Image slot

An `ImageRef`:

```json
"photo": { "asset": "photo-commute", "alt": "A commuter on a river path" }
```

| Field | Type | Required | Meaning |
| --- | --- | --- | --- |
| `asset` | string | yes | The id of the picture. The bytes are passed to `renderDeck` in `options.assets` under this id. |
| `alt` | string | no | Alternative text for screen readers, stored on the picture. From 0.7.0 an icon without it is marked as decoration (Office's "Mark as decorative"), so that a screen reader passes over it instead of reading out an unnamed picture. |
| `prompt` | string | no | A description the picture can be generated from. Written by the planner for photos; lets the picture be made again later. |

How the picture is placed depends on the slot (`fit` in the manifest):

- `cover` (the default for photos): the picture fills the frame and is cropped at the edges, keeping its
  proportions. The frame's shape (rounded corners, a circle) is kept.
- `contain` (the default for icons and graphics): the whole picture is shown, centred, inside the frame's
  area, keeping its proportions.

Supported formats are PNG, JPEG and GIF.

### Table slot

A `TableValue`:

```json
"table": { "header": ["Station", "Docks"], "rows": [["Tram Square", "24"], ["River Gate", "18"]] }
```

- `header` sets the number of columns. Every row must have exactly that many cells, or the deck is invalid.
- Cells are strings. Numbers must be written as strings (`"24"`).
- The template table's first row supplies the header style and its following rows supply the body styles in
  turn (so banding is kept). Columns share the table's width equally.
- A template table with merged cells is read by what it shows (from 0.10.2; as below from 0.11.0), and the
  table that is built has none merged. Each cell that a merged area covered is built as the cell that covers
  it. A row that is one merged cell among the body rows, such as the heading of a group, is passed over. One
  merged cell at the top is the header itself unless the row under it is a row of headings: then it is a title
  over the table, and the row under it supplies the header style. A header two rows deep supplies its last row.
- Limits (`maxColumns`, `maxRows`, `maxCellChars`) are soft. A table longer than its slide holds can go on over
  the slides after it (see "Long tables" below).
- From 0.7.0 the table's frame carries alternative text that says its headings and how many rows it has, such as
  "Table: Station, Docks; 2 rows", in Hebrew for a deck in Hebrew that reads right to left.

#### Long tables

From 0.14.0 a table longer than its slide holds can go on over the slides after it. The slides are made by
code, never by the model, and only where an app asks for them:

- `continueTables(template, deck)` returns the deck with each such table set over more slides.
- The planner does it with `continueTables: true` (`planDeck`, `writeDeck`, `planEdit`, `generateDeck`,
  `editDeck`, and the chat tools' option of the same name). The writer is then asked for every row, up to 40
  (`MOST_TABLE_ROWS`), and a longer table goes back to be written shorter.

The slides are slides of the deck like any other: a deck that is stored, rendered and changed later has them,
and `renderDeck` draws one slide for each `SlideSpec`, as it always has.

- **How the rows go.** A layout's slide holds the rows of its table slot's `maxRows`. A free slide whose one
  part is the table holds the rows such a slide reads well with, which is 14 alone on the demo template. The
  rows are shared out as evenly as they go over as few slides as hold them: 10 rows of 4 a slide are 4, 3 and 3.
- **What each slide has.** The table's header row stands on each slide, and the title of each later slide ends
  in "(cont.)", or "(המשך)" in a deck in Hebrew read from the right. Every other slot is the slide's own, on each
  of them: a footnote, a source or a caption stands under every part of the table. The passages of a document
  that the slide carries stay on its first slide.
- **What stays as it is.** A table within its rows, a slide with two tables, a free slide with other parts beside
  its table, and every deck made without the option. Such a free slide sets its text smaller, as before.
- **How the planner says it.** With the option, the planner's warnings say `table-continued` on the table's
  first slide: "the table's 12 rows go on over 3 slides, this one and the next 2, with its header on each".
  What it says of the slides after it is said of the slides they are now.
- **Slide counts.** Such slides come on top of a number of slides that was asked for: a deck of 8 slides asked
  for, with a table of 12 rows on a slide that holds 4, has 10.

### Chart slot

A `ChartValue`, which becomes a native PowerPoint chart that can be changed with Edit Data:

```json
"chart": {
  "type": "column",
  "categories": ["Q1", "Q2", "Q3"],
  "series": [{ "name": "Revenue", "values": [12, 15, 19] }],
  "format": "number"
}
```

| Field | Type | Required | Meaning |
| --- | --- | --- | --- |
| `type` | `"column"`, `"bar"`, `"line"` or `"pie"` | yes | `column` has vertical bars, `bar` horizontal ones. |
| `categories` | string[] | yes | Labels along the axis, or the names of the pie slices. At least one. |
| `series` | `{ name, values, as?, format? }[]` | yes | At least one. Each `values` array must have exactly one number per category, or `null` for a value that is not known. A pie takes exactly one series. From 0.13.0 a series of a `column` chart can be drawn as a line: see "Columns and lines" below. |
| `format` | `"number"` or `"percent"` | no | `percent` shows values with a percent sign (45 is shown as 45%). Any other value is ignored with a warning. In a chart of columns and lines it is the columns' format. |
| `stack` | `"sum"` or `"percent"` | no | From 0.12.0. Sets the series of a `column` or `bar` chart on each other: see "Stacked charts" below. Left out, the series stand side by side. Any other value is ignored with a warning. |

Bars start at zero. Colours and fonts come from the manifest.

**Stacked charts.** From 0.12.0 a `column` or `bar` chart of two series or more can stack its series, where
they are parts of one whole:

```json
"chart": {
  "type": "column",
  "categories": ["2023", "2024", "2025"],
  "series": [
    { "name": "Members", "values": [120, 150, 180] },
    { "name": "Day passes", "values": [80, 90, 60] }
  ],
  "stack": "sum"
}
```

- `"sum"` sets the values on each other: each bar is as long as its total, and its parts show what the total is
  made of. A value under nothing is stacked under the axis, as PowerPoint stacks it.
- `"percent"` stacks each bar to 100%: the value axis reads 0% to 100%, and the bars show how each total
  divides. The data stays the values the deck gave, in the chart and in Edit Data.
- The number of a part stands in its middle, in white or black where the chart's own text colour does not read
  on the part's colour. It is the value the deck gave, at 100% too: give shares with `"format": "percent"` to
  have the parts read 52%. Every part of a chart has as many decimals as the value with the most, up to two:
  beside 55.5%, a share of 52 reads 52.0%. A part too short for its number has none, and a small chart shows none,
  as any small chart. A chart whose columns, as they are drawn, are narrower than its widest number, or whose
  horizontal bars are thinner than its text is high, shows none either; in a chart that reads right to left
  the legend at the side takes its width from the columns. On one of the template's own chart layouts, a
  chart whose names under its columns do not lie flat beside each other shows none: PowerPoint sets such
  names on a slant and keeps more room under the plot than can be counted. No totals are written over the
  bars: the value axis says them.
- Values that are percentages (`"format": "percent"`) are stacked to 100% only where they add up to 100 in
  every category, give or take the half point each may have been rounded by: 33, 33 and 33 do. Stacked
  otherwise, a part that says 50% would fill some other share of its bar.
- A value that is not known (`null`) has no part and no number, as in any chart. At 100% its bar is divided
  among the values that are known.
- A chart that reads right to left starts its bars at the right, as any chart there. Its legend stands upright
  at the left; for stacked columns PowerPoint lists it from the top part down, as the parts stand.
- A chart that cannot be drawn so is drawn as it is without `stack`, and `validateDeck` says why in a warning:
  a `line` or a `pie` (`chart-stack-kind`), a chart of one series (`chart-stack-one-series`), `"percent"` with
  a value under nothing (`chart-stack-below-zero`) or with percentages that do not add up to 100
  (`chart-stack-not-whole`), a value other than the two (`chart-stack-unknown`). None of them stops a deck.

**Columns and lines.** From 0.13.0 a series of a `column` chart can be drawn as a line over the columns of the
others, for a rate or a target over amounts:

```json
"chart": {
  "type": "column",
  "categories": ["2023", "2024", "2025"],
  "series": [
    { "name": "Revenue", "values": [510, 580, 690] },
    { "name": "Margin", "values": [14, 11, 16], "as": "line", "format": "percent" }
  ]
}
```

- `"as": "line"` draws the series as a line. The chart keeps at least one series of columns; the series keep
  their colours and their columns in Edit Data, in the order given.
- A line's `format` is how its values are shown, where that is not the chart's: the chart's `format` is the
  columns'.
- The lines share the columns' value axis, which then reaches the larger of both, unless they cannot be read
  on it: a line in another format than the chart's, columns stacked to 100%, or lines and columns whose
  largest values (a stack's by its top) are 4 times apart or more. Then the lines have a value axis of their
  own at the far side of the plot, without gridlines, in the format of the first line; all lines share it,
  and a line in another format than the first line's is left out (`chart-line-format`). On a slide the
  software lays out, its labels stand on the gridlines of the columns' axis, where lines and columns stand on
  the same side of nothing.
- `stack` stacks the columns alone, where they are two series or more; a line stands over the stack. One
  series of columns under a line is told by `chart-stack-one-series`.
- No numbers are written at the columns nor on the lines: the value axes say them.
- A chart that reads right to left has its columns' axis on the right and the lines' axis on the left. Where
  the lines have an axis of their own, the chart's legend stands under the plot, as left to right, and
  PowerPoint lists it from the left (from 0.14.1).
- In a `bar`, `line` or `pie` chart, in a column chart whose every series is a line, and for a value other
  than `"line"` or `"column"`, `as` is ignored and `validateDeck` says so (`chart-line-ignored`). The chart is
  drawn as without it.

A value that is not known is `null`: the chart leaves a gap there (no bar, no point on a line, an empty cell in
Edit Data), where a 0 would tell the reader it was nothing. A chart needs at least one value that is known. Before
0.7.0, `null` was drawn as 0.

The chart's frame carries alternative text that says its kind and its values, such as "Column chart of Revenue:
Q1 12, Q2 15, Q3 19", in Hebrew for a deck in Hebrew that reads right to left. From 0.7.0; before, it named the
kind and the series only. A stacked chart is named so: "Stacked column chart", "100% stacked bar chart". A
chart of columns and lines is a "Column and line chart", and a line in a format of its own says its values so.

### Leaving a slot out

- Omit the slot, or give an empty string: the slot has no value, and its `empty` policy decides what happens
  (see [concepts.md](concepts.md)).
- Give `null`: the slot is explicitly left out and its shape is removed. This needs `layout: 'adaptive'` and a
  slot that is not required.

A name in `slots` that the pattern does not have is ignored with a warning.

## Deck fields

A text slot whose manifest entry has `"deckField": "x"` takes its value from `deck.fields.x` when the slide does
not give that slot a value itself. Use it for text that repeats on every slide.

```json
{ "fields": { "organizationDepartment": "Acme  |  Operations" }, "slides": [ ... ] }
```

If a required slot depends on a field that the deck does not give, validation reports `this slot is required`
for that slot on every slide that has it.

## Items of a row or grid

For a pattern with a row or grid of items, `items` says how many. The slots of each item are numbered:
`card1Heading`, `card2Heading`, and so on. With `"items": 3`, give slots for items 1 to 3 only. With more items
than the template slide draws, the extra items are copies of the last one and have the next numbers
(`card5Heading`, ...).

The first item is the first in the deck's reading direction. In a right-to-left deck on a left-to-right
template, `card1...` appears at the right.

## Free slides

A slide with `blocks` is laid out by the software, not taken from a pattern: any number of texts, cards,
figures, charts, tables and pictures, in reading order. Its `pattern` is `"free"`, and the content of block
*n* is in `slots` under `b`*n* and the part's name:

```json
{
  "pattern": "free",
  "blocks": ["chart", "chart", "note"],
  "slots": {
    "title": "Rides by station",
    "b1Chart": { "type": "column", "categories": ["Spring", "Summer"], "series": [{ "name": "2025", "values": [7, 19] }] },
    "b2Chart": { "type": "column", "categories": ["Spring", "Summer"], "series": [{ "name": "2025", "values": [9, 24] }] },
    "b3Text": "Both stations grew."
  }
}
```

`freeSlide` writes such a slide from its blocks, so that nobody numbers slot names by hand. The kinds of block,
their parts, the two optional fields `arrange` and `base`, and how the blocks are set out are in
[free-slides.md](free-slides.md). `arrange` states wishes: a number of blocks side by side that would leave a
block under its smallest size is not followed, and `validateDeck` says what the slide holds. From 0.8.0
`arrange.tone` (`"accent"` or `"tint"`) sets the blocks on a band of the template's colour, and three kinds of
block are drawn: `phase` (a process as a chain of arrows), `milestone` (a timeline) and `option` (a
comparison).

## A deck's own layouts

A deck planned with `composeLayouts` carries the designs of the layouts that were made for it in `layouts`: the
same `PatternDesign` objects that `composePattern` returns (see [template-studio.md](template-studio.md)). Its
slides name them in `pattern` and fill their slots like any other.

`renderDeck`, `editDeck`, the planner and the reviews build these layouts onto the template themselves, the same
way every time, so the stored deck JSON is all that is needed. To check such a deck yourself, check it against
`withLayouts(template, deck.layouts).manifest`: the bare manifest does not have the deck's layouts, and
`validateDeck` says so. When the template gains a layout of the same id, as when the design was added to it in a
studio, the template's own is used. An edit that removes the last slide using a layout removes its design too.

## Checking a deck

```ts
import { validateDeck } from 'slotdeck';

const issues = validateDeck(manifest, deck, { layout: 'adaptive', assets: ['photo-commute', 'clock'] });
// [{ severity: 'error' | 'warning', slide?: number, slot?: string, message: string }]
```

Errors make `renderDeck` throw. Warnings do not. Every message is listed in
[troubleshooting.md](troubleshooting.md).

## Another pattern for a slide

`slideAlternatives(manifest, deck, slideNumber)` lists the other patterns that can hold what a slide says, and
returns the slide written for each: cards as a list, a slide as its mirror image. It changes no words and
calls no model. See "Another layout for the same slide" in [layout-freedom.md](layout-freedom.md).
