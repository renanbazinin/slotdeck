# Slide previews

A preview is a picture of each slide of a pptx, for showing a deck in an app without opening PowerPoint.

slotdeck draws nothing itself. It has a small interface, `PreviewProvider`, that you fill with a renderer of
your choice, and it calls that interface wherever a picture is wanted: for a deck you rendered, for the
thumbnails of a template's patterns, and for every presentation the chat tools create.

An adapter for one renderer, the Pagus library, comes with the package. Pagus is not a dependency of slotdeck:
you install it and pass it in.

**Read "How close the pictures are" below before relying on a preview.** No renderer that runs without
PowerPoint was found to reproduce PowerPoint exactly. A preview shows what a deck looks like. To know whether
a text fits its box, measure it: see [text-fit.md](text-fit.md).

## Setup with Pagus

```
npm install @pagus-kit/core@0.1.1 @pagus-kit/renderer@0.1.1
```

The adapter is made for Pagus 0.1.1, the version slotdeck is tested with: it puts right what that version draws
otherwise than PowerPoint (see "How close the pictures are"). With a later version, look at the pictures again:
a correction that version makes itself would be made twice.

```ts
import { readFileSync, writeFileSync } from 'node:fs';
import * as pagusCore from '@pagus-kit/core';
import * as pagusRenderer from '@pagus-kit/renderer';
import { loadTemplate, pagusPreviews, previewDeck } from 'slotdeck';

const preview = pagusPreviews(pagusCore, pagusRenderer);

const template = loadTemplate(readFileSync('templates/demo.pptx'), manifest);
const { pptx, previews } = await previewDeck(template, deck, preview, { assets });

for (const picture of previews) {
  writeFileSync(`out/slide-${picture.slide}.svg`, picture.data); // picture.mimeType is 'image/svg+xml'
}
```

`previewDeck` is `renderDeck` followed by the provider. To draw a pptx you already have, call the provider
directly:

```ts
const previews = await preview.renderSlides({ pptx });               // every slide
const some = await preview.renderSlides({ pptx, slides: [1, 4] });   // 1-based slide numbers
```

A 15-slide deck takes about 0.2 seconds.

### What a Pagus preview is

- One SVG for each slide, 1280 pixels wide for a 13.33 inch slide (96 pixels to the inch). Shapes, pictures,
  tables and native charts are drawn. Pictures are embedded, so each SVG stands on its own.
- **The text is real text, set by the browser that shows the SVG.** The browser uses its own fonts and breaks
  the lines itself. The picture therefore needs a browser to be seen, and it looks right only where the
  template's fonts are installed, or where you supply substitutes (see the options).
- It can be shown with `<img src="...">`, with a `data:` address, or by putting the SVG markup into the page.
  This was checked in Chromium. Do not put the markup of several slides into one page: their internal names
  collide. Use one `<img>` for each.
- It cannot be turned into a PNG by an SVG library that has no HTML engine (the text is HTML inside the SVG).
  For PNG, take a screenshot of the SVG with a headless browser, or use another provider.

### Options

```ts
pagusPreviews(pagusCore, pagusRenderer, {
  scale: 0.5,                                  // 640 pixels wide
  fontSubstitutes: { Calibri: 'Carlito', Cambria: 'Caladea' },
  fontCss: "@import url('/fonts/carlito.css');",
});
```

| Option | Default | Meaning |
| --- | --- | --- |
| `scale` | `1` | Scale of the drawing. `1` gives 96 pixels to the inch. |
| `fontSubstitutes` | none | For each of the template's typefaces, a typeface to fall back on where the viewer does not have it. |
| `fontCss` | none | `@font-face` or `@import` rules to embed in each SVG, so that it brings its own fonts. A browser does not fetch fonts by address for an SVG shown through `<img>`: embed them as data in the rule, or put the markup into the page. |

### Right-to-left text

Pagus leaves the direction of a paragraph to the browser, which takes a paragraph to run left to right unless
told otherwise. The adapter therefore marks a paragraph as running right to left by the rule slotdeck's
renderer writes the pptx by: a paragraph that starts with a right-to-left letter, and in a deck that reads
right to left, one with any right-to-left letter. It learns which way the deck reads from
`PreviewRequest.direction`, which `previewDeck`, `patternPreviews`, the chat tools and `visionReview` fill; asked
without it, it goes by the first letter. Without this, a Hebrew sentence gets its full stop on the wrong side
and a line that mixes Hebrew with an address or a number comes out in the wrong order.

A paragraph marked so has its margin and its hanging indent on the right, as PowerPoint measures them for a
paragraph that runs right to left: without that, a bullet stands outside its box. A table that reads right to
left (`rtl="1"` in the file, which slotdeck writes for a deck that reads right to left) is drawn with its first
column on the right; Pagus would draw it left to right.

## Thumbnails of a template's patterns

```ts
import { patternPreviews, previewExtension } from 'slotdeck';

const pictures = await patternPreviews(template, preview);
// { cover: SlidePreview, 'text-and-photo': SlidePreview, ... }  one for each pattern id

for (const [id, picture] of Object.entries(pictures)) {
  writeFileSync(`thumbnails/${id}.${previewExtension(picture)}`, picture.data);
}
```

Each picture is the pattern's slide of the template's sample deck (`sampleDeck`), so a pattern derived from
another pattern's template slide is shown as it will look, with sample words in its slots. The options of
`sampleDeck` (`fill`, `items`, `fit`) can be passed as a third argument. Make the thumbnails once, when a
template or its manifest changes, and serve them as files: they are what the `thumbnail` option of the chat
tools points at (see [chat-tools.md](chat-tools.md)).

The same call gives the studio a picture of a manifest's sample deck, to judge budgets by eye:

```ts
const { deck, assets } = sampleDeck(template, { items: 'max' });
const { previews } = await previewDeck(template, deck, preview, { assets, layout: 'adaptive' });
```

## Previews from the chat tools

Give `presentationTools` a provider, and every presentation that `create_presentation` or `edit_presentation`
makes is drawn:

```ts
const tools = presentationTools({ template, llm, store, preview });
```

- The pictures are kept in the store under `preview/<presentation id>/slide-01.svg`, `slide-02.svg`, and so on
  (`storeKeys.preview(id, slide, extension)`; the extension follows the provider's picture type).
- The tool's `output` for the chat model lists the keys in `previews`. The pictures themselves are not given to
  the model.
- The `ToolResult` for your app carries them in `previews`, next to `deck` and `pptx`.
- If the provider fails, the presentation is still created and stored. `output.preview_error` then holds the
  message, and there is no `previews`.

## Showing the slides in a chat

The pictures are your provider's, called by slotdeck as above, and the chat tools can keep them. How an app
shows them is up to the app. This section describes how one chat app built on slotdeck shows them, and the
behaviour it was made to have. Everything in it apart from the drawing (when to draw, the cache, the card,
the button and the drifting row) is the app's own code: none of it comes with the package.

### What we suggest

- **Draw a deck once, not each time the conversation is opened or the page renders.** A presentation's file
  never changes once it is made (a change makes a new presentation with a new id), so its pictures change only
  when the renderer does, as `pagusPreviews`' did in 0.14.2. Its id is the key to keep them under. Two ways
  work:
  - Give the chat tools a provider, and they draw each presentation as they make it and keep the pictures in
    the store, where your server reads them. They do not draw it again: after an upgrade of the renderer, draw
    the pictures again yourself if you want the new ones.
  - Or draw the stored pptx when its pictures are first asked for, with `preview.renderSlides({ pptx, direction })`,
    and keep the set in memory. The direction is the deck's, or its template's when the deck sets none
    (`deck.direction ?? template.manifest.direction`, as the chat tools take it). One call draws every slide,
    and the page then asks for them one picture at a time. How long that takes depends on the deck: fifteen slides of the
    demo template take about 0.2 seconds, some decks took half a second for ten, and the first call in a
    process takes about half a second.

  The app does the second. It keeps the six sets of pictures asked for last, of decks and also of a template's
  slides and layouts, so a deck pushed out of them, or any deck after the server restarts, is drawn again
  when it is next asked for. A failed attempt is not kept, so the next request tries again.
- **Show the slides at once only under the answer that made the deck, while the person is looking at it.** In
  a conversation opened again, the deck's card offers a button, "Generate preview", and no picture is asked for
  until it is pressed. A long conversation with many decks then loads no pictures nobody looks at. A deck
  that was finished while the person was in another conversation counts as opened again.
- **Keep the slides apart from the deck's card.** The card holds the title, the size and the buttons
  (Download, and Generate preview while the slides are not shown). The slides stand under it, on their own,
  so an app can turn them on and off, or move them, without touching the card.
- **Serve each picture on its own**, for an `<img>` (see "What a Pagus preview is"), and under a strict
  policy, since its text comes from the model and the person's documents:
  `Content-Security-Policy: sandbox; default-src 'none'; style-src 'unsafe-inline'; img-src data:; font-src data:`
  with `X-Content-Type-Options: nosniff`. A picture opened in a tab of its own then runs nothing. Fonts
  installed on the viewer's machine are used as before. Fonts a picture brings itself must be data in
  `fontCss`: an `@import` or a `url()` by address is blocked, as in an `<img>`.
- **Let the motion give way to the person.** The slides may move by themselves, but only until the person
  moves them or clicks in them; a finger resting on them only holds them. They hold still while the person
  points at them, do not move at all for a person whose system asks for less motion, and use nothing while
  nobody can see them. The row below does all of this.

### The drifting row

Under the deck's card is a single row of small pictures, slide 1 first: 132 pixels wide each (112 on a
phone), 8 pixels apart, each with a faint hairline border that lights up under the pointer. There is nothing
around the row: no frame, no captions, no scrollbar. Each picture is a link to the slide at full size, in a
tab of its own. The row is a list named "Slides of" and the deck's title, and each link is named "Open slide"
with the slide's number and its title, or its layout's name when it has none.

| When | The row |
| --- | --- |
| It appears | Its pictures fade and slide in from the left, one after the other: 420 ms each, 70 ms apart. The thirteenth and all after it come in together. |
| Then | 1.6 seconds after it appears (the slide-in takes part of that), scrolls slowly towards its last slide, 24 pixels a second. It rests 1.6 seconds at the end, goes back to the first slide in 0.9 seconds, slowing as it arrives, rests 1.6 seconds, and begins again. |
| The pointer is over it, or a finger is on it | Holds still, and goes on from where it was when that ends. Time held does not count toward a rest. |
| A slide in it has the focus | Holds still, as above. A key pressed there, Tab to move on included, stops it for good, and so does the browser scrolling the row to show the slide. It goes on only when the focus leaves without a key, as by a click elsewhere. |
| The person drags it with the mouse or a pen, swipes it, scrolls it sideways, clicks in it with the mouse or a pen, or presses a key in it | Stops for good, and stays where they put it. A tap with a finger opens a slide and only holds the row. |
| The page is scrolled with a wheel that goes up and down while the pointer is over it | Is not stopped: that is not the person moving the row. It holds while the pointer is over it, and drifts on when the pointer leaves. |
| It is off screen, its pictures fit without scrolling, or the page is not drawn (a tab in the background) | Sleeps, with no animation frames, and goes on from where it was when it can be seen and has room to move. |
| The person's system asks for less motion | Does not move, and the pictures do not slide in. If the setting changes while the row drifts, it stops. |

The row tells the person's scrolling from its own by where it last put itself: a scroll more than 2 pixels
from there is the person's. When the row gets wider and the browser moves it back within its new end, that is
not the person, and it drifts on.

With no scrollbar, the row is moved:

- **with the mouse or a pen, by dragging it.** A press that moves 5 pixels or more sideways is a drag: it does
  not open the slide it ends on. A plain click, or a press that moves less or only up and down, opens the
  slide.
- **with a finger, by swiping it,** and with a sideways wheel or a trackpad, as any row.

A side with more pictures beyond it fades out over 36 pixels, so the row shows there is more to see.

When the person presses Generate preview, the row is brought into view, kept clear of the box the person
types in, and the focus moves from the button, which goes away, to Download. The row runs from left to right
in a page that reads right to left too: it is the deck's slides in their order, not a line of text.

## Writing your own provider

```ts
import type { PreviewProvider } from 'slotdeck';

const preview: PreviewProvider = {
  async renderSlides({ pptx, slides, signal }) {
    // Turn the pptx into pictures in any way: a service that runs PowerPoint or LibreOffice,
    // a headless browser, another library.
    const pngs: Uint8Array[] = await myRenderer.toPng(pptx, { signal });
    return pngs
      .map((data, index) => ({ slide: index + 1, mimeType: 'image/png', data }))
      .filter((picture) => !slides || slides.includes(picture.slide));
  },
};
```

The contract:

| Field | Meaning |
| --- | --- |
| `request.pptx` | The presentation's bytes. |
| `request.slides` | 1-based numbers of the slides wanted; every slide when left out. |
| `request.signal` | Stop when it is aborted. |
| `request.direction` | `'ltr'` or `'rtl'`: which way the deck reads. slotdeck's own calls fill it. A renderer that sets a paragraph's direction itself uses it: in a deck that reads right to left, a paragraph with any right-to-left letter reads right to left. A renderer that reads the direction from the file can leave it. |
| result | One `SlidePreview` for each slide asked for, in slide order: `{ slide, mimeType, data, width?, height? }`. `mimeType` is `image/svg+xml` or a bitmap type such as `image/png`; `data` is the SVG as UTF-8 text or the bitmap's bytes. |

A service that runs PowerPoint itself, or LibreOffice, is the way to pictures that match what people will see
in PowerPoint, and to PNG. A PNG preview also fits `draftManifest`'s `slideImage` option, which takes the same
`{ mimeType, data }` shape.

## How close the pictures are

Three renderers were tried on this project's demo template and its two example decks (`examples/decks`, in
English and in Hebrew, as they were then: 22 slides with text, cards, a table, picture charts and a native
chart), and compared with PowerPoint 16's own export of the same files. For the two that produce SVG with real
text, the SVG was drawn by Chromium on a machine that has the template's fonts.

| Renderer | Needs a browser | English | Hebrew (right to left) | Tables | Native charts |
| --- | --- | --- | --- | --- | --- |
| Pagus 0.1.1 (`@pagus-kit/renderer`), through the adapter | yes | Close: same typefaces and weights, same line breaks in running text | Readable, in the right order; punctuation and mixed lines right with the adapter's marking | Styling close; a right-to-left table was drawn left to right (mirrored from 0.14.2) | Close: bars, values, legend, gridlines; the axis steps differ |
| pptx-svg 0.6.8 | yes | Positions right; a title fell back to another typeface; line breaks depend on a width function you supply | Readable; full stops on the wrong side and mixed lines in the wrong order | Grid lines drawn that the template does not have; not mirrored | Drawn with another layout (legend at the top right, a frame) |
| pptx-glimpse 5.3.1 | no (draws text as outlines, makes PNG) | Shapes and pictures right; bold and italic are lost, so lines break elsewhere | **Unreadable: the letters of every word come out in reverse order** | Styling lost; not mirrored | Bars, axis and legend; no values on the bars, no gridlines |

Measured as the mean difference between the two pictures of a slide (greyscale, 760 pixels wide), Pagus was
closest: 1.2% for the English deck and 1.3% for the Hebrew one, against 1.6% and 1.8% for pptx-glimpse and
2.0% and 1.7% for pptx-svg. The figure says little about text: the Hebrew slides of pptx-glimpse score well
and cannot be read.

The figures above were measured before 0.14.2. From that version the adapter puts right, in its own copy of the
file and in the SVG Pagus writes, what Pagus 0.1.1 draws otherwise than PowerPoint where it can be undone from
outside:

- **Line spacing.** Pagus took a spacing in percent as a multiple of the font size (88% was 0.88 of it);
  PowerPoint takes it of a single line, 1.2 times the size. On a template that sets its own spacing every text
  stood 15 to 20% too tight, the slides looked emptier than they are, and a list that runs past its box in
  PowerPoint fitted in the preview. Text under 12 points stood at least as far apart as 12-point text: Pagus
  sets the size on the text and not on its paragraph, whose own line was at the browser's default size.
- **A box marked to fit its text** (`spAutoFit`) was drawn from its top. PowerPoint draws it at the size the
  file stores until the text is edited, with the text at its anchor: a cover title anchored to the bottom sat
  30 to 40 pixels too high. (This was listed here as "text anchored to the bottom is drawn from the top"; it
  happened only in such boxes.)
- **Hidden background graphics.** A layout or a slide that hides the shapes it inherits (`showMasterSp="0"`,
  "Hide background graphics" in PowerPoint) had them drawn all the same: a cover showed the logo and the rule
  of every other slide. The adapter tells inherited shapes by their ids: in a file with a shape id of a
  billion or more (none was seen) they are still drawn.
- **Bullets** without a size of their own were drawn at the browser's default size, and the text after a
  bullet started a bullet's width and a space after it, not at the paragraph's margin, in a paragraph aligned
  either way.
- **Right to left:** the margin and the indent of a paragraph, and the order of a table's columns (above),
  with each cell's left and right margins and lines. Pagus picks a table style's first column and banded
  columns by a cell's place from the left, so the adapter gives a mirrored table a mirrored copy of its style
  when the file defines it.
- **Table cells.** A table whose text needs more room than its stored height lost its last rows, cut off at
  the table's frame, and a long word was cut at the cell's edge; the table now grows as in PowerPoint and long
  words break. The cell's anchor and margins were not read: text sat at the top of a cell the template centres.

Measured on the demo template's own slides against PowerPoint's export (480 pixels wide), the mean difference
went from 1.85% to 1.62%, against 1.68% for LibreOffice 24 with the same fonts. On a Hebrew template that
sets its own line spacing and hides background graphics, it went from 4.1% to 2.7% against LibreOffice.

What is still drawn otherwise, as seen on these decks and on a Hebrew template:

- **A line that just fits in PowerPoint may wrap in the browser**, and the reverse. The browser measures text
  a little differently. In running text the breaks were the same on the slides checked; a title that fills
  its line to the last point wrapped.
- **Text in columns** (`numCol` on a text box) is drawn as one wide column.
- **A native chart** ignores the chart's font, draws thinner bars, puts the value labels on the bars and can end
  its axis below the highest bar.
- **A table style's colours** are approximated: banded rows and the lines between cells can differ.
- **Lines in a table cell** whose paragraph sets no spacing of its own are spaced as the typeface's own metrics
  say (the browser's normal spacing), not 1.2 times the size as in a text box; a paragraph that sets one is
  spaced as in a text box. With Calibri the two are about the same; with a typeface whose metrics
  are tall (Heebo) a row of four lines came out a fifth taller. LibreOffice spaces them the same way; what
  PowerPoint does with such a typeface was not checked.
- **Rounded corners of a picture are not drawn**, two spaces in a row show as one, and a background gradient
  can be stretched differently.
- **Fonts.** The viewer's browser needs the template's fonts. Without them it falls back, and every line can
  break elsewhere.

A preview shows what a deck looks like, not whether its text fits: with the line spacing wrong, the preview
hid an overflow that slotdeck's own measurement reported. Load the template with its fonts and read the
warnings ([text-fit.md](text-fit.md)).

Other findings worth knowing:

- pptx-glimpse 5.3.1 fails outright when it is given Calibri or Cambria as font files
  (`lookupType: 7 - substFormat: 1 is not yet supported`). Those are the fonts it finds first on a Windows
  machine, so there it fails with its default settings. It runs with open fonts such as Carlito and Caladea,
  and then uses one face for each family: the bold and italic files are not told apart.
- pptx-glimpse draws a shadow under shapes for which the template turns shadows off.
- pptx-svg in Node needs a function that gives the width of a text. It is told the typeface and the size, not
  the weight. Given real widths from the font files (see [text-fit.md](text-fit.md)), its lines for regular
  text were the ones PowerPoint made.
- pptx-browser 4.1.5 draws on a canvas. In Node that needs the `canvas` package, which is native code, so it
  was not tried.

In short: Pagus in a browser is good enough to show a person what a deck looks like, in English and in Hebrew.
None of the three can stand in for PowerPoint when the question is whether a slide is right to the line. That
question is answered by measurement ([text-fit.md](text-fit.md)), which agrees with PowerPoint line for line.

### Checking a renderer yourself

The repository has what the comparison was made with. It needs Windows with PowerPoint and is not part of the
package.

```
node examples/render-demo.ts                                    # writes out/patterns-en.pptx and out/patterns-he.pptx
powershell -File scripts/render-pptx.ps1 -Path out/patterns-he.pptx -OutDir out/ppt-he -Width 1280
```

`render-pptx.ps1` exports PowerPoint's own picture of every slide. Draw the same file with your provider and
put the two side by side.
