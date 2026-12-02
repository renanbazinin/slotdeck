# Upgrade to 0.11.0: a prompt for a coding agent

This is a prompt for a coding agent working in an app that has a template studio on slotdeck 0.10.2 or earlier.
0.11.0 reads a placeholder where it stands: the title and the body of an ordinary deck, which take their place
and the size of their text from their slide layout, were shown to a studio as nothing at the corner of the
slide, and a slot made from one had the length of its sample for a budget. All of that is right once the
package is upgraded, for every template prepared from then on. A manifest stored before keeps the budgets it
has until a person asks for them to be counted again, and the prompt asks for the one action that does it.

Paste everything below the line to the agent. Server logic only, for slotdeck 0.11.0 or later.

---

You are working in an application with a template studio built on slotdeck. Upgrade to slotdeck 0.11.0 and add
the one action below. Change nothing else in how the app prepares, stores or renders, and add no screen beyond
what the action needs.

## The short path

1. Upgrade to slotdeck 0.11.0 or later. No stored manifest and no stored deck is changed by the upgrade.
2. Add one action to a stored template, "Count budgets again": it sends one change, shows the one sentence that
   comes back, and stores the result as the studio stores any change.
3. Take out whatever the app's own code did for shapes that had no size.
4. Prove it with the tests below.

The references are "Upgrading from 0.10.2" under 0.11.0 at the top of `node_modules/slotdeck/docs/changelog.md`
and `recountBudgets` in `node_modules/slotdeck/docs/template-studio.md`, not the internet.

## Find out first

Change nothing yet. Report in a few lines, then say what you will change, file by file:

1. The installed version (`node_modules/slotdeck/package.json`).
2. How a change to a manifest is made and stored today: the function that calls `changeManifest`, where the new
   manifest is written, and whether a template keeps versions. The new action goes through the same path.
3. Every place where the app's own code reads `box` or `fontSize` from `studioView`, or `box` or `fontSizes`
   from `inspectTemplate`, and anything it does when a box has no width or height (hiding the shape, drawing it
   at a default size, skipping it in a list). Name the file and the function.
4. Every test or snapshot of the app that compares the output of `studioView`, `inspectTemplate`,
   `draftManifest` or `prepareManifest`.

## What to change

**1. Upgrade.** Install 0.11.0 or later the way the app installs its packages. A stored deck renders as it
did, and is checked as it was, but for the short templates of step 4. From now on `studioView` gives every text
placeholder its real `box` and `fontSize`, and a slot made from one (`addSlot`, `draftManifest`,
`prepareManifest`) has the budget of its box.

**2. Count budgets again.** For a template stored before the upgrade:

```ts
const result = changeManifest(template, [{ op: 'recountBudgets' }]);
```

- `result.applied[0].message` is the sentence to show: which slots were counted, from what to what. Store
  `result.manifest` as the studio stores any change, as a new version where it keeps versions.
- A `result.rejected[0].reason` that contains `to count again:` means there was nothing to count. It reads
  `no text slot of the template has a budget to count again: ...` (`of "id"` for one layout, and
  `"name" has no budget to count again: ...` for one slot), and what follows the colon says why: the shapes
  state their own place and size, the slots are counted already, they are deck fields, they keep or drop their
  shape. Show it as "nothing to count" with that sentence, not as an error.
- Load the template with its fonts for this action where the app has them, as it does for `prepareManifest`:
  the budgets are then measured, and the sentence says so. Without fonts they are estimates from the size of
  each box, and a studio that sets budgets from `measuredBudgets` measures again afterwards.
- Offer it per template, to the person who looks after the template. Do not run it over every stored template
  by itself, and do not run it when a template is loaded: a budget a person set by hand on a slot that was
  never counted is counted over, some budgets come down (a placeholder that a person moved was counted at 14 pt
  in its box), and the sentence is how they see it. A stored deck written to a budget that came down is told
  so by `validateDeck` from then on: its text was longer than its box before, too.
- Say one more thing beside the action: on a template whose title is such a placeholder, the slides the
  software lays out itself were set too small, and are set from the title's real size once it is counted again.
  A deck rendered again after that shows it.
- Where the studio lets a person move or resize a slot (`setSlot` with a `box`), have it count such a
  template first: a `box` scales the budget a slot has, and a budget from before 0.11.0 is the length of a
  sample, so the slot would come out with less than its new box holds.

`{ op: 'recountBudgets', pattern: 'id' }` counts one layout, and with `slot: 'name'` one slot of it, where the
studio already has a place for a slot's own actions. That is optional.

**3. Shapes that had no size.** Whatever "Find out first" found for a box with no width or height can go for
text: a text placeholder now has its place. Keep it for shapes that are not text (an empty placeholder still
has none: it shows nothing on the slide). From 0.11.1 a picture placeholder that is filled has its place as
well: the picture of a photo album, which states none of its own.

**4. Nothing to do for short templates, and one thing to tell their keepers.** A template of three to five
slides now keeps what repeats in its margins (a logo drawn on each slide, a line of small print at the foot) as
its frame, in a draft and on the slides the software lays out. No stored manifest changes. The frame is read
from the file when a deck is rendered, so on such a template a stored deck's slides that the software lays out
change with the upgrade itself: they keep the logo and take the room of the deck's own content, where they
were set in the strip the logo stands in. That is the correction, and there is no setting for the old output.
A slide that fills one of the template's own layouts is the same slide. If the app keeps rendered files or
pictures of decks, say in the report whether it has a template of three to five slides, so that its keeper
knows those decks look different when rendered again.

## Tests

1. On a template whose titles are placeholders (an ordinary deck saved from PowerPoint: a title-and-content
   slide whose title was typed into the placeholder), the title and the body of that slide in
   `studioView(template).slides` each have a `box` with a width and a height above 0 and a `fontSize`. Only
   placeholders are read from their layout: a text box that a person drew and gave no size still has no
   `fontSize`. Where the app has no such template, say so in the report and skip this test and the next.
2. On the same template, `changeManifest` with `addSlot` for the title gives a slot whose `maxChars` is more
   than the length of the title's sample text.
3. "Count budgets again" on a manifest of that template that was stored before the upgrade is applied once
   with a message that names its slots, and a second run is rejected with a reason that contains
   `to count again:` and stores nothing.
4. On a template whose shapes state their own place and the size of their text (the app's usual one, where its
   texts are text boxes), the action is rejected with such a reason. One of its stored decks, rendered before
   and after the upgrade, gives the same slides: compare the parts of the two files under `ppt/`, not the
   files' bytes. The version of slotdeck is written into `docProps/custom.xml` where the app renders with
   `properties`, and into `customXml/` where it embeds the deck, so those parts differ.
5. The tests and snapshots found in "Find out first" pass again, changed only where they pin the place or the
   size of a text placeholder, or the budget of a slot made from one.

## Report

Say which version was installed, where the action was added and how its result is stored, and what was taken
out for shapes without a size. Say which of the tests above ran and what they showed. Do not say a thing was
checked that was not run.
