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
did, and is checked as it was. From now on `studioView` gives every text placeholder its real `box` and
`fontSize`, and a slot made from one (`addSlot`, `draftManifest`, `prepareManifest`) has the budget of its box.

**2. Count budgets again.** For a template stored before the upgrade:

```ts
const result = changeManifest(template, [{ op: 'recountBudgets' }]);
```

- `result.applied[0].message` is the sentence to show: which slots were counted, from what to what. Store
  `result.manifest` as the studio stores any change, as a new version where it keeps versions.
- `result.rejected[0].reason` starting with `no text slot of the template has a budget to count again` means the
  template needs nothing: its shapes state their own place and size, or it was counted already. Show it as
  "nothing to count", not as an error.
- Offer it per template, to the person who looks after the template. Do not run it over every stored template
  by itself, and do not run it when a template is loaded: a budget a person set by hand on such a slot is
  counted over, and the sentence is how they see it.
- Say one more thing beside the action: on a template whose title is such a placeholder, the slides the
  software lays out itself were set too small, and are set at the template's own sizes once it is counted again.
  A deck rendered again after that shows it.

`{ op: 'recountBudgets', pattern: 'id' }` counts one layout, and with `slot: 'name'` one slot of it, where the
studio already has a place for a slot's own actions. That is optional.

**3. Shapes that had no size.** Whatever "Find out first" found for a box with no width or height can go for
text: a text placeholder now has its place. Keep it for shapes that are not text (an empty placeholder still
has none: it shows nothing on the slide).

**4. Nothing for short templates.** A template of three to five slides now keeps what repeats in its margins
(a logo drawn on each slide, a line at the foot) as its frame, in a draft and on the slides the software lays
out. It is on by itself for templates prepared from now on, and no stored manifest changes.

## Tests

1. On a template whose titles are placeholders (an ordinary deck saved from PowerPoint: a title-and-content
   slide whose title was typed into the placeholder), every text shape in `studioView(template).slides` has a
   `box` with a width and a height above 0 and a `fontSize`. Where the app has no such template, say so in the
   report and skip this test and the next.
2. On the same template, `changeManifest` with `addSlot` for the title gives a slot whose `maxChars` is more
   than the length of the title's sample text.
3. "Count budgets again" on a stored manifest of that template is applied once with a message that names its
   slots, and a second run is rejected with the reason above and stores nothing.
4. On a template whose shapes state their own place (the app's usual one), the action is rejected with the
   reason above, and one stored deck rendered before and after the upgrade gives the same bytes.
5. The tests and snapshots found in "Find out first" pass again, changed only where they pin the place or the
   size of a text placeholder, or the budget of a slot made from one.

## Report

Say which version was installed, where the action was added and how its result is stored, and what was taken
out for shapes without a size. Say which of the tests above ran and what they showed. Do not say a thing was
checked that was not run.
