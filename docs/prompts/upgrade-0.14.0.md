# Upgrade to 0.14.0: a prompt for a coding agent

This is a prompt for a coding agent working in an app built on slotdeck 0.13.0 or earlier. 0.14.0 lets a long
table go on over the slides after its own: the writer is asked for every row, up to 40, and code shares the
rows out over as many slides as hold them, the header row on each and "(cont.)" after each later title. It is
off unless the app turns it on, with one option. What is left for the app is to turn it on where it plans and
changes decks, and to let the extra slides and one new warning through.

Paste everything below the line to the agent. Server logic only, for slotdeck 0.14.0 or later.

---

You are working in an application built on slotdeck. Upgrade to slotdeck 0.14.0 and turn on long tables that
go on over more slides. Change nothing else in how the app plans, stores or renders, and add no screen.

## The short path

1. Upgrade to slotdeck 0.14.0 or later.
2. Pass `continueTables: true` wherever the app plans or changes a deck: to `presentationTools`, or to
   `planDeck`, `planOutline`, `writeDeck`, `planEdit`, `generateDeck` and `editDeck`, whichever it calls.
3. Make sure nothing of the app's own holds a deck to the number of slides a person asked for.
4. Prove it with the tests below.

The references are "0.14.0" at the top of `node_modules/slotdeck/docs/changelog.md` and "Long tables" in
`node_modules/slotdeck/docs/deck-format.md`, not the internet.

## Find out first

Change nothing yet. Report in a few lines, then say what you will change, file by file:

1. The installed version (`node_modules/slotdeck/package.json`).
2. Every call that plans or changes a deck, and the options object it gets: `presentationTools`, `planDeck`,
   `planOutline`, `writeDeck`, `planEdit`, `generateDeck`, `editDeck`. Name the file and the function.
3. Any code of the app's own that compares a deck's number of slides with the number a person asked for,
   cuts a deck to it, or caps a table's rows.
4. How the chat model's system prompt gets the tools' rules: from `tools.instructions`, or from lines kept in
   the app.
5. How a warning reaches a person: through `formatIssue`, or through a table of codes or sentences of the
   app's own.
6. Every test or snapshot of the app that pins the tools' declarations or instructions, or the slides of a
   deck with a table.

## What to change

**1. Upgrade.** Install 0.14.0 or later the way the app installs its packages. No stored manifest or deck
changes, and a stored deck renders the same file.

**2. Turn it on.** Add `continueTables: true` to each options object found in "Find out first", 2. The planner
and the tools then do the rest: the slides that carry a table on are slides of the deck, stored, rendered,
previewed and changed like any other. Do not split a table in the app's own code.

**3. Let the slides through.** Such slides come on top of a number of slides that was asked for: 8 slides asked
for, with a table of 12 rows on a slide that holds 4, are 10. Code of the app's own that checks the count, or
cuts a deck to it, must let them through. Code that caps a table's rows must go.

**4. The chat prompt.** With the option, `tools.instructions` has one more line, about passing every row on.
An app that builds its prompt from `tools.instructions` has it. An app that keeps a copy of the lines replaces
the copy with `tools.instructions`.

**5. The warning.** A table that goes on is told on its first slide by `table-continued`. An app that shows
warnings with `formatIssue` shows it, in Hebrew too, with no change. An app with a table of its own by code adds
it, or falls back to `formatIssue` for a code its table does not have.

## Tests

1. A stored deck, rendered before and after the upgrade, gives the same slides: compare the parts of the two
   files under `ppt/`, not the files' bytes (the version is written into `docProps/custom.xml` and
   `customXml/`).
2. A deck of one slide with a table of 10 rows on a layout whose table holds 4, given to `continueTables(template,
   deck)`: three slides of 4, 3 and 3 rows, each with the header row, and the second and third titled with
   "(cont.)". `validateDeck` reports nothing about the table.
3. With a scripted `LlmProvider` (no live model call): `planDeck` with `continueTables: true`, whose writer
   answers a table of 10 rows for that layout. The deck has the three slides, and `warnings` holds one
   `table-continued` on the first. Without the option the same answer is one slide with `table-over-rows`.
4. The tests and snapshots found in "Find out first" pass again, changed only where they pin the tools'
   declarations or instructions with the option on (one more line, and a sentence more on `slide_count`).

## Report

Say which version was installed, where the option was turned on, what of the app's own held a deck to its
count or capped a table, and how the new warning reaches a person. Say which of the tests above ran and what
they showed. Do not say a thing was checked that was not run.
