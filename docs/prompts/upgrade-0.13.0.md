# Upgrade to 0.13.0: a prompt for a coding agent

This is a prompt for a coding agent working in an app built on slotdeck 0.12.0 or earlier. 0.13.0 lets a
column chart draw a series as a line over its columns (a margin in percent over revenue), and draws milestones
asked to stand one under the other as a vertical timeline. Both are on with the upgrade: no manifest changes
and nothing is switched on in a studio. What is left for the app is to carry a series' two new fields from the
planner to the renderer, and to show two new warnings.

Paste everything below the line to the agent. Server logic only, for slotdeck 0.13.0 or later.

---

You are working in an application built on slotdeck. Upgrade to slotdeck 0.13.0 and check the places below.
Change nothing else in how the app plans, stores or renders, and add no screen.

## The short path

1. Upgrade to slotdeck 0.13.0 or later.
2. Let a chart series' `as` and `format` through wherever the app's own code copies, checks or stores a chart.
3. Show the two new warnings, `chart-line-ignored` and `chart-line-format`, as the app shows any warning.
4. Prove it with the tests below.

The references are "0.13.0" at the top of `node_modules/slotdeck/docs/changelog.md` and "Columns and lines"
in `node_modules/slotdeck/docs/deck-format.md`, not the internet.

## Find out first

Change nothing yet. Report in a few lines, then say what you will change, file by file:

1. The installed version (`node_modules/slotdeck/package.json`).
2. Every place where the app's own code builds, copies, checks or stores a chart's series (the objects in a
   chart's `series`, each with `name` and `values`): a schema of its own, a type of its own, a function that
   picks fields by name, an editor of a chart's data. Name the file and the function. If the app stores a deck
   as the JSON slotdeck gave it and hands it back as it is, say so: then nothing in this group needs a change.
3. How the chat model's system prompt gets the tools' rules: from `tools.instructions`, or from lines kept in
   the app.
4. How a warning reaches a person: through `formatIssue`, or through a table of codes or sentences of the
   app's own.
5. Every test or snapshot of the app that pins the tools' instructions, what a writer is asked for a chart or
   for a milestone, or the alternative text of a chart.

## What to change

**1. Upgrade.** Install 0.13.0 or later the way the app installs its packages. No stored manifest changes. A
stored deck renders as before, except a slide whose milestones were asked to stand in one column: it is now a
timeline down the slide, where 0.12.0 drew texts a point high.

**2. Let `as` and `format` through.** A series of a `column` chart may now hold `"as": "line"`, and a series
drawn as a line may hold `"format": "percent"` or `"number"` where its values are not in the chart's format.
Left out, the series is a column, as before.

- Code that copies a series field by field (`name`, `values`) drops the new ones, and a line the planner asked
  for is drawn as a column with no word said. Copy the series whole, or copy `as` and `format` too.
- A schema of the app's own that refuses a key it does not know must allow both: optional strings, `as` one of
  `column` and `line`, `format` one of `number` and `percent`.
- Give them no default.
- A type of the app's own for a chart is best replaced by slotdeck's `ChartValue`.

**3. The chat prompt.** `tools.instructions` has one more line, about passing on a wish for a line over
columns in the person's words. An app that builds its prompt from `tools.instructions` has it. An app that
keeps a copy of the lines replaces the copy with `tools.instructions`.

**4. The warnings.** An `as` that is not drawn (in a bar, line or pie chart, in a column chart whose every
series is a line, or a value other than `line`) is told by `chart-line-ignored`; the series is drawn as the
chart's own kind and the deck is made. A line in another format than the chart's first line is left out and
told by `chart-line-format`. An app that shows warnings with `formatIssue` shows both, in Hebrew too, with no
change. An app with a table of its own by code adds them, or falls back to `formatIssue` for a code its table
does not have.

## Tests

1. A stored deck that holds a chart, rendered before and after the upgrade, gives the same slides: compare the
   parts of the two files under `ppt/`, not the files' bytes (the version is written into `docProps/custom.xml`
   and `customXml/`).
2. A deck with a column chart of two series, the second with `"as": "line"` and `"format": "percent"`, taken
   through the app's own path from the stored deck to the file: `validateDeck` reports nothing for the chart,
   and `ppt/charts/chart1.xml` of the file contains both `<c:barChart>` and `<c:lineChart>`. This is the test
   that shows a dropped field.
3. The same chart as `"type": "bar"`: `validateDeck` gives one warning with the code `chart-line-ignored`, the
   deck renders, and the chart file contains no `<c:lineChart>`.
4. The tests and snapshots found in "Find out first" pass again, changed only where they pin the tools'
   instructions (one more line), what a writer is asked for a chart's series (two more properties, `as` and
   `format`) or for a milestone (its note, and a longer text), or the alternative text of a chart that is now
   of columns and lines ("Column and line chart").

## Report

Say which version was installed, which places carried a chart's series and what was changed in each, and how
the new warning reaches a person. Say which of the tests above ran and what they showed. Do not say a thing was
checked that was not run.
