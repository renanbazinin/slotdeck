# Upgrade to 0.12.0: a prompt for a coding agent

This is a prompt for a coding agent working in an app built on slotdeck 0.11.1 or earlier. 0.12.0 adds
stacked charts: a column or bar chart whose series stand on each other, as amounts or to 100%. The planner
picks one where the numbers are parts of a whole, and a person can ask for one in the chat. It is on with the
upgrade: no manifest changes and nothing is switched on in a studio. What is left for the app is to carry a
chart's new field from the planner to the renderer, and to show five new warnings.

Paste everything below the line to the agent. Server logic only, for slotdeck 0.12.0 or later.

---

You are working in an application built on slotdeck. Upgrade to slotdeck 0.12.0 and check the places below.
Change nothing else in how the app plans, stores or renders, and add no screen.

## The short path

1. Upgrade to slotdeck 0.12.0 or later. No stored manifest and no stored deck is changed by the upgrade, and a
   stored deck renders the file it rendered before.
2. Let a chart's `stack` through wherever the app's own code copies, checks or stores a chart.
3. Show the five new warnings as the app shows any warning.
4. Prove it with the tests below.

The references are "0.12.0" at the top of `node_modules/slotdeck/docs/changelog.md` and "Chart slot" in
`node_modules/slotdeck/docs/deck-format.md`, not the internet.

## Find out first

Change nothing yet. Report in a few lines, then say what you will change, file by file:

1. The installed version (`node_modules/slotdeck/package.json`).
2. Every place where the app's own code builds, copies, checks or stores the value of a chart (an object with
   `type`, `categories` and `series`): a schema of its own, a type of its own, a function that picks its fields
   by name, an editor of a chart's data. Name the file and the function. If the app stores a deck as the JSON
   slotdeck gave it and hands it back as it is, say so: then nothing in this group needs a change.
3. How the chat model's system prompt gets the tools' rules: from `tools.instructions`, or from lines kept in
   the app.
4. How a warning reaches a person: through `formatIssue`, or through a table of codes or sentences of the
   app's own.
5. Every test or snapshot of the app that pins the tools' instructions, what a writer is asked for a chart, or
   the alternative text of a chart.

## What to change

**1. Upgrade.** Install 0.12.0 or later the way the app installs its packages. A chart without the new field
is drawn exactly as before.

**2. Let `stack` through.** The value of a chart may now hold `"stack": "sum"` or `"stack": "percent"`, on a
`column` or `bar` chart of two series or more. Left out, the series stand side by side, as before.

- Code that copies a chart field by field (`type`, `categories`, `series`, `format`) drops the new one, and a
  chart the planner made stacked is drawn side by side with no word said. Copy the chart whole, or copy
  `stack` too.
- A schema of the app's own that refuses a key it does not know must allow `stack`: an optional string, one of
  the two.
- Give it no default. A chart without the field is a chart side by side.
- A type of the app's own for a chart gets `stack?: 'sum' | 'percent'`, or better, is replaced by slotdeck's
  `ChartValue`.

**3. The chat prompt.** `tools.instructions` has one more line, about passing on a wish for a stacked chart in
the person's words. An app that builds its prompt from `tools.instructions` has it. An app that keeps a copy
of the lines replaces the copy with `tools.instructions`.

**4. Warnings.** A `stack` that cannot be drawn is told by a warning, the chart is drawn without it, and the
deck is made. The codes are `chart-stack-kind` (a line or a pie), `chart-stack-one-series`,
`chart-stack-below-zero` (`percent` with a value under nothing), `chart-stack-not-whole` (`percent` with
percentages that do not add up to 100) and `chart-stack-unknown` (a value other than the two). An app that
shows warnings with `formatIssue` shows them, in Hebrew too, with no change. An app with a table of its own by
code adds the five, or falls back to `formatIssue` for a code its table does not have.

**5. An editor of a chart's data, where the app has one,** may offer the choice for a column or bar chart of
two series or more: side by side, stacked, stacked to 100%. That is optional; without it a person asks for it
in the chat.

## Tests

1. A stored deck that holds a chart, rendered before and after the upgrade, gives the same slides: compare the
   parts of the two files under `ppt/`, not the files' bytes. The version of slotdeck is written into
   `docProps/custom.xml` where the app renders with `properties`, and into `customXml/` where it embeds the
   deck, so those parts differ.
2. A deck with a column chart of two series of amounts (`"format": "number"`, or no format) and
   `"stack": "sum"`, taken through the app's own path from the stored deck to the file: `validateDeck` reports
   nothing for the chart, and `ppt/charts/chart1.xml` of the file contains `<c:grouping val="stacked"/>`. The
   same with `"stack": "percent"` contains `<c:grouping val="percentStacked"/>`. A chart of shares
   (`"format": "percent"`) is stacked to 100% only where the shares of each category add up to 100. This is
   the test that shows a dropped field.
3. The same chart as `"type": "line"` with `"stack": "sum"`: `validateDeck` gives one warning with the code
   `chart-stack-kind`, the deck renders, and the chart file contains `<c:lineChart>`.
4. Where the app shows warnings in Hebrew: `formatIssue` of that warning with `'he'` begins with a Hebrew
   word.
5. The tests and snapshots found in "Find out first" pass again, changed only where they pin the tools'
   instructions (one more line), what a writer is asked for a chart (one more property, `stack`), the content
   a change shows a writer (each chart with its `stack`, `"none"` for one side by side), or the alternative
   text of a chart that is now stacked ("Stacked column chart").

## Report

Say which version was installed, which places carried a chart and what was changed in each, and how the five
warnings reach a person. Say which of the tests above ran and what they showed. Do not say a thing was checked
that was not run.
