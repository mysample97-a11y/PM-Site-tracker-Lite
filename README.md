# PM-Site-tracker-Lite

A lighter version of a site progress tracker, helping project managers and coordinators track works across sites.

Load the tracker Excel workbook and the app produces a **one-page status brief**: which sites are tracked, task groups finished, tasks done / WIP / blocked / not started, per-task-group progress, pending prerequisites, blocked tasks, overall progress, and a conclusion on whether the sites will finish on time and where strategy or resources need to change.

## How it works

1. **The app calculates every figure itself** (`js/core/brief.js`, on the parser/engine/report modules reused unchanged from the full tracker). No AI is involved, so the numbers are repeatable and tested.
2. **The AI writes only the conclusion**, from the finished figures, never from the spreadsheet. It is labelled *AI-written* with the model name, its reply is cut back to the selected sites before it reaches the page, and it makes **one request for all selected sites**.
3. The brief exports as **PDF, Word and Excel**.

The workbook is read in the browser and never uploaded. The only network call is the one you ask for: the AI conclusion, straight from your browser to Google Gemini.

## Using it

1. Open the page and drop in your tracker workbook (an optional second slot takes last week's workbook, to show what changed).
2. **Check what was read**: sites found, which sheet each matched, warnings, and a flag if the workbook seems to contain personal or place names. Tick the sites to include.
3. **Generate brief.** Optionally **Get AI conclusion** (needs a Gemini API key from Google AI Studio; you see exactly what will be sent first).
4. Export as PDF / Word / Excel, or **Save session** to continue later.

**Reloading the page or closing the tab clears everything.** The only way to keep your work is *Save session*, which writes a file holding the selected sites only and never the API key.

## What the statuses mean

Colour is kept (it is the quickest way to read a table), but the words are plain and each is explained in numbers at the foot of every brief:

- **On track** (green): at least 95% of the progress expected by now, and forecast to finish by the target date.
- **Needs attention** (amber): 85 to 94% of the expected progress; or behind but forecast to finish on time; or forecast up to 5 days late; or something else needs action (a stuck task, a missing input, an overloaded person).
- **Behind** (red): forecast to finish more than 5 days after the target; or below 85% of the expected progress and not forecast to finish on time.

*Expected progress* is the share of the work that would be done by now if it were spread evenly from the start date to the target date. Each site shows both lenses side by side: progress (% done against % of time used) and the finish forecast (days early or late).

**The forecast is only trusted when it can be.** The engine counts each week column as one week. If a site's columns are not about a week apart (for example W01 then W20), that overstates the finishing rate, so Lite uses the average speed since the site started instead, and says so.

## Scope

Each site sheet's **Scope** table (`Sl.NO | Scope | Comments | Raised date`) is read. A dash in Comments means nothing is left; any other comment is a pending point; no comment means not yet updated. The brief lists pending points with how many days each has waited, links them to tasks that say "as per scope N", and, when a previous week's file is loaded, lists what is new, cleared or reopened. The AI is given the same information. Scope is shown as information and does **not** change a site's status.

## What the app tells you about your workbook

Before you generate anything, the *Check what was read* step says, in plain words:

- which tabs were **not read** because no row in the **Sites** sheet lists them (only sites in the register are analysed);
- which register sites have **no detail tab** or no weekly status;
- which sites have a tab whose **header names a different site** (a copied tab that was not updated), marked as possibly the wrong site;
- missing start or target dates in the register, status that is more than two weeks old, week columns that are not a week apart, and task IDs used more than once;
- columns that were **left out of the weekly status** because their heading is a milestone (for example "Submission"), not a week.

The same warnings appear on the brief, in the Word and Excel exports, and are passed to the AI. The overall status says how many sites it rests on and which were left out, and why.

*Difference from the full tracker:* the full app's parser reads any dated column as a week, so a "Submission 01-Jan" column becomes a fake final week. Lite leaves such columns out (`js/core/normalise.js`) and says so.

## Privacy and security

- Use **codes only** in the workbook (site `A-01`, person `R1`). The app flags likely names, but the check is a guess and only warns.
- This is a public repository. `.gitignore` blocks every `.xlsx` except the template and any session file. **Never commit a workbook or a session file.**
- **API key:** held in memory for the tab; optionally kept through a refresh (cleared when the tab closes). Never saved to a session file, an export or `localStorage`. Anything that can run script on the page could read it, so use a key made for this tool with a spend cap.
- **Free Gemini tier:** Google may use what you send to improve its products, and people may read it. The review step says so before anything is sent.
- Settings (model names, limits) are kept in the browser's `localStorage`; they are not project data.

## Publishing (GitHub Pages)

In the repository: **Settings → Pages → Source: GitHub Actions**. A push to `main` runs the tests and, if they pass, publishes the page (only `index.html`, `assets/`, `js/` and `templates/`).

## Development

```bash
npm ci
npm test                                   # everything below, in order
node tools/print-brief.mjs workbook.xlsx   # print the brief for a workbook, no browser
python3 -m http.server                     # serve the page locally
```

| Suite | Covers |
|---|---|
| `tools/check-refs.mjs` | every function call resolves |
| `tools/verify-core.mjs` | parser, engine, report (ported from the full app) |
| `tools/verify-brief.mjs` | every figure on the page, against hand-worked numbers |
| `tools/verify-ai.mjs` | retry, rate-limit, bad key, fallback model, cancel, reply checking (stubbed Gemini) |
| `tools/verify-view.mjs` | page escaping, print document, Word/Excel content, session file |
| `tools/smoke-dom.mjs` | the whole workflow in a headless browser (jsdom) |

jsdom has no layout engine: these tests prove behaviour, not appearance. Check the PDF in a real browser's print preview.

## Layout

```
index.html  assets/css/lite.css  assets/vendor/   page, styles, SheetJS (Apache-2.0, vendored)
js/views/app.js                                   the page
js/core/parser.js engine.js report.js util.js     reused unchanged from the full tracker
js/core/brief.js                                  the one-page figures and data warnings
js/core/normalise.js                              Lite-only tidy-ups of the parsed workbook (milestone columns, unlisted tabs)
js/core/schedule.js                               Lite's status rule and the forecast fallback
js/core/scope.js                                  reads the Scope table, links it to tasks, compares with last week
js/core/words.js                                  the plain wording shown to readers
js/core/briefview.js                              draws the brief (screen and print)
js/core/ai.js tokens.js                           Gemini client, retry, usage meter
js/core/session.js                                state, settings, key, session file
js/core/exports.js                                PDF / Word / Excel
templates/                                        the tracker workbook template
tools/                                            tests and print-brief
```
