/**
 * Brief verification.
 *
 * Every figure on the one-page brief is checked against a fixture whose answer
 * is known by hand (tools/fixture.mjs, site F-01 at W06):
 *
 *   Finished 4   WIP 2   Blocked 1   Waiting on 1   Not started 2   N/A 1
 *   live = 10, total = 11.  Weight done 5 of 11 = 45.5%.
 *
 *   Group C010 "Initial setup": 2 live, 2 done            -> complete
 *   Group C020 "Modelling":     8 live, 2 done, 2 WIP,
 *                               1 blocked, 1 waiting, 2 not started
 *                               pending = 8 - 2 - 2 = 4
 *
 *   Time: start 2026-01-05, target 2026-03-01 (55 days); status date
 *   2026-02-15 (41 days in) -> 74.5% elapsed.
 *   Expected weight by now = 11 x 0.7455 = 8.2; done = 5; pace 5 / 8.2 = 0.61
 *   -> below 0.85 -> "Poor".
 *
 * Run: node tools/verify-brief.mjs
 */

import { createRequire } from 'node:module';
import path from 'node:path';
import fsSync from 'node:fs';
import { fileURLToPath } from 'node:url';
import { fixtureWorkbook, variantWorkbook } from './fixture.mjs';

const root = path.dirname(path.dirname(fileURLToPath(import.meta.url)));
const require = createRequire(import.meta.url);
const XLSX = require(path.join(root, 'assets/vendor/xlsx.full.min.js'));
global.window = { XLSX };

const { readWorkbook, parseWorkbook, STATUS } = await import('../js/core/parser.js');
const { buildBrief, overallPace, engineSummary, PACE_BANDS, STALE_DAYS } = await import('../js/core/brief.js');
const { dropMilestoneColumns, unregisteredSheets, otherProblems } = await import('../js/core/normalise.js');
const { irregularWeeks, calendarForecast, scheduleRating, combineStatus } = await import('../js/core/schedule.js');
const { parseScopeRows, attachScope, scopeNumbersIn, scopeSummary } = await import('../js/core/scope.js');
const { statusWord, plainStatus, LEGEND, BANDS, bandFor, BAND_LEGEND } = await import('../js/core/words.js');
const { splitResources, attachRegister } = await import('../js/core/register.js');
const { activityLabel } = await import('../js/core/briefview.js');

let pass = 0, fail = 0;
const failures = [];
const check = (name, cond, detail = '') => {
  if (cond) pass++;
  else { fail++; failures.push(`${name}${detail ? ` — ${detail}` : ''}`); }
};
const near = (a, b, tol = 0.01) => a != null && Math.abs(a - b) <= tol;

const load = async (wb, name = 'x.xlsx') => {
  const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
  return parseWorkbook(await readWorkbook({ name, arrayBuffer: async () => buf }));
};
const fixture = () => load(fixtureWorkbook(XLSX, STATUS), 'fixture.xlsx');
const NOW = new Date(2026, 1, 16, 9, 30);   // Mon 16 Feb 2026, local

/* ---------------------------- 1. site counts ---------------------------- */
{
  const model = await fixture();
  const b = buildBrief(model, { codes: ['F-01'], now: NOW, workbookName: 'fixture.xlsx' });
  const s = b.sites[0];
  const c = s.counts;
  check('1 site in the brief', b.sites.length === 1);
  check('total 11 tasks', c.total === 11, String(c.total));
  check('N/A 1 excluded', c.na === 1 && c.live === 10, JSON.stringify(c));
  check('finished 4', c.finished === 4);
  check('WIP 2', c.wip === 2);
  check('blocked 1', c.blocked === 1);
  check('waiting on 1 (kept separate from blocked)', c.waiting === 1);
  check('not started 2', c.notStarted === 2);
  check('statuses add up to live', c.finished + c.wip + c.blocked + c.waiting + c.notStarted === c.live);
  check('completion by weight 45.5', s.pctByWeight === 45.5, String(s.pctByWeight));
  check('completion by count 40', s.pctByCount === 40, String(s.pctByCount));
  check('count and weight differ (weights are not all 1)', s.pctByCount !== s.pctByWeight);
  check('reporting week is W06', s.reportingWeek === 'W06');
  check('status date is the week end', s.statusDate === '2026-02-15', s.statusDate);
  check('time elapsed 74.5', s.timeElapsed === 74.5, String(s.timeElapsed));
  check('schedule is RED at SPI 0.61', s.scheduleRag === 'RED', s.scheduleRag);
  check('title block carries the run time', b.title.runAt === NOW.toISOString());
  check('title block carries the run date', b.title.reportDate === '2026-02-16', b.title.reportDate);
  check('title block names the workbook', b.title.workbook === 'fixture.xlsx');
  check('title block lists the sites tracked', JSON.stringify(b.title.sites) === '["F-01"]');
}

/* ---------------------------- 2. task groups ---------------------------- */
{
  const model = await fixture();
  const s = buildBrief(model, { codes: ['F-01'], now: NOW }).sites[0];
  const g = s.groups;
  const c010 = g.rows.find((r) => r.id === 'C010');
  const c020 = g.rows.find((r) => r.id === 'C020');
  check('2 task groups', g.total === 2, String(g.total));
  check('1 task group completely finished', g.complete === 1, String(g.complete));
  check('C010 is complete', c010?.complete === true && c010.done === 2 && c010.live === 2);
  check('C020 live 8', c020?.live === 8, String(c020?.live));
  check('C020 done 2, WIP 2', c020?.done === 2 && c020?.wip === 2);
  check('C020 blocked 1, waiting 1, not started 2', c020?.blocked === 1 && c020?.waiting === 1 && c020?.notStarted === 2);
  check('C020 pending 4 (not started + blocked + waiting)', c020?.pending === 4, String(c020?.pending));
  check('C020 is not complete', c020?.complete === false);
  check('every group: done + WIP + pending = live', g.rows.every((r) => r.done + r.wip + r.pending === r.live));
  const sumOf = (k) => g.rows.reduce((t, r) => t + r[k], 0);
  check('group rows add up to the site totals',
    sumOf('live') === s.counts.live && sumOf('done') === s.counts.finished && sumOf('wip') === s.counts.wip
    && sumOf('blocked') === s.counts.blocked && sumOf('waiting') === s.counts.waiting && sumOf('notStarted') === s.counts.notStarted);

  // A task whose group is unrecognised must still be counted somewhere.
  const m2 = await fixture();
  m2.sites[0].detail.tasks.find((t) => t.id === 'T020-04').categoryId = 'C999';
  const s2 = buildBrief(m2, { codes: ['F-01'], now: NOW }).sites[0];
  const orphan = s2.groups.rows.find((r) => r.id === '(none)');
  check('a task with an unknown group appears under "(no task group)"', !!orphan && orphan.live === 1 && orphan.wip === 1);
  check('orphaned task still counted in the group totals',
    s2.groups.rows.reduce((t, r) => t + r.live, 0) === s2.counts.live);
}

/* ------------------------ 3. prerequisites and blocked ------------------------ */
{
  const model = await fixture();
  const s = buildBrief(model, { codes: ['F-01'], now: NOW }).sites[0];
  check('one prerequisite is pending (P02)', s.prerequisites.pending.length === 1 && s.prerequisites.pending[0].id === 'P02');
  check('received prerequisite P01 is not listed', !s.prerequisites.pending.some((p) => p.id === 'P01') && !s.prerequisites.notTracked.some((p) => p.id === 'P01'));
  check('pending prerequisite says who and for which tasks',
    s.prerequisites.pending[0].provider === 'R3' && s.prerequisites.pending[0].neededFor.join() === 'T020-05,T020-06');
  check('two stuck tasks listed', s.blocked.length === 2, String(s.blocked.length));
  const wait = s.blocked.find((x) => x.taskId === 'T020-06');
  const blk = s.blocked.find((x) => x.taskId === 'T020-05');
  check('waiting task carries its logged reason', wait?.reason === 'Ceiling void zones not confirmed', wait?.reason);
  check('waiting task carries who it waits on', wait?.waitingOn === 'R3');
  check('waiting task is flagged as logged', wait?.logged === true);
  check('blocked task with no log entry is flagged as unlogged', blk?.logged === false && blk?.reason == null);
  check('stuck status is kept (Blocked vs Waiting on)', blk?.status === STATUS.BLOCKED && wait?.status === STATUS.WAITING);
  check('weeks stuck is measured', wait?.weeksStuck >= 1 && blk?.weeksStuck >= 1);
}

/* ------------------------------- 4. overall pace ------------------------------- */
{
  const model = await fixture();
  const b = buildBrief(model, { now: NOW });                 // both register sites
  const p = b.portfolio.pace;
  check('overall word is Behind at 0.61 (forecast is late too)', p.word === 'Behind', p.word);
  check('pace ratio 0.61', near(p.ratio, 0.61), String(p.ratio));
  check('expected weight 8.2, done 5', near(p.expectedWeight, 8.2, 0.05) && p.doneWeight === 5, JSON.stringify(p));
  check('pace is RED', p.rag === 'RED');
  check('only the measurable site counts', p.measurableSites === 1);
  check('the basis says how many sites it rests on, and which were left out and why', /rests on 1 of 2 sites/.test(p.basis) && /Left out: F-02 \(no weekly status\)/.test(p.basis), p.basis);
  check('portfolio overall % by weight 45.5', b.portfolio.overallPctByWeight === 45.5);
  check('chart has one bar per site with data', b.portfolio.chart.length === 1 && b.portfolio.chart[0].code === 'F-01');
  check('site without a detail sheet is reported, not hidden',
    b.sites.some((s) => s.code === 'F-02' && s.noData === true && /no detail sheet/.test(s.reason)));
  check('site count includes the no-data site', b.title.siteCount === 2 && b.portfolio.sitesWithoutData === 1);

  // Band edges, using stand-in sites so the cut-offs themselves are tested.
  const mk = (done, tElapsed) => ({ noData: false, submitted: false, totalWeight: 100, doneWeight: done, timeElapsed: tElapsed });
  check('exactly 0.95 is On track', overallPace([mk(47.5, 50)]).word === 'On track');
  check('just under 0.95 is Needs attention', overallPace([mk(47.4, 50)]).word === 'Needs attention');
  check('exactly 0.85 is Needs attention', overallPace([mk(42.5, 50)]).word === 'Needs attention');
  check('just under 0.85 is Behind (no forecast to soften it)', overallPace([mk(42.4, 50)]).word === 'Behind');
  check('bands are the full app\'s', PACE_BANDS.good === 0.95 && PACE_BANDS.decent === 0.85);
  // Pooled across sites: a big late site outweighs a small early one.
  const big = { noData: false, submitted: false, totalWeight: 900, doneWeight: 300, timeElapsed: 50 };   // expects 450
  const small = { noData: false, submitted: false, totalWeight: 100, doneWeight: 100, timeElapsed: 50 }; // expects 50
  const pooled = overallPace([big, small]);
  check('pace is pooled by weight, not averaged per site', near(pooled.ratio, 0.8) && pooled.word === 'Behind', JSON.stringify(pooled));
  check('a submitted site is left out of pace', overallPace([{ ...small, submitted: true }, big]).measurableSites === 1);
  check('all sites submitted reads Complete', overallPace([{ ...small, submitted: true }]).word === 'Complete');
  check('nothing measurable is stated, not guessed', overallPace([{ noData: true }]).word === 'Not measurable');
}

/* ------------------------------ 5. previous week ------------------------------ */
{
  // (a) same workbook: W05 -> W06 in the fixture has no change, by construction.
  const model = await fixture();
  const s = buildBrief(model, { codes: ['F-01'], now: NOW }).sites[0];
  const m = s.movement;
  check('same-workbook comparison is used when no file is uploaded', m?.source === 'same-workbook' && m.comparable === true);
  check('compares W05 with W06', m?.previousWeek === 'W05' && m?.currentWeek === 'W06');
  check('no change fixture shows no change', m?.finishedChange === 0 && m?.percentChange === 0 && m?.stuckChange === 0);
  check('movement sentence is written by the engine', /no change in completion/.test(m?.text || ''), m?.text);

  // (b) an uploaded previous file where one task was not yet finished.
  const prev = await fixture();
  for (const t of prev.sites[0].detail.tasks) t.weekly[5] = null;                // last week = W05
  for (const c of prev.sites[0].detail.categories) c.weekly[5] = null;
  prev.sites[0].detail.tasks.find((t) => t.id === 'T020-02').weekly[4] = STATUS.NOT_STARTED;
  const cur = await fixture();
  const s2 = buildBrief(cur, { codes: ['F-01'], now: NOW, previousModel: prev }).sites[0];
  const m2 = s2.movement;
  check('uploaded file is used when given', m2?.source === 'uploaded' && m2.comparable === true, JSON.stringify(m2));
  check('one more task finished since the uploaded file', m2?.finishedChange === 1 && m2.finishedThen === 3 && m2.finishedNow === 4, JSON.stringify(m2));
  check('completion rose 36.4 -> 45.5', m2?.pctThen === 36.4 && m2?.pctNow === 45.5 && m2.percentChange === 9.1, JSON.stringify(m2));
  check('sentence names the weeks and the source', /uploaded previous file \(W05 to W06\)/.test(m2?.text || ''), m2?.text);
  check('sentence says one more task finished', /1 more task finished/.test(m2?.text || ''), m2?.text);
  check('brief records where the comparison came from', buildBrief(cur, { codes: ['F-01'], now: NOW, previousModel: prev }).previousSource === 'uploaded');

  // (c) uploading the same week again must not be presented as a comparison.
  const same = await fixture();
  const s3 = buildBrief(cur, { codes: ['F-01'], now: NOW, previousModel: same }).sites[0].movement;
  check('same-week upload is refused as a comparison', s3?.comparable === false && s3.sameWeek === true, JSON.stringify(s3));
  check('and says so', /same week/.test(s3?.text || ''), s3?.text);

  // (d) previous file lacks the site.
  const other = await fixture();
  other.sites[0].code = 'Z-99';
  const s4 = buildBrief(cur, { codes: ['F-01'], now: NOW, previousModel: other }).sites[0].movement;
  check('site missing from the previous file is said, not guessed', s4?.comparable === false && /not in the previous file/.test(s4.text || ''), s4?.text);
}

/* ------------------------------ 6. site selection ------------------------------ */
{
  const model = await fixture();
  const b = buildBrief(model, { codes: ['F-01', 'Z-99'], now: NOW });
  check('unknown site code is skipped with a warning', b.sites.length === 1 && b.warnings.length === 1 && /Z-99/.test(b.warnings[0]), JSON.stringify(b.warnings));
  const one = buildBrief(model, { codes: ['F-01'], now: NOW });
  check('selecting one site leaves the other out of every part of the brief', !JSON.stringify(one).includes('F-02'));
  const two = buildBrief(model, { codes: ['F-02', 'F-01'], now: NOW });
  check('sites come out in register order regardless of selection order', two.title.sites.join() === 'F-01,F-02', two.title.sites.join());
  const none = buildBrief(model, { codes: [], now: NOW });
  check('an empty selection gives an empty brief, not every site', none.sites.length === 0 && none.title.siteCount === 0);
}

/* ------------------------------ 7. privacy flag ------------------------------ */
{
  const clean = buildBrief(await fixture(), { codes: ['F-01'], now: NOW });
  check('clean workbook is not flagged', clean.privacy.flagged === false && clean.privacy.sites.length === 0);

  const dirty = await fixture();
  dirty.sites[0].detail.tasks.find((t) => t.id === 'T020-04').name = 'Walls for John Smith';
  const d = buildBrief(dirty, { codes: ['F-01'], now: NOW });
  check('a personal-name-like phrase in a task name is flagged', d.privacy.flagged === true && d.privacy.sites[0] === 'F-01', JSON.stringify(d.privacy));
  check('the flag says where', d.sites[0].privacy.locations.length > 0);
  check('the flag never repeats the text it found', !JSON.stringify(d.sites[0].privacy).includes('John Smith'));
}

/* ------------------------------ 8. fallback summary ------------------------------ */
{
  const model = await fixture();
  const b = buildBrief(model, { codes: ['F-01'], now: NOW });
  const lines = engineSummary(b);
  const text = lines.join(' ');
  check('fallback counts stuck tasks', /2 tasks stuck or waiting/.test(text), text);
  check('fallback does not advise', !/should|recommend|reallocate/i.test(text), text);
  check('fallback of a one-site brief does not mention other sites', !/F-02/.test(text));
}

/* -------------------- 9. the shipped template must produce a brief -------------------- */
{
  const buf = fsSync.readFileSync(path.join(root, 'templates/BIM-Multi-Site-Tracker-TEMPLATE.xlsx'));
  const model = parseWorkbook(await readWorkbook({
    name: 'template.xlsx', arrayBuffer: async () => buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength),
  }));
  const b = buildBrief(model, { now: NOW });
  const withData = b.sites.filter((s) => !s.noData);
  check('template brief has at least one site with data', withData.length >= 1, String(withData.length));
  for (const s of withData) {
    const sumOf = (k) => s.groups.rows.reduce((t, r) => t + r[k], 0);
    check(`template ${s.code}: group rows add up to the site totals`,
      sumOf('live') === s.counts.live && sumOf('done') === s.counts.finished && sumOf('wip') === s.counts.wip
      && sumOf('blocked') === s.counts.blocked && sumOf('waiting') === s.counts.waiting && sumOf('notStarted') === s.counts.notStarted,
      JSON.stringify(s.counts));
    check(`template ${s.code}: statuses add up to live`,
      s.counts.finished + s.counts.wip + s.counts.blocked + s.counts.waiting + s.counts.notStarted === s.counts.live);
    check(`template ${s.code}: groups complete never exceeds groups`, s.groups.complete <= s.groups.total);
    check(`template ${s.code}: blocked list length equals blocked + waiting`, s.blocked.length === s.counts.blocked + s.counts.waiting);
    check(`template ${s.code}: movement uses the same workbook`, s.movement?.source === 'same-workbook');
  }
  for (const s of withData) {
    check(`template ${s.code}: pending prerequisites are only ones the site recorded as outstanding`,
      s.prerequisites.pending.every((p) => p.status !== 'Not tracked' && /outstanding|overdue|pending|requested/i.test(p.status || 'outstanding')),
      JSON.stringify(s.prerequisites.pending.map((p) => p.status)));
  }
  check('template A-01: untracked template prerequisites are counted separately, not listed as pending',
    withData[0].prerequisites.notTracked.length >= 1
    && withData[0].prerequisites.pending.length === 2
    && !withData[0].prerequisites.pending.some((p) => withData[0].prerequisites.notTracked.some((n) => n.id === p.id)),
    `pending ${withData[0].prerequisites.pending.length}, untracked ${withData[0].prerequisites.notTracked.length}`);
  const s0 = withData[0];
  check('template worked example: 16.4% -> 21.3% complete since last week',
    s0.movement?.comparable && s0.movement.pctThen === 16.4 && s0.movement.pctNow === 21.3, JSON.stringify(s0.movement));
  check('template worked example: 1 more task finished', s0.movement?.finishedChange === 1, String(s0.movement?.finishedChange));
}


/* -------- 10. problems found in a real workbook: milestone column, copied tab, no dates, orphan tab -------- */
{
  const loadVariant = async (normalise) => {
    const buf = XLSX.write(variantWorkbook(XLSX, STATUS), { type: 'array', bookType: 'xlsx' });
    const m = parseWorkbook(await readWorkbook({ name: 'variant.xlsx', arrayBuffer: async () => buf }));
    return normalise ? dropMilestoneColumns(m) : m;
  };

  // The bug: a column headed "Submission" is read as a week.
  const raw = await loadVariant(false);
  const rawBrief = buildBrief(raw, { codes: ['F-03'], now: NOW });
  check('WITHOUT the fix, a "Submission" column becomes a fake final week', rawBrief.sites[0].reportingWeek === 'Submission' && rawBrief.sites[0].counts.finished === 0,
    JSON.stringify([rawBrief.sites[0].reportingWeek, rawBrief.sites[0].counts.finished]));

  const model2 = await loadVariant(true);
  const f03 = model2.sites.find((s) => s.code === 'F-03');
  check('the milestone column is removed from the weekly grid', f03.detail.weeks.length === 5 && !f03.detail.weeks.some((w) => /submission/i.test(w.label)), f03.detail.weeks.map((w) => w.label).join());
  check('every task and category row is cut to match', f03.detail.tasks.every((t) => t.weekly.length === 5) && f03.detail.categories.every((c) => c.weekly.length === 5));
  check('weeks are renumbered and the site count follows', f03.detail.weeks.map((w) => w.number).join() === '1,2,3,4,5' && f03.weekCount === 5);
  check('what was removed is recorded', f03.detail.ignoredColumns.length === 1 && f03.detail.ignoredColumns[0].label === 'Submission');
  check('and said in plain words in the notes', model2.notes.some((n) => /F-03: the column "Submission"/.test(n) && /milestone/.test(n)), JSON.stringify(model2.notes));
  const before = JSON.stringify(model2.notes);
  dropMilestoneColumns(model2);
  check('running it twice changes nothing', JSON.stringify(model2.notes) === before && f03.detail.weeks.length === 5);
  check('a normal site is untouched', model2.sites.find((s) => s.code === 'F-01').detail.weeks.length === 6 && !model2.sites.find((s) => s.code === 'F-01').detail.ignoredColumns);

  const b = buildBrief(model2, { codes: ['F-01', 'F-03'], now: NOW, workbookName: 'variant.xlsx' });
  const s3 = b.sites.find((s) => s.code === 'F-03');
  check('WITH the fix, F-03 reads its real last week', s3.reportingWeek === 'W05' && s3.counts.finished === 4 && s3.counts.wip === 2, JSON.stringify([s3.reportingWeek, s3.counts]));

  // Warnings
  const w3 = s3.warnings;
  const hdr = w3.find((w) => w.id === 'Q-HDR');
  check('a copied tab is flagged RED, naming both codes', hdr?.severity === 'RED' && /Sheet header code = F-01; register row = F-03/.test(hdr.text), hdr?.text);
  check('the flag says what to do about it', /Set the sheet header code to F-03/.test(hdr?.text || ''));
  check('a missing submission date is flagged; a missing start date no longer is (nothing shown depends on it)', w3.some((w) => w.id === 'NO-TARGET' && /No submission date in the register/.test(w.text)) && !w3.some((w) => w.id === 'NO-START'));
  check('the ignored column is flagged', w3.some((w) => w.id === 'COLUMN' && /"Submission"/.test(w.text) && /left out/.test(w.text)));
  check('a clean site has no warnings', b.sites.find((s) => s.code === 'F-01').warnings.length === 0);
  check('warnings are gathered on the brief, wrong-site ones first', b.dataWarnings.length >= 3 && b.dataWarnings[0].severity === 'RED' && b.dataWarnings[0].site === 'F-03');
  check('every warning names its site', b.dataWarnings.every((w) => w.site === 'F-03'));
  check('the warning text never repeats a task or place name', !JSON.stringify(b.dataWarnings).includes('Foundations'));

  // Pace: how many sites it rests on, and why others are left out
  const pace = b.portfolio.pace;
  check('pace says it rests on 1 of 2 sites', pace.sitesCounted === 1 && pace.sitesTotal === 2, JSON.stringify([pace.sitesCounted, pace.sitesTotal]));
  check('F-03 is left out for want of dates', pace.excluded.length === 1 && pace.excluded[0].code === 'F-03' && /no start or target date/.test(pace.excluded[0].reason), JSON.stringify(pace.excluded));
  check('the basis names the site and the reason', /Left out: F-03 \(no start or target date in the register\)/.test(pace.basis), pace.basis);
  const all = buildBrief(model2, { codes: ['F-01', 'F-02', 'F-03'], now: NOW });
  check('a site with no tab is left out as "no weekly status"', all.portfolio.pace.excluded.some((e) => e.code === 'F-02' && e.reason === 'no weekly status'));
  const subm = await loadVariant(true);
  subm.sites.find((s) => s.code === 'F-01').actual = '2026-02-20';
  const bs = buildBrief(subm, { codes: ['F-01', 'F-03'], now: NOW });
  check('a submitted site is left out as "already submitted"', bs.portfolio.pace.excluded.some((e) => e.code === 'F-01' && e.reason === 'already submitted'));

  // Stale status
  const late = buildBrief(model2, { codes: ['F-01'], now: new Date(2026, 2, 20, 9, 0) });
  const stale = late.sites[0].warnings.find((w) => w.id === 'STALE');
  check('a status older than the limit is flagged, with its age', !!stale && /W06/.test(stale.text) && /33 days before this run/.test(stale.text), stale?.text);
  check('the limit is two weeks', STALE_DAYS === 14);
  check('a status inside the limit is not flagged', !buildBrief(model2, { codes: ['F-01'], now: new Date(2026, 1, 28) }).sites[0].warnings.some((w) => w.id === 'STALE'));
  const lateSubm = buildBrief(subm, { codes: ['F-01'], now: new Date(2026, 2, 20) });
  check('a submitted site is never called stale', !lateSubm.sites[0].warnings.some((w) => w.id === 'STALE'));

  // Tabs the register does not list
  const un = unregisteredSheets(model2);
  check('a tab with tasks but no register row is reported by name', un.length === 1 && un[0].name === 'F-09' && un[0].tasks > 0, JSON.stringify(un));
  check('it is not analysed or listed as a site', !model2.sites.some((s) => s.code === 'F-09') && !b.sites.some((s) => s.code === 'F-09'));
  check('other parser problems are kept apart from it', otherProblems(model2).every((p) => !/F-09/.test(typeof p === 'string' ? p : p.message || '')));
  const clean = await fixture();
  check('a clean workbook reports no unregistered tabs', unregisteredSheets(clean).length === 0);
  check('the scope rule still holds: one site selected, no other code in the brief',
    !JSON.stringify(buildBrief(model2, { codes: ['F-01'], now: NOW })).match(/F-0[239]/));

  // Every sheet milestone label is caught, ordinary labels are not
  const probe = (label) => {
    const m = { sites: [{ code: 'X', detail: { weeks: [{ label: 'W01', end: '2026-01-11' }, { label }], tasks: [{ weekly: ['WIP', 'Not started'] }], categories: [{ weekly: ['WIP', 'Not started'] }] } }] };
    dropMilestoneColumns(m);
    return m.sites[0].detail.weeks.length;
  };
  check('Submission, Target, Deadline, Due, Milestone, Planned are all treated as milestones', ['Submission', 'Target', 'Deadline', 'Due date', 'Milestone', 'Planned'].every((l) => probe(l) === 1));
  check('W-numbers and plain dates are never dropped', ['W02', 'W10', 'Week 3', ''].every((l) => probe(l) === 2));
  const empty = { sites: [{ code: 'X', detail: { weeks: [{ label: 'Submission', end: '2026-01-01' }], tasks: [{ weekly: ['Not started'] }], categories: [] } }] };
  dropMilestoneColumns(empty);
  check('a sheet whose only column is a milestone ends with no weeks, not a crash', empty.sites[0].detail.weeks.length === 0);
}


/* ------------- 11. plain words, the agreed status rule, and not trusting a bad forecast ------------- */
{
  check('status words are plain', statusWord('GREEN') === 'On track' && statusWord('AMBER') === 'Needs attention' && statusWord('RED') === 'Behind');
  check('no status word is a colour name', !['GREEN', 'AMBER', 'RED'].some((c) => ['On track', 'Needs attention', 'Behind'].some((w) => w.toUpperCase() === c)));
  check('task statuses are plain', plainStatus('WIP') === 'In progress' && plainStatus('Blocked') === 'Stuck' && plainStatus('Waiting on') === 'Waiting on others' && plainStatus('Finished') === 'Done');
  check('the legend explains all three statuses and "expected progress"', LEGEND.length === 4 && /^On track/.test(LEGEND[0]) && /^Needs attention/.test(LEGEND[1]) && /^Behind/.test(LEGEND[2]) && /Expected progress/.test(LEGEND[3]));

  // The schedule rating, case by case
  const r = (spi, v, sub = false) => scheduleRating({ spi, varianceDays: v, submitted: sub, engineRag: 'GREEN' });
  check('pace 0.95+ and not late is On track', r(0.97, -3).rag === 'GREEN' && r(0.95, 0).rag === 'GREEN');
  check('pace 0.85 to 0.94 is Needs attention', r(0.9, 0).rag === 'AMBER' && r(0.85, -2).rag === 'AMBER');
  check('forecast up to 5 days late is Needs attention at pace 0.85+', r(0.9, 5).rag === 'AMBER');
  check('forecast more than 5 days late is Behind, whatever the pace', r(0.9, 6).rag === 'RED' && r(0.99, 8).rag === 'RED');
  const soft = r(0.78, -6);
  check('AGREED RULE: behind plan but forecast on time is Needs attention', soft.rag === 'AMBER' && soft.softened === true);
  check('on the target date counts as on time', r(0.78, 0).rag === 'AMBER');
  check('behind plan and forecast late is Behind', r(0.78, 3).rag === 'RED' && r(0.78, 3).softened === false);
  check('behind plan with NO forecast is Behind (nothing to soften it)', r(0.78, null).rag === 'RED');
  check('pace unknown is Needs attention', r(null, 0).rag === 'AMBER');
  check('a submitted site keeps the engine rating', scheduleRating({ spi: 0.5, varianceDays: 40, submitted: true, engineRag: 'GREEN' }).rag === 'GREEN');
  check('combine: schedule red makes the site red', combineStatus({ schedule: 'RED', scope: 'GREEN', constraints: 'GREEN', resources: 'GREEN', quality: 'GREEN' }) === 'RED');
  check('combine: any amber makes it amber, red elsewhere does not make it red', combineStatus({ schedule: 'GREEN', scope: 'GREEN', constraints: 'RED', resources: 'GREEN', quality: 'GREEN' }) === 'AMBER');
  check('combine: all green is green', combineStatus({ schedule: 'GREEN', scope: 'GREEN', constraints: 'GREEN', resources: 'GREEN', quality: 'GREEN' }) === 'GREEN');

  // Irregular week columns
  const wk = (...ends) => ends.map((end, i) => ({ label: `W${i + 1}`, end }));
  check('columns a week apart are regular', !irregularWeeks(wk('2026-01-04', '2026-01-11', '2026-01-18')).irregular);
  check('5 and 10 days apart are still accepted', !irregularWeeks(wk('2026-01-01', '2026-01-06', '2026-01-16')).irregular);
  check('4 days apart is irregular', irregularWeeks(wk('2026-01-01', '2026-01-05')).irregular);
  check('11 days apart is irregular', irregularWeeks(wk('2026-01-01', '2026-01-12')).irregular);
  const bad = irregularWeeks([{ label: 'W01', end: '2026-07-01' }, { label: 'W20', end: '2026-11-30' }, { label: 'W21', end: '2026-12-04' }]);
  check('the worst gap is named', bad.irregular && bad.worst.days === 152 && bad.worst.from === 'W01' && bad.worst.to === 'W20' && bad.count === 2, JSON.stringify(bad));
  check('a single column cannot be irregular', !irregularWeeks(wk('2026-01-04')).irregular && !irregularWeeks([]).irregular);

  // Calendar forecast
  const cf = calendarForecast({ start: '2026-03-02', statusDate: '2026-12-04', target: '2026-12-24', finished: 12, remaining: 3 });
  check('average-speed forecast: 12 done in 39.6 weeks, 3 left, needs 10 more weeks', cf.weeksNeeded === 10 && cf.rate === 0.3 && cf.forecastDate === '2027-02-12' && cf.varianceDays === 50, JSON.stringify(cf));
  check('nothing left means finished at the status date', calendarForecast({ start: '2026-01-01', statusDate: '2026-02-01', target: '2026-03-01', finished: 5, remaining: 0 }).forecastDate === '2026-02-01');
  check('no start date, or nothing finished yet, gives no forecast', calendarForecast({ start: null, statusDate: '2026-02-01', target: null, finished: 5, remaining: 2 }) === null && calendarForecast({ start: '2026-01-01', statusDate: '2026-02-01', target: null, finished: 0, remaining: 2 }) === null);

  // In a real brief
  const base = await fixture();
  const bs = buildBrief(base, { codes: ['F-01'], now: NOW }).sites[0];
  check('regular weekly columns: the engine forecast is used and trusted', bs.schedule.forecastReliable === true && bs.schedule.forecastMethod === 'throughput' && bs.schedule.forecastDate === '2026-06-21' && bs.schedule.varianceDays === 112, JSON.stringify(bs.schedule));
  check('the last three weeks of finishing are shown', JSON.stringify(bs.schedule.recentFinished) === '[0,1,0]');
  check('status is Behind, in plain words, with its numbers', bs.overall === 'RED' && bs.statusWord === 'Behind' && /45\.5% done with 74\.5% of the time used \(pace 0\.61\)/.test(bs.statusReasons[0]) && /112 days after the target/.test(bs.statusReasons[0]), bs.statusReasons[0]);
  check('other reasons are plain too', bs.statusReasons.some((x) => /2 tasks stuck or waiting and 1 input still outstanding/.test(x)));
  check('the full tracker\'s own rating is kept alongside', bs.overallEngine === 'RED' && bs.statusNote === null);

  const irr = await fixture();
  irr.sites[0].detail.weeks[2].end = '2026-01-30';
  const is = buildBrief(irr, { codes: ['F-01'], now: NOW }).sites[0];
  check('irregular columns: the forecast switches to average speed since start', is.schedule.forecastReliable === false && is.schedule.forecastMethod === 'average speed since start' && is.schedule.forecastDate === '2026-04-19' && is.schedule.varianceDays === 49, JSON.stringify(is.schedule));
  check('irregular weekly columns no longer raise a warning (the work line states the date it compares with)', !is.warnings.some((w) => w.id === 'WEEKS'));
  check('the recent-finishing rate is not shown for a grid it cannot be trusted on', is.schedule.recentFinished === null);

  const early = await fixture();
  early.sites[0].start = '2025-09-01'; early.sites[0].target = '2026-07-01';
  const es = buildBrief(early, { codes: ['F-01'], now: NOW }).sites[0];
  check('AGREED RULE in a brief: behind plan, forecast 10 days early, reads Needs attention (the full tracker says Behind)', es.overall === 'AMBER' && es.overallEngine === 'RED' && es.schedule.varianceDays === -10 && es.spiProxy === 0.82, JSON.stringify([es.overall, es.overallEngine, es.schedule.varianceDays, es.spiProxy]));
  check('and it explains the softening', /pace 0\.82\) but forecast to finish 10 days before the target, so shown as Needs attention rather than Behind/.test(es.statusNote), es.statusNote);
  const late = await fixture();
  late.sites[0].start = '2025-09-01'; late.sites[0].target = '2026-05-01';
  check('the same site with a late forecast is Behind', buildBrief(late, { codes: ['F-01'], now: NOW }).sites[0].overall === 'RED');

  // Overall status: the same rule, pooled
  const mk = (code, done, te, v, overall = 'RED') => ({ code, noData: false, submitted: false, totalWeight: 100, doneWeight: done, timeElapsed: te, schedule: { varianceDays: v }, overall, warnings: [] });
  const allEarly = overallPace([mk('A', 40, 60, -5), mk('B', 45, 60, -2)]);
  check('overall: behind plan but every site forecast on time reads Needs attention', allEarly.word === 'Needs attention' && allEarly.softened === true && allEarly.band === 'RED' && /rather than Behind/.test(allEarly.basis), JSON.stringify(allEarly));
  check('overall: one late site keeps it Behind', overallPace([mk('A', 40, 60, -5), mk('B', 45, 60, 4)]).word === 'Behind');
  check('overall: one unknown forecast keeps it Behind', overallPace([mk('A', 40, 60, -5), mk('B', 45, 60, null)]).word === 'Behind');
  const raised = overallPace([mk('A', 58, 60, -5, 'GREEN'), mk('B', 58, 60, 9, 'RED')]);
  check('overall: on pace but one site Behind is not On track', raised.band === 'GREEN' && raised.word === 'Needs attention' && raised.raised === true && /not On track/.test(raised.basis), JSON.stringify(raised));
  check('overall: on pace and nothing Behind is On track', overallPace([mk('A', 58, 60, -5, 'GREEN')]).word === 'On track');
  check('the overall basis is in plain words with the percentage', /Work done is 67% of the progress expected by now \(pace 0\.67\)/.test(overallPace([mk('A', 40, 60, 3)]).basis), overallPace([mk('A', 40, 60, 3)]).basis);

  // Trend against last week's file
  const prev = await fixture();
  for (const t of prev.sites[0].detail.tasks) t.weekly[5] = null;
  for (const c of prev.sites[0].detail.categories) c.weekly[5] = null;
  prev.sites[0].detail.tasks.find((t) => t.id === 'T020-02').weekly[4] = STATUS.NOT_STARTED;
  const tb = buildBrief(base, { codes: ['F-01'], previousModel: prev, now: NOW });
  const tr = tb.portfolio.pace.trend;
  check('with a previous file, the pace trend is given', !!tr && typeof tr.before === 'number' && tr.now === 0.61 && tr.before < tr.now, JSON.stringify(tr));
  check('and says which way it is going, in words', /Pace was \d\.\d+ in the previous file and is 0\.61 now: (improving|slipping|steady)\./.test(tr?.text || ''), tr?.text);
  check('no previous file, no trend', buildBrief(base, { codes: ['F-01'], now: NOW }).portfolio.pace.trend === undefined);

  // Duplicate task IDs
  const dup = await fixture();
  dup.sites[0].detail.tasks[3].id = dup.sites[0].detail.tasks[2].id;
  const dw = buildBrief(dup, { codes: ['F-01'], now: NOW }).sites[0].warnings.find((w) => w.id === 'DUP-ID');
  check('a task ID used twice is flagged, with the ID and the fix', !!dw && /T020-01 is used by more than one task/.test(dw.text) && /Give each task its own ID/.test(dw.text), dw?.text);
  check('the warning names the ID, not the task names', !/Walls|Foundations|Modelling/.test(dw?.text || ''));
  check('a clean sheet has no duplicate-ID warning', !bs.warnings.some((w) => w.id === 'DUP-ID'));
}

/* ------------- 12. the Scope table ------------- */
{
  const T = (y, m, d) => new Date(y, m - 1, d);
  const rows = [
    ['TABLE 2 - SCOPE'],
    ['Sl.NO', 'Scope', 'Comments', 'Raised date'],
    [0, 'Foundations plan', '-', null],
    [1, 'Wall details', 'Bld details in pending', T(2025, 11, 20)],
    ['2', 'Roof', null, null],
    [3, null, null, null],
    [4, 'Pipe routing', 'WIP', '02.12.26'],
    [5, 'Drainage', '\u2013', null],
    [], [], [],
    ['TABLE 3 - SOMETHING ELSE'], ['x', 'Scope', 'Comments'], [9, 'must not be read', 'pending'],
  ];
  const items = parseScopeRows(rows);
  check('the Scope table is found by its Scope and Comments headings', Array.isArray(items) && items.length === 5, String(items?.length));
  check('a numbered spare slot with no scope text is ignored', !items.some((i) => i.no === '3'));
  check('a dash means nothing is left', items.find((i) => i.no === '0').state === 'clear' && items.find((i) => i.no === '0').comment === '-');
  check('a long dash counts too', items.find((i) => i.no === '5').state === 'clear');
  check('any other comment is a pending point', items.find((i) => i.no === '1').state === 'pending' && items.find((i) => i.no === '4').state === 'pending');
  check('no comment at all means not yet updated', items.find((i) => i.no === '2').state === 'unreviewed' && items.find((i) => i.no === '2').comment === '');
  check('raised dates are read, as dates and as day-first text', items.find((i) => i.no === '1').raised === '2025-11-20' && items.find((i) => i.no === '4').raised === '2026-12-02', JSON.stringify(items.map((i) => i.raised)));
  check('a cleared item carries no raised date', items.find((i) => i.no === '0').raised === null);
  check('numbers written as numbers or text both work', items.map((i) => i.no).join() === '0,1,2,4,5');
  check('reading stops at the next table', !items.some((i) => /must not be read/.test(i.scope)));
  check('a sheet with no such table gives null', parseScopeRows([['a', 'b'], ['Scope item', 'Status', 'Type']]) === null);
  check('the full tracker\'s own scope table (Status, not Comments) is not mistaken for this one', parseScopeRows([['Scope item', 'Status', 'Raised'], ['x', 'Confirmed', null]]) === null);

  const n = scopeNumbersIn;
  check('"scope 5 & 6,7" links rows 5, 6 and 7', n('Changes update as per scope 5 & 6,7').join() === '5,6,7');
  check('"scope 4" and "SCOPE 4" link row 4', n('Changes update as per scope 4').join() === '4' && n('Changes update as per SCOPE 4').join() === '4');
  check('"scope 1 and 2" links 1 and 2', n('as per scope 1 and 2').join() === '1,2');
  check('a task that only says "scope" with no number links nothing', n('Confirm Revit families available for scope').length === 0 && n('Changes update').length === 0);

  // Into a brief
  const model = await fixture();
  model.sites[0].detail.tasks.find((t) => t.id === 'T020-04').name = 'Changes update as per scope 1';
  model.sites[0].detail.tasks.find((t) => t.id === 'T020-03').name = 'Changes update as per scope 4 & 2';
  attachScope(model, { sheets: [{ name: model.sites[0].detail.sheetName, rows }] });
  check('attachScope puts the items on the site', model.sites[0].detail.scopeFound === true && model.sites[0].detail.scopeItems.length === 5);
  const sb = buildBrief(model, { codes: ['F-01'], now: NOW }).sites[0].scope;
  check('scope counts: 5 items, 2 clear, 2 pending, 1 not yet updated', sb.found && sb.counts.total === 5 && sb.counts.clear === 2 && sb.counts.pending === 2 && sb.counts.unreviewed === 1, JSON.stringify(sb.counts));
  const row1 = sb.open.find((o) => o.no === '1');
  check('a pending point has its age in days (raised 20 Nov, run 16 Feb = 88)', row1.ageDays === 88, String(row1.ageDays));
  check('a raised date after the run date gives no age, not a negative one', sb.open.find((o) => o.no === '4').raised === '2026-12-02' && sb.open.find((o) => o.no === '4').ageDays === null);
  check('a task named "as per scope 1" is linked to scope row 1, with its status', row1.tasks.length === 1 && row1.tasks[0].id === 'T020-04' && row1.tasks[0].status === 'WIP', JSON.stringify(row1.tasks));
  check('"scope 4 & 2" links to both rows', sb.open.find((o) => o.no === '4').tasks[0].id === 'T020-03' && sb.open.find((o) => o.no === '2').tasks[0].id === 'T020-03');
  check('cleared items are counted but not listed', !sb.open.some((o) => o.state === 'clear'));
  check('a not-yet-updated item is listed as such', sb.open.find((o) => o.no === '2').state === 'unreviewed' && sb.open.find((o) => o.no === '2').comment === '');
  check('the summary sentence is plain', sb.text === '5 scope items: 2 clear, 2 with a pending point, 1 not yet updated.', sb.text);
  check('scope does not change the status', buildBrief(model, { codes: ['F-01'], now: NOW }).sites[0].overall === buildBrief(await fixture(), { codes: ['F-01'], now: NOW }).sites[0].overall);

  // Against last week's file
  const prev = await fixture();
  const prevRows = [
    ['Sl.NO', 'Scope', 'Comments', 'Raised date'],
    [0, 'Foundations plan', 'Bld plans is pending', T(2026, 11, 1)],
    [1, 'Wall details', 'Bld details in pending', T(2025, 11, 20)],
    [2, 'Roof', '-', null],
    [5, 'Drainage', 'WIP', T(2026, 11, 25)],
  ];
  attachScope(prev, { sheets: [{ name: prev.sites[0].detail.sheetName, rows: prevRows }] });
  const cmp = buildBrief(model, { codes: ['F-01'], previousModel: prev, now: NOW }).sites[0].scope;
  check('new scope since the previous file is listed (row 4)', cmp.change.new.join() === '4', JSON.stringify(cmp.change));
  check('items cleared since the previous file are listed (rows 0 and 5)', cmp.change.cleared.join() === '0,5', JSON.stringify(cmp.change));
  check('items reopened since the previous file are listed (row 2 was clear)', cmp.change.reopened.join() === '2', JSON.stringify(cmp.change));
  check('the summary says so in words', /Since the previous file: 1 new \(4\), 2 cleared \(0, 5\), 1 reopened \(2\)\./.test(cmp.text), cmp.text);
  check('without a previous file there is no change section', sb.change === null && !/Since the previous file/.test(sb.text));
  const same = buildBrief(model, { codes: ['F-01'], previousModel: model, now: NOW }).sites[0].scope;
  check('against an identical file it says no change', /Since the previous file: no change\./.test(same.text));

  // Privacy: scope text is screened like the rest
  const dirty = await fixture();
  attachScope(dirty, { sheets: [{ name: dirty.sites[0].detail.sheetName, rows: [['Sl.NO', 'Scope', 'Comments', 'Raised date'], [0, 'Review with John Smith', 'WIP', null]] }] });
  const pb = buildBrief(dirty, { codes: ['F-01'], now: NOW });
  check('a name-like phrase in the Scope table is flagged, by location only', pb.sites[0].privacy.flagged && pb.sites[0].privacy.locations.includes('Scope row 0') && !JSON.stringify(pb.sites[0].privacy).includes('John Smith'), JSON.stringify(pb.sites[0].privacy));
  check('a site without a Scope table is not an error', buildBrief(await fixture(), { codes: ['F-01'], now: NOW }).sites[0].scope.found === false);
}


/* ------------- 13. the simplified brief: colour bands, average, work this week, people, stage ------------- */
{
  // Bands: completion only, boundaries belong to the higher band
  const k = (n) => bandFor(n)?.key;
  check('below 30% is red', k(0) === 'red' && k(12) === 'red' && k(29.9) === 'red');
  check('30% is orange, up to just under 60%', k(30) === 'orange' && k(45.5) === 'orange' && k(59.9) === 'orange');
  check('60% is green, up to just under 90%', k(60) === 'green' && k(76.9) === 'green' && k(89.9) === 'green');
  check('90% and above is blue, including 100%', k(90) === 'blue' && k(95) === 'blue' && k(100) === 'blue');
  check('no number means no band', bandFor(null) === null && bandFor(undefined) === null && bandFor(NaN) === null);
  check('the four bands have distinct literal colours', new Set(BANDS.map((b) => b.color)).size === 4 && BANDS.every((b) => /^#[0-9A-F]{6}$/.test(b.color)));
  check('the legend states every band in numbers', /red below 30%; orange 30% to under 60%; green 60% to under 90%; blue 90% and above/.test(BAND_LEGEND[0]), BAND_LEGEND[0]);

  const base = await fixture();
  const b = buildBrief(base, { codes: ['F-01'], now: NOW });
  const s1 = b.sites[0];
  check('F-01 is 45.5% complete, so orange', s1.pctByWeight === 45.5 && s1.band === 'orange');
  check('days to the submission date (16 Feb to 1 Mar = 13)', s1.daysToSubmission === 13);
  check('blockers are counted: 1 stuck, 1 waiting, 1 input pending', JSON.stringify(s1.blockers) === '{"stuck":1,"waiting":1,"inputs":1}', JSON.stringify(s1.blockers));
  check('who is working falls back to the people named on the tasks', JSON.stringify(s1.people) === '["R2","R3","R4"]', JSON.stringify(s1.people));
  check('the chart data carries band and activity', b.portfolio.chart[0].band === 'orange' && b.portfolio.chart[0].activity.known === true);

  // Overall is the SIMPLE average of the sites' percentages
  const two = await fixture();
  const f1 = two.sites[0];
  const clone = JSON.parse(JSON.stringify(f1));
  clone.code = 'F-07';
  for (const t of clone.detail.tasks) { t.weight = (t.weight || 1) * 2; for (let i = 0; i < t.weekly.length; i++) if (t.weekly[i] && t.weekly[i] !== STATUS.NA) t.weekly[i] = STATUS.FINISHED; }
  for (const c of clone.detail.categories) c.weekly = c.weekly.map((x) => x);
  two.sites.push(clone);
  const tb = buildBrief(two, { codes: ['F-01', 'F-07'], now: NOW });
  check('the second site is 100% complete', tb.sites[1].pctByWeight === 100 && tb.sites[1].band === 'blue', String(tb.sites[1].pctByWeight));
  check('overall is the simple average, so every site counts equally: (45.5 + 100) / 2 = 72.8', tb.portfolio.average.pct === 72.8 && tb.portfolio.average.sites === 2 && tb.portfolio.average.band === 'green', JSON.stringify(tb.portfolio.average));
  check('a weighted figure would differ, which is why the rule is stated', tb.portfolio.overallPctByWeight !== 72.8, String(tb.portfolio.overallPctByWeight));
  check('a site with no data is not in the average', buildBrief(base, { codes: ['F-01', 'F-02'], now: NOW }).portfolio.average.sites === 1);
  check('no site with data gives no average', buildBrief(base, { codes: ['F-02'], now: NOW }).portfolio.average === null);

  // Work this week
  const a0 = s1.activity;
  check('no change between W05 and W06 reads as no work', a0.known && a0.worked === false && a0.changed === 0 && a0.since === '2026-02-08' && a0.gapDays === 7 && a0.source === 'same-workbook', JSON.stringify(a0));
  const act = async (edit) => { const m = await fixture(); edit(m.sites[0].detail.tasks); return buildBrief(m, { codes: ['F-01'], now: NOW }).sites[0].activity; };
  const byId = (ts, id) => ts.find((t) => t.id === id);
  const started = await act((ts) => { byId(ts, 'T020-07').weekly[5] = STATUS.WIP; });
  check('a task started this week counts as work', started.worked && started.changed === 1 && started.started === 1 && started.finished === 0, JSON.stringify(started));
  const finishedAct = await act((ts) => { byId(ts, 'T020-03').weekly[5] = STATUS.FINISHED; });
  check('a task finished this week counts as work', finishedAct.worked && finishedAct.finished === 1 && finishedAct.started === 0);
  const back = await act((ts) => { byId(ts, 'T020-02').weekly[5] = STATUS.WIP; });
  check('a finished task moved back is counted separately', back.worked && back.movedBack === 1 && back.finished === 0, JSON.stringify(back));
  const na = await act((ts) => { byId(ts, 'T020-08').weekly[5] = STATUS.NOT_STARTED; });
  check('a change to or from N/A is not work', !na.worked && na.changed === 0, JSON.stringify(na));
  const many = await act((ts) => { byId(ts, 'T020-07').weekly[5] = STATUS.WIP; byId(ts, 'T020-03').weekly[5] = STATUS.FINISHED; byId(ts, 'T020-09').weekly[5] = STATUS.WIP; });
  check('several changes are added up', many.changed === 3 && many.started === 2 && many.finished === 1, JSON.stringify(many));

  const first = await fixture();
  const d = first.sites[0].detail;
  d.weeks = d.weeks.slice(0, 1); for (const t of d.tasks) t.weekly = t.weekly.slice(0, 1); for (const c of d.categories) c.weekly = c.weekly.slice(0, 1);
  const fa = buildBrief(first, { codes: ['F-01'], now: NOW }).sites[0].activity;
  check('a first update has nothing to compare with, and says so', fa.known === false && /first update/.test(fa.reason), JSON.stringify(fa));

  // against last week's uploaded file
  const prev = await fixture();
  for (const t of prev.sites[0].detail.tasks) t.weekly[5] = null;
  for (const c of prev.sites[0].detail.categories) c.weekly[5] = null;
  prev.sites[0].detail.tasks.find((t) => t.id === 'T020-02').weekly[4] = STATUS.NOT_STARTED;
  const ua = buildBrief(base, { codes: ['F-01'], previousModel: prev, now: NOW }).sites[0].activity;
  check('with last week\'s file, it compares with that file', ua.source === 'uploaded' && ua.known && ua.worked && ua.finished === 1 && ua.since === '2026-02-08', JSON.stringify(ua));
  const same = buildBrief(base, { codes: ['F-01'], previousModel: base, now: NOW }).sites[0].activity;
  check('the same week uploaded again is not a comparison', same.known === false && /same week/.test(same.reason));
  const other = await fixture(); other.sites[0].code = 'Z-99';
  const mis = buildBrief(base, { codes: ['F-01'], previousModel: other, now: NOW }).sites[0].activity;
  check('a site missing from last week\'s file is said, not guessed', mis.known === false && /not in the previous file/.test(mis.reason));
  const added = await fixture();
  added.sites[0].detail.tasks.push({ ...JSON.parse(JSON.stringify(added.sites[0].detail.tasks[0])), id: 'T999-01', weekly: [null, null, null, null, STATUS.NOT_STARTED, STATUS.WIP] });
  const ad = buildBrief(added, { codes: ['F-01'], previousModel: prev, now: NOW }).sites[0].activity;
  check('a task that is not in last week\'s file is counted as added, not as work', ad.added === 1, JSON.stringify(ad));

  // the words
  check('label: no work this week', activityLabel({ known: true, worked: false, gapDays: 7, since: '2026-02-08' }) === 'No work done this week');
  check('label: work this week, plural', activityLabel({ known: true, worked: true, changed: 3, gapDays: 7, since: '2026-02-08' }) === 'Work done this week: yes, 3 tasks changed status');
  check('label: work this week, singular', activityLabel({ known: true, worked: true, changed: 1, gapDays: 7, since: '2026-02-08' }) === 'Work done this week: yes, 1 task changed status');
  check('label: a longer gap names the date instead of "this week"', activityLabel({ known: true, worked: false, gapDays: 14, since: '2026-02-01' }) === 'No work done since 1 Feb 2026' && activityLabel({ known: true, worked: true, changed: 2, gapDays: 30, since: '2026-02-01' }) === 'Work done since 1 Feb 2026: yes, 2 tasks changed status');
  check('label: nothing to compare with', /^No earlier update to compare with \(first update/.test(activityLabel(fa)) && activityLabel(null) === 'No earlier update to compare with');

  // Register extras
  check('resources are split on commas, slashes and ampersands', splitResources('R5,R3, R4 / R1 & R2').join() === 'R5,R3,R4,R1,R2');
  check('repeats and dashes are dropped', splitResources('R1, r1, R1').join() === 'R1' && splitResources('-').length === 0 && splitResources('').length === 0 && splitResources(null).length === 0);
  const reg = await fixture();
  attachRegister(reg, { sheets: [{ name: 'Sites', rows: [['Notes'], ['Site code', 'Description', 'Resource (R code)'], ['F-01', 'x', 'R5,R3,R4'], ['F-02', 'y', null]] }] });
  check('the register\'s Resource column is read, wherever the header row is', JSON.stringify(reg.sites[0].resources) === '["R5","R3","R4"]' && reg.sites[1].resources.length === 0, JSON.stringify(reg.sites.map((x) => x.resources)));
  check('and it wins over the people named on tasks', JSON.stringify(buildBrief(reg, { codes: ['F-01'], now: NOW }).sites[0].people) === '["R5","R3","R4"]');
  const noCol = await fixture();
  attachRegister(noCol, { sheets: [{ name: 'Sites', rows: [['Site code', 'Description'], ['F-01', 'x']] }] });
  check('a register with no resource column leaves people to the fallback', noCol.sites[0].resources.length === 0 && buildBrief(noCol, { codes: ['F-01'], now: NOW }).sites[0].people.length === 3);
  check('a workbook with no register is not an error', attachRegister(await fixture(), { sheets: [] }).sites.length === 2);
  const stage = await fixture(); stage.sites[0].currentCategory = 'Design revision & Comments update';
  check('the current stage comes from the register', buildBrief(stage, { codes: ['F-01'], now: NOW }).sites[0].stage === 'Design revision & Comments update');
  check('a no-data site still carries its submission date, stage and people for the table', (() => { const nb = buildBrief(reg, { codes: ['F-02'], now: NOW }).sites[0]; return nb.noData && nb.target === '2026-04-01' && Array.isArray(nb.people); })());

  // Fallback summary (no AI)
  const lines = engineSummary(b);
  check('summary: overall is the average, in plain words', lines[0] === 'Overall: 45.5% complete, the average of 1 site.', lines[0]);
  const line = lines.find((l) => l.startsWith('F-01'));
  check('summary: a submission 13 days away with 54.5% to do is called out', /13 days to the submission date with 54\.5% of the work still to do/.test(line), line);
  check('summary: no work since the previous update is called out', /no work since 2026-02-08/.test(line), line);
  check('summary: stuck, waiting and pending inputs are counted', /2 tasks stuck or waiting/.test(line) && /1 input pending/.test(line), line);
  check('summary: no pace, no forecast, no status words', !/pace|forecast|behind|on track|needs attention/i.test(lines.join(' ')), lines.join(' | '));
  check('summary does not advise', !/should|recommend|reallocate/i.test(lines.join(' ')));
  const past = await fixture(); past.sites[0].target = '2026-02-01';
  check('summary: a passed submission date is called out', /15 days past the submission date with 54\.5% of the work still to do/.test(engineSummary(buildBrief(past, { codes: ['F-01'], now: NOW })).join(' ')));
  const red = JSON.parse(JSON.stringify(b)); red.sites[0].band = 'red'; red.sites[0].pctByWeight = 12;
  const redText = engineSummary(red).join(' ');
  check('summary: a site under 30% is called out, in plain words', /only 12% complete[;.]/.test(redText), redText);
  check('summary: even for a red site there is no pace, forecast or status wording', !/pace|forecast|behind|on track|needs attention/i.test(redText), redText);
  const far = await fixture(); far.sites[0].target = '2026-06-01';
  check('summary: a distant submission date is not raised', !/to the submission date/.test(engineSummary(buildBrief(far, { codes: ['F-01'], now: NOW })).join(' ')));
  check('summary: a no-data site is listed with its reason', engineSummary(buildBrief(reg, { codes: ['F-01', 'F-02'], now: NOW })).some((l) => /^F-02: no progress data/.test(l)));
}

console.log(`\n${pass} passed, ${fail} failed`);
if (fail) {
  console.log('\nFAILURES:');
  for (const f of failures) console.log('  ✗ ' + f);
  process.exit(1);
}
console.log('\nBrief verified.');
