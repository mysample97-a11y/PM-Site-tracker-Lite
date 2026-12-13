/**
 * The one-page status brief — every figure on the page is calculated here.
 *
 * ENGINE ONLY. Nothing in this file calls, or knows about, an AI model. The AI
 * (added later) receives the finished result of buildBrief() and writes the
 * conclusion; it never recalculates a figure.
 *
 * It reuses parser.js, engine.js and report.js unchanged, so Lite and the full
 * app cannot disagree about a count, a forecast or a rating.
 */

import { STATUS } from './parser.js';
import { analyseSite, compareSites, lastReportedWeek, statusAt } from './engine.js';
import { computeSiteReport, RED, AMBER, GREEN } from './report.js';
import { statusWord } from './words.js';
import { irregularWeeks, calendarForecast, scheduleRating, combineStatus } from './schedule.js';
import { scopeSummary } from './scope.js';

/** A site whose latest status is older than this (days before the run) gets a stale-data warning. */
export const STALE_DAYS = 14;

/** Pace bands for the overall status word. Same cut-offs as the full app's SPI proxy. */
export const PACE_BANDS = { good: 0.95, decent: 0.85 };

const r1 = (n) => (n == null || Number.isNaN(n) ? null : Math.round(n * 10) / 10);
const r2 = (n) => (n == null || Number.isNaN(n) ? null : Math.round(n * 100) / 100);

function isoDate(d) {
  const p = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
}

/* ------------------------------------------------------------------ */
/* Task groups                                                         */
/* ------------------------------------------------------------------ */

/**
 * Count one set of tasks at a given week. "Pending" is everything that is not
 * finished and not in progress: not started + blocked + waiting on. Blocked and
 * waiting are also kept separately because they need different action.
 */
function tally(id, name, tasks, weekIndex) {
  const live = tasks.filter((t) => statusAt(t, weekIndex) !== STATUS.NA);
  const at = (t) => statusAt(t, weekIndex);
  const done = live.filter((t) => at(t) === STATUS.FINISHED).length;
  const wip = live.filter((t) => at(t) === STATUS.WIP).length;
  const blocked = live.filter((t) => at(t) === STATUS.BLOCKED).length;
  const waiting = live.filter((t) => at(t) === STATUS.WAITING).length;
  const notStarted = live.filter((t) => at(t) === STATUS.NOT_STARTED || at(t) == null).length;
  return {
    id, name,
    live: live.length, done, wip, blocked, waiting, notStarted,
    pending: live.length - done - wip,
    complete: live.length > 0 && done === live.length,
  };
}

function groupRows(site, a, weekIndex) {
  const tasks = site.detail.tasks;
  const known = new Set(a.categories.map((c) => c.id));
  const rows = a.categories.map((c) =>
    tally(c.id, c.name, tasks.filter((t) => t.categoryId === c.id), weekIndex));
  // A task whose group is missing or unrecognised must still be counted, or the
  // group rows would silently disagree with the site totals.
  const orphans = tasks.filter((t) => !known.has(t.categoryId));
  if (orphans.length) rows.push(tally('(none)', '(no task group)', orphans, weekIndex));
  return rows.filter((r) => r.live > 0);
}

/* ------------------------------------------------------------------ */
/* Movement since the previous week                                    */
/* ------------------------------------------------------------------ */

function movementSentence(m) {
  if (!m) return null;
  if (!m.comparable) return `No comparison with the previous week: ${m.reason}.`;
  const where = m.source === 'uploaded' ? 'the uploaded previous file' : 'the previous week in this workbook';
  const ch = m.percentChange;
  const pts = ch === 0 ? 'no change in completion' : `${ch > 0 ? '+' : ''}${ch} points complete`;
  const fin = m.finishedChange === 0
    ? 'no change in finished tasks'
    : `${Math.abs(m.finishedChange)} ${m.finishedChange > 0 ? 'more' : 'fewer'} task${Math.abs(m.finishedChange) === 1 ? '' : 's'} finished`;
  const stuck = m.stuckChange === 0
    ? `blocked or waiting unchanged at ${m.stuckNow}`
    : `${Math.abs(m.stuckChange)} ${m.stuckChange > 0 ? 'more' : 'fewer'} blocked or waiting (now ${m.stuckNow})`;
  return `Against ${where} (${m.previousWeek} to ${m.currentWeek}): ${pts} (${m.pctThen}% to ${m.pctNow}%), ${fin}; ${stuck}.`;
}

function movementFor(site, template, curA, previousModel) {
  let prevA = null;
  let source = null;
  if (previousModel) {
    const prevSite = (previousModel.sites || []).find((s) => s.code === site.code);
    if (!prevSite) return { source: 'uploaded', comparable: false, reason: 'this site is not in the previous file' };
    prevA = analyseSite(prevSite, previousModel.template);
    source = 'uploaded';
  } else {
    const idx = lastReportedWeek(site.detail);
    if (idx < 1) return { source: 'same-workbook', comparable: false, reason: 'the workbook has only one week of status' };
    prevA = analyseSite(site, template, { weekIndex: idx - 1 });
    source = 'same-workbook';
  }
  const c = compareSites(prevA, curA);
  if (!c) return null;
  if (!c.comparable) return { source, comparable: false, reason: c.reason };
  if (source === 'uploaded' && c.previousReportingWeek === c.currentReportingWeek) {
    return {
      source, comparable: false, sameWeek: true,
      reason: `the previous file reports the same week (${c.currentReportingWeek}) as this one`,
    };
  }
  return {
    source, comparable: true,
    previousWeek: c.previousReportingWeek, currentWeek: c.currentReportingWeek,
    pctThen: c.percentByWeightThen, pctNow: c.percentByWeightNow, percentChange: c.percentChange,
    finishedThen: c.finishedThen, finishedNow: c.finishedNow, finishedChange: c.finishedChange,
    stuckThen: c.stuckThen, stuckNow: c.stuckNow, stuckChange: c.stuckChange,
    newlyStuck: c.newlyStuck, cleared: c.cleared,
    forecastSlipChangeWeeks: c.slipChange,
  };
}

/* ------------------------------------------------------------------ */
/* One site                                                            */
/* ------------------------------------------------------------------ */

function siteBrief(site, template, { previousModel, reportDate }) {
  const a = analyseSite(site, template);
  const base = {
    code: site.code, description: site.description || '', priority: site.priority || '',
    wave: site.wave || '', target: site.target || null,
  };
  if (a.noData) {
    return {
      ...base, noData: true,
      reason: !site.detail
        ? 'In the register but no detail sheet was found, so nothing can be measured.'
        : 'The detail sheet has no weekly status filled in yet.',
    };
  }

  const rep = computeSiteReport(site, a, template, { reportDate });
  const weekIndex = lastReportedWeek(site.detail);
  const groups = groupRows(site, a, weekIndex);
  const groupsComplete = groups.filter((g) => g.complete).length;
  const m = rep.metrics;
  const submitted = !!rep.submitted;

  const movement = movementFor(site, template, a, previousModel);
  if (movement) movement.text = movementSentence(movement);

  /* ---- forecast ----
     The engine's forecast counts each week COLUMN as one week. That is right when
     the columns are a week apart. When they are not, it badly overstates the
     finishing rate, so fall back to average speed since the site started. */
  const grid = irregularWeeks(site.detail.weeks);
  const remaining = a.liveCount - a.finishedCount;
  let forecast;
  if (!grid.irregular || submitted) {
    forecast = { date: m.forecastDate || null, varianceDays: m.scheduleVariance ?? null, method: m.forecastMethod || null, reliable: true };
  } else {
    const cf = calendarForecast({ start: site.start, statusDate: m.statusDate, target: site.target, finished: a.finishedCount, remaining });
    forecast = { date: cf?.forecastDate || null, varianceDays: cf?.varianceDays ?? null, method: 'average speed since start', reliable: false };
  }
  const recentFinished = !grid.irregular && !submitted ? (a.velocity || []).slice(-3).map((v) => v.count) : null;

  /* ---- status ---- */
  const dims = rep.dimensions;
  const sched = scheduleRating({ spi: m.spiProxy, varianceDays: forecast.varianceDays, submitted, engineRag: dims.schedule.rag });
  const status = combineStatus({
    schedule: sched.rag, scope: dims.scope.rag, constraints: dims.constraints.rag,
    resources: dims.resources.rag, quality: dims.quality.rag, submitted,
  });
  const pct = r1(m.completionWeighted), te = r1(m.timeElapsed), spi = r2(m.spiProxy);
  const v = forecast.varianceDays;
  const vText = v == null ? '' : (v > 0 ? `${v} day${v === 1 ? '' : 's'} after the target` : v < 0 ? `${-v} day${v === -1 ? '' : 's'} before the target` : 'on the target date');
  const reasons = [];
  if (!submitted && sched.rag !== GREEN) {
    const pace = m.spiProxy != null
      ? `${pct}% done with ${te}% of the time used (pace ${spi}).`
      : 'Pace cannot be measured (the register has no start or target date).';
    const when = forecast.date ? ` Forecast finish ${forecast.date}${vText ? `, ${vText}` : ''}.` : ' No finish date can be forecast yet.';
    reasons.push(`${pace}${when}`);
  }
  const stuck = a.blockedCount + a.waitingCount;
  const pendingInputs = rep.constraints.open.filter((p) => !p.notTracked).length;
  if (dims.constraints.rag !== GREEN) {
    const bits = [];
    if (stuck) bits.push(`${stuck} task${stuck === 1 ? '' : 's'} stuck or waiting`);
    if (pendingInputs) bits.push(`${pendingInputs} input${pendingInputs === 1 ? '' : 's'} still outstanding`);
    reasons.push(bits.length ? `${bits.join(' and ')}.` : 'Some needed inputs are not fully recorded.');
  }
  if (dims.resources.rag !== GREEN) reasons.push(`Someone has ${rep.resources.maxWip} tasks in progress at once.`);
  if (dims.scope.rag !== GREEN) reasons.push(`Scope: ${dims.scope.basis}`);
  const statusNote = sched.softened
    ? `Behind the even-spread plan (pace ${spi}) but forecast to finish ${vText}, so shown as Needs attention rather than Behind.`
    : null;

  /* ---- problems with the SOURCE DATA that change how far the figures can be trusted ---- */
  const warnings = [];
  for (const f of rep.quality.findings) {
    if (f.id === 'Q-HDR') warnings.push({ id: 'Q-HDR', severity: 'RED', text: `${f.evidence} ${f.impact} ${f.correction}` });
  }
  if (!site.start) warnings.push({ id: 'NO-START', severity: 'AMBER', text: 'No start date in the register, so time used and pace cannot be measured for this site.' });
  if (!site.target) warnings.push({ id: 'NO-TARGET', severity: 'AMBER', text: 'No target submission date in the register, so the forecast cannot be compared with a target.' });
  for (const c of site.detail.ignoredColumns || []) {
    warnings.push({ id: 'COLUMN', severity: 'AMBER', text: `The column "${c.label}"${c.end ? ` (${c.end})` : ''} was treated as a milestone, not a week, and left out.` });
  }
  if (grid.irregular && !submitted) {
    warnings.push({
      id: 'WEEKS', severity: 'AMBER',
      text: `The weekly columns are not a week apart (${grid.worst.days} days between ${grid.worst.from} and ${grid.worst.to}${grid.count > 1 ? `, and ${grid.count - 1} more irregular gap${grid.count === 2 ? '' : 's'}` : ''}). The recent finishing rate would be overstated, so the forecast uses average speed since the site started instead.`,
    });
  }
  const seen = new Map();
  for (const t of site.detail.tasks) seen.set(t.id, (seen.get(t.id) || 0) + 1);
  const dupIds = [...seen.entries()].filter(([, n]) => n > 1).map(([id]) => id);
  if (dupIds.length) {
    warnings.push({
      id: 'DUP-ID', severity: 'AMBER',
      text: `Task ID${dupIds.length === 1 ? '' : 's'} ${dupIds.slice(0, 5).join(', ')}${dupIds.length > 5 ? ' and more' : ''} ${dupIds.length === 1 ? 'is' : 'are'} used by more than one task. Give each task its own ID, or status, stuck reasons and inputs may be attached to the wrong task.`,
    });
  }
  const age = m.statusDate ? Math.round((new Date(`${reportDate}T00:00:00`) - new Date(`${m.statusDate}T00:00:00`)) / 86400000) : null;
  if (!submitted && age != null && age > STALE_DAYS) {
    warnings.push({ id: 'STALE', severity: 'AMBER', text: `The latest status is for ${a.reportingWeek?.label || 'the last week'} (${m.statusDate}), ${age} days before this run.` });
  }

  const prevSite = previousModel ? (previousModel.sites || []).find((x) => x.code === site.code) : null;
  const scope = scopeSummary(site, prevSite, reportDate, (t) => statusAt(t, weekIndex));
  const scopeHits = scope.privacyLocations || [];

  return {
    ...base,
    noData: false,
    reportingWeek: a.reportingWeek?.label || null,
    statusDate: m.statusDate,
    submitted,
    overall: status,                       // the status shown to the reader (see schedule.js)
    statusWord: statusWord(status),
    statusReasons: reasons,
    statusNote,
    overallEngine: rep.overall,            // what the full tracker's own rule gives
    scheduleRag: sched.rag,
    counts: {
      total: a.taskCount, na: a.naCount, live: a.liveCount,
      finished: a.finishedCount, wip: a.wipCount, blocked: a.blockedCount,
      waiting: a.waitingCount, notStarted: a.notStartedCount,
    },
    groups: { total: groups.length, complete: groupsComplete, rows: groups },
    pctByCount: r1(m.completionCount),
    pctByWeight: pct,
    doneWeight: a.doneWeight,
    totalWeight: a.totalWeight,
    timeElapsed: te,
    spiProxy: spi,
    schedule: {
      target: site.target || null,
      forecastDate: forecast.date,
      forecastMethod: forecast.method,
      forecastReliable: forecast.reliable,
      varianceDays: forecast.varianceDays,
      recentFinished,
    },
    // "Pending" means the site's own prerequisite table says it is outstanding.
    // Template defaults the site never recorded have an UNKNOWN status; they are
    // counted separately so they neither crowd the page nor pass as confirmed gaps.
    prerequisites: {
      pending: rep.constraints.open.filter((p) => !p.notTracked).map((p) => ({
        id: p.id, name: p.name, provider: p.provider, byWeek: p.byWeek,
        status: p.status, neededFor: p.neededFor,
      })),
      notTracked: rep.constraints.open.filter((p) => p.notTracked).map((p) => ({
        id: p.id, name: p.name, provider: p.provider,
      })),
    },
    blocked: a.stuckDetail.map((x) => ({
      taskId: x.taskId, name: x.name, group: x.category, status: x.status,
      resource: x.resource, weeksStuck: x.weeksStuck, sinceWeek: x.sinceWeek,
      reason: x.reason, waitingOn: x.waitingOn, expected: x.expected, logged: x.logged,
    })),
    resources: {
      maxWip: rep.resources.maxWip,
      rows: rep.resources.rows.map((r) => ({ resource: r.resource, open: r.open, wip: r.wip, stuck: r.stuck })),
    },
    scope,
    movement,
    warnings,
    // Where the privacy scan found something, never the text itself.
    privacy: { flagged: !!rep.quality.privacy || scopeHits.length > 0, locations: [...(rep.quality.privacyLocations || []), ...scopeHits] },
    dataFindings: rep.quality.findings.length,
  };
}

/* ------------------------------------------------------------------ */
/* Overall pace                                                        */
/* ------------------------------------------------------------------ */

/**
 * Overall status.
 *
 *   pace = weight finished so far / weight that should be finished by now
 *
 * "Should be finished by now" assumes work is spread evenly between each site's
 * start and target dates, so for each site it is (total weight) x (share of time
 * used). Summed over sites, so a big site counts for more than a small one.
 *
 * The pace gives the first answer (0.95+ On track, 0.85 to 0.94 Needs attention,
 * below 0.85 Behind). Two corrections keep it honest:
 *   - Behind is shown as Needs attention when EVERY counted site is forecast to
 *     finish on or before its target (agreed rule; see schedule.js for why that
 *     forecast is only used when it can be trusted).
 *   - On track is shown as Needs attention when any counted site is itself Behind.
 *
 * Only sites still active and measurable count. Submitted sites have no time left
 * to be behind against, and sites without dates or weekly status cannot be
 * measured. The result says how many were left out, and why.
 */
export function overallPace(sites) {
  const withData = sites.filter((s) => !s.noData);
  const measurable = withData.filter((s) => !s.submitted && s.timeElapsed > 0 && s.totalWeight > 0);
  const expected = measurable.reduce((t, s) => t + s.totalWeight * (s.timeElapsed / 100), 0);
  const done = measurable.reduce((t, s) => t + s.doneWeight, 0);
  const why = (s) => {
    if (s.noData) return 'no weekly status';
    if (s.submitted) return 'already submitted';
    const ids = (s.warnings || []).map((w) => w.id);
    if (ids.includes('NO-START') || ids.includes('NO-TARGET') || s.timeElapsed == null) return 'no start or target date in the register';
    if (!(s.timeElapsed > 0)) return 'not started yet';
    return 'nothing to weigh';
  };
  const excluded = sites.filter((s) => !measurable.includes(s)).map((s) => ({ code: s.code, reason: why(s) }));
  const skipped = excluded.length;

  let rag = null, band = null, ratio = null, softened = false, raised = false;
  if (!measurable.length) {
    const allSubmitted = withData.length > 0 && withData.every((s) => s.submitted);
    rag = allSubmitted ? GREEN : null;
  } else {
    ratio = expected > 0 ? done / expected : null;
    if (ratio != null) {
      band = ratio >= PACE_BANDS.good ? GREEN : ratio >= PACE_BANDS.decent ? AMBER : RED;
      rag = band;
      const onTime = (x) => x.schedule?.varianceDays != null && x.schedule.varianceDays <= 0;
      if (rag === RED && measurable.every(onTime)) { rag = AMBER; softened = true; }
      if (rag === GREEN && measurable.some((x) => x.overall === RED)) { rag = AMBER; raised = true; }
    }
  }
  const allSubmittedWord = !measurable.length && withData.length > 0 && withData.every((s) => s.submitted);
  const word = allSubmittedWord ? 'Complete' : (rag ? statusWord(rag) : 'Not measurable');

  const basis = ratio == null
    ? (word === 'Complete' ? 'Every tracked site has been submitted.' : 'No site has both dates and weekly status, so pace cannot be measured.')
    : `Work done is ${Math.round(ratio * 100)}% of the progress expected by now (pace ${r2(ratio)}). `
      + `${softened ? 'Every counted site is forecast to finish by its target, so this reads Needs attention rather than Behind. ' : ''}`
      + `${raised ? 'At least one counted site is Behind, so this is not On track. ' : ''}`
      + `It rests on ${measurable.length} of ${sites.length} site${sites.length === 1 ? '' : 's'}.`
      + (skipped ? ` Left out: ${excluded.map((e) => `${e.code} (${e.reason})`).join(', ')}.` : '');

  return {
    word, rag, band, softened, raised, ratio: r2(ratio), doneWeight: r1(done), expectedWeight: r1(expected),
    measurableSites: measurable.length, sitesCounted: measurable.length, sitesTotal: sites.length, excluded, basis,
  };
}

/* ------------------------------------------------------------------ */
/* The whole brief                                                     */
/* ------------------------------------------------------------------ */

/**
 * @param {object} model        parseWorkbook() output
 * @param {object} opts
 * @param {string[]} opts.codes  site codes to include, in any order
 * @param {object}  [opts.previousModel]  parseWorkbook() output of last week's file
 * @param {Date}    [opts.now]  run time (injectable so tests are deterministic)
 * @param {string}  [opts.workbookName]
 */
export function buildBrief(model, opts = {}) {
  const now = opts.now || new Date();
  const wanted = new Set(opts.codes || (model.sites || []).map((s) => s.code));
  const known = new Set((model.sites || []).map((s) => s.code));
  const warnings = [...wanted].filter((c) => !known.has(c)).map((c) => `Site ${c} is not in this workbook and was skipped.`);

  // Register order, not click order, so two runs of the same selection match.
  const chosen = (model.sites || []).filter((s) => wanted.has(s.code));
  const reportDate = opts.reportDate || isoDate(now);
  const sites = chosen.map((s) => siteBrief(s, model.template, { previousModel: opts.previousModel || null, reportDate }));

  const live = sites.filter((s) => !s.noData);
  const sum = (f) => live.reduce((t, s) => t + f(s), 0);
  const totalWeight = sum((s) => s.totalWeight);
  const doneWeight = sum((s) => s.doneWeight);

  const flagged = sites.filter((s) => s.privacy?.flagged).map((s) => s.code);

  // Pace in last week's file, for the same sites, so "Behind" can say whether it is getting better.
  const pace = overallPace(sites);
  if (opts.previousModel) {
    const prevSites = (opts.previousModel.sites || []).filter((x) => wanted.has(x.code))
      .map((x) => siteBrief(x, opts.previousModel.template, { previousModel: null, reportDate }));
    const before = overallPace(prevSites);
    if (before.ratio != null && pace.ratio != null) {
      const change = r2(pace.ratio - before.ratio);
      const direction = change >= 0.02 ? 'improving' : change <= -0.02 ? 'slipping' : 'steady';
      pace.trend = { before: before.ratio, now: pace.ratio, change, direction,
        text: `Pace was ${before.ratio} in the previous file and is ${pace.ratio} now: ${direction}.` };
    }
  }

  return {
    kind: 'bim-tracker-lite.brief',
    version: 1,
    title: {
      runAt: now.toISOString(),
      reportDate,
      workbook: opts.workbookName || null,
      sites: sites.map((s) => s.code),
      siteCount: sites.length,
    },
    sites,
    portfolio: {
      sitesWithData: live.length,
      sitesWithoutData: sites.length - live.length,
      totals: {
        tasks: sum((s) => s.counts.live),
        finished: sum((s) => s.counts.finished),
        wip: sum((s) => s.counts.wip),
        blocked: sum((s) => s.counts.blocked),
        waiting: sum((s) => s.counts.waiting),
        notStarted: sum((s) => s.counts.notStarted),
        groupsComplete: sum((s) => s.groups.complete),
        groupsTotal: sum((s) => s.groups.total),
      },
      overallPctByWeight: totalWeight > 0 ? r1((doneWeight / totalWeight) * 100) : null,
      pace,
      chart: live.map((s) => ({
        code: s.code, pctByWeight: s.pctByWeight, timeElapsed: s.timeElapsed, rag: s.overall, submitted: s.submitted,
      })),
    },
    dataWarnings: sites.flatMap((s) => (s.warnings || []).map((w) => ({ site: s.code, ...w })))
      .sort((x, y) => (x.severity === y.severity ? 0 : x.severity === 'RED' ? -1 : 1)),
    previousSource: opts.previousModel ? 'uploaded' : 'same-workbook',
    privacy: { flagged: flagged.length > 0, sites: flagged },
    warnings,
  };
}

/* ------------------------------------------------------------------ */
/* Fallback conclusion (no AI)                                         */
/* ------------------------------------------------------------------ */

/**
 * A plain, rule-based summary used when the AI is unavailable or has not been
 * run. Labelled as the engine's in the UI. It states facts; it does not advise.
 */
export function engineSummary(brief) {
  const lines = [];
  const p = brief.portfolio.pace;
  lines.push(p.ratio != null
    ? `Overall: ${p.word.toLowerCase()}. Work done is ${Math.round(p.ratio * 100)}% of the progress expected by now.${p.trend ? ` ${p.trend.text}` : ''}`
    : `Overall: ${p.word.toLowerCase()}.`);

  for (const s of brief.sites) {
    if (s.noData) { lines.push(`${s.code}: no progress data (${s.reason})`); continue; }
    const bits = [];
    if (s.overall !== GREEN) bits.push(statusWord(s.overall).toLowerCase());
    if (s.schedule.varianceDays > 0 && s.schedule.forecastDate) {
      bits.push(`forecast ${s.schedule.forecastDate} is ${s.schedule.varianceDays} days after the ${s.schedule.target} target`);
    }
    const stuck = s.counts.blocked + s.counts.waiting;
    if (stuck) bits.push(`${stuck} task${stuck === 1 ? '' : 's'} stuck or waiting`);
    if (s.prerequisites.pending.length) bits.push(`${s.prerequisites.pending.length} prerequisite${s.prerequisites.pending.length === 1 ? '' : 's'} pending`);
    if (bits.length) lines.push(`${s.code}: ${bits.join('; ')}.`);
  }
  return lines;
}
