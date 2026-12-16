/**
 * AI layer verification. No network and no key: fetch is stubbed.
 *
 * Checks the boundary the app depends on:
 *   - the model is given figures for the selected sites only, nothing else;
 *   - its reply is cut back to the selected sites before it reaches the page;
 *   - one request covers every site;
 *   - the retry, rate-limit, bad-key, fallback and cancel rules behave;
 *   - the API key travels in a header, never in the request body.
 *
 * Run: node tools/verify-ai.mjs
 */

import { createRequire } from 'node:module';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { fixtureWorkbook, variantWorkbook } from './fixture.mjs';

const root = path.dirname(path.dirname(fileURLToPath(import.meta.url)));
const XLSX = createRequire(import.meta.url)(path.join(root, 'assets/vendor/xlsx.full.min.js'));
global.window = { XLSX };
const memStore = () => {
  const m = new Map();
  return { getItem: (k) => (m.has(k) ? m.get(k) : null), setItem: (k, v) => m.set(k, String(v)), removeItem: (k) => m.delete(k), clear: () => m.clear() };
};
global.localStorage = memStore();
global.sessionStorage = memStore();

const { readWorkbook, parseWorkbook, STATUS } = await import('../js/core/parser.js');
const { buildBrief } = await import('../js/core/brief.js');
const AI = await import('../js/core/ai.js');
const S = await import('../js/core/session.js');
const T = await import('../js/core/tokens.js');

let pass = 0, fail = 0;
const failures = [];
const check = (name, cond, detail = '') => {
  if (cond) pass++;
  else { fail++; failures.push(`${name}${detail ? ` — ${detail}` : ''}`); }
};

const buf = XLSX.write(fixtureWorkbook(XLSX, STATUS), { type: 'array', bookType: 'xlsx' });
const model = parseWorkbook(await readWorkbook({ name: 'f.xlsx', arrayBuffer: async () => buf }));
const NOW = new Date(2026, 1, 16, 9, 30);
const briefOne = buildBrief(model, { codes: ['F-01'], now: NOW });
const briefBoth = buildBrief(model, { codes: ['F-01', 'F-02'], now: NOW });

/* --------------------------- fetch stub --------------------------- */
const okBody = (obj) => ({
  candidates: [{ content: { parts: [{ text: typeof obj === 'string' ? obj : JSON.stringify(obj) }] } }],
  usageMetadata: { promptTokenCount: 100, candidatesTokenCount: 50, totalTokenCount: 150 },
});
const res = (status, body, headers = {}) => ({
  ok: status >= 200 && status < 300, status,
  headers: { get: (k) => headers[String(k).toLowerCase()] ?? null },
  text: async () => (typeof body === 'string' ? body : JSON.stringify(body)),
  json: async () => body,
});
const GOOD = { headline: 'F-01 is behind.', sites: [{ site: 'F-01', verdict: 'Will miss target', reason: 'Pace is 0.61.', action: 'Clear the two stuck tasks.' }], reallocation: null };
let calls = [];
const stub = (handler) => {
  calls = [];
  global.fetch = async (url, opts) => { calls.push({ url, opts, body: opts?.body ? JSON.parse(opts.body) : null }); return handler(calls.length, url, opts); };
};
const SETTINGS = { provider: 'gemini', model: 'model-a', fallbackModel: '', maxTokens: 2048 };
const reset = () => { AI.clearOverloadMemory(); AI._setOverloadWaits([1, 1, 1, 1]); S.setApiKey('TEST-KEY-123', false); T.resetUsage(); T.resetRequests('gemini'); };

/* ---------------------------- 1. the payload ---------------------------- */
{
  const p = AI.buildConclusionPayload(briefOne);
  const s = p.sites[0];
  check('payload names the site', s.site === 'F-01' && p.siteCodes.join() === 'F-01');
  check('payload carries the counts, in plain terms', s.tasks.done === 4 && s.tasks.inProgress === 2 && s.tasks.stuck === 1 && s.tasks.waitingOnOthers === 1 && s.tasks.notStarted === 2);
  check('payload carries the stuck tasks with reasons', s.blockedOrWaitingTasks.length === 2 && s.blockedOrWaitingTasks.some((t) => t.reason === 'Ceiling void zones not confirmed'));
  check('payload carries the pending prerequisite', s.prerequisitesPending.length === 1 && s.prerequisitesPending[0].id === 'P02');
  check('payload lists only unfinished groups', s.unfinishedGroups.length === 1 && s.unfinishedGroups[0].group === 'Modelling');
  check('a one-site payload does not contain the other site', !JSON.stringify(p).includes('F-02'));
  const both = AI.buildConclusionPayload(briefBoth);
  check('a two-site payload covers both', both.sites.length === 2 && both.siteCodes.join() === 'F-01,F-02');
  check('a site with no data is passed as such, not invented', both.sites[1].noData === true && /no detail sheet/.test(both.sites[1].reason));
  const prev = AI.previewPayload({ payload: p, settings: SETTINGS });
  check('preview shows destination and model', prev.destination === 'Google Gemini' && prev.model === 'model-a');
  check('preview prompt contains the data', prev.prompt.includes('"F-01"') && prev.prompt.includes('DATA'));
  check('system prompt forbids recalculation', /Do NOT recalculate/.test(prev.system));
  check('system prompt confines the model to the listed sites', /Mention ONLY the sites listed/.test(prev.system));
  check('preview estimates size', prev.estimatedInputTokens > 100 && prev.bytes > 500);
}

/* ------------------------ 2. checking the reply ------------------------ */
{
  const others = ['F-02'];
  const v = AI.validateConclusion(GOOD, ['F-01'], others);
  check('a good reply passes untouched', v.issues.length === 0 && v.sites.length === 1 && v.headline === 'F-01 is behind.');

  const stray = AI.validateConclusion({ ...GOOD, sites: [...GOOD.sites, { site: 'F-02', verdict: 'On track', reason: 'fine', action: null }] }, ['F-01'], others);
  check('an entry for an unselected site is dropped', stray.sites.length === 1 && stray.sites[0].site === 'F-01');
  check('and the drop is reported', stray.issues.some((i) => /F-02/.test(i) && /dropped/.test(i)));

  const leakText = AI.validateConclusion({ ...GOOD, reallocation: 'Move R2 from F-02 to F-01.' }, ['F-01'], others);
  check('advice that names an unselected site is removed', leakText.reallocation === null && leakText.issues.some((i) => /reallocation/.test(i) && /F-02/.test(i)));
  const leakHead = AI.validateConclusion({ ...GOOD, headline: 'Unlike F-02, F-01 is late.' }, ['F-01'], others);
  check('a headline that names an unselected site is removed', leakHead.headline === '');
  const leakReason = AI.validateConclusion({ headline: 'x', sites: [{ site: 'F-01', verdict: 'At risk', reason: 'Worse than F-02.', action: null }] }, ['F-01'], others);
  check('a reason that names an unselected site is blanked', leakReason.sites[0].reason === '');
  const near = AI.validateConclusion({ headline: 'Item F-021 is unrelated.', sites: GOOD.sites }, ['F-01'], others);
  check('a longer code that merely starts with another is not a leak', near.headline === 'Item F-021 is unrelated.');

  const missing = AI.validateConclusion({ headline: 'x', sites: [] }, ['F-01'], others);
  check('a site the model skipped is reported', missing.issues.some((i) => /no conclusion for F-01/.test(i)));

  const odd = AI.validateConclusion({ headline: 'x', sites: [{ site: 'F-01', verdict: 'running late', reason: 'r', action: 'null' }] }, ['F-01'], others);
  check('an unexpected verdict is mapped, and says so', odd.sites[0].verdict === 'Will miss target' && odd.issues.some((i) => /running late/.test(i)));
  check('the text "null" as an action means no action', odd.sites[0].action === null);
  const vague = AI.validateConclusion({ headline: 'x', sites: [{ site: 'F-01', verdict: '???', reason: 'r' }] }, ['F-01'], others);
  check('an unreadable verdict falls back to "Cannot tell"', vague.sites[0].verdict === 'Cannot tell');

  const long = AI.validateConclusion({ headline: 'h'.repeat(900), sites: [{ site: 'F-01', verdict: 'On track', reason: 'r'.repeat(900) }] }, ['F-01'], others);
  check('over-long text is clipped', long.headline.length <= 300 && long.sites[0].reason.length <= 400);
  const dup = AI.validateConclusion({ headline: 'x', sites: [GOOD.sites[0], { ...GOOD.sites[0], reason: 'second' }] }, ['F-01'], others);
  check('a duplicate site entry is ignored', dup.sites.length === 1 && dup.sites[0].reason === 'Pace is 0.61.');
  let threw = false;
  try { AI.validateConclusion('nonsense', ['F-01'], others); } catch { threw = true; }
  check('a reply that is not an object is rejected', threw);
  check('parseModelJson reads fenced JSON', AI.parseModelJson('```json\n{"a":1}\n```').a === 1);
  check('parseModelJson reads JSON wrapped in prose', AI.parseModelJson('Here you go: {"a":2} thanks').a === 2);
}

/* ----------------------------- 3. calling ----------------------------- */
{
  reset();
  stub(() => res(200, okBody(GOOD)));
  const payload = AI.buildConclusionPayload(briefBoth);
  const out = await AI.run({ payload, settings: SETTINGS });
  check('one request covers both sites', calls.length === 1, String(calls.length));
  check('the request goes to the chosen model', calls[0].url.includes('/models/model-a:generateContent'));
  check('the key is sent as a header', calls[0].opts.headers['x-goog-api-key'] === 'TEST-KEY-123');
  check('the key is not in the request body', !JSON.stringify(calls[0].body).includes('TEST-KEY-123'));
  check('the key is not in the URL', !calls[0].url.includes('TEST-KEY-123'));
  check('the body carries both sites', JSON.stringify(calls[0].body).includes('F-02'));
  check('the reply is parsed', out.result.headline === 'F-01 is behind.' && out.model === 'model-a' && out.fellBack === false);
  check('provider-reported tokens are used', out.tokens.input === 100 && out.tokens.output === 50 && out.tokens.estimated === false, JSON.stringify(out.tokens));
  check('usage is recorded', T.getUsage().total === 150 && T.getUsage().calls === 1, JSON.stringify(T.getUsage()));
}
{
  reset();
  S.clearApiKey();
  stub(() => res(200, okBody(GOOD)));
  let msg = '';
  try { await AI.run({ payload: {}, settings: SETTINGS }); } catch (e) { msg = e.message; }
  check('no key: refuses before any request', /No API key/.test(msg) && calls.length === 0);
}
{
  reset();
  stub(() => res(429, { error: { message: 'quota' } }, { 'retry-after': '30' }));
  let e1;
  try { await AI.run({ payload: {}, settings: SETTINGS }); } catch (e) { e1 = e; }
  check('429 fails at once, with no retry', calls.length === 1 && e1?.status === 429, `${calls.length} calls`);
  check('429 says it is your limit and honours Retry-After', /your account's limit/.test(e1?.message) && /30s/.test(e1?.message), e1?.message);
}
{
  reset();
  stub(() => res(401, { error: { message: 'bad key' } }));
  let e1;
  try { await AI.run({ payload: {}, settings: SETTINGS }); } catch (e) { e1 = e; }
  check('401 says the key was rejected, no retry', calls.length === 1 && /rejected the API key/.test(e1?.message));
  stub(() => res(404, { error: { message: 'no model' } }));
  try { await AI.run({ payload: {}, settings: SETTINGS }); } catch (e) { e1 = e; }
  check('404 says the model name is stale', /does not recognise the model name/.test(e1?.message) && e1.status === 404);
}
{
  reset();
  stub(() => res(503, { error: { message: 'overloaded' } }));
  let e1;
  try { await AI.run({ payload: {}, settings: SETTINGS }); } catch (e) { e1 = e; }
  check('overload retries five times in all', calls.length === 5, String(calls.length));
  check('overload error is flagged and explained', e1?.overloaded === true && /not your quota/.test(e1.message));
  check('every retry counts as a request', T.requestWindows('gemini').lastMinute === 5, JSON.stringify(T.requestWindows('gemini')));
}
{
  reset();
  stub((n) => (n < 3 ? res(503, { error: { message: 'busy' } }) : res(200, okBody(GOOD))));
  const statuses = [];
  const out = await AI.run({ payload: {}, settings: SETTINGS, onStatus: (s) => { if (s) statuses.push(s); } });
  check('it recovers when the server comes back', out.result.headline === 'F-01 is behind.' && calls.length === 3);
  check('progress is reported while waiting', statuses.length >= 2 && statuses[0].attempt === 2 && /busy/.test(statuses[0].why), JSON.stringify(statuses[0]));
}
{
  // Fallback model
  reset();
  const withFb = { ...SETTINGS, fallbackModel: 'model-b' };
  stub((n, url) => (url.includes('model-a') ? res(503, { error: { message: 'busy' } }) : res(200, okBody(GOOD))));
  const out = await AI.run({ payload: {}, settings: withFb });
  const aCalls = calls.filter((c) => c.url.includes('model-a')).length;
  check('with a fallback, the main model gets only two tries', aCalls === 2, String(aCalls));
  check('the fallback answers and the page is told', out.model === 'model-b' && out.fellBack === true && out.requestedModel === 'model-a');
  const marks = AI.overloadedModels();
  check('the overloaded model is remembered', marks.length === 1 && marks[0].model === 'model-a');
  // second run skips the primary
  stub(() => res(200, okBody(GOOD)));
  const out2 = await AI.run({ payload: {}, settings: withFb });
  check('a remembered overload skips straight to the fallback', calls.length === 1 && calls[0].url.includes('model-b') && out2.skippedPrimary === true);
}
{
  reset();
  const withFb = { ...SETTINGS, fallbackModel: 'model-b' };
  stub(() => res(503, { error: { message: 'busy' } }));
  let e1;
  try { await AI.run({ payload: {}, settings: withFb }); } catch (e) { e1 = e; }
  check('when both models are down it says both were tried', /Both models are overloaded/.test(e1?.message) && e1.bothModels?.join() === 'model-a,model-b', e1?.message);
}
{
  reset();
  stub((n, url) => (url.includes('model-a') ? res(401, { error: { message: 'bad' } }) : res(200, okBody(GOOD))));
  let e1;
  try { await AI.run({ payload: {}, settings: { ...SETTINGS, fallbackModel: 'model-b' } }); } catch (e) { e1 = e; }
  check('a bad key does not switch models', /rejected the API key/.test(e1?.message) && calls.length === 1);
}
{
  reset();
  stub(() => res(200, okBody(GOOD)));
  const ctrl = new AbortController();
  ctrl.abort();
  let e1;
  try { await AI.run({ payload: {}, settings: SETTINGS, signal: ctrl.signal }); } catch (e) { e1 = e; }
  check('a cancel before sending makes no request', e1 instanceof AI.CancelledError && calls.length === 0);
}
{
  reset();
  stub(() => res(200, { candidates: [{ content: { parts: [{ text: '' }] } }] }));
  let e1;
  try { await AI.run({ payload: {}, settings: SETTINGS }); } catch (e) { e1 = e; }
  check('an empty reply is reported, not treated as success', /empty response/.test(e1?.message));
  stub(() => res(200, okBody('this is not json at all')));
  try { await AI.run({ payload: {}, settings: SETTINGS }); } catch (e) { e1 = e; }
  check('a reply that is not JSON is reported', /valid JSON/.test(e1?.message));
}


/* ----------------- 4. the model is told about weak data ----------------- */
{
  const { dropMilestoneColumns } = await import('../js/core/normalise.js');
  const vbuf = XLSX.write(variantWorkbook(XLSX, STATUS), { type: 'array', bookType: 'xlsx' });
  const vm = dropMilestoneColumns(parseWorkbook(await readWorkbook({ name: 'v.xlsx', arrayBuffer: async () => vbuf })));
  const vb = buildBrief(vm, { codes: ['F-01', 'F-03'], now: NOW });
  const p = AI.buildConclusionPayload(vb);
  const s3 = p.sites.find((s) => s.site === 'F-03');
  check('a site with source-data problems carries them to the model', Array.isArray(s3.dataWarnings) && s3.dataWarnings.some((w) => /Sheet header code = F-01; register row = F-03/.test(w)), JSON.stringify(s3.dataWarnings));
  check('a clean site carries none', p.sites.find((s) => s.site === 'F-01').dataWarnings === undefined);
  const sys = AI.previewPayload({ payload: p, settings: SETTINGS }).system;
  check('the system prompt tells it not to hide data warnings', /dataWarnings/.test(sys) && /never hide them/.test(sys));
  check('and not to present pace as a verdict on every site', /paceCountsSites/.test(sys) && /Do not present it as a verdict on all/.test(sys));
}


/* ------------- 5. the lenses, the vocabulary, and scope reach the model ------------- */
{
  const p = AI.buildConclusionPayload(briefOne);
  const s1 = p.sites[0];
  const sys = AI.previewPayload({ payload: p, settings: SETTINGS }).system;
  check('the model is told a dash in scope means nothing is left, and not to invent', /"-" in the workbook means nothing is left/.test(sys) && /never invent what a scope point means/.test(sys));
  check('the schema asks for the plain verdict words', AI.buildPrompt(p).includes('On track | Needs attention | Will miss target | Cannot tell'));
  const v = (verdict) => AI.validateConclusion({ headline: 'h', sites: [{ site: 'F-01', verdict, reason: 'r' }] }, ['F-01'], []).sites[0].verdict;
  check('"At risk" or "behind" from the model is read as Needs attention', v('At risk') === 'Needs attention' && v('behind plan') === 'Needs attention' && v('Needs attention') === 'Needs attention');
  check('"will miss" or "late" is read as Will miss target', v('Will miss target') === 'Will miss target' && v('running late') === 'Will miss target');

  // an irregular grid and scope, through to the payload
  const { attachScope } = await import('../js/core/scope.js');
  const vbuf = XLSX.write(variantWorkbook(XLSX, STATUS), { type: 'array', bookType: 'xlsx' });
  const wb = await readWorkbook({ name: 'v.xlsx', arrayBuffer: async () => vbuf });
  const { dropMilestoneColumns } = await import('../js/core/normalise.js');
  const vm = attachScope(dropMilestoneColumns(parseWorkbook(wb)), wb);
  vm.sites.find((s) => s.code === 'F-03').detail.weeks[2].end = '2026-01-30';
  const vb = buildBrief(vm, { codes: ['F-01', 'F-03'], now: NOW });
  const pp = AI.buildConclusionPayload(vb);
  const f03 = pp.sites.find((s) => s.site === 'F-03');
  check('scope reaches the model: summary, pending points, ages', f03.scope.summary === '3 scope items: 1 clear, 1 with a pending point, 1 not yet updated.' && f03.scope.pendingPoints.length === 2, JSON.stringify(f03.scope));
  const wall = f03.scope.pendingPoints.find((x) => x.no === '1');
  check('a pending point carries its text and how long it has waited', wall.pending === 'Bld details in pending' && wall.daysWaiting === 88 && wall.item === 'Wall details', JSON.stringify(wall));
  check('a not-yet-updated item is passed as such', f03.scope.pendingPoints.find((x) => x.no === '2').pending === 'not yet updated');
  check('cleared scope items are only counted, not sent', !JSON.stringify(f03.scope).includes('Foundations plan'));
  check('a site with no Scope table sends no scope block', pp.sites.find((s) => s.site === 'F-01').scope === undefined);
}


/* ------------- 6. the model gets what the page shows: no pace, no forecast ------------- */
{
  const p = AI.buildConclusionPayload(briefOne);
  const s1 = p.sites[0];
  const text = JSON.stringify(p);
  check('completion, submission date and days left are given', s1.percentComplete === 45.5 && s1.submissionDate === '2026-03-01' && s1.daysToSubmission === 13);
  check('whether work happened since the last update is given, with the date compared with', s1.workSinceLastUpdate.worked === false && s1.workSinceLastUpdate.tasksChanged === 0 && s1.workSinceLastUpdate.since === '2026-02-08', JSON.stringify(s1.workSinceLastUpdate));
  check('who is working is given', JSON.stringify(s1.resourcesWorking) === '["R2","R3","R4"]');
  check('the overall figure is the simple average', p.overall.averagePercentComplete === 45.5 && p.overall.sitesCounted === 1);
  check('no pace, forecast, status word or time-used figure is sent', !/pace|forecast|statusBecause|statusNote|percentTimeElapsed|daysForecast|finishedInLast3Weeks|RED|AMBER|GREEN/.test(text) && !('status' in s1) && !('status' in p.overall), text.match(/pace|forecast|statusBecause|percentTimeElapsed|daysForecast|finishedInLast3Weeks|RED|AMBER|GREEN/)?.[0]);
  const sys = AI.previewPayload({ payload: p, settings: SETTINGS }).system;
  check('the model is told it has no pace or forecast, and not to invent one', /NOT given a pace or a forecast finish date, and you must not invent one/.test(sys));
  check('the model is told what to judge from', /percentComplete, daysToSubmission/.test(sys) && /workSinceLastUpdate/.test(sys));
  check('the model is told to say "Cannot tell" when a judgement needs a rate it lacks', /Where a judgement would need a rate you do not have, say "Cannot tell"/.test(sys));
  check('the model is told the colour bands so it does not contradict the page', /red below 30%, orange 30 to under 60%, green 60 to under 90%, blue 90% and above/.test(sys));
  check('the old status vocabulary is gone from the instructions', !/On track, Needs attention or Behind|forecastReliable|paceVsPlan/.test(sys));
  const wk = (await (async () => { const m = await (async () => { const buf = XLSX.write(fixtureWorkbook(XLSX, STATUS), { type: 'array', bookType: 'xlsx' }); return parseWorkbook(await readWorkbook({ name: 'f.xlsx', arrayBuffer: async () => buf })); })(); m.sites[0].detail.tasks.find((t) => t.id === 'T020-07').weekly[5] = STATUS.WIP; return buildBrief(m, { codes: ['F-01'], now: NOW }); })());
  const w = AI.buildConclusionPayload(wk).sites[0].workSinceLastUpdate;
  check('a task started this week is passed as work', w.worked === true && w.tasksChanged === 1 && w.started === 1, JSON.stringify(w));
  const fb = new Blob([JSON.stringify(briefOne)]).size;
  check('a first update is passed as "nothing to compare with", not as no work', (() => {
    const fake = JSON.parse(JSON.stringify(briefOne));
    fake.sites[0].activity = { known: false, reason: 'first update, so there is nothing earlier to compare with' };
    const x = AI.buildConclusionPayload(fake).sites[0].workSinceLastUpdate;
    return x.worked === null && /first update/.test(x.note);
  })());
}

console.log(`\n${pass} passed, ${fail} failed`);
if (fail) {
  console.log('\nFAILURES:');
  for (const f of failures) console.log('  ✗ ' + f);
  process.exit(1);
}
console.log('\nAI layer verified.');
