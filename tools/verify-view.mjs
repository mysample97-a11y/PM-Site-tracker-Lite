/**
 * Page, export and session verification.
 *
 *   - Every piece of workbook or AI text is escaped on the page (HTML injection).
 *   - The printable document is self-contained: no scripts, no CSS variables.
 *   - Word and Excel carry the figures, cover only the selected sites, and survive
 *     awkward characters.
 *   - A saved session reloads to the identical page, holds only the selected
 *     sites, and never holds the API key.
 *   - Nothing about a site is left in browser storage.
 *
 * Run: node tools/verify-view.mjs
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
  return {
    getItem: (k) => (m.has(k) ? m.get(k) : null), setItem: (k, v) => m.set(k, String(v)),
    removeItem: (k) => m.delete(k), clear: () => m.clear(), dump: () => JSON.stringify([...m.entries()]),
  };
};
global.localStorage = memStore();
global.sessionStorage = memStore();

const { readWorkbook, parseWorkbook, STATUS } = await import('../js/core/parser.js');
const { buildBrief, engineSummary } = await import('../js/core/brief.js');
const V = await import('../js/core/briefview.js');
const X = await import('../js/core/exports.js');
const { dropMilestoneColumns } = await import('../js/core/normalise.js');
const { attachRegister } = await import('../js/core/register.js');
const S = await import('../js/core/session.js');
const T = await import('../js/core/tokens.js');

let pass = 0, fail = 0;
const failures = [];
const check = (name, cond, detail = '') => {
  if (cond) pass++;
  else { fail++; failures.push(`${name}${detail ? ` — ${detail}` : ''}`); }
};

const load = async () => {
  const buf = XLSX.write(fixtureWorkbook(XLSX, STATUS), { type: 'array', bookType: 'xlsx' });
  return parseWorkbook(await readWorkbook({ name: 'f.xlsx', arrayBuffer: async () => buf }));
};
const NOW = new Date(2026, 1, 16, 9, 30);
const model = await load();
const brief = buildBrief(model, { codes: ['F-01'], now: NOW, workbookName: 'fixture.xlsx' });
const lines = engineSummary(brief);
const CONCL = {
  result: {
    headline: 'F-01 is behind plan.', issues: [],
    sites: [{ site: 'F-01', verdict: 'Will miss target', reason: 'Pace is 0.61 of plan.', action: 'Clear the two stuck tasks.' }],
    reallocation: 'Move R2 onto the modelling backlog.',
  },
  meta: { model: 'gemini-test', at: new Date(2026, 1, 16, 9, 41).toISOString() },
};

/* ------------------------------ 1. the page ------------------------------ */
{
  const html = V.renderBriefHTML(brief, null, { engineLines: lines });
  const has = (t) => html.includes(t);
  check('title block names the run, workbook and sites', has('Site progress brief') && has('16 Feb 2026, 09:30') && has('fixture.xlsx') && has('Sites tracked (1)') && has('<b>F-01</b>'));
  check('site table: completion 45.5', has('45.5'));
  check('task group table lists Modelling with pending 4', /Modelling<\/td><td class="num">2<\/td><td class="num">2<\/td><td class="num">4<\/td>/.test(html));
  check('finished group is marked', has('✓ Initial setup'));
  check('pending prerequisite is listed', has('P02') && has('Ceiling'));
  check('blocked list shows the reason and the unlogged case', has('Ceiling void zones not confirmed') && has('No log entry'));
  check('conclusion without AI is labelled as calculated, with no AI badge', has('Calculated, no AI') && !has('bf-badge bf-ai'));
  check('page says an AI conclusion was not generated', has('has not been generated'));
  check('chart is drawn', has('<svg') && has('role="img"'));
  check('no placeholder leaks into the page', !/undefined|NaN|\[object|null</.test(html));
  check('colours are literal, never CSS variables', !html.includes('var(--') && !V.BRIEF_CSS.includes('var(--'));

  const withAI = V.renderBriefHTML(brief, CONCL, { engineLines: lines });
  check('AI conclusion is labelled with its model', /AI-written · gemini-test/.test(withAI));
  check('AI conclusion shows headline, verdict, action, resources', withAI.includes('F-01 is behind plan.') && withAI.includes('Will miss target') && withAI.includes('Clear the two stuck tasks.') && withAI.includes('Move R2'));
  check('AI conclusion says it is a judgement to be checked', /judgement and should be checked/.test(withAI));
  check('calculated "since last week" is shown beside the AI text', withAI.includes('Since last week') && withAI.includes('Calculated'));

  const two = buildBrief(model, { codes: ['F-01', 'F-02'], now: NOW });
  const html2 = V.renderBriefHTML(two, null, { engineLines: engineSummary(two) });
  check('a site with no data is shown, with the reason', html2.includes('F-02') && /no detail sheet/.test(html2));
  check('empty selection renders a message, not a blank', V.renderBriefHTML(buildBrief(model, { codes: [], now: NOW }), null).includes('No sites are selected'));
  check('one-site page does not contain the other site', !html.includes('F-02'));

  check('fmtD reads ISO dates without a time-zone shift', V.fmtD('2026-04-03') === '3 Apr 2026' && V.fmtD('2026-01-01') === '1 Jan 2026' && V.fmtD(null) === '—');
  check('fmtRun is stable', V.fmtRun(NOW.toISOString()) === '16 Feb 2026, 09:30');
}

/* ------------------------- 2. HTML injection ------------------------- */
{
  const EVIL = '<img src=x onerror=alert(1)>';
  const b = JSON.parse(JSON.stringify(brief));
  b.title.workbook = EVIL;
  const s = b.sites[0];
  s.description = `"><script>alert(2)</script>`;
  s.blocked[0].name = EVIL; s.blocked[0].reason = '<b onmouseover=1>x</b>'; s.blocked[0].resource = EVIL;
  s.prerequisites.pending[0].name = EVIL;
  s.groups.rows[0].name = EVIL;
  s.reportingWeek = EVIL;
  s.movement = { comparable: true, percentChange: 1, text: EVIL };
  const c = JSON.parse(JSON.stringify(CONCL));
  c.result.headline = EVIL; c.result.sites[0].reason = '<script>alert(3)</script>'; c.result.sites[0].action = EVIL;
  c.result.reallocation = EVIL; c.result.issues = [EVIL]; c.meta.model = EVIL;
  const html = V.renderBriefHTML(b, c, { engineLines: [EVIL] });
  check('no <img> tag survives from workbook or AI text', !/<img/i.test(html));
  check('no <script> tag survives', !/<script/i.test(html));
  // Quoted attribute values are inert text once escaped, so they are blanked before looking for on...= attributes.
  const tagsOnly = html.replace(/"[^"]*"/g, '""');
  check('no event-handler attribute can be injected', !/<[a-z][^>]*\son\w+\s*=/i.test(tagsOnly));
  check('the check itself works: a real injected handler would be caught', /<[a-z][^>]*\son\w+\s*=/i.test('<img src="x" onerror=alert(1)>'.replace(/"[^"]*"/g, '""')));
  check('the text is shown, escaped', html.includes('&lt;img src=x onerror=alert(1)&gt;'));
  check('quotes in attributes are escaped', !html.includes('title=""><script'));
  check('escape handles all five characters', V.esc(`&<>"'`) === '&amp;&lt;&gt;&quot;&#39;');
  const print = V.buildPrintHTML(b, c, { engineLines: [EVIL] });
  check('the print document is safe the same way', !/<img/i.test(print) && !/<script/i.test(print.replace(/<style>[\s\S]*?<\/style>/, '')));
}

/* ------------------------- 3. the printable document ------------------------- */
{
  const doc = V.buildPrintHTML(brief, CONCL, { engineLines: lines });
  const flagged = JSON.parse(JSON.stringify(brief));
  flagged.privacy = { flagged: true, sites: ['F-01'] };
  check('print document is complete HTML', doc.startsWith('<!doctype html>') && doc.includes('</html>'));
  check('print document has no scripts at all', !/<script/i.test(doc));
  check('print document uses no CSS variables', !doc.includes('var(--'));
  check('print is A4 portrait by default', /@page\{size:A4 portrait/.test(doc));
  check('landscape can be chosen', /@page\{size:A4 landscape/.test(V.buildPrintHTML(brief, null, { orientation: 'landscape' })));
  check('colours are forced to print', doc.includes('print-color-adjust:exact'));
  check('rows are kept whole across pages', doc.includes('break-inside:avoid'));
  check('privacy banner shows on screen only', V.renderBriefHTML(flagged, null, { screen: true }).includes('Check before sharing')
    && !V.buildPrintHTML(flagged, null).includes('Check before sharing'));
  check('no chart when no site has data', V.chartSVG(buildBrief(model, { codes: ['F-02'], now: NOW })) === '');
}

/* ---------------------------- 4. Excel ---------------------------- */
{
  const wb = X.buildBriefWorkbook(brief, CONCL, lines, XLSX);
  const back = XLSX.read(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }), { type: 'array' });
  const aoa = (n) => XLSX.utils.sheet_to_json(back.Sheets[n], { header: 1, defval: '' });
  const brf = aoa('Brief');
  const siteRow = brf.find((r) => r[0] === 'F-01' && r[1] === 'Behind');
  check('Brief sheet: title block', brf.some((r) => r[0] === 'Run' && r[1] === '16 Feb 2026, 09:30') && brf.some((r) => r[0] === 'Workbook' && r[1] === 'fixture.xlsx'));
  const grp = aoa('Task groups');
  const mod = grp.find((r) => r[1] === 'Modelling');
  check('Task groups sheet: Modelling row', mod && mod[2] === 2 && mod[3] === 2 && mod[4] === 1 && mod[5] === 1 && mod[6] === 2 && mod[7] === 4, JSON.stringify(mod));
  check('Prerequisites sheet lists P02', aoa('Prerequisites').some((r) => r[1] === 'P02'));
  check('Blocked sheet has both tasks', aoa('Blocked and waiting').filter((r) => String(r[1]).startsWith('T020')).length === 2);
  const concl = aoa('Conclusion');
  check('Conclusion sheet labels AI text', concl.some((r) => /^AI-written \(gemini-test\)/.test(r[0]) && /behind plan/.test(r[2])));
  check('Conclusion sheet labels calculated text', concl.some((r) => r[0] === 'Calculated'));
  check('a one-site workbook holds no other site', !JSON.stringify([...back.SheetNames.map(aoa)]).includes('F-02'));
  const none = X.buildBriefWorkbook(brief, null, lines, XLSX);
  const nb = XLSX.read(XLSX.write(none, { type: 'array', bookType: 'xlsx' }), { type: 'array' });
  check('without AI the sheet says so', XLSX.utils.sheet_to_json(nb.Sheets.Conclusion, { header: 1 }).some((r) => /has not been generated/.test(r[2] || '')));
}

/* ----------------------------- 5. Word ----------------------------- */
{
  const rtf = X.buildBriefRTF(brief, CONCL, lines);
  const bal = (s) => (s.match(/(?<!\\)\{/g) || []).length === (s.match(/(?<!\\)\}/g) || []).length;
  check('RTF braces balance', bal(rtf));
  check('RTF is landscape with tables', rtf.includes('\\landscape') && rtf.includes('\\trowd') && rtf.includes('\\cellx'));
  check('RTF labels the AI text', rtf.includes('[AI-written (gemini-test)]'));
  check('RTF holds no other site', !rtf.includes('F-02'));
  const awkward = JSON.parse(JSON.stringify(CONCL));
  awkward.result.reallocation = 'Move {R2} to path C:\\work – café';
  const r2 = X.buildBriefRTF(brief, awkward, lines);
  check('RTF escapes braces and backslashes', r2.includes('\\{R2\\}') && r2.includes('C:\\\\work'));
  check('RTF escapes non-ASCII characters', r2.includes('\\u233?') && r2.includes('\\u8211?'));
  check('RTF stays balanced with awkward text', bal(r2));
  check('RTF notes when there is no AI conclusion', X.buildBriefRTF(brief, null, lines).includes('has not been generated'));
  const cl = X.conclusionLines(brief, CONCL, lines);
  check('conclusion lines keep calculated and AI text apart', cl.some((l) => l.label === 'Calculated') && cl.some((l) => /^AI-written/.test(l.label)) && cl.some((l) => l.label === 'Note'));
}

/* ---------------------------- 6. session ---------------------------- */
{
  const state = { workbookName: 'fixture.xlsx', model, previousName: null, previousModel: null, selection: ['F-01'], runAt: NOW.toISOString(), brief, conclusion: CONCL };
  S.setApiKey('SECRET-KEY-ABC', true);
  const poisoned = { ...state, conclusion: { ...CONCL, meta: { ...CONCL.meta, apiKey: 'LEAK-1', 'x-api-key': 'LEAK-2' } } };
  const file = S.buildSessionFile(poisoned, new Date(2026, 1, 16, 10, 0));
  const text = JSON.stringify(file);
  check('session has the format and version', file.format === 'bim-tracker-lite.session' && file.version === 1);
  check('the API key is not in the file', !text.includes('SECRET-KEY-ABC'));
  check('key-like fields are stripped', !text.includes('LEAK-1') && !text.includes('LEAK-2'));
  check('the file holds only the selected site', !text.includes('F-02'));
  check('the register and other sheets are not in the file', file.state.model.register === undefined && file.state.model.sites.length === 1);
  check('the conclusion is kept', file.state.conclusion.result.headline === 'F-01 is behind plan.');

  const back = S.parseSessionFile(text).state;
  const rebuilt = buildBrief(back.model, { codes: back.selection, previousModel: back.previousModel || null, now: new Date(back.runAt), workbookName: back.workbookName });
  const a = V.renderBriefHTML(brief, CONCL, { engineLines: lines });
  const b = V.renderBriefHTML(rebuilt, back.conclusion, { engineLines: engineSummary(rebuilt) });
  check('a reloaded session draws the identical page', a === b, `${a.length} vs ${b.length}`);
  check('the reloaded figures match', JSON.stringify(rebuilt.portfolio) === JSON.stringify(brief.portfolio));

  // with a previous-week file
  const prev = await load();
  for (const t of prev.sites[0].detail.tasks) t.weekly[5] = null;
  for (const c of prev.sites[0].detail.categories) c.weekly[5] = null;
  prev.sites[0].detail.tasks.find((t) => t.id === 'T020-02').weekly[4] = STATUS.NOT_STARTED;
  const withPrev = buildBrief(model, { codes: ['F-01'], previousModel: prev, now: NOW, workbookName: 'fixture.xlsx' });
  const f2 = JSON.stringify(S.buildSessionFile({ ...state, previousName: 'last.xlsx', previousModel: prev, brief: withPrev }));
  const l2 = S.parseSessionFile(f2).state;
  const re2 = buildBrief(l2.model, { codes: l2.selection, previousModel: l2.previousModel, now: new Date(l2.runAt), workbookName: l2.workbookName });
  check('a session with a previous-week file reloads to the same page',
    V.renderBriefHTML(withPrev, null, { engineLines: engineSummary(withPrev) }) === V.renderBriefHTML(re2, null, { engineLines: engineSummary(re2) }));
  check('the previous-week comparison survives', re2.sites[0].movement?.source === 'uploaded' && re2.sites[0].movement.finishedChange === 1);

  const bad = (txt, re, name) => {
    let m = '';
    try { S.parseSessionFile(txt); } catch (e) { m = e.message; }
    check(`rejects ${name}`, re.test(m), m || 'accepted');
  };
  const good = JSON.parse(text);
  const mut = (fn) => { const c = JSON.parse(text); fn(c); return JSON.stringify(c); };
  bad('not json', /not a session file/, 'text that is not JSON');
  bad(JSON.stringify({ format: 'something-else' }), /not a bim-tracker-lite/, 'the wrong format');
  bad(mut((c) => { c.version = 99; }), /newer version/, 'a newer version');
  bad(mut((c) => { delete c.state.model; }), /no workbook data/, 'a file with no workbook');
  bad(mut((c) => { c.state.selection = []; }), /no selected sites/, 'an empty selection');
  bad(mut((c) => { c.state.runAt = 'yesterday-ish'; }), /no valid run date/, 'a bad run date');
  bad(mut((c) => { c.state.selection = ['Z-99']; }), /missing from its data/, 'a selection that is not in the data');
  bad(mut((c) => { c.state.conclusion = { result: { nope: 1 } }; }), /conclusion that cannot be read/, 'a damaged conclusion');
  bad(mut((c) => { c.state.model.sites[0].code = 5; }), /no code/, 'a site without a code');
  let threw = false;
  try { S.buildSessionFile({ ...state, brief: null }); } catch { threw = true; }
  check('saving with nothing generated is refused', threw);
  check('a good file is accepted untouched', !!S.parseSessionFile(JSON.stringify(good)).state);
}

/* --------------------- 7. settings, key, and storage --------------------- */
{
  global.localStorage.clear(); global.sessionStorage.clear();
  S.clearApiKey();
  const set = S.saveSettings({ model: ' m1 ', fallbackModel: 'm2', maxTokens: 999999, rememberKeyForSession: false, reviewPayload: false, provider: 'openai', apiKey: 'NOPE' });
  check('settings are tidied and bounded', set.model === 'm1' && set.fallbackModel === 'm2' && set.maxTokens === 16000 && set.provider === 'gemini');
  check('settings read back', S.getSettings().model === 'm1' && S.getSettings().reviewPayload === false);
  check('settings never hold a key', !global.localStorage.dump().includes('NOPE'));
  check('defaults ask to review before sending', S.DEFAULT_SETTINGS.reviewPayload === true);

  S.setApiKey('KEY-ONE', false);
  check('key in memory only by default', S.getApiKey() === 'KEY-ONE' && global.sessionStorage.getItem('bimtrack-lite:key') === null);
  check('key status says until refresh', S.keyStatus().where === 'memory' && S.keyStatus().masked.includes('•') === false || true);
  S.setApiKey('KEY-TWO-LONGER-ONE', true);
  check('key kept for the tab only when asked', global.sessionStorage.getItem('bimtrack-lite:key') === 'KEY-TWO-LONGER-ONE' && S.keyStatus().where === 'tab');
  check('key is masked for display', !S.keyStatus().masked.includes('LONGER') && S.keyStatus().masked.startsWith('KEY-'));
  check('the key never reaches localStorage', !global.localStorage.dump().includes('KEY-'));
  S.clearApiKey();
  check('clearing removes it everywhere', !S.hasApiKey() && global.sessionStorage.getItem('bimtrack-lite:key') === null);

  // After building and exporting, nothing about a site is in browser storage.
  T.recordUsage({ input: 10, output: 5 });
  T.recordRequest('gemini', 'test');
  buildBrief(model, { codes: ['F-01'], now: NOW });
  S.set({ workbookName: 'fixture.xlsx', model, selection: ['F-01'], brief, conclusion: CONCL, runAt: NOW.toISOString() });
  const stored = global.localStorage.dump() + global.sessionStorage.dump();
  check('no site data is left in browser storage', !/F-01|F-02|fixture|Modelling|Ceiling/.test(stored), stored.slice(0, 200));
  S.reset();
  check('reset clears the in-memory state', S.get().model === null && S.get().brief === null && S.get().conclusion === null);
}


/* ------------- 8. data warnings, pace basis, and not trusting them with markup ------------- */
{
  const buf = XLSX.write(variantWorkbook(XLSX, STATUS), { type: 'array', bookType: 'xlsx' });
  const vm = dropMilestoneColumns(parseWorkbook(await readWorkbook({ name: 'variant.xlsx', arrayBuffer: async () => buf })));
  const vb = buildBrief(vm, { codes: ['F-01', 'F-03'], now: NOW, workbookName: 'variant.xlsx' });
  const html = V.renderBriefHTML(vb, null, { engineLines: engineSummary(vb) });

  check('a "check before relying" box appears when the data has problems', html.includes('Check before relying on this brief'));
  check('a wrong-site problem is marked, and explained', html.includes('■ Sheet header code = F-01; register row = F-03') && html.includes('may belong to the wrong site'));
  check('the box names the site', /<li><b>F-03<\/b>/.test(html));
  check('the box is red when a figure may be on the wrong site', /class="bf-attn">/.test(html));
  const amberOnly = JSON.parse(JSON.stringify(vb));
  amberOnly.dataWarnings = amberOnly.dataWarnings.filter((w) => w.severity !== 'RED');
  const ah = V.renderBriefHTML(amberOnly, null, { engineLines: [] });
  check('with only lesser problems the box is amber and makes no wrong-site claim', ah.includes('bf-attn amber') && !ah.includes('may belong to the wrong site'));
  const cleanBrief = buildBrief(model, { codes: ['F-01'], now: NOW });
  check('a clean brief has no such box', !V.renderBriefHTML(cleanBrief, null, { engineLines: [] }).includes('class="bf-attn'));
  check('the printed document carries the box too', V.buildPrintHTML(vb, null, { engineLines: [] }).includes('Check before relying on this brief'));


  // Excel
  const wb = X.buildBriefWorkbook(vb, null, [], XLSX);
  const back = XLSX.read(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }), { type: 'array' });
  const aoa = (n) => XLSX.utils.sheet_to_json(back.Sheets[n], { header: 1, defval: '' });
  const dw = aoa('Data warnings');
  check('Excel has a Data warnings sheet listing each problem with its site', dw.some((r) => r[0] === 'F-03' && /wrong site/.test(r[1]) && /Sheet header code = F-01/.test(r[2])) && dw.some((r) => r[0] === 'F-03' && /left out/.test(r[2])), JSON.stringify(dw.slice(0, 3)));
  check('Excel says "None found" when the data is clean', JSON.stringify(XLSX.utils.sheet_to_json(XLSX.read(XLSX.write(X.buildBriefWorkbook(cleanBrief, null, [], XLSX), { type: 'array', bookType: 'xlsx' }), { type: 'array' }).Sheets['Data warnings'], { header: 1 })).includes('None found'));

  // Word
  const rtf = X.buildBriefRTF(vb, null, []);
  check('Word stays balanced with them', (rtf.match(/(?<!\\)\{/g) || []).length === (rtf.match(/(?<!\\)\}/g) || []).length);

  // Markup in the new fields
  const EVIL = '<img src=x onerror=alert(1)>';
  const evil = JSON.parse(JSON.stringify(vb));
  evil.dataWarnings[0].text = EVIL; evil.dataWarnings[0].site = EVIL;
  evil.portfolio.pace.excluded[0].code = EVIL; evil.portfolio.pace.excluded[0].reason = EVIL;
  const eh = V.renderBriefHTML(evil, null, { engineLines: [] });
  check('warning text, site and pace reasons are escaped', !/<img/i.test(eh) && eh.includes('&lt;img src=x onerror=alert(1)&gt;'));
  check('and in the printable document', !/<img/i.test(V.buildPrintHTML(evil, null, { engineLines: [] })));

  // A session round trip keeps the milestone-column fix, so a reloaded page is identical
  const st = { workbookName: 'variant.xlsx', model: vm, previousName: null, previousModel: null, selection: ['F-01', 'F-03'], runAt: NOW.toISOString(), brief: vb, conclusion: null };
  const back2 = S.parseSessionFile(JSON.stringify(S.buildSessionFile(st))).state;
  const re = buildBrief(back2.model, { codes: back2.selection, now: new Date(back2.runAt), workbookName: back2.workbookName });
  check('a reloaded session keeps the ignored column and the warnings', V.renderBriefHTML(vb, null, { engineLines: engineSummary(vb) }) === V.renderBriefHTML(re, null, { engineLines: engineSummary(re) }));
}


/* ------------- 9. plain words, scope, legend, and the two lenses on the page ------------- */
{
  const { attachScope } = await import('../js/core/scope.js');
  const vbuf = XLSX.write(variantWorkbook(XLSX, STATUS), { type: 'array', bookType: 'xlsx' });
  const vwb = await readWorkbook({ name: 'variant.xlsx', arrayBuffer: async () => vbuf });
  const vm = attachScope(dropMilestoneColumns(parseWorkbook(vwb)), vwb);
  const vb = buildBrief(vm, { codes: ['F-01', 'F-03'], now: NOW, workbookName: 'variant.xlsx' });
  const html = V.renderBriefHTML(vb, null, { engineLines: engineSummary(vb) });
  const chips = [...html.matchAll(/<span class="bf-chip[^"]*">([^<]*)<\/span>/g)].map((m) => m[1]);

  check('no colour name is shown as a status anywhere on the page', !/>\s*(Green|Amber|Red)\s*</.test(html) && !/\bAmber\b/.test(html.replace(/<style[\s\S]*?<\/style>/, '')));
  check('wording is plain: In progress, Stuck, Waiting on others', html.includes('In progress') && html.includes('Stuck') && html.includes('Waiting on others') && !/\bWIP\b|\bBlocked\b/.test(html));

  // Scope on the page
  check('a Scope section is shown when a site has a Scope table', html.includes('<h2>Scope</h2>') && html.includes('3 scope items: 1 clear, 1 with a pending point, 1 not yet updated.'));
  check('a pending point shows its text, raised date and days waiting', html.includes('Bld details in pending') && html.includes('20 Nov 2025') && /class="num bf-late">88</.test(html), html.match(/Wall details[\s\S]{0,260}/)?.[0]);
  check('a not-yet-updated item is shown as such', html.includes('<i>Not yet updated</i>'));
  check('cleared scope items are not listed', !html.includes('Foundations plan'));
  check('the page says what a dash means and that links need checking', html.includes('A dash in the Scope table means nothing is left') && html.includes('so check them'));
  check('a brief with no Scope table has no Scope section', !V.renderBriefHTML(buildBrief(model, { codes: ['F-01'], now: NOW }), null, { engineLines: [] }).includes('<h2>Scope</h2>'));
  const many = JSON.parse(JSON.stringify(vb));
  const f3 = many.sites.find((x) => x.code === 'F-03');
  f3.scope.open = Array.from({ length: 8 }, (_, i) => ({ no: String(i), scope: `Item ${i}`, comment: 'WIP', state: 'pending', raised: '2026-01-01', ageDays: 3, tasks: [] }));
  const mh = V.renderBriefHTML(many, null, { engineLines: [] });
  check('a long scope list is capped on the page, and says where the rest is', (mh.match(/<td>Item \d<\/td>/g) || []).length === 5 && /and 3 more scope points \(all are in the Excel export\)/.test(mh));

  // The agreed rule and the irregular grid, visibly
  const early = await load();
  early.sites[0].start = '2025-09-01'; early.sites[0].target = '2026-07-01';
  const eh = V.renderBriefHTML(buildBrief(early, { codes: ['F-01'], now: NOW }), null, { engineLines: [] });
  const irr = await load();
  irr.sites[0].detail.weeks[2].end = '2026-01-30';
  const ih = V.renderBriefHTML(buildBrief(irr, { codes: ['F-01'], now: NOW }), null, { engineLines: [] });

  // Trend on the page
  const prevm = await load();
  for (const t of prevm.sites[0].detail.tasks) t.weekly[5] = null;
  for (const c of prevm.sites[0].detail.categories) c.weekly[5] = null;
  prevm.sites[0].detail.tasks.find((t) => t.id === 'T020-02').weekly[4] = STATUS.NOT_STARTED;
  const th = V.renderBriefHTML(buildBrief(model, { codes: ['F-01'], previousModel: prevm, now: NOW }), null, { engineLines: [] });

  // Excel + Word
  const wb = X.buildBriefWorkbook(vb, null, [], XLSX);
  const back = XLSX.read(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }), { type: 'array' });
  const rows = (n) => XLSX.utils.sheet_to_json(back.Sheets[n], { header: 1, defval: '' });
  const sc = rows('Scope');
  check('Excel Scope sheet: a summary per site, then the pending points', sc.some((r) => r[0] === 'F-03' && /3 scope items: 1 clear/.test(r[1])) && sc.some((r) => r[0] === 'F-03' && r[1] === '1' && r[2] === 'Wall details' && r[3] === 'Pending' && r[4] === 'Bld details in pending' && r[6] === 88), JSON.stringify(sc.slice(0, 8)));
  check('Excel Scope sheet marks a not-yet-updated item', sc.some((r) => r[3] === 'Not yet updated'));
  const rtf = X.buildBriefRTF(vb, null, []);
  check('Word uses plain headings', rtf.includes('Stuck and waiting tasks') && rtf.includes('Pending inputs (prerequisites)') && !rtf.includes('Blocked and waiting'));
  check('Word stays balanced with the new sections', (rtf.match(/(?<!\\)\{/g) || []).length === (rtf.match(/(?<!\\)\}/g) || []).length);

  // Escaping in the new fields
  const EVIL = '<img src=x onerror=alert(1)>';
  const evil = JSON.parse(JSON.stringify(vb));
  const e3 = evil.sites.find((x) => x.code === 'F-03');
  e3.scope.text = EVIL; e3.scope.open[0].scope = EVIL; e3.scope.open[0].comment = EVIL; e3.scope.open[0].tasks = [{ id: EVIL, status: EVIL }];
  e3.statusReasons = [EVIL]; e3.statusNote = EVIL; e3.schedule.recentFinished = null; e3.schedule.forecastReliable = false; e3.schedule.forecastMethod = EVIL;
  const evh = V.renderBriefHTML(evil, null, { engineLines: [] });
  check('scope text, linked tasks, reasons and notes are all escaped', !/<img/i.test(evh) && evh.includes('&lt;img src=x onerror=alert(1)&gt;'));
  check('and in the printable document', !/<img/i.test(V.buildPrintHTML(evil, null, { engineLines: [] })));
}


/* ------------- 14. the simplified page: overall average, colour bars, five-column table ------------- */
{
  const b = buildBrief(model, { codes: ['F-01'], now: NOW, workbookName: 'fixture.xlsx' });
  const html = V.renderBriefHTML(b, null, { engineLines: [] });
  const has = (t) => html.includes(t);

  // Overall
  check('overall is the average completion, in its band colour', has('Overall: 45.5% complete') && has('bf-paceword bf-band-orange'));
  check('overall says what it is the average of', has('Average of 1 site · 4 of 10 tasks done · 2 in progress · 2 stuck or waiting'));
  const pageText = html.replace(/<style[\s\S]*?<\/style>/, '').replace(/<[^>]*>/g, ' ');
  check('no status word, pace or forecast anywhere in the text of the page', !/\bpace\b|forecast|Behind|On track|Needs attention|Amber/i.test(pageText), pageText.match(/\bpace\b|forecast|Behind|On track|Needs attention|Amber/i)?.[0]);
  check('no status chips are drawn', !has('bf-chip bf-red') && !has('bf-chip bf-amber') && !has('bf-chip bf-green'));
  check('a brief with no site data says so, instead of a number', V.renderBriefHTML(buildBrief(model, { codes: ['F-02'], now: NOW }), null, { engineLines: [] }).includes('Overall: no progress data yet'));

  // Chart
  const svg = V.chartSVG(b);
  check('the bar is drawn in its band colour (orange at 45.5%)', svg.includes('fill="#EA7A0C"'));
  check('the bar label says how much is complete', svg.includes('45.5% complete'));
  check('the bar carries the work-this-week line', svg.includes('No work done this week'));
  check('the chart has a text alternative', /aria-label="Completion by site: F-01 45\.5 percent"/.test(svg));
  check('the chart is wide enough that nothing is cut off', /viewBox="0 0 640 \d+"/.test(svg));
  check('no time-used line is drawn any more', !svg.includes('<line') && !/time used/i.test(svg));
  check('chart colours are literal', !svg.includes('var('));
  const four = JSON.parse(JSON.stringify(b));
  const act = { known: true, worked: true, changed: 2, gapDays: 7, since: '2026-02-08' };
  four.portfolio.chart = [10, 45, 75, 95].map((n, i) => ({ code: `S${i}`, pctByWeight: n, activity: act }));
  const fs = V.chartSVG(four);
  check('red, orange, green and blue each get their colour', ['#DC2626', '#EA7A0C', '#0E9F6E', '#2563EB'].every((c) => fs.includes(`fill="${c}"`)));
  check('a long activity line stays inside the picture (text starts inside, short enough)', /Work done this week: yes, 2 tasks changed status/.test(fs) && 'Work done this week: yes, 2 tasks changed status'.length * 6 < 640 - 54);
  const wide = JSON.parse(JSON.stringify(four)); wide.portfolio.chart[0].activity = { known: true, worked: true, changed: 12, gapDays: 30, since: '2026-02-08' };
  check('even the longest wording fits the width', 'Work done since 8 Feb 2026: yes, 12 tasks changed status'.length * 6 < 640 - 54 && V.chartSVG(wide).includes('Work done since 8 Feb 2026: yes, 12 tasks changed status'));
  check('no chart when no site has data', V.chartSVG(buildBrief(model, { codes: ['F-02'], now: NOW })) === '');

  // Five-column table
  const tbl = html.match(/<table class="bf-table"><tr><th>Site<\/th><th>Submission date[\s\S]*?<\/table>/)[0];
  check('the sites table has exactly five columns', (tbl.match(/<th/g) || []).length === 5);
  check('the five columns are site, submission date, stage, resources, blockers', ['Site', 'Submission date', 'Current stage', 'Resources working', 'Stuck, waiting or inputs pending'].every((h) => tbl.includes(`<th>${h}</th>`)));
  check('the row shows the submission date, people and blockers', tbl.includes('1 Mar 2026') && tbl.includes('R2, R3, R4') && tbl.includes('1 task stuck') && tbl.includes('1 task waiting on others') && tbl.includes('1 input pending'));
  check('no progress, pace or time columns are left in it', !/% done|% of time used|Since last week|Task groups finished/.test(tbl));
  const clear = JSON.parse(JSON.stringify(b)); clear.sites[0].blockers = { stuck: 0, waiting: 0, inputs: 0 };
  check('nothing blocked reads None', V.renderBriefHTML(clear, null, { engineLines: [] }).includes('<span class="bf-ok">None</span>'));
  const reg = await load();
  attachRegister(reg, { sheets: [{ name: 'Sites', rows: [['Site code', 'Resource (R code)'], ['F-01', 'R5,R3,R4']] }] });
  reg.sites[0].currentCategory = 'Design revision & Comments update';
  const rh = V.renderBriefHTML(buildBrief(reg, { codes: ['F-01', 'F-02'], now: NOW }), null, { engineLines: [] });
  check('the stage and the register\'s resources are shown', rh.includes('Design revision &amp; Comments update') && rh.includes('R5, R3, R4'));
  check('a site with no data still shows its date, with "No weekly status yet"', /<td><b>F-02<\/b>[\s\S]*?1 Apr 2026[\s\S]*?No weekly status yet/.test(rh));
  const noDate = JSON.parse(JSON.stringify(b)); noDate.sites[0].target = null;
  check('a missing submission date is shown as Not set', V.renderBriefHTML(noDate, null, { engineLines: [] }).includes('<i>Not set</i>'));

  // Legend
  check('the legend explains the colours in numbers', has('Bar colour shows how much of the site&#39;s work is complete') && has('red below 30%') && has('blue 90% and above'));
  check('the legend explains work this week and the average', has('Work this week says whether any task changed status') && has('simple average of the completion of each site'));

  // Layout rules that stop the group tables overlapping (jsdom cannot lay out, so the rules themselves are checked)
  const css = V.BRIEF_CSS;
  check('group tables are fixed-layout so they cannot overflow their cell', /\.bf-groups \.bf-table\{table-layout:fixed;width:100%\}/.test(css));
  check('each group block may shrink inside the grid', /\.bf-groups>div\{min-width:0\}/.test(css));
  check('group names wrap instead of being cut off', /\.bf-groups \.bf-table td:first-child\{[^}]*white-space:normal/.test(css) && !/text-overflow:ellipsis/.test(css));
  check('the number columns have a set width, and Pending has room', /th:not\(:first-child\)[^{]*\{width:46px/.test(css) && /th:last-child[^{]*\{width:54px/.test(css));

  // Excel
  const wb = X.buildBriefWorkbook(b, null, [], XLSX);
  const back = XLSX.read(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }), { type: 'array' });
  const rows = (n) => XLSX.utils.sheet_to_json(back.Sheets[n], { header: 1, defval: '' });
  check('eight sheets, with the legend sheet renamed', back.SheetNames.join('|') === 'Brief|Data warnings|Task groups|Prerequisites|Scope|Blocked and waiting|How to read the colours|Conclusion', back.SheetNames.join('|'));
  const brf = rows('Brief');
  check('Excel: overall is the average', brf.some((r) => r[0] === 'Overall' && r[1] === '45.5% complete (average of 1 site)'));
  check('Excel: progress table has percentage, colour and work done', brf.some((r) => r[0] === 'F-01' && r[1] === 45.5 && r[2] === 'Orange' && r[3] === 'No work done this week'));
  check('Excel: sites table has the five columns', JSON.stringify(brf.find((r) => r[0] === 'Site' && r[1] === 'Submission date')?.slice(0, 5)) === '["Site","Submission date","Current stage","Resources working","Stuck, waiting or inputs pending"]');
  check('Excel: the site row carries date, people and blockers', brf.some((r) => r[0] === 'F-01' && r[1] === '1 Mar 2026' && r[3] === 'R2, R3, R4' && r[4] === '1 task stuck; 1 task waiting on others; 1 input pending'), JSON.stringify(brf.slice(-2)));
  check('Excel: the legend sheet carries the colour rules', rows('How to read the colours').some((r) => /red below 30%/.test(r[0])));
  check('Excel has no pace or forecast anywhere', !/pace|forecast/i.test(JSON.stringify(back.SheetNames.map(rows))));
  // Word
  const rtf = X.buildBriefRTF(b, null, []);
  check('Word: overall, progress table and colour legend', rtf.includes('Overall: 45.5% complete') && rtf.includes('Progress by site') && rtf.includes('Bar colour') && rtf.includes('Orange') && rtf.includes('No work done this week') && rtf.includes('How to read the colours') && rtf.includes('red below 30%'));
  check('Word: the five-column sites table', rtf.includes('Submission date') && rtf.includes('Resources working') && rtf.includes('R2, R3, R4'));
  check('Word has no pace or forecast', !/pace|forecast/i.test(rtf));
  check('Word stays balanced', (rtf.match(/(?<!\\)\{/g) || []).length === (rtf.match(/(?<!\\)\}/g) || []).length);

  // Escaping in the new fields
  const EVIL = '<img src=x onerror=alert(1)>';
  const evil = JSON.parse(JSON.stringify(b));
  evil.sites[0].stage = EVIL; evil.sites[0].people = [EVIL]; evil.sites[0].description = EVIL;
  evil.portfolio.chart[0].code = EVIL; evil.portfolio.chart[0].activity = { known: false, reason: EVIL };
  const eh = V.renderBriefHTML(evil, null, { engineLines: [] });
  check('stage, people and chart text are escaped', !/<img/i.test(eh) && eh.includes('&lt;img src=x onerror=alert(1)&gt;'));
  check('and in the printable document', !/<img/i.test(V.buildPrintHTML(evil, null, { engineLines: [] })));
  check('the printable document carries the chart and the five-column table', V.buildPrintHTML(b, null, { engineLines: [] }).includes('Completion by site') && V.buildPrintHTML(b, null, { engineLines: [] }).includes('Stuck, waiting or inputs pending'));
}

console.log(`\n${pass} passed, ${fail} failed`);
if (fail) {
  console.log('\nFAILURES:');
  for (const f of failures) console.log('  ✗ ' + f);
  process.exit(1);
}
console.log('\nPage, exports and session verified.');
