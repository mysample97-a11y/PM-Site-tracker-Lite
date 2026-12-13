/**
 * The Scope table on each site sheet.
 *
 * Layout this reads (one row per scope item):
 *   Sl.NO | Scope | Comments | Raised date
 * Comments hold what is still pending after each review. A dash means nothing is
 * left. Rows with a number but no scope text are spare slots for new scope and are
 * ignored. Comments are overwritten at each review, so history lives in the
 * previous week's file: comparing the two files shows what is new and what cleared.
 *
 * Read here, not in the shared parser, so the parser stays identical to the full
 * tracker. Scope is shown as information. It is deliberately NOT fed into the
 * status: a pending review note is normal, and counting it would make healthy
 * sites look worse.
 */

import { toISO, diffDays } from './util.js';
import { screenText } from './parser.js';

const norm = (s) => String(s ?? '').toLowerCase().replace(/[^a-z0-9]/g, '');
const txt = (v) => (v == null ? '' : String(v).trim());
const DASH = /^[-\u2013\u2014\u2212]+$/;

const COL = {
  no: ['slno', 'sno', 'srno', 'sl', 'no', 'number', 'item'],
  scope: ['scope', 'scopeitem', 'scopedescription'],
  comment: ['comments', 'comment', 'pending', 'pendingpoints', 'pendingitems'],
  raised: ['raiseddate', 'raised', 'dateraised', 'date'],
};

const findCol = (cells, names) => cells.findIndex((c) => names.includes(c));

/**
 * @param {any[][]} rows  the sheet's rows
 * @returns {object[]|null}  scope items, or null when this sheet has no such table
 */
export function parseScopeRows(rows) {
  let h = -1;
  let cols = null;
  for (let r = 0; r < Math.min(rows.length, 600); r++) {
    const cells = (rows[r] || []).map(norm);
    const scope = findCol(cells, COL.scope), comment = findCol(cells, COL.comment);
    if (scope >= 0 && comment >= 0) { h = r; cols = { scope, comment, no: findCol(cells, COL.no), raised: findCol(cells, COL.raised) }; break; }
  }
  if (h < 0) return null;

  const items = [];
  let blanks = 0;
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const nonEmpty = row.filter((c) => txt(c) !== '');
    if (!nonEmpty.length) { if (++blanks >= 3) break; continue; }
    blanks = 0;
    if (/^table/i.test(txt(nonEmpty[0]))) break;               // the next table starts
    const scope = txt(row[cols.scope]);
    if (!scope) continue;                                       // a numbered spare slot
    const comment = txt(row[cols.comment]);
    const state = comment === '' ? 'unreviewed' : (DASH.test(comment) ? 'clear' : 'pending');
    const rawNo = cols.no >= 0 ? row[cols.no] : null;
    items.push({
      no: rawNo == null || txt(rawNo) === '' ? String(items.length) : String(typeof rawNo === 'number' ? Math.round(rawNo) : txt(rawNo)),
      scope,
      comment: state === 'clear' ? '-' : comment,
      raised: cols.raised >= 0 && state !== 'clear' ? toISO(row[cols.raised]) : null,
      state,
    });
  }
  return items;
}

/** Reads every site's Scope table from the raw workbook. Idempotent. */
export function attachScope(model, wb) {
  for (const site of model.sites || []) {
    const d = site.detail;
    if (!d) continue;
    const sheet = (wb.sheets || []).find((s) => s.name === d.sheetName);
    const items = sheet ? parseScopeRows(sheet.rows) : null;
    d.scopeFound = !!items;
    d.scopeItems = items || [];
    const hits = screenText(d.scopeItems.map((i) => ({ where: `Scope row ${i.no}`, text: `${i.scope} ${i.comment}` })));
    d.scopePrivacy = [...new Set(hits.map((x) => x.where))];
  }
  return model;
}

/** "as per scope 5 & 6,7" gives [5, 6, 7]. Matches the number written in the Sl.NO column. */
export function scopeNumbersIn(taskName) {
  const m = /\bscope\s*(?:no\.?|#)?\s*(\d+(?:\s*(?:,|&|and|\/)\s*\d+)*)/i.exec(String(taskName || ''));
  return m ? m[1].match(/\d+/g).map(String) : [];
}


/**
 * Counts, pending points (with age and linked tasks) and, when last week's file is
 * given, what is new / cleared / newly pending.
 * @param {object} site
 * @param {object|null} prevSite  the same site from the previous file
 * @param {string} reportDate     ISO date of this run
 * @param {(task: object) => string|null} statusOf  the task's current status
 */
export function scopeSummary(site, prevSite, reportDate, statusOf) {
  const d = site.detail;
  if (!d?.scopeFound) return { found: false };
  const items = d.scopeItems;
  const n = (s) => items.filter((i) => i.state === s).length;
  const counts = { total: items.length, clear: n('clear'), pending: n('pending'), unreviewed: n('unreviewed') };

  const links = new Map();
  for (const t of d.tasks || []) {
    for (const no of scopeNumbersIn(t.name)) {
      if (!links.has(no)) links.set(no, []);
      links.get(no).push({ id: t.id, status: statusOf ? statusOf(t) : null });
    }
  }
  const open = items.filter((i) => i.state !== 'clear').map((i) => ({
    no: i.no, scope: i.scope, comment: i.state === 'unreviewed' ? '' : i.comment, state: i.state,
    raised: i.raised,
    // A raised date after the run date (a typo, or a file older than the date) has no sensible age.
    ageDays: i.raised && diffDays(i.raised, reportDate) >= 0 ? diffDays(i.raised, reportDate) : null,
    tasks: links.get(i.no) || [],
  }));

  let change = null;
  if (prevSite?.detail?.scopeFound) {
    const before = new Map(prevSite.detail.scopeItems.map((i) => [i.no, i]));
    const isNew = items.filter((i) => !before.has(i.no));
    const cleared = items.filter((i) => i.state === 'clear' && before.get(i.no) && before.get(i.no).state !== 'clear');
    const reopened = items.filter((i) => i.state !== 'clear' && before.get(i.no)?.state === 'clear');
    change = { source: 'uploaded', new: isNew.map((i) => i.no), cleared: cleared.map((i) => i.no), reopened: reopened.map((i) => i.no) };
  }

  const list = (a) => a.join(', ');
  let text = `${counts.total} scope item${counts.total === 1 ? '' : 's'}: ${counts.clear} clear, ${counts.pending} with a pending point${counts.unreviewed ? `, ${counts.unreviewed} not yet updated` : ''}.`;
  if (change) {
    const bits = [];
    if (change.new.length) bits.push(`${change.new.length} new (${list(change.new)})`);
    if (change.cleared.length) bits.push(`${change.cleared.length} cleared (${list(change.cleared)})`);
    if (change.reopened.length) bits.push(`${change.reopened.length} reopened (${list(change.reopened)})`);
    text += ` Since the previous file: ${bits.length ? bits.join(', ') : 'no change'}.`;
  }
  return { found: true, counts, open, change, text, privacyLocations: d.scopePrivacy || [] };
}

