/**
 * Lite's schedule judgement: is a site on pace, and will it finish on time?
 *
 * Why this is not just the full tracker's rule
 *   1. A site that is behind the even-spread plan but forecast to finish on time
 *      reads "Needs attention", not "Behind": "Behind" needs a late (or unknown)
 *      forecast as well. (Agreed rule.)
 *   2. That only makes sense if the forecast can be trusted. The engine's
 *      forecast counts each week COLUMN as one week. A workbook whose columns are
 *      not a week apart (say W01 then W20, 152 days later) makes 9 tasks finished
 *      over five months look like one week's work, and every site looks early.
 *      So for such a site the forecast falls back to the average speed since the
 *      site started, and the page says so.
 */

import { diffDays, addDays } from './util.js';

const GREEN = 'GREEN', AMBER = 'AMBER', RED = 'RED';

/** Week columns are expected about 7 days apart. */
export const WEEK_GAP = { min: 5, max: 10 };

/**
 * @param {{label?: string, end?: string}[]} weeks
 * @returns {{irregular: boolean, worst: {from: string, to: string, days: number}|null, count: number}}
 */
export function irregularWeeks(weeks) {
  let worst = null;
  let count = 0;
  for (let i = 1; i < (weeks || []).length; i++) {
    const a = weeks[i - 1], b = weeks[i];
    if (!a.end || !b.end) continue;
    const days = diffDays(a.end, b.end);
    if (days < WEEK_GAP.min || days > WEEK_GAP.max) {
      count++;
      if (!worst || Math.abs(days - 7) > Math.abs(worst.days - 7)) worst = { from: a.label || `W${i}`, to: b.label || `W${i + 1}`, days };
    }
  }
  return { irregular: count > 0, worst, count };
}

/**
 * Finish date if the site keeps its average speed since it started. Uses real
 * calendar weeks, so it does not depend on how many columns the sheet has.
 */
export function calendarForecast({ start, statusDate, target, finished, remaining }) {
  if (!start || !statusDate) return null;
  const elapsedWeeks = diffDays(start, statusDate) / 7;
  if (!(elapsedWeeks > 0)) return null;
  if (remaining <= 0) return { forecastDate: statusDate, varianceDays: target ? diffDays(target, statusDate) : null, weeksNeeded: 0, rate: null };
  if (!(finished > 0)) return null;
  const rate = finished / elapsedWeeks;
  const weeksNeeded = Math.ceil(remaining / rate);
  const forecastDate = addDays(statusDate, weeksNeeded * 7);
  return { forecastDate, varianceDays: target ? diffDays(target, forecastDate) : null, weeksNeeded, rate: Math.round(rate * 100) / 100 };
}

/**
 * The schedule rating.
 *   On track         pace 0.95+ and forecast not after the target
 *   Needs attention  pace 0.85 to 0.94 and forecast up to 5 days late
 *                    OR pace below 0.85 but forecast on or before the target
 *   Behind           forecast more than 5 days late
 *                    OR pace below 0.85 and forecast later than target, or unknown
 * @returns {{rag: string, softened: boolean}}
 */
export function scheduleRating({ spi, varianceDays, submitted, engineRag }) {
  if (submitted) return { rag: engineRag, softened: false };
  if (spi == null) return { rag: AMBER, softened: false };
  const late = varianceDays != null && varianceDays > 0;
  if (spi >= 0.95 && !late) return { rag: GREEN, softened: false };
  if (spi >= 0.85 && (varianceDays ?? 0) <= 5) return { rag: AMBER, softened: false };
  if (spi < 0.85 && varianceDays != null && varianceDays <= 0) return { rag: AMBER, softened: true };
  return { rag: RED, softened: false };
}

/** The full tracker's combine rule, unchanged: schedule or scope RED makes a site RED. */
export function combineStatus({ schedule, scope, constraints, resources, quality, submitted }) {
  if (submitted) return schedule;
  if (schedule === RED || scope === RED) return RED;
  const all = [schedule, scope, constraints, resources, quality];
  return all.includes(AMBER) || all.includes(RED) ? AMBER : GREEN;
}
