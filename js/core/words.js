/**
 * The words shown to readers. One place, so the page, the exports and the AI all
 * say the same thing, in plain terms for any audience.
 *
 * Colour stays (it is the quickest way to read a table). The wording replaces
 * colour names: nobody should need to know what "amber" means.
 */

export const STATUS_WORD = { GREEN: 'On track', AMBER: 'Needs attention', RED: 'Behind' };
/** A shape as well as a colour, so the status survives a black-and-white print. */
export const STATUS_SHAPE = { GREEN: '●', AMBER: '▲', RED: '■' };
export const statusWord = (rag) => STATUS_WORD[rag] || 'Not rated';

const PLAIN_STATUS = {
  WIP: 'In progress',
  Blocked: 'Stuck',
  'Waiting on': 'Waiting on others',
  Finished: 'Done',
  'Not started': 'Not started',
  'N/A': 'Not applicable',
};
export const plainStatus = (s) => PLAIN_STATUS[s] || s;

/** What each status means, in numbers, shown at the foot of every brief. */
export const LEGEND = [
  'On track: at least 95% of the progress expected by now, and forecast to finish by the target date.',
  'Needs attention: 85 to 94% of the expected progress; or behind but forecast to finish on time; or forecast up to 5 days late; or something else needs action (a stuck task, a missing input, an overloaded person).',
  'Behind: forecast to finish more than 5 days after the target; or below 85% of the expected progress and not forecast to finish on time.',
  'Expected progress is the share of the work that would be done by now if it were spread evenly from the start date to the target date.',
];

/**
 * Bar colours: how much of a site's work is complete. Based on completion alone,
 * so the colour means the same thing on every site and nobody has to know how a
 * schedule was judged. A boundary value belongs to the higher band (30% is orange,
 * 60% is green, 90% is blue).
 */
export const BANDS = [
  { key: 'red', min: 0, color: '#DC2626', name: 'Red', range: 'below 30%' },
  { key: 'orange', min: 30, color: '#EA7A0C', name: 'Orange', range: '30% to under 60%' },
  { key: 'green', min: 60, color: '#0E9F6E', name: 'Green', range: '60% to under 90%' },
  { key: 'blue', min: 90, color: '#2563EB', name: 'Blue', range: '90% and above' },
];

export function bandFor(pct) {
  if (pct == null || Number.isNaN(pct)) return null;
  let band = BANDS[0];
  for (const b of BANDS) if (pct >= b.min) band = b;
  return band;
}

/** Shown at the foot of every brief. */
export const BAND_LEGEND = [
  `Bar colour shows how much of the site's work is complete: ${BANDS.map((b) => `${b.name.toLowerCase()} ${b.range}`).join('; ')}.`,
  'Work this week says whether any task changed status since the previous update (for example started, finished or moved back).',
  'Overall is the simple average of the completion of each site, so every site counts equally.',
];
