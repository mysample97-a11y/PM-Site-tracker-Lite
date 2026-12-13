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
