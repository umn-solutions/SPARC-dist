// ---------------------------------------------------------------------------
// figures.js
//
// Shared KPI figure / stat tile helpers used by the home route, admin overview,
// and profile route.
// ---------------------------------------------------------------------------

import { Container, Text } from '../libs/nofbiz/nofbiz.base.js';

/**
 * Formats a number for display using the locale's number formatting.
 * Returns '0' for non-finite values.
 *
 * @param {number|string} n
 * @returns {string}
 */
export function formatNumber(n) {
  const num = typeof n === 'number' ? n : Number(n);
  return Number.isFinite(num) ? num.toLocaleString() : '0';
}

/**
 * Builds a KPI figure tile: a large formatted value with a descriptive label.
 * Used in the homepage figures band, admin overview, and profile stats strip.
 *
 * @param {number|string} value - Numeric value to display.
 * @param {string} label - Short descriptive label shown below the value.
 * @returns {Container}
 */
export const makeFigure = (value, label) =>
  new Container(
    [
      new Text(formatNumber(value), { type: 'span', class: 'figure__value' }),
      new Text(label, { type: 'span', class: 'figure__label' }),
    ],
    { class: 'figure' },
  );
