import type { StyledRun } from './line-breaker.js';
import { twipsToPx } from '../ooxml/units.js';

/** `w:spacing/@w:line` with its rule: a multiple in 240ths of a line for `auto`, a height in twips for the others. */
export interface LineSpacing {
    readonly twips: number;
    readonly rule: 'auto' | 'exact' | 'atLeast';
}

/**
 * Turn `w:spacing` into one line height, in px.
 *
 * Word has three modes and they are not interchangeable. `auto` is a MULTIPLE
 * of single spacing expressed in 240ths, so 360 is 1.5 lines; `exact` is a
 * fixed height that clips tall text; `atLeast` is a floor. Resolving all three
 * to a number here keeps the layout model to a single concept.
 */
export function lineSpacingPx(spacing: LineSpacing, runs: readonly StyledRun[]): number {
    const natural = naturalLineHeightOf(runs);

    switch (spacing.rule) {
        case 'exact':
            return twipsToPx(spacing.twips);
        case 'atLeast':
            return Math.max(natural, twipsToPx(spacing.twips));
        default:
            return (natural * spacing.twips) / 240;
    }
}

/**
 * Single spacing for these runs: the tallest natural line height among them.
 *
 * Shared by everything that needs it - resolving a paragraph's own
 * `w:spacing`, and re-resolving that same spacing against a section's grid -
 * so one cannot drift from the other.
 */
export function naturalLineHeightOf(runs: readonly StyledRun[]): number {
    let natural = 0;
    for (const run of runs) {
        natural = Math.max(natural, run.font.naturalLineHeight(run.sizePx));
    }

    return natural;
}
