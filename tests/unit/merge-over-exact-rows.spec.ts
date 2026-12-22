import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import { describe, expect, it } from 'vitest';

import { layoutSections } from '../../src/layout/page-layout.js';
import { FontCatalogue, type FontManifest } from '../../src/word/font-catalogue.js';
import { openWordFile } from '../../src/word/word-package.js';

/**
 * merge-over-exact-rows.docx, printed by OnlyOffice and measured there at 96 dpi. Page 1: four tables, each with a cell
 * merged down over rows that have no room for its lines. Pages 2 to 4: a paragraph with space before it at the top of a page.
 */
describe('merge-over-exact-rows.docx', () => {
    const TESTS = join(dirname(fileURLToPath(import.meta.url)), '..');
    const FONT_DIR = join(TESTS, '../assets/fonts');
    const MANIFEST = JSON.parse(readFileSync(join(FONT_DIR, 'fonts.manifest.json'), 'utf8')) as FontManifest;
    const FONTS = FontCatalogue.load(MANIFEST, (name) => new Uint8Array(readFileSync(join(FONT_DIR, name))));
    const pages = async () => layoutSections(
        (await openWordFile(readFileSync(join(TESTS, 'fixtures/docx/merge-over-exact-rows.docx')), FONTS)).document.sections,
    );

    it('gives every row the height OnlyOffice prints, within a pixel', async () => {
        const [first] = await pages();
        // A floor over an exact row; exact, floor, exact; three exact rows; a floor over a floor.
        const printed = [20.5, 20, 20, 20.5, 20, 20, 20, 20, 20.5, 53.5];

        expect(first!.rows).toHaveLength(printed.length);
        first!.rows.forEach((row, index) => {
            expect(Math.abs(row.heightPx - printed[index]!), `row ${index + 1}`).toBeLessThan(1);
        });
    });

    it('starts the page the text runs onto without the space before its paragraph', async () => {
        const all = await pages();

        expect(all).toHaveLength(4);
        expect(all[1]!.lines).toHaveLength(50);
        expect(all[2]!.lines[0]!.yPx).toBeCloseTo(all[1]!.lines[0]!.yPx, 1);
    });
});
