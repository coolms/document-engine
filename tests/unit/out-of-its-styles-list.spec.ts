import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import { describe, expect, it } from 'vitest';

import { layoutSections } from '../../src/layout/page-layout.js';
import { pxToTwips } from '../../src/ooxml/units.js';
import { FontCatalogue, type FontManifest } from '../../src/word/font-catalogue.js';
import { openWordFile } from '../../src/word/word-package.js';

/**
 * out-of-its-styles-list.docx, printed by OnlyOffice and LibreOffice, which agree on every line. Ten paragraphs say they are
 * in no list (`w:numId` 0), each of a style with an indent, a list, or both, stated by it or by one it is based on; two
 * more of the same styles say nothing.
 */
describe('out-of-its-styles-list.docx', () => {
    const TESTS = join(dirname(fileURLToPath(import.meta.url)), '..');
    const FONT_DIR = join(TESTS, '../assets/fonts');
    const MANIFEST = JSON.parse(readFileSync(join(FONT_DIR, 'fonts.manifest.json'), 'utf8')) as FontManifest;
    const FONTS = FontCatalogue.load(MANIFEST, (name) => new Uint8Array(readFileSync(join(FONT_DIR, name))));

    it('starts every line where the two print it', async () => {
        const { document } = await openWordFile(readFileSync(join(TESTS, 'fixtures/docx/out-of-its-styles-list.docx')), FONTS);
        const [page] = layoutSections(document.sections);
        // The first line and the second of each paragraph, in twips from the margin.
        const starts: number[][] = [];
        for (const { paragraphIndex, lineIndex, xPx } of page!.lines) {
            if (lineIndex < 2) (starts[paragraphIndex] ??= [])[lineIndex] = Math.round(pxToTwips(xPx - page!.geometry.marginLeftPx));
        }

        expect(starts).toEqual([
            [0, 0], [0, 0], [0, 0], [0, 0], [0, 0], [0, 0], [0, 0],
            // Its own indent stays: a left one of 300, a first line of 100.
            [300, 300], [100, 0],
            // A style with an indent and no list anywhere loses it as well.
            [0, 0],
            // Still in the list: the indent of the style that names it, with the level's hanging.
            [360, 720], [140, 500],
        ]);
    });
});
