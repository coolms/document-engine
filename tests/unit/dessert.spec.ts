import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import { describe, expect, it } from 'vitest';

import { layoutSections } from '../../src/layout/page-layout.js';
import { FontCatalogue, type FontManifest } from '../../src/word/font-catalogue.js';
import { openWordFile } from '../../src/word/word-package.js';

/**
 * dessert.docx: a recipe book written by Word, in the test set as it is (decided 2026-12-21). Twenty floating tables,
 * ten of them lifted beside the one before by a negative vertical offset, so it is laid out two tables to a row: Word
 * and OnlyOffice both give it 6 pages.
 */
describe('dessert.docx, a file of floating tables written by Word', () => {
    const FONT_DIR = join(dirname(fileURLToPath(import.meta.url)), '../../assets/fonts');
    const FIXTURE = join(dirname(fileURLToPath(import.meta.url)), '../fixtures/docx/dessert.docx');
    const MANIFEST = JSON.parse(readFileSync(join(FONT_DIR, 'fonts.manifest.json'), 'utf8')) as FontManifest;
    const FONTS = FontCatalogue.load(MANIFEST, (name) => new Uint8Array(readFileSync(join(FONT_DIR, name))));

    // A known mismatch, kept as a test until it is fixed (the own .docx view): this reader lays it out on 10 pages today.
    // The editor, which is told each float from the server, already gives 6. When this starts to pass, drop `.fails`.
    it.fails('is laid out on 6 pages, as Word and OnlyOffice lay it out', async () => {
        const opened = await openWordFile(readFileSync(FIXTURE), FONTS);
        const pages = layoutSections(opened.document.sections);
        expect(pages.length).toBe(6);
    });
});
